# -*- coding: utf-8 -*-
"""PPTX → PNG 渲染，带常驻 PowerPoint COM 守护进程。

为什么需要它：
  PowerPoint COM 冷启动约 4.5 秒，每页 Export 只要 0.03 秒。
  一次性脚本每次都要付这 4.5 秒 + PowerShell 启动 + 进程回收，
  12 页要 7~10 秒。改成常驻进程后，第二次起渲染 12 页只要 0.4~1.5 秒。

用法：
  from dhi_render import render
  render("a.pptx", "png_dir", width=1500)          # 全量
  render("a.pptx", "png_dir", pages=[3, 7])        # 只渲指定页

  python dhi_render.py a.pptx --out png_dir --pages 3,7
  python dhi_render.py --stop                      # 关闭守护进程

守护进程信息落在 <workspace>/.dhi-render/daemon.json（port + pid）。
空闲 900 秒自动退出。
"""
import json
import os
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path

STATE_DIR = Path(tempfile.gettempdir()) / "dhi-render"
STATE_FILE = STATE_DIR / "daemon.json"
IDLE_TIMEOUT = 900

PS_DAEMON = r'''
param([int]$Port,[int]$IdleSec=900)
$ErrorActionPreference = "Continue"
$app = New-Object -ComObject PowerPoint.Application
$listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
$listener.Start()
[Console]::Out.WriteLine("READY")
[Console]::Out.Flush()
$deadline = (Get-Date).AddSeconds($IdleSec)
while ($true) {
    if (-not $listener.Pending()) {
        if ((Get-Date) -gt $deadline) { break }
        Start-Sleep -Milliseconds 80
        continue
    }
    $client = $listener.AcceptTcpClient()
    $stream = $client.GetStream()
    $reader = New-Object System.IO.StreamReader($stream)
    $writer = New-Object System.IO.StreamWriter($stream)
    $writer.AutoFlush = $true
    while ($true) {
        $line = $reader.ReadLine()
        if ($null -eq $line) { break }
        if ($line -eq "QUIT") { $writer.WriteLine("BYE"); break }
        $deadline = (Get-Date).AddSeconds($IdleSec)
        $pres = $null
        try {
            $req = $line | ConvertFrom-Json
            $pres = $app.Presentations.Open([string]$req.pptx, $true, $false, $false)
            $w = [int]$req.width
            $h = [int]($w * 9 / 16)
            $pages = @($req.pages)
            if ($pages.Count -eq 0) {
                $pages = 1..$pres.Slides.Count
            }
            foreach ($i in $pages) {
                $dest = Join-Path ([string]$req.outdir) ("p{0:d2}.png" -f [int]$i)
                $pres.Slides.Item([int]$i).Export($dest, "PNG", $w, $h)
            }
            $writer.WriteLine("OK")
        }
        catch {
            $msg = $_.Exception.Message -replace "[\r\n]+", " "
            $writer.WriteLine("ERR " + $msg)
        }
        finally {
            if ($null -ne $pres) { try { $pres.Close() } catch {} }
        }
    }
    try { $client.Close() } catch {}
    if ($line -eq "QUIT") { break }
}
try { $listener.Stop() } catch {}
try { $app.Quit() } catch {}
'''


def _read_state():
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return None


def _alive(port):
    try:
        s = socket.create_connection(("127.0.0.1", port), timeout=1.0)
        s.settimeout(3.0)
        s.sendall(b'{"probe":1}\n')
        buf = b""
        while not buf.endswith(b"\n"):
            chunk = s.recv(4096)
            if not chunk:
                return False
            buf += chunk
        s.close()
        return buf.startswith(b"OK") or buf.startswith(b"ERR")
    except OSError:
        return False


def _free_port():
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    port = s.getsockname()[1]
    s.close()
    return port


def start(idle=IDLE_TIMEOUT, quiet=True):
    """启动守护进程；已在运行则直接返回端口。"""
    st = _read_state()
    if st and _alive(st.get("port", 0)):
        return st["port"]
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    port = _free_port()
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False,
                                     encoding="utf-8-sig") as f:
        f.write(PS_DAEMON)
        ps1 = f.name
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    proc = subprocess.Popen(
        ["powershell", "-ExecutionPolicy", "Bypass", "-NoProfile", "-File", ps1,
         "-Port", str(port), "-IdleSec", str(idle)],
        stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True,
        creationflags=flags,
    )
    t0 = time.time()
    ready = False
    while time.time() - t0 < 60:
        line = proc.stdout.readline()
        if not line:
            break
        if line.strip() == "READY":
            ready = True
            break
    if not ready:
        try:
            proc.kill()
        except Exception:
            pass
        raise RuntimeError("PowerPoint 渲染守护进程启动失败")
    STATE_FILE.write_text(
        json.dumps({"port": port, "pid": proc.pid, "started": time.time()}),
        encoding="utf-8")
    if not quiet:
        print(f"[dhi_render] 守护进程就绪 port={port} 用时 {time.time()-t0:.2f}s",
              file=sys.stderr)
    return port


def _call(payload, timeout=180):
    port = start()
    s = socket.create_connection(("127.0.0.1", port), timeout=timeout)
    s.settimeout(timeout)
    try:
        s.sendall((json.dumps(payload, ensure_ascii=False) + "\n").encode("utf-8"))
        buf = b""
        while not buf.endswith(b"\n"):
            chunk = s.recv(65536)
            if not chunk:
                raise RuntimeError("渲染守护进程连接中断")
            buf += chunk
    finally:
        s.close()
    msg = buf.decode("utf-8", "replace").strip()
    if msg.startswith("OK"):
        return msg
    if msg.startswith("ERR"):
        raise RuntimeError("PowerPoint 渲染失败: " + msg[4:])
    return msg


def render(pptx, outdir, width=1500, pages=None):
    """把 pptx 渲染成 pNN.png。pages 为 None 时渲染全部。"""
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    payload = {
        "pptx": str(Path(pptx).resolve()),
        "outdir": str(outdir.resolve()),
        "width": int(width),
        "pages": [int(p) for p in (pages or [])],
    }
    _call(payload)
    return sorted(outdir.glob("p*.png"))


def stop():
    st = _read_state()
    if not st:
        return False
    try:
        s = socket.create_connection(("127.0.0.1", st["port"]), timeout=2.0)
        s.sendall(b"QUIT\n")
        s.close()
    except OSError:
        pass
    try:
        STATE_FILE.unlink()
    except OSError:
        pass
    return True


def warm():
    """预热守护进程，让后续渲染省掉 4.5 秒冷启动。"""
    t0 = time.time()
    start(quiet=False)
    return time.time() - t0


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="PPTX 渲染（常驻 COM 加速）")
    ap.add_argument("pptx", nargs="?")
    ap.add_argument("--out", default=None)
    ap.add_argument("--width", type=int, default=1500)
    ap.add_argument("--pages", default=None, help="如 3 或 3,7,12")
    ap.add_argument("--stop", action="store_true")
    ap.add_argument("--warm", action="store_true")
    a = ap.parse_args()
    if a.stop:
        print("stopped" if stop() else "no daemon")
        sys.exit(0)
    if a.warm:
        print(f"warm {warm():.2f}s")
        sys.exit(0)
    if not a.pptx:
        ap.error("需要 pptx 路径")
    out = Path(a.out) if a.out else Path(a.pptx).with_suffix("").parent / (Path(a.pptx).stem + "_png")
    pages = [int(x) for x in a.pages.split(",")] if a.pages else None
    t0 = time.time()
    pngs = render(a.pptx, out, a.width, pages)
    print(f"{len(pngs)} 页 -> {out}  用时 {time.time()-t0:.2f}s")
