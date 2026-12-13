#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
shot2ppt —— 截图文件夹自动生成连续 PPT

监控一个文件夹，里面的截图按时间顺序排好，每张一页，自动生成 / 覆盖一份 PPT。

用法:
    python shot2ppt.py watch          # 常驻监控，截图一进来就重建
    python shot2ppt.py build          # 只生成一次
    python shot2ppt.py build --open   # 生成并直接打开
    python shot2ppt.py info           # 看当前配置和已识别的图片
"""

import argparse
import fnmatch
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from pathlib import Path

# ---------------------------------------------------------------- 控制台编码
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff", ".jfif"}

BASE_DIR = Path(__file__).resolve().parent
LOG_PATH = BASE_DIR / "shot2ppt.log"      # 运行日志（工具目录里，不污染截图文件夹）
PID_PATH = BASE_DIR / ".shot2ppt.pid"     # 运行中进程记录

DEFAULTS = {
    "folder": "shots",            # 截图文件夹（相对路径基于脚本目录）
    "output": "连续截图.pptx",     # 输出文件名；不含目录则放在截图文件夹内
    "sort": "mtime",               # mtime | name | ctime
    "fit": "contain",              # contain 完整显示 | cover 铺满裁切
    "padding": 0.22,               # 页边距（英寸）
    "caption": True,               # 页脚显示 序号 + 文件名
    "title": "",                   # 非空则加一页封面
    "background": "FFFFFF",        # 页面底色
    "slide_size": "16:9",          # 16:9 | 4:3 | 3:2 | a4
    "interval": 0,                 # 自动换片秒数，0 = 不自动
    "debounce": 2.0,               # 文件变化后等多久再生成（秒）
    "rescan": 6.0,                 # 兜底巡检间隔（秒）
    "max_width": 0,                # 图片最大宽度（px），0 = 保持原图
    "open_after_build": False,
    "exclude": ["~$*", ".*", "*.tmp", "~*"],
    "font": "Microsoft YaHei",
}

SIZES = {
    "16:9": (13.333, 7.5),
    "4:3": (10.0, 7.5),
    "3:2": (12.0, 8.0),
    "a4": (8.27, 11.69),
}


# ---------------------------------------------------------------- 小工具
def log(msg):
    now = time.localtime()
    print(f"[{time.strftime('%H:%M:%S', now)}] {msg}", flush=True)
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S', now)}] {msg}\n")
    except OSError:
        pass


def set_title(text):
    """改控制台窗口标题——任务栏悬停就能看到它在跑。"""
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleTitleW(text)
        except Exception:
            pass


def pid_alive(pid):
    """进程是否还活着（顺带确认它确实是 python，防止 PID 被复用）。"""
    try:
        pid = int(pid)
    except (TypeError, ValueError):
        return False
    if pid <= 0:
        return False
    if sys.platform == "win32":
        import ctypes
        k32 = ctypes.windll.kernel32
        h = k32.OpenProcess(0x1000, False, pid)          # QUERY_LIMITED_INFORMATION
        if not h:
            return False
        try:
            code = ctypes.c_ulong()
            if not k32.GetExitCodeProcess(h, ctypes.byref(code)) or code.value != 259:
                return False                              # 259 = STILL_ACTIVE
            # 顺带确认是 python 进程，防止 PID 被别的程序复用
            buf = ctypes.create_unicode_buffer(32768)
            size = ctypes.c_ulong(32768)
            if k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
                return "python" in buf.value.lower()
            return True
        finally:
            k32.CloseHandle(h)
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def read_pidinfo():
    try:
        return json.loads(PID_PATH.read_text(encoding="utf-8"))
    except Exception:
        return None


def write_pidinfo(folder, out, mode):
    info = {
        "pid": os.getpid(),
        "mode": mode,
        "started": time.time(),
        "started_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "folder": str(folder),
        "output": str(out),
    }
    try:
        PID_PATH.write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


def clear_pidinfo():
    try:
        if PID_PATH.exists():
            PID_PATH.unlink()
    except OSError:
        pass


def running_instance():
    """返回正在运行的实例信息；没有则返回 None（顺手清掉残留的 pid 文件）。"""
    info = read_pidinfo()
    if not info:
        return None
    if pid_alive(info.get("pid")):
        return info
    clear_pidinfo()
    return None


def natural_key(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(s))]


def human_size(n):
    n = float(n)
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024.0


def resolve(p, base):
    p = os.path.expandvars(os.path.expanduser(str(p)))
    q = Path(p)
    return q if q.is_absolute() else (base / q)


def load_config(base, cfg_path=None):
    cfg = dict(DEFAULTS)
    path = cfg_path or (base / "config.json")
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8-sig") as f:
                user = json.load(f)
            cfg.update({k: v for k, v in user.items() if not k.startswith("_")})
        except Exception as e:
            log(f"[!] config.json 读取失败，使用默认配置: {e}")
    return cfg


# ---------------------------------------------------------------- 收集与排序
def collect_images(folder, cfg, out_name=""):
    pats = cfg.get("exclude") or []
    items = []
    try:
        entries = list(folder.iterdir())
    except OSError as e:
        log(f"[!] 无法读取文件夹 {folder}: {e}")
        return []
    for p in entries:
        try:
            if not p.is_file():
                continue
        except OSError:
            continue
        if p.suffix.lower() not in IMAGE_EXTS:
            continue
        if out_name and p.name.lower() == out_name.lower():
            continue
        if any(fnmatch.fnmatch(p.name, pat) for pat in pats):
            continue
        items.append(p)

    mode = (cfg.get("sort") or "mtime").lower()
    if mode == "name":
        items.sort(key=lambda p: natural_key(p.name))
    elif mode == "ctime":
        items.sort(key=lambda p: (p.stat().st_ctime, natural_key(p.name)))
    else:
        items.sort(key=lambda p: (p.stat().st_mtime, natural_key(p.name)))
    return items


def signature(paths):
    buf = []
    for p in paths:
        try:
            st = p.stat()
            buf.append(f"{p.name}|{st.st_size}|{st.st_mtime_ns}")
        except OSError:
            buf.append(f"{p.name}|?")
    return hashlib.md5("\n".join(buf).encode("utf-8")).hexdigest()


# ---------------------------------------------------------------- 生成 PPT
class Builder:
    def __init__(self, cfg, folder, out_path):
        self.cfg = cfg
        self.folder = folder
        self.out = out_path
        self.lock = threading.Lock()
        self._sig = None
        self._tmp_files = []

    # -- 图片预处理（可选压缩） --------------------------------------
    def _src(self, p):
        max_w = int(self.cfg.get("max_width") or 0)
        if max_w <= 0:
            from PIL import Image
            with Image.open(p) as im:
                return p, im.size
        from PIL import Image
        with Image.open(p) as im:
            w, h = im.size
            if w <= max_w:
                return p, (w, h)
            nh = max(1, round(h * max_w / w))
            im2 = im.resize((max_w, nh), Image.LANCZOS)
            if im2.mode not in ("RGB", "RGBA"):
                im2 = im2.convert("RGBA")
            tmp = Path(tempfile.gettempdir()) / f"shot2ppt_{uuid.uuid4().hex}.png"
            im2.save(tmp)
            self._tmp_files.append(tmp)
            return tmp, (max_w, nh)

    def _cleanup(self):
        for t in self._tmp_files:
            try:
                t.unlink()
            except OSError:
                pass
        self._tmp_files.clear()

    # -- 主流程 -------------------------------------------------------
    def build(self, force=False, open_after=False):
        if not self.lock.acquire(blocking=False):
            return None
        try:
            imgs = collect_images(self.folder, self.cfg, self.out.name)
            sig = signature(imgs)
            if not force and sig == self._sig:
                return None
            if not imgs:
                log("[~] 文件夹里还没有截图，等待中...")
                self._sig = sig
                return None

            t0 = time.time()
            log(f"[..] 开始生成：{len(imgs)} 张")
            tmp_out = self.out.with_name("~tmp_" + self.out.name)
            try:
                self._write_pptx(imgs, tmp_out)
                written = self._replace(tmp_out, self.out)
            finally:
                if tmp_out.exists():
                    try:
                        tmp_out.unlink()
                    except OSError:
                        pass
                self._cleanup()

            self._sig = sig
            self._count = len(imgs)
            size = human_size(written.stat().st_size)
            log(f"[OK] 已生成 {written.name}  ({len(imgs)} 页, {size}, {time.time()-t0:.1f}s)")
            log(f"     位置: {written}")
            set_title(f"shot2ppt 运行中 · {len(imgs)} 页 · {time.strftime('%H:%M:%S')} 更新")
            if open_after or self.cfg.get("open_after_build"):
                self._open(written)
            return written
        finally:
            self.lock.release()

    def _replace(self, src, dst):
        try:
            os.replace(src, dst)
            return dst
        except PermissionError:
            alt = dst.with_name(f"{dst.stem}_{time.strftime('%Y%m%d_%H%M%S')}{dst.suffix}")
            os.replace(src, alt)
            log(f"[!] 目标文件正被占用（PowerPoint 正在打开？），本次另存为: {alt.name}")
            log("    关掉文档后再触发一次即可写回正式文件名。")
            return alt

    def _open(self, target=None):
        target = target or self.out
        try:
            os.startfile(str(target))
        except Exception:
            if sys.platform == "win32":
                subprocess.Popen(["explorer", str(target)])
            else:
                subprocess.Popen(["open", str(target)])

    # -- 排版 ---------------------------------------------------------
    def _write_pptx(self, imgs, path):
        from pptx import Presentation
        from pptx.util import Inches, Pt
        from pptx.dml.color import RGBColor

        cfg = self.cfg
        w_in, h_in = SIZES.get(str(cfg.get("slide_size", "16:9")).lower(), SIZES["16:9"])
        prs = Presentation()
        prs.slide_width = Inches(w_in)
        prs.slide_height = Inches(h_in)
        page_w, page_h = prs.slide_width, prs.slide_height

        blank = next((l for l in prs.slide_layouts if l.name.lower() == "blank"), prs.slide_layouts[6])
        bg = str(cfg.get("background") or "FFFFFF").lstrip("#")
        font = cfg.get("font") or "Microsoft YaHei"

        pad = Inches(float(cfg.get("padding", 0.22)))
        cap_h = Inches(0.46) if cfg.get("caption") else 0
        avail_w = page_w - 2 * pad
        avail_h = page_h - 2 * pad - cap_h
        fit = str(cfg.get("fit", "contain")).lower()
        interval = float(cfg.get("interval") or 0)

        def new_slide():
            s = prs.slides.add_slide(blank)
            f = s.background.fill
            f.solid()
            f.fore_color.rgb = RGBColor.from_string(bg)
            return s

        def textbox(slide, left, top, width, height, text, size, color, bold=False, align=None):
            from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
            tb = slide.shapes.add_textbox(left, top, width, height)
            tf = tb.text_frame
            tf.word_wrap = False
            tf.margin_left = 0
            tf.margin_right = 0
            tf.margin_top = 0
            tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = align if align is not None else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = text
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.name = font
            r.font.color.rgb = RGBColor.from_string(color)
            return tb

        # 封面
        title = (cfg.get("title") or "").strip()
        if title:
            from pptx.enum.text import PP_ALIGN
            s = new_slide()
            textbox(s, Inches(1.0), Inches(h_in * 0.36), page_w - Inches(2.0), Inches(1.2),
                    title, 40, "1A1A1A", bold=True)
            textbox(s, Inches(1.02), Inches(h_in * 0.36) + Inches(1.15), page_w - Inches(2.0), Inches(0.5),
                    f"共 {len(imgs)} 张   ·   {time.strftime('%Y-%m-%d')}", 14, "8C8C8C")
            bar = s.shapes.add_shape(1, Inches(1.0), Inches(h_in * 0.36) - Inches(0.35), Inches(0.9), Inches(0.03))
            bar.fill.solid()
            bar.fill.fore_color.rgb = RGBColor.from_string("1A1A1A")
            bar.line.fill.background()
            if interval:
                set_autoadvance(s, interval)

        total = len(imgs)
        for i, p in enumerate(imgs, 1):
            try:
                src, (iw, ih) = self._src(p)
            except Exception as e:
                log(f"[!] 跳过无法读取的图片 {p.name}: {e}")
                continue
            if iw <= 0 or ih <= 0:
                continue

            s = new_slide()
            if fit == "cover":
                pic = s.shapes.add_picture(str(src), pad, pad, avail_w, avail_h)
                ar_img, ar_av = iw / ih, avail_w / avail_h
                if ar_img > ar_av:
                    c = (1 - ar_av / ar_img) / 2
                    pic.crop_left = c
                    pic.crop_right = c
                else:
                    c = (1 - ar_img / ar_av) / 2
                    pic.crop_top = c
                    pic.crop_bottom = c
            else:
                sc = min(avail_w / iw, avail_h / ih)
                dw, dh = int(iw * sc), int(ih * sc)
                left = int(pad + (avail_w - dw) / 2)
                top = int(pad + (avail_h - dh) / 2)
                pic = s.shapes.add_picture(str(src), left, top, dw, dh)
            pic.name = f"{i:02d}_{p.name}"

            if cfg.get("caption"):
                from pptx.enum.text import PP_ALIGN
                top_cap = page_h - pad - cap_h + Inches(0.10)
                textbox(s, pad + Inches(0.02), top_cap, avail_w * 0.72, cap_h,
                        f"{i:02d}   {p.stem}", 12, "8C8C8C")
                textbox(s, pad + avail_w * 0.72, top_cap, avail_w * 0.28, cap_h,
                        f"{i} / {total}", 11, "BFBFBF", align=PP_ALIGN.RIGHT)

            if interval:
                set_autoadvance(s, interval)

        prs.save(str(path))


def set_autoadvance(slide, seconds):
    """给幻灯片设置自动换片时间（python-pptx 无原生 API）。"""
    from lxml import etree
    from pptx.oxml.ns import qn
    sld = slide.element
    tr = sld.find(qn("p:transition"))
    if tr is None:
        tr = etree.SubElement(sld, qn("p:transition"))
        clr = sld.find(qn("p:clrMapOvr"))
        if clr is not None:
            clr.addnext(tr)
    tr.set("advTm", str(int(seconds * 1000)))
    tr.set("spd", "med")


# ---------------------------------------------------------------- 监控
def run_watch(builder, folder, cfg):
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler

    pending = {"timer": None}
    lock = threading.Lock()

    def trigger(delay=None):
        d = float(cfg.get("debounce", 2.0)) if delay is None else delay

        def fire():
            builder.build()

        with lock:
            if pending["timer"]:
                pending["timer"].cancel()
            t = threading.Timer(max(d, 0.3), fire)
            t.daemon = True
            pending["timer"] = t
            t.start()

    class Handler(FileSystemEventHandler):
        def on_created(self, event):
            if not event.is_directory:
                trigger()

        def on_modified(self, event):
            if not event.is_directory:
                trigger()

        def on_moved(self, event):
            if not event.is_directory:
                trigger()

        def on_deleted(self, event):
            if not event.is_directory:
                trigger()

    observer = Observer()
    observer.schedule(Handler(), str(folder), recursive=False)
    observer.start()

    # 兜底巡检：某些截图工具（沙盒、网络盘、先写临时文件再改名）可能漏事件
    stop = threading.Event()

    def rescan():
        every = max(float(cfg.get("rescan", 6.0)), 1.0)
        while not stop.wait(every):
            try:
                builder.build()
            except Exception as e:
                log(f"[!] 巡检生成失败: {e}")

    threading.Thread(target=rescan, daemon=True).start()

    imgs = collect_images(folder, cfg, builder.out.name)
    set_title(f"shot2ppt 运行中 · {len(imgs)} 页 · 等待新截图")
    log(f"[..] 监控中：{folder}")
    log(f"     已识别 {len(imgs)} 张，排序方式 {cfg.get('sort')}，输出 {builder.out.name}")
    log("     截图存进来就会自动更新 PPT。窗口别关，最小化即可；Ctrl+C 或 停止监控.bat 退出。")

    try:
        while True:
            time.sleep(0.5)
    except KeyboardInterrupt:
        log("[..] 停止监控")
    finally:
        stop.set()
        observer.stop()
        observer.join(timeout=3)
        clear_pidinfo()
        set_title("shot2ppt 已停止")
        log("[..] 已退出，可以关掉这个窗口了")


# ---------------------------------------------------------------- 状态与停止
def fmt_ago(ts):
    try:
        d = max(0.0, time.time() - float(ts))
    except (TypeError, ValueError):
        return "未知"
    if d < 60:
        return f"{int(d)} 秒前"
    if d < 3600:
        return f"{int(d // 60)} 分钟前"
    if d < 86400:
        return f"{d / 3600:.1f} 小时前"
    return f"{d / 86400:.1f} 天前"


def slide_count(path):
    try:
        from pptx import Presentation
        return len(Presentation(str(path)).slides)
    except Exception:
        return None


def cmd_status(cfg, folder, out):
    line = "=" * 66
    info = running_instance()
    last = read_pidinfo()
    print(line)
    if info:
        print(f" 运行状态  运行中（PID {info.get('pid')}，{fmt_ago(info.get('started'))}启动）")
    else:
        print(" 运行状态  未运行")
        if last:
            print(f"           上次启动于 {last.get('started_at', '未知')}")
        print("           双击「启动监控.bat」开始监控。")

    print(f" 监控文件夹 {folder}" + ("" if folder.exists() else "   [还没创建，启动监控时会自动建]"))

    if out.exists():
        st = out.stat()
        n = slide_count(out)
        pages = f"{n} 页 · " if n else ""
        print(f" 输出文件  {out.name}   {pages}{human_size(st.st_size)} · {fmt_ago(st.st_mtime)}更新")
    else:
        print(f" 输出文件  {out.name}   [还没生成]")

    n_img = len(collect_images(folder, cfg, out.name)) if folder.exists() else 0
    print(f" 已识别截图 {n_img} 张   排序 {cfg.get('sort')}   适配 {cfg.get('fit')}"
          f"   页脚 {'开' if cfg.get('caption') else '关'}")
    print(f" 日志文件  {LOG_PATH}")
    print("-" * 66)

    if LOG_PATH.exists():
        try:
            lines = LOG_PATH.read_text(encoding="utf-8", errors="replace").strip().splitlines()
            tail = [l for l in lines if l.strip()][-6:]
            print(" 最近日志")
            for l in tail:
                print("   " + l)
        except OSError:
            pass
    else:
        print(" 还没有日志（从没运行过）")
    print(line)
    return 0


def cmd_stop():
    info = running_instance()
    if not info:
        print("当前没有在运行的监控进程。")
        clear_pidinfo()
        return 0
    pid = info.get("pid")
    print(f"正在停止 PID {pid} ...")
    try:
        if sys.platform == "win32":
            subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"],
                           capture_output=True, timeout=10)
        else:
            os.kill(int(pid), 15)
    except Exception as e:
        print(f"停止失败：{e}")
        return 1
    time.sleep(0.8)
    if pid_alive(pid):
        print("进程仍在运行，可能需要在任务管理器里手动结束。")
        return 1
    clear_pidinfo()
    print("已停止。")
    return 0


# ---------------------------------------------------------------- CLI
def main():
    base = Path(__file__).resolve().parent
    try:                                     # 日志滚动，别让文件无限长
        if LOG_PATH.exists() and LOG_PATH.stat().st_size > 512 * 1024:
            os.replace(LOG_PATH, LOG_PATH.with_name("shot2ppt.log.1"))
    except OSError:
        pass
    ap = argparse.ArgumentParser(description="截图文件夹 -> 自动连续 PPT")
    ap.add_argument("cmd", nargs="?", default="watch",
                    choices=["watch", "build", "info", "status", "stop"])
    ap.add_argument("-f", "--folder", help="截图文件夹")
    ap.add_argument("-o", "--output", help="输出 pptx 路径或文件名")
    ap.add_argument("--sort", choices=["mtime", "name", "ctime"], help="排序方式")
    ap.add_argument("--fit", choices=["contain", "cover"], help="单页适配方式")
    ap.add_argument("--title", help="封面标题（空字符串=无封面）")
    ap.add_argument("--no-caption", action="store_true", help="不显示页脚")
    ap.add_argument("--interval", type=float, help="自动换片秒数")
    ap.add_argument("--open", action="store_true", help="生成后打开")
    ap.add_argument("--config", help="指定配置文件")
    args = ap.parse_args()

    cfg = load_config(base, args.config)
    if args.folder:
        cfg["folder"] = args.folder
    if args.output:
        cfg["output"] = args.output
    if args.sort:
        cfg["sort"] = args.sort
    if args.fit:
        cfg["fit"] = args.fit
    if args.title is not None:
        cfg["title"] = args.title
    if args.no_caption:
        cfg["caption"] = False
    if args.interval is not None:
        cfg["interval"] = args.interval
    if args.open:
        cfg["open_after_build"] = True

    folder = resolve(cfg["folder"], base)
    out = resolve(cfg["output"], folder if not os.path.isabs(str(cfg["output"])) else base)

    if args.cmd == "status":
        return cmd_status(cfg, folder, out)
    if args.cmd == "stop":
        return cmd_stop()

    if args.cmd == "info":
        print(f"配置文件 : {args.config or (base / 'config.json')}")
        print(f"截图文件夹: {folder}  {'[存在]' if folder.exists() else '[不存在]'}")
        print(f"输出文件 : {out}")
        print(f"排序/适配 : {cfg['sort']} / {cfg['fit']}   页脚: {cfg['caption']}")
        if folder.exists():
            imgs = collect_images(folder, cfg, out.name)
            print(f"已识别图片: {len(imgs)} 张")
            for p in imgs[:10]:
                print(f"  - {p.name}")
            if len(imgs) > 10:
                print(f"  ... 其余 {len(imgs)-10} 张")
        return

    folder.mkdir(parents=True, exist_ok=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.suffix.lower() != ".pptx":
        out = out.with_suffix(".pptx")

    builder = Builder(cfg, folder, out)

    if args.cmd == "build":
        if not collect_images(folder, cfg, out.name):
            log(f"[~] {folder} 里没有图片。把截图放进这个文件夹再运行。")
            return
        builder.build(force=True, open_after=args.open)
    else:
        exist = running_instance()
        if exist:
            print(f"[!] 已经在运行了（PID {exist.get('pid')}），不用再开一个。")
            print(f"    监控文件夹: {exist.get('folder')}")
            print("    想看状态就双击「运行状态.bat」；要停就双击「停止监控.bat」。")
            return
        write_pidinfo(folder, out, "watch")
        try:
            builder.build()      # 启动先出一版
            run_watch(builder, folder, cfg)
        finally:
            clear_pidinfo()


if __name__ == "__main__":
    main()
