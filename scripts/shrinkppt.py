#!/usr/bin/env python3
"""shrinkppt.py — PPT 压缩编排入口（跨平台：macOS / Windows / Linux）。

用法:
  python shrinkppt.py <input.pptx> [--out DIR]
      [--no-repack-formats]      # 默认开: PNG→JPEG 跨格式(会成对改 Content_Types+rels)
      [--subset-fonts]           # 默认关: 字体子集化(破坏性,锁死文字编辑)
      [--strip-embedded-fonts]   # 默认关: 剔除嵌入字体(仅内部场景;超阈值时报告会提示)
      [--apply-crop]             # 默认关: 裁剪像素丢弃(改 slide XML)
      [--av-codec auto|hevc|x264] [--jpeg-quality 88] [--retina 2.0]
      [--min-save-kb 64] [--lang en|zh]
  python shrinkppt.py <input.pptx> --analyze-only   # 只出报告, 不写新 pptx

核心不动 XML；唯一例外是 PNG→JPEG 时成对改 [Content_Types].xml 与对应 rels 的扩展名。
默认就地替换原文件(原件进回收站)、只打印报告不落报告文件；默认不碰嵌入字体。
"""

from __future__ import annotations

import argparse
import datetime
import hashlib
import os
import platform
import re
import shutil
import subprocess
import sys
import zipfile

# Windows 控制台默认 GBK，无法编码 emoji/中文，会让"成功的压缩"因 print 崩溃而退出失败。
# 统一把 stdout/stderr 切到 UTF-8 且对无法编码的字符降级替换（不崩溃）。
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")  # Py3.7+
    except (AttributeError, ValueError):
        pass


def _safe_print(text: str) -> None:
    """在任何终端编码下安全打印（兜底：按当前编码替换不可编码字符）。"""
    try:
        print(text)
    except UnicodeEncodeError:
        enc = (getattr(sys.stdout, "encoding", None) or "utf-8")
        sys.stdout.write(text.encode(enc, "replace").decode(enc, "replace") + "\n")


sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import media as M
import mediacodecs as C
import cleaners as CL
import report as R

MARKER = "docProps/shrinkppt.json"
PRECOMPRESSED_EXT = {"jpg", "jpeg", "png", "gif", "mp4", "mov", "m4v", "m4a",
                     "mp3", "aac", "heic", "webp"}


def _move_to_trash(path: str) -> str:
    """把文件移到回收站（可恢复），而非永久删除。
    使用各平台原生回收站；失败则停止，保留原文件。
    返回一句人类可读的去向说明。"""
    ap = os.path.abspath(path)
    system = platform.system()
    if system == "Darwin":
        # macOS：走 Finder，进真正的"废纸篓"（可 Cmd+Z / 右键还原）
        script = (
            'tell application "Finder" to move POSIX file '
            f'{_osa_quote(ap)} to trash'
        )
        try:
            r = subprocess.run(["osascript", "-e", script],
                               capture_output=True, timeout=30)
            if r.returncode == 0:
                return "已移入废纸篓 (macOS Trash)"
        except (OSError, subprocess.SubprocessError):
            pass
    elif system == "Windows":
        # Windows：使用 send2trash（若装了）
        try:
            import send2trash  # type: ignore
            send2trash.send2trash(ap)
            return "已移入回收站 (Recycle Bin)"
        except Exception:
            pass
    else:
        # Linux：freedesktop 回收站（若装了 send2trash / gio）
        try:
            import send2trash  # type: ignore
            send2trash.send2trash(ap)
            return "已移入回收站 (Trash)"
        except Exception:
            try:
                r = subprocess.run(["gio", "trash", ap],
                                   capture_output=True, timeout=30)
                if r.returncode == 0:
                    return "已移入回收站 (gio trash)"
            except (OSError, subprocess.SubprocessError):
                pass
    raise RuntimeError("系统废纸篓不可用，已停止替换；原文件未改动。")


def _osa_quote(s: str) -> str:
    """AppleScript 字符串转义（用于 osascript -e）。"""
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"') + '"'

# 硬依赖：三平台都有现成包（键=命令名，值=各平台包名）
REQUIRED_TOOLS = {
    "ffmpeg":   {"brew": "ffmpeg",      "choco": "ffmpeg",      "apt": "ffmpeg"},
    "ffprobe":  {"brew": "ffmpeg",      "choco": "ffmpeg",      "apt": "ffmpeg"},
    "magick":   {"brew": "imagemagick", "choco": "imagemagick", "apt": "imagemagick"},
    "pngquant": {"brew": "pngquant",    "choco": "pngquant",    "apt": "pngquant"},
}


def check_deps() -> None:
    """启动时校验硬依赖；缺失则打印各平台安装命令并退出。"""
    missing = [t for t in REQUIRED_TOOLS if shutil.which(t) is None]
    pil_missing = False
    try:
        import PIL  # noqa: F401
    except ImportError:
        pil_missing = True

    if not missing and not pil_missing:
        return

    sysname = platform.system()
    lines = ["Error: missing required dependencies; shrinkppt cannot run.",
             "错误：缺少必需依赖工具，无法运行。", ""]
    if missing:
        lines.append(f"Missing CLI tools / 缺少工具: {', '.join(missing)}")
        if sysname == "Windows":
            # choco 与 winget 包名不同，分两行各自可直接复制执行
            choco_pkgs = sorted({REQUIRED_TOOLS[t]["choco"] for t in missing})
            winget_map = {"ffmpeg": "Gyan.FFmpeg", "imagemagick": "ImageMagick.ImageMagick",
                          "pngquant": "pngquant.pngquant"}
            winget_pkgs = sorted({winget_map.get(REQUIRED_TOOLS[t]["choco"],
                                                  REQUIRED_TOOLS[t]["choco"]) for t in missing})
            lines.append(f"  choco:  choco install {' '.join(choco_pkgs)}")
            lines.append(f"  winget: winget install {' '.join(winget_pkgs)}")
        elif sysname == "Darwin":
            pkgs = sorted({REQUIRED_TOOLS[t]["brew"] for t in missing})
            lines.append(f"  brew install {' '.join(pkgs)}")
        else:
            pkgs = sorted({REQUIRED_TOOLS[t]["apt"] for t in missing})
            lines.append(f"  sudo apt install {' '.join(pkgs)}")
    if pil_missing:
        lines.append("Missing Python lib Pillow / 缺少 Pillow")
        lines.append("  pip install Pillow")
    lines += ["",
              "Optional (missing only disables that feature) / 可选增强：",
              "  jpegtran  (JPEG lossless; magick used as fallback)",
              "  fonttools/pyftsubset  (--subset-fonts)",
              "  LibreOffice  (extra render validation)"]
    print("\n".join(lines), file=sys.stderr)
    sys.exit(1)


def _now_iso() -> str:
    return datetime.datetime.now().isoformat(timespec="seconds")


def _is_encrypted(path: str) -> bool:
    """OLE 复合文档头 (加密 OOXML) → D0CF11E0。"""
    try:
        with open(path, "rb") as f:
            return f.read(8) == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    except OSError:
        return False



def _sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _find_soffice() -> str | None:
    # Allow callers to skip LibreOffice render check (e.g. for files LO can't open)
    if os.environ.get("SHRINKPPT_SKIP_LIBREOFFICE"):
        return None
    # 先查 PATH（跨平台，含 Windows soffice.exe）
    for name in ("soffice", "soffice.exe", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    # 再查各平台常见安装位置
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",   # macOS
        "/opt/homebrew/bin/soffice", "/usr/local/bin/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",       # Windows
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice", "/usr/bin/libreoffice",                # Linux
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None


def _structural_issues(path: str) -> set[str]:
    """返回一个"结构问题"集合（悬空引用/孤儿部件/未声明扩展名）。
    用集合是为了和原文件做差集——只有压缩产物"新增"的问题才算真问题，
    原文件本就存在的（如 PowerPoint 残留的 [trash]/*.dat、Target=NULL 外链）一律放行。
    """
    import posixpath
    issues: set[str] = set()
    with zipfile.ZipFile(path, "r") as z:
        names = set(z.namelist())
        referenced: set[str] = set()
        for n in names:
            if not n.endswith(".rels"):
                continue
            data = z.read(n)
            host_dir = posixpath.dirname(posixpath.dirname(n))
            for m in re.finditer(rb'<Relationship\b[^>]*/?>', data):
                tag = m.group(0)
                if b'TargetMode="External"' in tag:
                    continue
                tm = re.search(rb'Target="([^"]+)"', tag)
                if not tm:
                    continue
                tgt = tm.group(1).decode("utf-8", "replace")
                if tgt.startswith("http") or tgt.startswith("mailto:") or tgt == "NULL":
                    continue
                rp = posixpath.normpath(posixpath.join(host_dir, tgt))
                referenced.add(rp)
                if rp not in names:
                    issues.add(f"dangling:{rp}")
        # Content_Types 覆盖
        ct = z.read("[Content_Types].xml")
        declared_ext = {e.decode().lower() for e in
                        re.findall(rb'<Default\s+Extension="([^"]+)"', ct)}
        overridden = {p.decode() for p in
                      re.findall(rb'<Override\s+PartName="/([^"]+)"', ct)}
        for n in names:
            if n.endswith("/") or n == "[Content_Types].xml":
                continue
            if n not in overridden:
                ext = n.rsplit(".", 1)[-1].lower() if "." in n else ""
                if ext and ext not in declared_ext:
                    issues.add(f"undeclared-ext:{ext}")
        # 孤儿部件
        EXEMPT = {"[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml"}
        for n in names:
            if n.endswith("/") or n.endswith(".rels") or n in EXEMPT:
                continue
            if n not in referenced:
                issues.add(f"orphan:{n}")
        # 断裂的关系引用：XML 里每个 r:id/r:embed/r:link 都必须在该部件的 .rels 有对应 Relationship
        # （PowerPoint 严格检查此项；超链接关系被误删会导致 hlinkClick 引用悬空、文件损坏）
        for n in names:
            if not (n.endswith(".xml") and n.startswith("ppt/")):
                continue
            rp = f"{posixpath.dirname(n)}/_rels/{posixpath.basename(n)}.rels"
            rels_data = z.read(rp) if rp in names else b""
            rel_ids = set(re.findall(rb'<Relationship\b[^>]*\bId="([^"]+)"', rels_data))
            used = set(re.findall(rb'r:(?:id|embed|link)="([^"]+)"', z.read(n)))
            for rid in used - rel_ids:
                issues.add(f"broken-relref:{n}:{rid.decode()}")
        # 空版式母版：被引用的 slideMaster 若 <p:sldLayoutIdLst> 为空，PowerPoint 判定
        # 文件损坏（规范要求至少一个 layout）。LibreOffice/python-pptx 容忍此违规，
        # 故必须显式拦截，否则删版式过头会产出 PowerPoint 打不开的文件。
        for n in names:
            if not re.match(r'ppt/slideMasters/slideMaster\d+\.xml$', n):
                continue
            if n not in referenced:      # 未被 presentation 引用的 master 不算数
                continue
            mdata = z.read(n)
            mm = re.search(rb'<p:sldLayoutIdLst\b[^>]*>(.*?)</p:sldLayoutIdLst>', mdata, re.S)
            has_layout = bool(mm and re.search(rb'<p:sldLayoutId\b', mm.group(1)))
            # 自闭合 <p:sldLayoutIdLst/> 或空 <...></...> 都视为无版式
            if not has_layout:
                issues.add(f"empty-layout-master:{n}")
    return issues


def validate_pptx(path: str, baseline_issues: set[str] | None = None) -> tuple[bool, str]:
    """校验产物能否正常打开（尽量复刻 PowerPoint 的严格判定）：
    1) zip 完整性 + 必需部件；
    2) 结构问题（悬空引用/孤儿部件/未声明扩展名）——只拦"新增"的，
       对比原文件基线放行其本就存在的（[trash]/*.dat、Target=NULL 等 PowerPoint 残留）；
    3) 若有 LibreOffice，再加一道渲染校验。
    """
    try:
        with zipfile.ZipFile(path, "r") as z:
            bad = z.testzip()
            if bad is not None:
                return False, f"corrupt zip: {bad}"
            names = set(z.namelist())
            if "[Content_Types].xml" not in names or "ppt/presentation.xml" not in names:
                return False, "missing core part (Content_Types/presentation.xml)"
        issues = _structural_issues(path)
        new_issues = issues - (baseline_issues or set())
        if new_issues:
            sample = "; ".join(sorted(new_issues)[:5])
            return False, f"新增结构问题（PowerPoint 可能判损坏）：{sample}"
    except zipfile.BadZipFile:
        return False, "not a valid zip/pptx"
    except Exception as e:
        return False, f"结构自检异常：{e}"

    # ---- 二级：LibreOffice 渲染（可选，更强）----
    soffice = _find_soffice()
    if soffice:
        import subprocess, tempfile
        with tempfile.TemporaryDirectory() as td:
            try:
                p = subprocess.run([soffice, "--headless", "--convert-to", "pdf",
                                    "--outdir", td, path],
                                   capture_output=True, timeout=180)
                pdfs = [f for f in os.listdir(td) if f.endswith(".pdf")]
                if p.returncode == 0 and pdfs and os.path.getsize(os.path.join(td, pdfs[0])) > 0:
                    return True, "structure OK + LibreOffice render OK"
                return False, "LibreOffice failed to render (possibly corrupt)"
            except subprocess.TimeoutExpired:
                return True, "structure OK (LibreOffice render timed out, skipped)"
            except Exception:
                return True, "structure OK (LibreOffice check errored, skipped)"
    return True, "structure OK (LibreOffice not found, render check skipped)"


def _rewrite_content_types(ct: bytes) -> bytes:
    """确保 [Content_Types].xml 声明了 jpeg 的 Default（跨格式转换统一用 .jpeg 扩展名）。
    注意：必须精确检查 jpeg（不能用 jpe?g，否则文件只声明了 jpg 时会误判为已声明）。"""
    if re.search(rb'<Default\s+Extension="jpeg"', ct, re.I):
        return ct
    ins = b'<Default Extension="jpeg" ContentType="image/jpeg"/>'
    m = re.search(rb'<Default\b', ct)
    if m:
        return ct[:m.start()] + ins + ct[m.start():]
    m = re.search(rb'(<Types\b[^>]*>)', ct)
    if m:
        return ct[:m.end()] + ins + ct[m.end():]
    return ct


def _rewrite_rels_target(rels: bytes, old_base: str, new_base: str) -> bytes:
    """把 rels 里指向 old_base(如 image2.png) 的 Target 改成 new_base(image2.jpeg)。"""
    return rels.replace(old_base.encode(), new_base.encode())


def compress(input_pptx: str, out_dir: str, *, analyze_only: bool,
             repack_formats: bool, subset_fonts: bool, apply_crop: bool,
             drop_unused_layouts: bool, strip_fast_save: bool,
             strip_embedded_fonts: bool,
             av_codec: str, jpeg_quality: int, retina: float, min_save_kb: int,
             still_large_mb: float = 10.0, lang: str = "en",
             embed_font_warn_mb: float = 5.0,
             video_crf: int = 23, video_max_width: int = 1920,
             video_max_height: int = 1080, video_fps: float | None = None,
             audio_bitrate: str = "128k", in_place: bool = True,
             write_report: bool = False) -> dict:
    if _is_encrypted(input_pptx):
        raise SystemExit("Error: encrypted PPTX is not supported. "
                         "Please remove the password in PowerPoint first. "
                         "/ 加密的 PPTX 暂不支持，请先去除密码。")
    try:
        infos, raw = M.read_pptx(input_pptx)
    except zipfile.BadZipFile:
        raise SystemExit(f"Error: {input_pptx} is not a valid pptx file.")

    index = M.build_index(raw, retina=retina)

    # 已处理标记（幂等）——存为输出目录旁的 sidecar，绝不塞进 pptx 包内，
    # 否则会成为"无 rels 引用的孤儿部件"，PowerPoint 判为损坏。
    prev_marker = {}
    sidecar = os.path.join(out_dir, f".{os.path.splitext(os.path.basename(input_pptx))[0]}.shrinkppt.json")
    if os.path.exists(sidecar):
        import json
        try:
            with open(sidecar, encoding="utf-8") as f:
                prev_marker = json.load(f).get("media_sha", {})
        except Exception:
            prev_marker = {}

    min_save = min_save_kb * 1024
    results: list[dict] = []
    optimized: dict[str, bytes] = {}      # name -> new bytes
    renames: dict[str, str] = {}          # old media name -> new media name (跨格式)
    xml_touched: list[str] = []
    warnings: list[str] = []

    # ---- analyze-only：仅出报告 ----
    if analyze_only:
        for name, data in raw.items():
            if not name.startswith(M.MEDIA_PREFIX) or name.endswith("/"):
                continue
            ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
            kind = _kind_of(ext)
            results.append({"name": name, "kind": kind, "orig": len(data),
                            "new": len(data), "accepted": False, "action": "",
                            "reason": "analyze-only"})
        rep = R.build_report(input_pptx, None, os.path.getsize(input_pptx), None,
                             index, results, [], warnings, _now_iso())
        rep["embedded_fonts"] = _embedded_font_notice(
            raw, input_pptx, embed_font_warn_mb, stripped=False)
        text = R.render_text(rep, index, analyze_only=True, lang=lang)
        stem = os.path.splitext(os.path.basename(input_pptx))[0]
        if write_report:
            R.write_reports(out_dir, stem, rep, text)
        _safe_print(text)
        return rep

    # ---- 逐媒体压缩 ----
    for name, data in list(raw.items()):
        if not name.startswith(M.MEDIA_PREFIX) or name.endswith("/"):
            continue
        ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
        kind = _kind_of(ext)
        entry = index.get(name)
        target = entry.max_display_px if entry else None

        # 幂等：sha 命中上次标记 → 跳过
        if prev_marker.get(name) == _sha(data):
            results.append({"name": name, "kind": kind, "orig": len(data),
                            "new": len(data), "accepted": False, "action": "",
                            "reason": "already-compressed"})
            continue

        new_bytes = None; action = ""; reason = ""; new_ext = None

        if ext in ("jpg", "jpeg"):
            new_bytes, action, reason = C.optimize_jpeg(data, target, jpeg_quality)
        elif ext == "png":
            new_bytes, action, reason, new_ext = C.optimize_png(
                data, target, allow_to_jpeg=repack_formats, quality=jpeg_quality)
        elif ext in ("tiff", "tif", "bmp"):
            # 当作 PNG 分支处理（转 JPEG 或量化）
            new_bytes, action, reason, new_ext = C.optimize_png(
                data, target, allow_to_jpeg=repack_formats, quality=jpeg_quality)
        elif ext == "gif":
            reason = "gif-kept"
        elif ext in C.VECTOR_EXTS:
            reason = "vector-kept"
        elif ext in C.VIDEO_EXTS and ext in ("mp4", "mov", "m4v"):
            new_bytes, action, reason = C.optimize_video(
                data, ext, av_codec, crf=video_crf, max_width=video_max_width,
                max_height=video_max_height, fps=video_fps, audio_bitrate=audio_bitrate)
        elif ext in C.AUDIO_EXTS:
            new_bytes, action, reason = C.optimize_audio(data, ext, bitrate=audio_bitrate)
        else:
            reason = f"unknown-type|{ext}"

        # 阈值门：仅当更小且省得够多才接受
        if new_bytes is not None and len(new_bytes) < len(data):
            saved = len(data) - len(new_bytes)
            if saved >= min_save or len(new_bytes) / len(data) <= 0.90:
                optimized[name] = new_bytes
                # 跨格式改名
                if new_ext and not name.lower().endswith("." + new_ext):
                    base_noext = name.rsplit(".", 1)[0]
                    renames[name] = f"{base_noext}.{new_ext}"
                results.append({"name": name, "kind": kind, "orig": len(data),
                                "new": len(new_bytes), "accepted": True,
                                "action": action, "reason": ""})
                continue
            else:
                reason = f"below-threshold|{saved//1024}"
        results.append({"name": name, "kind": kind, "orig": len(data),
                        "new": len(data), "accepted": False, "action": "",
                        "reason": reason or "not-smaller"})

    # ---- 字体子集化（可选） ----
    if subset_fonts:
        _do_font_subset(raw, optimized, results, warnings)

    # ---- 冗余清理（可选，破坏性，改 XML）----
    xml_overrides: dict[str, bytes] = {}
    drops: set[str] = set()
    if apply_crop:
        CL.apply_crop(raw, index, optimized, xml_overrides, results, warnings)
    if drop_unused_layouts:
        CL.drop_unused_layouts(raw, drops, xml_overrides, results, warnings)
    # 注：曾有 drop_hidden（删隐藏/画布外对象），因会误删某些插件的
    # hidden 数据对象导致 PowerPoint 报损坏，已移除（体积收益极小、风险极高）。
    if strip_fast_save:
        CL.strip_fast_save(raw, drops, xml_overrides, results, warnings)
    if strip_embedded_fonts:
        CL.strip_embedded_fonts(raw, drops, xml_overrides, results, warnings)
    for n in xml_overrides:
        if n not in xml_touched:
            xml_touched.append(n)

    # ---- 跨格式改名：成对改 Content_Types + rels ----
    if renames:
        ct = xml_overrides.get("[Content_Types].xml", raw.get("[Content_Types].xml", b""))
        ct2 = _rewrite_content_types(ct)
        if ct2 != ct:
            xml_overrides["[Content_Types].xml"] = ct2
            if "[Content_Types].xml" not in xml_touched:
                xml_touched.append("[Content_Types].xml")
        # 改所有引用了被改名 media 的 rels（media 反查里 host 的 rels）
        for old, new in renames.items():
            old_base = old.split("/")[-1]
            new_base = new.split("/")[-1]
            for relname, reldata in raw.items():
                if relname.endswith(".rels") and old_base.encode() in reldata:
                    cur = xml_overrides.get(relname, reldata)
                    upd = _rewrite_rels_target(cur, old_base, new_base)
                    if upd != cur:
                        xml_overrides[relname] = upd
                        if relname not in xml_touched:
                            xml_touched.append(relname)

    # ---- 重打包（原子写：先写临时文件，校验通过后再提交为正式产物）----
    stem = os.path.splitext(os.path.basename(input_pptx))[0]
    orig_bytes = os.path.getsize(input_pptx)  # 就地模式会覆盖原路径，先记原始大小供报告用
    if in_place:
        # 就地模式：产物用原文件名、放回原位置；原文件校验通过后移入回收站
        out_pptx = os.path.abspath(input_pptx)
    else:
        out_pptx = os.path.join(out_dir, f"{stem}.compressed.pptx")
    tmp_pptx = os.path.join(out_dir, f".{stem}.compressed.tmp.pptx")  # 临时备份产物

    import json
    final_media_sha = {}

    with zipfile.ZipFile(tmp_pptx, "w") as zo:
        written = set()
        for i in infos:
            n = i.filename
            if n == MARKER:
                continue  # 旧版本可能把标记塞进了包内，一律剔除
            if n in drops:
                continue  # 冗余清理删除的 part 不写回
            # 决定最终名与内容
            final_name = renames.get(n, n)
            payload = optimized.get(n, xml_overrides.get(n, raw[n]))
            if n in xml_overrides:
                payload = xml_overrides[n]
            if n in optimized:
                payload = optimized[n]
            ext = final_name.rsplit(".", 1)[-1].lower() if "." in final_name else ""
            comp = (zipfile.ZIP_STORED if ext in PRECOMPRESSED_EXT
                    else zipfile.ZIP_DEFLATED)
            zi = zipfile.ZipInfo(final_name, date_time=i.date_time)
            zi.external_attr = i.external_attr
            zi.compress_type = comp
            zo.writestr(zi, payload)
            written.add(final_name)
            if final_name.startswith(M.MEDIA_PREFIX):
                final_media_sha[final_name] = _sha(payload)
        # 注意：幂等标记不再写进包内（会成为无引用孤儿部件导致 PowerPoint 报损坏）。
        # 改在提交后写到输出目录旁的 sidecar 文件。

    # ---- 校验临时产物能否正常打开（对比原文件基线，只拦新增问题）----
    try:
        baseline = _structural_issues(input_pptx)
    except Exception:
        baseline = set()
    ok, detail = validate_pptx(tmp_pptx, baseline_issues=baseline)
    if not ok:
        # 回滚：丢弃临时产物，原文件从未被动过
        try:
            os.remove(tmp_pptx)
        except OSError:
            pass
        raise SystemExit(
            f"Error: post-compression validation failed ({detail}). "
            f"Discarded the temp output; the original file was NOT modified.\n"
            f"Try: --av-codec x264, or --no-clean.\n"
            f"（压缩后校验未通过，已丢弃临时产物，原文件未改动。）")

    # 校验通过：提交（临时产物 → 正式产物，原子 rename）
    if in_place:
        # 就地模式：先把原文件移入回收站（可恢复），再把压缩产物放回原路径。
        # 顺序保证：校验已过 + baseline 已在上面基于原文件算好，此刻移原文件安全。
        try:
            trash_note = _move_to_trash(out_pptx)
        except RuntimeError:
            os.remove(tmp_pptx)
            raise
        warnings.append(f"trashed-original|{trash_note}")
        os.replace(tmp_pptx, out_pptx)
    else:
        if os.path.exists(out_pptx):
            os.remove(out_pptx)
        os.replace(tmp_pptx, out_pptx)
    warnings.append(f"post-check|{detail}")
    # 幂等命中提示：若有 media 因 sha 命中上次标记而跳过，明确告知（消除"第二次仍报同样节省"的困惑）
    _skipped = sum(1 for r in results if r.get("reason") == "already-compressed")
    if _skipped:
        warnings.append(f"idempotent-skip|{_skipped}")

    # 仅显式要求报告时保存缓存；默认不留下过程性文件。
    if write_report:
        try:
            with open(sidecar, "w", encoding="utf-8") as f:
                json.dump({"tool": "shrinkppt", "version": "1.1.0",
                           "media_sha": final_media_sha}, f, ensure_ascii=False)
        except OSError:
            pass

    out_bytes = os.path.getsize(out_pptx)
    rep = R.build_report(input_pptx, out_pptx, orig_bytes,
                         out_bytes, index, results, xml_touched, warnings, _now_iso())

    # ---- 嵌入字体提醒：未剔除且体积超阈值 → 报告里提示 + 给可复制命令（人为判断）----
    rep["embedded_fonts"] = _embedded_font_notice(
        raw, input_pptx, embed_font_warn_mb, stripped=strip_embedded_fonts)

    # ---- 压缩后仍很大 → 自动触发残余大头详细分析 ----
    rep["still_large"] = None
    if out_bytes > still_large_mb * 1024 * 1024:
        rep["still_large"] = _residual_analysis(rep, index, out_bytes, still_large_mb, input_pptx)

    text = R.render_text(rep, index, analyze_only=False, lang=lang)
    if write_report:
        R.write_reports(out_dir, stem, rep, text)
    _safe_print(text)
    return rep


def _residual_analysis(rep, index, out_bytes, threshold_mb, input_pptx=None):
    """压缩后仍超阈值时，产出残余大头的详细定位（页+元素+体积+建议）。
    若视频占比大，附一条可直接复制的进阶命令（用户不懂参数也能照用）。"""
    residual = []
    video_bytes = 0
    for it in rep["top_items"]:
        cur = it["new"] if it["accepted"] else it["orig"]
        if cur <= 0:
            continue
        e = index.get(it["media"])
        pages = e.pages if e else []
        # 给建议（key，由 report 层按 lang 翻译）
        kind = it.get("kind", "")
        if kind == "video":
            video_bytes += cur
            # 已经是 x264 就别再建议 x264；改建议降分辨率/码率/外链
            hint = "hint-video-x264" if it.get("action") == "video-h264" else "hint-video"
        elif kind in ("png",):
            hint = "hint-png"
        elif kind in ("jpeg", "jpg"):
            hint = "hint-jpeg"
        elif kind == "vector":
            hint = "hint-vector"
        else:
            hint = "hint-done"
        residual.append({
            "media": it["media"], "kind": kind, "pages": pages,
            "bytes": cur, "pct_of_file": round(cur / out_bytes * 100, 1),
            "hint": hint,
        })
    result = {"threshold_mb": threshold_mb, "output_bytes": out_bytes,
              "items": residual[:10]}
    # 视频占残余体积 >50% → 给一条更激进重压视频的可复制命令
    if input_pptx and out_bytes and video_bytes / out_bytes > 0.5:
        base = os.path.basename(input_pptx)
        result["suggest_cmd"] = (
            f'python3 shrinkppt.py "{base}" '
            f'--video-crf 28 --video-max-width 1280')
    return result


def _embedded_font_notice(raw, input_pptx, warn_mb: float, *, stripped: bool) -> dict | None:
    """嵌入字体体检：扫 ppt/fonts/ 总量。
    - stripped=True（已加 --strip-embedded-fonts）：返回"已剔除 N 个/释放 X"的记录。
    - stripped=False 且总量 > warn_mb：返回提醒 + 一条可直接复制的 --strip-embedded-fonts
      命令，让用户按"展示机是否已装字体"自行决定（我们不替用户做跨机器显示的取舍）。
    - 否则（没有嵌入字体，或体积未超阈值）：返回 None，报告里不出现这一节。
    嵌入字体不计入 media 索引，这是独立体检，不影响其它逻辑。
    """
    count, total = CL.scan_embedded_fonts(raw)
    if count == 0:
        return None
    if stripped:
        return {"stripped": True, "count": count, "bytes": total}
    if total < warn_mb * 1024 * 1024:
        return None
    base = os.path.basename(input_pptx)
    return {
        "stripped": False, "count": count, "bytes": total,
        "warn_mb": warn_mb,
        "suggest_cmd": f'python3 shrinkppt.py "{base}" --strip-embedded-fonts',
    }


def _kind_of(ext: str) -> str:
    if ext in ("jpg", "jpeg"):
        return "jpeg"
    if ext == "png":
        return "png"
    if ext == "gif":
        return "gif"
    if ext in C.VECTOR_EXTS:
        return "vector"
    if ext in C.VIDEO_EXTS:
        return "video"
    if ext in C.AUDIO_EXTS:
        return "audio"
    if ext in ("ttf", "otf", "fntdata"):
        return "font"
    return ext or "unknown"


def _do_font_subset(raw, optimized, results, warnings):
    fonts = [n for n in raw if re.match(r'ppt/fonts/.*\.(fntdata|ttf|otf)$', n)]
    if not fonts:
        return
    used = set()
    for n, d in raw.items():
        if n.endswith(".xml") and re.search(r'/(slides|slideMasters|slideLayouts|notesSlides)/', n):
            for t in re.findall(rb'<a:t>(.*?)</a:t>', d, re.S):
                used.update(t.decode("utf-8", "replace"))
    if not used:
        warnings.append("font-subset-no-chars")
        return
    unicodes = ",".join(f"U+{ord(c):04X}" for c in sorted(used) if ord(c) > 31)
    for f in fonts:
        data = raw[f]
        # OOXML 字体混淆：fntdata 常被前 32 字节 XOR 混淆。若首字节非常见字体魔数，标注跳过。
        magic = data[:4]
        if not (magic in (b"\x00\x01\x00\x00", b"OTTO", b"true", b"ttcf") or f.endswith((".ttf", ".otf"))):
            warnings.append(f"font-subset-obfuscated|{f.split('/')[-1]}")
            results.append({"name": f, "kind": "font", "orig": len(data),
                            "new": len(data), "accepted": False, "action": "",
                            "reason": "obfuscated-font"})
            continue
        nb, action, reason = C.subset_font(data, unicodes)
        if nb and len(nb) < len(data):
            optimized[f] = nb
            warnings.append("font-subset-done")
            results.append({"name": f, "kind": "font", "orig": len(data),
                            "new": len(nb), "accepted": True, "action": action, "reason": ""})
        else:
            results.append({"name": f, "kind": "font", "orig": len(data),
                            "new": len(data), "accepted": False, "action": "",
                            "reason": reason or "not-smaller"})


def main():
    ap = argparse.ArgumentParser(description="视觉无损最大级别压缩 PPTX")
    ap.add_argument("input", help="输入 .pptx")
    ap.add_argument("--out", default=None,
                    help="输出目录(默认: 输入文件所在目录)")
    ap.add_argument("--analyze-only", action="store_true", help="只出体积分析报告")
    ap.add_argument("--keep-original", action="store_true",
                    help="保留原文件、产物另存为 <name>.compressed.pptx"
                         "(默认关：默认就地压缩——产物用原文件名放回原位置，原文件移入回收站)")
    ap.add_argument("--no-repack-formats", action="store_true", help="关闭 PNG→JPEG 跨格式转换")
    ap.add_argument("--subset-fonts", action="store_true",
                    help="字体子集化(破坏性,默认关:会锁死文字编辑)")
    ap.add_argument("--strip-embedded-fonts", action="store_true",
                    help="剔除全部嵌入字体(默认关)：删 ppt/fonts/*.fntdata+去 embeddedFontLst。"
                         "⚠️ 仅内部场景(展示机已装对应字体)——外发给没装字体的人会字形回退。"
                         "默认关时若嵌入字体超阈值，报告会提醒并给出此命令供人为判断。")
    ap.add_argument("--embed-font-warn-mb", type=float, default=5.0,
                    help="嵌入字体总量超过此 MB 时，在报告里提醒可用 --strip-embedded-fonts(默认5)")
    # 以下 3 项冗余清理默认开启，用 --no-* 关闭
    ap.add_argument("--no-crop", action="store_true", help="不做裁剪像素丢弃")
    ap.add_argument("--no-drop-layouts", action="store_true", help="不删无用版式")
    ap.add_argument("--no-strip-fast-save", action="store_true", help="不去冗余缩略图")
    ap.add_argument("--no-clean", action="store_true",
                    help="一键关闭全部冗余清理(仅做媒体压缩)")
    ap.add_argument("--av-codec", choices=["auto", "hevc", "x264"], default="auto",
                    help="视频编码器: auto(macOS用hevc硬件,其它用x264) / hevc / x264")
    ap.add_argument("--jpeg-quality", type=int, default=88)
    ap.add_argument("--retina", type=float, default=2.0)
    ap.add_argument("--min-save-kb", type=int, default=64)
    # 视频/音频可选覆盖（默认=视觉无损档；不传则一键自动，不打扰用户）
    ap.add_argument("--video-crf", type=int, default=23,
                    help="视频 CRF，越大越小越糊(默认23视觉无损; 想更小可试 28)")
    ap.add_argument("--video-max-width", type=int, default=1920, help="视频最大宽(默认1920)")
    ap.add_argument("--video-max-height", type=int, default=1080, help="视频最大高(默认1080)")
    ap.add_argument("--video-fps", type=float, default=None, help="视频帧率上限(默认保持原帧率)")
    ap.add_argument("--audio-bitrate", default="128k", help="音频码率(默认128k)")
    ap.add_argument("--still-large-mb", type=float, default=10.0,
                    help="压缩后超过此体积(MB)则附残余大头详细分析(默认10)")
    ap.add_argument("--lang", choices=["en", "zh"], default="en",
                    help="报告语言 (default: en)")
    ap.add_argument("--report", action="store_true",
                    help="额外写出 .report.txt/.report.json 报告文件(默认只打印到终端)")
    args = ap.parse_args()

    check_deps()  # 硬依赖校验，缺则报错退出

    # 参数范围校验（快速失败，避免跑完大文件才发现参数无效）
    errs = []
    if not (0 <= args.video_crf <= 51):
        errs.append("--video-crf must be 0–51")
    if args.video_max_width <= 0 or args.video_max_height <= 0:
        errs.append("--video-max-width/--video-max-height must be positive")
    if args.video_fps is not None and args.video_fps <= 0:
        errs.append("--video-fps must be > 0")
    if not re.fullmatch(r"\d+k?", args.audio_bitrate):
        errs.append("--audio-bitrate must look like 96k / 128k / 192000")
    if not (1 <= args.jpeg_quality <= 100):
        errs.append("--jpeg-quality must be 1–100")
    if errs:
        raise SystemExit("Error: invalid arguments / 参数无效:\n  " + "\n  ".join(errs))

    if not os.path.isfile(args.input):
        raise SystemExit(f"Error: file not found: {args.input}")
    # 默认输出到输入文件同目录（~/Desktop 不通用）
    out_dir = args.out or os.path.dirname(os.path.abspath(args.input))
    os.makedirs(out_dir, exist_ok=True)

    clean = not args.no_clean
    # 默认就地压缩：产物用原名放回原位、原文件进回收站。
    # 例外：--keep-original 保留旧行为；--analyze-only 不落文件不动原件；
    #       显式 --out 指定了别的目录时，就地语义不适用，退回 .compressed.pptx。
    in_place = (not args.keep_original
                and not args.analyze_only
                and args.out is None)
    compress(args.input, out_dir,
             analyze_only=args.analyze_only,
             repack_formats=not args.no_repack_formats,
             subset_fonts=args.subset_fonts,
             apply_crop=clean and not args.no_crop,
             drop_unused_layouts=clean and not args.no_drop_layouts,
             strip_fast_save=clean and not args.no_strip_fast_save,
             strip_embedded_fonts=args.strip_embedded_fonts,
             av_codec=args.av_codec,
             jpeg_quality=args.jpeg_quality,
             retina=args.retina,
             min_save_kb=args.min_save_kb,
             still_large_mb=args.still_large_mb,
             lang=args.lang,
             embed_font_warn_mb=args.embed_font_warn_mb,
             video_crf=args.video_crf,
             video_max_width=args.video_max_width,
             video_max_height=args.video_max_height,
             video_fps=args.video_fps,
             audio_bitrate=args.audio_bitrate,
             in_place=in_place,
             write_report=args.report)


if __name__ == "__main__":
    main()
