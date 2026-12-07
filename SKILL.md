---
name: shrinkppt
description: >
  Compress / shrink / 压缩 a .pptx presentation to the smallest size with
  visually-lossless quality, and report where the size comes from (per page,
  per element, per byte). Trigger on: 压缩PPT / 压缩pptx / PPT太大 / PPT瘦身 /
  reduce or shrink presentation file size / make a deck smaller / optimize
  images in a deck / deck too big to email. Downsamples & re-encodes images,
  converts opaque PNG→JPEG, quantizes transparent PNGs, re-encodes embedded
  video/audio, optional font subsetting or full embedded-font stripping, crop-pixel
  discard, strips redundancy. Detects when embedded fonts (not images) are the real
  bloat and offers to strip them (internal-use trade-off).
  Media-only mode (--no-clean) leaves XML untouched (except a paired
  Content_Types/rels rename for PNG→JPEG); the default cleanup mode also edits some
  slide/master XML to discard cropped pixels and drop unused layouts. Output stays a
  standard editable .pptx. Default: replace the source in place, move the original to
  the OS Trash, and leave no process/report/cache files. Cross-platform (macOS / Windows / Linux).
license: MIT
---

# ShrinkPPT · PPT减减肥 — visually-lossless maximum PPTX compression

Compress a .pptx to the smallest size a human can't tell apart, and report where
the size comes from (**page + element + bytes**). It re-encodes each embedded media
part in place (so the deck stays editable) and produces a per-page / per-element
size breakdown.

## When to use
When the user says: compress/shrink PPT, PPT too big, deck too large to send,
"why is this deck so big", 压缩PPT / PPT瘦身 / 发不出去.

## Requirements (hard dependencies)
Must be on `PATH`. The tool checks at startup and prints install commands if missing.

| Tool | macOS | Windows | Linux |
|---|---|---|---|
| ffmpeg (+ffprobe) | `brew install ffmpeg` | `choco install ffmpeg` | `apt install ffmpeg` |
| ImageMagick 7 (`magick`) | `brew install imagemagick` | `choco install imagemagick` | `apt install imagemagick` |
| pngquant | `brew install pngquant` | `choco install pngquant` | `apt install pngquant` |
| Python **Pillow** | `pip install Pillow` | same | same |

**Optional** (missing only disables that feature, never errors):
- `jpegtran` — JPEG lossless optimization (falls back to `magick`)
- `fonttools`/`pyftsubset` — `--subset-fonts`
- LibreOffice — extra render validation pass

Python 3.9+. Uses only stdlib `zipfile` for (un)packing.

## One-shot compress (max, safe defaults)
```bash
python3 scripts/shrinkppt.py <input.pptx> --lang zh
```
- **用户默认工作流（优先于旧的产出目录规则）**：普通“减肥/压缩”请求直接使用上面的命令，
  不加 `--out`、`--keep-original` 或 `--report`。保持源文件的路径和文件名，将原件移入真正的
  系统废纸篓；不创建 `ppt-compression-skill` 输出目录、压缩副本、报告或隐藏缓存。
  校验必需的临时文件只在运行期间存在，完成后不保留。废纸篓不可用则停止，不改存同目录备份。
  仅当用户明确要求保留副本、指定输出目录或保存报告时才使用对应选项。
- **Default = in-place replace, no extra files.** The compressed deck **replaces the
  original** — same filename, same location. The original source is **moved to the OS
  Trash/Recycle Bin** (recoverable, never permanently deleted). The size report is printed
  to the terminal **only** — no `.report.json` / `.report.txt` / process files are written
  unless you pass **`--report`**. This is the intended everyday behavior: run it, the file
  shrinks in place, nothing else is left on disk.
  Use **`--keep-original`** only when you explicitly want the source kept untouched and the
  output written to `<name>.compressed.pptx` instead; passing an explicit `--out DIR` also
  implies keep-original.
- On by default: image downsample (2× retina) + JPEG re-encode, opaque **PNG→JPEG**,
  transparent PNG quantize, video/audio re-encode, and redundancy cleanup
  (crop-pixel discard, drop unused layouts, drop redundant thumbnail).
- **Embedded fonts are NOT touched by default** (see "Embedded fonts" below) — they are
  often the real reason a deck is huge, but stripping them is a cross-machine-display
  trade-off only the user can make. When embedded fonts exceed `--embed-font-warn-mb`
  (default 5 MB), the report prints a notice plus a ready-to-copy `--strip-embedded-fonts`
  command and lets the user decide.
- **What gets modified**: media bytes under `ppt/media` are always rewritten.
  In **default (cleanup) mode**, some XML is also edited — `[Content_Types].xml` and rels
  (PNG→JPEG rename), slide XML (crop-pixel discard removes `<a:srcRect>`), master XML +
  rels (drop unused layouts), and `_rels/.rels` (drop thumbnail). Use **`--no-clean`** for
  media-only compression that leaves XML untouched (bar the PNG→JPEG rename). Either way the
  output is validated to open correctly before it's written.
- **Safety**: writes a temp file → validates it opens (zip integrity + OOXML structure
  + no dangling relationship refs, diffed against the original so pre-existing PowerPoint
  quirks don't cause false rollbacks; plus a LibreOffice render pass if available) →
  only then commits. **If validation fails it discards the temp and errors; the original
  is never touched** (in in-place mode the source is moved to Trash only *after* validation
  passes, so a failed run leaves the original exactly where it was).
- If still large (>10MB) it appends a "biggest remaining" breakdown with page + element + hints.

## Analyze only
```bash
python3 scripts/shrinkppt.py <input.pptx> --analyze-only
```

## Options
| Flag | Default | Meaning |
|---|---|---|
| `--out DIR` | input file's dir | output directory |
| `--lang en\|zh` | en | report language |
| `--report` | off | also write `.report.txt`/`.report.json` (default: terminal only) |
| `--av-codec auto\|hevc\|x264` | auto | video codec (auto: hevc_videotoolbox on macOS, libx264 elsewhere) |
| `--no-repack-formats` | off | disable PNG→JPEG cross-format |
| `--subset-fonts` | off | font subsetting (**destructive**: locks text editing) |
| `--strip-embedded-fonts` | off | **remove all embedded fonts** (`ppt/fonts/*.fntdata` + `embeddedFontLst` + `embedTrueTypeFonts`). Biggest win when a deck embeds full font libraries (e.g. Arial Unicode MS CJK). **Internal use only** — text falls back to system fonts on machines without them. Off by default; the report suggests it when fonts exceed the warn threshold. |
| `--embed-font-warn-mb N` | 5 | when embedded fonts total > N MB, the report prints a notice + ready-to-copy `--strip-embedded-fonts` command |
| `--no-crop` / `--no-drop-layouts` / `--no-strip-fast-save` | (on) | disable a cleanup |
| `--no-clean` | off | disable all cleanup (media compression only) |
| `--jpeg-quality N` | 88 | JPEG quality (85–90 = visually lossless) |
| `--video-crf N` | 23 | video CRF; higher = smaller/lower quality (try 28 for smaller) |
| `--video-max-width N` / `--video-max-height N` | 1920 / 1080 | cap video resolution (never upscales) |
| `--video-fps F` | (keep) | cap video frame rate |
| `--audio-bitrate B` | 128k | audio bitrate |
| `--retina F` | 2.0 | pixel headroom kept when downsampling |
| `--min-save-kb N` | 64 | min saving per file to accept |
| `--still-large-mb N` | 10 | threshold for the residual breakdown |

Video/audio params are **optional overrides** — the one-shot command uses visually-lossless
defaults and never prompts. When video dominates the residual, the report prints a ready-to-copy
command (e.g. `--video-crf 28 --video-max-width 1280`) to shrink it further.

## Embedded fonts — the hidden heavyweight
A deck can be 10×–50× bigger than its images because of **embedded fonts**, not media.
PowerPoint's "File ▸ Options ▸ Save ▸ Embed fonts in the file" packs `ppt/fonts/*.fntdata`
into the deck; when it embeds a **full** library (especially CJK fonts like *Arial Unicode MS*,
which alone is ~12 MB per weight) a single deck balloons to tens of MB while `ppt/media`
stays tiny. **Image compression cannot touch this** — always check the font total when a
deck is surprisingly large (`--analyze-only` prints it when it exceeds the warn threshold).

Two independent levers, both **off by default**:
- **`--strip-embedded-fonts`** — remove the embedded fonts entirely; the deck goes back to
  relying on fonts installed on the opening machine. Largest size win. **Trade-off:** on a
  machine *without* those fonts, affected text falls back to a system font — glyphs change,
  but text content and layout positions stay. Right for **internal** decks where every
  display machine already has the corporate/CJK fonts.
- **`--subset-fonts`** — keep embedding but trim each font to only the glyphs the deck uses.
  Smaller win, keeps cross-machine fidelity, but **locks text editing** (new characters show
  as tofu) and often **can't process `.fntdata`** because PowerPoint obfuscates it (the tool
  detects this and skips, noting it in the report). Prefer this path for an **external** copy.

**The default never strips fonts** — the tool only *notices* a large font total and prints a
copy-paste `--strip-embedded-fonts` command, because the internal-vs-external decision is the
user's to make. (In this skill's origin case a 39 MB deck was 29 MB embedded fonts / 90%;
image compression alone reached 32 MB, stripping fonts reached 3.2 MB.)

## Notes / caveats
- `--subset-fonts` locks text editing (new chars → tofu); default off.
- PNG→JPEG only for **opaque** PNGs; transparent ones go through pngquant.
- Encrypted pptx → clear error (remove password first).
- External-link media / EMF·WMF vector / animated GIF are kept by design (noted in report).
- **Optional cache**: only `--report` writes a hidden `.shrinkppt.json` sidecar with media
  sha256. Existing caches can still be read, but the default creates no cache files.
  Without a cache, avoid repeatedly applying lossy compression to an already-compressed deck.

See `reference.md` for architecture and the pitfalls hardened against.


## OpenCode 适配说明
原文的 mcp__server__tool/Bash/Task 是旧宿主记法。先检查实际工具目录；在 V2 使用对应 shell/subagent/Code Mode 工具，不照抄旧函数。不得通过脚本反向写 Claude；任何云端模型调用须走 HAI proxy。
