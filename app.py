from __future__ import annotations

import asyncio
import warnings

warnings.filterwarnings("ignore", category=DeprecationWarning)

import cgi
import json
import os
import posixpath
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import uuid
import wave
import zipfile
from dataclasses import dataclass
from html import escape
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib import request
from xml.etree import ElementTree as ET

from PIL import Image, ImageChops, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parent
STATIC_DIR = ROOT / "static"
DATA_DIR = ROOT / "data"
UPLOAD_DIR = DATA_DIR / "uploads"
JOB_DIR = DATA_DIR / "jobs"
VENDOR_DIR = ROOT / "vendor"
_POWERPOINT_STATUS: tuple[bool, str] | None = None

if VENDOR_DIR.exists():
    sys.path.insert(0, str(VENDOR_DIR))

CONTENT_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".png": "image/png",
    ".wav": "audio/wav",
    ".mp4": "video/mp4",
    ".webm": "video/webm",
}

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

VOICE_PRESETS = {
    "female_friendly": {
        "label": "女生 · 亲切",
        "edge": "zh-CN-XiaoxiaoNeural",
        "azure": "zh-CN-XiaoxiaoNeural",
        "sapi": "Microsoft Huihui",
        "style": "chat",
        "pitch": "+1Hz",
    },
    "female_mature": {
        "label": "女生 · 成熟",
        "edge": "zh-CN-XiaoyiNeural",
        "azure": "zh-CN-XiaoyiNeural",
        "sapi": "Microsoft Huihui",
        "style": "newscast",
        "pitch": "-1Hz",
    },
    "male_friendly": {
        "label": "男生 · 亲切",
        "edge": "zh-CN-YunxiNeural",
        "azure": "zh-CN-YunxiNeural",
        "sapi": "Microsoft Zira",
        "style": "chat",
        "pitch": "+0Hz",
    },
    "male_mature": {
        "label": "男生 · 成熟",
        "edge": "zh-CN-YunyangNeural",
        "azure": "zh-CN-YunyangNeural",
        "sapi": "Microsoft Zira",
        "style": "newscast",
        "pitch": "-1Hz",
    },
}

DEFAULT_VOICE_OPTIONS = {"voice": "female_friendly", "rate": 0}
DEFAULT_SUBTITLE_OPTIONS = {
    "background": "#1f2937",
    "opacity": 72,
    "text_color": "#ffffff",
    "font_size": 34,
    "font_family": "yahei",
}


@dataclass
class Slide:
    index: int
    title: str
    body_text: str
    notes: str
    preview: str
    duration: float
    cues: list[dict[str, Any]]


def ensure_dirs() -> None:
    for path in (STATIC_DIR, DATA_DIR, UPLOAD_DIR, JOB_DIR):
        path.mkdir(parents=True, exist_ok=True)


def json_response(handler: SimpleHTTPRequestHandler, payload: Any, status: int = 200) -> None:
    body = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def text_from_xml(xml_bytes: bytes) -> str:
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return ""
    parts = []
    for node in root.findall(".//a:t", NS):
        if node.text:
            parts.append(node.text.strip())
    return normalize_text(" ".join(part for part in parts if part))


def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def clean_notes_text(value: str, slide_index: int) -> str:
    text = normalize_text(value)
    if not text:
        return ""
    escaped_index = re.escape(str(slide_index))
    patterns = [
        rf"\s+第\s*{escaped_index}\s*页\s*$",
        rf"\s+Slide\s*{escaped_index}\s*$",
        rf"\s+{escaped_index}\s*$",
    ]
    for pattern in patterns:
        text = re.sub(pattern, "", text, flags=re.IGNORECASE).strip()
    return text


def readable_powerpoint_error(raw: str) -> str:
    text = normalize_text(raw)
    if not text:
        return "PowerPoint 自动化启动失败。"
    if "�" in text:
        return "PowerPoint 自动化不可用：当前登录会话无法启动 PowerPoint COM。"
    markers = [
        "80070520",
        "91493441-5A91-11CF-8700-00AA0060263B",
        "PowerPoint.Application",
        "ApplicationClass",
        "COM",
        "CLSID",
    ]
    if any(marker in text for marker in markers):
        return "PowerPoint 自动化不可用：当前登录会话无法启动 PowerPoint COM。请先手动打开 PowerPoint 并完成登录/激活，或安装 LibreOffice 用于真实页面导出。"
    if "New-Object" in text:
        return "PowerPoint 自动化不可用：未能创建 PowerPoint.Application。请确认已安装桌面版 PowerPoint，或安装 LibreOffice。"
    if len(text) > 160:
        text = text[:160] + "..."
    return text


def readable_export_error(raw: str) -> str:
    text = normalize_text(raw)
    if not text:
        return ""
    if any(marker in text for marker in ["Traceback", "DisposedException", "Binary URP bridge", "AppData\\Local\\Temp"]):
        return "LibreOffice 未能稳定逐页导出真实页面。"
    if "�" in text:
        text = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff：:，。,、. _\\/\-]+", "", text)
    if len(text) > 120:
        return "真实页面导出工具返回了不可用结果。"
    text = text.replace("UNO 导出失败：", "UNO 导出失败：")
    return text


def split_sentences(text: str) -> list[str]:
    text = normalize_text(text)
    if not text:
        return []
    parts = re.split(r"(?<=[。！？!?；;])\s*|(?<=[.])\s+", text)
    return [part.strip() for part in parts if part.strip()]


def estimate_duration(text: str, min_seconds: float = 2.2) -> float:
    chinese_chars = len(re.findall(r"[\u4e00-\u9fff]", text))
    latin_words = len(re.findall(r"[A-Za-z0-9]+", text))
    seconds = chinese_chars / 4.6 + latin_words / 2.6 + 0.8
    return round(max(min_seconds, seconds), 2)


def build_cues(text: str, total_duration: float) -> list[dict[str, Any]]:
    sentences = split_sentences(text)
    if not sentences:
        return []
    weights = [max(1, len(sentence)) for sentence in sentences]
    total_weight = sum(weights)
    cursor = 0.0
    cues = []
    for sentence, weight in zip(sentences, weights):
        duration = max(1.2, total_duration * weight / total_weight)
        start = cursor
        end = min(total_duration, cursor + duration)
        cues.append({"start": round(start, 2), "end": round(end, 2), "text": sentence})
        cursor = end
    if cues:
        cues[-1]["end"] = round(total_duration, 2)
    return cues


def resolve_target(base: str, target: str) -> str:
    base_dir = posixpath.dirname(base)
    return posixpath.normpath(posixpath.join(base_dir, target)).lstrip("/")


def rel_map(zf: zipfile.ZipFile, rels_name: str) -> dict[str, tuple[str, str]]:
    if rels_name not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rels_name))
    result = {}
    for rel in root.findall(".//rel:Relationship", NS):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        rel_type = rel.attrib.get("Type", "")
        if rid and target:
            result[rid] = (target, rel_type)
    return result


def slide_paths(zf: zipfile.ZipFile) -> list[str]:
    pres = ET.fromstring(zf.read("ppt/presentation.xml"))
    rels = rel_map(zf, "ppt/_rels/presentation.xml.rels")
    paths = []
    for slide_id in pres.findall(".//p:sldIdLst/p:sldId", NS):
        rid = slide_id.attrib.get(f"{{{NS['r']}}}id")
        if rid and rid in rels:
            target, _ = rels[rid]
            paths.append(resolve_target("ppt/presentation.xml", target))
    return paths


def notes_for_slide(zf: zipfile.ZipFile, slide_path: str) -> str:
    rels_name = f"{Path(slide_path).parent.as_posix()}/_rels/{Path(slide_path).name}.rels"
    for target, rel_type in rel_map(zf, rels_name).values():
        if rel_type.endswith("/notesSlide"):
            notes_path = resolve_target(slide_path, target)
            if notes_path in zf.namelist():
                return text_from_xml(zf.read(notes_path))
    return ""


def parse_pptx(pptx_path: Path) -> list[dict[str, str]]:
    with zipfile.ZipFile(pptx_path) as zf:
        slides = []
        for index, slide_path in enumerate(slide_paths(zf), start=1):
            body = text_from_xml(zf.read(slide_path)) if slide_path in zf.namelist() else ""
            notes = clean_notes_text(notes_for_slide(zf, slide_path), index)
            title = split_sentences(body)[0][:42] if body else f"第 {index} 页"
            slides.append({"index": index, "title": title, "body_text": body, "notes": notes})
        return slides


def font(size: int, family: str = "yahei") -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    font_sets = {
        "yahei": ["C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc"],
        "simhei": ["C:/Windows/Fonts/simhei.ttf"],
        "simsun": ["C:/Windows/Fonts/simsun.ttc"],
        "kaiti": ["C:/Windows/Fonts/simkai.ttf"],
        "arial": ["C:/Windows/Fonts/arial.ttf"],
    }
    candidates = font_sets.get(family, font_sets["yahei"]) + font_sets["yahei"] + font_sets["arial"]
    for candidate in candidates:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size=size)
    return ImageFont.load_default()


def wrap_text(draw: ImageDraw.ImageDraw, text: str, font_obj: ImageFont.ImageFont, width: int) -> list[str]:
    lines: list[str] = []
    current = ""
    for char in text:
        probe = current + char
        bbox = draw.textbbox((0, 0), probe, font=font_obj)
        if bbox[2] - bbox[0] <= width:
            current = probe
        else:
            if current:
                lines.append(current)
            current = char
    if current:
        lines.append(current)
    return lines


def create_preview(job_id: str, slide: dict[str, str], out_dir: Path) -> str:
    width, height = 1280, 720
    image = Image.new("RGB", (width, height), "#f8fafc")
    draw = ImageDraw.Draw(image)
    title_font = font(42)
    body_font = font(26)
    caption_font = font(28)

    draw.rectangle((0, 0, width, 86), fill="#0f172a")
    draw.text((46, 24), slide["title"] or f"第 {slide['index']} 页", fill="#ffffff", font=title_font)
    draw.text((46, 118), f"Slide {slide['index']}", fill="#2563eb", font=body_font)

    body = slide["body_text"] or "未检测到页面文字。实际生产导出会优先使用 PowerPoint/LibreOffice 渲染真实页面。"
    y = 174
    for line in wrap_text(draw, body[:360], body_font, width - 96)[:10]:
        draw.text((46, y), line, fill="#1e293b", font=body_font)
        y += 38

    caption = slide["notes"] or "这一页没有检测到演讲稿，请在 PPT 备注区添加逐页讲稿。"
    draw.rounded_rectangle((70, height - 108, width - 70, height - 34), radius=12, fill="#111827")
    caption_line = wrap_text(draw, caption[:90], caption_font, width - 180)[:1]
    draw.text((94, height - 88), caption_line[0] if caption_line else "", fill="#ffffff", font=caption_font)

    preview_path = out_dir / f"slide-{slide['index']:03}.png"
    image.save(preview_path)
    return f"/data/jobs/{job_id}/{preview_path.name}"


def powerpoint_com_status() -> tuple[bool, str]:
    global _POWERPOINT_STATUS
    if _POWERPOINT_STATUS is not None:
        return _POWERPOINT_STATUS
    if not sys.platform.startswith("win") or not shutil.which("powershell"):
        _POWERPOINT_STATUS = (False, "当前环境不是 Windows PowerShell 自动化环境。")
        return _POWERPOINT_STATUS
    script = """
$ErrorActionPreference = "Stop"
$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Quit()
""".strip()
    script_file = Path(tempfile.gettempdir()) / f"ppt_video_detect_{uuid.uuid4().hex}.ps1"
    try:
        script_file.write_text(script, encoding="utf-8-sig")
        result = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script_file)],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=10,
        )
        if result.returncode == 0:
            _POWERPOINT_STATUS = (True, "")
        else:
            reason = readable_powerpoint_error(result.stderr or result.stdout)
            _POWERPOINT_STATUS = (False, reason)
    except (subprocess.SubprocessError, OSError) as exc:
        _POWERPOINT_STATUS = (False, str(exc))
    finally:
        try:
            script_file.unlink(missing_ok=True)
        except OSError:
            pass
    return _POWERPOINT_STATUS


def try_export_powerpoint_previews(pptx_path: Path, job_id: str, out_dir: Path, expected_count: int) -> tuple[bool, str]:
    if not sys.platform.startswith("win") or not shutil.which("powershell"):
        return False, "当前环境不是 Windows PowerShell 自动化环境。"
    temp_out = Path(tempfile.gettempdir()) / f"ppt_video_export_{job_id}"
    temp_out.mkdir(parents=True, exist_ok=True)
    script_file = Path(tempfile.gettempdir()) / f"ppt_video_export_{job_id}.ps1"
    script = f"""
$ErrorActionPreference = "Stop"
$ppt = New-Object -ComObject PowerPoint.Application
$presentation = $ppt.Presentations.Open(@'
{pptx_path.resolve()}
'@, $true, $true, $false)
$presentation.Export(@'
{temp_out}
'@, "PNG", 1280, 720)
$presentation.Close()
$ppt.Quit()
""".strip()
    try:
        script_file.write_text(script, encoding="utf-8-sig")
        result = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script_file)],
            check=False,
            timeout=180,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if result.returncode != 0:
            reason = readable_powerpoint_error((result.stderr or "") + " " + (result.stdout or ""))
            return False, reason or "PowerPoint 页面导出命令执行失败。"
        exported = sorted(temp_out.glob("*.PNG")) + sorted(temp_out.glob("*.png"))
        if not exported:
            return False, "PowerPoint 未导出任何页面图片。"
        return align_exported_images(exported, expected_count, out_dir)
    except (subprocess.SubprocessError, OSError) as exc:
        return False, str(exc)
    finally:
        script_file.unlink(missing_ok=True)
        shutil.rmtree(temp_out, ignore_errors=True)


def libreoffice_path() -> str | None:
    candidates = [
        os.environ.get("SOFFICE_PATH"),
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return candidate
    return None


def libreoffice_program_dir() -> Path | None:
    soffice = libreoffice_path()
    return Path(soffice).parent if soffice else None


def libreoffice_python_path() -> str | None:
    program_dir = libreoffice_program_dir()
    if not program_dir:
        return None
    python_path = program_dir / "python.exe"
    return str(python_path) if python_path.exists() else None


def wait_for_port(host: str, port: int, timeout: float = 15.0) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection((host, port), timeout=1):
                return True
        except OSError:
            time.sleep(0.3)
    return False


def image_mean_difference(left: Path, right: Path) -> float:
    try:
        with Image.open(left) as left_image, Image.open(right) as right_image:
            left_small = left_image.convert("RGB").resize((160, 90))
            right_small = right_image.convert("RGB").resize((160, 90))
            diff = ImageChops.difference(left_small, right_small).convert("L")
            return sum(diff.getdata()) / (160 * 90)
    except OSError:
        return 999.0


def align_exported_images(exported: list[Path], expected_count: int, out_dir: Path) -> tuple[bool, str]:
    images = list(exported)
    removed: list[str] = []
    index = 1
    while index < len(images):
        if image_mean_difference(images[index - 1], images[index]) < 0.5:
            removed.append(images[index].name)
            del images[index]
            continue
        index += 1
    if len(images) < expected_count:
        return False, f"真实页面只导出了 {len(images)} 张，PPT 备注页数为 {expected_count}。"
    if len(images) > expected_count:
        ignored_count = len(images) - expected_count
        images = images[:expected_count]
    else:
        ignored_count = 0
    for index in range(1, len(images)):
        if image_mean_difference(images[index - 1], images[index]) < 0.5:
            return False, f"真实页面导出序列存在连续重复页：第 {index} 张和第 {index + 1} 张。为避免页面与备注错位，已拒绝使用该导出结果。"
    for index, image in enumerate(images, start=1):
        shutil.copyfile(image, out_dir / f"slide-{index:03}.png")
    detail_parts = []
    if removed:
        detail_parts.append(f"已移除重复导出页 {len(removed)} 张")
    if ignored_count:
        detail_parts.append(f"已忽略末尾额外导出页 {ignored_count} 张")
    detail = "；".join(detail_parts)
    detail = f"{detail}。" if detail else ""
    return True, detail


def preview_sequence_error(job_path: Path, expected_count: int) -> str:
    images = [job_path / f"slide-{index:03}.png" for index in range(1, expected_count + 1)]
    missing = [image.name for image in images if not image.exists()]
    if missing:
        return f"真实页面缺少图片：{', '.join(missing[:3])}。"
    for index in range(1, len(images)):
        if image_mean_difference(images[index - 1], images[index]) < 0.5:
            return f"真实页面导出序列存在连续重复页：第 {index} 张和第 {index + 1} 张。"
    return ""


def rebuild_safe_previews(job_id: str, slides_raw: list[dict[str, str]], job_path: Path) -> None:
    for image in job_path.glob("slide-*.png"):
        try:
            image.unlink()
        except OSError:
            pass
    for slide in slides_raw:
        create_preview(job_id, slide, job_path)


def try_export_libreoffice_previews(pptx_path: Path, job_id: str, out_dir: Path, expected_count: int) -> tuple[bool, str]:
    soffice = libreoffice_path()
    if not soffice:
        return False, "未找到 LibreOffice soffice.exe。"
    temp_out = Path(tempfile.gettempdir()) / f"ppt_video_libreoffice_{job_id}"
    temp_out.mkdir(parents=True, exist_ok=True)
    temp_profile = Path(tempfile.gettempdir()) / f"ppt_video_lo_profile_{job_id}"
    temp_profile.mkdir(parents=True, exist_ok=True)
    uno_python = libreoffice_python_path()
    uno_script = Path(tempfile.gettempdir()) / f"ppt_video_libreoffice_export_{job_id}.py"
    port = 2083
    try:
        if uno_python:
            uno_script.write_text(
                r'''
import pathlib
import sys
import uno
from com.sun.star.beans import PropertyValue


def prop(name, value):
    item = PropertyValue()
    item.Name = name
    item.Value = value
    return item


def file_url(path):
    return pathlib.Path(path).resolve().as_uri()


pptx_path = sys.argv[1]
out_dir = pathlib.Path(sys.argv[2])
out_dir.mkdir(parents=True, exist_ok=True)

local_ctx = uno.getComponentContext()
resolver = local_ctx.ServiceManager.createInstanceWithContext(
    "com.sun.star.bridge.UnoUrlResolver",
    local_ctx,
)
ctx = resolver.resolve("uno:socket,host=127.0.0.1,port=2083;urp;StarOffice.ComponentContext")
smgr = ctx.ServiceManager
desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desktop.loadComponentFromURL(file_url(pptx_path), "_blank", 0, (prop("Hidden", True),))
try:
    pages = doc.getDrawPages()
    exporter = smgr.createInstanceWithContext("com.sun.star.drawing.GraphicExportFilter", ctx)
    for index in range(pages.getCount()):
        page = pages.getByIndex(index)
        target = out_dir / f"slide-{index + 1:03}.png"
        exporter.setSourceDocument(page)
        exporter.filter((
            prop("URL", file_url(target)),
            prop("MediaType", "image/png"),
            prop("PixelWidth", 1280),
            prop("PixelHeight", 720),
        ))
finally:
    doc.close(True)
'''.strip(),
                encoding="utf-8",
            )
            listener = subprocess.Popen(
                [
                    soffice,
                    "--headless",
                    f"--accept=socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext",
                    f"-env:UserInstallation={temp_profile.resolve().as_uri()}",
                    "--norestore",
                    "--nofirststartwizard",
                    "--nodefault",
                    "--nolockcheck",
                ],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            try:
                if not wait_for_port("127.0.0.1", port):
                    uno_error = "LibreOffice UNO 服务没有在 15 秒内启动。"
                else:
                    result = subprocess.run(
                        [uno_python, str(uno_script), str(pptx_path.resolve()), str(temp_out)],
                        stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE,
                        text=True,
                        encoding="utf-8",
                        errors="replace",
                        timeout=180,
                    )
                    exported = sorted(temp_out.glob("slide-*.png"))
                    if result.returncode == 0:
                        aligned, align_message = align_exported_images(exported, expected_count, out_dir)
                        if aligned:
                            return True, align_message
                        uno_error = align_message
                    if result.returncode == 0:
                        uno_error = uno_error or f"UNO 只导出了 {len(exported)} 张图片，PPT 共 {expected_count} 页。"
                    else:
                        uno_error = normalize_text((result.stderr or "") + " " + (result.stdout or ""))[:240]
            finally:
                listener.terminate()
                try:
                    listener.wait(timeout=10)
                except subprocess.TimeoutExpired:
                    listener.kill()
        else:
            uno_error = "未找到 LibreOffice 自带 python.exe。"

        result = subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to",
                "png",
                "--outdir",
                str(temp_out),
                str(pptx_path.resolve()),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=180,
        )
        if result.returncode != 0:
            reason = normalize_text((result.stderr or "") + " " + (result.stdout or ""))[:240]
            return False, reason or "LibreOffice 页面导出命令执行失败。"
        exported = sorted(temp_out.glob("*.PNG")) + sorted(temp_out.glob("*.png"))
        aligned, align_message = align_exported_images(exported, expected_count, out_dir)
        if aligned:
            return True, align_message
        prefix = f"UNO 导出失败：{uno_error} " if "uno_error" in locals() and uno_error else ""
        return False, f"{prefix}{align_message}"
    except (subprocess.SubprocessError, OSError) as exc:
        return False, str(exc)
    finally:
        try:
            uno_script.unlink(missing_ok=True)
        except OSError:
            pass
        shutil.rmtree(temp_out, ignore_errors=True)
        shutil.rmtree(temp_profile, ignore_errors=True)


def export_real_previews(pptx_path: Path, job_id: str, out_dir: Path, expected_count: int) -> tuple[bool, str, str]:
    used, error = try_export_powerpoint_previews(pptx_path, job_id, out_dir, expected_count)
    if used:
        return True, "powerpoint", ""
    powerpoint_error = error
    used, error = try_export_libreoffice_previews(pptx_path, job_id, out_dir, expected_count)
    if used:
        return True, "libreoffice", ""
    return False, "", f"PowerPoint：{powerpoint_error} LibreOffice：{error}"


def dependencies() -> dict[str, Any]:
    ffmpeg_path = os.environ.get("FFMPEG_PATH") or shutil.which("ffmpeg")
    if not ffmpeg_path:
        try:
            import imageio_ffmpeg

            ffmpeg_path = imageio_ffmpeg.get_ffmpeg_exe()
        except Exception:
            ffmpeg_path = None
    office_path = libreoffice_path()
    powerpoint_ok, powerpoint_error = powerpoint_com_status()
    return {
        "ffmpeg": bool(ffmpeg_path),
        "ffmpeg_path": ffmpeg_path,
        "libreoffice": bool(office_path),
        "libreoffice_path": office_path,
        "powerpoint_error": powerpoint_error,
        "azure_tts": bool(os.environ.get("AZURE_SPEECH_KEY") and os.environ.get("AZURE_SPEECH_REGION")),
        "edge_tts": import_available("edge_tts"),
        "sapi_tts": sys.platform.startswith("win") and bool(shutil.which("powershell")),
        "powerpoint_export": powerpoint_ok,
        "exact_slide_rendering": bool(office_path) or powerpoint_ok,
    }


def import_available(module_name: str) -> bool:
    try:
        __import__(module_name)
        return True
    except Exception:
        return False


def add_warning(job: dict[str, Any], text: str) -> None:
    if text not in job["warnings"]:
        job["warnings"].append(text)


def voice_options(raw: dict[str, Any] | None = None) -> dict[str, Any]:
    options = dict(DEFAULT_VOICE_OPTIONS)
    if raw:
        options.update({key: value for key, value in raw.items() if value is not None})
    if options["voice"] not in VOICE_PRESETS:
        options["voice"] = DEFAULT_VOICE_OPTIONS["voice"]
    try:
        options["rate"] = max(-50, min(50, int(options.get("rate", 0))))
    except (TypeError, ValueError):
        options["rate"] = 0
    return options


def voice_preset(options: dict[str, Any]) -> dict[str, str]:
    return VOICE_PRESETS[options["voice"]]


def subtitle_options(raw: dict[str, Any] | None = None) -> dict[str, Any]:
    options = dict(DEFAULT_SUBTITLE_OPTIONS)
    if raw:
        options.update({key: value for key, value in raw.items() if value is not None})
    background = str(options.get("background", DEFAULT_SUBTITLE_OPTIONS["background"]))
    if not re.fullmatch(r"#[0-9A-Fa-f]{6}", background):
        background = DEFAULT_SUBTITLE_OPTIONS["background"]
    text_color = str(options.get("text_color", DEFAULT_SUBTITLE_OPTIONS["text_color"]))
    if not re.fullmatch(r"#[0-9A-Fa-f]{6}", text_color):
        text_color = DEFAULT_SUBTITLE_OPTIONS["text_color"]
    try:
        opacity = max(20, min(95, int(options.get("opacity", DEFAULT_SUBTITLE_OPTIONS["opacity"]))))
    except (TypeError, ValueError):
        opacity = DEFAULT_SUBTITLE_OPTIONS["opacity"]
    try:
        font_size = max(22, min(56, int(options.get("font_size", DEFAULT_SUBTITLE_OPTIONS["font_size"]))))
    except (TypeError, ValueError):
        font_size = DEFAULT_SUBTITLE_OPTIONS["font_size"]
    font_family = str(options.get("font_family", DEFAULT_SUBTITLE_OPTIONS["font_family"]))
    if font_family not in {"yahei", "simhei", "simsun", "kaiti", "arial"}:
        font_family = DEFAULT_SUBTITLE_OPTIONS["font_family"]
    return {
        "background": background,
        "opacity": opacity,
        "text_color": text_color,
        "font_size": font_size,
        "font_family": font_family,
    }


def hex_to_rgb(value: str) -> tuple[int, int, int]:
    value = value.lstrip("#")
    return tuple(int(value[index:index + 2], 16) for index in (0, 2, 4))


def edge_rate(rate: int) -> str:
    return f"{rate:+d}%"


def sapi_rate(rate: int) -> int:
    return max(-10, min(10, round(rate / 5)))


def write_azure_wav(text: str, out_file: Path, options: dict[str, Any] | None = None) -> bool:
    options = voice_options(options)
    key = os.environ.get("AZURE_SPEECH_KEY")
    region = os.environ.get("AZURE_SPEECH_REGION")
    voice = os.environ.get("AZURE_SPEECH_VOICE", voice_preset(options)["azure"])
    if not key or not region or not text:
        return False
    rate = edge_rate(options["rate"])
    ssml = f"""
<speak version="1.0" xml:lang="zh-CN">
  <voice xml:lang="zh-CN" name="{escape(voice)}"><prosody rate="{rate}">{escape(text)}</prosody></voice>
</speak>""".strip()
    api = request.Request(
        f"https://{region}.tts.speech.microsoft.com/cognitiveservices/v1",
        data=ssml.encode("utf-8"),
        headers={
            "Ocp-Apim-Subscription-Key": key,
            "Content-Type": "application/ssml+xml",
            "X-Microsoft-OutputFormat": "riff-24khz-16bit-mono-pcm",
            "User-Agent": "ppt-video-studio",
        },
        method="POST",
    )
    try:
        with request.urlopen(api, timeout=90) as response:
            out_file.write_bytes(response.read())
        return out_file.exists() and out_file.stat().st_size > 44
    except OSError:
        return False


def write_edge_wav(text: str, out_file: Path, options: dict[str, Any] | None = None) -> bool:
    options = voice_options(options)
    deps = dependencies()
    if not deps["edge_tts"] or not deps["ffmpeg"] or not text:
        return False
    voice = os.environ.get("EDGE_TTS_VOICE", voice_preset(options)["edge"])
    mp3_file = out_file.with_suffix(".mp3")

    async def save_mp3() -> None:
        import edge_tts

        preset = voice_preset(options)
        communicate = edge_tts.Communicate(
            text=text,
            voice=voice,
            rate=edge_rate(options["rate"]),
            pitch=preset.get("pitch", "+0Hz"),
        )
        await communicate.save(str(mp3_file))

    try:
        asyncio.run(save_mp3())
        subprocess.run(
            [
                deps["ffmpeg_path"],
                "-y",
                "-i",
                str(mp3_file),
                "-acodec",
                "pcm_s16le",
                "-ar",
                "24000",
                "-ac",
                "1",
                str(out_file),
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=120,
        )
        return bool(wav_duration(out_file))
    except Exception:
        return False
    finally:
        mp3_file.unlink(missing_ok=True)


def write_sapi_wav(text: str, out_file: Path, options: dict[str, Any] | None = None) -> bool:
    options = voice_options(options)
    if not dependencies()["sapi_tts"] or not text:
        return False
    temp_file = Path(tempfile.gettempdir()) / f"ppt_video_voice_{uuid.uuid4().hex}.wav"
    script_file = Path(tempfile.gettempdir()) / f"ppt_video_tts_{uuid.uuid4().hex}.ps1"
    rate = sapi_rate(options["rate"])
    preferred_voice = os.environ.get("SAPI_VOICE_NAME", voice_preset(options)["sapi"])
    script = f"""
$ErrorActionPreference = "Stop"
$voice = New-Object -ComObject SAPI.SpVoice
$voice.Rate = {rate}
$preferred = @'
{preferred_voice}
'@
foreach ($token in $voice.GetVoices()) {{
  if ($token.GetDescription().Contains($preferred)) {{
    $voice.Voice = $token
    break
  }}
}}
$stream = New-Object -ComObject SAPI.SpFileStream
$stream.Open(@'
{temp_file}
'@, 3, $false)
$voice.AudioOutputStream = $stream
$null = $voice.Speak(@'
{text}
'@)
$stream.Close()
""".strip()
    # Kept as a fallback for old PowerShell hosts that reject UTF-8 script files.
    inline_script = (
        "$voice=New-Object -ComObject SAPI.SpVoice;"
        f"$voice.Rate={rate};"
        f"$preferred='{preferred_voice.replace("'", "''")}';"
        "foreach($token in $voice.GetVoices()){"
        "  if($token.GetDescription().Contains($preferred)){ $voice.Voice=$token; break }"
        "};"
        "$stream=New-Object -ComObject SAPI.SpFileStream;"
        f"$stream.Open('{str(temp_file).replace("'", "''")}', 3, $false);"
        "$voice.AudioOutputStream=$stream;"
        f"$null=$voice.Speak('{text.replace("'", "''")}');"
        "$stream.Close();"
    )
    try:
        script_file.write_text(script, encoding="utf-8-sig")
        try:
            subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script_file)], check=True, timeout=120)
        except subprocess.SubprocessError:
            subprocess.run(["powershell", "-NoProfile", "-Command", inline_script], check=True, timeout=120)
        if temp_file.exists() and temp_file.stat().st_size > 44:
            shutil.copyfile(temp_file, out_file)
        return bool(wav_duration(out_file))
    except (subprocess.SubprocessError, OSError):
        return False
    finally:
        temp_file.unlink(missing_ok=True)
        script_file.unlink(missing_ok=True)


def wav_duration(path: Path) -> float | None:
    try:
        with wave.open(str(path), "rb") as wav:
            return wav.getnframes() / float(wav.getframerate())
    except (wave.Error, OSError):
        return None


def render_subtitle_frame(source: Path, caption: str, target: Path, options: dict[str, Any] | None = None) -> None:
    options = subtitle_options(options)
    image = Image.open(source).convert("RGBA")
    width, height = image.size
    overlay = Image.new("RGBA", image.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    caption_font = font(options["font_size"], options["font_family"])
    lines = wrap_text(draw, caption, caption_font, width - 180)[:2]
    if not lines:
        lines = [""]
    try:
        ascent, descent = caption_font.getmetrics()
        line_height = ascent + descent
    except AttributeError:
        line_height = round(options["font_size"] * 1.32)
    line_gap = max(6, round(options["font_size"] * 0.18))
    line_metrics = []
    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=caption_font)
        text_width = bbox[2] - bbox[0]
        text_height = bbox[3] - bbox[1]
        line_metrics.append((bbox, text_width, text_height))
    total_text_height = line_height * len(lines) + line_gap * max(0, len(lines) - 1)
    vertical_padding = max(18, round(options["font_size"] * 0.56))
    box_height = total_text_height + vertical_padding * 2
    left, right = 64, width - 64
    top, bottom = height - box_height - 36, height - 32
    alpha = round(255 * options["opacity"] / 100)
    draw.rounded_rectangle((left, top, right, bottom), radius=12, fill=(*hex_to_rgb(options["background"]), alpha))
    image = Image.alpha_composite(image, overlay)
    draw = ImageDraw.Draw(image)
    y = top + ((bottom - top) - total_text_height) / 2
    optical_offset = round(options["font_size"] * 0.08)
    for line, (bbox, text_width, text_height) in zip(lines, line_metrics):
        x = left + ((right - left) - text_width) / 2 - bbox[0]
        line_top = y + (line_height - text_height) / 2 + optical_offset
        draw.text((x, line_top - bbox[1]), line, fill=options["text_color"], font=caption_font)
        y += line_height + line_gap
    image.convert("RGB").save(target)


def ffmpeg_concat(job: dict[str, Any], job_path: Path) -> str | None:
    deps = dependencies()
    if not deps["ffmpeg"]:
        return None
    ffmpeg = deps["ffmpeg_path"]
    assert ffmpeg
    subtitle_style = subtitle_options(job.get("subtitle_options"))
    output = job_path / "presentation-video.mp4"
    with tempfile.TemporaryDirectory(prefix="ppt_video_ffmpeg_") as temp:
        temp_path = Path(temp)
        concat_file = temp_path / "concat.txt"
        segments = []
        for slide in job["slides"]:
            image = ROOT / slide["preview"].lstrip("/")
            audio = job_path / f"voice-{slide['index']:03}.wav"
            audio_duration = wav_duration(audio)
            if not audio.exists() or not audio_duration:
                continue
            temp_audio = temp_path / f"voice_{slide['index']:03}.wav"
            shutil.copyfile(audio, temp_audio)
            cues = []
            for cue in slide.get("cues") or []:
                start = max(0.0, float(cue.get("start", 0)))
                end = min(audio_duration, max(start, float(cue.get("end", start))))
                if end - start >= 0.15:
                    cues.append({"start": start, "end": end, "text": str(cue.get("text", ""))})
            if not cues:
                cues = [{"start": 0.0, "end": audio_duration, "text": slide.get("notes") or slide.get("title") or ""}]

            image_list = temp_path / f"slide_{slide['index']:03}_images.txt"
            segment = temp_path / f"segment_{slide['index']:03}.mp4"
            frame_paths = []
            image_lines = []
            for cue_index, cue in enumerate(cues, start=1):
                duration = max(0.15, round(cue["end"] - cue["start"], 3))
                temp_image = temp_path / f"slide_{slide['index']:03}_{cue_index:03}.png"
                render_subtitle_frame(image, str(cue.get("text", "")), temp_image, subtitle_style)
                frame_paths.append(temp_image)
                image_lines.append(f"file '{temp_image.as_posix()}'\n")
                image_lines.append(f"duration {duration}\n")
            image_lines.append(f"file '{frame_paths[-1].as_posix()}'\n")
            image_list.write_text("".join(image_lines), encoding="utf-8")
            subprocess.run(
                [
                    ffmpeg,
                    "-y",
                    "-f",
                    "concat",
                    "-safe",
                    "0",
                    "-i",
                    str(image_list),
                    "-i",
                    str(temp_audio),
                    "-shortest",
                    "-vf",
                    "scale=1280:720,fps=25",
                    "-c:v",
                    "libx264",
                    "-pix_fmt",
                    "yuv420p",
                    "-c:a",
                    "aac",
                    str(segment),
                ],
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            segments.append(segment)
        if not segments:
            return None
        concat_file.write_text("".join(f"file '{segment.as_posix()}'\n" for segment in segments), encoding="utf-8")
        temp_output = temp_path / "presentation-video.mp4"
        subprocess.run(
            [ffmpeg, "-y", "-f", "concat", "-safe", "0", "-i", str(concat_file), "-c", "copy", "-movflags", "+faststart", str(temp_output)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        shutil.copyfile(temp_output, output)
    return f"/data/jobs/{job['id']}/{output.name}"


def create_job(upload: Path) -> dict[str, Any]:
    job_id = uuid.uuid4().hex[:12]
    job_path = JOB_DIR / job_id
    job_path.mkdir(parents=True, exist_ok=True)
    slides_raw = parse_pptx(upload)
    used_real_preview, preview_source, preview_export_error = export_real_previews(upload, job_id, job_path, len(slides_raw))
    final_preview_error = ""
    if used_real_preview:
        final_preview_error = preview_sequence_error(job_path, len(slides_raw))
        if final_preview_error:
            rebuild_safe_previews(job_id, slides_raw, job_path)
            used_real_preview = False
            preview_source = "xml"
    slides: list[Slide] = []
    for slide in slides_raw:
        script = slide["notes"] or slide["body_text"]
        duration = estimate_duration(script)
        preview_path = job_path / f"slide-{int(slide['index']):03}.png"
        preview = f"/data/jobs/{job_id}/{preview_path.name}" if used_real_preview and preview_path.exists() else create_preview(job_id, slide, job_path)
        slides.append(
            Slide(
                index=int(slide["index"]),
                title=slide["title"],
                body_text=slide["body_text"],
                notes=slide["notes"],
                preview=preview,
                duration=duration,
                cues=build_cues(script, duration),
            )
        )
    job = {
        "id": job_id,
        "created_at": int(time.time()),
        "source": upload.name,
        "dependencies": dependencies(),
        "slides": [slide.__dict__ for slide in slides],
        "status": "analyzed",
        "video": None,
        "preview_source": preview_source or "xml",
        "warnings": [],
    }
    if not used_real_preview:
        reason = final_preview_error or preview_export_error
        readable_reason = readable_export_error(reason)
        suffix = f"原因：{readable_reason}" if readable_reason else ""
        add_warning(job, f"真实 PPT 页面导出未通过严格对齐校验，已自动切换为安全预览，保证页面、备注口播稿和视频时间轴一一对应。{suffix}")
    if not any(slide.notes for slide in slides):
        add_warning(job, "未检测到备注区逐页演讲稿，已临时使用页面文字生成字幕时间轴。")
    save_job(job)
    return job


def save_job(job: dict[str, Any]) -> None:
    (JOB_DIR / job["id"] / "job.json").write_text(json.dumps(job, ensure_ascii=False, indent=2), encoding="utf-8")


def load_job(job_id: str) -> dict[str, Any] | None:
    path = JOB_DIR / job_id / "job.json"
    if not path.exists():
        return None
    job = json.loads(path.read_text(encoding="utf-8"))
    for slide in job.get("slides", []):
        index = int(slide.get("index", 0) or 0)
        if index:
            slide["notes"] = clean_notes_text(slide.get("notes", ""), index)
            slide["body_text"] = clean_notes_text(slide.get("body_text", ""), index)
            slide["cues"] = [
                cue for cue in slide.get("cues", [])
                if normalize_text(str(cue.get("text", ""))) != str(index)
            ]
    return job


def synthesize_job(job: dict[str, Any]) -> dict[str, Any]:
    job_path = JOB_DIR / job["id"]
    options = voice_options(job.get("voice_options"))
    job["voice_options"] = options
    job["subtitle_options"] = subtitle_options(job.get("subtitle_options"))
    audio_count = 0
    for slide in job["slides"]:
        slide_index = int(slide.get("index", 0) or 0)
        slide["notes"] = clean_notes_text(slide.get("notes", ""), slide_index) if slide_index else slide.get("notes", "")
        slide["body_text"] = clean_notes_text(slide.get("body_text", ""), slide_index) if slide_index else slide.get("body_text", "")
        text = slide["notes"] or slide["body_text"]
        audio_path = job_path / f"voice-{slide['index']:03}.wav"
        wrote_audio = write_azure_wav(text, audio_path, options) or write_edge_wav(text, audio_path, options) or write_sapi_wav(text, audio_path, options)
        actual = wav_duration(audio_path)
        if wrote_audio or actual:
            audio_count += 1
            if actual:
                slide["duration"] = round(actual, 2)
                slide["cues"] = build_cues(text, actual)
            slide["audio"] = f"/data/jobs/{job['id']}/{audio_path.name}"
        else:
            slide["audio"] = None
    try:
        preview_error = preview_sequence_error(job_path, len(job.get("slides", [])))
        if job.get("preview_source") != "xml" and preview_error:
            add_warning(job, f"页面序列校验失败：{preview_error}为避免视频错位，请重新分析文件后再生成视频。")
            job["video"] = None
            job["status"] = "audio-ready" if audio_count else "analyzed"
            save_job(job)
            return job
        job["video"] = ffmpeg_concat(job, job_path)
    except (subprocess.SubprocessError, OSError) as exc:
        add_warning(job, f"视频合成失败：{exc}")
        job["video"] = None
    job["status"] = "ready" if job["video"] else ("audio-ready" if audio_count else "analyzed")
    if not audio_count:
        add_warning(job, "未生成语音：请确认网络可访问 Edge TTS，或配置 Azure Neural TTS。")
    if not job["dependencies"]["ffmpeg"]:
        add_warning(job, "未检测到 FFmpeg，已生成音频/时间轴但无法在后端合成 MP4。")
    save_job(job)
    return job


class AppHandler(SimpleHTTPRequestHandler):
    def do_GET(self) -> None:
        if self.path in ("/", "/index.html"):
            self.serve_file(STATIC_DIR / "index.html")
            return
        if self.path == "/api/health":
            json_response(self, {"ok": True, "dependencies": dependencies()})
            return
        if self.path.startswith("/api/jobs/"):
            job_id = self.path.rsplit("/", 1)[-1]
            job = load_job(job_id)
            json_response(self, job if job else {"error": "job not found"}, 200 if job else 404)
            return
        if self.path.startswith("/static/"):
            self.serve_file(ROOT / self.path.lstrip("/"))
            return
        if self.path.startswith("/data/jobs/"):
            self.serve_file(ROOT / self.path.lstrip("/"))
            return
        self.send_error(404)

    def do_POST(self) -> None:
        if self.path == "/api/upload":
            form = cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ={"REQUEST_METHOD": "POST"})
            file_item = form["pptx"] if "pptx" in form else None
            if file_item is None or not getattr(file_item, "filename", ""):
                json_response(self, {"error": "missing pptx"}, 400)
                return
            filename = Path(file_item.filename).name
            if not filename.lower().endswith((".pptx", ".ppt")):
                json_response(self, {"error": "请上传 PPTX/PPT 文件。当前 MVP 支持 PPTX 解析，PPT 需先转 PPTX。"}, 400)
                return
            upload_path = UPLOAD_DIR / f"{uuid.uuid4().hex}-{filename}"
            with upload_path.open("wb") as out:
                shutil.copyfileobj(file_item.file, out)
            try:
                job = create_job(upload_path)
            except (zipfile.BadZipFile, KeyError, ET.ParseError) as exc:
                json_response(self, {"error": f"PPTX 解析失败：{exc}"}, 422)
                return
            json_response(self, job)
            return
        if self.path.startswith("/api/jobs/") and self.path.endswith("/render"):
            job_id = self.path.split("/")[-2]
            job = load_job(job_id)
            if not job:
                json_response(self, {"error": "job not found"}, 404)
                return
            try:
                body_length = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                body_length = 0
            if body_length:
                try:
                    payload = json.loads(self.rfile.read(body_length).decode("utf-8"))
                    if isinstance(payload, dict):
                        job["voice_options"] = voice_options(payload.get("voice_options"))
                        job["subtitle_options"] = subtitle_options(payload.get("subtitle_options"))
                    else:
                        job["voice_options"] = voice_options(None)
                        job["subtitle_options"] = subtitle_options(None)
                except (json.JSONDecodeError, UnicodeDecodeError):
                    job["voice_options"] = voice_options(None)
                    job["subtitle_options"] = subtitle_options(None)
            json_response(self, synthesize_job(job))
            return
        self.send_error(404)

    def serve_file(self, path: Path) -> None:
        if not path.exists() or not path.is_file():
            self.send_error(404)
            return
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", CONTENT_TYPES.get(path.suffix.lower(), "application/octet-stream"))
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format: str, *args: Any) -> None:
        print(f"[web] {format % args}")


def main() -> None:
    ensure_dirs()
    port = int(os.environ.get("PORT", "8000"))
    host = os.environ.get("HOST", "127.0.0.1")
    server = ThreadingHTTPServer((host, port), AppHandler)
    print(f"Listening on http://{host}:{port}", flush=True)
    server.serve_forever()


if __name__ == "__main__":
    main()
