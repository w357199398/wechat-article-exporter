# -*- coding: utf-8 -*-
"""微信公众号文章 -> Word（正文 + 图片）核心逻辑。"""

from __future__ import annotations

import hashlib
import io
import re
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)
PAGE_HEADERS = {
    "User-Agent": UA,
    "Accept-Language": "zh-CN,zh;q=0.9",
}
IMG_HEADERS = {
    "User-Agent": UA,
    "Referer": "https://mp.weixin.qq.com/",
}

BLOCK_TAGS = {
    "p", "div", "section", "blockquote", "article", "main", "figure",
    "figcaption", "address", "dl", "dt", "dd", "pre", "header", "footer",
}
SKIP_TAGS = {"script", "style", "noscript", "svg", "canvas", "input", "button", "form"}

ALIGN_MAP = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
}


class ExportError(Exception):
    """可直接展示给用户的错误。"""


def _text_of(soup: BeautifulSoup, selector: str) -> str:
    node = soup.select_one(selector)
    if not node:
        return ""
    return node.get_text(" ", strip=True).strip()


def _extract_title(soup: BeautifulSoup, html: str, hint: str = "") -> str:
    """按可靠程度依次尝试各种标题来源，避免文件名退化成固定值。"""
    candidates = [
        _text_of(soup, "#activity-name"),
        _text_of(soup, "meta[property='og:title']"),
    ]
    og = soup.find("meta", attrs={"property": "og:title"})
    if og and og.get("content"):
        candidates.append(og["content"].strip())
    for pattern in (
        r'var\s+msg_title\s*=\s*["\']([^"\']+)["\']',
        r'var\s+title\s*=\s*["\']([^"\']+)["\']',
    ):
        match = re.search(pattern, html)
        if match:
            candidates.append(match.group(1))
    candidates.append(soup.title.get_text(strip=True) if soup.title else "")
    candidates.append(hint)
    for candidate in candidates:
        if candidate and candidate.strip() and candidate.strip() != "未命名文章":
            return candidate.strip()
    return "未命名文章"


def _publish_time(soup: BeautifulSoup, html: str) -> str:
    node = soup.select_one("#publish_time")
    if node and node.get_text(strip=True):
        return node.get_text(strip=True)
    m = re.search(r'var\s+publish_time\s*=\s*["\']([^"\']+)["\']', html)
    if m:
        return m.group(1)
    m = re.search(r'var\s+ct\s*=\s*["\'](\d+)["\']', html)
    if m:
        try:
            return datetime.fromtimestamp(int(m.group(1))).strftime("%Y-%m-%d %H:%M")
        except (ValueError, OSError):
            pass
    return ""


def _js_unescape(raw: str) -> str:
    """还原 JS 字符串里的 \\x0a / \\x26lt; 等转义。"""
    out = raw.replace("\\x0a", "\n").replace("\\x0A", "\n")
    for code, ch in (
        ("\\x26lt;", "<"), ("\\x26gt;", ">"), ("\\x26quot;", '"'),
        ("\\x26amp;", "&"), ("\\x26", "&"), ("\\'", "'"), ('\\"', '"'),
    ):
        out = out.replace(code, ch)
    return out


def _extract_picture_message(soup: BeautifulSoup, html: str, url: str) -> dict | None:
    """解析微信「图片消息」(appmsg_type=9)：无 #js_content，正文在 cgiDataNew。

    图片列表位于 cgiDataNew.picture_page_info_list[].cdn_url（其后紧跟 width）；
    正文文字位于 cgiDataNew.desc；标题位于 cgiDataNew.title。
    """
    # 只在这类页面尝试：存在图片列表数据
    if "picture_page_info_list" not in html:
        return None

    # 正文图片：cdn_url 紧跟 width 的才是正文图，水印图的 cdn_url 后面是 is_uploader
    pairs = re.findall(
        r"cdn_url:\s*['\"](https?://mmbiz\.qpic\.cn/[^'\"]+)['\"]\s*,\s*width:\s*'(\d+)'",
        html,
    )
    images: list[tuple[str, int]] = []
    seen: set[str] = set()
    for u, w in pairs:
        clean = _js_unescape(u).replace("&amp;", "&")
        if clean not in seen:
            seen.add(clean)
            images.append((clean, int(w or 0)))
    if not images:
        return None

    # 正文文字：cgiDataNew.desc（取最长的 desc，排除 "action isn't supported" 等噪音）
    desc = ""
    for cand in re.findall(r"desc:\s*'((?:[^'\\]|\\.)*)'", html):
        real = _js_unescape(cand).strip()
        if len(real) > len(desc):
            desc = real
    # 标题：cgiDataNew.title，其次 og:title
    title = ""
    m = re.search(r"^\s*title:\s*'((?:[^'\\]|\\.)*)'", html, re.M)
    if m:
        title = _js_unescape(m.group(1)).strip()
    if not title:
        og = soup.find("meta", attrs={"property": "og:title"})
        if og and og.get("content"):
            title = og["content"].strip()

    blocks: list[dict] = []
    for line in desc.split("\n"):
        text = line.strip()
        if text:
            blocks.append({
                "type": "para",
                "runs": [{"text": text, "bold": False, "italic": False,
                          "underline": False, "color": None, "size": None, "link": None}],
                "align": None,
                "heading": 0,
            })
    blocks.append({"type": "hr"})
    for u, w in images:
        # width 字段在 build_docx 里按「像素」处理（会 /96 转英寸，
        # 再限制到 max_width 英寸），所以这里必须传原始像素宽度。
        # 之前误传 6.0 导致 6/96=0.0625 英寸≈0.16cm，图片缩成看不见的小点。
        blocks.append({
            "type": "image", "url": u, "align": "center",
            "width": w if w >= 1000 else None,
        })

    return {
        "title": title or "未命名图片消息",
        "author": "",
        "publish_time": "",
        "url": url,
        "blocks": blocks,
        "image_count": len(images),
        "char_count": len(desc.replace("\n", "")),
        "is_picture_message": True,
    }


def _parse_color(value: str):
    m = re.match(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", value, re.I)
    if m:
        return tuple(int(x) for x in m.groups())
    m = re.match(r"#([0-9a-fA-F]{6})$", value)
    if m:
        h = m.group(1)
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
    return None


def _parse_css(style: str) -> dict:
    out: dict[str, Any] = {}
    if not style:
        return out
    for item in style.split(";"):
        if ":" not in item:
            continue
        key, value = item.split(":", 1)
        key, value = key.strip().lower(), value.strip()
        if key == "font-size":
            m = re.search(r"([\d.]+)\s*px", value)
            if m:
                out["size"] = max(7.0, min(24.0, float(m.group(1)) * 0.75))
        elif key == "color":
            color = _parse_color(value)
            if color:
                out["color"] = color
        elif key == "font-weight":
            if value in ("bold", "bolder") or (value.isdigit() and int(value) >= 600):
                out["bold"] = True
        elif key == "font-style":
            if value in ("italic", "oblique"):
                out["italic"] = True
        elif key in ("text-decoration", "text-decoration-line"):
            if "underline" in value:
                out["underline"] = True
        elif key == "text-align" and value in ("left", "center", "right", "justify"):
            out["align"] = value
    return out


def _is_hidden(tag: Tag) -> bool:
    style = (tag.get("style") or "").replace(" ", "").lower()
    if "display:none" in style:
        return True
    if tag.get("hidden") is not None:
        return True
    return False


def _img_url(tag: Tag, base_url: str) -> str:
    url = tag.get("data-src") or tag.get("src") or tag.get("data-original") or ""
    if not url:
        return ""
    if url.startswith("data:image"):
        return url
    if url.startswith("//"):
        url = "https:" + url
    return urljoin(base_url, url)


def _img_width(tag: Tag) -> float | None:
    raw = tag.get("data-w") or tag.get("width")
    if not raw:
        return None
    try:
        return float(str(raw).replace("px", ""))
    except ValueError:
        return None


def _same_style(a: dict, b: dict) -> bool:
    keys = ("bold", "italic", "underline", "color", "size", "link")
    return all(a.get(k) == b.get(k) for k in keys)


def html_to_blocks(root: Tag, base_url: str) -> list[dict]:
    """把正文 DOM 转成块序列：段落 / 图片 / 表格 / 分割线。"""
    blocks: list[dict] = []
    runs: list[dict] = []
    para_meta: dict = {}

    def flush():
        nonlocal runs, para_meta
        if not runs:
            return
        merged: list[dict] = []
        for run in runs:
            if (
                "text" in run
                and merged
                and "text" in merged[-1]
                and _same_style(run, merged[-1])
            ):
                merged[-1]["text"] += run["text"]
            else:
                merged.append(dict(run))
        blocks.append({
            "type": "para",
            "runs": merged,
            "align": para_meta.get("align"),
            "heading": para_meta.get("heading", 0),
        })
        runs = []
        para_meta = {}

    def add_text(text: str, ctx: dict):
        nonlocal para_meta
        if not text:
            return
        if not runs:
            para_meta = {"align": ctx.get("align"), "heading": ctx.get("heading", 0)}
        for i, part in enumerate(text.split("\n")):
            if i:
                runs.append({"break": True})
            if part:
                runs.append({
                    "text": part,
                    "bold": ctx.get("bold", False),
                    "italic": ctx.get("italic", False),
                    "underline": ctx.get("underline", False),
                    "color": ctx.get("color"),
                    "size": ctx.get("size"),
                    "link": ctx.get("link"),
                })

    def inherit(ctx: dict, tag: Tag) -> dict:
        new = dict(ctx)
        new.update(_parse_css(tag.get("style") or ""))
        name = tag.name.lower()
        if name in ("b", "strong"):
            new["bold"] = True
        if name in ("i", "em", "cite"):
            new["italic"] = True
        if name == "u":
            new["underline"] = True
        if name == "a" and tag.get("href"):
            href = tag["href"].strip()
            if href.startswith("//"):
                href = "https:" + href
            new["link"] = urljoin(base_url, href)
        return new

    def parse_table(table: Tag) -> list[list[str]]:
        rows = []
        for tr in table.find_all("tr"):
            cells = [
                cell.get_text(" ", strip=True)
                for cell in tr.find_all(["td", "th"], recursive=False)
            ]
            if cells:
                rows.append(cells)
        return rows

    def walk(node, ctx: dict):
        for child in node.children:
            if isinstance(child, NavigableString):
                add_text(str(child).replace("\xa0", " "), ctx)
                continue
            if not isinstance(child, Tag):
                continue
            name = child.name.lower()
            if name in SKIP_TAGS or _is_hidden(child):
                continue
            child_ctx = inherit(ctx, child)

            if name == "img":
                url = _img_url(child, base_url)
                if url:
                    flush()
                    blocks.append({
                        "type": "image",
                        "url": url,
                        "align": child_ctx.get("align") or "center",
                        "width": _img_width(child),
                    })
                continue

            if name == "br":
                add_text("\n", child_ctx)
                continue

            if name == "hr":
                flush()
                blocks.append({"type": "hr"})
                continue

            if name == "table":
                flush()
                rows = parse_table(child)
                if rows:
                    blocks.append({"type": "table", "rows": rows})
                continue

            if name in ("iframe", "video", "audio"):
                flush()
                src = child.get("src") or ""
                if src:
                    blocks.append({
                        "type": "para",
                        "runs": [{"text": "[媒体内容] " + src}],
                        "align": None,
                        "heading": 0,
                    })
                continue

            if name in ("ul", "ol"):
                flush()
                ordered = name == "ol"
                for i, li in enumerate(child.find_all("li", recursive=False)):
                    flush()
                    add_text(f"{i + 1}. " if ordered else "• ", child_ctx)
                    walk(li, child_ctx)
                    flush()
                continue

            if name in ("h1", "h2", "h3", "h4", "h5", "h6"):
                flush()
                child_ctx["heading"] = int(name[1])
                walk(child, child_ctx)
                flush()
                continue

            if name in BLOCK_TAGS:
                flush()
                walk(child, child_ctx)
                flush()
                continue

            walk(child, child_ctx)

    walk(root, {
        "bold": False, "italic": False, "underline": False,
        "color": None, "size": None, "align": None, "link": None, "heading": 0,
    })
    flush()
    return blocks


def fetch_article(url: str, title_hint: str = "") -> dict:
    """抓取文章元信息与正文块。"""
    url = url.strip()
    if not re.match(r"^https?://", url):
        raise ExportError("请输入以 http:// 或 https:// 开头的完整链接")
    try:
        resp = requests.get(url, headers=PAGE_HEADERS, timeout=30)
    except requests.RequestException as exc:
        raise ExportError(f"抓取文章失败：{exc}") from exc
    resp.encoding = "utf-8"
    html = resp.text
    soup = BeautifulSoup(html, "html.parser")

    content = soup.select_one("#js_content")
    if not content:
        # 微信「图片消息」(appmsg_type=9) 没有 #js_content，正文在 cgiDataNew 里
        pic_msg = _extract_picture_message(soup, html, url)
        if pic_msg:
            return pic_msg
        raise ExportError(
            "没有找到正文，可能是文章需要登录/验证、已被删除，或不是公众号图文页。"
        )

    title = _extract_title(soup, html, title_hint)
    article = {
        "title": title.strip(),
        "author": _text_of(soup, "#js_name") or _text_of(soup, "#js_author_name"),
        "publish_time": _publish_time(soup, html),
        "url": url,
    }
    blocks = html_to_blocks(content, url)
    if not any(b.get("type") == "para" and any("text" in r for r in b["runs"]) for b in blocks):
        raise ExportError("正文解析结果为空，请确认页面是否正常显示")
    article["blocks"] = blocks
    article["image_count"] = sum(1 for b in blocks if b["type"] == "image")
    article["char_count"] = sum(
        len(r.get("text", ""))
        for b in blocks if b["type"] == "para"
        for r in b["runs"]
    )
    return article


_image_cache: dict[str, bytes] = {}


def _fetch_image(url: str) -> bytes | None:
    if url in _image_cache:
        return _image_cache[url]
    try:
        if url.startswith("data:image"):
            import base64
            _, payload = url.split(",", 1)
            data = base64.b64decode(payload)
        else:
            resp = requests.get(url, headers=IMG_HEADERS, timeout=30)
            resp.raise_for_status()
            data = resp.content
        # 统一转换成 Word 支持的格式
        try:
            from PIL import Image
            with Image.open(io.BytesIO(data)) as im:
                if im.format not in ("PNG", "JPEG", "GIF", "BMP", "TIFF"):
                    buf = io.BytesIO()
                    im.convert("RGB").save(buf, format="PNG")
                    data = buf.getvalue()
        except Exception:
            pass
        _image_cache[url] = data
        return data
    except Exception:
        return None


def _set_run_font(run, name: str = "微软雅黑"):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)


def _add_hyperlink(paragraph, url: str, text: str, run_style: dict):
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rpr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    if run_style.get("bold"):
        rpr.append(OxmlElement("w:b"))
    if run_style.get("size"):
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(run_style["size"] * 2)))
        rpr.append(sz)
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:eastAsia"), "微软雅黑")
    rpr.append(fonts)
    new_run.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def _add_hr(paragraph):
    p_pr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "CCCCCC")
    borders.append(bottom)
    p_pr.append(borders)


def build_docx(article: dict, output_path: Path, keep_links: bool = True, max_width: float = 6.0) -> int:
    doc = Document()
    section = doc.sections[0]
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.9)
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)

    normal = doc.styles["Normal"]
    normal.font.name = "微软雅黑"
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(article["title"])
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(30, 30, 30)
    _set_run_font(r)

    meta_parts = [x for x in (article.get("author"), article.get("publish_time")) if x]
    if meta_parts:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("  ·  ".join(meta_parts))
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(120, 120, 120)
        _set_run_font(r)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("原文：" + article["url"])
    r.font.size = Pt(8)
    r.font.color.rgb = RGBColor(150, 150, 150)
    _set_run_font(r)

    doc.add_paragraph()

    images_ok = 0
    for block in article["blocks"]:
        kind = block["type"]
        if kind == "para":
            para = doc.add_paragraph()
            para.alignment = ALIGN_MAP.get(block.get("align"), WD_ALIGN_PARAGRAPH.LEFT)
            heading = block.get("heading", 0)
            for run in block["runs"]:
                if run.get("break"):
                    para.add_run().add_break()
                    continue
                text = run.get("text", "")
                if not text:
                    continue
                style = {
                    "bold": run.get("bold", False) or heading > 0,
                    "size": run.get("size") or (16 if heading == 1 else 14 if heading == 2 else 12 if heading else None),
                }
                if run.get("link") and keep_links:
                    _add_hyperlink(para, run["link"], text, style)
                    continue
                new_run = para.add_run(text)
                new_run.bold = bool(style["bold"])
                new_run.italic = bool(run.get("italic"))
                new_run.underline = bool(run.get("underline"))
                if run.get("color"):
                    new_run.font.color.rgb = RGBColor(*run["color"])
                if style["size"]:
                    new_run.font.size = Pt(style["size"])
                _set_run_font(new_run)

        elif kind == "image":
            data = _fetch_image(block["url"])
            if not data:
                continue
            para = doc.add_paragraph()
            para.alignment = ALIGN_MAP.get(block.get("align"), WD_ALIGN_PARAGRAPH.CENTER)
            width = block.get("width")
            target = Inches(min(max_width, width / 96.0)) if width else Inches(max_width)
            try:
                para.add_run().add_picture(io.BytesIO(data), width=target)
            except Exception:
                try:
                    para.add_run().add_picture(io.BytesIO(data), width=Inches(max_width))
                except Exception:
                    continue
            images_ok += 1

        elif kind == "hr":
            _add_hr(doc.add_paragraph())

        elif kind == "table":
            rows = block["rows"]
            cols = max(len(row) for row in rows)
            table = doc.add_table(rows=len(rows), cols=cols)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for i, row in enumerate(rows):
                for j, cell_text in enumerate(row):
                    table.cell(i, j).text = cell_text

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    return images_ok


def safe_filename(title: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", title).strip(" .")
    return (name or "公众号文章")[:80]


def build_txt(article: dict, output_path: Path, include_image_urls: bool = False) -> int:
    """把文章写成 UTF-8 纯文本，返回写入的图片地址数量。"""
    lines = [article["title"]]
    meta = [x for x in (article.get("author"), article.get("publish_time")) if x]
    if meta:
        lines.append("  ·  ".join(meta))
    lines.append("原文：" + article["url"])
    lines.append("")

    image_refs = 0
    for block in article["blocks"]:
        kind = block["type"]
        if kind == "para":
            text = ""
            for run in block["runs"]:
                if run.get("break"):
                    text += "\n"
                else:
                    text += run.get("text", "")
            for piece in text.split("\n"):
                piece = piece.strip()
                if piece:
                    lines.append(piece)
        elif kind == "image":
            if include_image_urls and block.get("url"):
                lines.append(f"[图片] {block['url']}")
                image_refs += 1
        elif kind == "hr":
            lines.append("————————")
        elif kind == "table":
            for row in block["rows"]:
                lines.append(" | ".join(str(cell).strip() for cell in row))
            lines.append("")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return image_refs


def export_txt(
    url: str,
    output_dir: Path,
    title_hint: str = "",
    include_image_urls: bool = False,
) -> dict:
    """抓取文章并导出为 TXT；output_dir 可以传任意可写目录。"""
    article = fetch_article(url, title_hint=title_hint)
    output_dir = Path(output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    filename = f"{safe_filename(article['title'])}.txt"
    output_path = output_dir / filename
    if output_path.exists():
        stamp = datetime.now().strftime("%H%M%S")
        filename = f"{safe_filename(article['title'])}_{stamp}.txt"
        output_path = output_dir / filename
    image_refs = build_txt(article, output_path, include_image_urls=include_image_urls)
    return {
        "title": article["title"],
        "author": article["author"],
        "publish_time": article["publish_time"],
        "filename": filename,
        "image_count": article["image_count"],
        "image_refs": image_refs,
        "char_count": article["char_count"],
        "output_dir": str(output_dir),
        "full_path": str(output_path),
    }


def export_article(
    url: str,
    output_dir: Path,
    keep_links: bool = True,
    max_width: float = 6.0,
    title_hint: str = "",
) -> dict:
    article = fetch_article(url, title_hint=title_hint)
    filename = f"{safe_filename(article['title'])}.docx"
    output_path = output_dir / filename
    if output_path.exists():
        stamp = datetime.now().strftime("%H%M%S")
        filename = f"{safe_filename(article['title'])}_{stamp}.docx"
        output_path = output_dir / filename
    images_ok = build_docx(article, output_path, keep_links=keep_links, max_width=max_width)
    return {
        "title": article["title"],
        "author": article["author"],
        "publish_time": article["publish_time"],
        "filename": filename,
        "image_count": article["image_count"],
        "images_ok": images_ok,
        "char_count": article["char_count"],
        "output_dir": str(output_dir),
    }
