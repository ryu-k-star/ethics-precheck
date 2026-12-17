"""Local W-7 check for generated return documents. No study data leaves the host."""
from __future__ import annotations

import hashlib
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import unicodedata

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.table import Table
from docx.text.paragraph import Paragraph
from pypdf import PdfReader


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def normalize(text):
    # Do not fold numbers, punctuation, full-width characters or units.
    return re.sub(r"\s+", "", unicodedata.normalize("NFC", text))


def word_parts(doc):
    """Yield exact reading order and the places requiring enlarged inspection."""
    table_no = 0
    for node in doc.element.body:
        if node.tag.endswith("}p"):
            text = Paragraph(node, doc).text
            yield text, "課題名" if text.strip().startswith("研究課題名") else ""
        elif node.tag.endswith("}tbl"):
            table_no += 1
            for index, row in enumerate(Table(node, doc).rows, 1):
                for col, cell in enumerate(row.cells):
                    label = ""
                    if table_no == 2:
                        label = "下部枠"
                    elif col == 1 and normalize(cell.text):
                        label = f"項目{row.cells[0].text.split('.')[0].strip()}" if "." in row.cells[0].text else f"回答欄{index}行目"
                    yield cell.text, label


def page_texts(pdf):
    for number, page in enumerate(PdfReader(pdf).pages, 1):
        spans = []
        def collect(text, cm, tm, font, size):
            s = normalize(text)
            if s:
                x = tm[4] * cm[0] + tm[5] * cm[2] + cm[4]
                y = tm[4] * cm[1] + tm[5] * cm[3] + cm[5]
                spans.append((s, x, y))

        raw = normalize(page.extract_text(visitor_text=collect))
        if raw != "".join(s for s, _, _ in spans):
            raise ValueError(f"PDF {number}頁の文字順を確定できません")
        # The template's centered PAGE field starts with 1 on physical page 2.
        # Only strip an isolated, positioned footer, never a digit in body text.
        footer = [i for i, (s, x, y) in enumerate(spans)
                  if number > 1 and 0 < y < 52 and abs(x - float(page.mediabox.width) / 2) < 24
                  and s == str(number - 1)]
        if len(footer) == 1:
            spans.pop(footer[0])
        yield spans, float(page.mediabox.height)


def detail_bands(spans, height, cursor, parts):
    """Return full-width crops, keeping row labels and a margin above/below each line."""
    regions = []
    for text, _, y in spans:
        end = cursor + len(text)
        if any(start < end and cursor < stop for start, stop, _ in parts):
            if not 0 < y < height:
                return []
            regions.append((max(0, (height - y - 30) / height), min(1, (height - y + 27) / height)))
        cursor = end
    merged = []
    for top, bottom in sorted(regions):
        if merged and merged[-1][1] >= top:
            merged[-1][1] = max(merged[-1][1], bottom)
        else:
            merged.append([top, bottom])
    return merged


def compare(word, pdf, all_pages=False):
    doc = Document(word)
    pages = list(page_texts(pdf))
    if not pages:
        raise ValueError("PDFにページがありません")
    focus = [[] for _ in pages]
    parts, chunks = [], []
    offset = 0
    for text, label in word_parts(doc):
        s = normalize(text)
        chunks.append(s)
        if label and s:
            parts.append((offset, offset + len(s), label))
        offset += len(s)
    expected = "".join(chunks)
    warnings = []
    for table in doc.tables:
        for row in table.rows:
            if row.height_rule == WD_ROW_HEIGHT_RULE.EXACTLY:
                warnings.append("行高固定")
            for cell in row.cells:
                if any(run.text.strip() and (str(run.font.color.rgb) == "FFFFFF" or run.font.hidden)
                       for para in cell.paragraphs for run in para.runs):
                    warnings.append("白文字または非表示文字")
    cursor = 0
    checks = []
    for n, (spans, height) in enumerate(pages, 1):
        text = "".join(s for s, _, _ in spans)
        end = cursor + len(text)
        for start, stop, label in parts:
            if start < end and cursor < stop:
                focus[n - 1].append(label)
                if stop > end or start < cursor:
                    focus[n - 1].append("改頁をまたぐ記載")
        checks.append({"page": n, "characters": len(text),
                       "bands": [] if all_pages or warnings else detail_bands(spans, height, cursor, parts),
                       "matched": bool(text) and expected[cursor:end] == text,
                       "text_sha256": hashlib.sha256(text.encode()).hexdigest()})
        cursor = end
    if cursor != len(expected):
        checks[-1]["matched"] = False
    passed = all(p["matched"] for p in checks)
    for i, labels in enumerate(focus):
        if all_pages or warnings or not passed:
            labels.append("全頁詳細確認")
        checks[i]["focus"] = list(dict.fromkeys(labels))
    return {"passed": passed, "page_count": len(pages), "pages": checks,
            "word_sha256": digest(word), "pdf_sha256": digest(pdf),
            "expected_characters": len(expected), "actual_characters": cursor,
            "warnings": sorted(set(warnings)), "all_pages": all_pages,
            "detail_pages": [p["page"] for p in checks if p["focus"]]}


def convert(word, work):
    candidates = [shutil.which("soffice"), shutil.which("libreoffice"),
                  Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "LibreOffice/program/soffice.exe",
                  Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    exe = next((str(x) for x in candidates if x and Path(x).is_file()), None)
    if not exe:
        raise ValueError("LibreOfficeが見つかりません。W-7未実施")
    source = work / "return.docx"
    shutil.copyfile(word, source)
    # Unique profile avoids routing through an open user session.
    subprocess.run([exe, "-env:UserInstallation=" + (work / "profile").as_uri(),
                    "--headless", "--norestore", "--convert-to", "pdf:writer_pdf_Export",
                    "--outdir", str(work), str(source)], capture_output=True, check=True, timeout=120,
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return source, source.with_suffix(".pdf")


def images(pdf, report, folder):
    import pypdfium2 as pdfium
    from PIL import Image, ImageDraw
    with pdfium.PdfDocument(pdf) as doc:
        if len(doc) != report["page_count"]:
            raise ValueError("PDFの抽出頁数と描画頁数が不一致")
        for start in range(0, len(doc), 6):
            count = min(6, len(doc) - start)
            sheet = Image.new("RGB", (390 * min(3, count), 565 * ((count + 2) // 3)), "#dddddd")
            draw = ImageDraw.Draw(sheet)
            for i in range(count):
                n = start + i + 1
                page = doc[n - 1]
                detail = n in report["detail_pages"]
                bitmap = page.render(scale=(1720 if detail else 530) / page.get_height())
                image = bitmap.to_pil().convert("RGB")
                bitmap.close()
                page.close()
                if detail:
                    bands = report["pages"][n - 1]["bands"]
                    if bands:
                        crops = [image.crop((0, int(a * image.height), image.width, int(b * image.height)))
                                 for a, b in bands]
                        enlarged = Image.new("RGB", (image.width, sum(c.height for c in crops) + 16 * (len(crops) - 1)), "#bbbbbb")
                        top = 0
                        for crop in crops:
                            enlarged.paste(crop, (0, top))
                            top += crop.height + 16
                    else:
                        enlarged = image
                    enlarged.save(folder / f"detail-{n}.png")
                image.thumbnail((378, 530))
                x, y = (i % 3) * 390, (i // 3) * 565
                sheet.paste(image, (x + 6, y + 24))
                draw.text((x + 8, y + 5), f"p.{n}" + ("   [detail]" if detail else ""), fill="black")
            sheet.save(folder / f"overview-{start + 1}.png")


def inspect(word, all_pages=False):
    with tempfile.TemporaryDirectory(prefix="precheck-pdf-") as tmp:
        source, pdf = convert(word, Path(tmp).resolve())
        report = compare(source, pdf, all_pages)
        if report["word_sha256"] != digest(word):
            raise ValueError("PDF作成中にWordが変更されました")
        if report["passed"]:
            folder = Path(tempfile.mkdtemp(prefix="precheck-visual-")).resolve()
            try:
                images(pdf, report, folder)
                report["folder"] = str(folder)
                report["images"] = {f.name: digest(f) for f in folder.glob("*.png")}
            except Exception:
                shutil.rmtree(folder)
                raise
        return report


def image_paths(report):
    folder = Path(report["folder"])
    if folder.resolve().parent != Path(tempfile.gettempdir()).resolve() or not folder.name.startswith("precheck-visual-"):
        raise ValueError("Invalid visual preview directory")
    names = {f"overview-{n}.png" for n in range(1, report["page_count"] + 1, 6)}
    names.update(f"detail-{n}.png" for n in report["detail_pages"])
    if names != set(report["images"]):
        raise ValueError("Incomplete visual preview")
    return [folder / name for name in sorted(names)]


def available(report):
    return all(f.is_file() and digest(f) == report["images"][f.name] for f in image_paths(report))


def release(report):
    """Only remove the previews made by this run, never an arbitrary directory."""
    if not report or not report.get("folder"):
        return
    for f in image_paths(report):
        if f.is_file() and digest(f) == report["images"][f.name]:
            f.unlink()
    folder = Path(report["folder"])
    if folder.exists() and not any(folder.iterdir()):
        folder.rmdir()
