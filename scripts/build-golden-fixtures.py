#!/usr/bin/env python3
"""WO-0004A — Golden Fixture 15+15 생성기 (Pickle A).

`fixtures/pptx/golden/` 와 `fixtures/docx/golden/` 에 **복합 문서 15종**과
`fixtures/corrupt/` 에 **비정상 문서 9종**을 만든다. 기존 `base-*`·`complex-*` 픽스처는
선행 워크오더 산출물로 그대로 두고, 이 생성기는 그 옆에 기능 매트릭스를 채운다.

원칙:
  - 실제 OOXML 저작 경로(python-pptx 1.0.2 / python-docx 1.2.0)를 쓴다. 생성 라이브러리로
    만든 문서는 "신규 생성 문서" 계열이고, 기존 `complex-*` 는 "기존 Office 문서" 계열이다.
  - 코어 속성 시각과 ZIP 타임스탬프를 고정해 **재생성 시 바이트가 같다**(결정론).
  - 비정상 픽스처는 전부 작다(수 MB 이하). ZIP Bomb 은 압축 8KB·전개 8MB 로, 테스트가
    한도를 낮춰 넘길 때만 쓴다.

실행: `python3 scripts/build-golden-fixtures.py`
검증: `npx tsx docs/engineering-a/wo-0004/tools/validate-ooxml.ts`
"""
from __future__ import annotations

import datetime
import io
import os
import re
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor as DocxColor
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches as PptxInches, Pt as PptxPt

ROOT = Path(__file__).resolve().parent.parent
PPTX_DIR = ROOT / "fixtures" / "pptx" / "golden"
DOCX_DIR = ROOT / "fixtures" / "docx" / "golden"
CORRUPT_DIR = ROOT / "fixtures" / "corrupt"
ASSET_DIR = Path(__file__).resolve().parent / "fixture-assets"

FIXED_TIME = datetime.datetime(2026, 1, 1, 0, 0, 0)
FIXED_W3CDTF = "2026-01-01T00:00:00Z"

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# --------------------------------------------------------------------------- #
# 공통 유틸
# --------------------------------------------------------------------------- #
def ensure_dirs() -> None:
    for directory in (PPTX_DIR, DOCX_DIR, CORRUPT_DIR, ASSET_DIR):
        directory.mkdir(parents=True, exist_ok=True)


def make_images() -> dict[str, Path]:
    """픽스처용 이미지 — 외부 자산에 의존하지 않도록 여기서 만든다."""
    png = ASSET_DIR / "sample-square.png"
    jpg = ASSET_DIR / "sample-photo.jpg"
    wide = ASSET_DIR / "sample-wide.png"
    if not png.exists():
        image = Image.new("RGB", (320, 320), (36, 64, 120))
        draw = ImageDraw.Draw(image)
        for i in range(320):
            draw.line((0, i, 320, i), fill=(36 + i // 4, 64 + i // 5, 120 + i // 2))
        draw.rectangle((40, 40, 280, 280), outline=(245, 245, 245), width=6)
        draw.text((112, 150), "HD2", fill=(255, 255, 255))
        image.save(png, "PNG", optimize=False)
    if not jpg.exists():
        image = Image.new("RGB", (480, 270), (200, 60, 40))
        draw = ImageDraw.Draw(image)
        for x in range(0, 480, 24):
            draw.rectangle((x, 0, x + 12, 270), fill=(230, 120 + x // 8, 60))
        image.save(jpg, "JPEG", quality=82)
    if not wide.exists():
        image = Image.new("RGBA", (600, 200), (10, 30, 30, 255))
        draw = ImageDraw.Draw(image)
        draw.ellipse((20, 20, 180, 180), fill=(80, 200, 180, 255))
        draw.rectangle((220, 60, 580, 140), fill=(250, 210, 90, 255))
        image.save(wide, "PNG")
    return {"png": png, "jpg": jpg, "wide": wide}


def normalize_zip(path: Path) -> None:
    """ZIP 타임스탬프를 고정해 재생성 바이트를 같게 만든다(결정론)."""
    with zipfile.ZipFile(path) as source:
        entries = [(info.filename, source.read(info.filename)) for info in source.infolist()]
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as target:
        for name, data in entries:
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            target.writestr(info, data)
    path.write_bytes(buffer.getvalue())


AXID_RE = re.compile(r'(<c:(?:axId|crossAx)\b[^>]*\bval=")(-?\d+)(")')


def normalize_chart_axis_ids(path: Path) -> None:
    """차트 `c:axId`/`c:crossAx`를 **결정론적 순번**으로 바꾼다.

    python-pptx는 축 id를 호출마다 난수(음수 포함)로 발급하고, 음수는 OOXML
    `CT_UnsignedInt` 위반이라 Open XML SDK가 invalid로 잡는다(WO-0002A `normalize-axid`).
    부호만 제거하면 값은 유효해지지만 재생성 시 바이트가 달라진다. 여기서는 파트 안에
    처음 등장한 순서대로 `100000001, 100000002, …`를 부여해 **상호 참조를 유지하면서**
    재생성 결정론까지 확보한다. 축 id는 차트 파트 안에서만 참조된다.
    """
    with zipfile.ZipFile(path) as source:
        entries = [(info, source.read(info.filename)) for info in source.infolist()]

    changed = False
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as target:
        for info, data in entries:
            if info.filename.startswith("ppt/charts/") and info.filename.endswith(".xml"):
                text = data.decode("utf-8")
                mapping: dict[str, str] = {}

                def canon(match: re.Match[str]) -> str:
                    value = match.group(2)
                    if value not in mapping:
                        mapping[value] = str(100000001 + len(mapping))
                    return match.group(1) + mapping[value] + match.group(3)

                fixed = AXID_RE.sub(canon, text)
                if fixed != text:
                    data = fixed.encode("utf-8")
                    changed = True
            out = zipfile.ZipInfo(info.filename, date_time=(2026, 1, 1, 0, 0, 0))
            out.compress_type = zipfile.ZIP_DEFLATED
            out.external_attr = 0o600 << 16
            target.writestr(out, data)
    if changed:
        path.write_bytes(buffer.getvalue())


EMBEDDED_TIME_RE = re.compile(
    r"(<dcterms:(?:created|modified)\b[^>]*>)[^<]*(</dcterms:(?:created|modified)>)"
)


def normalize_embedded_workbooks(path: Path) -> None:
    """차트 임베디드 워크북(`ppt/embeddings/*.xlsx`)의 코어 시각을 고정한다.

    python-pptx는 차트 데이터 워크북을 만들 때 현재 시각을 `docProps/core.xml`에 넣는다.
    바깥 ZIP 타임스탬프만 고정해서는 바이트가 매번 달라지므로, 안쪽 XLSX를 풀어 시각만
    바꾸고 **결정론적으로** 다시 묶는다. 내용 파트는 건드리지 않는다.
    """
    with zipfile.ZipFile(path) as source:
        entries = [(info, source.read(info.filename)) for info in source.infolist()]

    def normalize_workbook(data: bytes) -> bytes:
        with zipfile.ZipFile(io.BytesIO(data)) as inner:
            items = [(info.filename, inner.read(info.filename)) for info in inner.infolist()]
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as rebuilt:
            for name, payload in items:
                if name == "docProps/core.xml":
                    payload = EMBEDDED_TIME_RE.sub(
                        lambda match: match.group(1) + "2026-01-01T00:00:00Z" + match.group(2),
                        payload.decode("utf-8"),
                    ).encode("utf-8")
                info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_DEFLATED
                info.external_attr = 0o600 << 16
                rebuilt.writestr(info, payload)
        return out.getvalue()

    changed = False
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as target:
        for info, data in entries:
            if info.filename.startswith("ppt/embeddings/") and info.filename.endswith(".xlsx"):
                normalized = normalize_workbook(data)
                if normalized != data:
                    data = normalized
                    changed = True
            out = zipfile.ZipInfo(info.filename, date_time=(2026, 1, 1, 0, 0, 0))
            out.compress_type = zipfile.ZIP_DEFLATED
            out.external_attr = 0o600 << 16
            target.writestr(out, data)
    if changed:
        path.write_bytes(buffer.getvalue())


def save_pptx(prs: Presentation, path: Path, title: str) -> None:
    props = prs.core_properties
    props.title = title
    props.author = "HD2Lab"
    props.last_modified_by = "HD2Lab"
    props.created = FIXED_TIME
    props.modified = FIXED_TIME
    props.revision = 1
    props.subject = "PKPilot0026 golden fixture"
    prs.save(path)
    normalize_zip(path)
    normalize_chart_axis_ids(path)
    normalize_embedded_workbooks(path)


def save_docx(doc: Document, path: Path, title: str) -> None:
    props = doc.core_properties
    props.title = title
    props.author = "HD2Lab"
    props.last_modified_by = "HD2Lab"
    props.created = FIXED_TIME
    props.modified = FIXED_TIME
    props.revision = 1
    props.subject = "PKPilot0026 golden fixture"
    doc.save(path)
    normalize_zip(path)


CJK = "가나다라마바사 — 漢字テスト · 中文测试 · 한글 혼합"
RTL = "مرحبا بالعالم — العربية داخل مستند"
EMOJI = "검증 ✅ 🧪 📄"


# --------------------------------------------------------------------------- #
# PPTX 15종
# --------------------------------------------------------------------------- #
def pptx_minimal(images):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "최소 덱"
    slide.placeholders[1].text = "한 장 · 제목 슬라이드 레이아웃"
    save_pptx(prs, PPTX_DIR / "01-minimal.pptx", "01 minimal")


def pptx_bullets():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "다단 글머리"
    body = slide.placeholders[1].text_frame
    body.text = "1단계 항목"
    for index, (text, level) in enumerate(
        [("2단계 항목 — 들여쓰기", 1), ("3단계 항목 — 더 깊게", 2), ("2단계 복귀", 1), ("1단계 복귀", 0)]
    ):
        paragraph = body.add_paragraph()
        paragraph.text = text
        paragraph.level = level
        if index == 0:
            paragraph.font.size = PptxPt(18)
    save_pptx(prs, PPTX_DIR / "02-bullets.pptx", "02 bullets")


def pptx_table():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "표 — 병합·열 폭"
    rows, cols = 6, 4
    table = slide.shapes.add_table(rows, cols, PptxInches(0.5), PptxInches(1.4), PptxInches(9), PptxInches(3.6)).table
    headers = ["구분", "1분기", "2분기", "합계"]
    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
        for run in cell.text_frame.paragraphs[0].runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            run.font.bold = True
    for row in range(1, rows):
        for col in range(cols):
            table.cell(row, col).text = f"R{row}C{col}" if col else f"항목 {row}"
    table.cell(1, 0).merge(table.cell(2, 0))
    table.cell(4, 1).merge(table.cell(4, 3))
    table.columns[0].width = PptxInches(2.2)
    save_pptx(prs, PPTX_DIR / "03-table.pptx", "03 table")


def _chart_slide(prs, layout_index, title, kind, categories, series, legend=True):
    slide = prs.slides.add_slide(prs.slide_layouts[layout_index])
    slide.shapes.title.text = title
    data = CategoryChartData()
    data.categories = categories
    for name, values in series:
        data.add_series(name, values)
    frame = slide.shapes.add_chart(
        kind, PptxInches(0.6), PptxInches(1.5), PptxInches(8.8), PptxInches(4.4), data
    )
    chart = frame.chart
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    return chart


def pptx_bar_chart():
    prs = Presentation()
    _chart_slide(
        prs,
        5,
        "묶은 막대 차트",
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        ["1월", "2월", "3월", "4월"],
        [("매출", (12.5, 14.2, 9.8, 17.1)), ("비용", (8.1, 9.4, 7.7, 10.2))],
    )
    save_pptx(prs, PPTX_DIR / "04-bar-chart.pptx", "04 bar chart")


def pptx_line_chart():
    prs = Presentation()
    chart = _chart_slide(
        prs,
        5,
        "선 차트 — 마커·축 제목",
        XL_CHART_TYPE.LINE_MARKERS,
        ["W1", "W2", "W3", "W4", "W5"],
        [("지연", (120, 98, 133, 87, 64)), ("목표", (100, 100, 100, 100, 100))],
    )
    chart.value_axis.has_title = True
    chart.value_axis.axis_title.text_frame.text = "밀리초"
    chart.category_axis.has_title = True
    chart.category_axis.axis_title.text_frame.text = "주차"
    save_pptx(prs, PPTX_DIR / "05-line-chart.pptx", "05 line chart")


def pptx_pie_chart():
    prs = Presentation()
    chart = _chart_slide(
        prs,
        5,
        "원형 차트 — 데이터 레이블",
        XL_CHART_TYPE.PIE,
        ["A", "B", "C", "D"],
        [("점유", (42, 27, 19, 12))],
    )
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.show_percentage = True
    save_pptx(prs, PPTX_DIR / "06-pie-chart.pptx", "06 pie chart")


def pptx_scatter_chart():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "분산형 차트 — 두 시리즈"
    data = XyChartData()
    first = data.add_series("표본 A")
    for x, y in [(1, 2.1), (2, 3.9), (3, 6.2), (4, 7.8), (5, 10.4)]:
        first.add_data_point(x, y)
    second = data.add_series("표본 B")
    for x, y in [(1, 1.2), (2, 2.0), (3, 3.1), (4, 3.8), (5, 5.5)]:
        second.add_data_point(x, y)
    slide.shapes.add_chart(
        XL_CHART_TYPE.XY_SCATTER, PptxInches(0.6), PptxInches(1.5), PptxInches(8.8), PptxInches(4.4), data
    )
    save_pptx(prs, PPTX_DIR / "07-scatter-chart.pptx", "07 scatter chart")


def pptx_images(images):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "이미지 — PNG·JPEG·투명 PNG"
    slide.shapes.add_picture(str(images["png"]), PptxInches(0.4), PptxInches(1.5), PptxInches(2.6), PptxInches(2.6))
    slide.shapes.add_picture(str(images["jpg"]), PptxInches(3.3), PptxInches(1.5), PptxInches(3.2), PptxInches(1.8))
    picture = slide.shapes.add_picture(
        str(images["wide"]), PptxInches(0.4), PptxInches(4.4), PptxInches(6.0), PptxInches(2.0)
    )
    picture.crop_left = 0.1
    picture.crop_right = 0.05
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    slide2.shapes.add_picture(str(images["png"]), PptxInches(4.0), PptxInches(2.0), PptxInches(2.0), PptxInches(2.0))
    save_pptx(prs, PPTX_DIR / "08-images.pptx", "08 images")


def pptx_notes():
    prs = Presentation()
    for index in range(4):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = f"슬라이드 {index + 1} — 발표자 노트"
        body = slide.placeholders[1].text_frame
        body.text = f"본문 {index + 1}"
        body.add_paragraph().text = "노트는 슬라이드와 별도 파트다"
        notes = slide.notes_slide.notes_text_frame
        notes.text = f"노트 {index + 1}: 발표 중 참고 사항.\n둘째 줄도 보존되어야 한다."
    save_pptx(prs, PPTX_DIR / "09-notes.pptx", "09 notes")


def pptx_shapes():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title = slide.shapes.add_textbox(PptxInches(0.5), PptxInches(0.3), PptxInches(9), PptxInches(0.8))
    title.text_frame.text = "도형 — 회전·그룹·연결선"
    shapes = [
        (MSO_SHAPE.ROUNDED_RECTANGLE, 0.6, 1.4, 2.2, 1.2, "둥근 사각형"),
        (MSO_SHAPE.OVAL, 3.2, 1.4, 1.8, 1.8, "타원"),
        (MSO_SHAPE.CHEVRON, 5.5, 1.5, 1.6, 1.4, "화살표"),
        (MSO_SHAPE.STAR_5_POINT, 7.6, 1.4, 1.5, 1.5, "별"),
    ]
    for kind, x, y, cx, cy, text in shapes:
        shape = slide.shapes.add_shape(kind, PptxInches(x), PptxInches(y), PptxInches(cx), PptxInches(cy))
        shape.text_frame.text = text
        shape.rotation = 12
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(0x2E, 0x6B, 0x8A)
        shape.line.color.rgb = RGBColor(0x10, 0x2A, 0x3A)
    group = slide.shapes.add_group_shape()
    group.shapes.add_textbox(PptxInches(1.0), PptxInches(4.0), PptxInches(2.4), PptxInches(0.9)).text_frame.text = "그룹 A"
    group.shapes.add_textbox(PptxInches(3.6), PptxInches(4.0), PptxInches(2.4), PptxInches(0.9)).text_frame.text = "그룹 B"
    connector = slide.shapes.add_connector(1, PptxInches(0.8), PptxInches(5.6), PptxInches(8.6), PptxInches(5.6))
    connector.line.width = PptxPt(2.5)
    save_pptx(prs, PPTX_DIR / "10-shapes.pptx", "10 shapes")


def pptx_unicode():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "유니코드 — 한국어·漢字·العربية·이모지"
    body = slide.placeholders[1].text_frame
    body.text = CJK
    body.add_paragraph().text = RTL
    body.add_paragraph().text = EMOJI
    body.add_paragraph().text = "줄바꿈\n포함 & <XML> 이스케이프 \"따옴표\""
    body.add_paragraph().text = "e\u0301 combining · \u200bzero width · \u00a0nbsp"
    long_text = "아주 긴 문장 " * 40
    box = slide.shapes.add_textbox(PptxInches(0.5), PptxInches(5.2), PptxInches(9), PptxInches(1.4))
    box.text_frame.word_wrap = True
    box.text_frame.text = long_text
    save_pptx(prs, PPTX_DIR / "11-unicode.pptx", "11 unicode")


def pptx_layouts_theme():
    prs = Presentation()
    for index, layout in enumerate(prs.slide_layouts):
        slide = prs.slides.add_slide(layout)
        if slide.shapes.title is not None:
            slide.shapes.title.text = f"레이아웃 {index}: {layout.name}"
        for placeholder in slide.placeholders:
            if placeholder.placeholder_format.idx == 0:
                continue
            if placeholder.has_text_frame:
                placeholder.text_frame.text = f"{placeholder.name} 자리표시자"
    save_pptx(prs, PPTX_DIR / "12-layouts.pptx", "12 layouts")


def pptx_hyperlinks():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "하이퍼링크 — 외부·내부"
    box = slide.shapes.add_textbox(PptxInches(0.6), PptxInches(1.6), PptxInches(8.8), PptxInches(2.4))
    frame = box.text_frame
    paragraph = frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = "HD2Lab GitHub"
    run.hyperlink.address = "https://github.com/HyangDan2"
    second = frame.add_paragraph()
    run2 = second.add_run()
    run2.text = "OOXML 사양"
    run2.hyperlink.address = "https://learn.microsoft.com/office/open-xml/"
    third = frame.add_paragraph()
    third.text = "메일 링크: "
    run3 = third.add_run()
    run3.text = "hyperdimensionaldesignlab@gmail.com"
    run3.hyperlink.address = "mailto:hyperdimensionaldesignlab@gmail.com"
    save_pptx(prs, PPTX_DIR / "13-hyperlinks.pptx", "13 hyperlinks")


def pptx_large_deck():
    prs = Presentation()
    for index in range(48):
        layout = prs.slide_layouts[1] if index % 3 else prs.slide_layouts[5]
        slide = prs.slides.add_slide(layout)
        if slide.shapes.title is not None:
            slide.shapes.title.text = f"대용량 덱 {index + 1:02d}"
        if index % 3:
            body = slide.placeholders[1].text_frame
            body.text = f"항목 {index + 1}-1"
            body.add_paragraph().text = f"항목 {index + 1}-2"
        else:
            table = slide.shapes.add_table(3, 3, PptxInches(0.6), PptxInches(1.6), PptxInches(8.8), PptxInches(2.4)).table
            for row in range(3):
                for col in range(3):
                    table.cell(row, col).text = f"{row}-{col}"
        slide.notes_slide.notes_text_frame.text = f"노트 {index + 1}"
    save_pptx(prs, PPTX_DIR / "14-large-deck.pptx", "14 large deck")


def pptx_mixed(images):
    prs = Presentation()
    cover = prs.slides.add_slide(prs.slide_layouts[0])
    cover.shapes.title.text = "복합 문서 — 전 기능"
    cover.placeholders[1].text = "표 · 차트 · 이미지 · 노트 · 그룹 · 하이퍼링크"
    chart_slide = prs.slides.add_slide(prs.slide_layouts[5])
    chart_slide.shapes.title.text = "차트 + 표"
    data = CategoryChartData()
    data.categories = ["Q1", "Q2", "Q3", "Q4"]
    data.add_series("목표", (10, 20, 30, 40))
    data.add_series("실적", (9, 22, 28, 44))
    chart_slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, PptxInches(0.5), PptxInches(1.4), PptxInches(4.8), PptxInches(3.4), data
    )
    table = chart_slide.shapes.add_table(4, 3, PptxInches(5.5), PptxInches(1.5), PptxInches(4.2), PptxInches(2.4)).table
    for row in range(4):
        for col in range(3):
            table.cell(row, col).text = f"{row}:{col}"
    image_slide = prs.slides.add_slide(prs.slide_layouts[5])
    image_slide.shapes.title.text = "이미지 + 노트"
    image_slide.shapes.add_picture(str(images["png"]), PptxInches(0.8), PptxInches(1.6), PptxInches(3.2), PptxInches(3.2))
    image_slide.notes_slide.notes_text_frame.text = "복합 문서의 노트"
    shape_slide = prs.slides.add_slide(prs.slide_layouts[6])
    group = shape_slide.shapes.add_group_shape()
    group.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptxInches(0.8), PptxInches(1.2), PptxInches(2.0), PptxInches(1.2)).text_frame.text = "그룹 1"
    group.shapes.add_shape(MSO_SHAPE.OVAL, PptxInches(3.2), PptxInches(1.2), PptxInches(1.6), PptxInches(1.2)).text_frame.text = "그룹 2"
    link = shape_slide.shapes.add_textbox(PptxInches(0.8), PptxInches(4.0), PptxInches(6.0), PptxInches(0.8)).text_frame
    link.paragraphs[0].text = "참고: "
    run = link.paragraphs[0].add_run()
    run.text = "PKPilot0026"
    run.hyperlink.address = "https://github.com/HyangDan2/PKPilot0026"
    save_pptx(prs, PPTX_DIR / "15-mixed-complex.pptx", "15 mixed complex")


# --------------------------------------------------------------------------- #
# DOCX 15종
# --------------------------------------------------------------------------- #
def _docx_core(doc: Document, title: str) -> None:
    doc.core_properties.title = title
    doc.core_properties.author = "HD2Lab"


def docx_minimal():
    doc = Document()
    doc.add_paragraph("최소 문서 — 한 문단.")
    save_docx(doc, DOCX_DIR / "01-minimal.docx", "01 minimal")


def docx_headings_styles():
    doc = Document()
    doc.add_heading("제목 Heading 1", level=1)
    doc.add_paragraph("본문 문단입니다. 스타일 계층이 보존되어야 한다.")
    doc.add_heading("Heading 2 — 하위 절", level=2)
    doc.add_paragraph("둘째 수준 본문.")
    doc.add_heading("Heading 3 — 더 깊은 절", level=3)
    doc.add_paragraph("셋째 수준 본문.")
    quote = doc.add_paragraph("인용 스타일 문단", style="Intense Quote")
    quote.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = doc.add_paragraph().add_run("굵게 기울임 밑줄")
    run.bold = True
    run.italic = True
    run.underline = True
    run.font.size = Pt(14)
    run.font.color.rgb = DocxColor(0x1F, 0x3A, 0x5F)
    save_docx(doc, DOCX_DIR / "02-headings-styles.docx", "02 headings styles")


def _shade(cell, hex_fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def docx_table():
    doc = Document()
    doc.add_heading("표 — 병합·음영·정렬", level=1)
    table = doc.add_table(rows=5, cols=4)
    table.style = "Light Grid Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for col, header in enumerate(["구분", "1분기", "2분기", "합계"]):
        cell = table.cell(0, col)
        cell.text = header
        _shade(cell, "1F3A5F")
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.color.rgb = DocxColor(0xFF, 0xFF, 0xFF)
    for row in range(1, 5):
        for col in range(4):
            table.cell(row, col).text = f"{row}-{col}"
    table.cell(1, 0).merge(table.cell(2, 0))
    table.cell(3, 1).merge(table.cell(3, 3))
    save_docx(doc, DOCX_DIR / "03-table.docx", "03 table")


def docx_image(images):
    doc = Document()
    doc.add_heading("이미지 — 인라인 PNG·JPEG", level=1)
    doc.add_paragraph("아래 두 그림은 본문 흐름 안에 들어간다.")
    doc.add_picture(str(images["png"]), width=Inches(2.2))
    doc.add_paragraph("두 번째 그림:")
    doc.add_picture(str(images["jpg"]), width=Inches(4.0))
    doc.add_paragraph("끝 문단 — 이미지 뒤에도 텍스트가 남는다.")
    save_docx(doc, DOCX_DIR / "04-image.docx", "04 image")


def _add_field(paragraph, instruction: str, placeholder: str = "1") -> None:
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instruction)
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = placeholder
    run.append(text)
    fld.append(run)
    paragraph._p.append(fld)


def docx_header_footer():
    doc = Document()
    section = doc.sections[0]
    section.different_first_page_header_footer = True
    header = section.header.paragraphs[0]
    header.text = "HD2Lab — 머리글 (문서 제목)"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("페이지 ")
    _add_field(footer, "PAGE")
    footer.add_run(" / ")
    _add_field(footer, "NUMPAGES")
    doc.add_heading("머리글·바닥글 문서", level=1)
    for index in range(12):
        doc.add_paragraph(f"본문 문단 {index + 1} — 바닥글 페이지 번호 필드가 보존되어야 한다.")
    save_docx(doc, DOCX_DIR / "05-header-footer.docx", "05 header footer")


def _set_columns(section, count: int, space_twips: int = 425) -> None:
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sect_pr.append(cols)
    cols.set(qn("w:num"), str(count))
    cols.set(qn("w:space"), str(space_twips))


def docx_multicolumn():
    doc = Document()
    doc.add_heading("다단 구역 — 2단 → 1단 → 3단", level=1)
    doc.add_paragraph("첫 구역은 2단이다. " + "본문 " * 60)
    second = doc.add_section(WD_SECTION.CONTINUOUS)
    _set_columns(second, 1)
    doc.add_paragraph("둘째 구역은 1단이다. " + "본문 " * 40)
    third = doc.add_section(WD_SECTION.NEW_PAGE)
    _set_columns(third, 3)
    doc.add_paragraph("셋째 구역은 3단이다. " + "본문 " * 50)
    save_docx(doc, DOCX_DIR / "06-multicolumn.docx", "06 multicolumn")


FOOTNOTES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
  <w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> 첫 각주 — 각주 파트는 편집 대상이 아니다.</w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="2"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> 둘째 각주.</w:t></w:r></w:p></w:footnote>
</w:footnotes>"""

FOOTNOTE_STYLES = """<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>"""


def _inject_footnotes(path: Path) -> None:
    """각주 파트·관계·콘텐츠 타입을 ZIP 수준에서 넣는다(python-docx 미지원)."""
    with zipfile.ZipFile(path) as source:
        entries = {info.filename: source.read(info.filename) for info in source.infolist()}
    document = entries["word/document.xml"].decode("utf-8")
    marker = '<w:body>'
    footnote_run = (
        '<w:p><w:r><w:t xml:space="preserve">각주가 달린 문단</w:t></w:r>'
        f'<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'
        '<w:r><w:t xml:space="preserve"> 계속.</w:t></w:r></w:p>'
        '<w:p><w:r><w:t xml:space="preserve">둘째 각주 문단</w:t></w:r>'
        f'<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p>'
    )
    document = document.replace(marker, marker + footnote_run, 1)
    entries["word/document.xml"] = document.encode("utf-8")

    rels = entries["word/_rels/document.xml.rels"].decode("utf-8")
    rels = rels.replace(
        "</Relationships>",
        f'<Relationship Id="rIdFootnotes1" Type="{R}/footnotes" Target="footnotes.xml"/></Relationships>',
    )
    entries["word/_rels/document.xml.rels"] = rels.encode("utf-8")

    content_types = entries["[Content_Types].xml"].decode("utf-8")
    content_types = content_types.replace(
        "</Types>",
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>',
    )
    entries["[Content_Types].xml"] = content_types.encode("utf-8")

    styles = entries["word/styles.xml"].decode("utf-8")
    styles = styles.replace("</w:styles>", FOOTNOTE_STYLES + "</w:styles>")
    entries["word/styles.xml"] = styles.encode("utf-8")

    entries["word/footnotes.xml"] = FOOTNOTES_XML.encode("utf-8")

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as target:
        for name, data in entries.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            target.writestr(info, data)
    path.write_bytes(buffer.getvalue())


def docx_footnotes():
    doc = Document()
    doc.add_heading("각주 — 별도 파트 보존", level=1)
    doc.add_paragraph("각주 인용이 들어간 문단이 본문에 있다. " + "본문 " * 30)
    doc.add_paragraph("보통 문단.")
    path = DOCX_DIR / "07-footnotes.docx"
    save_docx(doc, path, "07 footnotes")
    _inject_footnotes(path)


TOC_XML = (
    '<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
    '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    '<w:r><w:t>목차는 열 때 갱신된다.</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
)


def docx_toc():
    doc = Document()
    body = doc.element.body
    toc_paragraph = doc.add_paragraph("목차")
    toc_paragraph.runs[0].bold = True
    # 필드 코드는 문단 XML 로 직접 넣는다.
    from lxml import etree

    wrapper = etree.fromstring(f'<w:root xmlns:w="{W}">{TOC_XML}</w:root>')
    body.insert(list(body).index(toc_paragraph._p) + 1, wrapper[0])
    doc.add_page_break()
    doc.add_heading("1장 — 개요", level=1)
    doc.add_paragraph("목차 항목 1의 본문.")
    doc.add_heading("1.1 절", level=2)
    doc.add_paragraph("목차 항목 1.1의 본문.")
    doc.add_heading("2장 — 세부", level=1)
    doc.add_paragraph("목차 항목 2의 본문.")
    save_docx(doc, DOCX_DIR / "08-toc.docx", "08 toc")


def docx_numbering():
    doc = Document()
    doc.add_heading("번호 목록 — 다단", level=1)
    for index in range(1, 4):
        doc.add_paragraph(f"번호 항목 {index}", style="List Number")
    doc.add_paragraph("하위 글머리 A", style="List Bullet 2")
    doc.add_paragraph("하위 글머리 B", style="List Bullet 3")
    doc.add_paragraph("다시 번호 항목", style="List Number")
    doc.add_paragraph("번호 2", style="List Number 2")
    doc.add_paragraph("번호 3", style="List Number 2")
    save_docx(doc, DOCX_DIR / "09-numbering.docx", "09 numbering")


def docx_unicode():
    doc = Document()
    doc.add_heading("유니코드 — 한국어·漢字·العربية·이모지", level=1)
    doc.add_paragraph(CJK)
    doc.add_paragraph(RTL)
    doc.add_paragraph(EMOJI)
    doc.add_paragraph('이스케이프 & <XML> "따옴표" — 줄바꿈은 문단으로')
    paragraph = doc.add_paragraph("긴 문장: " + "데이터 보존 검증 " * 50)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    save_docx(doc, DOCX_DIR / "10-unicode.docx", "10 unicode")


def docx_hyperlinks_bookmarks():
    doc = Document()
    doc.add_heading("하이퍼링크와 북마크", level=1)
    paragraph = doc.add_paragraph()
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), "rIdLink1")
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "HD2Lab GitHub"
    run.append(text)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    paragraph.add_run(" — 외부 링크는 자동으로 열지 않는다.")

    bookmark_paragraph = doc.add_paragraph("북마크 위치: ")
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), "10")
    start.set(qn("w:name"), "HD2_ANCHOR")
    bookmark_paragraph._p.append(start)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "10")
    bookmark_paragraph._p.append(end)

    link_paragraph = doc.add_paragraph()
    internal = OxmlElement("w:hyperlink")
    internal.set(qn("w:anchor"), "HD2_ANCHOR")
    internal_run = OxmlElement("w:r")
    internal_text = OxmlElement("w:t")
    internal_text.text = "북마크로 이동"
    internal_run.append(internal_text)
    internal.append(internal_run)
    link_paragraph._p.append(internal)

    path = DOCX_DIR / "11-hyperlinks-bookmarks.docx"
    save_docx(doc, path, "11 hyperlinks bookmarks")
    with zipfile.ZipFile(path) as source:
        entries = {info.filename: source.read(info.filename) for info in source.infolist()}
    rels = entries["word/_rels/document.xml.rels"].decode("utf-8")
    rels = rels.replace(
        "</Relationships>",
        f'<Relationship Id="rIdLink1" Type="{R}/hyperlink" Target="https://github.com/HyangDan2" TargetMode="External"/></Relationships>',
    )
    entries["word/_rels/document.xml.rels"] = rels.encode("utf-8")
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as target:
        for name, data in entries.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            target.writestr(info, data)
    path.write_bytes(buffer.getvalue())


def docx_styles_theme():
    doc = Document()
    doc.add_heading("사용자 스타일과 테마", level=1)
    from docx.enum.style import WD_STYLE_TYPE

    style = doc.styles.add_style("HD2 Callout", WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = doc.styles["Normal"]
    style.font.size = Pt(13)
    style.font.color.rgb = DocxColor(0xB0, 0x2A, 0x2A)
    style.paragraph_format.left_indent = Inches(0.4)
    style.paragraph_format.space_before = Pt(10)
    doc.add_paragraph("사용자 정의 문단 스타일이 적용된 문단.", style="HD2 Callout")
    char_style = doc.styles.add_style("HD2 Emphasis", WD_STYLE_TYPE.CHARACTER)
    char_style.font.italic = True
    char_style.font.color.rgb = DocxColor(0x0F, 0x6B, 0x5A)
    run = doc.add_paragraph().add_run("문자 스타일이 적용된 구간")
    run.style = "HD2 Emphasis"
    doc.add_paragraph("본문은 기본 스타일.")
    save_docx(doc, DOCX_DIR / "12-styles-theme.docx", "12 styles theme")


def docx_large_doc():
    doc = Document()
    doc.add_heading("대용량 문서 — 150문단 + 표 10개", level=1)
    for index in range(150):
        doc.add_paragraph(f"문단 {index + 1}: {CJK} 자동 회귀 기준 문단.")
        if index % 15 == 0:
            table = doc.add_table(rows=3, cols=3)
            table.style = "Light Grid Accent 1"
            for row in range(3):
                for col in range(3):
                    table.cell(row, col).text = f"T{index}-{row}-{col}"
    save_docx(doc, DOCX_DIR / "13-large-doc.docx", "13 large doc")


def docx_nested_table():
    doc = Document()
    doc.add_heading("중첩 표와 구역 방향 전환", level=1)
    outer = doc.add_table(rows=3, cols=2)
    outer.style = "Table Grid"
    outer.cell(0, 0).text = "바깥 표 (0,0)"
    outer.cell(0, 1).text = "바깥 표 (0,1)"
    inner = outer.cell(1, 0).add_table(rows=2, cols=2)
    inner.cell(0, 0).text = "안쪽 (0,0)"
    inner.cell(0, 1).text = "안쪽 (0,1)"
    inner.cell(1, 0).text = "안쪽 (1,0)"
    inner.cell(1, 1).text = "안쪽 (1,1)"
    outer.cell(1, 1).text = "중첩 표 옆 셀"
    doc.add_paragraph("표 뒤 문단.")
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE
    width, height = section.page_width, section.page_height
    section.page_width, section.page_height = height, width
    doc.add_paragraph("가로 방향 구역의 첫 문단.")
    save_docx(doc, DOCX_DIR / "14-nested-table.docx", "14 nested table")


def docx_mixed(images):
    doc = Document()
    doc.add_heading("복합 문서 — 표·이미지·머리글·다단·스타일", level=1)
    section = doc.sections[0]
    section.header.paragraphs[0].text = "복합 문서 머리글"
    _set_columns(section, 2)
    doc.add_paragraph("2단 본문 첫 문단. " + "데이터 " * 40)
    doc.add_picture(str(images["png"]), width=Inches(1.8))
    table = doc.add_table(rows=4, cols=3)
    table.style = "Light Grid Accent 1"
    for row in range(4):
        for col in range(3):
            table.cell(row, col).text = f"{row}:{col}"
    doc.add_heading("그림과 표 뒤 절", level=2)
    doc.add_paragraph(RTL)
    doc.add_paragraph(EMOJI)
    save_docx(doc, DOCX_DIR / "15-mixed-complex.docx", "15 mixed complex")


# --------------------------------------------------------------------------- #
# 비정상 픽스처 — 작고 결정론적
# --------------------------------------------------------------------------- #
def _zip_entries(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as archive:
        return {info.filename: archive.read(info.filename) for info in archive.infolist()}


def _write_zip(path: Path, entries: dict[str, bytes], compress: bool = True) -> None:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED if compress else zipfile.ZIP_STORED) as target:
        for name, data in entries.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED if compress else zipfile.ZIP_STORED
            info.external_attr = 0o600 << 16
            target.writestr(info, data)
    path.write_bytes(buffer.getvalue())


def corrupt_fixtures() -> None:
    base_pptx = _zip_entries(PPTX_DIR / "01-minimal.pptx")
    base_docx = _zip_entries(DOCX_DIR / "01-minimal.docx")

    # 1) 잘린 ZIP — 중앙 디렉터리 소실
    whole = (PPTX_DIR / "01-minimal.pptx").read_bytes()
    (CORRUPT_DIR / "truncated.pptx").write_bytes(whole[: int(len(whole) * 0.6)])

    # 2) [Content_Types].xml 없음
    entries = dict(base_docx)
    entries.pop("[Content_Types].xml", None)
    _write_zip(CORRUPT_DIR / "missing-content-types.docx", entries)

    # 3) XML well-formedness 위반
    entries = dict(base_pptx)
    slide_name = next(name for name in entries if re.match(r"ppt/slides/slide\d+\.xml$", name))
    entries[slide_name] = entries[slide_name].decode("utf-8").replace("</p:sld>", "</p:sld", 1).encode("utf-8")
    _write_zip(CORRUPT_DIR / "bad-xml.pptx", entries)

    # 4) dangling relationship — 대상 파트 삭제
    entries = dict(base_docx)
    entries.pop("word/styles.xml", None)
    _write_zip(CORRUPT_DIR / "dangling-relationship.docx", entries)

    # 5) 관계 Id 중복
    entries = dict(base_docx)
    rels_name = "word/_rels/document.xml.rels"
    rels = entries[rels_name].decode("utf-8")
    first_id = re.search(r'Id="(rId\d+)"', rels)
    if first_id:
        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Id="{first_id.group(1)}" Type="{R}/styles" Target="stylesheet-dup.xml"/></Relationships>',
        )
    entries[rels_name] = rels.encode("utf-8")
    _write_zip(CORRUPT_DIR / "duplicate-relationship-id.docx", entries)

    # 6) ZIP Slip — 상위 탈출 엔트리
    entries = dict(base_pptx)
    entries["../evil.xml"] = b"<evil/>"
    _write_zip(CORRUPT_DIR / "path-traversal.pptx", entries)

    # 7) XXE — 외부 엔티티 선언
    entries = dict(base_docx)
    document = entries["word/document.xml"].decode("utf-8")
    doctype = (
        '<!DOCTYPE w:document [ <!ENTITY xxe SYSTEM "http://127.0.0.1:9/xxe"> ]>'
    )
    document = re.sub(r"(<\?xml[^>]*\?>)", r"\1" + doctype, document, count=1)
    document = document.replace("<w:body>", "<w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p>", 1)
    entries["word/document.xml"] = document.encode("utf-8")
    _write_zip(CORRUPT_DIR / "xxe.docx", entries)

    # 8) ZIP Bomb — 작은 압축으로 큰 전개(8MB). 기본 한도 안이므로 테스트가 낮춘 한도로 넘긴다.
    entries = dict(base_pptx)
    entries["ppt/media/bomb.bin"] = b"\0" * (8 * 1024 * 1024)
    _write_zip(CORRUPT_DIR / "zip-bomb.pptx", entries)

    # 9) 암호화 스텁 — EncryptedPackage/EncryptionInfo 가 있는 ZIP
    entries = dict(base_docx)
    entries["EncryptedPackage"] = b"\x30" * 2048
    entries["EncryptionInfo"] = b"<encryption/>"
    _write_zip(CORRUPT_DIR / "encrypted-stub.docx", entries)


def macro_fixture() -> None:
    """매크로 식별용 픽스처 — 매크로는 실행하지 않고 보존·식별만 한다."""
    entries = _zip_entries(PPTX_DIR / "01-minimal.pptx")
    entries["ppt/vbaProject.bin"] = b"\xd0\xcf\x11\xe0macro-stub" + b"\0" * 256
    content_types = entries["[Content_Types].xml"].decode("utf-8")
    content_types = content_types.replace(
        "</Types>",
        '<Override PartName="/ppt/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
    )
    entries["[Content_Types].xml"] = content_types.encode("utf-8")
    _write_zip(PPTX_DIR / "16-macro-flagged.pptx", entries)


def main() -> None:
    ensure_dirs()
    images = make_images()
    pptx_minimal(images)
    pptx_bullets()
    pptx_table()
    pptx_bar_chart()
    pptx_line_chart()
    pptx_pie_chart()
    pptx_scatter_chart()
    pptx_images(images)
    pptx_notes()
    pptx_shapes()
    pptx_unicode()
    pptx_layouts_theme()
    pptx_hyperlinks()
    pptx_large_deck()
    pptx_mixed(images)

    docx_minimal()
    docx_headings_styles()
    docx_table()
    docx_image(images)
    docx_header_footer()
    docx_multicolumn()
    docx_footnotes()
    docx_toc()
    docx_numbering()
    docx_unicode()
    docx_hyperlinks_bookmarks()
    docx_styles_theme()
    docx_large_doc()
    docx_nested_table()
    docx_mixed(images)

    corrupt_fixtures()
    macro_fixture()
    print("golden fixtures:", len(list(PPTX_DIR.glob('*.pptx'))), "pptx,",
          len(list(DOCX_DIR.glob('*.docx'))), "docx,",
          len(list(CORRUPT_DIR.glob('*'))), "corrupt")


if __name__ == "__main__":
    main()
