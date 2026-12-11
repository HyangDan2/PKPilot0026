#!/usr/bin/env python3
"""WO-0004B B408 — XLSX Golden Fixture 생성기.

`fixtures/xlsx/golden/`에 **실제 Excel 파일 18종**을, `fixtures/xlsx/corrupt/`에
경계·공격 문서 12종을 만든다. 모든 파일은 openpyxl 3.1.5로 만들고, ZIP 엔트리
순서·타임스탬프·압축 수준을 고정해 **같은 환경에서 다시 실행하면 같은 바이트**가 나온다.

실행: `python3 scripts/build-xlsx-golden-fixtures.py`

정규화 규칙
  1. `docProps/core.xml`의 created/modified를 2026-01-01T00:00:00Z로 고정
  2. 모든 ZIP 엔트리의 date_time을 (2026,1,1,0,0,0)으로 고정, 순서는 원본 유지
  3. `[Content_Types].xml`을 첫 엔트리로
  4. 생성 시각이 들어가는 파트가 더 있으면 아래 FIXED_ISO 문자열 치환
"""
from __future__ import annotations

import base64
import io
import json
import math
import os
import re
import shutil
import struct
import zipfile
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.drawing.image import Image as XlImage
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
GOLDEN = ROOT / "fixtures" / "xlsx" / "golden"
CORRUPT = ROOT / "fixtures" / "xlsx" / "corrupt"
FIXED = datetime(2026, 1, 1, tzinfo=timezone.utc)
FIXED_ISO = "2026-01-01T00:00:00Z"
ZIP_DATE = (2026, 1, 1, 0, 0, 0)

PIXEL_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)


# ── ZIP 정규화 ───────────────────────────────────────────────────────────


FONT_CHILD_ORDER = [
    "b",
    "i",
    "strike",
    "condense",
    "extend",
    "outline",
    "shadow",
    "u",
    "vertAlign",
    "sz",
    "color",
    "name",
    "family",
    "charset",
    "scheme",
]


def _reorder_font_children(xml: str) -> str:
    """CT_Font 자식을 스키마 순서로 정렬한다(openpyxl은 name→color→sz 순으로 쓴다)."""

    def fix(match: re.Match) -> str:
        inner = match.group(1)
        children = re.findall(r"<([A-Za-z]+)\b[^>]*/>", inner)
        if not children:
            return match.group(0)
        parts = re.findall(r"<[A-Za-z]+\b[^>]*/>", inner)
        ranked = sorted(
            enumerate(parts),
            key=lambda pair: (FONT_CHILD_ORDER.index(children[pair[0]]) if children[pair[0]] in FONT_CHILD_ORDER else 99, pair[0]),
        )
        return "<font>" + "".join(part for _, part in ranked) + "</font>"

    return re.sub(r"<font>(.*?)</font>", fix, xml)


def _fix_core_times(xml: str) -> str:
    """openpyxl은 저장할 때 modified를 현재 시각으로 덮어쓴다 — 고정값으로 되돌린다."""
    xml = re.sub(
        r"(<dcterms:created[^>]*>)[^<]*(</dcterms:created>)",
        rf"\g<1>{FIXED_ISO}\g<2>",
        xml,
    )
    xml = re.sub(
        r"(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)",
        rf"\g<1>{FIXED_ISO}\g<2>",
        xml,
    )
    return xml


def normalize_zip(raw: bytes, extra: list[tuple[str, bytes]] | None = None) -> bytes:
    """엔트리 순서 유지 + 고정 타임스탬프 + [Content_Types].xml 첫 엔트리."""
    src = zipfile.ZipFile(io.BytesIO(raw))
    items = [(info.filename, src.read(info.filename)) for info in src.infolist()]
    src.close()
    items = [
        (name, _reorder_font_children(data.decode("utf-8")).encode("utf-8") if name == "xl/styles.xml" else data)
        for name, data in items
    ]
    items = [
        (name, _fix_core_times(data.decode("utf-8")).encode("utf-8") if name == "docProps/core.xml" else data)
        for name, data in items
    ]
    if extra:
        existing = {name for name, _ in items}
        for name, data in extra:
            if name not in existing:
                items.append((name, data))
    items = [(name, data) for name, data in items if not name.endswith("/")]
    items.sort(key=lambda pair: (0 if pair[0] == "[Content_Types].xml" else 1,))
    # 정렬은 첫 엔트리만 끌어올리고 나머지는 원래 순서를 유지한다(안정 정렬).
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for name, data in items:
            info = zipfile.ZipInfo(name, date_time=ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, data)
    return out.getvalue()


def rewrite_part(raw: bytes, name: str, transform) -> bytes:
    """ZIP 안 한 파트의 텍스트를 바꿔 다시 묶는다."""
    src = zipfile.ZipFile(io.BytesIO(raw))
    items = [(info.filename, src.read(info.filename)) for info in src.infolist()]
    src.close()
    changed = []
    for entry, data in items:
        if entry == name:
            data = transform(data.decode("utf-8")).encode("utf-8")
        changed.append((entry, data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for entry, data in changed:
            info = zipfile.ZipInfo(entry, date_time=ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, data)
    return out.getvalue()


def add_relationship(raw: bytes, rels_part: str, rel_xml: str, base_rels: str) -> bytes:
    """`_rels/*.rels`에 Relationship을 덧붙인다(없으면 만든다)."""
    src = zipfile.ZipFile(io.BytesIO(raw))
    names = src.namelist()
    data = src.read(rels_part).decode("utf-8") if rels_part in names else base_rels
    src.close()
    if rel_xml in data:
        return raw
    data = data.replace("</Relationships>", f"{rel_xml}</Relationships>")
    if rels_part in names:
        return rewrite_part(raw, rels_part, lambda _old: data)
    with zipfile.ZipFile(io.BytesIO(raw)) as src2:
        items = [(info.filename, src2.read(info.filename)) for info in src2.infolist()]
    items.append((rels_part, data.encode("utf-8")))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for entry, entry_data in items:
            info = zipfile.ZipInfo(entry, date_time=ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, entry_data)
    return out.getvalue()


def add_content_type(raw: bytes, override: str) -> bytes:
    return rewrite_part(
        raw,
        "[Content_Types].xml",
        lambda xml: xml.replace("</Types>", f"{override}</Types>"),
    )


# ── 공통 빌더 ────────────────────────────────────────────────────────────


def new_book(title: str) -> Workbook:
    wb = Workbook()
    wb.properties.title = title
    wb.properties.creator = "PKPilot0026 golden fixture"
    wb.properties.created = FIXED
    wb.properties.modified = FIXED
    wb.properties.lastModifiedBy = "PKPilot0026"
    wb.properties.description = "WO-0004B B408 golden fixture"
    return wb


def finish(wb: Workbook, name: str, extra: list[tuple[str, bytes]] | None = None) -> dict:
    buf = io.BytesIO()
    wb.save(buf)
    raw = normalize_zip(buf.getvalue(), extra)
    target = GOLDEN / f"{name}.xlsx"
    target.write_bytes(raw)
    return describe(name, raw)


def describe(name: str, raw: bytes) -> dict:
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        names = [n for n in zf.namelist() if not n.endswith("/")]
        total = sum(zf.getinfo(n).file_size for n in names)
    return {"name": name, "bytes": len(raw), "parts": len(names), "uncompressedBytes": total}


def add_data(wb: Workbook, rows: int, columns: int, title: str = "데이터"):
    ws = wb.active
    ws.title = title
    headers = ["번호", "항목", "수량", "단가", "금액", "비고"][:columns]
    for index, header in enumerate(headers, start=1):
        ws.cell(row=1, column=index, value=header).font = Font(bold=True)
    for index in range(1, rows + 1):
        row = index + 1
        ws.cell(row=row, column=1, value=index)
        ws.cell(row=row, column=2, value=f"항목 {index}")
        ws.cell(row=row, column=3, value=(index % 17) + 1)
        ws.cell(row=row, column=4, value=1000 + (index % 500))
        if columns >= 5:
            ws.cell(row=row, column=5, value=f"=C{row}*D{row}")
        if columns >= 6:
            ws.cell(row=row, column=6, value="확인 필요" if index % 25 == 0 else None)
    ws.freeze_panes = "A2"
    return ws


# ── 01~15 정상 문서 ──────────────────────────────────────────────────────


def fixture_01_minimal():
    wb = new_book("최소 워크북")
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "안녕하세요"
    ws["B2"] = 42
    ws["C3"] = 3.14
    return finish(wb, "01-minimal")


def fixture_02_formulas():
    wb = new_book("수식")
    ws = wb.active
    ws.title = "수식"
    for index, value in enumerate([10, 20, 30, 40, 50], start=1):
        ws.cell(row=index, column=1, value=value)
    ws["B1"] = "=SUM(A1:A5)"
    ws["B2"] = "=AVERAGE(A1:A5)"
    ws["B3"] = '=IF(B1>100,"많음","적음")'
    ws["B4"] = "=COUNT(A1:A5)"
    ws["B5"] = "=MAX(A1:A5)-MIN(A1:A5)"
    ws["C1"] = "=$A$1+A2"
    ws["C2"] = "=ROUND(B2,1)"
    ws["C3"] = "=A1*2+A2/2"
    ws["C4"] = "=CONCATENATE(\"합계\",\" \",B1)"
    ws["D1"] = "=SUM(A1:A5)/COUNT(A1:A5)"
    ws2 = wb.create_sheet("참조")
    ws2["A1"] = "=수식!B1"
    ws2["A2"] = "=수식!$B$2*2"
    return finish(wb, "02-formulas")


def fixture_03_styles():
    wb = new_book("서식")
    ws = wb.active
    ws.title = "서식"
    thin = Side(style="thin", color="FF808080")
    for row in range(1, 9):
        for column in range(1, 5):
            cell = ws.cell(row=row, column=column, value=f"R{row}C{column}")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws["A1"].font = Font(name="맑은 고딕", size=16, bold=True, color="FFFFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="FF1F4E78")
    ws["A2"].font = Font(italic=True, underline="single", color="FFC00000")
    ws["A3"].font = Font(strike=True, size=9)
    ws["B1"].number_format = "#,##0.00"
    ws["B2"].number_format = "0.00%"
    ws["B3"].number_format = "yyyy-mm-dd"
    ws["B3"] = datetime(2026, 12, 12)
    ws["B4"].number_format = "₩#,##0"
    ws["C1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["C2"].alignment = Alignment(textRotation=45)
    ws["C3"].fill = PatternFill("solid", fgColor="FFFFF2CC")
    ws["D1"].fill = PatternFill("gray125")
    return finish(wb, "03-styles")


def fixture_04_merges():
    wb = new_book("병합")
    ws = wb.active
    ws.title = "병합"
    ws["A1"] = "분기별 매출 보고서"
    ws.merge_cells("A1:D1")
    ws["A2"] = "상반기"
    ws.merge_cells("A2:A4")
    ws["B2"] = "1분기"
    ws["B3"] = "2분기"
    ws["B4"] = "합계"
    ws["C2"] = 120
    ws["C3"] = 90
    ws["C4"] = "=SUM(C2:C3)"
    ws["B5"] = "비고"
    ws.merge_cells("B5:D6")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 30
    ws.column_dimensions["E"].hidden = True
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    return finish(wb, "04-merges")


def fixture_05_conditional():
    wb = new_book("조건부 서식")
    ws = wb.active
    ws.title = "조건부"
    ws["A1"] = "점수"
    ws["B1"] = "평가"
    for index, score in enumerate([95, 82, 67, 51, 88, 73], start=2):
        ws.cell(row=index, column=1, value=score)
        ws.cell(row=index, column=2, value=f"=IF(A{index}>=90,\"우수\",IF(A{index}>=70,\"보통\",\"미달\"))")
    ws.conditional_formatting.add(
        "A2:A7", CellIsRule(operator="greaterThan", formula=["90"], fill=PatternFill("solid", fgColor="FFC6EFCE"))
    )
    ws.conditional_formatting.add(
        "A2:A7", CellIsRule(operator="lessThan", formula=["60"], fill=PatternFill("solid", fgColor="FFFFC7CE"))
    )
    ws.conditional_formatting.add("A2:A7", ColorScaleRule(start_type="min", start_color="FFF8696B", end_type="max", end_color="FF63BE7B"))
    ws.conditional_formatting.add("B2:B7", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=100, color="FF638EC6"))
    ws.conditional_formatting.add("B2:B7", IconSetRule("3TrafficLights1", "num", [0, 33, 67]))
    ws.conditional_formatting.add("B2:B7", FormulaRule(formula=['$A2=88'], fill=PatternFill("solid", fgColor="FFFFFF00")))
    dv = DataValidation(type="list", formula1='"우수,보통,미달"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("B2:B7")
    ws.auto_filter.ref = "A1:B7"
    return finish(wb, "05-conditional")


def fixture_06_table():
    wb = new_book("표")
    ws = wb.active
    ws.title = "표"
    rows = [
        ["지역", "매출", "비용", "이익"],
        ["서울", 120, 80, "=B2-C2"],
        ["부산", 90, 60, "=B3-C3"],
        ["대구", 75, 55, "=B4-C4"],
        ["광주", 40, 35, "=B5-C5"],
        ["합계", "=SUM(B2:B5)", "=SUM(C2:C5)", "=SUM(D2:D5)"],
    ]
    for row in rows:
        ws.append(row)
    table = Table(displayName="SalesTable", ref="A1:D6", totalsRowCount=1)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    for column, width in zip("ABCD", (12, 12, 12, 12)):
        ws.column_dimensions[column].width = width
    return finish(wb, "06-table")


def chart_book(name: str, kind: str):
    wb = new_book(f"차트 {kind}")
    ws = wb.active
    ws.title = "데이터"
    ws.append(["분기", "매출", "비용"])
    for label, sales, cost in [("1분기", 120, 80), ("2분기", 150, 95), ("3분기", 90, 70), ("4분기", 180, 110)]:
        ws.append([label, sales, cost])
    chart = BarChart() if kind == "bar" else LineChart() if kind == "line" else PieChart()
    chart.title = f"{kind} 차트"
    data = Reference(ws, min_col=2, min_row=1, max_col=2 if kind == "bar" else 3, max_row=5)
    cats = Reference(ws, min_col=1, min_row=2, max_row=5)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    if kind == "bar":
        chart.y_axis.title = "금액"
        chart.x_axis.title = "분기"
    ws.add_chart(chart, "F2")
    if kind == "multi":
        pie = PieChart()
        pie.title = "매출 비중"
        pie.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
        pie.set_categories(cats)
        ws.add_chart(pie, "F20")
    return wb


def fixture_07_chart_bar():
    return finish(chart_book("07-chart-bar", "bar"), "07-chart-bar")


def fixture_08_chart_multi():
    wb = chart_book("08-chart-multi", "multi")
    line = LineChart()
    line.title = "추이"
    ws = wb["데이터"]
    line.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=5), titles_from_data=True)
    line.set_categories(Reference(ws, min_col=1, min_row=2, max_row=5))
    ws.add_chart(line, "F38")
    return finish(wb, "08-chart-multi")


def fixture_09_images():
    wb = new_book("그림")
    ws = wb.active
    ws.title = "그림"
    ws["A1"] = "아래 그림은 모델이 표현하지 않는 드로잉 개체다."
    image_path = ROOT / "fixtures" / "xlsx" / "golden" / "_pixel.png"
    image_path.write_bytes(PIXEL_PNG)
    for anchor in ("A3", "C3", "A12"):
        image = XlImage(str(image_path))
        image.width = 64
        image.height = 64
        ws.add_image(image, anchor)
    raw = finish(wb, "09-images")
    image_path.unlink()
    return raw


def fixture_10_comments():
    wb = new_book("메모")
    ws = wb.active
    ws.title = "메모"
    ws["A1"] = "메모가 있는 셀"
    ws["A1"].comment = Comment("검토 필요 — 12월 12일", "PKPilot0026")
    ws["B2"] = 123
    ws["B2"].comment = Comment("단가 재확인", "PKPilot0026")
    ws["C3"] = "=B2*2"
    ws["C3"].comment = Comment("수식 결과 캐시 없음", "PKPilot0026")
    return finish(wb, "10-comments")


def fixture_11_defined_names():
    wb = new_book("정의된 이름")
    ws = wb.active
    ws.title = "보고서"
    add_data(wb, 12, 4, "보고서")
    from openpyxl.workbook.defined_name import DefinedName

    wb.defined_names.add(DefinedName("총금액", attr_text="보고서!$D$2:$D$13"))
    wb.defined_names.add(DefinedName("머리글", attr_text="보고서!$A$1:$D$1"))
    ws.defined_names.add(DefinedName("현재범위", attr_text="보고서!$A$1:$D$13"))
    ws.print_area = "A1:D13"
    ws.print_title_rows = "1:1"
    ws.print_options.horizontalCentered = True
    return finish(wb, "11-defined-names")


def fixture_12_panes_hidden():
    wb = new_book("틀 고정·숨김")
    ws = wb.active
    ws.title = "고정"
    add_data(wb, 8, 5, "고정")
    ws.freeze_panes = "B2"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "FF00B0F0"
    ws.row_dimensions[4].hidden = True
    ws.column_dimensions["F"].hidden = True
    hidden = wb.create_sheet("숨김")
    hidden["A1"] = "이 시트는 숨김 상태다."
    hidden.sheet_state = "hidden"
    very = wb.create_sheet("아주숨김")
    very["A1"] = "veryHidden"
    very.sheet_state = "veryHidden"
    return finish(wb, "12-panes-hidden")


def fixture_13_unicode():
    wb = new_book("유니코드")
    ws = wb.active
    ws.title = "유니코드"
    values = [
        "한국어 문장입니다 — 띄어쓰기, 문장부호, ¾, ①",
        "日本語の文章と漢字の混在",
        "العربية نص من اليمين إلى اليسار",
        "Emoji: 😀🚀📊🧪 · ZWJ 가족: 👨‍👩‍👧‍👦",
        "Combining: e\u0301 e\u0301 a\u0308",
        "줄바꿈이 있는\n여러 줄 셀입니다.",
        "매우 긴 문장 " * 40,
        "<>&\"' 특수문자",
    ]
    for index, value in enumerate(values, start=1):
        ws.cell(row=index, column=1, value=value)
        ws.cell(row=index, column=2, value=index)
    ws.cell(row=6, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    return finish(wb, "13-unicode")


def fixture_14_large_2000():
    wb = new_book("대용량 2000행")
    ws = add_data(wb, 2000, 6, "대량 데이터")
    ws.auto_filter.ref = "A1:F2001"
    return finish(wb, "14-large-2000")


def fixture_15_mixed_complex():
    wb = new_book("복합")
    ws = wb.active
    ws.title = "종합"
    ws.append(["지역", "매출", "비용", "이익", "평가"])
    for label, sales, cost in [("서울", 120, 80), ("부산", 90, 60), ("대구", 75, 55), ("광주", 40, 35)]:
        row = ws.max_row + 1
        ws.append([label, sales, cost, f"=B{row}-C{row}", f'=IF(D{row}>30,"우수","보통")'])
    table = Table(displayName="MixedTable", ref="A1:E5")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(table)
    ws.merge_cells("G1:J1")
    ws["G1"] = "종합 보고서"
    ws["A7"] = "메모 대상"
    ws["A7"].comment = Comment("복합 픽스처 메모", "PKPilot0026")
    ws.conditional_formatting.add(
        "D2:D5", CellIsRule(operator="greaterThan", formula=["30"], fill=PatternFill("solid", fgColor="FFC6EFCE"))
    )
    image_path = ROOT / "fixtures" / "xlsx" / "golden" / "_pixel.png"
    image_path.write_bytes(PIXEL_PNG)
    image = XlImage(str(image_path))
    image.width = 48
    image.height = 48
    ws.add_image(image, "G3")
    chart = BarChart()
    chart.title = "지역별 이익"
    chart.add_data(Reference(ws, min_col=4, min_row=1, max_row=5), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=5))
    ws.add_chart(chart, "G8")
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["E"].width = 12
    raw = finish(wb, "15-mixed-complex")
    image_path.unlink()
    return raw


# ── 16~18 파트 주입 문서 ─────────────────────────────────────────────────


def fixture_16_macro():
    wb = new_book("매크로 식별")
    ws = wb.active
    ws.title = "매크로"
    ws["A1"] = "vbaProject.bin이 포함된 패키지(실행하지 않는다)"
    ws["A2"] = 7
    buf = io.BytesIO()
    wb.save(buf)
    raw = normalize_zip(buf.getvalue(), [("xl/vbaProject.bin", b"PK\x03\x04PKPilot0026 vbaProject placeholder")])
    raw = add_content_type(
        raw,
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>',
    )
    raw = add_relationship(
        raw,
        "xl/_rels/workbook.xml.rels",
        '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
    )
    target = GOLDEN / "16-macro-flagged.xlsx"
    target.write_bytes(raw)
    return describe("16-macro-flagged", raw)


def fixture_17_embedded_ole():
    wb = new_book("임베디드 개체")
    ws = wb.active
    ws.title = "개체"
    ws["A1"] = "OLE 임베디드 개체가 있는 시트"
    ws["A2"] = 1
    buf = io.BytesIO()
    wb.save(buf)
    raw = normalize_zip(
        buf.getvalue(),
        [
            ("xl/embeddings/oleObject1.bin", b"PK\x03\x04PKPilot0026 embedded OLE placeholder"),
            ("xl/media/pixel.png", PIXEL_PNG),
        ],
    )
    raw = add_content_type(
        raw,
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>'
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
    )
    ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    raw = add_relationship(
        raw,
        "xl/worksheets/_rels/sheet1.xml.rels",
        f'<Relationship Id="rIdDr" Type="{ns}/drawing" Target="../drawings/drawing1.xml"/>'
        f'<Relationship Id="rIdOle" Type="{ns}/oleObject" Target="../embeddings/oleObject1.bin"/>',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
    )
    raw = add_relationship(
        raw,
        "xl/drawings/_rels/drawing1.xml.rels",
        f'<Relationship Id="rIdPic" Type="{ns}/image" Target="../media/pixel.png"/>',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
    )
    drawing = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        f' xmlns:r="{ns}">'
        '<xdr:twoCellAnchor editAs="oneCell">'
        "<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
        '<xdr:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
        '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>'
        "</xdr:wsDr>"
    )
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        items = [(info.filename, zf.read(info.filename)) for info in zf.infolist()]
    items.append(("xl/drawings/drawing1.xml", drawing.encode("utf-8")))
    sheet1 = "xl/worksheets/sheet1.xml"
    patched = []
    for entry, data in items:
        if entry == sheet1:
            text = data.decode("utf-8")
            if "xmlns:r=" not in text.split(">", 1)[0]:
                text = text.replace(
                    "<worksheet ",
                    '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
                    1,
                )
            text = text.replace(
                "</worksheet>",
                '<drawing r:id="rIdDr"/><oleObjects><oleObject progId="Package" shapeId="1025" r:id="rIdOle"/></oleObjects></worksheet>',
            )
            data = text.encode("utf-8")
        patched.append((entry, data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for entry, data in patched:
            info = zipfile.ZipInfo(entry, date_time=ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, data)
    raw = normalize_zip(out.getvalue())
    target = GOLDEN / "17-embedded-ole.xlsx"
    target.write_bytes(raw)
    return describe("17-embedded-ole", raw)


def fixture_18_external_links():
    wb = new_book("외부 링크")
    ws = wb.active
    ws.title = "외부"
    ws["A1"] = "외부 하이퍼링크와 외부 관계가 있는 문서"
    ws["A2"] = "추적 링크"
    ws["A2"].hyperlink = "https://tracker.example.com/redirect?doc=golden18"
    ws["A3"] = "메일"
    ws["A3"].hyperlink = "mailto:hello@example.com"
    ws["B1"] = 123
    raw = normalize_zip(
        io.BytesIO(_save(wb)).getvalue(),
        [("xl/externalLinks/externalLink1.xml", _external_link_xml())],
    )
    raw = add_content_type(
        raw,
        '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>',
    )
    raw = add_relationship(
        raw,
        "xl/_rels/workbook.xml.rels",
        '<Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
    )
    raw = add_relationship(
        raw,
        "xl/externalLinks/_rels/externalLink1.xml.rels",
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="https://data.example.com/prices.xlsx" TargetMode="External"/>',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
    )
    target = GOLDEN / "18-external-links.xlsx"
    target.write_bytes(raw)
    return describe("18-external-links", raw)


def _save(wb: Workbook) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _external_link_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<externalBook r:id="rId1"><sheetNames><sheetName val="Prices"/></sheetNames></externalBook>'
        "</externalLink>"
    ).encode("utf-8")


# ── 경계·공격 문서 ───────────────────────────────────────────────────────


def corrupt_variants() -> list[dict]:
    """정상 문서를 변형해 손상·경계 문서를 만든다."""
    wb = new_book("경계 문서")
    ws = wb.active
    ws.title = "경계"
    ws["A1"] = "경계 조건"
    ws["A2"] = 1
    ws["A3"] = "=A2*2"
    base = normalize_zip(_save(wb))
    out: list[dict] = []

    def write(name: str, data: bytes, expectation: str, note: str) -> None:
        target = CORRUPT / f"{name}.xlsx"
        target.write_bytes(data)
        out.append({"name": name, "bytes": len(data), "expect": expectation, "note": note})

    # 1) 잘린 ZIP (중앙 디렉터리 소실)
    write("truncated", base[: int(len(base) * 0.6)], "INVALID_PACKAGE", "ZIP 후반부 절단 — 중앙 디렉터리 없음")

    # 2) [Content_Types].xml 삭제
    write("missing-content-types", _drop_entry(base, "[Content_Types].xml"), "INVALID_PACKAGE", "필수 파트 삭제")

    # 3) 잘못된 XML
    write(
        "bad-xml",
        _patch_entry(base, "xl/worksheets/sheet1.xml", lambda xml: xml.replace("</worksheet>", "</worksheet")),
        "INVALID_PACKAGE",
        "XML 닫는 태그 손상",
    )

    # 4) dangling relationship
    write(
        "dangling-relationship",
        _drop_entry(base, "xl/styles.xml"),
        "INVALID_PACKAGE",
        "관계가 가리키는 styles.xml 삭제",
    )

    # 5) 중복 관계 ID
    write(
        "duplicate-relationship-id",
        _patch_entry(
            base,
            "xl/_rels/workbook.xml.rels",
            lambda xml: re.sub(r'Id="rId(\d+)"', lambda m: f'Id="rId1"', xml),
        ),
        "INVALID_PACKAGE",
        "같은 rId 재사용",
    )

    # 6) 경로 탈출 엔트리
    write("path-traversal", normalize_zip(base, [("../evil.xml", b"<evil/>")]), "INVALID_PACKAGE", "ZIP Slip (../evil.xml)")

    # 7) XXE
    write(
        "xxe",
        _patch_entry(
            base,
            "xl/workbook.xml",
            lambda xml: xml.replace(
                "<workbook ", '<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><workbook ', 1
            ),
        ),
        "INVALID_PACKAGE",
        "DOCTYPE + 외부 엔티티",
    )

    # 8) ZIP bomb — 8MB 0 채운 파트(압축은 작다)
    write(
        "zip-bomb",
        normalize_zip(base, [("xl/media/bomb.bin", b"\x00" * (8 * 1024 * 1024))]),
        "LIMIT_EXCEEDED",
        "전개 8MB 파트(압축 1,028x) — 기본 압축률 한도(200x)에서 전개 전 거부",
    )

    # 9) ZIP64 표시 — ZIP64 EOCD locator를 덧붙인 패키지
    write("zip64", _with_zip64_locator(base), "INVALID_PACKAGE", "ZIP64 EOCD locator 존재")

    # 10) 중복 엔트리 이름 — 같은 시트 파트를 두 번 기록
    write("duplicate-entry", _with_duplicate_entry(base, "xl/worksheets/sheet1.xml"), "INVALID_PACKAGE", "같은 이름 엔트리 2개")

    # 11) 암호화 OOXML 스텁 — EncryptedPackage/EncryptionInfo
    enc = normalize_zip(
        base,
        [("EncryptedPackage", b"\x00" * 64), ("EncryptionInfo", b"\x04\x00\x04\x00" + b"\x00" * 32)],
    )
    write("encrypted-stub", enc, "UNSUPPORTED_FEATURE", "암호화 OOXML — 열기 거부")

    # 12) ZIP이 아닌 파일
    target = CORRUPT / "not-a-zip.xlsx"
    data = "이름,값\n서울,120\n".encode("utf-8")
    target.write_bytes(data)
    out.append({"name": "not-a-zip", "bytes": len(data), "expect": "INVALID_PACKAGE", "note": "CSV를 .xlsx로 이름만 바꿈"})

    # 13) CFB(구형 OLE) 헤더 — 암호화 OOXML의 실제 컨테이너
    cfb = bytes.fromhex("D0CF11E0A1B11AE1") + b"\x00" * 512
    target = CORRUPT / "cfb-encrypted.xlsx"
    target.write_bytes(cfb)
    out.append(
        {"name": "cfb-encrypted", "bytes": len(cfb), "expect": "UNSUPPORTED_FEATURE", "note": "CFB 시그니처 — 암호화 OOXML 컨테이너"}
    )
    return out


def _zip_bytes(items: list[tuple[str, bytes]], compresslevel: int = 6) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=compresslevel) as zf:
        for name, data in items:
            info = zipfile.ZipInfo(name, date_time=ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, data)
    return out.getvalue()


def _entries(raw: bytes) -> list[tuple[str, bytes]]:
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        return [(info.filename, zf.read(info.filename)) for info in zf.infolist() if not info.filename.endswith("/")]


def _drop_entry(raw: bytes, name: str) -> bytes:
    return _zip_bytes([(entry, data) for entry, data in _entries(raw) if entry != name])


def _patch_entry(raw: bytes, name: str, transform) -> bytes:
    return _zip_bytes(
        [(entry, transform(data.decode("utf-8")).encode("utf-8") if entry == name else data) for entry, data in _entries(raw)]
    )


def _with_duplicate_entry(raw: bytes, name: str) -> bytes:
    items = _entries(raw)
    duplicate = next(data for entry, data in items if entry == name)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for entry, data in items:
            info = zipfile.ZipInfo(entry, date_time=ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(info, data)
        info = zipfile.ZipInfo(name, date_time=ZIP_DATE)
        info.compress_type = zipfile.ZIP_DEFLATED
        zf.writestr(info, duplicate)
    return out.getvalue()


def _with_zip64_locator(raw: bytes) -> bytes:
    """EOCD 앞에 ZIP64 EOCD(56B) + locator(20B)를 넣고 EOCD 값을 ZIP64로 표시한다."""
    eocd_sig = b"PK\x05\x06"
    index = raw.rfind(eocd_sig)
    if index < 0:
        raise RuntimeError("EOCD를 찾지 못했다.")
    eocd = raw[index:]
    cd_size, cd_offset = struct.unpack("<II", eocd[12:20])
    count = struct.unpack("<H", eocd[10:12])[0]
    zip64_eocd = struct.pack(
        "<IQHHIIQQQQ",
        0x06064B50,  # signature
        44,  # size of remaining record
        45,  # version made by
        45,  # version needed
        0,  # disk number
        0,  # disk with CD
        count,
        count,
        cd_size,
        cd_offset,
    )
    zip64_offset = index
    locator = struct.pack("<IIQI", 0x07064B50, 0, zip64_offset, 1)
    new_eocd = struct.pack(
        "<IHHHHIIH",
        0x06054B50,
        0,
        0,
        0xFFFF,
        0xFFFF,
        0xFFFFFFFF,
        0xFFFFFFFF,
        len(eocd) - 22,
    )
    return raw[:index] + zip64_eocd + locator + new_eocd


# ── 실행 ────────────────────────────────────────────────────────────────


def main() -> None:
    for directory in (GOLDEN, CORRUPT):
        directory.mkdir(parents=True, exist_ok=True)
    builders = [
        fixture_01_minimal,
        fixture_02_formulas,
        fixture_03_styles,
        fixture_04_merges,
        fixture_05_conditional,
        fixture_06_table,
        fixture_07_chart_bar,
        fixture_08_chart_multi,
        fixture_09_images,
        fixture_10_comments,
        fixture_11_defined_names,
        fixture_12_panes_hidden,
        fixture_13_unicode,
        fixture_14_large_2000,
        fixture_15_mixed_complex,
        fixture_16_macro,
        fixture_17_embedded_ole,
        fixture_18_external_links,
    ]
    golden = [build() for build in builders]
    corrupt = corrupt_variants()

    inventory = {
        "generatedBy": "scripts/build-xlsx-golden-fixtures.py (openpyxl 3.1.5, Python 3.12)",
        "zipPolicy": "고정 타임스탬프 2026-01-01 · deflate level 6 · [Content_Types].xml 첫 엔트리",
        "golden": golden,
        "corrupt": corrupt,
    }
    (GOLDEN / "INVENTORY.json").write_text(json.dumps(inventory, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    lines = [
        "# XLSX Golden Fixture Inventory — WO-0004B (B408)",
        "",
        f"생성: `python3 scripts/build-xlsx-golden-fixtures.py` · {len(golden)}종 정상 · {len(corrupt)}종 경계/공격",
        "",
        "| 픽스처 | 파트 | 압축 바이트 | 전개 바이트 |",
        "| --- | ---: | ---: | ---: |",
    ]
    for item in golden:
        lines.append(
            f"| `golden/{item['name']}.xlsx` | {item['parts']} | {item['bytes']:,} | {item['uncompressedBytes']:,} |"
        )
    lines += [
        "",
        "## 경계·공격 문서 (`fixtures/xlsx/corrupt/`)",
        "",
        "| 픽스처 | 기대 결과 | 내용 |",
        "| --- | --- | --- |",
    ]
    for item in corrupt:
        lines.append(f"| `corrupt/{item['name']}.xlsx` | `{item['expect']}` | {item['note']} |")
    lines.append("")
    (GOLDEN / "INVENTORY.md").write_text("\n".join(lines), encoding="utf-8")

    print(f"✓ golden {len(golden)}종 · corrupt {len(corrupt)}종")
    for item in golden:
        print(f"  · {item['name']}: {item['parts']} parts, {item['bytes']:,} bytes")


if __name__ == "__main__":
    main()
