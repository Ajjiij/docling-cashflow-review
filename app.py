import argparse
import base64
import io
import json
import re
import unicodedata
from contextlib import closing
from decimal import Decimal, InvalidOperation
from functools import lru_cache
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pypdfium2 as pdfium
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parent
SAMPLE = ROOT / "samples" / "xgd-2018-q3.pdf"
MAX_UPLOAD = 30 * 1024 * 1024


def amount(value):
    value = unicodedata.normalize("NFKC", value).strip().replace("−", "-")
    if re.fullmatch(r"\([\d,.]+\)", value):
        value = "-" + value[1:-1]
    if not re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", value):
        return None
    try:
        return Decimal(value.replace(",", ""))
    except InvalidOperation:
        return None


def label_key(text):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


@lru_cache(maxsize=2)
def converter(alternative):
    from docling.backend.pypdfium2_backend import PyPdfiumDocumentBackend
    from docling.datamodel.base_models import InputFormat
    from docling.datamodel.pipeline_options import PdfPipelineOptions, RapidOcrOptions
    from docling.document_converter import DocumentConverter, PdfFormatOption

    if alternative:
        pdf_format = PdfFormatOption(
            pipeline_options=PdfPipelineOptions(do_ocr=False), backend=PyPdfiumDocumentBackend,
        )
    else:
        pdf_format = PdfFormatOption(pipeline_options=PdfPipelineOptions(ocr_options=RapidOcrOptions()))
    return DocumentConverter(format_options={InputFormat.PDF: pdf_format})


def normalized_box(box, width, height):
    if box is None:
        return None
    box = box.to_top_left_origin(height)
    return [box.l / width, box.t / height, box.r / width, box.b / height]


def extract_table(table, width, height):
    data = table.data
    if not (1 <= data.num_rows <= 200 and data.num_cols == 3):
        return None
    grid = [[["", None] for _ in range(3)] for _ in range(data.num_rows)]
    for cell in data.table_cells:
        row, col = cell.start_row_offset_idx, cell.start_col_offset_idx
        if 0 <= row < data.num_rows and 0 <= col < 3:
            grid[row][col] = [cell.text.strip(), normalized_box(cell.bbox, width, height)]
    rows = []
    for cells in grid:
        values = [cell[0] for cell in cells]
        if not any(values) or (label_key(values[0]) == "项目" and "本期" in values[1]):
            continue
        rows.append({"values": values, "boxes": [cell[1] for cell in cells]})
    return {"rows": rows, "box": normalized_box(table.prov[0].bbox, width, height)}


def table_score(table):
    labels = [label_key(row["values"][0]) for row in table["rows"]]
    return sum(any(word in label for label in labels) for word in ("现金流入小计", "现金流出小计", "现金流量净额"))


def intersection(left, right):
    if not left or not right:
        return 0
    width = min(left[2], right[2]) - max(left[0], right[0])
    height = min(left[3], right[3]) - max(left[1], right[1])
    return max(0, width) * max(0, height)


def compare(primary, alternative):
    def index(rows):
        result = {}
        for row in rows:
            key = label_key(row["values"][0])
            if key:
                result.setdefault(key, []).append(row)
        return result

    alternate_rows = alternative["rows"] if alternative else []
    other = index(alternate_rows)
    base = index(primary["rows"])
    for row in primary["rows"]:
        values = row["values"]
        key = label_key(values[0])
        candidates = other.get(key, [])
        row["other"] = None
        row["flags"] = []
        if not alternative:
            continue
        if len(candidates) == 1 and len(base[key]) == 1:
            alternate = candidates[0]
            row["other"] = alternate["values"]
            row["otherBoxes"] = alternate["boxes"]
            for col in (1, 2):
                first, second = values[col], alternate["values"][col]
                first_number, second_number = amount(first), amount(second)
                if label_key(first) != label_key(second) and (
                    first_number is None or second_number is None or first_number != second_number
                ):
                    row["flags"].append(f"{'本期' if col == 1 else '上期'}金额有分歧")
        elif any(values[1:]):
            row["flags"].append("项目无法唯一对齐")
    extras = []
    for row in alternate_rows:
        if label_key(row["values"][0]) not in base and any(row["values"][1:]):
            extras.append(row)
    return extras


def reconcile(rows):
    checks = []
    for section in ("经营", "投资", "筹资"):
        for col in (1, 2):
            keys = (f"{section}活动现金流入小计", f"{section}活动现金流出小计",
                    f"{section}活动产生的现金流量净额")
            matched = [[(i, amount(row[col])) for i, row in enumerate(rows) if label_key(row[0]) == key] for key in keys]
            if not all(len(items) == 1 and items[0][1] is not None for items in matched):
                continue
            (in_index, inflow), (out_index, outflow), (net_index, net) = (items[0] for items in matched)
            if inflow - outflow != net:
                checks.append({"row": net_index, "column": col, "related": [in_index, out_index],
                               "message": f"{section}活动{'本期' if col == 1 else '上期'}：流入小计减流出小计与净额相差 {inflow - outflow - net:,.2f}"})
    return checks


def analyze(content, page_no):
    from docling.datamodel.base_models import DocumentStream

    with pdfium.PdfDocument(content) as pdf:
        if not 1 <= page_no <= len(pdf):
            raise ValueError(f"该文件有 {len(pdf)} 页，请输入范围内的页码。")
        with closing(pdf[page_no - 1]) as page:
            with closing(page.render(scale=1.35)) as bitmap:
                image = io.BytesIO()
                bitmap.to_pil().save(image, format="PNG")
    tables = []
    for alternative in (False, True):
        result = converter(alternative).convert(
            DocumentStream(name="report.pdf", stream=io.BytesIO(content)),
            page_range=(page_no, page_no),
        ).document
        extracted = []
        for table in result.tables:
            if len(table.prov) != 1 or table.prov[0].page_no != page_no:
                continue
            size = result.pages[page_no].size
            converted = extract_table(table, size.width, size.height)
            if converted and converted["rows"]:
                extracted.append(converted)
        tables.append(extracted)

    cash_flow_tables = [table for table in tables[0] if table_score(table)]
    if not cash_flow_tables:
        raise ValueError("这页未识别出三列表格。请选含「项目、本期、上期」的单页现金流量表。")
    primary = max(cash_flow_tables, key=lambda table: (table_score(table), len(table["rows"])))
    alternate = max(tables[1], key=lambda table: intersection(primary["box"], table["box"]), default=None)
    if alternate and not intersection(primary["box"], alternate["box"]):
        alternate = None
    extras = compare(primary, alternate)
    values = [row["values"] for row in primary["rows"]]
    return {
        "rows": primary["rows"], "page": page_no, "tableBox": primary["box"], "extras": extras,
        "hasAlternative": alternate is not None, "checks": reconcile(values),
        "image": "data:image/png;base64," + base64.b64encode(image.getvalue()).decode("ascii"),
    }


def validated_rows(payload):
    rows = payload.get("rows")
    if not isinstance(rows, list) or len(rows) > 400 or not all(
        isinstance(row, list) and len(row) == 3
        and all(isinstance(value, str) and len(value) <= 500 for value in row) for row in rows
    ):
        raise ValueError("表格行格式不正确。")
    return rows


def export_workbook(rows, source, page):
    book = Workbook()
    sheet = book.active
    sheet.title = "现金流量表"
    sheet.append(["项目", "本期发生额", "上期发生额"])
    filled_rows = (row for row in rows if any(value.strip() for value in row))
    for row_no, row in enumerate(filled_rows, start=2):
        for col, value in enumerate(row, start=1):
            cell = sheet.cell(row_no, col)
            number = amount(value) if col > 1 else None
            if number is not None:
                cell.value = number
                cell.number_format = "#,##0.00;[Red]-#,##0.00"
            elif value.strip():
                cell.value = value
                cell.data_type = "s"
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="153F34")
        cell.font = Font(color="FFFFFF", bold=True)
    for col, width in zip("ABC", (48, 24, 24)):
        sheet.column_dimensions[col].width = width
    sheet.freeze_panes = "B2"
    provenance = book.create_sheet("来源")
    provenance.append(["文件", source])
    provenance["B1"].data_type = "s"
    provenance.append(["PDF 页码", page])
    provenance.append(["说明", "由用户导出的校对结果。请以原始公告为准。"])
    provenance.column_dimensions["A"].width = 14
    provenance.column_dimensions["B"].width = 62
    output = io.BytesIO()
    book.save(output)
    return output.getvalue()


def verify_sample():
    expected = {
        "收到的税费返还": ("29999375.70", "24552477.98"),
        "经营活动产生的现金流量净额": ("-135732940.89", "-89876963.26"),
    }
    report = analyze(SAMPLE.read_bytes(), 25)
    rows = [row["values"] for row in report["rows"]]
    workbook = load_workbook(io.BytesIO(export_workbook(rows, SAMPLE.name, 25)), read_only=True)
    exported = {label_key(str(row[0])): row[1:] for row in workbook.active.values if row[0]}
    workbook.close()
    print(f"提取 {len(rows)} 行。找到对照表：{report['hasAlternative']}。"
          f"有解析分歧或无法对齐的行：{sum(bool(row['flags']) for row in report['rows'])}。")
    passed = True
    for label, values in expected.items():
        actual = exported.get(label, ())
        matched = tuple(amount(str(value)) for value in actual) == tuple(map(Decimal, values))
        passed &= matched
        print(f"{label}：{actual or '缺少该行'} {'通过' if matched else '需复核'}")
    return 0 if passed else 1


class Handler(BaseHTTPRequestHandler):
    def send_content(self, data, mime, status=200, filename=None):
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(data)

    def send_json(self, payload, status=200):
        self.send_content(json.dumps(payload, ensure_ascii=False).encode(), "application/json; charset=utf-8", status)

    def do_GET(self):
        path = urlsplit(self.path).path
        if path == "/":
            self.send_content((ROOT / "index.html").read_bytes(), "text/html; charset=utf-8")
        elif path == "/api/ready":
            self.send_json({"sample": SAMPLE.is_file()})
        else:
            self.send_json({"error": "这个地址不存在。"}, 404)

    def do_POST(self):
        route = urlsplit(self.path)
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if not 0 <= length <= MAX_UPLOAD:
                raise ValueError("请选择 30 MB 以内的 PDF。")
            body = self.rfile.read(length)
            if route.path in ("/api/analyze", "/api/sample"):
                page = int(parse_qs(route.query).get("page", ["25"])[0])
                if route.path == "/api/sample" and not SAMPLE.is_file():
                    raise ValueError("样本未放入项目目录，请下载公开报告后上传。")
                pdf = SAMPLE.read_bytes() if route.path == "/api/sample" else body
                if b"%PDF-" not in pdf[:1024]:
                    raise ValueError("请选择有效的 PDF。")
                self.send_json(analyze(pdf, page))
            elif route.path in ("/api/export", "/api/check"):
                payload = json.loads(body)
                rows = validated_rows(payload)
                if route.path == "/api/check":
                    self.send_json({"checks": reconcile(rows)})
                else:
                    book = export_workbook(rows, str(payload.get("source", ""))[:250], int(payload.get("page", 1)))
                    self.send_content(book, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                      filename="cash-flow-review.xlsx")
            else:
                self.send_json({"error": "这个地址不存在。"}, 404)
        except (ValueError, pdfium.PdfiumError) as exc:
            self.send_json({"error": str(exc)}, 400)
        except ImportError as exc:
            self.send_json({"error": f"解析依赖缺失，请按项目 README 安装。({exc})"}, 503)
        except Exception as exc:
            self.log_error("%s: %s", type(exc).__name__, exc)
            self.send_json({"error": f"处理失败：{str(exc)[:250]}"}, 500)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="本地现金流量表校对")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--verify-sample", action="store_true", help="解析样本并验算 Excel 中的四个金额")
    args = parser.parse_args()
    if args.verify_sample:
        raise SystemExit(verify_sample())
    with HTTPServer(("127.0.0.1", args.port), Handler) as server:
        print(f"http://127.0.0.1:{args.port}", flush=True)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
