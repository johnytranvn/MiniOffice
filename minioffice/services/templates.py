"""Built-in document templates, generated in code (no downloads, no external files).

Each template builds a ready-to-edit, untitled document for MiniWriter, MiniSpreadsheet or
MiniPresentation. Text follows the interface language, except the Vietnamese administrative
letter whose layout and wording are specific to Vietnam.
"""
from __future__ import annotations

import datetime as _dt
from collections.abc import Callable
from dataclasses import dataclass
from html import escape

from minioffice.i18n import tr


@dataclass(frozen=True)
class Template:
    key: str
    module: str          # writer | sheet | slides
    title: str
    description: str
    build: Callable[[], object]


# ------------------------------------------------------------------ writer
_H = "color:#1F3864; font-weight:bold;"


def _writer_from_html(html: str, *, font: str = "Calibri", size: float = 11,
                      margins: tuple[float, float, float, float] | None = None):
    from PySide6.QtGui import QFont

    from minioffice.modules.writer import writer_io

    data = writer_io.new_document()
    f = QFont(font)
    f.setPointSizeF(size)
    data.qdoc.setDefaultFont(f)
    data.qdoc.setHtml(html)
    if margins is not None:
        page = data.session.page
        page.top_mm, page.bottom_mm, page.left_mm, page.right_mm = margins
        page.changed = True
    data.qdoc.setModified(False)
    return data


def _p(text: str, style: str = "") -> str:
    return f"<p style='{style}'>{escape(text)}</p>"


def _h(level: int, text: str) -> str:
    size = {1: 16, 2: 13, 3: 12}[level]
    return f"<h{level} style='{_H} font-size:{size}pt;'>{escape(text)}</h{level}>"


def _table(rows: list[list[str]], header: bool = True, widths: list[int] | None = None) -> str:
    out = ["<table border='1' cellspacing='0' cellpadding='5' width='100%' style='border-collapse:collapse;'>"]
    for i, row in enumerate(rows):
        out.append("<tr>")
        for j, cell in enumerate(row):
            w = f" width='{widths[j]}%'" if widths and i == 0 else ""
            if header and i == 0:
                out.append(f"<td{w} style='background-color:#DEEAF6; font-weight:bold;'>{escape(cell)}</td>")
            else:
                out.append(f"<td{w}>{escape(cell)}</td>")
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


def _bullets(items: list[str]) -> str:
    return "<ul>" + "".join(f"<li>{escape(i)}</li>" for i in items) + "</ul>"


def build_vn_admin_letter():
    """Công văn hành chính (layout of Decree 30/2020/ND-CP, simplified)."""
    today = _dt.date.today()
    head = (
        "<table width='100%' cellspacing='0' cellpadding='2' border='0'><tr>"
        "<td width='40%' align='center'><p align='center' style='font-size:13pt;'>TÊN CƠ QUAN CHỦ QUẢN</p>"
        "<p align='center' style='font-size:13pt; font-weight:bold;'>TÊN CƠ QUAN BAN HÀNH</p>"
        "<p align='center' style='font-size:13pt;'>Số: ....../.......</p>"
        "<p align='center' style='font-size:12pt;'>V/v ..........................</p></td>"
        "<td width='60%' align='center'><p align='center' style='font-size:12pt; font-weight:bold;'>"
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</p>"
        "<p align='center' style='font-size:13pt; font-weight:bold;'>Độc lập - Tự do - Hạnh phúc</p>"
        f"<p align='center' style='font-size:13pt; font-style:italic;'>......, ngày {today.day:02d} tháng "
        f"{today.month:02d} năm {today.year}</p></td></tr></table>"
    )
    body = (
        "<p align='center' style='font-size:14pt;'>Kính gửi: ..........................................</p>"
        "<p align='justify' style='font-size:14pt; text-indent:1cm;'>Nội dung công văn: trình bày ngắn gọn mục đích, "
        "căn cứ và các nội dung đề nghị. Mỗi ý trình bày thành một đoạn, căn đều hai bên, thụt đầu dòng 1 cm.</p>"
        "<p align='justify' style='font-size:14pt; text-indent:1cm;'>Đề nghị Quý cơ quan xem xét, phối hợp "
        "thực hiện./.</p>"
        "<table width='100%' cellspacing='0' cellpadding='2' border='0'><tr>"
        "<td width='45%'><p style='font-size:12pt; font-weight:bold; font-style:italic;'>Nơi nhận:</p>"
        "<p style='font-size:11pt;'>- Như trên;</p><p style='font-size:11pt;'>- Lưu: VT, ....</p></td>"
        "<td width='55%' align='center'><p align='center' style='font-size:14pt; font-weight:bold;'>"
        "QUYỀN HẠN, CHỨC VỤ CỦA NGƯỜI KÝ</p>"
        "<p align='center' style='font-size:14pt; font-style:italic;'>(Chữ ký, dấu)</p><p>&nbsp;</p><p>&nbsp;</p>"
        "<p align='center' style='font-size:14pt; font-weight:bold;'>Họ và tên</p></td></tr></table>"
    )
    return _writer_from_html(head + body, font="Times New Roman", size=14, margins=(20.0, 20.0, 30.0, 15.0))


def build_business_letter():
    today = _dt.date.today().strftime("%d/%m/%Y")
    html = (
        _p(tr("Tên công ty của bạn"), "font-size:14pt; font-weight:bold; color:#1F3864;")
        + _p(tr("Địa chỉ · Điện thoại · Email"), "color:#6B7280;")
        + "<p>&nbsp;</p>" + _p(today, "")
        + _p(tr("Người nhận"), "font-weight:bold;") + _p(tr("Chức danh, Tên công ty")) + _p(tr("Địa chỉ người nhận"))
        + "<p>&nbsp;</p>" + _p(tr("Kính gửi Ông/Bà ...,"))
        + _p(tr("Đoạn mở đầu: giới thiệu ngắn gọn lý do bạn viết thư."), "text-align:justify;")
        + _p(tr("Đoạn nội dung: trình bày thông tin chính, đề nghị hoặc kế hoạch. Giữ câu văn rõ ràng và lịch sự."),
             "text-align:justify;")
        + _p(tr("Đoạn kết: cảm ơn người nhận và nêu bước tiếp theo bạn mong muốn."), "text-align:justify;")
        + "<p>&nbsp;</p>" + _p(tr("Trân trọng,")) + "<p>&nbsp;</p><p>&nbsp;</p>"
        + _p(tr("Họ và tên"), "font-weight:bold;") + _p(tr("Chức danh"))
    )
    return _writer_from_html(html)


def build_report():
    html = (
        _p(tr("Tiêu đề báo cáo"), "font-size:24pt; font-weight:bold; color:#1F3864;")
        + _p(tr("Phụ đề hoặc tên dự án · {date}", date=_dt.date.today().strftime("%d/%m/%Y")),
             "font-size:12pt; color:#6B7280;")
        + _h(1, tr("1. Tóm tắt"))
        + _p(tr("Tóm tắt ngắn gọn mục tiêu, kết quả chính và đề xuất của báo cáo."), "text-align:justify;")
        + _h(1, tr("2. Bối cảnh"))
        + _p(tr("Mô tả tình hình hiện tại và lý do thực hiện báo cáo."), "text-align:justify;")
        + _h(1, tr("3. Kết quả"))
        + _h(2, tr("3.1. Số liệu chính"))
        + _table([[tr("Chỉ tiêu"), tr("Kế hoạch"), tr("Thực hiện"), tr("Tỷ lệ")],
                  [tr("Chỉ tiêu A"), "100", "95", "95%"], [tr("Chỉ tiêu B"), "50", "60", "120%"]])
        + _h(2, tr("3.2. Nhận xét"))
        + _bullets([tr("Điểm mạnh"), tr("Hạn chế"), tr("Nguyên nhân")])
        + _h(1, tr("4. Đề xuất"))
        + _p(tr("Nêu các đề xuất cụ thể, người phụ trách và thời hạn."), "text-align:justify;")
    )
    return _writer_from_html(html)


def build_minutes():
    html = (
        _p(tr("BIÊN BẢN CUỘC HỌP"), "font-size:18pt; font-weight:bold; color:#1F3864; text-align:center;")
        + _table([[tr("Thời gian"), _dt.date.today().strftime("%d/%m/%Y") + " · 09:00"],
                  [tr("Địa điểm"), "..."], [tr("Chủ trì"), "..."], [tr("Thư ký"), "..."],
                  [tr("Thành phần tham dự"), "..."]], header=False, widths=[30, 70])
        + _h(1, tr("Nội dung"))
        + "<ol>" + "".join(f"<li>{escape(x)}</li>" for x in (tr("Mục 1"), tr("Mục 2"), tr("Mục 3"))) + "</ol>"
        + _h(1, tr("Kết luận"))
        + _p(tr("Ghi các quyết định đã thống nhất."), "text-align:justify;")
        + _h(1, tr("Phân công thực hiện"))
        + _table([[tr("Việc cần làm"), tr("Người phụ trách"), tr("Hạn hoàn thành")], ["...", "...", "..."],
                  ["...", "...", "..."]], widths=[50, 25, 25])
        + _p(tr("Cuộc họp kết thúc lúc ... giờ ... cùng ngày."), "font-style:italic;")
    )
    return _writer_from_html(html)


def build_resume():
    html = (
        _p(tr("HỌ VÀ TÊN"), "font-size:22pt; font-weight:bold; color:#1F3864;")
        + _p(tr("Vị trí mong muốn"), "font-size:13pt; color:#2F6FED;")
        + _p(tr("Điện thoại · Email · Thành phố"), "color:#6B7280;")
        + _h(2, tr("Mục tiêu nghề nghiệp"))
        + _p(tr("Hai đến ba câu về kinh nghiệm, thế mạnh và mục tiêu của bạn."), "text-align:justify;")
        + _h(2, tr("Kinh nghiệm làm việc"))
        + _p(tr("Chức danh · Công ty · 2022 – nay"), "font-weight:bold;")
        + _bullets([tr("Thành tích hoặc trách nhiệm chính"), tr("Kết quả đo được bằng số liệu")])
        + _h(2, tr("Học vấn"))
        + _p(tr("Ngành học · Trường · Năm tốt nghiệp"))
        + _h(2, tr("Kỹ năng"))
        + _bullets([tr("Kỹ năng chuyên môn"), tr("Ngoại ngữ"), tr("Tin học văn phòng")])
    )
    return _writer_from_html(html)


# ------------------------------------------------------------------- sheet
def _sheet_header(ws, row: int, values: list[str]) -> None:
    from openpyxl.styles import Font, PatternFill

    for col, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=col, value=v)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F6FED")


def build_budget():
    from openpyxl.styles import Font

    from minioffice.modules.sheet import workbook_io

    doc = workbook_io.new_workbook()
    ws = doc.wb.active
    ws.title = tr("Ngân sách")
    ws["A1"] = tr("NGÂN SÁCH THÁNG")
    ws["A1"].font = Font(bold=True, size=14, color="1F3864")
    _sheet_header(ws, 3, [tr("Khoản thu"), tr("Số tiền")])
    incomes = [(tr("Lương"), 15000000), (tr("Thu nhập khác"), 2000000)]
    for i, (name, amount) in enumerate(incomes, start=4):
        ws.cell(row=i, column=1, value=name)
        ws.cell(row=i, column=2, value=amount).number_format = "#,##0"
    ws["A6"] = tr("Tổng thu")
    ws["A6"].font = Font(bold=True)
    ws["B6"] = "=SUM(B4:B5)"
    ws["B6"].number_format = "#,##0"
    _sheet_header(ws, 8, [tr("Khoản chi"), tr("Số tiền")])
    costs = [(tr("Nhà ở"), 5000000), (tr("Ăn uống"), 4000000), (tr("Đi lại"), 1000000), (tr("Điện, nước, Internet"), 1200000),
             (tr("Tiết kiệm"), 3000000), (tr("Khác"), 1000000)]
    for i, (name, amount) in enumerate(costs, start=9):
        ws.cell(row=i, column=1, value=name)
        ws.cell(row=i, column=2, value=amount).number_format = "#,##0"
    last = 8 + len(costs)
    ws.cell(row=last + 1, column=1, value=tr("Tổng chi")).font = Font(bold=True)
    ws.cell(row=last + 1, column=2, value=f"=SUM(B9:B{last})").number_format = "#,##0"
    ws.cell(row=last + 3, column=1, value=tr("Còn lại")).font = Font(bold=True)
    ws.cell(row=last + 3, column=2, value=f"=B6-B{last + 1}").number_format = "#,##0"
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 16
    return doc


def build_todo():
    from openpyxl.styles import Font

    from minioffice.modules.sheet import workbook_io

    doc = workbook_io.new_workbook()
    ws = doc.wb.active
    ws.title = tr("Công việc")
    ws["A1"] = tr("DANH SÁCH CÔNG VIỆC")
    ws["A1"].font = Font(bold=True, size=14, color="1F3864")
    _sheet_header(ws, 3, [tr("Công việc"), tr("Người phụ trách"), tr("Hạn"), tr("Trạng thái"), tr("Ghi chú")])
    today = _dt.date.today()
    rows = [(tr("Việc 1"), "...", today + _dt.timedelta(days=3), tr("Đang làm")),
            (tr("Việc 2"), "...", today + _dt.timedelta(days=7), tr("Chưa làm")),
            (tr("Việc 3"), "...", today + _dt.timedelta(days=14), tr("Chưa làm"))]
    for i, (task, owner, due, status) in enumerate(rows, start=4):
        ws.cell(row=i, column=1, value=task)
        ws.cell(row=i, column=2, value=owner)
        ws.cell(row=i, column=3, value=due.strftime("%d/%m/%Y"))
        ws.cell(row=i, column=4, value=status)
    ws["F3"] = tr("Số việc")
    ws["F3"].font = Font(bold=True)
    ws["G3"] = "=COUNTA(A4:A100)"
    for col, width in zip("ABCDE", (32, 20, 14, 14, 30)):
        ws.column_dimensions[col].width = width
    return doc


# ------------------------------------------------------------------ slides
def build_presentation():
    from minioffice.modules.slides import pptx_io

    doc = pptx_io.new_presentation()
    slide = doc.slides[0]
    t = doc.title_shape(slide)
    if t is not None:
        t.text_frame.text = tr("Tiêu đề bài trình bày")
    sub = doc.body_shape(slide)
    if sub is not None:
        sub.text_frame.text = tr("Người trình bày · {date}", date=_dt.date.today().strftime("%d/%m/%Y"))
    doc.add_outline([
        (tr("Nội dung chính"), [tr("Bối cảnh"), tr("Mục tiêu"), tr("Giải pháp"), tr("Kế hoạch")]),
        (tr("Bối cảnh"), [tr("Vấn đề cần giải quyết"), tr("Số liệu quan trọng")]),
        (tr("Giải pháp"), [tr("Ý tưởng chính"), tr("Lợi ích"), tr("Chi phí dự kiến")]),
        (tr("Kế hoạch"), [tr("Giai đoạn 1"), tr("Giai đoạn 2"), tr("Giai đoạn 3")]),
        (tr("Cảm ơn"), [tr("Câu hỏi và thảo luận")]),
    ])
    return doc


def all_templates() -> list[Template]:
    return [
        Template("vn_admin", "writer", tr("Công văn hành chính"),
                 tr("Thể thức văn bản hành chính Việt Nam, lề 2-2-3-1,5 cm, Times New Roman"), build_vn_admin_letter),
        Template("letter", "writer", tr("Thư công việc"), tr("Thư gửi đối tác, khách hàng"), build_business_letter),
        Template("report", "writer", tr("Báo cáo"), tr("Tiêu đề, các mục có đánh số, bảng số liệu"), build_report),
        Template("minutes", "writer", tr("Biên bản cuộc họp"), tr("Thông tin cuộc họp, kết luận, phân công"),
                 build_minutes),
        Template("resume", "writer", tr("Sơ yếu lý lịch (CV)"), tr("Hồ sơ xin việc một trang"), build_resume),
        Template("budget", "sheet", tr("Ngân sách tháng"), tr("Thu, chi và số dư tự tính bằng công thức"),
                 build_budget),
        Template("todo", "sheet", tr("Danh sách công việc"), tr("Việc cần làm, người phụ trách, hạn, trạng thái"),
                 build_todo),
        Template("presentation", "slides", tr("Bài trình bày cơ bản"), tr("6 trang chiếu: tiêu đề, nội dung, kết thúc"),
                 build_presentation),
    ]


def get_template(key: str) -> Template:
    for t in all_templates():
        if t.key == key:
            return t
    raise KeyError(key)
