"""Prompt templates for MiniAI actions."""
from __future__ import annotations

from minioffice.i18n import tr

SYSTEM = (tr('Bạn là trợ lý văn phòng của MiniOffice. Trả lời ngắn gọn, chính xác, bằng ngôn ngữ của người dùng (mặc định tiếng Việt). Không bịa đặt thông tin không có trong tài liệu.'))

ACTIONS: dict[str, tuple[str, str]] = {
    # key: (label, instruction)
    "summarize": (tr('Tóm tắt tài liệu'), tr('Tóm tắt nội dung sau thành các ý chính (gạch đầu dòng):')),
    "rewrite": (tr('Viết lại nội dung'), tr('Viết lại đoạn văn sau cho rõ ràng, mạch lạc và chuyên nghiệp hơn, giữ nguyên ý:')),
    "explain": (tr('Giải thích văn bản'), tr('Giải thích nội dung sau bằng ngôn ngữ dễ hiểu:')),
    "translate": (tr('Dịch văn bản'), tr('Dịch nội dung sau (tiếng Việt sang tiếng Anh, hoặc ngôn ngữ khác sang tiếng Việt), giữ nguyên ý và định dạng đoạn:')),
    "generate": (tr('Tạo văn bản'), tr('Viết một đoạn văn bản theo yêu cầu của người dùng, dựa trên nội dung tham khảo (nếu có):')),
    "formula": (tr('Hỗ trợ công thức Excel'),
                tr('Hãy viết hoặc giải thích công thức Excel cho yêu cầu sau. Chỉ dùng hàm Excel chuẩn, nêu ví dụ:')),
    "analyze": (tr('Phân tích bảng tính'),
                tr('Phân tích dữ liệu bảng tính sau (định dạng CSV): nêu xu hướng, giá trị nổi bật và nhận xét:')),
    "explain_formula": (tr('Giải thích công thức'),
                        tr('Giải thích từng phần của công thức tại ô hiện tại trong dữ liệu bảng tính sau, bằng ngôn ngữ dễ hiểu:')),
    "chart": (tr('Gợi ý biểu đồ'),
              tr('Dựa trên dữ liệu bảng tính sau (định dạng CSV), đề xuất loại biểu đồ phù hợp, vùng dữ liệu cần chọn và lý do:')),
    "summarize_data": (tr('Tóm tắt dữ liệu'), tr('Tóm tắt dữ liệu bảng tính sau (định dạng CSV) thành vài ý chính kèm số liệu:')),
    "clean_data": (tr('Làm sạch dữ liệu'),
                   tr('Làm sạch dữ liệu bảng tính sau: bỏ khoảng trắng thừa, thống nhất cách viết và định dạng ngày, không đổi giá trị số. Chỉ trả về bảng, các cột cách nhau bằng ký tự tab:')),
    "translate_cells": (tr('Dịch ô'),
                        tr('Dịch chữ trong các ô sau (tiếng Việt sang tiếng Anh, hoặc ngôn ngữ khác sang tiếng Việt), giữ nguyên số và bố cục. Chỉ trả về bảng, các cột cách nhau bằng ký tự tab:')),
    "make_table": (tr('Tạo bảng'),
                   tr('Tạo bảng dữ liệu theo yêu cầu của người dùng, có dòng tiêu đề. Chỉ trả về bảng, các cột cách nhau bằng ký tự tab:')),
    "anomalies": (tr('Tìm bất thường'),
                  tr('Tìm các giá trị bất thường, thiếu hoặc mâu thuẫn trong dữ liệu bảng tính sau (định dạng CSV), nêu địa chỉ ô và lý do:')),
    "slides": (tr('Tạo nội dung trình chiếu'),
               tr("Tạo dàn ý bài trình chiếu cho chủ đề/nội dung sau. Định dạng bắt buộc: mỗi slide bắt đầu bằng dòng '# Tiêu đề', tiếp theo là các dòng '- ý chính'. Tối đa 8 slide:")),
    "make_slide": (tr('Tạo một slide'),
                   tr("Soạn đúng một slide theo yêu cầu của người dùng, khớp với bài trình chiếu sau. Định dạng bắt buộc: dòng '# Tiêu đề', tiếp theo là 3-5 dòng '- ý chính':")),
    "rewrite_slide": (tr('Viết lại nội dung slide'), tr('Viết lại nội dung slide sau cho ngắn gọn, song song về cấu trúc và dễ đọc trên màn hình, giữ nguyên ý và số liệu:')),
    "summarize_slides": (tr('Tóm tắt bài trình chiếu'), tr('Tóm tắt bài trình chiếu sau thành các ý chính (gạch đầu dòng):')),
    "translate_slides": (tr('Dịch slide'), tr('Dịch nội dung slide sau (tiếng Việt sang tiếng Anh, hoặc ngôn ngữ khác sang tiếng Việt), giữ nguyên thứ tự và số dòng:')),
    "suggest_layout": (tr('Gợi ý bố cục slide'), tr('Với từng slide sau, đề xuất bố cục phù hợp (tiêu đề, hai cột, ảnh và chữ, bảng, biểu đồ...) và lý do ngắn:')),
    "suggest_images": (tr('Gợi ý hình ảnh'), tr('Với từng slide sau, đề xuất hình ảnh hoặc biểu tượng nên dùng và từ khóa tìm ảnh. Không tạo địa chỉ web:')),
    "speaker_notes": (tr('Tạo ghi chú diễn giả'), tr('Viết ghi chú diễn giả tự nhiên, 3-5 câu, cho nội dung slide sau. Chỉ trả về lời ghi chú:')),
    "slide_outline": (tr('Tạo dàn ý slide'), tr("Lập dàn ý bài trình chiếu từ nội dung hoặc yêu cầu sau. Định dạng bắt buộc: mỗi slide là dòng '# Tiêu đề', tiếp theo là các dòng '- ý chính':")),
    "improve_design": (tr('Cải thiện thiết kế slide'), tr('Nhận xét các slide sau về độ dài chữ, thứ tự ý, tính nhất quán và đề xuất cách trình bày đẹp hơn:')),
    "slide_chart": (tr('Gợi ý biểu đồ cho slide'), tr('Tìm số liệu trong bài trình chiếu sau có thể vẽ thành biểu đồ. Trả về loại biểu đồ nên dùng và bảng số liệu, các cột cách nhau bằng ký tự tab. Không thêm số liệu không có trong bài:')),
    "extract_info": (tr('Trích thông tin chính của PDF'), tr('Trích các thông tin chính trong tài liệu PDF sau: loại tài liệu, các bên, ngày tháng, số tiền, số hiệu, việc phải làm. Ghi số trang bên cạnh. Mục nào không có thì ghi là không có:')),
    "ask_document": (tr('Hỏi về PDF'), tr('Trả lời câu hỏi của người dùng chỉ dựa vào tài liệu PDF sau, nêu số trang của thông tin. Nếu tài liệu không nói tới, hãy nói rõ là không tìm thấy:')),
    "custom": (tr('Câu hỏi tự do'), ""),
}


def build_prompt(action: str, content: str, question: str = "") -> str:
    _label, instruction = ACTIONS.get(action, ACTIONS["custom"])
    parts = []
    if instruction:
        parts.append(instruction)
    if question:
        parts.append(tr('Yêu cầu của người dùng: ') + question)
    if content:
        parts.append("---\n" + content + "\n---")
    return "\n\n".join(parts)


def parse_slide_outline(text: str) -> list[tuple[str, list[str]]]:
    """Parse '# Title' / '- bullet' outline into [(title, bullets)]."""
    slides: list[tuple[str, list[str]]] = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("#"):
            slides.append((line.lstrip("#").strip(), []))
        elif line[:1] in "-*•" and slides:
            slides[-1][1].append(line[1:].strip())
        elif slides and line[:2].rstrip(".").isdigit():
            slides[-1][1].append(line.split(" ", 1)[-1].strip())
    return slides
