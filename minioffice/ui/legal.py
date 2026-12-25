"""Copyright, license and disclaimer shown in About (the "Appropriate Legal Notices" of the AGPLv3)."""
from __future__ import annotations

from html import escape

from minioffice import SOURCE_URL
from minioffice.i18n import tr


def legal_html() -> str:
    source = escape(SOURCE_URL) if SOURCE_URL else tr('liên hệ nơi bạn nhận phần mềm này')
    return tr('<p><b>Giấy phép:</b> Copyright (C) 2026 Các tác giả MiniOffice. Phần mềm tự do theo GNU AGPLv3: bạn được dùng, sửa và chia sẻ theo giấy phép đó. Mã nguồn: {source}</p><p><b>Miễn trừ trách nhiệm:</b> Dự án thử nghiệm, phi thương mại, cung cấp nguyên trạng và KHÔNG BẢO HÀNH. Bạn tự chịu rủi ro khi sử dụng; tác giả không chịu trách nhiệm về thiệt hại phát sinh, kể cả mất dữ liệu. Xem LICENSE, DISCLAIMER.txt và THIRD_PARTY_NOTICES.md trong thư mục cài đặt.</p>',
              source=source)
