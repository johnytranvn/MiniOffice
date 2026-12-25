# Thành phần của bên thứ ba / Third-party notices

[Tiếng Việt](#tiếng-việt) · [English](#english)

# Tiếng Việt

MiniOffice được phát hành theo **AGPL-3.0-only** (tệp `LICENSE`). Phần mềm dùng các thành phần dưới đây; mỗi thành phần
giữ bản quyền và giấy phép của tác giả nó.

- **Gói mã nguồn này** không chứa mã của các thư viện trong bảng 1; `pip` tải chúng về theo `requirements.txt`.
- **Bản EXE và bộ cài** có chứa chúng. `build/build_exe.py` chép toàn văn giấy phép của từng gói vào thư mục `licenses`
  cạnh `MiniOffice.exe`, cùng `LICENSE`, `DISCLAIMER.txt` và tệp này.

## 1. Thư viện trong bản EXE

Phiên bản lấy theo `requirements.txt`; "theo pip" là gói được kéo theo, số phiên bản nằm ở tên thư mục trong `licenses`.

| Thành phần | Phiên bản | Giấy phép | Mã nguồn |
|---|---|---|---|
| Python (kèm thư viện chuẩn, SQLite, OpenSSL) | 3.11 | PSF-2.0; SQLite: phạm vi công cộng; OpenSSL 3: Apache-2.0 | https://github.com/python/cpython |
| Qt 6 (Core, Gui, Widgets, PrintSupport, Svg, Network, Multimedia) | 6.12.1 | LGPL-3.0-only (hoặc GPL-2.0/3.0) | https://github.com/qt/qtbase/tree/v6.12.1 |
| **Qt Charts** | 6.12.1 | **GPL-3.0-only** (không có LGPL) | https://github.com/qt/qtcharts/tree/v6.12.1 |
| Qt Virtual Keyboard (Qt tự kéo theo) | 6.12.1 | GPL-3.0-only | https://github.com/qt/qtvirtualkeyboard/tree/v6.12.1 |
| FFmpeg (đi kèm Qt Multimedia) | theo Qt 6.12.1 | LGPL-2.1-or-later | https://github.com/FFmpeg/FFmpeg |
| PySide6-Essentials, PySide6-Addons, shiboken6 | 6.12.1 | LGPL-3.0-only (hoặc GPL-2.0/3.0) | https://github.com/pyside/pyside-setup |
| **PyMuPDF** (kèm MuPDF) | 2.2 | **AGPL-3.0** (hoặc giấy phép thương mại Artifex) | https://pypi.org/project/PyMuPDF/2.2/#files |
| python-docx | 1.2.0 | MIT | https://github.com/python-openxml/python-docx |
| openpyxl | 3.1.5 | MIT | https://pypi.org/project/openpyxl/3.1.5/#files |
| et_xmlfile | 2.0.0 | MIT | https://pypi.org/project/et-xmlfile/2.0.0/#files |
| python-calamine (kèm calamine, Rust) | 0.11.0 | MIT; các crate Rust: MIT, Apache-2.0, BSD-3-Clause, Zlib, Unicode-3.0 | https://github.com/dimastbk/python-calamine |
| python-pptx | 1.0.2 | MIT | https://github.com/scanny/python-pptx |
| XlsxWriter (python-pptx dùng) | theo pip | BSD-2-Clause | https://github.com/jmcnamara/XlsxWriter |
| pypdf | 7.4.0 | BSD-3-Clause | https://github.com/py-pdf/pypdf |
| pyHanko | 0.38.2 | MIT (có phần lấy từ PyPDF2, BSD-3-Clause) | https://github.com/MatthiasValvekens/pyHanko |
| pyhanko-certvalidator | 0.33.1 | MIT | https://github.com/MatthiasValvekens/pyHanko |
| asn1crypto, oscrypto | theo pip | MIT | https://github.com/wbond/asn1crypto |
| cryptography | 51.0.1 | Apache-2.0 hoặc BSD-3-Clause | https://github.com/pyca/cryptography |
| cffi / pycparser | theo pip | MIT-0 / BSD-3-Clause | https://github.com/python-cffi/cffi |
| aiohttp, multidict, yarl, propcache, frozenlist, aiosignal (pyHanko kéo theo) | theo pip | Apache-2.0 (aiohttp có phần MIT) | https://github.com/aio-libs |
| aiohappyeyeballs, typing_extensions | theo pip | PSF-2.0 | https://github.com/python/typing_extensions |
| attrs, tzlocal, uritools | theo pip | MIT | https://github.com/python-attrs/attrs |
| idna | theo pip | BSD-3-Clause | https://github.com/kjd/idna |
| certifi | theo pip | MPL-2.0 | https://github.com/certifi/python-certifi |
| platformdirs | 4.15.1 | MIT | https://github.com/tox-dev/platformdirs |
| packaging | theo pip | Apache-2.0 hoặc BSD-2-Clause | https://github.com/pypa/packaging |
| setuptools (PyInstaller kéo theo) | theo pip | MIT | https://github.com/pypa/setuptools |
| psutil | theo pip | BSD-3-Clause | https://github.com/giampaolo/psutil |
| lxml (kèm libxml2, libxslt) | 6.2.1 | BSD-3-Clause; libxml2, libxslt: MIT | https://github.com/lxml/lxml |
| Pillow (kèm các thư viện ảnh) | 13.0.0 | MIT-CMU; các thư viện kèm theo ghi trong LICENSE của gói | https://github.com/python-pillow/Pillow |
| Pyphen | 0.19.0 | GPL-2.0-or-later, LGPL-2.1-or-later hoặc MPL-1.1 | https://github.com/Kozea/Pyphen |

**Vì sao chọn AGPLv3.** PyMuPDF theo AGPL-3.0 và Qt Charts chỉ có GPL-3.0 (hoặc giấy phép trả tiền), nên bản EXE ghép
chung phải phát hành theo điều khoản của hai giấy phép này. Điều 13 của GPLv3 và AGPLv3 cho phép ghép hai loại với nhau.
Các giấy phép còn lại trong bảng dùng chung được với AGPLv3.

`pymupdf.layout`, numpy, onnxruntime, networkx, protobuf, PyYAML, flatbuffers và tabulate được `pip` cài kèm PyMuPDF nhưng
MiniOffice không gọi tới và không đưa vào bản EXE.

## 2. Từ điển ngắt từ (đi kèm Pyphen)

Pyphen mang theo các từ điển `hyph_*.dic` của LibreOffice, mỗi từ điển có giấy phép riêng (LGPL, GPL, MPL, MIT, BSD, LPPL,
CC BY-SA...). MiniOffice chỉ đọc chúng như dữ liệu, không sửa. Tệp `README_hyph_*.txt` và phần đầu từng từ điển ghi rõ tác giả
và giấy phép; chúng nằm nguyên trong `_internal/pyphen/dictionaries` của bản EXE.

## 3. Công cụ build và kiểm thử

| Thành phần | Giấy phép | Ghi chú |
|---|---|---|
| PyInstaller | GPL-2.0-or-later kèm ngoại lệ cho bootloader | bootloader nằm trong EXE; ngoại lệ cho phép phân phối cùng chương trình |
| Inno Setup | giấy phép Inno Setup | tạo bộ cài |
| pytest, psutil, XlsxWriter | MIT, BSD-3-Clause, BSD-2-Clause | chỉ để kiểm thử |

## 4. Tệp của bên thứ ba có trong gói mã nguồn

| Tệp | Nguồn | Giấy phép |
|---|---|---|
| `tests/data/third_party/vbaProject.bin` (cũng nằm trong `tests/data/vba_macro.xlsm`) | XlsxWriter, John McNamara | BSD-2-Clause, `tests/data/third_party/LICENSE-XlsxWriter.txt` |
| Mẫu trống mặc định bên trong `tests/data/*.docx`, `*.pptx` | python-docx, python-pptx (Steve Canny) | MIT |
| `licenses/*.txt`, `LICENSE` | Free Software Foundation, Mozilla, Apache, Python | toàn văn giấy phép, được phép sao chép nguyên văn |

Biểu tượng trong `assets/icons` do `tools/make_icon.py` vẽ; biểu tượng trên ribbon do mã nguồn MiniOffice tự vẽ.

## 5. Chương trình tùy chọn, không đi kèm

LibreOffice (MPL-2.0) và Tesseract OCR (Apache-2.0) do người dùng tự cài; MiniOffice chỉ gọi chúng như chương trình riêng.

## 6. Mã nguồn tương ứng

Người phát hành bản EXE phải cung cấp mã nguồn đúng phiên bản của MiniOffice cùng các thư viện (điều 6 của AGPLv3). Cột
"Mã nguồn" chỉ nơi lấy mã nguồn của từng thư viện. Nếu nơi đó ngừng cung cấp, người phát hành bản EXE vẫn phải bảo đảm người
nhận lấy được mã nguồn.

---

# English

MiniOffice is released under **AGPL-3.0-only** (see `LICENSE`). It uses the components below; each one remains under its
authors' own copyright and license.

- **This source package** does not contain the code of the libraries in table 1; `pip` downloads them from `requirements.txt`.
- **The EXE and the installer** do contain them. `build/build_exe.py` copies the license files of each package into the `licenses`
  folder next to `MiniOffice.exe`, together with `LICENSE`, `DISCLAIMER.txt` and this file.

## 1. Libraries in the EXE

Versions follow `requirements.txt`; "via pip" marks a package pulled in by another one, and its version is in the folder name
under `licenses`.

| Component | Version | License | Source code |
|---|---|---|---|
| Python (with the standard library, SQLite, OpenSSL) | 3.11 | PSF-2.0; SQLite: public domain; OpenSSL 3: Apache-2.0 | https://github.com/python/cpython |
| Qt 6 (Core, Gui, Widgets, PrintSupport, Svg, Network, Multimedia) | 6.12.1 | LGPL-3.0-only (or GPL-2.0/3.0) | https://github.com/qt/qtbase/tree/v6.12.1 |
| **Qt Charts** | 6.12.1 | **GPL-3.0-only** (no LGPL option) | https://github.com/qt/qtcharts/tree/v6.12.1 |
| Qt Virtual Keyboard (pulled in by Qt) | 6.12.1 | GPL-3.0-only | https://github.com/qt/qtvirtualkeyboard/tree/v6.12.1 |
| FFmpeg (shipped with Qt Multimedia) | as in Qt 6.12.1 | LGPL-2.1-or-later | https://github.com/FFmpeg/FFmpeg |
| PySide6-Essentials, PySide6-Addons, shiboken6 | 6.12.1 | LGPL-3.0-only (or GPL-2.0/3.0) | https://github.com/pyside/pyside-setup |
| **PyMuPDF** (with MuPDF) | 2.2 | **AGPL-3.0** (or Artifex commercial license) | https://pypi.org/project/PyMuPDF/2.2/#files |
| python-docx | 1.2.0 | MIT | https://github.com/python-openxml/python-docx |
| openpyxl | 3.1.5 | MIT | https://pypi.org/project/openpyxl/3.1.5/#files |
| et_xmlfile | 2.0.0 | MIT | https://pypi.org/project/et-xmlfile/2.0.0/#files |
| python-calamine (with calamine, Rust) | 0.11.0 | MIT; Rust crates: MIT, Apache-2.0, BSD-3-Clause, Zlib, Unicode-3.0 | https://github.com/dimastbk/python-calamine |
| python-pptx | 1.0.2 | MIT | https://github.com/scanny/python-pptx |
| XlsxWriter (used by python-pptx) | via pip | BSD-2-Clause | https://github.com/jmcnamara/XlsxWriter |
| pypdf | 7.4.0 | BSD-3-Clause | https://github.com/py-pdf/pypdf |
| pyHanko | 0.38.2 | MIT (parts taken from PyPDF2, BSD-3-Clause) | https://github.com/MatthiasValvekens/pyHanko |
| pyhanko-certvalidator | 0.33.1 | MIT | https://github.com/MatthiasValvekens/pyHanko |
| asn1crypto, oscrypto | via pip | MIT | https://github.com/wbond/asn1crypto |
| cryptography | 51.0.1 | Apache-2.0 or BSD-3-Clause | https://github.com/pyca/cryptography |
| cffi / pycparser | via pip | MIT-0 / BSD-3-Clause | https://github.com/python-cffi/cffi |
| aiohttp, multidict, yarl, propcache, frozenlist, aiosignal (pulled in by pyHanko) | via pip | Apache-2.0 (parts of aiohttp: MIT) | https://github.com/aio-libs |
| aiohappyeyeballs, typing_extensions | via pip | PSF-2.0 | https://github.com/python/typing_extensions |
| attrs, tzlocal, uritools | via pip | MIT | https://github.com/python-attrs/attrs |
| idna | via pip | BSD-3-Clause | https://github.com/kjd/idna |
| certifi | via pip | MPL-2.0 | https://github.com/certifi/python-certifi |
| platformdirs | 4.15.1 | MIT | https://github.com/tox-dev/platformdirs |
| packaging | via pip | Apache-2.0 or BSD-2-Clause | https://github.com/pypa/packaging |
| setuptools (pulled in by PyInstaller) | via pip | MIT | https://github.com/pypa/setuptools |
| psutil | via pip | BSD-3-Clause | https://github.com/giampaolo/psutil |
| lxml (with libxml2, libxslt) | 6.2.1 | BSD-3-Clause; libxml2, libxslt: MIT | https://github.com/lxml/lxml |
| Pillow (with its imaging libraries) | 13.0.0 | MIT-CMU; bundled libraries are listed in the package's LICENSE | https://github.com/python-pillow/Pillow |
| Pyphen | 0.19.0 | GPL-2.0-or-later, LGPL-2.1-or-later or MPL-1.1 | https://github.com/Kozea/Pyphen |

**Why AGPLv3.** PyMuPDF is under AGPL-3.0 and Qt Charts is only available under GPL-3.0 (or a paid license), so the combined EXE
has to be released under the terms of those two licenses. Section 13 of both the GPLv3 and the AGPLv3 allows combining the two.
The other licenses in the table are compatible with the AGPLv3.

`pymupdf.layout`, numpy, onnxruntime, networkx, protobuf, PyYAML, flatbuffers and tabulate are installed by `pip` along with
PyMuPDF, but MiniOffice does not use them and they are not included in the EXE.

## 2. Hyphenation dictionaries (shipped with Pyphen)

Pyphen carries the `hyph_*.dic` dictionaries from LibreOffice, each under its own license (LGPL, GPL, MPL, MIT, BSD, LPPL,
CC BY-SA...). MiniOffice only reads them as data and does not change them. The `README_hyph_*.txt` files and the header of each
dictionary name its authors and license; they are kept unchanged in `_internal/pyphen/dictionaries` of the EXE build.

## 3. Build and test tools

| Component | License | Notes |
|---|---|---|
| PyInstaller | GPL-2.0-or-later with a bootloader exception | the bootloader is part of the EXE; the exception allows distributing it with the program |
| Inno Setup | Inno Setup License | creates the installer |
| pytest, psutil, XlsxWriter | MIT, BSD-3-Clause, BSD-2-Clause | used for testing only |

## 4. Third-party files in the source package

| File | Origin | License |
|---|---|---|
| `tests/data/third_party/vbaProject.bin` (also inside `tests/data/vba_macro.xlsm`) | XlsxWriter, John McNamara | BSD-2-Clause, `tests/data/third_party/LICENSE-XlsxWriter.txt` |
| Default blank templates inside `tests/data/*.docx`, `*.pptx` | python-docx, python-pptx (Steve Canny) | MIT |
| `licenses/*.txt`, `LICENSE` | Free Software Foundation, Mozilla, Apache, Python | full license texts, verbatim copying permitted |

The icons in `assets/icons` are drawn by `tools/make_icon.py`; the ribbon icons are drawn by MiniOffice's own code.

## 5. Optional programs, not included

LibreOffice (MPL-2.0) and Tesseract OCR (Apache-2.0) are installed by the user; MiniOffice only runs them as separate programs.

## 6. Corresponding source code

Whoever distributes the EXE must provide the source code of that exact version of MiniOffice and of its libraries (section 6 of
the AGPLv3). The "Source code" column shows where to get the source of each library. If a location stops offering it, the
distributor of the EXE must still make sure that recipients can get the source code.
