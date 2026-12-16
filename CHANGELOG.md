# CHANGELOG — Lịch Sử Thay Đổi & Tiến Hóa Dự Án (v1.0 → v6.0.0)

Tài liệu này tổng hợp toàn bộ lộ trình nâng cấp, các phân hệ kiến trúc mới, và các cải tiến công nghệ từ phiên bản cơ sở (v1.0 Baseline) cho đến phiên bản hoàn thiện hiện tại (**v6.0.0 Production Grade — Modular Architecture Overhaul, Typed Python ↔ TypeScript Contracts, MCP v2, ProcessPool Jobs & Cancel, Ephemeral 256-bit Session Auth, Hybrid Vector RAG + Copilot SSE, Side-by-Side Diff Viewer + Snapshot Undo, Vitest + CI/CD & Portable Desktop Default**) của bộ công cụ **`antigravity-doc-handler`**.

---

## 1. Bảng So Sánh Toàn Diện (Feature Comparison Matrix)

| Phân hệ / Tiêu chí kỹ thuật | Phiên bản cũ (v1.0 Baseline) | Phiên bản hiện tại (v6.0.0 Production Grade) | Lợi ích & Độ tin cậy thực tế |
| --- | --- | --- | --- |
| **Tái Kiến Trúc Mô-đun, Bảo Mật Phiên & Hybrid Copilot v6.0.0** | Một số tệp lõi & server > 1.000 dòng; hợp đồng Python ↔ TypeScript viết tay dễ lệch kiểu; chưa có Vector RAG, Copilot SSE streaming, hủy tác vụ process pool hay CI/CD tự động; `main.py` mở Tkinter cũ. | **Nâng Cấp Toàn Diện Kiến Trúc & Tính Năng v6.0.0**: (1) **Giải phẫu Monolith & Facade `__all__` 100%**: Tách `core/pptx/writer.py`, `core/converter/{pdf_toolkit,markdown}.py`, `core/xlsx/formula_evaluator.py`, `server/{app,mcp_server}.py`, `cli/ai_tools.py`, chuẩn hóa `core/utils/`, `core/docx/oxml_helpers.py` và `core/contracts.py -> src/types/api.ts` (`export_ts_contracts.py --check`); (2) **MCP v2 & Persistent Process Jobs**: `resources/*`, `prompts/*`, `notifications/progress`, HTTP/SSE `/api/mcp`, `ProcessPoolExecutor` + `cancel_job` qua SQLite WAL; (3) **Bảo Mật Hardened Default**: Bật mặc định **Ephemeral 256-bit Session Token** (`X-Session-Token` + `HttpOnly; SameSite=Strict` cookie, từ chối `?api_key=`), HTML Email Sanitizer chống XSS (`SafeEmailHTMLSanitizer`) & RFC 3161 TSA + PDF `/DSS` LTV; (4) **Hybrid Vector RAG & Copilot SSE**: `VectorEmbeddingStore` (Ollama `/api/embeddings` + RRF Merge, 0 gói pip mới, fallback mượt về FTS5) + `/api/copilot/chat/stream` + Thẻ Hành Động thực thi `execute_tool`; (5) **Web Diff/Undo, Vitest & Desktop Portable**: Side-by-Side Diff Viewer (`WordDiffPage`), Snapshot Undo Stack (`SessionFilesContext`), `npm run test:unit` (Vitest), `python main.py` mặc định khởi chạy **Native WebView App Mode** (`--legacy-tk` deprecated), `tools/package_desktop.py`, `tools/gen_docs_catalog.py` & GitHub Actions CI. | Codebase sạch, tách tầng nghiêm ngặt không lệch kiểu dữ liệu, bảo mật cục bộ mặc định 256-bit token, tìm kiếm RAG ngữ nghĩa + FTS5 tức thì và sẵn sàng đóng gói phát hành Portable Desktop 1-click. |
| **Modern Office Clean UX Overhaul v5.2.0 (Workstation UI & Schema-Aware Controls)** | Sidebar 20 mục dọc phải cuộn; 12 tab Excel gãy 4 hàng; phải gõ tay tên cột Excel dễ sai chính tả; khung Split 5:7 cứng nhắc; chọn vị trí mộc PDF bằng dropdown mù; 3 file UI > 1.000 dòng | **Trùng Tu Giao Diện Chuẩn Desktop Office Hiện Đại (Linear / Fluent 2 — 0 phụ thuộc npm mới)**: (1) **Điều hướng 2 tầng (`LeftSidebar.tsx`)**: Icon Rail 6 trụ cột + Contextual Sub-Sidebar theo ngữ cảnh (tự gập thành Drawer `< 1024px`) + tiêm động `__APP_VERSION__` và **Storage Status Pill** (`/api/session/storage-stats`); (2) **Workstation `SplitWorkspace`**: Kéo giãn tỷ lệ trái/phải lưu `localStorage`, `topToolbar`, `stickyFooter` cố định nút CTA, nút **Phóng to Toàn Màn Hình** và công tắc **`[ Bản gốc \| Kết quả ]`** trên `InlinePreviewPane` (tách thành 3 viewers độc lập); (3) **Schema-Aware Excel (`useExcelSchema`, `ExcelColumnPicker`)**: API `/api/xlsx/inspect-schema` đọc Sheet & Header thật (`read_only=True`) biến 18+ ô nhập thành chip/dropdown thông minh + tách `ExcelPowerSuitePage` thành 3 module con; (4) **Visual PDF Placement (`PdfVisualPlacementPicker`)**: Chấm/kéo vị trí đặt Mộc nghiệp vụ động (`x_pct`, `y_pct`) & Chữ ký trực tiếp trên mặt giấy PDF thật + tách `PdfProHubPage` thành 3 module con; (5) **Role-Based Home Dashboard**: Lối tắt theo vai trò văn phòng + Mẫu lưu & Lịch sử sống từ SQLite | Biến Web Studio thành bàn làm việc văn phòng mượt mà dùng suốt 8 giờ/ngày, loại bỏ hoàn toàn lỗi gõ sai tên cột Excel và căn lệch vị trí đóng dấu PDF |
| **Deep Pure Office IT Mastery v5.1.0 (5 Gói Thực Chiến Văn Phòng)** | Không có tách ô gộp điền lặp ERP, đối soát công nợ theo khóa, khối ký tên NĐ30, OCR Searchable PDF, hậu kỳ PPTX hay Thư viện Mẫu cá nhân | **5 Gói Nghiệp Vụ Tin Học Văn Phòng Chuyên Sâu (11 Route Modules, 60 MCP Tools, 461 Automated Tests — 459 Passed, 2 Skipped)**: (1) **Excel Kế toán & Nhân sự (`core/xlsx/office_ops.py`, `tracker.py`)**: Unmerge & Fill Down, Unpivot xoay dọc, Đối soát 2 bảng theo Key + dung sai số tiền (`_Reconcile_Summary`/`Amount_Mismatch`), Cột đọc tiền bằng chữ VNĐ & Bỏ dấu/ASCII Slug, Gộp/Tách Sheet nội bộ `.zip`, Dọn ghost rows/cols + Paste Values AST + Khóa/Mở khóa Sheet, và Work Tracker Sửa/Xóa trực tiếp; (2) **Word NĐ30 & Chốt Bản Sạch (`core/docx/`)**: Khối Nơi nhận & Ký tên 2 cột chuẩn NĐ 30/2020, Ẩn số trang Trang 1 (`different_first_page_header_footer`), Accept All Track Changes & Strip Comments sạch XML; (3) **OCR Searchable PDF & PDF Pro 20 Tools (`ocr_pipeline.py`, `pdf_toolkit.py`)**: Xuất PDF 2 lớp giữ ảnh scan + lớp chữ Unicode ẩn (`render_mode=3`), Kiểm chứng chữ ký số PAdES trên Web UI (`/api/pdf/verify-sign`), Tách PDF theo dung lượng MB hoặc Mục lục Bookmarks, và Đóng mộc nghiệp vụ động (`ĐÃ THANH TOÁN`, `SAO Y BẢN CHÍNH`); (4) **PowerPoint Hậu Kỳ & Ma Trận Chuyển Đổi Mở Rộng (`core/pptx/toolkit.py`, `core/converter/html_data.py`)**: Quét/điền `{{KEY}}` & Batch Mail Merge Slide, Nén ảnh `ppt/media/`, Gộp/Tách Slide, Trích xuất Speaker Notes, chuyển đổi `PPTX -> PDF/MD/DOCX`, `HTML -> MD/DOCX/PDF`, `CSV/JSON <-> XLSX`; (5) **Clean Before Send, Pipeline Batch & Local Template Library (`clean_before_send.py`, `templates_store.py`, `template_routes.py`)**: Nút 1-Click chốt sạch theo định dạng, chạy Pipeline hàng loạt ra `.zip` với 16 actions, và Thư viện Mẫu cá nhân lưu cục bộ SQLite `.web_templates/` | Giải quyết trọn vẹn các tác vụ thực chiến hàng ngày của Kế toán, Nhân sự, Văn thư Hành chính và Trợ lý tổng hợp trên 100% hạ tầng nội bộ không cần cài thêm thư viện ngoài |
| **Kiến Trúc Enterprise Omni-Studio v5.0 (Pure Office Suite, AST Calc, Vector Print, Viewers & RAG Copilot)** | Không có tính toán công thức ngoại tuyến; in xám bằng raster làm mờ chữ; xem tài liệu phải tải về máy; không có bộ công cụ Power Excel / Word Hành chính VN / AI Copilot nội bộ | **5 Giai Đoạn Nâng Cấp v5.0.0 & Củng Cố P0–P2**: (1) **AST Offline Formula Evaluator (`core/xlsx/formula_evaluator.py`)**: Giải trọn bộ **57+ công thức danh mục** (gồm `LET`/`LAMBDA`, `OFFSET`/`INDIRECT`, hàm dấu chấm `RANK.EQ`/`PERCENTILE.INC`/`NETWORKDAYS.INTL`/`WORKDAY.INTL`, tài chính & mảng động), chống tham chiếu vòng `#REF!` và tiêm `<v>` cùng ổ đĩa (`populate_cached_values`) + **COM Process Watchdog (`com_watchdog.py`)** cô lập `DispatchEx` theo PID; (2) **Industrial Vector Print & Persistent WAL Queue**: Thang xám Vector `/DeviceGray`, `DEVMODE` cục bộ từng lệnh in qua `DocumentProperties` + 600 DPI `csGRAY` GDI, bù trượt gáy sách Booklet Creep, **Chốt chặn G2**, và `PersistentJobQueue` **Chốt chặn G1**; (3) **In-Browser Document Viewers & Visual Field Mapper**: Xem trực tiếp PDF/DOCX/XLSX bọc **Chốt chặn G3**; (4) **Universal FTS5 RAG & Hybrid AI Copilot (`core/copilot/`)**: Tìm kiếm `< 5ms` + Action Cards khớp 100% UI; (5) **Pure Office Pivot — 3 Trụ Cột & Củng Cố P1/P2**: Streaming XLSX `ERR_XLSX_014`, chuyển `.xls`/`.xlsx` qua Excel COM/`xlrd`, `merge_docx_files` đồng bộ `numbering.xml`/`styles.xml`/headers-footers, PDF/A ICC stream `/DestOutputProfile`, và OCR fallback đa backend (Tesseract/RapidOCR/WinRT) | Giải quyết triệt để mọi điểm nghẽn của openpyxl, Win32 COM, in ấn công nghiệp, tài liệu lớn đa phần và biến Web/Desktop Studio thành bộ công cụ Tin học Văn phòng toàn năng |
| **Đường Ống Đa Bước & 6 Phân Hệ v4.6 (Omni-Pipeline, Deep CDR, PAdES & Code-to-Diagram)** | Chạy rời rạc từng công cụ đơn lẻ; không hỗ trợ ký số mật mã PKCS#7, PDF/A-2b, Excel-to-Brief hay AST Code-to-Diagram | **6 Phân Hệ Chiến Lược v4.6.0 & 5 Chốt Chặn Edge-Case**: (1) Ký số mật mã PKCS#7/PAdES (`/Type /Sig`, SHA-256 digest, `.pfx`/`.p12`) & Lưu trữ dài hạn ISO 19005-2 **PDF/A-2b** (`pdfaid:part=2`, sRGB `OutputIntents`); (2) **Excel-to-Brief** (`XLSX -> DOCX/MD/PDF` kèm `ERR_XLSX_015` Dual-Workbook tự tính `=SUM/AVERAGE/MIN/MAX` khi `data_only=True` trả về `None`) & **Cross-Workbook Consolidation**; (3) **Deep CDR** (`ERR_SEC_006`: bóc gỡ `vbaProject.bin`/OLE `MZ`, tự động nâng cấp `macroEnabled.main+xml` về chuẩn OpenXML và dọn sạch `.rels`) & **Smart Vietnamese PII Redactor** (`ERR_SEC_007`: kiểm tra mã tỉnh CCCD `001..096`, đầu số nhà mạng VN không kèm `VND/USD/đ/%`, Contextual Anchoring `STK/Số tài khoản` chống nhầm số tiền BCTC); (4) **Declarative Workflow Pipeline** (`core/pipeline/`, `ERR_PIPE_001`: trần `MAX_JOB_WORKERS=2` kiểm soát RAM máy trạm, dọn sạch 100% file tạm `step_*_temp.*` trong `finally`); (5) **AST Code-to-Diagram** (quét Python AST & SQL/Prisma DDL ra PlantUML/Mermaid/Draw.io + **Pure Vector SVG Exporter** + tự động chèn vào `.docx`/`.pptx`); (6) **Unified Desktop App Mode** (`ui/webview_launcher.py`, `ERR_UI_001`: cô lập `--user-data-dir` giữ sống server đúng vòng đời cửa sổ App) | Tự động hóa khép kín từ mã nguồn, bảng tính, hợp đồng đến ký số mật mã và lưu trữ vĩnh viễn; an toàn tuyệt đối trên cả máy trạm Windows lẫn container đám mây 512MB RAM |
| **Bảo Mật Tài Liệu & Cloudflare Audit (Document Security Suite)** | Không hỗ trợ kiểm tra tĩnh mã độc; file xuất có thể chứa macro độc hại hoặc DDE/Formula Injection | **Cloudflare Security Audit Harness & Document Sanitizer (`core/security/`)**: Tích hợp kép 2 cấp độ (Agentic Skill 6-phase + Core App Engine Gate 13); Mô hình Phản Biện Đối Nghịch (Adversarial Verifier) chia 3 trạng thái (`confirmed`, `needs_validation`, `rejected`); Khử 7 bất biến an ninh tài liệu: `ERR_SEC_001`..`007`; CLI `doc-security`, MCP tool `doc_security_audit`, REST API `/api/security/*`, và công tắc Gate 13 + Deep CDR + Smart PII trên Web Studio | Bảo vệ 100% doanh nghiệp và người dùng trước các cuộc tấn công khai thác qua tệp tin Office/PDF/CSV; khử hoàn toàn nguy cơ RCE và rò rỉ dữ liệu nhạy cảm mà không làm mất dữ liệu người dùng |
| **Bảo Mật & Xử Lý PDF (PDF Pro Studio)** | Chỉ có 5 công cụ cơ bản (merge, split, rotate, watermark, compress) | **Bộ Công Cụ PDF Pro 17-Tool Studio & Visual Organizer**: True Redaction xóa vĩnh viễn byte/pixel (`ERR_PDF_001`); Mã hóa AES-256 phân quyền in/copy/modify; Đóng dấu giáp lai đa trang $N$-lát cắt overlap 8% (`ERR_PDF_002`); Chuẩn hóa A4 vector centering & số Bates Unicode (`ERR_PDF_003`); Trích xuất bảng sang Excel giữ số 0 đầu (`ERR_XLSX_007`) & khổ in A4 ngang (`ERR_XLSX_008`); Trình biên tập trang trực quan (xoay 90°, xóa trang, thumbnail 120 DPI); Điền AcroForms; Đóng gói ZIP tự động khi tách trang | Biến phân hệ PDF thành vũ khí cấp Stirling-PDF / Adobe Acrobat Pro; giải quyết trọn vẹn yêu cầu bảo mật thông tin tài chính/hồ sơ thầu và chuẩn hóa hợp đồng doanh nghiệp Việt Nam |
| **Danh Sách & Đánh Số Word (Lists & Numbering)** | Dùng style `List Number` tĩnh của Word khiến số bị đếm tích lũy liên tục không reset; bullet không phân cấp; không hỗ trợ checkbox | **Native OpenXML Numbering Engine (`docx_lists.py`)**: Cấp phát `numId` động tự động reset về 1 (`startOverride=1`); Smart Continuation duy trì chuỗi số cha khi có sub-items xen kẽ; phân cấp 3 tầng (1->a->i, •->○->■); hỗ trợ checkbox (`☐`, `☑`); tương thích cả trong Table cells | Khi mở tài liệu trên Microsoft Word, nhấn Enter tự động sinh số tiếp theo; danh sách mới tự động bắt đầu từ 1; tuyệt đối không sinh số bừa bãi cho text thường |
| **Lưu Trữ Lịch Sử Tệp (History & Storage)** | Không có; chuyển đổi xong phải lưu thủ công | **Zero-Config SQLite Storage (`db_manager.py`)**: Tự động lưu ngầm lịch sử chuyển đổi vào `.web_outputs/studio_history.db`, tích hợp Drawer trượt trên Web Studio | 1-click tải lại tệp cũ hoặc xóa lịch sử; zero phụ thuộc bên ngoài; bảo vệ hoàn toàn file cá nhân trên Git |
| **Soạn Thảo Toán Học Trực Quan (Math Studio)** | Không có giao diện; chỉ chạy script CLI | **Interactive Math Studio & Equation Lab**: Palette chèn ký hiệu nhanh, mẫu công thức chuẩn kỹ thuật, Live Preview thời gian thực, 1-click xuất tệp Word DOCX | Soạn thảo công thức LaTeX trực quan trên trình duyệt và xuất sang Word chuẩn OMML với định dạng chuyên nghiệp |
| **Xử lý Hình ảnh DOCX** | Chỉ ghi text giữ chỗ dạng `[IMAGE: path]` | Nhúng ảnh nhị phân thực tế (Local path, Asset directory, Base64), tự động co ảnh bảo vệ lề in (`ERR_DOCX_005`), có thẻ Fallback trực quan khi thiếu ảnh | Tài liệu sinh ra có ảnh sắc nét Retina 300+ DPI, 100% không vỡ bố cục khi in ấn A4 hoặc xuất PDF |
| **Bảng biểu DOCX (Tables)** | Chỉ hỗ trợ ma trận ô phẳng $1 \times 1$; không hỗ trợ gộp ô; bảng dài tràn trang bị vỡ nét viền | Hỗ trợ gộp ô đa chiều (`colspan` ngang, `rowspan` dọc); tự động chèn `<w:cantSplit/>`, `<w:tblHeader/>`, `<w:vAlign w:val="center"/>`; tuân thủ tuyệt đối *The Last Paragraph Rule* (`ERR_DOCX_001`) | Bảng biểu hiển thị chuẩn OpenXML ISO/IEC 29500; tiêu đề tự lặp lại ở mọi trang; không bao giờ bị cắt đôi hàng chữ ngang mép trang |
| **Công thức Toán Word (DOCX Math)** | Không hỗ trợ; text công thức bị trơ hoặc lỗi phông | **Native Math Expression Engine (`docx_math.py`)**: Kiến trúc Dual-Mode kết hợp OpenXML Multi-Run (`<w:vertAlign>`, `<w:i/>`, Greek lexicon) cho inline `$ ... $` và OMML (`<m:oMath>`, `<m:f>`) cho phân số/block equation | Hiển thị công thức toán học chuyên nghiệp, ký tự Hy Lạp ($\alpha, \beta, \omega, \Delta$) và ký số dưới ($v_{ref}, P_{max}$) tương thích 100% mọi trình xem (Word, LibreOffice, WPS, Google Docs, Mobile) |
| **Bảo tồn Mẫu Word (Template Patching)** | Không có; chỉ ghi đè tạo file mới từ đầu làm mất Trang bìa và Header/Footer doanh nghiệp | **Chế độ In-Place Template Patching (`patch_docx_template`)**: Quét và thay thế placeholder `{{KEY}}` (hợp nhất run chống vỡ token) và `{{BLOCK:id}}` (chèn bảng/ảnh động); mở rộng `core/docx/toolkit.py` (Polish chuẩn NĐ30/2020, Merge, Split, Watermark VML & Page X/Y) | Giữ nguyên 100% Trang bìa (Cover Page), DrawingML, Logo doanh nghiệp, Header, Footer và mục lục tự động; đáp ứng trọn vẹn nghiệp vụ văn thư hành chính VN |
| **Trình diễn PowerPoint (PPTX Engine)** | Không hỗ trợ (chỉ có chuyển đổi PDF/Word cơ bản) | **Bộ sinh Slide 16:9 Tự động (`pptx_writer.py`, `pptx_engine.py`)**: Tỷ lệ chuẩn Widescreen 16:9 (`PPTX_INV_01`), Typography thuần đen `#000000` (`PPTX_INV_10`), Run-level formatting supremacy (`PPTX_INV_09`) | Tạo bài thuyết trình kỹ thuật chuẩn 1080p từ Markdown hoặc JSON AST; Ribbon và Color Picker của PowerPoint hoàn toàn tự do, không bị khóa cứng định dạng |
| **Toán học PowerPoint (PPTX Math)** | Không hỗ trợ | **Native DrawingML Math (`pptx_math.py`)**: Subscript (`baseline="-25000"`), Superscript (`baseline="30000"`), biến in nghiêng, đơn vị đứng thẳng | Công thức toán học và ký hiệu vật lý ($v_{ref} = 0\text{ m/s}$) hiển thị chuẩn DrawingML gốc, 0 lỗi namespace |
| **Xử lý Bảng tính Excel (Universal XLSX & Power Suite)** | Không hỗ trợ xử lý nâng cao, dễ mất hình khối DrawingML | **Universal Excel Engine (`writer.py`), Power Suite (`power_tools.py`), Tracker (`tracker.py`) & 57-Formula Playbook (`formula_playbook.py`)**: Chế độ Native openpyxl bảo toàn hình vẽ/ảnh, dịch chuyển công thức động qua Regex (`ERR_XLSX_002`), clone kiểu dáng từ prototype row (`ERR_XLSX_001`), làm sạch/tách họ tên/XLOOKUP Join/Auto Pivot Chart/so sánh chênh lệch trực quan, và cẩm nang 57 hàm thực chiến | Điền dữ liệu động, làm sạch số liệu kế toán-nhân sự, nối bảng không cần code và xuất báo cáo pivot có biểu đồ trực quan mà không làm hỏng logo hay công thức KPI |
| **Sơ đồ Kỹ thuật (Diagram Suite)** | Chỉ có sơ đồ cơ bản qua Chromium headless | **Hệ sinh thái Đa Engine**: Hỗ trợ 4 loại công nghệ: Draw.io Native mxGraph (`mxgraph_engine.py`), PlantUML cục bộ (`plantuml.jar` với chuẩn C4 nội bộ), Mermaid pastel phẳng, và Canvas Screen Flow tương tác | Xuất vector SVG và PNG siêu nét 300+ DPI, hỗ trợ kéo thả chỉnh sửa 2 chiều qua `diagram_editor.py` |
| **Quản lý Định dạng (Decoupled Styling)** | Code và Style bị trộn lẫn, khó thay đổi giao diện | Tách rời hoàn toàn Nội dung (`.md`) và Kiểu dáng (`.style.yaml`); tự động trích xuất metadata phong cách từ DOCX mẫu | Thay đổi toàn bộ phông chữ, màu sắc, lề trang chỉ bằng việc chỉnh sửa file YAML mà không cần sửa code |
| **Giao diện & CLI Dispatcher** | Các script chạy phân mảnh | `ai_tools_cli.py` hợp nhất toàn bộ lệnh Pure Office: `xlsx-*`, `docx-*`, `pptx-*`, `pdf-tools`, `doc-security`, `print-*`, `rag-*`, `copilot-chat`, `diagram-render`, `convert`, `system-maintenance` + Desktop GUI Tkinter (`main.py`) | Thân thiện cho cả người dùng cuối (chạy app desktop/web) và AI Coding Agent (gọi CLI dạng declarative JSON) |
| **Kiểm định Chất Lượng (Quality Assurance)** | 16 bài test sơ khai (bị lỗi hardcode đường dẫn trên máy khác) | **Toàn Bộ Automated Test Suites (100% Pass Rate)**: Bao phủ OpenXML, DrawingML, SQLite, Web REST/SSE, Server Security Guards, **60 MCP Tools**, **6 Pure Office Agent Skills**, PDF Pro 17-Tool Studio, 57-Formula Playbook, Excel Power Suite, Word Mastery NĐ30, Document Security Suite, và Enterprise Omni-Studio v5.0 | Bảo đảm tính ổn định tuyệt đối trong môi trường CI/CD và máy tính cá nhân |

---

## 2. Chi Tiết Các Phiên Bản Phát Triển

### Phiên Bản 6.0.0 (Modular Architecture Overhaul, Typed Python ↔ TypeScript Contracts, Ephemeral Session Auth, MCP v2, Hybrid Vector RAG, Copilot SSE Streaming, Side-by-Side Diff & Native WebView Desktop Default)

- **Phase 0 & 1 — Dọn Workspace, Tách Monolith & Chuẩn Hóa Hợp Đồng Kiểu (`core/utils/`, `core/contracts.py`, `src/types/api.ts`, `tools/export_ts_contracts.py`)**:
  - Di dời dữ liệu mẫu sang `examples/tracking/` và DB RAG mặc định sang `.web_outputs/universal_rag_fts.db`.
  - Tạo `core/utils/` (`vn_text.py`, `runtime.py`), `core/docx/oxml_helpers.py`, và nguồn hợp đồng kiểu duy nhất `core/contracts.py` tự động sinh & kiểm tra khớp `src/types/api.ts` qua cổng `gate_frontend` (`export_ts_contracts.py --check`).
  - Phân rã gọn sạch các tệp lớn (`core/pptx/writer.py`, `core/converter/{pdf_toolkit,markdown}.py`, `server/{app,mcp_server}.py`, `cli/ai_tools.py`, `core/xlsx/formula_evaluator.py`) nhưng giữ nguyên **100% `__all__` facades** (`test_v60_facade_exports.py`).
- **Phase 2 & 3 — MCP v2, ProcessPool Cancel & Siết Chặt Bảo Mật Cục Bộ (`server/middleware.py`, `server/schema_validator.py`, `server/mcp/`, `core/converter/email_handler.py`)**:
  - Nâng cấp `server/mcp/` hỗ trợ **MCP v2** (`resources/*`, `prompts/*`, `notifications/progress`, HTTP/SSE `/api/mcp` & `--http`) cùng **60 MCP Tools**.
  - Nâng cấp `PersistentJobQueue` hỗ trợ `execution_mode="process"` (`ProcessPoolExecutor`) và `cancel_job` kiểm tra cờ hủy an toàn qua SQLite WAL (`is_job_cancelled`).
  - Bật mặc định **Ephemeral 256-bit Session Token** khi server chạy trên `127.0.0.1` (`<meta name="ag-session-token">`, `X-Session-Token`, `HttpOnly; SameSite=Strict` cookie), loại bỏ `?api_key=` trên query string, bổ sung `SafeEmailHTMLSanitizer(HTMLParser)` và hỗ trợ RFC 3161 TSA + PDF `/DSS` LTV.
- **Phase 4 — Hybrid Vector RAG & Copilot SSE Streaming (`core/copilot/vector_store.py`, `copilot_routes.py`, `CopilotSidebar.tsx`)**:
  - Bổ sung `VectorEmbeddingStore` thuần Python stdlib + SQLite `float32` BLOB kết hợp **Reciprocal Rank Fusion (`rrf_merge`)** giữa FTS5 BM25 và Ollama `/api/embeddings` (0 gói pip mới, tự động fallback mượt về FTS5 khi Ollama ngoại tuyến).
  - Thêm endpoint `POST /api/copilot/chat/stream` phát token SSE theo thời gian thực cùng Thẻ Hành Động `execute_tool` thực thi 1-Click ngay trên `CopilotSidebar.tsx`.
- **Phase 5 — Side-by-Side Diff Viewer, Snapshot Undo, Vitest & Native WebView Default (`WordDiffPage.tsx`, `SessionFilesContext.tsx`, `main.py`, `tools/package_desktop.py`)**:
  - Bổ sung mảng `side_by_side` vào `RedlineDiffEngine` và bảng so sánh 2 cột **Bản gốc (v1) vs Bản sửa đổi (v2)** ngay trên `WordDiffPage.tsx`; thêm Undo Stack (`MAX_UNDO_SNAPSHOTS = 10`) trong `SessionFilesContext.tsx` & nút **Hoàn tác** trên `SessionFileTray.tsx`.
  - Tích hợp **Vitest** (`npm run test:unit`) kiểm thử frontend vào `gate_frontend` của `validate_project.py`.
  - Chuyển mặc định `python main.py` sang **Native WebView App Mode** (`ui/webview_launcher.py`), đưa Tkinter cũ (`desktop_app.py`) sau cờ `--legacy-tk` [DEPRECATED]; thêm trình đóng gói `tools/package_desktop.py` tạo bộ Portable Desktop release.
- **Phase 6 — CI/CD GitHub Actions & Tự Động Hóa Tài Liệu (`.github/workflows/ci.yml`, `tools/gen_docs_catalog.py`)**:
  - Thiết lập `.github/workflows/ci.yml` chạy kiểm tra contract, TypeScript, Vitest, Vite build, Python pytest và `validate_project.py`.
  - Bổ sung `tools/gen_docs_catalog.py` tự động sinh bảng đối chiếu **60 MCP Tools & CLI Subcommands** tại `docs/MCP_AND_CLI_CATALOG.md`.
- **Tracking v2 Hybrid Upgrade (`core/xlsx/tracker_v2.py`, `tracker.py`, `formula_functions.py`, `cli/`, `server/`, `WorkTrackerPage.tsx`, `tools/migrate_t12_tracking.py`)**:
  - Bổ sung kiến trúc **Tracking v2 Hybrid 3 tầng**: `Tổng hợp` (9 KPI Cards từ `Master_Tasks` & `Issue_Bug_Log` chống đếm trùng, thống kê Phân hệ & Loại việc kèm 2 biểu đồ native Excel, tổng hợp báo cáo sếp sạch gọn loại bỏ mã nội bộ `Task_ID`, đủ 5 trạng thái & đếm `Số việc log` theo `COUNTIF(...,"?*")` lẫn số lượt `Trượt kế hoạch`), `Master_Tasks` (8 cột tối giản + tự lấy trạng thái mới nhất xuyên các tab ngày + cảnh báo quá hạn `TODAY()`), `Issue_Bug_Log` (tách riêng lỗi QA/Blocker/Open Questions), và các tab ngày `dd-mm` hỗ trợ song song việc gắn `Task_ID` (`INDEX/MATCH`, dropdown không chặn gõ tự do `showErrorMessage=False`) hoặc việc tự nhập ad-hoc + bảng `DỰ KIẾN NGÀY HÔM SAU` (`J:O`) cho phép nhập nội dung tự do độc lập không phụ thuộc `Master_Tasks` và tự đối chiếu theo `Task_ID` hoặc khớp gần đúng text sang ngày sau.
  - Bổ sung hàm `CHAR()` và short-circuit AST `_XL_LAZY_IF`/`_XL_LAZY_IFERROR` vào `ASTFormulaEvaluator`/`formula_lexer` để nạp nhanh cached values `<v>` cho các công thức nối dòng `CHAR(10)`; mở rộng đồng bộ `init-month`, `task-add/list`, `log-daily` (nhận cả `task_id` hoặc `name` ad-hoc), `issue-add/update/list` trên CLI, REST API, MCP (`xlsx_tracker_manage`), và `WorkTrackerPage.tsx`.

### Phiên Bản 5.2.0 (Modern Office Clean UX Overhaul — 2-Tier Icon Rail, Resizable SplitWorkspace, Before/After Preview, Schema-Aware Excel Column Picker, Visual PDF Placement Picker & Modular UI Refactor)

- **Phase 1 — Design Tokens `Modern Office Clean`, Dynamic Version & Điều Hướng 2 Tầng (`vite.config.js`, `tailwind.config.js`, `index.css`, `LeftSidebar.tsx`, `HeaderBar.tsx`, `system_routes.py`)**:
  - Thiết lập bề mặt phân tầng dịu mắt (`#F4F6F9` Light / `#0B1120` Dark), cỡ chữ cơ sở `13px`, tiêm tự động `__APP_VERSION__` từ `package.json` và đồng bộ động `APP_VERSION` tại `/api/health`.
  - Bổ sung `GET /api/session/storage-stats` hiển thị **Storage Status Pill** tinh tế trên `HeaderBar` thay cho nút đỏ gây nhiễu.
  - Chuyển đổi `LeftSidebar.tsx` sang **2 tầng: Primary Icon Rail (6 trụ cột) + Contextual Sub-Sidebar** (tự chuyển thành slide-over Drawer dưới `1024px`).
- **Phase 2 — Workstation `SplitWorkspace` Kéo Giãn & Đối Chiếu `[ Bản gốc | Kết quả ]` (`SplitWorkspace.tsx`, `InlinePreviewPane.tsx`, `preview/viewers/*`)**:
  - Nâng cấp `SplitWorkspace` hỗ trợ kéo thanh chia tỷ lệ trái/phải (`30%–62%`, lưu `localStorage`), `topToolbar` toàn chiều ngang và `stickyFooter` ghim cố định nút CTA.
  - Tách `InlinePreviewPane.tsx` (`1.008` dòng) thành 3 module viewer độc lập (`DocxAstViewer`, `XlsxGridViewer`, `PdfAndMediaViewer`), bổ sung công tắc **`[ Bản gốc | Kết quả ]`** và chế độ **Phóng to Toàn Màn Hình (`Maximize2` / `Esc`)**.
- **Phase 3 — Schema-Aware Excel Power Suite (`xlsx_routes.py`, `useExcelSchema.ts`, `ExcelColumnPicker.tsx`, `excel/power-panels/*`)**:
  - Bổ sung `POST /api/xlsx/inspect-schema` (`read_only=True`) tự động dò danh sách Sheet và dòng tiêu đề cột thật cho cả `.xlsx`/`.xlsm`/`.xls` và `.csv`.
  - Xây dựng `<ExcelColumnPicker>` & `<ExcelSheetPicker>` biến toàn bộ các trường nhập cột/sheet trên 12 công cụ Excel thành chip/dropdown chọn nhanh có tìm kiếm; giải phẫu `ExcelPowerSuitePage.tsx` (`1.010` dòng) thành 3 module panel gọn sạch.
- **Phase 4 — Visual PDF Placement Picker & Giải Phẫu PDF Pro 20 Tools (`pdf_toolkit.py`, `pdf_routes.py`, `PdfVisualPlacementPicker.tsx`, `pdf/panels/*`)**:
  - Mở rộng `stamp_business_badge_pdf` nhận tọa độ trực quan tùy chọn `(x_pct, y_pct)` tương thích ngược 100%.
  - Xây dựng `<PdfVisualPlacementPicker>` dựng ảnh thu nhỏ trang PDF thực tế cho phép người dùng chấm/kéo trực tiếp vị trí đặt **Mộc nghiệp vụ động** và **Chữ ký tay/ảnh dấu**; giải phẫu `PdfProHubPage.tsx` (`1.563` dòng) thành 3 module panel.
- **Phase 5 — Role-Based Home Dashboard & Kiểm Định Toàn Diện (`HomeLauncherPage.tsx`, `tests/test_v52_ui_backend_apis.py`, `e2e/studio.spec.ts`)**:
  - Tái cấu trúc Trang chủ với 4 lối tắt theo vai trò văn phòng (*Văn thư NĐ30*, *Kế toán – Nhân sự*, *PDF Pro 20*, *Clean Before Send*) và 2 cột dữ liệu sống kết nối trực tiếp SQLite (*Mẫu đã lưu* & *Tệp gần đây*).
  - Bổ sung `tests/test_v52_ui_backend_apis.py` & `tests/test_v52_image_enhancer.py`, cập nhật `e2e/studio.spec.ts` vượt qua **4/4 Playwright E2E Browser Tests** trên Microsoft Edge với 0 lỗi console.
- **Phase 6 — Scan Flatten & Natural Optical Deblur 4x (`core/converter/image_enhancer.py`, `convert_routes.py`, `server/app.py`, `cli/ai_tools.py`, `server/mcp_server.py`, `ImageEnhancePage.tsx`)**:
  - Tích hợp mô-đun làm phẳng phối cảnh 4 góc (`detect_document_corners` + `homography`) và khử nhòe quang học `Richardson-Lucy` khóa cận biên `3×3` (`deringed_richardson_lucy`, không ghép mặt giả), hỗ trợ 2 chế độ offline (`natural` + `document` chuẩn hóa ánh sáng & lọc mộc đỏ HSV) và tùy chọn `cloud_hybrid` (Gemini Image API trên ảnh đã nắn phẳng) xuất `1x`/`2x`/`4x` @ `300 DPI`.
  - Đấu nối đồng bộ 4 tầng: `POST /api/image/enhance`, SSE job `image-enhance`, CLI `image-enhance`, MCP tool #57 `doc_image_enhance`, Action Card Copilot, và trang Web Studio `ImageEnhancePage.tsx` (`[ Bản gốc | Kết quả ]` + Zoom + Fullscreen Preview).
  - **Fix `Job not found: jobs` (`server/app.py`)**: Khắc phục lỗi lệch chỉ mục tách đường dẫn `parts[1]` $\to$ `parts[2]` (`job_id`) và `parts[3] == "stream"` tại nhánh `GET /api/jobs/*`, khôi phục hoàn toàn SSE streaming và polling cho mọi tác vụ bất đồng bộ (`convert`, `batch-convert`, `ocr-scan`, `image-enhance`, `mail-merge`, `pipeline-run`, `docx-to-pptx`, `pdf-to-pptx`, `render-diagram`).
- **Unified Project Validator (`tools/validate_project.py`, `cli/ai_tools.py`, `package.json`, `tests/test_validate_project.py`)**:
  - Bổ sung lệnh kiểm định hợp nhất toàn project (`python ai_tools_cli.py validate-project` / `npm run validate` / `npm run validate:quick` / `npm run validate:e2e`) chạy tuần tự 6 cổng mặc định (`python_static` AST + `core/` layer isolation + smoke import + optional `pyright`/`ruff`, `env_doctor`, `version_sync`, `docs_sync`, `frontend` `tsc --noEmit` + `vite build`, `pytest`) và cổng tùy chọn `--e2e` (`playwright test`), hỗ trợ `--fail-fast`, `--strict-env`, `--gate`, `--json` cùng bộ unit test `tests/test_validate_project.py`.

### Phiên Bản 5.1.0 (Deep Pure Office IT Mastery — 12-Tool Excel Accounting/HR Suite, Word NĐ30 Signature/Page-1/Clean Revisions, Searchable PDF OCR, PDF Pro 20 Tools, PPTX Post-Production, Clean Before Send & Local Template Library)

- **Gói 1 — Excel Thực Chiến Kế Toán – Nhân Sự & Work Tracker CRUD (`core/xlsx/office_ops.py`, `core/xlsx/tracker.py`, `server/routes/xlsx_routes.py`, `src/features/excel/`)**:
  - Bổ sung 6 nghiệp vụ Excel chuyên sâu: `unmerge_and_fill_down` (tách ô gộp ERP & điền giá trị + style xuống các ô con), `unpivot_worksheet` (xoay bảng ngang thành bảng dọc `Unpivoted_Data`), `reconcile_workbooks_by_key` (đối soát 2 bảng theo khóa + dung sai số tiền xuất 5 sheet `_Reconcile_Summary`, `Matched`, `Amount_Mismatch`, `Only_In_Left`, `Only_In_Right`), `enrich_vietnamese_columns` (cột đọc tiền bằng chữ VNĐ, bỏ dấu tiếng Việt & ASCII slug), `merge_or_split_sheets` (gộp các sheet trong 1 file hoặc tách từng sheet ra `.zip`), và `cleanup_and_finalize_workbook` (xóa ghost rows/cols, Paste Values bằng `ASTFormulaEvaluator`, xóa comments, khóa/mở khóa mật khẩu sheet).
  - Hoàn thiện CRUD cho `OfficeWorkTracker` (`update_entry`, `delete_entry` tự động đánh lại STT) cùng nút Sửa/Xóa trực tiếp trên `WorkTrackerPage.tsx`.
  - Mở rộng `ExcelPowerSuitePage.tsx` từ 6 lên 12 công cụ & bổ sung 8 REST endpoints `/api/xlsx/{unmerge-fill,unpivot,reconcile,vn-enrich,sheet-ops,finalize,tracker/update,tracker/delete}`.
- **Gói 2 — Word Nghị Định 30/2020/NĐ-CP Hoàn Chỉnh & Chốt Bản Sạch (`core/docx/presets.py`, `advanced_engine.py`, `toolkit.py`, `server/routes/docx_routes.py`, `src/features/word/WordPolishPage.tsx`)**:
  - Bổ sung `build_administrative_signature_block` tạo bảng 2 cột không viền cuối văn bản (*Nơi nhận* + *Thẩm quyền/Chức danh/Ký tên* chuẩn NĐ30, tuân thủ `ERR_DOCX_001/003`).
  - Mở rộng `inject_dynamic_page_numbers(..., hide_first_page=True)` bật `different_first_page_header_footer = True` ẩn số trang ở Trang 1 (mặc định bật cho `preset="nd30"`).
  - Bổ sung `accept_revisions_and_clean_comments` (dùng `lxml.etree` bảo toàn namespace OpenXML: chấp nhận `<w:ins>`/`<w:moveTo>`, gỡ `<w:del>`/`<w:moveFrom>`/property changes, dọn sạch `word/comments*.xml`, `[Content_Types].xml` & `*.rels`) + endpoint `POST /api/docx/clean-revisions`.
- **Gói 3 — OCR Searchable PDF 2 Lớp & PDF Pro 20 Công Cụ (`core/converter/ocr_pipeline.py`, `pdf_toolkit.py`, `server/routes/pdf_routes.py`, `convert_routes.py`, `src/features/pdf/PdfProHubPage.tsx`, `OcrVietnamesePage.tsx`)**:
  - Nâng cấp `VietnameseOcrPipeline` xuất định dạng **Searchable PDF (`.pdf`)** 2 lớp giữ nguyên ảnh scan và nhúng lớp văn bản Unicode ẩn (`render_mode=3`, tọa độ Tesseract TSV / fallback).
  - Mở REST `POST /api/pdf/verify-sign` & tab **Kiểm chứng chữ ký số** trên Web Studio hiển thị trạng thái `/Type /Sig`, ByteRange & SHA-256.
  - Bổ sung `split_pdf_by_size` (tách theo giới hạn MB cho cổng thuế/ngân hàng), `split_pdf_by_bookmarks` (tách theo mục lục chương), và `stamp_business_badge_pdf` (đóng mộc vector viền đôi tiếng Việt động ngày tháng: `ĐÃ THANH TOÁN`, `SAO Y BẢN CHÍNH`, `ĐÃ KIỂM TRA`, `ĐÃ PHÊ DUYỆT`, `TÀI LIỆU MẬT`, `HỎA TỐC / KHẨN`).
- **Gói 4 — PowerPoint Hậu Kỳ & Ma Trận Chuyển Đổi Mở Rộng (`core/pptx/toolkit.py`, `core/converter/html_data.py`, `core/converter/engine.py`, `server/routes/visual_routes.py`, `PresentationStudioPage.tsx`, `UniversalConverterPage.tsx`)**:
  - Xây dựng `core/pptx/toolkit.py`: `inspect_pptx_tokens`, `patch_pptx_template` (hỗ trợ `:vn_words`, `:vnd`, `{{IMAGE:key}}`), `batch_mail_merge_pptx`, `compress_pptx_images`, `merge_pptx_files`, `split_pptx_slides`, `extract_pptx_notes_and_text` (ra MD/DOCX) kèm 7 REST endpoints và 2 tab mới trên `PresentationStudioPage.tsx`.
  - Xây dựng `core/converter/html_data.py` & mở rộng `convert_universal` thêm các chiều: `PPTX -> PDF/MD/DOCX`, `HTML -> MD/DOCX/PDF`, và `CSV/JSON <-> XLSX` (UTF-8-SIG, `@` `ERR_XLSX_007`, AST fallback `ERR_XLSX_015`).
- **Gói 5 — Clean Before Send, Pipeline Batch & Local Template Library (`core/security/clean_before_send.py`, `core/templates_store.py`, `server/routes/template_routes.py`, `core/pipeline/engine.py`, `TemplateLibraryPage.tsx`, `QaSecurityPage.tsx`, `WorkflowPipelinePage.tsx`)**:
  - Nút tổng hợp 1-Click `clean_before_send` (`/api/security/clean-before-send`) chốt sạch theo định dạng DOCX/XLSX/PDF/PPTX trước khi gửi đối tác.
  - Nâng cấp `WorkflowPipeline` thêm 5 action (`docx_clean_revisions`, `clean_before_send`, `xlsx_unmerge_fill`, `pptx_compress`, `pdf_dynamic_stamp`), hỗ trợ **Pipeline Batch ZIP** (`/api/pipeline/run-batch` & SSE `pipeline-batch`).
  - Xây dựng **Thư viện Mẫu cá nhân thuần Local (`TemplateLibraryStore` + `template_routes.py` + `TemplateLibraryPage.tsx`)** lưu metadata vào bảng SQLite `office_templates` và tệp mẫu trong `.web_templates/` với 1-click **"Dùng ngay"**.
- **CLI, 60 MCP Tools & Kiểm Thử Tự Động**:
  - Mở rộng `cli/office_power_commands.py` (13 subcommands mới) và đăng ký **12 MCP tools mới** trong `server/mcp_server.py` (nâng tổng từ **44 ➔ 60 MCP Tools**).
  - Bổ sung 5 bộ kiểm thử `tests/test_v51_*.py` (+21 tests), nâng tổng quy mô lên **461 Pytest Tests (`459 passed, 2 skipped`, 0 failures)** + 4 Playwright E2E Browser Tests.

### Phiên Bản 5.0.0 (Enterprise Pure Office Studio — Excel Power Suite, Word Mastery NĐ30, PDF Pro 17 Tools, AST Calc, Vector Print & RAG Copilot)

- **Chuẩn Hóa Typography, Khóa Phông OpenXML 4 Kênh, Khổ A4 & Chất Lượng Kết Xuất Đa Định Dạng (Core Layout & Font Overhaul)**:
  - **OpenXML 4-Channel Font Binding & Theme Lock Removal (`core/docx/design_system.py`, `lists.py`, `math.py`)**: Bổ sung `set_element_rfonts`, `apply_run_font`, `resolve_document_font`, `set_cell_properties_clean`, `configure_document_page_setup`, và `apply_document_typography` khóa đồng thời `w:ascii`, `w:hAnsi`, `w:eastAsia`, `w:cs` trên `<w:docDefaults>`, Styles (`Normal`, `Heading 1..6`, `List Paragraph`), bảng/hộp thoại, header/footer (`PAGE`/`NUMPAGES`), và định nghĩa `numbering.xml`; xóa thuộc tính `*Theme`/`themeColor` gây rơi phông tiếng Việt; tuân thủ thứ tự phần tử `<w:tcPr>`/`<w:pPr>` ECMA-376 và bảo toàn inline code/symbol (`Consolas`, `Courier New`, `Segoe UI Symbol`).
  - **Thống Nhất Chuẩn Mặc Định A4 (`210 x 297 mm`) & `Calibri` (`modern_tech`) (`core/docx/design_system.py`, `presets.py`, `writer.py`, `diff_engine.py`, `toolkit.py`, `advanced_engine.py`, `server/mcp_server.py`)**: Chuẩn hóa `modern_tech` sang `Calibri` (tương thích `Carlito` trên LibreOffice), giữ `Times New Roman` cho `executive_classic`/`nghidinh30`; bổ sung `insert_paragraph_at_anchor` & `insert_table_at_anchor` kế thừa phông tài liệu và bảng Modern Clean (thay XML thủ công trong MCP Server); cập nhật `polish_docx_document` đồng bộ toàn bộ văn bản thường nhưng giữ nguyên code/symbol và đặt số trang NĐ30 ở giữa trên (`top_center`); khóa tỷ lệ cả chiều rộng lẫn chiều cao ảnh dọc trong `_embed_image_element`.
  - **Markdown, OCR, Excel-to-Brief & PPTX Typography (`core/converter/markdown.py`, `ocr_pipeline.py`, `core/xlsx/reporting.py`, `core/pptx/writer.py`)**: Khử mặc định US Letter và tiêu đề đỏ `#C00000` trong `decoupled_to_docx`, đọc trọn vẹn cấu hình `.style.yaml`, bảo toàn inline code `Consolas` trong ô bảng Markdown, nâng cấp HTML/CSS Print-to-PDF với `.callout` & URI an toàn, nâng cấp OCR `.docx` sang chuẩn A4 `nghidinh30` tách trang sạch, nâng cấp `excel_to_brief` sang bảng A4 Design System và fallback bảng vector có bọc dòng trên PDF, và auto-scale tiêu đề dài trên Slide PPTX.
  - **PDF Unicode Watermark/Bates Rotation & Margin-Aware Print Scaling (`core/converter/pdf_toolkit.py`, `core/printing/print_optimizer.py`)**: Sửa lỗi `stamp_watermark_pdf` không xoay góc (áp dụng ma trận `morph=(center, Matrix(angle))` kèm auto-fit), sửa lỗi `normalize_and_number_pdf` hardcode `helv` mất dấu tiếng Việt, bổ sung `_insert_textbox_autofit` chống tràn chữ ký PDF, và cập nhật `PrintOptimizer._apply_page_scaling` giữ nguyên tỷ lệ 100% khi trang đã khớp khổ giấy và nội dung nằm an toàn trong vùng lề.
  - **UI Inline Preview, Web Studio Controls, Desktop HiDPI & API Sync (`src/`, `ui/desktop_app.py`, `core/docx/reader.py`, `core/docx/presets.py`, `server/`)**: Nâng cấp `core/docx/reader.py` trích xuất `default_font`, `default_size_pt`, `<w:rFonts>` đa tầng và header/footer dạng bảng; nâng cấp `InlinePreviewPane.tsx` & `src/styles/index.css` hiển thị đúng font gốc tài liệu (`Calibri`/`Times New Roman`), giữ inline `Consolas` cả trong bảng và hiển thị lề/khổ giấy/header-footer thật; hoàn thiện đầy đủ preset (`modern_tech`, `corporate_report`, `executive_classic`, `nd30`, `academic_thesis`) và nối tùy chọn `normalize_existing_runs`, `theme`, `page_size`, góc xoay/opacity watermark PDF từ Web UI xuống `core/`; bật Windows HiDPI awareness, lưới 3 cột Tab Enterprise và phân tích đường dẫn kéo-thả có dấu cách (`splitlist`) cho `ui/desktop_app.py`.

- **Hoàn Tất Lộ Trình Nâng Cấp Kiến Trúc Enterprise Pure Office Studio v5.0.0 (5 Giai Đoạn & 3 Trụ Cột Tin Học Văn Phòng)**:
  - **Phase 1 — Lõi Công Thức AST Ngoại Tuyến & Cô Lập Tiến Trình (`core/xlsx/formula_evaluator.py`, `core/converter/com_watchdog.py`, `server/routes/`)**: Động cơ `ASTFormulaEvaluator` tính toán 30+ hàm Excel thuần Python và tiêm trực tiếp giá trị vào thẻ `<v>...</v>` OpenXML (`populate_cached_values`); `ComProcessWatchdog` cô lập luồng Win32 COM với timeout 20s; `Router` Singleton phân rã định tuyến máy chủ.
  - **Phase 2 — Chế Bản In Vector Công Nghiệp & Hàng Đợi Bền Bỉ (`core/printing/print_optimizer.py`, `core/printing/printer_manager.py`, `server/job_queue.py`)**: Chuyển đổi thang xám Vector nguyên bản (`/DeviceGray`) bảo toàn font chữ vô cực; bù trượt lề gáy sách Booklet Creep Shingling ($\Delta x = k \times \text{thickness\_pt}$); kiểm tra năng lực khay nạp giấy **Chốt chặn G2 (`DeviceCapabilities DC_BINS`)** trước khi cấu hình `DEVMODE`; hàng đợi `PersistentJobQueue` trên SQLite với **Chốt chặn G1 (`PRAGMA journal_mode = WAL; PRAGMA busy_timeout = 5000;`)** và bộ quét khôi phục sự cố `recover_stale_jobs`.
  - **Phase 3 — Trình Xem Tài Liệu Nhúng & Ánh Xạ Trường Trực Quan (`src/components/preview/InlinePreviewPane.tsx`, `src/features/word/MailMergePage.tsx`, `server/routes/doc_routes.py`)**: Xem trước trực tiếp PDF, DOCX (AST Paper Page) và XLSX (Multi-Sheet Grid kèm thanh công thức `fx`) bọc trong **Chốt chặn G3 (Shimmer Skeleton UX)**; giao diện nối trường 2 cột tương tác kèm thuật toán Auto-Match 3 tầng cho Mail Merge.
  - **Phase 4 — Universal FTS5 RAG & Local-First AI Copilot (`core/copilot/universal_rag.py`, `core/copilot/copilot_provider.py`, `server/routes/copilot_routes.py`, `src/components/modals/CopilotSidebar.tsx`)**: Lập chỉ mục và tìm kiếm ngữ nghĩa đa định dạng (PDF, DOCX, XLSX, CSV, JSON, MD) qua SQLite FTS5 (`unicode61 remove_diacritics 2`); điều phối AI Copilot khóa mặc định thuần Local (`LocalOllamaProvider` tại `localhost:11434` và Deterministic Offline RAG, chặn Cloud Gemini trừ khi đặt `ANTIGRAVITY_ALLOW_CLOUD_AI=1`) kèm sinh Thẻ Hành Động (`CopilotActionCard`).
  - **Phase 5 — Pure Office Pivot & 3 Trụ Cột Tinh Hoa Tin Học Văn Phòng (`core/xlsx/power_tools.py`, `core/xlsx/tracker.py`, `core/docx/toolkit.py`, `server/routes/xlsx_routes.py`, `server/routes/docx_routes.py`, `cli/office_power_commands.py`)**:
    - Loại bỏ 100% các phân hệ không thuộc Tin học Văn phòng (Business Analysis, Pháp lý Lao động và UI Wireframe Studio) để tinh gọn dung lượng và tập trung 100% hiệu năng cho Word, Excel, PowerPoint, PDF và In ấn.
    - **Trụ Cột 1 — Excel Power Suite & Work Tracker**: Phát triển `core/xlsx/power_tools.py` (Data Cleaner chuẩn hóa khoảng trắng/ngày VN/SĐT-CCCD `@`/khử dòng trùng, Column Splitter tách họ tên 3 phần `[Họ, Tên đệm, Tên]` & Column Merger, Auto Pivot Summary Sheet dùng công thức sống `=SUMIFS/=COUNTIFS/=AVERAGEIFS` + Native BarChart, No-Code XLOOKUP Join ghép cột đa sheet/đa file, Workbook Splitter tách file theo cột duy nhất, Visual Spreadsheet Diff tô màu Amber/Emerald/Rose); nâng cấp `core/xlsx/formula_playbook.py` lên **57 hàm tinh hoa**; triển khai `core/xlsx/tracker.py` (`OfficeWorkTracker` tương thích hoàn toàn cấu trúc Excel theo dõi công việc `FSD_Mockup_Log`, `Module_Overview`, `14-11`); đăng ký 60 MCP Tools mới (`xlsx_power_clean`..`xlsx_diff_visual`) và REST router `server/routes/xlsx_routes.py`.
    - **Trụ Cột 2 — Word Mastery & Văn Thư Hành Chính VN (Nghị Định 30/2020/NĐ-CP)**: Bổ sung động cơ đọc số thành chữ tiếng Việt chuẩn hành chính `number_to_vietnamese_words` (`"một triệu năm trăm nghìn đồng"`) cùng 7 bộ lọc định dạng token (`:vn_words`, `:words_plain`, `:date_vn`, `:vnd`, `:upper`, `:lower`, `:title`) vào `core/docx/design_system.py` & `core/docx/mail_merge.py` (hỗ trợ cả bảng biểu trong Header/Footer); xây dựng `core/docx/toolkit.py` (`polish_docx_document` áp dụng chuẩn NĐ30/Executive/Academic + sửa OpenXML bảng/ảnh, `merge_docx_files` gộp file giữ nguyên numbering/styles, `split_docx_by_heading` tách chương theo Heading H1/H2/H3, `apply_docx_watermark_and_hf` đóng dấu chìm VML Watermark và đánh số trang `Page X / Y`); bổ sung động cơ lõi **Văn phong / Hành văn (`core/writing_style.py`)** hỗ trợ 5 ngữ vực (`hanh_chinh`, `hoc_thuat`, `doanh_nghiep`, `phap_ly`, `ky_thuat`), phân tích định lượng câu/lặp từ/khẩu ngữ/mơ hồ (`analyze_writing_style`), chuẩn hóa ngoại tuyến bảo toàn `{{TOKEN}}`/code/quote (`refine_writing_style`), bộ khuôn mẫu câu chuẩn (`get_phrase_templates`), biên tập Hybrid AI có fallback (`rewrite_with_style`), và áp dụng run-safe trên `.docx` (`apply_writing_style_to_docx`); đăng ký 60 MCP Tools (`docx_polish`..`docx_watermark_hf`, `doc_writing_style`), CLI `docx-style` và REST router `server/routes/docx_routes.py`.
    - **Trụ Cột 3 — PDF Pro 18-Nghiệp Vụ Studio Completion**: Mở khóa đầy đủ 17+1 công cụ PDF (Ký vẽ tay Canvas, Sắp xếp trang trực quan 120 DPI kèm chèn trang trắng, Giáp lai mộc đỏ, Che PII vĩnh viễn, AcroForms, PKCS#7/PAdES & PDF/A-2b) ngay trên React Web Studio và tự động đóng gói tệp `.zip` đa trang trong `/api/pdf/tools` khi chạy tác vụ `split`.
  - **Phase 6 — Tái Kiến Trúc Frontend React 18 + TypeScript, Modular Hóa Server & Đồng Bộ Toàn Diện Core–UI (`src/`, `server/`, `e2e/`)**:
    - Viết lại 100% Web Studio từ Vanilla JS/HTML sang **React 18 + TypeScript + Tailwind CSS v3 + `lucide-react` + Vite 6** (Light-First Enterprise Office + Dark Mode, Collapsible Sidebar, Home Launcher, `Ctrl+K` Command Palette, 2-Column `SplitWorkspace`, `SessionFileTray` tái sử dụng file đầu ra liền mạch, `InlinePreviewPane`, và tách gọn tùy chọn nâng cao).
    - **Loại bỏ hoàn toàn hạ tầng Render Cloud & Docker** (`render.yaml`, `Dockerfile`, `docker-compose.yml`, `.dockerignore`, rule Render) cùng các stub cục bộ dư thừa (`core.yearbook`, `office_events`); hard-bind server thuần loopback **`127.0.0.1:8000`**, tường lửa CORS chặn external origin, khóa AI Copilot REST sang Local/Offline RAG mặc định, và bổ sung nút **Xóa sạch dấu vết phiên (`POST /api/session/purge`)**.
    - **Modular Hóa Server (`server/routes/`) & Nối Hàng Đợi Bền Bỉ `PersistentJobQueue` WAL**: Tách toàn bộ handler khỏi `server/app.py` (từ 6.121 dòng xuống ~2.100 dòng) sang 4 router mới (`convert_routes.py`, `pdf_routes.py`, `visual_routes.py`, `qa_routes.py`), bổ sung `Router.delete()` và nối `server.job_queue.PersistentJobQueue` dùng chung `.web_outputs/studio_history.db` với `recover_stale_jobs()` khi khởi động; khắc phục deadlock `_ModuleLock` ở `copilot_routes.py`, race `_RAG_SCHEMA_LOCK` ở `universal_rag.py`, Smetana fallback khi thiếu Graphviz cho PlantUML, `keep_next` trên ảnh chèn vào DOCX (`writer.py`), giải phóng COM trước `CoUninitialize()` (`markdown.py`) và bổ sung `markdown_to_html` vào `core/converter/engine.py`.
    - **Khôi Phục Đầy Đủ Web Studio Pages & Nâng Cấp Viewers / Kiểm Thử Playwright E2E**: Bổ sung **`WorkflowPipelinePage.tsx`** (`/api/pipeline/run`), **`MathStudioPage.tsx`** (`/api/math/parse`, `/api/math/export`), **`CanvasDiagramEditor.tsx`** (kéo-thả SVG 2 chiều + upload file + chèn trực tiếp `/api/diagrams/inject`), Atomic Excel UI (`/api/xlsx/set-cell`, `/api/xlsx/insert-rows` ở `ExcelTemplatePage.tsx`), Batch Conversion `.zip` (`/api/batch/convert`), A3 + Booklet Creep ở `PrintStudioModal.tsx`, Phrase Templates + AI Rewrite ở `WordPolishPage.tsx`, SSE progress bar (`runAsyncJob`), quản lý kho tài liệu FTS5 RAG (`GET/DELETE /api/copilot/documents`), nâng cấp `InlinePreviewPane.tsx` (ảnh DOCX `data_uri`, phân trang XLSX & `merged_cells`, Markdown rich/raw, HTML sandbox, PPTX slide preview) và thiết lập bộ kiểm thử **Playwright E2E (`e2e/studio.spec.ts`)** chạy trực tiếp trên Microsoft Edge.
    - **Quy Mô Hệ Sinh Thái Hiện Tại**: **60 MCP Tools** (`server/mcp_server.py`), **6 Pure Office Agent Skills** (`.agents/skills/`), **10 Modular Route Modules** (`server/routes/`), và **React 18 TypeScript Office Studio** (`src/`).
  - **Mở Rộng Terminal CLI & MCP 43-Tool Catalog**: Cung cấp đầy đủ lệnh `xlsx-eval`, `xlsx-power-clean`, `xlsx-split-cols`, `xlsx-pivot`, `xlsx-xlookup`, `xlsx-split-sheet`, `xlsx-diff`, `docx-polish`, `docx-merge`, `docx-split`, `docx-watermark`, `tracker-sync`, `rag-index`, `rag-search`, `copilot-chat`, `print-status`, `print-doc` qua `ai_tools_cli.py`.
  - **Nâng Cấp Chuyên Sâu Toàn Diện Universal Document Hub (Gói 1 & Gói 2 — v5.0.0)**:
    1. **Điền Form Tự Động PDF AcroForms (`core/converter/pdf_toolkit.py`)**: Hàm `inspect_pdf_form_fields` quét trích xuất toàn bộ trường biểu mẫu; `fill_pdf_form_fields` điền dữ liệu tự động với cờ Flatten an toàn; CLI `pdf-tools {inspect-form, fill-form}`; REST API `/api/pdf/inspect-form`, `/api/pdf/fill-form`; Web Studio UI AcroForms Pane.
    2. **Lặp Dòng Bảng Danh Sách Động Mail Merge (`core/docx/mail_merge.py`)**: Động cơ `_process_nested_table_blocks` hỗ trợ `{{#TABLE:Items}}...{{/TABLE}}` và `{{#ROWS:...}}`, nhân bản hàng bảng OpenXML theo mảng dữ liệu con (hóa đơn, phiếu thu) bảo toàn định dạng 100%.
    3. **Vá Dữ Liệu Hình Ảnh & Xuống Dòng An Toàn (`core/docx/writer.py`)**: `patch_docx_template` tự động chuyển đổi ký tự `\n` thành `<w:br/>` OpenXML và hỗ trợ placeholder ảnh `{{IMAGE:key}}` chèn ảnh inline (`add_picture`) bảo toàn lề trang và ô bảng.
    4. **Chốt Chặn Điều Hướng OCR Thông Minh (`server/app.py`, `src/features/convert/UniversalConverterPage.tsx`)**: Tự động phát hiện PDF scan thuần ảnh khi người dùng chọn tài liệu trong Universal Converter và hiển thị banner 1-click chuyển hướng sang Vietnamese OCR.
    5. **Kích Hoạt Trực Tiếp Tùy Chọn Đích PowerPoint (`index.html`, `src/features/convert/UniversalConverterPage.tsx`)**: Bổ sung thẻ chọn `.pptx` ngay trong ma trận chuyển đổi Web Studio.
    6. **Bộ Test Suite & Kiểm Chứng Thực Tế**: Cập nhật sau đợt nâng cấp Pure Office Pivot, P0–P2 Hardening & Writing Style Engine (`core/writing_style.py`): **425 tests** (`423 passed, 2 skipped` khi thiếu tệp PDF mẫu ngoài tùy chọn).
  - **Khắc Phục Lỗi Hồi Quy Word -> PDF & Chuẩn Hóa Xuất Bản (Hotfix v5.0.1)**:
    1. **Khử Rò Rỉ Math Tokenizer (`core/docx/math.py`, `core/converter/markdown.py`)**: Thêm cờ `enable_math: bool = True`, chỉ kích hoạt khi phát hiện định giới LaTeX hợp lệ; nâng cấp `is_valid_math_expression` chặn ký tự %, gán code Python, tiếng Việt có dấu.
    2. **Chuẩn Hóa Khung Callout (`core/docx/design_system.py`)**: Loại bỏ glyph Unicode U+2139 (`ℹ`) gây lỗi font biến thành số "1" đầu dòng trong PDF, chuyển sang định dạng text chuẩn hóa `[GHI CHÚ / TRÍCH DẪN]`.
    3. **Xuất Bản Native PDF & COM Watchdog (`core/converter/engine.py`, `server/app.py`)**: Bọc tác vụ xuất PDF qua `ComProcessWatchdog` 30s timeout và LibreOffice headless fallback.
  - **Nâng Cấp Chuẩn Mực Trạm In Ấn Doanh Nghiệp (Enterprise Printing Studio Upgrade)**:
    1. **Chọn Dải Trang In Linh Hoạt (Page Range Selection — `core/printing/print_optimizer.py`)**: Bổ sung hàm tiện ích `parse_page_ranges` hỗ trợ phân tích dải trang dạng `1-5, 8, 11-20`, tự động chuyển đổi 1-based index sang 0-based index cho PyMuPDF `doc.select()`, kiểm soát biên và loại bỏ trang trùng lặp.
    2. **Cấu Hình In 2 Mặt Tiêu Chuẩn (Standard Duplex Mode — `core/printing/printer_manager.py`)**: Mở rộng cấu hình `DEVMODE` hỗ trợ 3 chế độ độc lập: In 1 mặt (`simplex`), In 2 mặt lật cạnh dài (`vertical` / Duplex Long Edge cho A4 dọc), và In 2 mặt lật cạnh ngắn (`horizontal` / Duplex Short Edge cho tài liệu ngang) với chốt chặn Guard G2.
    3. **Khổ Giấy & Khóa Tỷ Lệ (Page Size & Scaling — `core/printing/print_optimizer.py`)**: Hỗ trợ chọn khổ giấy đích (`A4`, `Letter`, `A3`) và chế độ căn lề `fit` (Fit to Printable Area giữ lề an toàn chống nuốt viền bảng biểu `ERR_PRINT_001`) hoặc `actual` (Actual Size 100% giữ nguyên kích thước gốc).
    4. **Theo Dõi Hàng Đợi & Cảnh Báo Phần Cứng (Spooler Job Tracker — `core/printing/printer_manager.py`)**: Thêm phương thức `get_printer_status` giao tiếp trực tiếp Windows Spooler API (`win32print`), phát hiện tức thì sự cố hết giấy (`JOB_STATUS_PAPEROUT`), kẹt giấy (`PRINTER_STATUS_PAPER_JAM`), máy in offline, số lượng tác vụ đang chờ; trả về định danh luồng in Job ID `#JOB-...`.
    5. **Tái Cấu Trúc UI Modal 2 Khối (`src/components/modals/PrintStudioModal.tsx`)**: Phân tách modal thành 2 khối chuyên nghiệp `[ THIẾT LẬP CƠ BẢN ]` và `[ TÙY CHỌN TỐI ƯU & NÂNG CAO ]`, badge trạng thái máy in theo thời gian thực và thẻ thông báo tiến trình in đa bước.
    6. **Cập Nhật Toàn Diện CLI, REST API & MCP**: Bổ sung CLI `print-status`, mở rộng cờ cho `print-doc`, thêm REST endpoint `GET /api/print/status`, mở rộng `POST /api/print/job`, và bổ sung MCP tool `doc_printer_status`.
  - **Củng Cố Chiều Sâu Core Build & Tin Học Văn Phòng (P0–P2 Hardening — v5.0.0)**:
    1. **P0 — Độ Tin Cậy AST Cache, Action Card, Mail Merge & PKCS#7**: Sửa ghi tạm khác ổ đĩa trong `ASTFormulaEvaluator.populate_cached_values` (`dir=dest_dir`), bổ sung `_visiting` chống tham chiếu vòng `#REF!` và toán tử một ngôi `+`/`-`, nối cache `<v>` tự động vào `power_tools.py`/`reporting.py`/`formula_playbook.py`; đồng bộ payload Action Card Copilot với tab/endpoint Web Studio; sửa dọn tệp tạm & chứng thư số trong `crypto_sign_pdf` và nhánh `.pptx` trong `UniversalPdfRenderer`.
    2. **P1 — Packaging, Excel COM/`.xls`, PID COM Watchdog, Local DEVMODE & Desktop Quick Actions**: Nâng cấp `pyproject.toml` (`numpy>=1.26.0`, extras `security`/`legacy-xls`/`full`, `include-package-data = true`) và `core/env_doctor.py` (`word/excel/powerpoint_com_available`, gói tùy chọn); bổ sung Excel COM `ExportAsFixedFormat` và chuyển `.xls -> .xlsx` 3 tầng (`Excel COM` → `LibreOffice` → `xlrd`) trong `pdf_renderer.py`, `engine.py`, `core/xlsx/reader.py`; cô lập COM qua `DispatchEx` và lọc `-embedding`/`/automation` theo PID (`taskkill /F /PID`) trong `com_watchdog.py`; dựng `DEVMODE` cục bộ từng lệnh in qua `DocumentProperties` + `win32gui.CreateDC("WINSPOOL", ...)` + 600 DPI `fitz.csGRAY` GDI trong `printer_manager.py`; nâng cấp `ui/desktop_app.py` hỗ trợ `.xlsx`/`.xls`, sửa dispatch tab `Enterprise` và thêm nút nhanh Word NĐ30 Polish, Excel AST `<v>`, Quick Print.
    3. **P2 — AST 57+ Công Thức, Streaming XLSX, DOCX Merge Numbering, PDF/A ICC & OCR Fallback**: Mở rộng `ASTFormulaEvaluator` phủ 78/78 tên hàm thuộc toàn bộ 57 mục `FORMULA_CATALOG` (gồm `LET`/`LAMBDA`, `OFFSET`/`INDIRECT`, hàm dấu chấm `RANK.EQ`/`PERCENTILE.INC`/`NETWORKDAYS.INTL`/`WORKDAY.INTL`, nối chuỗi `&`, broadcast mảng, tra cứu gần đúng `XLOOKUP`/`VLOOKUP`/`HLOOKUP`/`XMATCH`, tài chính `PMT`/`FV`/`PV`/`NPV`/`IRR`/`XIRR`); nối `core/xlsx/streaming.py` vào `reader.py` và `power_tools.py` kèm dọn thư mục tạm ZIP; nâng cấp `merge_docx_files` hợp nhất `numbering.xml`/`styles.xml` và bảo toàn header/footer theo section + dọn tạm `split_docx_by_heading`; nhúng stream ICC sRGB thực `/DestOutputProfile` và kiểm kê font trong `convert_to_pdfa`; bổ sung `run_ocr_with_fallback` (Tesseract → RapidOCR → Windows WinRT `OcrEngine` → PDF text-layer) cho `VietnameseOcrPipeline`.

### Phiên Bản 4.6.0 (Enterprise Omni-Pipeline, Deep CDR Security & System Maintenance Suite)

- **Hệ Thống Bảo Trì Định Kỳ 7 Trụ Cột & Đường Ống Tự Động Hóa Tài Liệu Doanh Nghiệp**:
  - **Bộ Công Cụ Bảo Trì Hệ Thống Định Kỳ (`core/system_maintenance.py`, `cli/maintenance_commands.py`)**:
    - Hiện thực hóa lớp `SystemMaintenanceEngine` và dataclass `MaintenanceReport` (100% Python Standard Library, Zero External Dependencies).
    - Trụ cột 1: Dọn dẹp tệp khóa zombie `~$*.docx`, `~$*.xlsx`, `.~lock.*#` (Invariant `ERR_CONV_004`) và file tạm `step_*_temp.*`, `scoped_dir*`.
    - Trụ cột 2: Cơ chế Process Reaper kết liễu an toàn các tiến trình nền mồ côi (`soffice.bin` không GUI, headless `chrome`/`msedge` chạy profile tạm Antigravity, `node.exe` treo) và giải phóng bộ nhớ ngầm `gc.collect()`. Tuyệt đối không can thiệp trình duyệt cá nhân của người dùng.
    - Trụ cột 3: Thu gọn và tối ưu hóa CSDL SQLite động (`studio_history.db`, `.universal_rag_fts.db`) bằng `PRAGMA quick_check;`, `PRAGMA wal_checkpoint(TRUNCATE);`, `VACUUM;`, `PRAGMA optimize;` và FTS5 optimize.
    - Trụ cột 4: Dọn sạch bytecode rác `__pycache__`, `*.pyc`, `*.pyo`, và `.pytest_cache`.
    - Trụ cột 5: Quản lý vòng đời log files (>10MB) và dọn dẹp các tệp kết quả xuất bản cũ trong `.web_outputs/` theo ngày (`--prune-outputs --days 7`).
    - Trụ cột 6: Chẩn đoán Windows 11 Desktop Window Manager (DWM) Multiplane Overlay (MPO) qua `winreg` để triệt tiêu hiện tượng micro-stutter/khựng chuột trên GPU AMD/NVIDIA, tích hợp phân quyền UAC an toàn.
    - Trụ cột 7: Báo cáo tài nguyên hệ thống (RAM, Disk Capacity) và hỗ trợ chế độ xem trước an toàn `--dry-run`.
    - Đăng ký subcommand CLI `python ai_tools_cli.py system-maintenance`, công cụ MCP `system_maintenance`, và REST API endpoints (`POST /api/system/maintenance`, `GET /api/system/vitals`).
- **Phân Hệ 1 — Chữ Ký Số Mật Mã PKCS#7 / PAdES & Lưu Trữ Dài Hạn PDF/A-2b (`core/converter/pdf_toolkit.py`)**:
  - `crypto_sign_pdf` & `verify_pdf_crypto_signature`: Nhúng từ điển chữ ký mật mã chuẩn ISO `/Type /Sig` (`/Filter /Adobe.PPKLite`, `/SubFilter /ETSI.CAdES.detached` hoặc `/adbe.pkcs7.detached`), băm toàn vẹn SHA-256 của tệp PDF, hỗ trợ chứng thư số `.pfx`/`.p12` qua `cryptography` hoặc con dấu xác thực nội bộ kèm khung chữ ký số trực quan trên trang đích.
  - `convert_to_pdfa`: Chuẩn hóa tài liệu PDF sang định dạng lưu trữ dài hạn quốc tế **ISO 19005-2 (PDF/A-2b / PDF/A-1b)**, tự động gỡ bỏ các thẻ động bị cấm (`/JavaScript`, `/JS`, `/Launch`, `/EmbeddedFiles`), nhúng gói siêu dữ liệu XMP RDF (`pdfaid:part=2`, `pdfaid:conformance=B`) và cấu hình không gian màu chuẩn sRGB IEC61966-2.1 vào `/OutputIntents`.
- **Phân Hệ 2 — Động Cơ Báo Cáo Bảng Tính 2 Chiều (`core/xlsx/reporting.py`) & Chốt Chặn `ERR_XLSX_015`**:
  - `excel_to_brief`: Tự động kết xuất bảng tính Excel (`.xlsx`) thành báo cáo tóm tắt điều hành sang **Word (`.docx`)**, **Markdown (`.md`)**, và **PDF (`.pdf`)** với bảng tổng hợp chỉ số KPI (`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`) và tuân thủ 100% bất biến bảng biểu OpenXML (`<w:cantSplit/>`, `<w:tblHeader/>`, `<w:vAlign w:val="center"/>`).
  - **Edge Case Guard #3 (`ERR_XLSX_015` — Un-cached Formula Fallback)**: Mở song song hai phiên bản Workbook (`data_only=True` và `data_only=False`); khi tệp Excel vừa được sinh tự động bằng `openpyxl` chưa có giá trị cache (`None`), bộ giải công thức nội bộ `_evaluate_basic_excel_formula` tự động tính toán chính xác `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MIN`, `MAX` và biểu thức số học ô (`=B2-C2`, `=B2*C2`) để bảng báo cáo Word/PDF không bao giờ bị trống ô tổng cộng.
  - `consolidate_workbooks`: Hợp nhất hàng loạt tệp Excel chi nhánh theo 2 chế độ `append_rows` (gộp dòng kèm cột truy vết nguồn `Source_Workbook`, bảo vệ số 0 đầu `@` và dòng công thức tổng động) và `merge_sheets` (tổng hợp đa sheet kèm trang điều hướng `Index_Dashboard`).
- **Phân Hệ 3 — Deep CDR (Content Disarm & Reconstruction) & Smart Vietnamese PII Redactor (`core/security/sanitizer.py`)**:
  - **Edge Case Guard #1 (`ERR_SEC_006` — Macro-Enabled Content-Type Promotion & Rels Cleaning)**: Khi bóc gỡ `vbaProject.bin`, `vbaData.xml`, `/macrosheets/` hoặc gói nhị phân thực thi PE (`MZ`) `oleObject*.bin` khỏi tệp `.docm`/`.xlsm`/`.pptm`, `DocumentSanitizer` tự động xóa thẻ `<Override>` tương ứng trong `[Content_Types].xml`, dọn sạch các thẻ `<Relationship>` mồ côi trong `*.rels`, và tự động nâng cấp `ContentType` chính từ `macroEnabled.main+xml` về chuẩn OpenXML (`wordprocessingml.document.main+xml`, `spreadsheetml.sheet.main+xml`, `presentationml.presentation.main+xml`), ngăn chặn triệt để lỗi cảnh báo hỏng cấu trúc khi mở trên Microsoft Word/Excel.
  - **Edge Case Guard #2 (`ERR_SEC_007` — Precision Vietnamese PII Redactor with Financial Guard)**: Hàm `redact_pii_text` và chế độ `--redact-pii` kiểm soát chặt chẽ chống nhận diện nhầm số tiền lớn trong Báo cáo tài chính (BCTC):
    - *CCCD 12 số*: Bắt buộc khớp mã tỉnh hợp lệ (`001`–`096`) và mã thế kỷ/giới tính ở chữ số thứ 4 (`0`–`3`), đồng thời loại trừ các số đi kèm đơn vị tiền tệ/tỷ lệ (`VND`, `VNĐ`, `USD`, `EUR`, `đ`, `đồng`, `%`).
    - *Số điện thoại VN*: Khớp đúng đầu số nhà mạng di động Việt Nam (`+84`/`03x`, `05x`, `07x`, `08x`, `09x`) và không đứng trước đơn vị tiền tệ.
    - *Số tài khoản ngân hàng (STK)*: Bắt buộc có từ khóa ngữ cảnh neo phía trước (**Contextual Anchoring**: `STK`, `Số tài khoản`, `Tài khoản số`, `Account No`, `Acc No`, `A/C`) mới thực hiện che mờ, bảo vệ 100% các dãy số tiền 10–15 chữ số (`150000000000 VND`) và mã chứng từ nội bộ.
- **Phân Hệ 4 — Đường Ống Công Việc Khai Báo Đa Bước & Xử Lý Hàng Loạt (`core/pipeline/engine.py`)**:
  - `WorkflowPipeline`, `run_pipeline`, và `run_bulk_directory_pipeline`: Cho phép định nghĩa chuỗi tác vụ liên hoàn bằng JSON/YAML (ví dụ: `sanitize` ➔ `docx_apply_preset` ➔ `convert` ➔ `pdf_crypto_sign` ➔ `pdf_to_pdfa`).
  - **Edge Case Guard #4 (`ERR_PIPE_001` — Worker Cap & Deterministic Temp Cleanup)**: Mặc định giới hạn luồng song song theo biến môi trường `max_workers = int(os.environ.get("MAX_JOB_WORKERS", 2))` để chống nghẽn RAM máy trạm, đồng thời thu hồi 100% các tệp trung gian `step_*_temp.*` bên trong khối `try...finally`.
- **Phân Hệ 5 — AST Code-to-Diagram Generator & Pure Draw.io Vector SVG Exporter (`core/diagrams/code_to_diagram.py`)**:
  - `scan_python_ast_to_spec`: Phân tích cây cú pháp trừu tượng Python (`ast`) để trích xuất tự động hệ thống Class, kế thừa, thuộc tính định kiểu và phương thức (`+`, `#`, `-`) sang PlantUML, Mermaid và Draw.io XML.
  - `scan_sql_or_prisma_to_erd_spec`: Phân tích câu lệnh SQL DDL (`CREATE TABLE`, `PRIMARY KEY`, `FOREIGN KEY REFERENCES`) và Prisma Schema sang sơ đồ thực thể liên kết (ERD).
  - `export_mxgraph_to_svg`: Kết xuất trực tiếp mô hình `<mxGraphModel>` sang định dạng ảnh vector `.svg` thuần Python không cần trình duyệt, bảo toàn lớp nền trắng chống đè chữ trên dây nối (`MX_INV_08`).
  - `generate_diagram_from_code`: Hỗ trợ tự động chèn sơ đồ kiến trúc vừa sinh vào cả tài liệu **Word (`.docx`)** lẫn **PowerPoint (`.pptx`)** qua tham số `inject_into`.
- **Phân Hệ 6 — Cầu Nối Giao Diện Desktop Native App Mode (`ui/webview_launcher.py`, `ui/desktop_app.py`, `main.py`)**:
  - **Edge Case Guard #5 (`ERR_UI_001` — Isolated `--user-data-dir` App Lifecycle)**: Hàm `build_app_mode_browser_command` và `launch_native_web_studio` truyền cờ `--user-data-dir=<temp_app_profile_dir>` cùng `--app=http://127.0.0.1:<port>` khi khởi chạy Microsoft Edge / Google Chrome. Cơ chế này tách biệt hoàn toàn tiến trình cửa sổ App khỏi trình duyệt đang chạy ngầm trên Windows, giúp `proc.wait()` giữ sống daemon server Python đúng đến khoảnh khắc người dùng bấm nút `X` đóng cửa sổ App, sau đó tự động tắt server và dọn sạch thư mục profile tạm trong khối `finally`.
  - Nâng cấp `ui/desktop_app.py` với nút bấm **🚀 Mở Full Web Studio (App Mode)** trên thanh Header và **Tab 4: 🛡️ Bảo Mật CDR, Excel-to-Brief & PDF/A**.
- **Mở Rộng Toàn Diện CLI, MCP Server (28 Tools) & REST API**:
  - Bổ sung 5 subcommands CLI mới (`xlsx-to-brief`, `xlsx-consolidate`, `run-pipeline`, `code-to-diagram`, `desktop-web`) và mở rộng `pdf-tools` (`crypto-sign`, `pdfa`), `doc-security` (`--deep-cdr`, `--redact-pii`).
  - Nâng tổng số công cụ MCP JSON-RPC 2.0 từ 23 lên **28 tools** (`pdf_crypto_sign_and_pdfa`, `xlsx_to_brief_report`, `xlsx_consolidate_workbooks`, `doc_run_pipeline`, `diagram_from_code`).
- **Tái Tổ Chức Cấu Trúc Mã Nguồn 5 Tầng, Modular Hóa Frontend & Gia Cố Bảo Mật Render Cloud (`server/app.py`, `src/modules/`, `tests/test_server_security.py`)**:
  - **Gia Cố Bảo Mật Web API Server & Render Cloud**: Hỗ trợ xác thực tùy chọn `API_KEY` / `OFFICE_API_KEY` (`_check_auth`), Smart CORS (`_send_cors_headers`), cô lập đường dẫn tệp chống Path Traversal / Arbitrary File Read (`resolve_file_path` & `_serve_file`), danh sách trắng tệp tĩnh chặn đọc mã nguồn `.py`/`.env`/`.git` (`_serve_static_file`), giới hạn dung lượng tải lên `MAX_UPLOAD_SIZE_MB=50` (HTTP 413), và phương thức `do_HEAD()` cho Render health probes (`tests/test_server_security.py`).
  - **Tinh Gọn Thư Mục Gốc & Chuẩn Hóa Imports**: Xóa 34 file `.py` facade nội bộ tại root, chỉ giữ lại 6 entrypoints chính thức (`main.py`, `ai_tools_cli.py`, `web_api_server.py`, `mcp_server.py`, `spec_diagram_engine.py`, `diagram_editor.py`) + `__init__.py`; cập nhật 46 files import trực tiếp từ `core.*`, `server.*`, `cli.*`, `ui.*`; quy hoạch các script báo cáo cá nhân vào `tools/deliverables/`.
  - **Modular Hóa Frontend (`src/main.js`)**: Tách `src/main.js` (từ 3.920 dòng xuống 295 dòng) thành các module chuyên biệt trong `src/modules/` (`presentation_studio.js`, `spreadsheet_studio.js`, `document_hub.js`, `diagram_studio.js`, `math_studio.js`, `formula_playbook.js`, `history_drawer.js`, `yearbook_studio.js`).
  - **Hệ Thống Kiểm Thử Tự Động (323 Tests, 100% Pass Rate)**: Toàn bộ 323 bài kiểm thử tự động vượt qua 100%.

### Phiên Bản 4.5.0 (Cloudflare Defensive Security Audit & Document Sanitizer Suite)

- **Tích Hợp Kép Chuẩn Cloudflare Security Audit Harness (Dual-Level Integration)**:
  - **Cấp Độ 1 (Agentic Skill & Rule Level - `.agents/`)**:
    - **Skill `.agents/skills/security-audit/`**: Triển khai đầy đủ quy trình 6 giai đoạn của Cloudflare (`RECONNAISSANCE.md`, `HUNTING.md`, `VALIDATION-AND-REPORTING.md`, `ATTACK-CLASSES.md`, `OFFICE-AND-DOCUMENT-PARSERS.md`).
    - **Mô hình Phản Biện Đối Nghịch (Adversarial Verifier Sub-Agent)**: Phân định kết quả kiểm tra nghiêm ngặt thành 3 trạng thái:
      - `confirmed`: Lỗ hổng có vết taint trace hoàn chỉnh từ nguồn input đến sink thực thi, đã vượt qua thử thách phản biện.
      - `needs_validation`: Nghi vấn khả nghi cần kiểm chứng thêm ở runtime (không gán nhầm mức độ nghiêm trọng bừa bãi).
      - `rejected`: Mẫu kiểm tra đã được chứng minh vô hại kèm lý do phản biện cụ thể (`disprove_rationale`).
    - **Bộ Validator Node.js Thuần (Zero-Dependency)**: `validate-findings.cjs` và `validate-coverage-ledger.cjs` chạy cục bộ không cần npm package bên ngoài.
    - **Quy tắc `.agents/rules/rule_security_audit_standards.md`**: Thiết lập 5 bất biến bắt buộc `ERR_SEC_001`–`005` và nguyên tắc sandbox read-only.
  - **Cấp Độ 2 (Core Application & Feature Level - `core/security/`)**:
    - **`DocumentSecurityAuditor` (`core/security/document_auditor.py`)**: Động cơ kiểm tra tĩnh an ninh tài liệu phổ quát hỗ trợ DOCX, XLSX, PPTX, PDF, CSV, XML, DRAWIO, ZIP.
      - `ERR_SEC_001 (Macro & Malicious Code Execution)`: Quét `vbaProject.bin`, `word/vbaData.xml`, XLM macros, và PDF `/Launch`, `/JavaScript`.
      - `ERR_SEC_002 (Formula / DDE Injection)`: Dò tìm mọi ô bắt đầu bằng `=`, `+`, `-`, `@` gọi các hàm thực thi shell/mạng (`cmd|`, `powershell|`, `mshta|`, `cscript|`, `curl|`, `calc|`, `WEBSERVICE`, `HYPERLINK`).
      - `ERR_SEC_003 (Dangerous OLE Packages)`: Kiểm tra nhị phân OLE objects dưới `embeddings/oleObject*.bin`, bóc tách 256 bytes đầu phát hiện chữ ký Windows Executable (`MZ` PE header).
      - `ERR_SEC_004 (Hidden PII & Sensitive Metadata)`: Phát hiện tác giả `dc:creator`, `cp:lastModifiedBy`, ghi chú nội bộ `word/comments.xml`, và các sheet ẩn giấu cấp độ hệ thống `state="veryHidden"`.
      - `ERR_SEC_005 (Zip Slip Traversal & XXE)`: Dò tìm đường dẫn thoát thư mục `../` trong tên tệp ZIP và các khai báo thực thể bên ngoài `<!ENTITY` / `SYSTEM` trong cấu trúc XML.
    - **`DocumentSanitizer` (`core/security/sanitizer.py`)**: Động cơ tẩy rửa an toàn không phá hủy dữ liệu (Non-destructive Defuser):
      - *Cơ chế Vô Hiệu Hóa Formula Injection*: Thêm tiền tố nháy đơn `'` vào đầu công thức (`'=cmd|' /C calc'!A1`), biến công thức nguy hiểm thành chuỗi ký tự hiển thị vô hại mà không xóa dữ liệu người dùng.
      - *Tẩy Rửa Metadata Tác Giả*: Chuẩn hóa thông tin `dc:creator` và `cp:lastModifiedBy` trong `docProps/core.xml` thành định danh chung của hệ thống.
      - *Phục Hồi Worksheet Ẩn*: Xóa thuộc tính `state="veryHidden"` trong `xl/workbook.xml`, đưa toàn bộ bảng tính về trạng thái hiển thị bình thường.
  - **Tích Hợp Cổng 13 (Gate 13: Security & Sanitizer Shield) Vào `tools/unified_qa_diagnostic.py`**:
    - Bổ sung `DocumentSecurityDiagnosticEngine` vào hệ thống chẩn đoán thống nhất.
    - Hỗ trợ các cờ dòng lệnh `--security` và `--sanitize` trong lệnh `python ai_tools_cli.py qa-audit`.
  - **Hợp Nhất CLI Subcommand Mới (`doc-security`)**:
    - Đăng ký lệnh `python ai_tools_cli.py doc-security <doc> [--sanitize] [-o output] [--format {terminal,json}]`.
  - **Cung Cấp REST API Endpoints Chuyên Biệt**:
    - `POST /api/security/scan`: Quét an ninh tĩnh trả về báo cáo JSON 3 trạng thái.
    - `POST /api/security/sanitize`: Tẩy rửa an toàn và trả về đường dẫn tải tệp sạch.
    - Hỗ trợ tham số `security: true` trong endpoint `/api/qa/audit`.
  - **Đăng Ký Model Context Protocol (MCP) Tool Thứ 23**:
    - Bổ sung công cụ `doc_security_audit` vào `server/mcp_server.py` và facade tại root `mcp_server.py`.
  - **Nâng Cấp Giao Diện Web Studio (Tab QA Panel)**:
    - Bổ sung công tắc `[x] Kiểm định an ninh tài liệu & Tẩy rửa mã độc (Gate 13: Cloudflare Security & PII Shield)`.
    - Hiển thị huy hiệu an ninh và danh sách chi tiết các nguy cơ an ninh phát hiện được.
  - **Hệ Thống Kiểm Thử Tự Động (305 Tests, 100% Pass Rate)**:
    - Bổ sung `tests/test_document_security.py` (15 test cases toàn diện) và mở rộng `tests/test_mcp_server.py` lên 23 tools.

### Phiên Bản 4.3.0 (Excel Formula Playbook & Adaptive Matrix Enterprise Suite)

- **Động Cơ Quản Trị & Tự Động Hóa Bảng Tính Cấp Doanh Nghiệp (Enterprise Excel Data Suite)**:
  - **Khắc Phục Triệt Để 4 Nhóm Bẫy Lỗi Biên (Edge Cases)**:
    - *ERR_XLSX_009 (15-Digit Precision & Accounting Negative Guard)*: Ép kiểu chuỗi `@` cho số thẻ/CCCD/STK $\ge 12$ số; tự động phân tích ngày tháng tiếng Việt (`26/05/2026`, `ngày 26 tháng 05 năm 2026`) thành `datetime.date` với format `DD/MM/YYYY`; chuyển số âm kế toán `(100.000)` thành float âm `-100000` và `-` thành `0` kèm định dạng kế toán; chuẩn hóa Locale thập phân Việt Nam `20.000,50` $\rightarrow$ `20000.50`.
    - *ERR_XLSX_010 (XML Illegal Character Sanitization & 32k Limit)*: Quét sạch ký tự điều khiển ASCII `[\x00-\x08\x0b\x0c\x0e-\x1f]` chống lỗi tệp OpenXML bị hỏng ("The file is corrupt"); tự động cắt tỉa chuỗi dài tối đa 32.000 ký tự (ngưỡng an toàn dưới 32.767) kèm hậu tố `... [Xem tiếp tài liệu gốc]`.
    - *ERR_XLSX_011 (_xlfn Modern Formula Normalization)*: Tự động bổ sung tiền tố `_xlfn.` cho tất cả các hàm mảng động và hiện đại (`XLOOKUP`, `CONCAT`, `TEXTJOIN`, `UNIQUE`, `FILTER`, `SORT`, `SORTBY`, v.v.) chống lỗi `#NAME?` khi mở trên Excel 2016/2019 cũ.
    - *ERR_XLSX_012 (Gridlines, AutoFilter & Unlocked Row Height)*: Luôn bảo đảm bật đường lưới `ws.views.sheetView[0].showGridLines = True`; tự động gắn vùng lọc `ws.auto_filter.ref`; để `ws.row_dimensions[r].height = None` cho dòng dữ liệu cho phép Excel tự co giãn theo dòng `\n` tránh cắt cụt văn bản.
  - **6 Phân Hệ Nghiệp Vụ Doanh Nghiệp Trọng Yếu**:
    - *Phân hệ 1 (Automated Conditional Formatting)*: Highlight trạng thái tự động theo bảng màu pastel doanh nghiệp (Đỏ nhạt `#FEE2E2` cho "Chưa duyệt"/"Từ chối", Xanh lá `#DCFCE7` cho "Đã duyệt"/"Hoàn thành", Vàng nhạt `#FEF9C3` cho "Đang chờ"); nhúng Data Bars trực tiếp trong ô số liệu cho tỷ lệ % / KPI; dải màu nhiệt Color Scales 3 điểm.
    - *Phân hệ 2 (Data Validation & Dropdown Lists)*: Gắn danh mục chọn sẵn (Dropdown Lists) chống gõ sai chính tả; kiểm soát độ dài ký tự (CCCD bắt buộc 12 số, MST 10 số); giới hạn khoảng ngày nhập liệu năm 2026.
    - *Phân hệ 3 (Native In-Sheet Charts - ERR_DIAG_003)*: Nhúng biểu đồ OpenXML sống (`BarChart`, `LineChart`, `PieChart`) trực tiếp vào worksheet; tự động neo an toàn dưới bảng dữ liệu hoặc bên cạnh bảng, tuyệt đối không đè lên số liệu.
    - *Phân hệ 4 (Selective Cell Protection & Formula Locking - ERR_XLSX_013)*: Mọi ô chứa công thức và tiêu đề mặc định khóa `locked=True`; chỉ mở khóa vùng nhập liệu được chỉ định; kích hoạt `ws.protection.enable()` bảo vệ bảng tính.
    - *Phân hệ 5 (Big Data Streaming Mode - ERR_XLSX_014)*: Module `core.xlsx.streaming` hỗ trợ `stream_read_xlsx` (`read_only=True`) và `stream_write_xlsx` (`write_only=True`), duy trì RAM $< 50\text{MB}$ khi xử lý tệp $> 10\text{MB}$ hoặc $> 30.000$ dòng, giải quyết triệt để rủi ro OOM trên gói Free Render.com 512MB.
    - *Phân hệ 6 (Executive Index Dashboard & 2-Way Hyperlink Navigation)*: Tự động sinh trang Mục Lục đầu tiên với banner Navy `#0F294A`, bảng tổng quan thống kê số dòng và công thức hyperlink `=HYPERLINK(...)` nhảy trang nhanh; chèn nút `[⬅ Về Trang Mục Lục]` tại `A1` của các sheet con khi chuyển đổi tài liệu nhiều bảng.
- **Hệ Thống Cẩm Nang Công Thức Excel Tinh Hoa & Cheat Sheet System (`core.xlsx.formula_playbook`)**:
  - **Catalog 57 Hàm Excel Thực Chiến Theo 4 Chiều Toàn Diện**:
    - *Tên hàm & Phân loại*: 6 nhóm nghiệp vụ lớn (Tra cứu `lookup`, Tổng hợp `aggregation`, Chuỗi văn bản `text`, Điều kiện `logic`, Mảng động `dynamic`, Tài chính & Thời gian `financial`).
    - *Cú pháp & Công thức mẫu*: Công thức chuẩn cú pháp kèm ví dụ thực tế tham chiếu ô tính bắt đầu bằng dấu `=`, không dùng placeholder giả.
    - *Dùng trong trường hợp nào*: Tình huống kế toán, tài chính, kiểm toán, và xử lý dữ liệu thực tế (báo cáo doanh thu, trích xuất dữ liệu, kiểm tra trùng lặp).
    - *Tại sao lại chọn hàm đó của Excel*: Phân tích kiến trúc kỹ thuật sâu sắc, so sánh trực diện ưu điểm vượt trội so với các hàm cổ điển (như `XLOOKUP` vs `VLOOKUP`, `IFS` vs lồng `IF`, `TEXTJOIN` vs `CONCATENATE`, `SUMIFS` vs `SUMPRODUCT`).
  - **Động Cơ Xuất Sổ Tính Excel 2 Sheets (`generate_formula_playbook_xlsx`)**:
    - *Sheet 1 ('Formula_Playbook')*: Bảng tra cứu chuẩn Enterprise Navy (`0F294A`), phông Consolas cho công thức, tự động tính chiều cao dòng theo độ dài văn bản (`ERR_XLSX_005`), cố định dòng tiêu đề `freeze_panes = 'A4'`, thiết lập khổ in A4 ngang Print-Ready (`ERR_XLSX_008`).
    - *Sheet 2 ('Live_Interactive_Formulas')*: Bảng dữ liệu nhân viên thực tế đang chạy sống động các công thức KPI: `=SUMIFS(...)`, `=COUNTIFS(...)`, `=AVERAGEIFS(...)`, `=XLOOKUP(...)`, `=IFS(...)`, `=TEXTJOIN(...)` giúp người dùng mở tệp là thấy ngay kết quả tính toán.
  - **Tích Hợp Toàn Bộ Giao Thức (CLI / REST / MCP / Web Studio)**:
    - *CLI*: `python ai_tools_cli.py xlsx-formulas [--category <cat>] [--search <query>] [--export <file.xlsx>] [--json]`.
    - *REST API*: `GET /api/xlsx/formulas` (hỗ trợ lọc danh mục & tìm kiếm) và `GET /api/xlsx/formulas/export` (tải tệp Excel 2 sheets trực tiếp).
    - *MCP Tool #20*: `xlsx_formula_helper` hỗ trợ AI Agent tra cứu nhanh cú pháp, bài toán thực tế, và lý do lựa chọn hàm.
    - *Web Studio UI*: Sub-tab 4 `Formula Playbook & Live Demo` trong `Spreadsheet Studio` với giao diện thẻ kính Glassmorphism, live search debounced, category pills, 1-click copy công thức vào clipboard, và nút xuất Excel 2 sheets.
- **Atomic Office Tools Suite & Web Quick Patch (MCP / CLI / Web Studio)**:
  - **8 Công Cụ Văn Phòng Hạt Nhân Cho AI Agent (MCP JSON-RPC 2.0)**: Mở rộng Tool Catalog từ 11 lên 19 công cụ chuẩn:
    - 4 Excel Tools: `xlsx_set_cell`, `xlsx_set_range`, `xlsx_insert_rows`, `xlsx_find_anchor`.
    - 4 Word Tools: `docx_inspect_placeholders`, `docx_replace_text`, `docx_insert_paragraph`, `docx_insert_table`.
    - Bảo toàn nghiêm ngặt các Invariants: `ERR_XLSX_004` (Safe Merged-Cell Handling: tự động tìm Top-Left của vùng merged chống crash read-only), `ERR_XLSX_007` (Identifier Leading Zero: bảo toàn chuỗi `'0912345678'` với `@`), `ERR_DOCX_002` (Run Text Overwrite: bảo toàn kiểu chữ, phông, màu sắc của run OpenXML), `ERR_DOCX_003` (OpenXML table invariants `<w:cantSplit/>`, `<w:tblHeader/>`).
    - Chuẩn hóa hai chiều token keys: hỗ trợ cả `KEY` và `{{KEY}}` linh hoạt.
  - **4 Lệnh Con CLI Mới Trong `cli/ai_tools.py`**:
    - `python ai_tools_cli.py xlsx-set <file.xlsx> --sheet <sheet> --cell <cell> --value <val> [--formula <f>]`
    - `python ai_tools_cli.py xlsx-insert-rows <file.xlsx> --sheet <sheet> --start-row <row> [--count <n>] [--proto <row>]`
    - `python ai_tools_cli.py docx-tokens <template.docx> [--json]`
    - `python ai_tools_cli.py docx-replace <doc.docx> --data <patch.json>`
  - **Giao Diện DOCX Quick Patch & Two-Way Sync Trên Web Studio**:
    - Sub-tab mới `DOCX Quick Patch` trong `panel-documents` với bộ chuyển đổi 2 chế độ (Form Trực Quan $\leftrightarrow$ JSON Editor) đồng bộ dữ liệu thời gian thực.
    - Tự động gọi endpoint `/api/docx/inspect-tokens` để bóc tách cây AST biến `{{placeholders}}` ngay khi tải tệp Word lên.
    - Phân hệ Spreadsheet: Nút preset mẫu `Sửa Nhanh Ô Tính (Cell Patch)` và tự động nhận diện danh sách trang tính (`sheet_names`).
  - **Gia Cố File Watcher (`vite.config.js`)**: Bổ sung mẫu ignore `scratch/**`, `**/*.tmp`, `**/~$*`, `**/.~lock.*` triệt tiêu lỗi EBUSY crash Node.js khi thao tác Office.
- **Kéo-Thả Đổi Thứ Tự Trang Trực Quan & Chèn Trang Trắng A4 (Drag-and-Drop Page Reordering)**:
  - `core/converter/pdf_toolkit.py` (`reorganize_pdf_pages`): Hỗ trợ cờ `is_blank=True` cho phép tạo trang trắng chuẩn A4 ($595.32 \times 841.92\text{ pt}$) tại bất kỳ vị trí nào trong tài liệu.
  - Web Studio: Tích hợp HTML5 Drag-and-Drop (`draggable="true"`) cho phép nắm chuột kéo thả đổi chỗ các thẻ thumbnail 120 DPI; bổ sung nút `+ Chèn Trang Trắng` trên thanh công cụ Organizer.
- **Chuyển Đổi Hai Chiều Ảnh ↔ PDF (Images to PDF & 300 DPI Export ZIP)**:
  - `convert_images_to_pdf()`: Hợp nhất nhiều ảnh (.jpg, .jpeg, .png, .webp) thành tệp PDF chuẩn in ấn, tự động chuẩn hóa góc quay EXIF (`ImageOps.exif_transpose`), tự động tính toán margin và định hướng trang (Auto/Portrait/Landscape).
  - `export_pdf_to_images_zip()`: Kết xuất toàn bộ các trang PDF thành ảnh PNG/JPG độ phân giải cao 300 DPI đóng gói trong tệp `.zip` nén chuẩn deflate.
- **Ký Tên Điện Tử Trực Tiếp Trên Web Studio & Đóng Dấu Bù Góc Xoay (Sign & Annotate PDF)**:
  - **Giao diện Web Studio**: Tích hợp nút tác vụ `Ký Tên & Con Dấu` trong phân hệ `PDF Pro Studio` (`Document Hub`), cung cấp bảng điều khiển chuyên nghiệp:
    - *Interactive Canvas Signature Pad*: Vẽ tay mượt mà (chuột, bút cảm ứng, ngón tay), hỗ trợ 3 màu mực chuẩn (`#0033aa` xanh doanh nghiệp, `#111827` đen pháp lý, `#dc2626` đỏ mộc), nút xóa nét tức thì.
    - *Tải lên ảnh mộc dấu / chữ ký*: Hỗ trợ PNG/JPG tách nền trong suốt.
    - *Phạm vi trang linh hoạt*: Chọn trang cuối (chuẩn hợp đồng), trang đầu, tất cả các trang, hoặc danh sách trang tùy biến (`1, 3, 5` hoặc `2-4`).
    - *Preset vị trí & thanh trượt tỉ lệ*: 4 góc chuẩn (`Góc Dưới Phải`, `Góc Dưới Trái`, `Giữa Trang`, `Góc Trên Phải`) và thanh trượt co giãn kích thước từ 12% đến 45%.
    - *In kèm chú thích người ký*: Tự động chèn 3 dòng vector Unicode sắc nét bên dưới chữ ký (Chức danh, Họ tên, Ngày ký).
  - `sign_pdf_with_stamp()`: Hỗ trợ cả base64 và file path, bù góc xoay tự động qua `derotation_matrix`, vector text metadata injection.
  - Thuật toán bù góc xoay: Tự động phát hiện trang có góc quay 90°, 180°, 270° (`page.rotation != 0`), áp dụng ma trận biến đổi ngược `v_rect * page.derotation_matrix` kết hợp cờ `rotate=page.rotation` chống lệch tọa độ chữ ký.
- **Làm Phẳng Tài Liệu Hai Chế Độ & Triệt Tiêu Dấu Vết Metadata (Flatten & Sanitize PDF)**:
  - `flatten_and_sanitize_pdf()`:
    - **Vector Bake Mode** (`doc.bake(annots=True, widgets=True)`): Khóa cứng biểu mẫu AcroForm, chữ ký và chú thích vào luồng nội dung vector, giữ nguyên 100% độ sắc nét của chữ.
    - **Strict Raster Flattening** (`page.get_pixmap(dpi=200)`): Chuyển hóa toàn bộ trang thành ảnh tĩnh bitmap, ngăn chặn tuyệt đối việc bóc tách hay trích xuất con dấu và chữ ký.
    - **Metadata Purge** (`doc.scrub()`): Tẩy sạch tác giả, phần mềm tạo file, tiêu đề, ngày chỉnh sửa, XML XMP và các tệp đính kèm ẩn.
- **Chuỗi Hành Động Liên Hoàn 1-Click (Workflow Chaining UX)**:
  - Hiển thị thanh thao tác nhanh dưới kết quả cho phép người dùng chuyển tiếp tệp vừa tạo sang các công cụ khác (Nén ➔ Khóa AES-256 ➔ Đóng dấu giáp lai ➔ Xuất ảnh ZIP) mà không cần tải lại file từ đầu.
- **Co Giãn Kích Thước Thẻ Slide Thông Minh (Adaptive PPTX Card Sizing)**:
  - `core/pptx/writer.py` & `core/pptx/docx_to_pptx.py`:
  - Giải quyết dứt điểm tình trạng thẻ slide ít chữ nhưng khung vẽ quá to gây mất đối xứng: tự động tính toán chiều cao thẻ `card_h` và dải phân bố dọc theo số dòng thực tế của nội dung (`est_lines`), co gọn khung và căn lề hài hòa.
- **Ma Trận Chuyển Đổi 5 Chiều: Trích Xuất Bảng Biểu Ngữ Nghĩa Sang Excel (.xlsx)**:
  - `core/converter/table_extractor.py` & root facade `table_extractor.py`: Trích xuất dữ liệu bảng biểu có cấu trúc từ PDF, DOCX (OpenXML) và Markdown sang workbook Excel đa sheet định dạng Enterprise.
  - **Bộ Hậu Xử Lý Ma Trận & Thu Gom Toạ Độ Cột (Matrix Post-Processor & Ghost Column Pruning)**:
    - *Ưu tiên chiến lược Vector Lines Strict*: Thiết lập `page.find_tables(strategy="lines_strict")` bám sát 100% các đường viền vector thực tế của bảng, triệt tiêu hoàn toàn hiện tượng phình to 23 cột ma và 10 cột rỗng xen kẽ do suy diễn khoảng hở văn bản (fallback `page.find_tables()` linh hoạt nếu bảng không có viền kẻ).
    - *Thuật toán cắt bỏ cột ma (`_prune_ghost_columns`)*: Quét toàn bộ ma trận dữ liệu và tự động loại bỏ các cột rỗng ảo $100\%$ giá trị `None`/khoảng trắng, ép dữ liệu về đúng 9 cột dữ liệu thực tế.
    - *Ghép nối bảng đa trang liền mạch (`_stitch_multipage_tables`)*: Nhận diện bảng nối tiếp qua nhiều trang dựa trên số cột đối xứng và chữ ký tiêu đề (header signature matching), tự động khử 2 dòng tiêu đề lặp lại ở các trang tiếp theo, gom toàn bộ 106 dòng qua 7 trang vào đúng **1 Sheet duy nhất** (`Bieu_Phi_Dich_Vu`) thay vì chia cắt thành nhiều sheet rời rạc.
    - *Tái tạo cấu trúc ô gộp tiêu đề 2 tầng (`_detect_table_header_structure`)*: Tự động phân tích quan hệ nhãn cha - con, tái tạo chính xác 5 dải ô gộp chuẩn: `A1:A2`, `B1:B2`, `C1:C2` (gộp dọc) và `D1:F1`, `G1:I1` (gộp ngang) với màu nền Navy `#0F294A` và chữ trắng in đậm.
    - *Khóa cố định dòng tiêu đề (`freeze_panes`)*: Tự động thiết lập `ws.freeze_panes = 'A3'` cho bảng tiêu đề 2 tầng và `ws.freeze_panes = 'A2'` cho bảng tiêu đề 1 tầng trên toàn bộ các định dạng PDF, DOCX, Markdown, tối ưu trải nghiệm cuộn bảng tính hàng trăm dòng.
  - Lọc bảng hành chính Nghị định 30 (`_is_layout_header_or_signature_table`): Tự động phát hiện và bỏ qua bảng căn lề 2 cột chứa Quốc hiệu, Tiêu ngữ, Nơi nhận và Chữ ký.
  - Xử lý an toàn ô gộp `gridSpan` (colspan) & `vMerge` (rowspan) qua thẻ XML `<w:tc>` con: Định dạng viền/nền vùng gộp mà không gán lặp thuộc tính `.value`, triệt tiêu lỗi `AttributeError: 'MergedCell' object attribute 'value' is read-only` (`ERR_XLSX_004`).
  - Chuẩn hóa tên Sheet Excel (`_sanitize_sheet_title`, `_derive_pdf_sheet_title`): Khử 7 ký tự cấm `\/?*:[]`, giới hạn $\le 28$ ký tự, chống trùng lặp case-insensitively, tự động đặt tên trang tính trang nhã theo ngữ cảnh tài liệu (`Bieu_Phi_Dich_Vu`).
  - Bảo tồn chuỗi mã định danh (`ERR_XLSX_007`): Giữ nguyên số 0 ở đầu cho mã CCCD, mã số thuế, số tài khoản bằng định dạng chuỗi `@`.
  - Nối thông Routes 10, 11, 12 trong `core/converter/engine.py` (PDF $\to$ XLSX, DOCX $\to$ XLSX, MD $\to$ XLSX) và bổ sung wrapper tiện ích trong `core/converter/pdf_toolkit.py` (`extract_pdf_tables_to_xlsx`).
- **Bộ Tổng Hợp Slide Cấp Quản Lý Cho Tài Liệu Dài $\ge 100$ Trang (Executive Deck Synthesizer)**:
  - `core/pptx/docx_to_pptx.py`: Cơ chế Target Deck Sizing (`auto`, `executive`, `standard`, `comprehensive`). Tự động kích hoạt chế độ `executive` khi tài liệu $> 15.000$ từ hoặc $> 40$ đề mục.
  - Semantic Fluff Pruning (`RE_FLUFF_PARAGRAPH`): Loại bỏ câu văn đệm, rườm rà mang tính hình thức.
  - Quantitative KPI Prioritization (`RE_QUANTITATIVE_SIGNAL`): Ưu tiên bảo tồn câu có số liệu định lượng (%, tỷ đồng, USD, thời gian, đơn vị đo).
  - Thắt chặt độ sâu đề mục: Gộp các bullet H3/H4 technical minutiae vào H2 cha thay vì sinh slide rời.
  - Bảo toàn 100% bảng biểu (`table`) và sơ đồ kiến trúc (`diagram`/`ascii_diagram`).
  - Khống chế trần cứng $\le 25$ slides cho bài thuyết trình cấp điều hành.
  - Web Studio: Tải ảnh xem trước 1080p theo lô (Batch Progressive Loading: 16 slides/lần).
- **Mục Lục Tương Tác Đa Định Dạng 3 Chiều (Interactive Multi-Format Table of Contents)**:
  - `core/converter/markdown.py` & root facade `markdown_converter.py`:
    - **Click Nhảy Trực Tiếp (1-Click Direct Jump)**: Cho phép nhấp chuột vào bất kỳ mục nào trên mục lục để nhảy ngay lập tức tới dòng/tiêu đề tương ứng trên cả 3 định dạng: Markdown (`.md`), Word (`.docx`), và PDF (`.pdf`).
    - **Markdown Slug Chuẩn GFM**: Tự động chuyển đổi tiêu đề thành slug tương thích GitHub Flavored Markdown và trình đọc VS Code (`slugify_markdown_heading`), loại bỏ dấu tiếng Việt và ký tự đặc biệt, nối từ bằng dấu gạch ngang đơn (`-`).
    - **Word Bookmark & Hyperlink Engine**: Tự động sinh thẻ định danh OpenXML `<w:bookmarkStart>` và `<w:bookmarkEnd>` cho toàn bộ các đề mục (giới hạn chuẩn $\le 40$ ký tự ASCII không dấu theo chuẩn ISO/IEC 29500), đồng thời bọc dòng mục lục trong `<w:hyperlink w:anchor="...">`.
    - **Clean Publication Style**: Triệt tiêu màu xanh gạch chân lòe loẹt của hyperlink mặc định; giữ trọn vẹn màu sắc, phông chữ và phong cách xuất bản chuyên nghiệp của tài liệu.
    - **Bảo Toàn Liên Kết Nội Bộ Trên PDF (`LINK_GOTO`)**: Khi xuất DOCX sang PDF bằng LibreOffice hoặc MS Word COM, toàn bộ các liên kết mục lục tự động chuyển hóa thành PDF internal link annotations với tọa độ điểm nhảy chính xác.
    - **Pass 1 Pre-scan & Fuzzy Heading Catalog**: Quét trước danh mục đề mục 2 chiều (slug, clean title, line index) cho phép liên kết chính xác cả với mục lục thủ công và mục lục sinh tự động.
- **Mở Rộng Giao Thức CLI & REST API**:
  - CLI: Mở rộng lệnh `python ai_tools_cli.py pdf-tools` với 5 hành động mới: `images-to-pdf`, `export-images-zip`, `sign`, `flatten`, `reorganize`; bổ sung cờ `--scope {auto,executive,standard,comprehensive}` vào `docx-to-pptx`, `pdf-to-pptx`; bổ sung lệnh `python ai_tools_cli.py md-toc <file.md> [--update]` để xem trước và tự động đồng bộ mục lục tương tác trong tệp Markdown.
  - REST API: Bổ sung 4 endpoint chuyên biệt trong `server/app.py`: `POST /api/pdf/images-to-pdf`, `POST /api/pdf/export-images-zip`, `POST /api/pdf/sign`, `POST /api/pdf/sanitize`; hỗ trợ dải slide `1-16`, `17-32` tại `/api/pptx/preview`.
- **Bộ Kiểm Thử Chất Lượng (Quality Gate Suite Expansion)**:
  - Bổ sung `tests/test_pdf_ilovepdf_features.py` (5 tests).
  - Bổ sung `tests/test_universal_table_xlsx.py` (6 tests).
  - Bổ sung `tests/test_executive_deck.py` (6 tests).
  - Bổ sung `tests/test_interactive_toc.py` (5 tests).
  - Bổ sung `tests/test_pdf_table_matrix_stitching.py` (7 tests).
  - Toàn bộ test suite tự động vượt qua 100% (211 tests, 100% Pass Rate).

### Phiên Bản 4.1.0 (PDF Pro Studio & Visual Page Organizer Enterprise Suite)

- **Nhóm Bảo Mật & Tuân Thủ Pháp Lý (True Redaction & AES-256 Encryption)**:
  - `core/converter/pdf_toolkit.py` & root facade `pdf_toolkit.py`:
    - `redact_sensitive_pdf()`: Áp dụng `page.add_redact_annot()` kết hợp `page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)` triệt tiêu vĩnh viễn byte văn bản trong AST và pixel ảnh raster bên dưới (**`ERR_PDF_001`**).
    - Bộ Regex tự động: Căn cước công dân (`cccd`), Số điện thoại VN (`phone`), Email (`email`), Thẻ tín dụng/ATM (`bank_card`), Mức lương & Thu nhập (`salary`), kèm từ khóa tùy chỉnh và tùy chọn màu che phủ (đen/trắng).
    - `protect_pdf()`: Mã hóa chuẩn quân đội AES-256 (`fitz.PDF_ENCRYPT_AES_256`), phân tách Mật khẩu xem (`user_password`) và Mật khẩu quản trị (`owner_password`), hỗ trợ phân quyền in ấn (`allow_print`), sao chép văn bản (`allow_copy`), và chỉnh sửa (`allow_modify`).
- **Nhóm Hành Chính & Kế Toán Việt Nam (Dấu Giáp Lai Đa Trang & Chuẩn Hóa A4 Bates)**:
  - `stamp_giap_lai_pdf()`: Tự động phân rã ảnh con dấu tròn/vuông thành $N$ lát cắt dọc tương ứng với $N$ trang văn bản, bổ sung độ chồng lấn 8% (**`ERR_PDF_002`**) chống khe hở khi in ấn, căn lề mép ngoài (mép phải chuẩn hợp đồng hoặc mép trái).
  - `normalize_and_number_pdf()`: Vector Embedding qua `show_pdf_page()` căn giữa chuẩn A4 ($595.28 \times 841.89\text{ pt}$) bảo toàn độ nét vector 100% (**`ERR_PDF_003`**), tự động nhận diện hướng trang (Auto/Portrait/Landscape), kết hợp đóng số pháp lý Bates định dạng Unicode tiếng Việt.
- **Nhóm Bóc Tách Bảng Biểu Trực Tiếp Sang Excel (`extract_pdf_tables_to_xlsx`)**:
  - Tận dụng thuật toán C++ `page.find_tables()` có sẵn trong PyMuPDF để phát hiện cấu trúc bảng biểu.
  - Sinh bảng tính `.xlsx` chuẩn doanh nghiệp với phong cách Navy Header `#0F294A`, dòng xen kẽ zebra, viền mảnh.
  - Tuân thủ nghiêm ngặt **`ERR_XLSX_007`** (bảo toàn số 0 ở đầu mã CCCD, Mã số thuế, Số tài khoản ở dạng chuỗi `@`) và **`ERR_XLSX_008`** (khổ in A4 ngang `fitToPage = True`).
- **Trình Biên Tập Trang Trực Quan Trên Web Studio (Visual Page Organizer)**:
  - `index.html`, `src/index.css`, `src/main.js`:
    - Tích hợp Sub-tab 6 **PDF Pro Studio** vào Document Hub.
    - Lưới xem trước Thumbnail 120 DPI (`/api/pdf/pages/preview`).
    - Nút xoay 90° tức thời `[↻]` với phản hồi hoạt họa CSS transform mượt mà.
    - Nút xóa trang `[🗑️]` với hiệu ứng mờ bán trong suốt, viền đỏ, và huy hiệu "ĐÃ XÓA".
    - Bộ 6 thẻ thao tác chuyển đổi tức thời qua Action Pills.
- **Mở Rộng Giao Thức (REST API, CLI & MCP)**:
  - REST API: `POST /api/pdf/pages/preview` và `POST /api/pdf/tools` (hỗ trợ `reorganize`, `redact`, `protect`, `giap_lai`, `normalize_a4`, `extract_tables`).
  - CLI: Mở rộng lệnh `python ai_tools_cli.py pdf-tools` với đầy đủ các đối số mới.
  - MCP Server: Mở rộng công cụ `pdf_quick_tools` trong `server/mcp_server.py`.
- **Bộ Kiểm Thử Chất Lượng (Quality Gate)**:
  - Bổ sung `tests/test_pdf_pro_studio.py` (4 tests) và `tests/test_pdf_advanced_toolkit.py` (6 tests).
  - Toàn bộ test suite đạt **215 bài kiểm thử vượt qua 100% (215 passed, 0 failed, 3 warnings)**.

### Phiên Bản 4.0.0 (Phase 4 — Enterprise Unified QA Diagnostic, System Integrity & Final Integration)

- **Động Cơ Chẩn Đoán & Sửa Chữa Hợp Nhất (Enterprise Unified QA Diagnostic & Self-Repair)**:
  - `tools/unified_qa_diagnostic.py`:
    - **PowerPoint Diagnostic (`PptxDiagnosticEngine`)**:
      - Chẩn đoán chuẩn Widescreen 16:9 (**`PPTX_INV_01`**): Phát hiện tỷ lệ slide 4:3 gây co cụt hoặc vỡ lề khi trình chiếu.
      - Chẩn đoán tràn viền và thiếu word wrap (**`PPTX_INV_04`**): Quét toàn bộ text frame có nội dung, phát hiện nguy cơ tràn mép slide khi thiếu cờ `word_wrap=True`.
      - Chẩn đoán khóa thanh Ribbon / Color Picker (**`PPTX_INV_09`**): Phát hiện định dạng in đậm hoặc màu nền gán trực tiếp lên `<a:defRPr>` gây khóa cứng thanh chọn màu PowerPoint.
      - Chẩn đoán tính khả chỉnh của biểu đồ (**`PPTX_INV_14`**): Xác minh gói bảng tính Excel nhúng kèm theo các biểu đồ OpenXML Native.
      - Cơ chế Safe Non-destructive Repair cho PPTX: Tự động kích hoạt `word_wrap=True` và dọn dẹp các thuộc tính định dạng phi chuẩn trên `<a:defRPr>` mà không làm xô lệch vị trí hay font chữ gốc.
    - **Sơ Đồ Kỹ Thuật & Tài Sản Đồ Họa Vector (`DiagramAndConversionEngine`)**:
      - Kiểm định phân cấp Draw.io XML thuần (**`MX_INV_01`**): Ngăn chặn việc bọc thẻ `<UserObject>` chứa raw code PlantUML/Mermaid vi phạm kiến trúc native mxCell.
      - Kiểm định cú pháp XML hợp thức (**`MX_INV_02`**): Phát hiện tệp sơ đồ bị cắt cụt thẻ hoặc lỗi cú pháp XML.
      - Kiểm định mặt nạ nhãn đường nối line (**`MX_INV_08`**): Bắt buộc các đường line có nhãn văn bản phải có lớp nền `labelBackgroundColor=#ffffff` chống đè nét dây.
    - **Ảnh Scan & Phục Hồi Dấu Mộc Đỏ (`ERR_CONV_005`)**:
      - Tự động đo đạc tỷ lệ điểm ảnh mộc đỏ trong không gian màu HSV, khuyến nghị kích hoạt bộ lọc red-stamp trước khi đưa vào OCR.
    - **Tự Động Sửa Chữa Văn Bản Word (DOCX Safe Repair)**:
      - Tự động tiêm thẻ `<w:p/>` vào các ô bảng vi phạm *The Last Paragraph Rule* (**`ERR_DOCX_001`**).
      - Tự động tiêm cờ `<w:cantSplit/>` và `<w:tblHeader/>` cho các bảng biểu nhiều trang (**`ERR_DOCX_003`**).
      - Kiểm định tính hợp thức của Track Changes XML (**`ERR_DOCX_008`**).
- **Hợp Nhất Giao Diện Dòng Lệnh Master CLI (`qa-audit`)**:
  - `cli/ai_tools.py` & root facade `ai_tools_cli.py`:
    - Đăng ký subcommand `qa-audit`:
      `python ai_tools_cli.py qa-audit [--docx D] [--xlsx X] [--pptx P] [--diagram G] [--all DIR] [--mode {diagnose,audit-fix}] [--in-place] [--format {terminal,json,sarif}] [-o OUT]`
    - Mã thoát CI/CD chuẩn mực: `0` (Clean 100%), `1` (Cảnh báo thẩm mỹ), `2` (Lỗi cấu trúc nghiêm trọng).
- **Bộ Kiểm Thử Chất Lượng Toàn Diện (Quality Gate)**:
  - Bổ sung `tests/test_unified_qa_diagnostic.py` (5 tests chuyên sâu).
  - Toàn bộ test suite đạt **193 tests passed 100% (0 failed, 3 warnings in 53s)**.
- **Nâng Cấp Kiến Trúc `ARCHITECTURE.md` Lên v4.0.0**:
  - Chuẩn hóa mô hình 5 tầng: Presentation, Interface/Protocol, Core Engine, Storage/Cache, External Tooling.
  - Hoàn thiện tài liệu ma trận bất biến và tiêu chuẩn Clean-Room MIT Zero-COM.

### Phiên Bản 3.8.0 (Phase 3 — Enterprise Grade: Legal Redline Diff, Vietnamese OCR Pipeline & Linux/Docker Zero-COM)

- **So Sánh Văn Bản Pháp Lý & AI Track Changes (Redline Diff Engine)**:
  - `core/docx/diff_engine.py` & root facade `docx_diff_engine.py`:
    - Thuật toán so khớp văn bản chi tiết cấp đoạn văn và từ ngữ (`SequenceMatcher` Token-level Diff) bảo toàn khoảng trắng và dấu câu.
    - Sinh mã chuẩn OpenXML `<w:ins>` và `<w:del>` với thẻ `<w:delText>` (thay vì `<w:t>`), tuân thủ nghiêm ngặt quy chuẩn **ERR_DOCX_008 (Valid Track Changes XML)**.
    - Quản lý định danh `w:id` là số nguyên dương tăng dần duy nhất, tác giả `w:author` và timestamp ISO-8601 UTC `w:date`.
    - Tích hợp chèn nhận xét AI Reviewer vào lề phải tài liệu: đóng gói trực tiếp `word/comments.xml`, cập nhật `[Content_Types].xml` và liên kết quan hệ trong `word/_rels/document.xml.rels`.
    - Bảo toàn cấu trúc bảng biểu, tự động áp dụng `<w:cantSplit/>`, `<w:tblHeader/>` và quy tắc *The Last Paragraph Rule* (`ERR_DOCX_001`).
- **Pipeline OCR Tiếng Việt & Bóc Tách Hóa Đơn/Chứng Từ Scan (Scan Recovery)**:
  - `core/converter/ocr_pipeline.py` & root facade `ocr_pipeline.py`:
    - Thuật toán tự động phát hiện văn bản scan (`is_scanned_pdf`): mật độ text < 20 ký tự/trang kết hợp diện tích ảnh raster > 70% diện tích trang.
    - Bộ lọc mộc đỏ HSV (**ERR_CONV_005 (Scan & Red-Stamp Recovery)**): quét dải sắc độ đỏ trong không gian màu HSV (`H <= 14` hoặc `H >= 240`, `S >= 50`, `V >= 50`) để trung hòa dấu mộc đỏ, chống đứt gãy đường viền bảng tính và loại bỏ nhiễu đen khi qua OCR.
    - Bộ ước lượng góc nghiêng (`detect_skew_angle`) và nắn thẳng ảnh scan tự động (`deskew_image`) dựa trên phương sai của hồ sơ chiếu ngang.
    - Điều phối Tesseract OCR với gói ngôn ngữ tiếng Việt (`vie+eng`), tự động fallback sang `eng` hoặc trả về cấu trúc lỗi chuẩn khi thiếu binary ngoại vi.
    - Hỗ trợ xuất kết quả bóc tách ra tệp Markdown (`.md`) hoặc tài liệu Word (`.docx`).
- **Động Cơ Đa Nền Tảng Linux / Docker (Zero-COM Dependency)**:
  - `core/converter/pdf_renderer.py` & root facade `pdf_renderer.py`:
    - Lớp trừu tượng `UniversalPdfRenderer` với chuỗi fallback ưu tiên: Win32 COM (trên Windows có MS Office, kiểm tra an toàn không khóa tiến trình qua `winreg`) ➔ LibreOffice Headless (`soffice --headless --convert-to pdf`) ➔ Fallback PyMuPDF / Python.
    - Cung cấp các hàm tiện ích: `convert_docx_to_pdf()`, `convert_pptx_to_pdf()`, `convert_xlsx_to_pdf()`, `convert_to_pdf()`.
  - `Dockerfile` & `docker-compose.yml`:
    - Đóng gói container production Debian Bookworm với đầy đủ `libreoffice`, `tesseract-ocr`, `tesseract-ocr-vie`, `chromium`, OpenJDK JRE cho PlantUML, font chữ Liberation / DejaVu và Web Studio Server port 8000.
- **Mở Rộng Giao Diện & Bộ Công Cụ Chẩn Đoán (CLI, MCP, Web REST, Diagnostic)**:
  - CLI: Bổ sung lệnh `docx-diff` (hỗ trợ cả DOCX Redline Diff và JSON snapshot diff) và `ocr-scan` (bóc tách ảnh/PDF scan) trong `ai_tools_cli.py` và `cli/ai_tools.py`.
  - MCP Server: Đăng ký 2 công cụ mới `doc_redline_diff` và `doc_ocr_scan` trong `server/mcp_server.py` (tổng cộng 11 tools chuẩn MCP JSON-RPC 2.0).
  - REST API: Bổ sung 2 endpoints `POST /api/docx/diff` và `POST /api/ocr/scan` trong `server/app.py`.
  - Unified QA Diagnostic: Cập nhật kiểm tra quy chuẩn `ERR_DOCX_008` (xác thực tính hợp lệ của thẻ `<w:ins>`, `<w:del>`, `w:id`, `w:date`, `w:delText`) trong `tools/unified_qa_diagnostic.py`.
- **Bộ Kiểm Thử Chất Lượng (Quality Gate)**:
  - Mở rộng thêm 25 bài kiểm thử mới: `tests/test_docx_diff_redline.py` (10 tests), `tests/test_ocr_pipeline.py` (8 tests), `tests/test_pdf_renderer.py` (6 tests), và mở rộng `tests/test_mcp_server.py`.
  - Toàn bộ test suite đạt **188 bài kiểm thử vượt qua 100% (188 passed, 0 failed, 3 warnings in 51s)**.

### Phiên Bản 3.6.0 (Phase 2 — Batch Mail Merge Studio, Native OpenXML Charts & Enterprise Business Layouts)

- **Phân Hệ Trộn Thư Hàng Loạt (Batch Mail Merge Studio)**:
  - `core/docx/mail_merge.py` & root facade `docx_mail_merge.py`:
    - Quét và trích xuất token `{{Token}}` từ văn bản Word mẫu (`inspect_template_tokens`).
    - Nạp nguồn dữ liệu linh hoạt: Excel (`.xlsx`), file JSON (`.json`) hoặc danh sách đối tượng trực tiếp.
    - Bảo toàn số 0 ở đầu (`ERR_XLSX_007`), định dạng ngày tháng `YYYY-MM-DD` / `DD/MM/YYYY`, số tiền tệ.
    - Hỗ trợ khối logic điều kiện: `{{IF:Field=Val}}...{{ENDIF}}`, `{{IF:Field!=Val}}...{{ENDIF}}`, `{{IF:Field>Val}}...{{ENDIF}}`.
    - Hỗ trợ đặt tên file động: `HDLD_{{MaNV}}_{{HoTen}}.docx` và đóng gói nén toàn bộ tệp kết quả thành kho lưu trữ `.zip`.
- **Động Cơ Biểu Đồ Native OpenXML (`<c:chart>`) Cho PowerPoint & Word**:
  - `core/pptx/charts.py` & root facade `pptx_charts.py`:
    - Sinh thẻ chuẩn OpenXML `<c:chart>` cho 5 loại biểu đồ: Column (Clustered), Bar (Horizontal), Line (Markers), Pie (2D), Doughnut.
    - Nhúng workbook Excel ẩn (`embedded_xlsx`) cho phép chuột phải chọn "Edit Data" trực tiếp trong PowerPoint.
    - Tuân thủ nghiêm ngặt **PPTX_INV_14**: thiết lập màu sắc trục toạ độ và số liệu thuần đen `#000000` ở cấp run-level (`<a:rPr>`).
    - Các hàm cốt lõi: `add_chart_to_slide()`, `add_chart_slide()`, `build_chart_data()`.
  - `core/docx/charts.py` & root facade `docx_charts.py`:
    - Sinh mã vector SVG thuần túy cho 5 loại biểu đồ.
    - Kết xuất ảnh phân giải cao PNG qua headless browser (Edge/Chromium).
    - Khóa tỷ lệ và lề in ấn chuẩn A4 $\le 14\text{cm}$ (**ERR_DOCX_005**) kèm caption căn giữa in nghiêng.
  - `core/converter/markdown.py` & `markdown_converter.py`:
    - Bổ sung hỗ trợ fenced code block ````chart` chứa JSON/YAML spec, tự động render và nhúng biểu đồ vào tài liệu Word DOCX.
- **Mở Rộng 4 Bố Cục Slide Trình Diễn Doanh Nghiệp (Enterprise Business Layouts)**:
  - `core/pptx/writer.py` & root facade `pptx_writer.py`:
    - `add_kpi_summary_slide`: 4 thẻ chỉ số lớn kèm huy hiệu xu hướng `▲` (xanh ngọc) / `▼` (đỏ thẫm) và mô tả ngữ cảnh.
    - `add_timeline_roadmap_slide`: Trục thời gian ngang liên tục, các node đánh dấu tròn (01, 02...) và thẻ cột mốc chi tiết.
    - `add_swot_matrix_slide`: Lưới 2x2 ma trận SWOT cân đối (Strengths xanh dương, Weaknesses đỏ, Opportunities xanh lá, Threats hổ phách).
    - `add_process_chevron_slide`: Tiến trình tuần tự 3 đến 6 bước với mũi tên kết nối liên tục (`→`).
    - Bộ điều phối `write_pptx_from_spec`: tích hợp liền mạch các kiểu slide `chart`, `kpi_summary`, `timeline`, `swot`, `process`.
  - `core/pptx/docx_to_pptx.py` & root facade `docx_to_pptx.py`:
    - Bổ sung bộ phân loại ngữ nghĩa `_detect_business_layout()` tự động nhận diện tiêu đề và nội dung để sinh slide SWOT, Timeline, KPI Summary, hoặc Process.
- **Mở Rộng Giao Diện & Kết Nối (CLI, MCP, Web REST)**:
  - CLI: Bổ sung lệnh `docx-mail-merge` trong `ai_tools_cli.py` và `cli/ai_tools.py` (hỗ trợ cờ `--inspect`, `--pattern`, `--zip`).
  - Model Context Protocol: Đăng ký công cụ `doc_mail_merge` trong `server/mcp_server.py`.
  - Web REST API: Thêm endpoints `POST /api/mail-merge` và `POST /api/mail-merge/inspect` trong `server/app.py`.
- **Bộ Kiểm Thử Chất Lượng (Quality Gate Suite Expansion)**:
  - Tạo mới `tests/test_mail_merge.py` (4 tests), `tests/test_native_charts.py` (8 tests), `tests/test_pptx_business_layouts.py` (6 tests).
  - Nâng tổng số bài kiểm thử tự động toàn dự án lên **163 passed tests (100% Pass Rate)**.

### Phiên Bản 3.5.0 (Phase 1 — Administrative Presets, Vietnamese Typography Sanitizer, Print-Ready Excel & Everyday PDF Toolkit)

- **Bộ Preset Văn Bản Hành Chính (Nghị định 30/2020/NĐ-CP) & Luận Văn Học Thuật**:
  - `presets/nd30_hanh_chinh.style.yaml`: Quy định kích thước lề A4 chuẩn (Trên: 20mm, Dưới: 20mm, Trái: 30mm, Phải: 20mm), phông Times New Roman 13–14pt, giãn dòng 1.3 lines.
  - `presets/academic_thesis.style.yaml`: Lề đóng gáy trái 35mm, giãn dòng 1.5 lines, bảng màu Thesis Blue.
  - `core/docx/presets.py` & root facade `docx_presets.py`: Cung cấp `apply_preset_to_document()` và `build_administrative_header()` tạo bảng 2 cột ẩn viền cho Cơ quan chủ quản và Quốc hiệu / Tiêu ngữ tuân thủ nghiêm ngặt OpenXML invariants (`cantSplit`, `tblHeader`, `<w:p>` termination).
- **Bộ Sanitize Tiếng Việt & Dọn Dẹp Ký Tự Lạ Nâng Cao (`VietnameseTypographySanitizer`)**:
  - Tích hợp trong `core/docx/advanced_engine.py` (và root facade `docx_advanced_engine.py`).
  - Chuẩn hóa Unicode NFC (loại bỏ hoàn toàn lỗi vỡ dấu thanh tổ hợp tiếng Việt).
  - Chuẩn hóa khoảng trắng dấu câu (không khoảng trắng trước `, . ; : ! ?`, đúng 1 khoảng trắng sau dấu câu).
  - Ôm sát ngoặc đơn `( text )` ➔ `(text)` và ngoặc kép `“ quote ”` ➔ `“quote”`.
  - Chuẩn hóa En-dash (`–`) cho dải niên độ/số liệu: `2020-2026` ➔ `2020 – 2026`.
  - `sanitize_vietnamese_typography(doc)` duyệt đệ quy toàn bộ đoạn văn, bảng biểu, headers/footers.
- **Chuẩn Hóa In Ấn Bảng Tính Excel (`ERR_XLSX_008: Print-Ready Page Setup`)**:
  - `core/xlsx/writer.py` & `xlsx_writer.py`: Hàm `apply_worksheet_print_setup()` và `UniversalExcelEngine.apply_print_setup()`.
  - Thiết lập `fitToPage = True`, `fitToWidth = 1`, `fitToHeight = 0` (ngăn chặn triệt để hiện tượng vỡ bảng và tràn cột sang trang ngang).
  - Tự động xoay Landscape nếu số cột > 7, Portrait nếu $\le 7$.
  - Tự động phát hiện dòng Header qua Semantic Anchors và kích hoạt `ws.print_title_rows` lặp lại tiêu đề trên mọi trang in.
  - Tích hợp kiểm định và sửa chữa không phá hủy trong `tools/unified_qa_diagnostic.py`.
- **Bộ Công Cụ PDF Hàng Ngày (Everyday PDF Toolkit)**:
  - `core/converter/pdf_toolkit.py` & root facade `pdf_toolkit.py`:
    - `merge_pdfs`: Gộp tuần tự danh sách tệp PDF.
    - `split_pdf`: Tách PDF thành từng trang đơn lẻ hoặc theo dải trang (`1-3, 4-5`).
    - `rotate_and_clean_pdf`: Xoay trang theo góc (90°, 180°, 270°) và nhận diện/loại bỏ trang trắng.
    - `stamp_watermark_pdf`: Đóng dấu chìm watermark bán trong suốt, tự động dò tìm và nhúng TrueType font hệ thống hỗ trợ tiếng Việt Unicode 100%.
    - `compress_pdf`: Tối ưu hóa xref, deflation và dọn dẹp rác bộ nhớ giảm dung lượng PDF.
- **Mở Rộng Giao Tiếp & Giao Diện (CLI, MCP, Web REST)**:
  - CLI: Bổ sung các lệnh `docx-apply-preset`, `docx-sanitize-vietnamese`, `pdf-tools` trong `ai_tools_cli.py` và `cli/ai_tools.py`.
  - Model Context Protocol: Đăng ký công cụ `docx_apply_preset` và `pdf_quick_tools` trong `server/mcp_server.py`.
  - Web API REST: Thêm endpoints `GET /api/presets`, `POST /api/docx/preset`, `POST /api/pdf/tools`, `POST /api/xlsx/print-setup` trong `server/app.py`.
- **Bộ Kiểm Thử Chất Lượng Nâng Cấp**:
  - Tạo mới `tests/test_nd30_preset.py` (5 tests), `tests/test_xlsx_print_setup.py` (5 tests), `tests/test_pdf_toolkit.py` (5 tests).
  - Mở rộng tổng số bài kiểm thử tự động lên **145 passed tests (100% Pass Rate)**.

### Phiên Bản 3.4.0 (Phiên Bản Nền Tảng — OpenXML List & Numbering Engine + Unified Diagram Bridge + 108 Test Suites)

- **Động cơ Quản lý Danh sách Độc lập (`docx_lists.py`)**:
  - Đăng ký cấu trúc OpenXML `abstractNum` chuẩn ECMA-376 (ID 2001 cho số thứ tự 3 cấp `1.` -> `a.` -> `i.`; ID 2002 cho bullet 3 cấp `•` -> `○` -> `■`).
  - Cấp phát `numId` động độc lập kèm `<w:startOverride w:val="1"/>`, tự động reset danh sách về 1 khi bắt đầu mục mới.
  - **Cơ chế Smart Continuation**: Duy trì liên tục số thứ tự cấp cha ngay cả khi có ghi chú hoặc sub-items xen kẽ.
  - **Dynamic Native Word Numbering**: Khi mở tài liệu trong Word, nhấn Enter sẽ tự động nhảy số tiếp theo thay vì văn bản tĩnh.
  - **Task Lists Checkbox**: Chuyển đổi mượt mà `- [ ]` sang `☐` (ballot box) và `- [x]` / `* [X]` sang `☑` (checked box) in đậm.
  - **Hanging Indentation Invariants**: Áp dụng chuẩn thụt lề dxa `<w:ind w:left="..." w:hanging="360"/>` (cấp 0: 720, cấp 1: 1440, cấp 2: 2160).
  - **Strict Guard**: Tuyệt đối không tự ý sinh số thứ tự hoặc bullet cho các đoạn văn thông thường.
- **Cơ chế Sinh Sơ Đồ Đa Định Dạng Thống Nhất (`core/diagrams/bridge.py` & `diagram_bridge.py`)**:
  - Hợp nhất 4 động cơ đồ họa (Mermaid, PlantUML, Draw.io XML, Canvas Spec) qua giao diện chung.
  - Biên dịch trực tiếp khối mã sơ đồ fenced trong Markdown (` ```mermaid `, ` ```plantuml `, ` ```drawio `, ` ```canvas `, ` ```spec `) thành hình ảnh PNG chất lượng cao nhúng vào DOCX, PPTX và PDF.
  - Hỗ trợ cú pháp liên kết `![Caption](spec.json)` tự động dò tìm và render spec đồ họa thành ảnh tương ứng.
  - Khóa tỷ lệ khung hình chuẩn A4 (`ERR_DOCX_005`: $W \le 14\text{cm}, H \le 18\text{cm}$) và gắn chú thích in nghiêng $9.5\text{pt}$ căn giữa.
  - Bộ nhớ đệm Content-Hash Caching (MD5) chống render trùng lặp, tăng tốc tối đa khi xử lý tài liệu lớn.
- **Tích hợp sâu vào `markdown_converter.py` & `docx_writer.py`**:
  - `markdown_converter.py`: Tích hợp `ListContextTracker` nhận diện thụt đầu dòng; tự động reset danh sách khi gặp tiêu đề `#`, code blocks, ảnh, bảng biểu, ngắt trang, hoặc văn bản thường.
  - **Hỗ trợ Danh sách trong Bảng (Table Cell Lists)**: Phân giải các dòng ngắt `<br>` hoặc `\n` trong ô bảng biểu thành các đoạn danh sách chuẩn OpenXML, giữ vững quy tắc *The Last Paragraph Rule* (`ERR_DOCX_001`).
  - `docx_writer.py`: Hỗ trợ trường `list_type`, `list_level`, `list_restart`, `is_checked` trong paragraph AST và cell paragraphs.
- **Mở Rộng Test Suites Lên 108 Bài Kiểm Thử (100% Pass Rate)**:
  - Tạo mới `tests/test_docx_lists.py` (22 bài test chuyên sâu cho OpenXML list engine).
  - Tạo mới `tests/test_docx_extended.py` (25 bài test mở rộng kiểm tra các bất biến bố cục, màu sắc, bảng biểu, lề trang, Math, và template patching).
  - Tổng số bài test đạt **108 bài kiểm thử tự động**, đạt tỷ lệ đạt 108/108 (100% Pass Rate).

### Phiên Bản 3.3.0 (End-User Suite, Storage & Diagram Precision)

- **Tích hợp SQLite Storage Layer (`db_manager.py`)**:
  - Tự động ghi nhận lịch sử các tác vụ chuyển đổi tệp: `convert`, `docx_to_pptx`, `pdf_to_pptx`, `diagram_render`, `math_export`.
  - Database được đặt tại `.web_outputs/studio_history.db` (được `.gitignore` bảo vệ, zero nguy cơ rò rỉ dữ liệu lên Git).
  - Cung cấp trọn bộ CRUD: `record_history`, `get_recent_history`, `delete_history_item`, `clear_history`.
- **Slide-out History Drawer trên Giao Diện Web**:
  - Bổ sung nút "Lịch Sử" kèm badge số lượng tệp xử lý trên Header.
  - Ngăn kéo trượt (Slide-out Drawer) với hiệu ứng kính mờ (glassmorphism), hỗ trợ 1-click tải lại file hoặc xóa từng mục/xóa sạch lịch sử.
- **Xây dựng Math Studio & Equation Lab**:
  - Giao diện trực quan cho phép soạn thảo công thức toán học LaTeX với palette ký hiệu nhanh ($\alpha, \beta, \omega, \Delta, \approx, \le, \ge, \pm, \frac{a}{b}, \sqrt{x}, x^2, v_{ref}$).
  - Cung cấp sẵn các bộ mẫu công thức kinh điển (Động học Robot, Vật lý/Điện áp, Giải tích giới hạn, Hình học).
  - Trình xem trước thời gian thực (Live Preview) phân giải phân số, căn thức, chỉ số trên/dưới.
  - 1-click xuất tệp Word DOCX chuẩn OMML và OpenXML qua endpoint `/api/math/export`.
- **Tối ưu hóa & Khắc phục Triệt để Engine Sơ Đồ Mermaid.js**:
  - **Triệt tiêu lỗi dẹt khung hình (Anti-Pancake Aspect Ratio)**: Gỡ bỏ triệt để cấu hình hardcode `"width": 2048` tại cấp root trong `clean_modern.json` và `enterprise.json`, giúp Mermaid CLI tự động tính toán bounding box chính xác theo chiều cao thực của lifelines thay vì nén dẹt sơ đồ xuống dải mỏng 90px (tỷ lệ dị dạng 17:1).
  - **Chuẩn hóa Typography & Inter Font**: Chuyển đổi toàn bộ phông chữ sơ đồ sang font sans-serif hiện đại `Inter, system-ui, -apple-system`, thay thế font monospace `JetBrains Mono` thô rộng, giúp các hộp actor thu gọn thanh thoát và sắc nét hơn.
  - **Ngắt dòng nhãn hành động (Multi-line Action Wrapping)**: Áp dụng chuẩn [Rule 8 & 9](file:///d:/New%20folder%20%284%29/antigravity-doc-handler-main/.agents/rules/rule_technical_diagram_standards.md) chèn thẻ `<br/>` cho tất cả nhãn dài (>20 ký tự), phục hồi tỷ lệ khung hình chuẩn vàng **1.57 : 1** (`1888 × 1204 px`) hoàn hảo cho in ấn A4 và slide 16:9.
  - **Cải tiến Preview UX & Vite Watcher**: Đổi mặc định sau render sang chế độ `Khớp màn hình` (`mode-fit`) để người dùng có cái nhìn bao quát ngay lập tức; đồng thời cấu hình `server.watch.ignored` trong `vite.config.js` loại trừ các thư mục `.web_outputs/`, `diagram_assets/` nhằm loại bỏ triệt để hiện tượng trình duyệt tự reload toàn trang khi render ảnh.
- **Bổ sung kiểm thử `tests/test_history_and_db.py`**:
  - Kiểm tra toàn diện hoạt động của SQLite CRUD và các HTTP endpoints.
  - Nâng tổng số test case toàn dự án lên **58 tests (100% Passed)**.

### Phiên Bản 3.2.0

- **Bổ sung Native Math Expression Engine cho Word DOCX (`docx_math.py`)**:
  - Xây dựng bộ Lexer & Tokenizer phân tích biểu thức LaTeX toán học.
  - Chuyển đổi linh hoạt giữa OpenXML Multi-Run (cho `$ ... $`) và OMML Office Math (cho `$$ ... $$` và phân số `\frac{a}{b}`).
  - Biến số tự động in nghiêng (`<w:i/>`), text và đơn vị đo lường đứng thẳng (`<w:i w:val="0"/>`), chỉ số dưới/trên dùng thẻ OpenXML `<w:vertAlign/>`.
- **Tích hợp sâu vào Core DOCX & Markdown**:
  - `docx_writer.py`: Tự động phát hiện và render công thức toán học trong đoạn văn, run-level data, và toàn bộ cell của bảng biểu.
  - `markdown_converter.py`: Trình biên dịch Markdown sang DOCX tự động nhận diện cú pháp toán inline và căn giữa các khối phương trình toán học block.
- **Bổ sung kiểm thử `tests/test_docx_math.py`**:
  - Đạt 10/10 bài kiểm thử đơn vị và tích hợp.
  - Xác thực qua Microsoft Word COM Automation (mở tài liệu ở chế độ headless không sinh bất kỳ hộp thoại cảnh báo hay lỗi cấu trúc).
- **Nâng tổng số test case toàn dự án lên 56 tests (100% Passed)**.

### Phiên Bản 3.1.0

- **Bổ sung Native DrawingML Math Engine cho PowerPoint (`pptx_math.py`)**:
  - Xây dựng bộ token hóa biểu thức toán cho slide thuyết trình.
  - Ứng dụng native DrawingML Subscript/Superscript thông qua thuộc tính baseline XML.
- **Hoàn thiện bộ bất biến PowerPoint Presentation (PPTX_INV_01 → PPTX_INV_13)**:
  - Khóa tỷ lệ khung hình 16:9 Widescreen (`PPTX_INV_01`).
  - Thiết lập Typography thuần đen `#000000` mặc định (`PPTX_INV_10`).
  - Đảm bảo quyền kiểm soát màu sắc và định dạng run-level (`PPTX_INV_09`).
  - Dọn dẹp triệt để AlternateContent ghost shapes (`PPTX_INV_13`).

### Phiên Bản 3.0.0

- **Phát triển Universal Excel Engine (`xlsx_writer.py`)**:
  - Cơ chế Native openpyxl giữ nguyên các đối tượng đồ họa DrawingML trên Sheet bìa (`ERR_XLSX_006`).
  - Thuật toán tịnh tiến công thức động qua Regular Expression (`ERR_XLSX_002`).
  - Sao chép toàn bộ định dạng từ dòng dữ liệu mẫu (Prototype Row Style Cloning `ERR_XLSX_001`).
  - Gán định dạng chuỗi `@` cho các cột mã định danh (`ERR_XLSX_007`).
- **Phát triển Native Draw.io XML Engine (`mxgraph_engine.py`)**:
  - Tuân thủ 20 nguyên tắc bất biến mxGraph (`MX_INV_01` → `MX_INV_20`).
  - Đi dây trực giao vuông góc (Orthogonal Perimeter Routing), cổng kết nối chu vi tỷ lệ vi phân, nhãn dây có mask trắng ôm khít chống đè chữ.

### Phiên Bản 2.0.0

- **Decoupled Architecture**: Tách rời tệp nội dung Markdown và stylesheet YAML.
- **OpenXML Table Repair Pipeline**: Tự động sửa lỗi tràn bảng Word bằng `<w:cantSplit/>` và `<w:tblHeader/>`.
- **Diagram Studio**: Tích hợp PlantUML cục bộ (với thư viện C4 nội bộ không phụ thuộc internet) và Mermaid pastel.

### Phiên Bản 1.0.0 (Bản Cơ Sở)

- Chuyển đổi cơ bản PDF sang DOCX và ngược lại qua `pdf2docx` và `pymupdf`.
- Chưa có nhúng ảnh thực tế, bảng biểu sơ khai, không hỗ trợ công thức toán học hoặc trình diễn slide.

---

## 3. Danh Mục Các Tiêu Chuẩn Kỹ Thuật (Engineering Invariants)

Dự án áp dụng nghiêm ngặt các bộ quy chuẩn bất biến sau trong toàn bộ mã nguồn:

### Bộ Tiêu Chuẩn Word OpenXML (DOCX)

- `ERR_DOCX_001 (The Last Paragraph Rule)`: Mọi cell bảng (`<w:tc>`) bắt buộc phải kết thúc bằng tối thiểu một thẻ `<w:p>`.
- `ERR_DOCX_002 (Run Text Overwrite)`: Thao tác nội dung thông qua danh sách runs, không gán đè trực tiếp text làm mất định dạng.
- `ERR_DOCX_003 (Multi-Page Table Flags)`: Bảng nhiều trang bắt buộc có `<w:cantSplit/>` và `<w:tblHeader/>`.
- `ERR_DOCX_005 (Printable Margin Overflow)`: Chiều rộng hình ảnh luôn được khóa tỉ lệ và $\le$ chiều rộng vùng in khả dụng của trang A4.

### Bộ Tiêu Chuẩn PowerPoint DrawingML (PPTX)

- `PPTX_INV_01`: Slide master mặc định xuất tỷ lệ 16:9 (`1280 x 720 pt`).
- `PPTX_INV_09`: Toàn bộ thuộc tính phông chữ, in đậm và màu sắc phải đặt ở `<a:rPr>`, nghiêm cấm khóa chết ở `<a:defRPr>`.
- `PPTX_INV_10`: Mọi văn bản con, card header và số trang mặc định dùng đen thuần `#000000`, trao toàn quyền đổi màu trên Ribbon.
- `PPTX_INV_12`: Ký hiệu toán học/vật lý dùng Native DrawingML Subscript (`baseline="-25000"`), biến in nghiêng, đơn vị đứng thẳng.
- `PPTX_INV_13`: Duyệt cây hình học dọn sạch các khối `<mc:AlternateContent>` cũ nằm ngầm để tránh ghost data.

### Bộ Tiêu Chuẩn Bảng Tính Excel (XLSX)

- `ERR_XLSX_001`: Luôn clone 100% style từ dòng dữ liệu đại diện trong template sang dòng mới chèn vào.
- `ERR_XLSX_002`: Bóc tách dải ô tham chiếu công thức bằng Regex và tịnh tiến động khi mở rộng dòng.
- `ERR_XLSX_006`: Bảo toàn 100% DrawingML (ảnh, logo, shape) bằng cách load template gốc trực tiếp qua openpyxl.

---

## 4. Báo Cáo Kiểm Định Chất Lượng (Quality Verification)

- **Tổng số ca kiểm thử**: 440 bài pytest tự động (`tests/`) + 4 bài Playwright E2E (`e2e/`).
- **Trạng thái thực thi**: 438 passed, 2 skipped (**100% Pass Rate** các ca thực thi được; 2 ca tại `tests/test_pdf_table_matrix_stitching.py` skip khi thiếu tệp PDF mẫu ngoài tùy chọn trong `.web_uploads/`) + 4/4 Playwright E2E passed trên Microsoft Edge.
- **Môi trường xác nhận**:
  - Python 3.10, 3.11, 3.12, 3.14 (Windows 64-bit).
  - Microsoft Word COM Automation (Kiểm tra mở tài liệu không lỗi, 0 repair warnings).
  - Microsoft PowerPoint Automation (Kiểm tra kết xuất slide, 0 warning dialogs).

---

## 5. Hướng Dẫn Sử Dụng Nhanh Qua CLI

```bash
# 1. Chuyển đổi Markdown sang Word DOCX (Hỗ trợ công thức toán $...$ và $$...$$)
python ai_tools_cli.py convert document.md -t docx --style doc.style.yaml

# 2. Tạo bài thuyết trình PowerPoint 16:9 từ tệp JSON Spec
python ai_tools_cli.py pptx-build slide_spec.json -o presentation.pptx

# 3. Xuất ảnh preview các slide PowerPoint để kiểm định
python ai_tools_cli.py pptx-preview presentation.pptx -o ./previews/ --slides 1,2,3

# 4. Render sơ đồ kỹ thuật đa Engine (Draw.io / PlantUML / Mermaid / Canvas)
python ai_tools_cli.py diagram-render spec.json -o diagram.png

# 5. Khởi chạy giao diện Desktop Studio (Tkinter)
python main.py
```
