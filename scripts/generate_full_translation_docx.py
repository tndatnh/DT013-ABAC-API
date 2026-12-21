import os
import sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def create_full_translation_docx(output_paths):
    doc = docx.Document()

    # Page Margins (1 inch)
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    # Base Styles
    normal_style = doc.styles['Normal']
    normal_font = normal_style.font
    normal_font.name = 'Times New Roman'
    normal_font.size = Pt(12)
    normal_font.color.rgb = RGBColor(30, 30, 30)

    # Helper Functions
    def add_title(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(17)
        run.font.bold = True
        run.font.color.rgb = RGBColor(16, 44, 87)
        return p

    def add_subtitle(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(12)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(13)
        run.font.italic = True
        run.font.color.rgb = RGBColor(53, 95, 142)
        return p

    def add_meta(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(10.5)
        run.font.color.rgb = RGBColor(80, 80, 80)
        return p

    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(16, 44, 87)
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(13)
        run.font.bold = True
        run.font.color.rgb = RGBColor(30, 70, 120)
        return p

    def add_h3(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        run.font.color.rgb = RGBColor(40, 40, 40)
        return p

    def add_p(text, bold_prefix=None, italic=False):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(6)
        if bold_prefix:
            run_b = p.add_run(bold_prefix)
            run_b.font.name = 'Times New Roman'
            run_b.font.size = Pt(12)
            run_b.font.bold = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.italic = italic
        return p

    def add_bullet(text, bold_prefix=None):
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(4)
        if bold_prefix:
            run_b = p.add_run(bold_prefix)
            run_b.font.name = 'Times New Roman'
            run_b.font.size = Pt(12)
            run_b.font.bold = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        return p

    def add_callout(text, title=None):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.4)
        p.paragraph_format.right_indent = Inches(0.2)
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(6)
        if title:
            r_t = p.add_run(f"[{title}] ")
            r_t.font.name = 'Times New Roman'
            r_t.font.size = Pt(11)
            r_t.font.bold = True
            r_t.font.color.rgb = RGBColor(16, 44, 87)
        r = p.add_run(text)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(11)
        r.font.italic = True
        r.font.color.rgb = RGBColor(50, 50, 50)
        return p

    def add_table_data(headers, rows):
        table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
        table.style = 'Table Grid'
        # Header Row
        hdr_cells = table.rows[0].cells
        for idx, title in enumerate(headers):
            hdr_cells[idx].text = title
            set_cell_margins(hdr_cells[idx])
            for p in hdr_cells[idx].paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    run.font.bold = True
                    run.font.size = Pt(10.5)
        # Data Rows
        for r_idx, row in enumerate(rows):
            row_cells = table.rows[r_idx + 1].cells
            for c_idx, val in enumerate(row):
                row_cells[c_idx].text = str(val)
                set_cell_margins(row_cells[c_idx])
                for p in row_cells[c_idx].paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(10.5)
        doc.add_paragraph() # Spacing

    # ==========================
    # 1. HEADER & METADATA
    # ==========================
    add_title("PHÒNG NGỪA TỘI PHẠM TÌNH HUỐNG TRONG BẢO MẬT QUY TRÌNH NGHIỆP VỤ: THÁCH THỨC VÀ CƠ HỘI")
    add_subtitle("Situational Crime Prevention for Securing Business Processes: Challenges and Opportunities")
    
    add_meta("Tác giả: Cheng Miao¹, Heemeng Ho², Elinor Tsen¹, John Gilmour³, Ryan K. L. Ko¹")
    add_meta("¹ UQ Cyber Research Centre, School of EECS, The University of Queensland, Brisbane, Australia")
    add_meta("² ICT Cluster, Singapore Institute of Technology, Singapore")
    add_meta("³ School of Social Science, The University of Queensland, Brisbane, Australia")
    add_meta("Tạp chí: Journal of Cybersecurity (Oxford University Press), Tập 12, Số 1, 2026, Trang 1–20")
    add_meta("DOI: 10.1093/cybsec/tyag018 | Bài báo tổng thuật (Review Article)")

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # ==========================
    # 2. ABSTRACT & KEYWORDS
    # ==========================
    add_h2("TÓM TẮT (ABSTRACT)")
    add_p("Mặc dù mô hình 'Con người – Quy trình – Công nghệ' (People–Process–Technology: PPT) được áp dụng rộng rãi trong an toàn thông tin doanh nghiệp, các nghiên cứu tập trung vào việc tái thiết kế quy trình (re-engineering processes) nhằm chủ động phòng ngừa tội phạm mạng vẫn còn rất hạn chế. Trong khi Quản lý Quy trình Nghiệp vụ (Business Process Management: BPM) theo truyền thống chỉ tập trung vào việc nâng cao hiệu quả và tính kinh tế của quy trình, việc tích hợp các phương pháp luận tội phạm học mở ra cơ hội to lớn để giải quyết các rủi ro tội phạm mạng tiềm ẩn sâu bên trong các quy trình của tổ chức.", bold_prefix="Tóm tắt: ")
    add_p("Các khung lý thuyết tội phạm học, cụ thể là Phân tích Kịch bản Tội phạm (Crime Script Analysis: CSA) và Phòng ngừa Tội phạm Tình huống (Situational Crime Prevention: SCP), hứa hẹn mang lại những hiểu biết giá trị trong việc phân tích cách thức tội phạm phát triển bên trong các quy trình và cung cấp cơ sở để thiết kế các biện pháp can thiệp nhằm triệt tiêu cơ hội phạm tội. Tuy nhiên, việc áp dụng các khung lý thuyết này vào môi trường quy trình nghiệp vụ vẫn còn là một vùng đất chưa được khai phá đầy đủ.")
    add_p("Bài báo này thực hiện một cuộc tổng thuật tài liệu hệ thống (Systematic Literature Review: SLR) nhằm kiểm tra các nghiên cứu hiện tại thông qua lăng kính của mô hình PPT. Kết quả cho thấy một khoảng trống nghiên cứu rõ rệt: hầu hết các nghiên cứu hiện nay tập trung áp đảo vào các biện pháp kiểm soát kỹ thuật, trong khi thiếu hụt các chiến lược tích hợp lấy con người làm trọng tâm và đặc biệt là thiếu vắng các phương pháp tiếp cận lấy quy trình làm trung tâm để tái thiết kế các quy trình dễ bị tổn thương.")
    add_p("Để giải quyết khoảng trống này, nhóm tác giả đề xuất mô hình 'Phòng ngừa Tội phạm Mạng cho Quy trình Nghiệp vụ' (Cybercrime Prevention for Business Processes: CP4BP) nhằm hệ thống hóa việc sử dụng CSA và SCP trong việc tái thiết kế các quy trình dễ tổn thương của tổ chức. Cuối cùng, bài báo thảo luận về các cơ hội nghiên cứu tương lai mà mô hình này mang lại, bao gồm nâng cao nhận thức của các bên liên quan, thu hẹp khoảng cách hợp tác liên ngành và thúc đẩy khả năng phòng thủ kinh tế-xã hội-kỹ thuật toàn diện.")
    add_p("Tội phạm mạng (Cybercrime); Phòng ngừa tội phạm tình huống (Situational Crime Prevention - SCP); Phân tích kịch bản tội phạm (Crime Script Analysis - CSA); Quản lý quy trình nghiệp vụ (Business Process Management - BPM); Mô hình Con người - Quy trình - Công nghệ (People–Process–Technology - PPT); Khả năng chống chịu mạng (Cyber-resilience).", bold_prefix="Từ khóa: ", italic=True)

    # ==========================
    # 3. 1. GIỚI THIỆU (INTRODUCTION)
    # ==========================
    add_h1("1. GIỚI THIỆU (INTRODUCTION)")
    add_p("Các quy trình nghiệp vụ (Business Processes) là 'hệ thần kinh' vận hành của mọi tổ chức hiện đại, giúp kết nối nhân sự, dữ liệu và công nghệ để đạt được các mục tiêu kinh doanh. Tuy nhiên, sự phụ thuộc ngày càng lớn vào công nghệ thông tin đã khiến các quy trình nghiệp vụ trở thành mục tiêu béo bở cho các cuộc tấn công mạng tinh vi.")
    add_p("Tội phạm mạng không còn chỉ đơn thuần là việc hacker tìm kiếm lỗ hổng tràn bộ đệm hay lây nhiễm mã độc ngẫu nhiên, mà đã chuyển hướng mạnh mẽ sang hình thức Thỏa hiệp Quy trình Nghiệp vụ (Business Process Compromise: BPC). Trong các cuộc tấn công BPC, kẻ gian lận nghiên cứu kỹ lưỡng logic của các quy trình nghiệp vụ (như quy trình thanh toán, phê duyệt hóa đơn, quản lý nhà cung cấp hoặc chấm công) để luồn lách qua các chốt kiểm soát mà không kích hoạt các cảnh báo bảo mật truyền thống.")
    add_p("Những sự cố chấn động toàn cầu trong những năm gần đây đã minh chứng rõ rệt cho hiểm họa này:")
    add_bullet("Kẻ tấn công không cần phá vỡ giao thức SWIFT, mà xâm nhập vào hệ thống mạng nội bộ, theo dõi quy trình chuyển tiền của nhân viên ngân hàng và tạo ra các lệnh chuyển tiền giả mạo vào đúng ngày nghỉ cuối tuần, chiếm đoạt thành công 81 triệu USD.", bold_prefix="Vụ cướp Ngân hàng Trung ương Bangladesh (2016): ")
    add_bullet("Vụ tấn công ransomware vào hệ thống quản lý thanh toán khiến hãng phải ngừng hoạt động toàn bộ đường ống dẫn nhiên liệu lớn nhất nước Mỹ do lo ngại rủi ro gian lận hóa đơn.", bold_prefix="Sự cố Colonial Pipeline (2021): ")
    add_bullet("Các cuộc tấn công lừa đảo qua thư điện tử doanh nghiệp (Business Email Compromise: BEC) và gian lận nhân viên 'ma' (ghost employees), nơi kẻ nội gián lợi dụng thẩm quyền để sửa đổi thông tin tài khoản ngân hàng trong quy trình kế toán.", bold_prefix="Gian lận nội bộ và lừa đảo BEC: ")
    add_p("Theo truyền thống, an toàn thông tin doanh nghiệp được tiếp cận theo mô hình Con người – Quy trình – Công nghệ (PPT). Tuy nhiên, trên thực tế, các doanh nghiệp và giới nghiên cứu thường đầu tư quá mức vào trụ cột Công nghệ (Technology - như cài đặt tường lửa, hệ thống EDR, SIEM), trong khi trụ cột Quy trình (Process) và Con người (People) lại bị tách rời. Quy trình nghiệp vụ vốn là một hệ thống kinh tế-xã hội-kỹ thuật (socio-technical system); nếu chỉ bảo vệ bằng công nghệ mà bỏ qua các lỗ hổng logic quy trình và yếu tố hành vi con người thì không thể ngăn chặn tội phạm mạng một cách bền vững.")
    add_p("Để giải quyết bài toán này, bài báo đặt ra câu hỏi nghiên cứu chính (Primary Research Question):")
    add_callout("Làm thế nào để việc tái thiết kế quy trình nghiệp vụ dựa trên lý thuyết tội phạm học (cụ thể là CSA và SCP) có thể đóng góp vào việc ngăn ngừa cơ hội tội phạm mạng trong tổ chức?", title="CÂU HỎI NGHIÊN CỨU CHÍNH")
    add_p("Để trả lời câu hỏi chính, bài báo chia thành 3 câu hỏi phụ (Sub-questions):")
    add_bullet("Các tài liệu nghiên cứu hiện nay khái niệm hóa việc phòng ngừa tội phạm mạng từ góc nhìn mô hình PPT liên quan đến quy trình nghiệp vụ như thế nào?", bold_prefix="RQ1: ")
    add_bullet("Những khoảng trống nào đang tồn tại trong việc phòng ngừa tội phạm mạng bên trong quy trình nghiệp vụ, đặc biệt là khía cạnh tích hợp lấy quy trình làm trung tâm và lấy con người làm trọng tâm?", bold_prefix="RQ2: ")
    add_bullet("Làm thế nào để giải quyết những khoảng trống này bằng cách áp dụng Phân tích Kịch bản Tội phạm (CSA) và Phòng ngừa Tội phạm Tình huống (SCP) nhằm tái thiết kế quy trình nghiệp vụ?", bold_prefix="RQ3: ")

    # ==========================
    # 4. 2. BỐI CẢNH (BACKGROUND)
    # ==========================
    add_h1("2. BỐI CẢNH LÝ THUYẾT (BACKGROUND)")
    
    add_h2("2.1. Mô hình Con người, Quy trình và Công nghệ (The PPT Model)")
    add_p("Mô hình PPT khẳng định rằng hiệu quả hoạt động và an toàn của một tổ chức chỉ đạt được khi có sự hài hòa giữa 3 thành tố:")
    add_bullet("Bao gồm nhân viên, quản lý, đối tác và khách hàng – những người trực tiếp vận hành hoặc tương tác với quy trình. Yếu tố con người thường chịu ảnh hưởng bởi nhận thức, thói quen, sự tiện lợi và cả động cơ cá nhân.", bold_prefix="Con người (People): ")
    add_bullet("Cấu trúc logic gồm các chuỗi nhiệm vụ, quy định, chính sách và luồng công việc (workflows) nhằm chuyển đổi đầu vào thành kết quả mong muốn.", bold_prefix="Quy trình (Process): ")
    add_bullet("Các hệ thống phần mềm, cơ sở dữ liệu, mạng máy tính và công cụ hỗ trợ con người thực thi quy trình nhanh chóng và chính xác.", bold_prefix="Công nghệ (Technology): ")
    add_p("Nếu chỉ tập trung vào công nghệ (ví dụ: áp dụng xác thực đa yếu tố MFA), nhưng quy trình lại cho phép nhân viên bỏ qua xác thực bằng 'quy tắc ngoại lệ' bằng miệng, thì rào cản công nghệ hoàn toàn bị vô hiệu hóa.")

    add_h2("2.2. Quản lý Quy trình Nghiệp vụ (Business Process Management - BPM)")
    add_p("BPM là một phương pháp quản trị có cấu trúc nhằm phân tích, mô hình hóa, đo lường, tối ưu hóa và quản trị các quy trình kinh doanh. Trong lịch sử, Tái thiết kế Quy trình Nghiệp vụ (Business Process Re-engineering: BPR) do Michael Hammer và James Champy khởi xướng đã tập trung triệt để vào việc cắt giảm bước trung gian nhằm tăng tốc độ và giảm chi phí.")
    add_p("Tuy nhiên, việc quá chú trọng vào hiệu quả kinh tế vô tình loại bỏ các bước kiểm tra chéo (checks and balances), vô hiệu hóa nguyên tắc phân tách nhiệm vụ (Separation of Duties), tạo ra những khoảng trống bảo mật chết người mà tội phạm mạng có thể dễ dàng khai thác.")

    add_h2("2.3. Tội phạm mạng và Thỏa hiệp Quy trình Nghiệp vụ (BPC)")
    add_p("Gordon và Ford (2006) định nghĩa tội phạm mạng là mọi hành vi phạm pháp có sử dụng máy tính, mạng máy tính hoặc thiết bị phần cứng để hỗ trợ hoặc thực hiện hành vi. Khi tội phạm mạng xâm nhập vào các quy trình cốt lõi của doanh nghiệp, nó trở thành Thỏa hiệp Quy trình Nghiệp vụ (BPC).")
    add_p("Không giống như các cuộc tấn công DDoS (làm sập hệ thống) hay Ransomware (mã hóa tống tiền) gây ồn ào, tấn công BPC diễn ra âm thầm. Kẻ tấn công biến quy trình hợp pháp của doanh nghiệp thành công cụ phục vụ mục đích phi pháp của chúng.")

    add_h2("2.4. Lý thuyết Tội phạm học Tình huống: SCP và CSA")
    add_p("Thay vì cố gắng tìm hiểu 'tâm lý tội phạm' hay 'cải tạo kẻ phạm tội' (vốn bất khả thi trên không gian mạng ẩn danh), Tội phạm học Tình huống (Situational Criminology) dựa trên hai lý thuyết nền tảng:")
    add_bullet("Khẳng định tội phạm xảy ra khi có sự hội tụ đồng thời trong không gian và thời gian của 3 yếu tố: (1) Kẻ phạm tội có động cơ; (2) Mục tiêu phù hợp/hấp dẫn; và (3) Sự vắng mặt của người bảo vệ có năng lực (capable guardian).", bold_prefix="1. Lý thuyết Hoạt động Thường nhật (Routine Activity Theory - Cohen & Felson, 1979): ")
    add_bullet("Cho rằng tội phạm là những tác nhân duy lý có giới hạn (bounded rationality), luôn cân nhắc giữa công sức bỏ ra, nguy cơ bị phát hiện và lợi ích thu được trước khi hành động.", bold_prefix="2. Lý thuyết Lựa chọn Hợp lý (Rational Choice Theory - Cornish & Clarke, 1986): ")

    add_h3("Phòng ngừa Tội phạm Tình huống (Situational Crime Prevention - SCP)")
    add_p("Do Ronald V. Clarke khởi xướng, SCP tập trung vào việc thay đổi môi trường trực tiếp xung quanh mục tiêu để triệt tiêu cơ hội phạm tội. SCP đề xuất 25 kỹ thuật phòng ngừa thuộc 5 nhóm chiến lược lớn:")
    
    headers_scp = ["Chiến lược SCP", "Mục tiêu tình huống", "Kỹ thuật tiêu biểu trong không gian mạng / quy trình"]
    rows_scp = [
        ["1. Tăng độ khó\n(Increase Effort)", "Làm cho việc thực hiện hành vi phạm tội trở nên vất vả, khó khăn hơn", "Củng cố mục tiêu (Harden targets), Kiểm soát cửa ngõ/lối vào (Control access to facilities), Chệch hướng kẻ tấn công (Deflect offenders)"],
        ["2. Tăng rủi ro\n(Increase Risks)", "Làm cho kẻ phạm tội sợ bị phát hiện, bắt giữ hoặc ghi nhận dấu vết", "Mở rộng giám sát chính thức (Strengthen surveillance), Giảm tính ẩn danh (Reduce anonymity), Giám sát của nhân viên (Utilize place managers)"],
        ["3. Giảm phần thưởng\n(Reduce Rewards)", "Làm cho thành quả phạm tội trở nên vô giá trị hoặc khó tẩu tán", "Tước đoạt mục tiêu (Conceal targets), Tước bỏ lợi ích (Deny benefits - ví dụ mã hóa dữ liệu), Làm gián đoạn thị trường (Disrupt markets)"],
        ["4. Giảm khiêu khích\n(Reduce Provocations)", "Giảm bớt sự ức chế, áp lực hoặc mâu thuẫn nội bộ thúc đẩy phạm tội", "Giảm thiểu thất vọng và căng thẳng (Reduce frustration and stress), Tránh khiêu khích (Avoid disputes), Trung hòa áp lực đồng nghiệp"],
        ["5. Loại bỏ lý do bao biện\n(Remove Excuses)", "Triệt tiêu các lý do ngụy biện đạo đức của kẻ phạm tội (ví dụ: 'tôi không biết')", "Thiết lập quy tắc rõ ràng (Set rules), Bắt buộc thông báo tuân thủ (Alert conscience), Hỗ trợ việc tuân thủ quy tắc (Assist compliance)"]
    ]
    add_table_data(headers_scp, rows_scp)

    add_h3("Phân tích Kịch bản Tội phạm (Crime Script Analysis - CSA)")
    add_p("Pioneered by Derek Cornish (1994), CSA là phương pháp mượn từ tâm lý học nhận thức, phân rã một hành vi tội phạm phức tạp thành một chuỗi kịch bản tuần tự theo thời gian:")
    add_bullet("Tìm kiếm mục tiêu, thu thập thông tin, chuẩn bị công cụ/tài khoản.", bold_prefix="1. Giai đoạn Chuẩn bị (Preparation): ")
    add_bullet("Đăng nhập vào hệ thống, tiếp cận vị trí hoặc thiết lập quyền truy cập.", bold_prefix="2. Giai đoạn Tiền điều kiện (Pre-condition): ")
    add_bullet("Thực hiện hành vi phạm tội (sửa đổi hóa đơn, chuyển tiền, xóa dữ liệu).", bold_prefix="3. Giai đoạn Thực hiện (Commission): ")
    add_bullet("Xóa dấu vết nhật ký, rút tiền hoặc tẩu tán dữ liệu.", bold_prefix="4. Giai đoạn Rút lui / Hậu kỳ (Post-condition / Departure): ")
    add_p("Điểm đột phá của CSA là giúp tổ chức nhận ra: Không nhất thiết phải chặn ở bước Thực hiện (khi đã quá muộn), mà có thể đặt các chốt chặn can thiệp sớm ngay từ bước Chuẩn bị hoặc Tiền điều kiện, làm đứt gãy toàn bộ chuỗi kịch bản tấn công.")

    # ==========================
    # 5. 3. PHƯƠNG PHÁP NGHIÊN CỨU (METHODOLOGY)
    # ==========================
    add_h1("3. PHƯƠNG PHÁP NGHIÊN CỨU TỔNG THUẬT (RESEARCH METHODOLOGY)")
    add_p("Nghiên cứu sử dụng phương pháp Tổng thuật Tài liệu Hệ thống (SLR) tuân thủ nghiêm ngặt theo Hướng dẫn Báo cáo Chuẩn mực cho Tổng quan Hệ thống (PRISMA 2020 Statement).")
    
    add_h2("3.1. Chiến lược tìm kiếm và Cơ sở dữ liệu")
    add_p("Nhóm tác giả tiến hành truy vấn trên 4 cơ sở dữ liệu học thuật quốc tế uy tín hàng đầu: Scopus, Web of Science, IEEE Xplore, và ACM Digital Library. Để tránh bỏ sót bài báo, hai chiến lược tìm kiếm từ khóa đã được áp dụng song song:")
    add_bullet("Tiêu đề chứa ('business process' HOẶC 'business processes' HOẶC 'workflow' HOẶC 'workflows') VÀ toàn văn chứa từ khóa 'crime'.", bold_prefix="Chiến lược A (Lấy quy trình làm trọng tâm): ")
    add_bullet("Tiêu đề chứa từ khóa 'crime' VÀ toàn văn chứa ('business process' HOẶC 'business processes' HOẶC 'workflow' HOẶC 'workflows').", bold_prefix="Chiến lược B (Lấy tội phạm làm trọng tâm): ")

    add_h2("3.2. Tiêu chí lựa chọn và Quy trình sàng lọc (PRISMA Flow)")
    add_p("Quy trình sàng lọc bài báo trải qua 4 giai đoạn:")
    add_bullet("Tổng cộng 318 bài báo được thu thập từ 4 cơ sở dữ liệu (Scopus: 172, Web of Science: 52, IEEE Xplore: 88, ACM: 6). Sau khi loại bỏ các bản ghi trùng lặp, còn lại 276 bài báo.", bold_prefix="1. Xác định (Identification): ")
    add_bullet("Đọc lướt tiêu đề và tóm tắt, loại bỏ các bài báo không viết bằng tiếng Anh, các bài báo kỷ yếu ngắn dưới 4 trang, hoặc các bài báo chỉ nhắc đến từ 'crime' như một ví dụ minh họa ngoài lề. Số lượng còn lại: 94 bài báo.", bold_prefix="2. Sàng lọc sơ bộ (Screening): ")
    add_bullet("Đọc toàn văn 94 bài báo để đánh giá xem nghiên cứu có trực tiếp giải quyết bài toán bảo mật quy trình nghiệp vụ hoặc áp dụng lý thuyết phòng ngừa tội phạm hay không.", bold_prefix="3. Đánh giá tính phù hợp (Eligibility): ")
    add_bullet("Cuối cùng, 33 bài báo cốt lõi đáp ứng đầy đủ các tiêu chuẩn học thuật khắt khe nhất được đưa vào phân tích chuyên sâu.", bold_prefix="4. Bao gồm (Inclusion): ")

    # ==========================
    # 6. 4. KẾT QUẢ TỔNG THUẬT & KHOẢNG TRỐNG (FINDINGS & GAPS)
    # ==========================
    add_h1("4. KẾT QUẢ TỔNG THUẬT VÀ KHOẢNG TRỐNG NGHIÊN CỨU (FINDINGS & GAPS)")
    
    add_h2("4.1. Phân loại bài báo theo Mô hình PPT")
    add_p("Khi phân loại 33 bài báo nghiên cứu cốt lõi theo 3 góc nhìn của mô hình Con người – Quy trình – Công nghệ (PPT), kết quả bộc lộ sự mất cân đối nghiêm trọng:")
    
    headers_ppt = ["Góc nhìn PPT", "Tỷ lệ & Số lượng", "Các chủ đề nghiên cứu chính", "Trích dẫn tiêu biểu"]
    rows_ppt = [
        ["Công nghệ\n(Technology)", "55% (18 bài)", "Phát hiện bất thường quy trình (Process Anomaly Detection bằng Process Mining, HMM, Markov Chains); Kiểm soát truy cập (Access Control, RBAC); Phân tách nhiệm vụ (Separation of Duties); Chữ ký số; Ghi vết kiểm toán tự động.", "[81, 82, 104–112]\n[64, 65, 66]"],
        ["Quy trình\n(Process)", "42% (14 bài)", "Bảo vệ dữ liệu & Tuân thủ pháp lý (GDPR, HIPAA compliance); Đánh giá rủi ro an toàn thông tin quy trình; Quản lý tính liên tục kinh doanh (BCM); Quản trị an ninh mạng tổng thể.", "[60–63]\n[67–73]\n[78, 79, 80]"],
        ["Con người\n(People)", "3% (DUY NHẤT 1 BÀI)", "Mối đe dọa nội bộ (Insider threats); Gian lận máy tính của nhân viên; Hành vi và trách nhiệm xã hội của người dùng.", "[59]\n(và một số thảo luận nhỏ tại [83–85])"]
    ]
    add_table_data(headers_ppt, rows_ppt)

    add_h2("4.2. Hai khoảng trống nghiên cứu cốt lõi (Core Research Gaps)")
    
    add_h3("Khoảng trống 1 (Gap 1): Thiếu sự tích hợp giữa Con người và Kỹ thuật trong bối cảnh quy trình")
    add_p("Mặc dù các biện pháp kiểm soát kỹ thuật (như kiểm soát truy cập và chữ ký số) rất phát triển, kẻ tấn công nội gián có thẩm quyền hợp pháp hoàn toàn có thể lạm dụng quyền hạn đó để sửa đổi quy trình mà công nghệ không thể phát hiện. Dhillon và Moores (2001) đã chỉ ra các vụ việc quản lý cấp cao lợi dụng thẩm quyền phê duyệt để qua mặt hệ thống kế toán. Các nghiên cứu hiện tại thiếu hẳn sự tích hợp giữa các rào cản kỹ thuật với việc giám sát hành vi, nhận thức và đạo đức của con người trong chuỗi công việc.")

    add_h3("Khoảng trống 2 (Gap 2): Thiếu phương pháp tiếp cận lấy quy trình làm trọng tâm để tái thiết kế quy trình chống tội phạm mạng")
    add_p("Hầu hết các nghiên cứu chỉ xem quy trình như một 'đối tượng thụ động' để gắn thêm các công cụ bảo mật (như gắn thêm module kiểm tra chữ ký số hoặc máy học phát hiện bất thường ở cuối luồng). Hoàn toàn thiếu vắng các phương pháp luận hướng dẫn doanh nghiệp **chủ động tái thiết kế (re-engineer) lại cấu trúc của các bước nghiệp vụ** để tự triệt tiêu cơ hội phạm tội ngay từ khâu thiết kế (Security-by-Design at process level).")

    # ==========================
    # 7. 5. KHUNG MÔ HÌNH CP4BP
    # ==========================
    add_h1("5. KHUNG MÔ HÌNH PHÒNG NGỪA TỘI PHẠM MẠNG CHO QUY TRÌNH NGHIỆP VỤ (CP4BP MODEL)")
    add_p("Để lấp đầy hai khoảng trống trên, bài báo đề xuất mô hình **CP4BP (Cybercrime Prevention for Business Processes)**. Đây là một khung làm việc liên ngành gồm 4 giai đoạn tuần hoàn:")

    add_h2("5.1. Bốn giai đoạn của Mô hình CP4BP")
    add_bullet("Thu thập toàn diện thông tin về quy trình nghiệp vụ hiện tại (As-Is process), các tài sản thông tin giá trị, các báo cáo đe dọa mạng (Threat Intelligence) và các bên liên quan tham gia vào quy trình.", bold_prefix="Giai đoạn 1: Thu thập thông tin (Identify / Gather): ")
    add_bullet("Sử dụng Phân tích Kịch bản Tội phạm (CSA) để giải mã hành vi tấn công thành các bước tuần tự (Chuẩn bị $\\to$ Tiền điều kiện $\\to$ Thực hiện $\\to$ Hậu kỳ). Xác định chính xác các 'điểm nghẽn sơ hở' (vulnerability choke points) và hiệu ứng dây chuyền (cascading effects) mà kẻ phạm tội có thể lợi dụng.", bold_prefix="Giai đoạn 2: Phân tích kịch bản tội phạm (Analyse via CSA): ")
    add_bullet("Áp dụng 25 kỹ thuật Phòng ngừa Tội phạm Tình huống (SCP) vào các điểm can thiệp sớm đã phát hiện. Tái thiết kế lại luồng công việc (To-Be process) bằng cách bổ sung các chốt kiểm soát, phân tách nhiệm vụ hoặc loại bỏ các bước thừa thãi.", bold_prefix="Giai đoạn 3: Thiết kế biện pháp phòng ngừa (Design / Prevent via SCP): ")
    add_bullet("Triển khai quy trình mới vào thực tế, liên tục đánh giá sự cân bằng giữa tính an toàn (security) và hiệu suất vận hành (business efficiency).", bold_prefix="Giai đoạn 4: Triển khai và Đánh giá (Implement / Evaluate): ")

    add_h2("5.2. Hai trường hợp nghiên cứu ứng dụng minh họa (Application Cases)")
    
    add_h3("Trường hợp 1: Mối đe dọa bên ngoài – Quy trình Quản lý Bản vá & Nhà cung cấp bên thứ ba")
    add_p("Bối cảnh: Các tổ chức phụ thuộc vào đối tác phần mềm bên ngoài thường gặp độ trễ lớn trong việc cập nhật bản vá bảo mật. Kẻ tấn công bên ngoài lợi dụng khoảng thời gian trễ này (temporal gap) để khai thác các lỗ hổng đã công bố.")
    add_p("Áp dụng CP4BP:")
    add_bullet("Kẻ tấn công quét lỗ hổng $\\to$ Chờ đợi khoảng trễ giữa lúc công bố bản vá và lúc doanh nghiệp gửi yêu cầu cho đối tác cập nhật $\\to$ Khai thác chiếm quyền.", bold_prefix="Kịch bản CSA: ")
    add_bullet("Kỹ thuật 'Củng cố mục tiêu' (Harden targets) được áp dụng ở cấp độ quy trình thay vì chỉ ở hệ thống kỹ thuật. Doanh nghiệp tái thiết kế hợp đồng dịch vụ bên thứ ba (Third-party management SLA), buộc nhà cung cấp phải có cơ chế tự động theo dõi và vá lỗi chủ động, loại bỏ quy trình phê duyệt thủ công rườm rà. Nhờ đó thu hẹp triệt để 'cửa sổ cơ hội' của hacker.", bold_prefix="Can thiệp SCP: ")

    add_h3("Trường hợp 2: Mối đe dọa nội bộ – Gian lận Quy trình Trả lương & Nhân viên 'Ma'")
    add_p("Bối cảnh: Một nhân sự phòng nhân sự/kế toán lợi dụng quyền hạn để tạo ra hồ sơ một nhân viên không có thật ('ghost employee'), tự phê duyệt và chuyển tiền lương hàng tháng vào tài khoản cá nhân của mình.")
    add_p("Áp dụng CP4BP:")
    add_bullet("Tạo hồ sơ nhân viên giả $\\to$ Tự gán bảng lương $\\to$ Lợi dụng việc thiếu kiểm tra chéo để gửi lệnh sang ngân hàng $\\to$ Tẩu tán tiền.", bold_prefix="Kịch bản CSA: ")
    add_bullet("Áp dụng kỹ thuật 'Kiểm soát cửa ngõ' và 'Tăng cường giám sát chính thức'. Quy trình được tái thiết kế bắt buộc áp dụng nguyên tắc kiểm soát kép (Dual-authorization / 4-eyes principle): người tạo hồ sơ nhân viên không thể duyệt bảng lương; hệ thống tự động đối soát chéo mã số thuế và số tài khoản ngân hàng với CSDL quốc gia để chặn đứng gian lận ngay từ khâu chuẩn bị.", bold_prefix="Can thiệp SCP: ")

    # ==========================
    # 8. 6. THẢO LUẬN (DISCUSSION)
    # ==========================
    add_h1("6. THẢO LUẬN (DISCUSSION)")
    
    add_h2("6.1. Ba cơ hội nghiên cứu lớn (Research Opportunities - ROs)")
    add_bullet("Các nguyên lý tội phạm học mang tính trực quan cao, giúp nhân viên không chuyên về IT cũng hiểu được vì sao một hành động lơ là có thể tạo cơ hội cho kẻ xấu, từ đó tự giác tuân thủ quy trình.", bold_prefix="RO #1: Nâng cao nhận thức và hiểu biết của con người về tội phạm mạng thông qua SCP: ")
    add_bullet("CSA đóng vai trò như một 'ngôn ngữ chung' (lingua franca) giúp các chuyên gia an ninh mạng kỹ thuật và các nhà quản trị kinh doanh có thể cùng ngồi lại để thiết kế quy trình.", bold_prefix="RO #2: Thúc đẩy sự cộng tác liên ngành giữa Chuyên gia Bảo mật và Quản lý Doanh nghiệp: ")
    add_bullet("Dịch chuyển từ việc chạy đua vũ trang công nghệ thuần túy sang xây dựng các quy trình có khả năng tự đề kháng và cô lập rủi ro.", bold_prefix="RO #3: Xây dựng hệ thống phòng thủ kinh tế-xã hội-kỹ thuật toàn diện: ")

    add_h2("6.2. Thách thức, Điểm yếu và Điều kiện biên của mô hình")
    add_p("Mặc dù đầy hứa hẹn, việc áp dụng mô hình CP4BP vào thực tiễn đối mặt với các rào cản lớn:")
    add_bullet("Mục tiêu tối thượng của BPM là nhanh chóng và tiết kiệm chi phí. Việc chèn thêm các chốt kiểm soát SCP (như duyệt kép, xác thực bổ sung) chắc chắn sẽ làm chậm tốc độ xử lý nghiệp vụ, gây ra sự khó chịu cho nhân viên và khách hàng.", bold_prefix="1. Xung đột giữa Bảo mật và Hiệu quả vận hành (Friction vs Efficiency): ")
    add_bullet("Khi một quy trình bị khóa chặt, kẻ phạm tội duy lý sẽ tìm cách dịch chuyển (displacement) sang khai thác một quy trình khác sơ hở hơn hoặc chuyển từ tấn công kỹ thuật sang lừa đảo phi kỹ thuật (social engineering).", bold_prefix="2. Sự thích ứng và dịch chuyển của tội phạm (Offender Adaptation): ")
    add_bullet("Nhân viên có thể coi các quy trình kiểm soát mới là biểu hiện của sự nghi ngờ, mất lòng tin nội bộ, dẫn đến việc họ cố tình tìm các lối tắt (workarounds) để lách luật.", bold_prefix="3. Kháng cự về mặt tâm lý và văn hóa tổ chức: ")

    # ==========================
    # 9. 7. KẾT LUẬN (CONCLUDING REMARKS)
    # ==========================
    add_h1("7. KẾT LUẬN VÀ ĐỊNH HƯỚNG TƯƠNG LAI (CONCLUDING REMARKS)")
    add_p("Bài báo đã khẳng định tầm quan trọng cấp bách của việc lấp đầy khoảng trống 'Quy trình' và 'Con người' trong bức tranh an ninh mạng doanh nghiệp. Bằng cách kết hợp lý thuyết Tội phạm học Tình huống (SCP) và Phân tích Kịch bản Tội phạm (CSA) vào Quản lý Quy trình Nghiệp vụ (BPM), mô hình CP4BP cung cấp một khung lý thuyết vững chắc để tái thiết kế các quy trình có khả năng chủ động triệt tiêu cơ hội phạm tội.")
    add_p("Ba hướng nghiên cứu tương lai được đề xuất bao gồm:")
    add_bullet("Thực hiện các nghiên cứu ca điển hình thực tế tại các doanh nghiệp để đo lường định lượng hiệu quả giảm thiểu tội phạm.", bold_prefix="1. Kiểm định thực nghiệm (Empirical Validation): ")
    add_bullet("Xây dựng các hệ thống hỗ trợ ra quyết định (Decision Support Systems) và công cụ tự động hóa việc ánh xạ kịch bản tấn công sang các chính sách kiểm soát truy cập kỹ thuật (như ABAC/OPA).", bold_prefix="2. Phát triển công cụ tự động hóa hỗ trợ: ")
    add_bullet("Mở rộng sang các lý thuyết tội phạm học khác như Lý thuyết Răn đe Tổng quát (General Deterrence Theory) hay Lý thuyết Liên kết Xã hội (Social Bond Theory).", bold_prefix="3. Khám phá các lý thuyết bổ trợ: ")

    # ==========================
    # 10. SAVE DOCUMENT
    # ==========================
    for out_p in output_paths:
        Path(out_p).parent.mkdir(parents=True, exist_ok=True)
        doc.save(out_p)
        print(f"[+] Saved Word document translation to: {out_p}")

if __name__ == "__main__":
    downloads_path = r"C:\Users\dat\Downloads\tyag018_Dich_Tieng_Viet.docx"
    project_path = r"D:\DT013_ABAC_API\report\tyag018_Dich_Tieng_Viet.docx"
    create_full_translation_docx([downloads_path, project_path])
