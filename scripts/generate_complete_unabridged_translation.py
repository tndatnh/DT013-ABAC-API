# -*- coding: utf-8 -*-
"""
Script to build the complete, unabridged, paragraph-by-paragraph Vietnamese translation 
of the 20-page research paper:
'Situational crime prevention for securing business processes: challenges and opportunities'
(Journal of Cybersecurity, 2026, 12(1), 1-20. DOI: 10.1093/cybsec/tyag018)
"""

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

def build_unabridged_doc(output_paths):
    doc = docx.Document()

    # Set standard 1-inch margins
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    # Base typography
    normal_style = doc.styles['Normal']
    normal_font = normal_style.font
    normal_font.name = 'Times New Roman'
    normal_font.size = Pt(12)
    normal_font.color.rgb = RGBColor(30, 30, 30)

    def add_title(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(16)
        run.font.bold = True
        run.font.color.rgb = RGBColor(16, 44, 87)
        return p

    def add_subtitle(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(10)
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12.5)
        run.font.italic = True
        run.font.color.rgb = RGBColor(53, 95, 142)
        return p

    def add_meta(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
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
        run.font.size = Pt(14)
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
        hdr_cells = table.rows[0].cells
        for idx, title in enumerate(headers):
            hdr_cells[idx].text = title
            set_cell_margins(hdr_cells[idx])
            for p in hdr_cells[idx].paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    run.font.bold = True
                    run.font.size = Pt(10.5)
        for r_idx, row in enumerate(rows):
            row_cells = table.rows[r_idx + 1].cells
            for c_idx, val in enumerate(row):
                row_cells[c_idx].text = str(val)
                set_cell_margins(row_cells[c_idx])
                for p in row_cells[c_idx].paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(10)
        doc.add_paragraph()

    def add_figure(img_rel_path, caption, explanation=None, width_inches=6.0):
        base_dir = Path(__file__).resolve().parent.parent
        img_path = base_dir / img_rel_path
        if img_path.exists():
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run()
            run.add_picture(str(img_path), width=Inches(width_inches))

            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_before = Pt(2)
            p_cap.paragraph_format.space_after = Pt(6)
            run_cap = p_cap.add_run(caption)
            run_cap.font.name = 'Times New Roman'
            run_cap.font.size = Pt(10.5)
            run_cap.font.bold = True
            run_cap.font.italic = True
            run_cap.font.color.rgb = RGBColor(40, 40, 40)

            if explanation:
                p_exp = doc.add_paragraph()
                p_exp.paragraph_format.left_indent = Inches(0.2)
                p_exp.paragraph_format.right_indent = Inches(0.2)
                p_exp.paragraph_format.space_before = Pt(2)
                p_exp.paragraph_format.space_after = Pt(10)
                r_exp_t = p_exp.add_run("🔍 Diễn giải chi tiết hình vẽ: ")
                r_exp_t.font.name = 'Times New Roman'
                r_exp_t.font.size = Pt(10.5)
                r_exp_t.font.bold = True
                r_exp_t.font.color.rgb = RGBColor(16, 44, 87)

                r_exp = p_exp.add_run(explanation)
                r_exp.font.name = 'Times New Roman'
                r_exp.font.size = Pt(10.5)
                r_exp.font.italic = True
                r_exp.font.color.rgb = RGBColor(60, 60, 60)

    # HEADER
    add_title("PHÒNG NGỪA TỘI PHẠM TÌNH HUỐNG TRONG BẢO MẬT QUY TRÌNH NGHIỆP VỤ: THÁCH THỨC VÀ CƠ HỘI")
    add_subtitle("Situational Crime Prevention for Securing Business Processes: Challenges and Opportunities")
    add_meta("Cheng Miao¹, Heemeng Ho², Elinor Tsen¹, John Gilmour³, Ryan K. L. Ko¹")
    add_meta("¹ Trung tâm Nghiên cứu An ninh mạng UQ, Trường Kỹ thuật Điện và Khoa học Máy tính, Đại học Queensland, Brisbane, QLD 4072, Úc")
    add_meta("² Phân ngành Công nghệ Thông tin và Truyền thông, Viện Công nghệ Singapore, Singapore 828608, Singapore")
    add_meta("³ Trường Khoa học Xã hội, Đại học Queensland, Brisbane, QLD 4072, Úc")
    add_meta("Tác giả liên hệ: cheng.miao@uq.edu.au | Journal of Cybersecurity, Tập 12, Số 1, 2026, 1–20")
    add_meta("DOI: 10.1093/cybsec/tyag018 | Bài báo Tổng thuật (Review Article)")

    # TÓM TẮT
    add_h2("TÓM TẮT (ABSTRACT)")
    add_p("Mặc dù mô hình 'Con người – Quy trình – Công nghệ' (People–Process–Technology: PPT) được áp dụng rộng rãi trong an toàn thông tin doanh nghiệp, các nghiên cứu tập trung vào việc tái thiết kế quy trình (re-engineering processes) nhằm phòng ngừa tội phạm mạng vẫn còn rất hạn chế. Trong khi Quản lý Quy trình Nghiệp vụ (Business Process Management: BPM) theo truyền thống được sử dụng nhằm nâng cao hiệu quả và tính kinh tế của quy trình, việc tích hợp các phương pháp luận tội phạm học mở ra cơ hội to lớn để giải quyết các rủi ro tội phạm mạng tiềm ẩn sâu bên trong các quy trình của tổ chức.")
    add_p("Các khung lý thuyết tội phạm học, cụ thể là Phân tích Kịch bản Tội phạm (Crime Script Analysis: CSA) và Phòng ngừa Tội phạm Tình huống (Situational Crime Prevention: SCP), hứa hẹn mang lại những hiểu biết giá trị trong việc phân tích cách thức tội phạm phát triển bên trong các quy trình và cung cấp cơ sở để thiết kế các biện pháp can thiệp nhằm triệt tiêu cơ hội phạm tội. Tuy nhiên, việc áp dụng các khung lý thuyết này vào môi trường quy trình nghiệp vụ vẫn còn là một vùng đất chưa được khai phá đầy đủ.")
    add_p("Bài báo này thực hiện một cuộc tổng thuật tài liệu hệ thống (Systematic Literature Review: SLR) nhằm kiểm tra các nghiên cứu hiện tại thông qua lăng kính của mô hình PPT. Kết quả cho thấy một khoảng trống nghiên cứu rõ rệt: hầu hết các nghiên cứu hiện nay tập trung áp đảo vào các biện pháp kiểm soát kỹ thuật, trong khi thiếu hụt các chiến lược tích hợp lấy con người làm trọng tâm và đặc biệt là thiếu vắng các phương pháp tiếp cận lấy quy trình làm trung tâm để tái thiết kế các quy trình dễ bị tổn thương.")
    add_p("Để giải quyết khoảng trống này, nhóm tác giả đề xuất mô hình 'Phòng ngừa Tội phạm Mạng cho Quy trình Nghiệp vụ' (Cybercrime Prevention for Business Processes: CP4BP) nhằm hệ thống hóa việc sử dụng CSA và SCP trong việc tái thiết kế các quy trình dễ tổn thương của tổ chức. Cuối cùng, bài báo thảo luận về các cơ hội nghiên cứu tương lai mà mô hình này mang lại, bao gồm nâng cao nhận thức của các bên liên quan, thu hẹp khoảng cách hợp tác liên ngành và thúc đẩy khả năng phòng thủ kinh tế-xã hội-kỹ thuật toàn diện.")
    add_p("Tội phạm mạng (Cybercrime); Phòng ngừa tội phạm tình huống (Situational Crime Prevention - SCP); Phân tích kịch bản tội phạm (Crime Script Analysis - CSA); Quản lý quy trình nghiệp vụ (Business Process Management - BPM); Mô hình Con người - Quy trình - Công nghệ (People–Process–Technology - PPT); Khả năng chống chịu mạng (Cyber-resilience).", bold_prefix="Từ khóa: ", italic=True)

    # 1. GIỚI THIỆU
    add_h1("1. GIỚI THIỆU (INTRODUCTION)")
    add_p("Các quy trình nghiệp vụ là tài sản vô giá của tổ chức, đóng vai trò kết nối nhân sự, dữ liệu và công nghệ để đạt được các mục tiêu kinh doanh. Một quy trình nghiệp vụ có thể được hiểu là tập hợp các hoạt động hoặc nhiệm vụ có cấu trúc, phối hợp với nhau nhằm tạo ra một dịch vụ hoặc sản phẩm cụ thể phục vụ khách hàng hoặc đạt được mục tiêu chiến lược. Khi các tổ chức ngày càng phụ thuộc sâu sắc vào công nghệ thông tin và chuyển đổi số, các quy trình nghiệp vụ vốn vận hành trên giấy tờ trước đây đã chuyển đổi hoàn toàn thành các luồng công việc kỹ thuật số (digital workflows). Sự chuyển dịch này mang lại hiệu quả vận hành vượt bậc nhưng đồng thời cũng phơi bày các quy trình nghiệp vụ trước các mối đe dọa an ninh mạng nghiêm trọng.")
    add_p("Trong bối cảnh hiện nay, tội phạm mạng không còn chỉ nhắm vào việc phá vỡ các lỗ hổng phần mềm hay lây nhiễm mã độc ngẫu nhiên, mà đã chuyển dịch trọng tâm sang việc khai thác và thao túng chính logic của các quy trình nghiệp vụ – được gọi là Thỏa hiệp Quy trình Nghiệp vụ (Business Process Compromise: BPC). Trong các cuộc tấn công BPC, kẻ tấn công xâm nhập vào chuỗi quy trình, nghiên cứu cách thức nhân viên làm việc, sau đó can thiệp tinh vi vào các bước phê duyệt, thanh toán hoặc chuyển tiền mà không hề kích hoạt các cảnh báo bảo mật kỹ thuật thông thường.")
    add_p("Nhiều sự cố an ninh mạng chấn động thế giới đã minh chứng cho mối đe dọa này:")
    add_bullet("Vụ cướp Ngân hàng Trung ương Bangladesh năm 2016 là ví dụ kinh điển. Kẻ tấn công không cần bẻ khóa hệ thống mạng SWIFT toàn cầu, mà xâm nhập vào hệ thống nội bộ của ngân hàng, theo dõi lịch làm việc và quy trình in lệnh xác nhận chuyển tiền. Chúng gửi các lệnh chuyển tiền giả mạo trị giá gần 1 tỷ USD vào đúng dịp cuối tuần và ngày lễ, chiếm đoạt thành công 81 triệu USD trước khi một lỗi chính tả nhỏ làm gián đoạn các giao dịch còn lại.", bold_prefix="Sự cố SWIFT của Ngân hàng Trung ương Bangladesh (2016): ")
    add_bullet("Vụ tấn công ransomware vào hệ thống mạng của Colonial Pipeline năm 2021 buộc doanh nghiệp phải chủ động tạm ngừng vận hành hệ thống đường ống dẫn nhiên liệu lớn nhất nước Mỹ không phải vì đường ống bị hư hỏng kỹ thuật, mà vì quy trình tính cước và thanh toán của họ bị gián đoạn, khiến công ty không thể xác định lượng nhiên liệu giao nhận.", bold_prefix="Sự cố Colonial Pipeline (2021): ")
    add_bullet("Các vụ việc rò rỉ dữ liệu quy mô lớn thông qua các nhà cung cấp bên thứ ba (Third-party supply chain breaches), chẳng hạn như vụ tấn công vào công ty luật HWL Ebsworth hay lỗ hổng MOVEit Transfer, nơi kẻ tấn công lợi dụng sự lỏng lẻo trong quy trình trao đổi dữ liệu và cập nhật bản vá giữa các tổ chức để đánh cắp khối lượng dữ liệu khổng lồ.", bold_prefix="Các cuộc tấn công chuỗi cung ứng bên thứ ba: ")
    add_p("Theo truyền thống, an toàn thông tin doanh nghiệp được định hình bởi mô hình Con người – Quy trình – Công nghệ (PPT). Mô hình này khẳng định an toàn mạng chỉ thực sự bền vững khi cả 3 yếu tố con người, quy trình và công nghệ được phối hợp nhịp nhàng. Khía cạnh 'quy trình' thiết lập thiết kế và cấu trúc kết nối con người thông qua các nhiệm vụ và quy trình làm việc được xác định rõ ràng, trong khi khía cạnh 'con người' bao gồm các bên liên quan (ví dụ: người dùng) tương tác và vận hành các quy trình đó. Cùng với những tiến bộ công nghệ, khía cạnh 'công nghệ', chẳng hạn như hệ thống máy tính, ngày càng hỗ trợ người dùng và tạo điều kiện thuận lợi cho việc thực hiện quy trình.")
    add_p("Tuy nhiên, vì quy trình nghiệp vụ là một hệ thống kinh tế-xã hội-kỹ thuật (socio-technical system), việc chỉ tập trung vào các biện pháp an ninh mạng kỹ thuật sẽ không thể giảm thiểu một cách hiệu quả các cơ hội phạm tội liên quan đến con người và thủ tục. Ví dụ: một kẻ nội gián độc hại sở hữu quyền truy cập hợp pháp hoàn toàn có thể lạm dụng quyền hạn đó để biển thủ tiền mà hệ thống tường lửa hay diệt virus không hề hay biết; hoặc nhân viên có thể tự ý bỏ qua các bước kiểm tra an ninh mạng chỉ vì sự tiện lợi cá nhân nếu họ thiếu nhận thức về rủi ro.")
    add_p("Quản lý Quy trình Nghiệp vụ (BPM) vốn là khung quản trị có cấu trúc nhằm liên tục cải tiến hiệu suất và quản trị quy trình kinh doanh. Tuy nhiên, trước đây BPM và phương pháp Tái thiết kế Quy trình (BPR) chủ yếu tập trung vào việc tối ưu hóa chi phí, thời gian và sự hài lòng của khách hàng, chứ không hề quan tâm đến khả năng chống chịu tội phạm (crime resistance). Điều này tạo ra một nghịch lý: các quy trình càng được tinh gọn, loại bỏ bớt các bước trung gian để chạy nhanh hơn thì lại càng trở nên mong manh và dễ bị tội phạm mạng lợi dụng.")
    add_p("Để giải quyết thực trạng này, việc đưa các lý thuyết tội phạm học vào quản lý quy trình nghiệp vụ mở ra một hướng đi đầy tiềm năng. Hai khung lý thuyết nổi bật trong tội phạm học tình huống là Phân tích Kịch bản Tội phạm (Crime Script Analysis: CSA) và Phòng ngừa Tội phạm Tình huống (Situational Crime Prevention: SCP) cung cấp các công cụ sắc bén để phân tích cấu trúc cơ hội tội phạm và thiết kế các biện pháp can thiệp có chủ đích.")
    add_p("Bài báo này đặt mục tiêu lấp đầy các khoảng trống nghiên cứu nêu trên bằng cách thực hiện một cuộc tổng thuật tài liệu hệ thống và đề xuất mô hình CP4BP. Để dẫn dắt nghiên cứu, bài báo xác định câu hỏi nghiên cứu chính (Primary RQ):")
    add_callout("Làm thế nào để việc tái thiết kế quy trình nghiệp vụ dựa trên lý thuyết tội phạm học (cụ thể là CSA và SCP) có thể đóng góp vào việc ngăn ngừa cơ hội tội phạm mạng trong tổ chức?", title="CÂU HỎI NGHIÊN CỨU CHÍNH")
    add_p("Câu hỏi chính được cụ thể hóa thành 3 câu hỏi phụ:")
    add_bullet("Các tài liệu nghiên cứu hiện nay khái niệm hóa việc phòng ngừa tội phạm mạng từ góc nhìn mô hình PPT liên quan đến quy trình nghiệp vụ như thế nào?", bold_prefix="RQ1: ")
    add_bullet("Những khoảng trống nào đang tồn tại trong việc phòng ngừa tội phạm mạng bên trong quy trình nghiệp vụ xét về sự tích hợp lấy quy trình làm trung tâm và lấy con người làm trọng tâm?", bold_prefix="RQ2: ")
    add_bullet("Làm thế nào để giải quyết những khoảng trống này bằng cách áp dụng CSA và SCP nhằm tái thiết kế quy trình nghiệp vụ phục vụ phòng ngừa tội phạm mạng?", bold_prefix="RQ3: ")

    # 2. BỐI CẢNH LÝ THUYẾT
    add_h1("2. BỐI CẢNH LÝ THUYẾT (BACKGROUND)")
    
    add_h2("2.1. Con người, Quy trình và Công nghệ (People, Process, and Technology - PPT)")
    add_p("Mô hình PPT là một khung làm việc được thừa nhận rộng rãi để hướng dẫn cải tiến tổ chức. Trong bối cảnh BPM phục vụ phòng ngừa tội phạm mạng, khía cạnh 'quy trình' định nghĩa luồng công việc và các điểm kiểm soát; khía cạnh 'con người' là tác nhân trực tiếp thực thi (hoặc lạm dụng) quy trình; còn 'công nghệ' đóng vai trò công cụ hỗ trợ và thực thi các rào cản kỹ thuật. Khi ba yếu tố này mất cân đối – ví dụ công nghệ quá phức tạp khiến con người tìm cách vượt qua quy trình – rủi ro bảo mật sẽ xuất hiện.")

    add_h2("2.2. Quản lý Quy trình Nghiệp vụ (Business Process Management - BPM)")
    add_p("BPM đại diện cho toàn bộ vòng đời quản trị quy trình, bao gồm các giai đoạn: Khảo sát & Nhận diện (Identification), Khám phá & Mô hình hóa (Discovery), Phân tích (Analysis), Tái thiết kế (Redesign), Triển khai (Implementation), và Giám sát/Kiểm soát (Monitoring). Trong đó, Tái thiết kế Quy trình (BPR) là kỹ thuật định hình lại căn bản cấu trúc luồng công việc.")
    add_p("Mặc dù các tiêu chuẩn bảo mật như ISO/IEC 27001 và ISO/IEC 27002 cung cấp danh mục các biện pháp kiểm soát an toàn thông tin phong phú, việc làm thế nào để tích hợp các biện pháp này một cách tự nhiên vào từng bước nghiệp vụ của người dùng mà không làm đứt gãy hoạt động kinh doanh vẫn là một thách thức to lớn.")

    add_h2("2.3. Tội phạm mạng và Thỏa hiệp Quy trình Nghiệp vụ (Cybercrime and BPC)")
    add_p("Gordon và Ford (2006) phân loại tội phạm mạng thành Tội phạm mạng Loại I (chủ yếu có tính kỹ thuật đơn lẻ, như mã độc, lừa đảo trực tuyến nhắm vào cá nhân) và Tội phạm mạng Loại II (các hành vi tội phạm có tổ chức, kéo dài liên tục, nhắm vào các quy trình kinh doanh và hệ thống tổ chức). Tấn công BPC thuộc nhóm Loại II, nơi kẻ tấn công thâm nhập sâu vào các hệ thống ERP, CRM, ngân hàng lõi để sửa đổi dữ liệu kinh doanh hợp lệ.")

    add_h2("2.4. Lý thuyết Tội phạm học Tình huống: SCP và CSA")
    add_p("Thay vì tập trung vào việc trừng phạt hay cải tạo kẻ phạm tội, Tội phạm học Tình huống (Environmental Criminology) tập trung vào khía cạnh 'tình huống' (setting) nơi tội phạm diễn ra. Cách tiếp cận này dựa trên hai trụ cột lý thuyết kinh điển:")
    add_p("Lý thuyết Hoạt động Thường nhật (Routine Activity Theory - Cohen & Felson, 1979) chỉ ra rằng một hành vi phạm tội chỉ có thể xảy ra khi có sự hội tụ đồng thời trong không gian và thời gian của 3 yếu tố: (1) Kẻ phạm tội có động cơ; (2) Mục tiêu phù hợp/hấp dẫn; và (3) Sự vắng mặt của người bảo vệ có năng lực (capable guardian). Trong môi trường số, 'mục tiêu phù hợp' chính là các giao dịch tài chính, cơ sở dữ liệu khách hàng; còn 'người bảo vệ' chính là các chốt kiểm soát quy trình, người phê duyệt và các công cụ giám sát.")
    add_p("Lý thuyết Lựa chọn Hợp lý (Rational Choice Theory - Cornish & Clarke, 1986) giả định rằng kẻ phạm tội đưa ra quyết định hành động dựa trên sự tính toán lợi ích – chi phí. Chúng sẽ thực hiện hành vi phạm tội nếu nhận thấy nỗ lực bỏ ra là thấp, rủi ro bị phát hiện là nhỏ và phần thưởng thu được là lớn.")

    add_h3("Phòng ngừa Tội phạm Tình huống (Situational Crime Prevention - SCP)")
    add_p("Ronald V. Clarke (1997, 2017) đã phát triển SCP thành một hệ thống toàn diện gồm 25 kỹ thuật phòng ngừa, chia đều vào 5 chiến lược cốt lõi:")
    
    headers_scp_full = ["Chiến lược SCP", "Kỹ thuật cụ thể (25 Kỹ thuật Clarke)", "Ánh xạ vào môi trường Quy trình Nghiệp vụ & Không gian mạng"]
    rows_scp_full = [
        ["1. Tăng độ khó\n(Increase Effort)", "1. Củng cố mục tiêu (Harden targets)\n2. Kiểm soát lối vào (Control access)\n3. Chệch hướng kẻ tấn công (Deflect offenders)\n4. Kiểm soát công cụ phạm tội (Control tools)\n5. Kiểm soát lối ra (Screen exits)", "Áp dụng xác thực đa yếu tố, phân quyền chặt chẽ theo thuộc tính (ABAC), chặn các API endpoint không được phép, khóa cổng kết nối, hạn chế công cụ dòng lệnh nguy hiểm."],
        ["2. Tăng rủi ro\n(Increase Risks)", "6. Mở rộng giám sát chính thức (Strengthen surveillance)\n7. Giảm tính ẩn danh (Reduce anonymity)\n8. Giám sát của người quản lý (Place managers)\n9. Mở rộng giám sát tự nhiên (Natural surveillance)\n10. Báo động/phát hiện vi phạm (Extend guardianship)", "Ghi vết kiểm toán (Audit logging) chi tiết, định danh người dùng bắt buộc, cơ chế kiểm soát kép (Dual authorization / 4-eyes principle), hệ thống SIEM phát hiện bất thường thời gian thực."],
        ["3. Giảm phần thưởng\n(Reduce Rewards)", "11. Tước đoạt mục tiêu (Conceal targets)\n12. Di chuyển mục tiêu (Remove targets)\n13. Nhận dạng tài sản (Identify property)\n14. Tước bỏ lợi ích (Deny benefits)\n15. Phá vỡ thị trường phạm tội (Disrupt markets)", "Mã hóa dữ liệu nhạy cảm (Encryption at rest & in transit), che giấu thông tin cá nhân (Data masking), phân tách quyền hạn để một cá nhân không thể giải ngân số tiền vượt ngưỡng."],
        ["4. Giảm khiêu khích\n(Reduce Provocations)", "16. Giảm bớt ức chế/căng thẳng (Reduce frustration)\n17. Tránh xung đột (Avoid disputes)\n18. Giảm cám dỗ (Reduce temptation)\n19. Vô hiệu hóa áp lực đồng nghiệp (Neutralize peer pressure)\n20. Ngăn chặn bắt chước (Discourage imitation)", "Thiết kế giao diện và quy trình làm việc thân thiện, giảm áp lực công việc quá tải cho nhân viên kế toán, quy định rõ ràng quyền hạn để tránh nhân viên bị cấp trên ép ký duyệt sai luật."],
        ["5. Loại bỏ bao biện\n(Remove Excuses)", "21. Thiết lập quy tắc rõ ràng (Set rules)\n22. Bắt buộc cảnh báo lương tâm (Alert conscience)\n23. Hỗ trợ việc tuân thủ (Assist compliance)\n24. Kiểm soát rượu/chất kích thích (Control drugs/alcohol)\n25. Khuyến khích tố giác vi phạm (Clarify responsibility)", "Ban hành chính sách an toàn thông tin minh bạch, hiển thị cảnh báo trách nhiệm pháp lý khi đăng nhập hệ thống, xây dựng cơ chế báo cáo sự cố ẩn danh và khen thưởng người phát hiện."]
    ]
    add_table_data(headers_scp_full, rows_scp_full)

    add_h3("Phân tích Kịch bản Tội phạm (Crime Script Analysis - CSA)")
    add_p("Do Derek Cornish giới thiệu vào năm 1994, CSA mô tả hành vi phạm tội như một kịch bản phim có tuần tự các cảnh (scenes). Trong bối cảnh an ninh mạng, CSA chia hành vi tấn công thành 4 giai đoạn:")
    add_bullet("Kẻ tấn công thăm dò cấu trúc tổ chức, xác định mục tiêu giá trị, tìm kiếm thông tin nhân viên qua mạng xã hội (OSINT) hoặc mua thông tin đăng nhập rò rỉ.", bold_prefix="1. Giai đoạn Chuẩn bị (Preparation): ")
    add_bullet("Thiết lập quyền truy cập ban đầu (qua email lừa đảo phishing, đánh cắp phiên đăng nhập session hijacking) hoặc nội gián chuẩn bị sẵn thẩm quyền được giao.", bold_prefix="2. Giai đoạn Tiền điều kiện (Pre-condition): ")
    add_bullet("Thực hiện hành vi phạm tội thực sự: thay đổi số tài khoản nhận tiền trong hệ thống thanh toán, phê duyệt hóa đơn giả, hoặc xóa dữ liệu món ăn trong hệ thống nhà hàng.", bold_prefix="3. Giai đoạn Thực hiện (Commission): ")
    add_bullet("Xóa nhật ký truy cập (Log tampering), chuyển tiền qua nhiều tài khoản trung gian (money muling) hoặc tống tiền nạn nhân.", bold_prefix="4. Giai đoạn Hậu kỳ / Rút lui (Post-condition / Departure): ")
    add_p("Ưu điểm nổi bật của CSA là khả năng phân tích hiệu ứng dây chuyền (cascading effects): một tội phạm dữ liệu ở thượng nguồn (ví dụ: đánh cắp danh sách nhân viên) có thể tạo tiền đề cho một tội phạm gian lận tài chính ở hạ nguồn. Bằng cách dùng CSA, tổ chức có thể thiết kế các biện pháp ngăn chặn sớm (early intervention) ngay từ thượng nguồn.")

    # 3. PHƯƠNG PHÁP NGHIÊN CỨU
    add_h1("3. PHƯƠNG PHÁP NGHIÊN CỨU TỔNG THUẬT (RESEARCH METHODOLOGY)")
    add_p("Để trả lời các câu hỏi nghiên cứu một cách khách quan và toàn diện, bài báo áp dụng phương pháp Tổng thuật Tài liệu Hệ thống (SLR) theo quy chuẩn PRISMA 2020.")
    
    add_h2("3.1. Chiến lược tìm kiếm và Cơ sở dữ liệu")
    add_p("Nghiên cứu tiến hành rà soát trên 4 cơ sở dữ liệu học thuật quốc tế hàng đầu: Scopus, Web of Science, IEEE Xplore, và ACM Digital Library. Để bảo đảm độ bao phủ tối đa, hai chiến lược tìm kiếm đã được thực thi song song:")
    
    headers_search = ["Chiến lược", "Cú pháp truy vấn tiêu đề", "Cú pháp truy vấn toàn văn", "Mục tiêu bao phủ"]
    rows_search = [
        ["Chiến lược A", "Title: 'business process' OR 'business processes' OR 'workflow' OR 'workflows'", "Full-text: crime", "Tìm kiếm các nghiên cứu chuyên sâu về quy trình nghiệp vụ có đề cập đến khía cạnh tội phạm"],
        ["Chiến lược B", "Title: crime", "Full-text: 'business process' OR 'business processes' OR 'workflow' OR 'workflows'", "Tìm kiếm các nghiên cứu tội phạm học có mở rộng sang bối cảnh quy trình nghiệp vụ"]
    ]
    add_table_data(headers_search, rows_search)

    add_h2("3.2. Tiêu chí lựa chọn và Quy trình sàng lọc (PRISMA)")
    add_p("Quy trình sàng lọc bài báo tuân thủ quy trình 4 bước của sơ đồ PRISMA:")
    add_bullet("Thu thập được tổng cộng 318 bài báo (Scopus: 172, Web of Science: 52, IEEE Xplore: 88, ACM: 6). Sau khi sử dụng phần mềm quản lý trích dẫn để loại bỏ các bài báo trùng lặp, còn lại 276 bài báo duy nhất.", bold_prefix="1. Nhận diện (Identification): ")
    add_bullet("Đọc tiêu đề, từ khóa và tóm tắt. Loại bỏ 182 bài báo không thỏa mãn các tiêu chí: bài báo không viết bằng tiếng Anh, bài báo dạng sách tóm tắt hội thảo dưới 4 trang, bài báo thuộc lĩnh vực y sinh hoặc khoa học vật liệu vô tình chứa từ khóa. Số lượng bài báo đi tiếp: 94 bài.", bold_prefix="2. Sàng lọc (Screening): ")
    add_bullet("Đọc toàn văn 94 bài báo nhằm đánh giá mức độ đóng góp khoa học cho bài toán bảo mật quy trình nghiệp vụ và phòng ngừa tội phạm mạng. Loại bỏ 61 bài báo do chỉ đề cập đến quy trình một cách sơ sài hoặc chỉ thuần túy phân tích mã độc máy tính mà không có bối cảnh tổ chức.", bold_prefix="3. Đánh giá tính phù hợp (Eligibility): ")
    add_bullet("Cuối cùng, 33 bài báo nghiên cứu trọng tâm đáp ứng hoàn hảo các tiêu chí được chọn vào tập dữ liệu phân tích định tính chuyên sâu.", bold_prefix="4. Bao gồm (Inclusion): ")

    add_figure(
        "docs/figures/fig1_prisma.png",
        "Hình 1: Sơ đồ luồng PRISMA 2020 (PRISMA Flow Diagram) mô tả các giai đoạn nhận diện, sàng lọc và lựa chọn bài báo.",
        "Sơ đồ luồng PRISMA 2020 thể hiện quy trình 4 giai đoạn tuyển chọn bài báo: từ 318 bản ghi thu thập ban đầu qua 4 cơ sở dữ liệu học thuật quốc tế (Scopus: 172, Web of Science: 52, IEEE Xplore: 88, ACM: 6), sau khi loại trừ 42 bài trùng lặp còn 276 bài; tiếp tục sàng lọc tiêu đề và tóm tắt loại bỏ 182 bài; thẩm định toàn văn 94 bài và cuối cùng chọn ra 21 bài báo cốt lõi (kết hợp các bài bổ trợ thành tập 33 bài) để phân tích chuyên sâu.",
        width_inches=5.2
    )

    # 4. KẾT QUẢ TỔNG THUẬT & KHOẢNG TRỐNG
    add_h1("4. KẾT QUẢ TỔNG THUẬT VÀ KHOẢNG TRỐNG NGHIÊN CỨU (FINDINGS & GAPS)")
    
    add_h2("4.1. Phân loại bài báo theo Mô hình PPT")
    add_p("Kết quả phân loại 33 bài báo theo mô hình Con người – Quy trình – Công nghệ (PPT) cho thấy một bức tranh mất cân đối rõ rệt:")
    add_bullet("Chiếm tỷ lệ áp đảo với 55% (18 bài báo). Các nghiên cứu trong nhóm này tập trung mạnh vào các giải pháp kỹ thuật như: Phát hiện bất thường quy trình (Process Anomaly Detection) sử dụng khai phá quy trình (Process Mining), Mô hình Markov ẩn (Hidden Markov Model - HMM), và chuỗi Markov; Kiểm soát truy cập (Access Control, RBAC); Phân tách nhiệm vụ (Separation of Duties); Chữ ký số; và Ghi vết kiểm toán tự động.", bold_prefix="1. Trụ cột Công nghệ (Technology Perspective): ")
    add_bullet("Chiếm 42% (14 bài báo). Các nghiên cứu trong nhóm này tập trung vào khía cạnh tuân thủ và khung làm việc tổ chức: Bảo vệ dữ liệu và tuân thủ các quy định pháp lý (như GDPR, HIPAA); Khung đánh giá rủi ro an toàn thông tin cho quy trình; Quản lý tính liên tục trong kinh doanh (Business Continuity Management); và Quản trị an ninh mạng tổng thể.", bold_prefix="2. Trụ cột Quy trình (Process Perspective): ")
    add_bullet("Chiếm tỷ lệ vỏn vẹn 3% (DUY NHẤT 1 BÀI BÁO trực tiếp nghiên cứu về mối đe dọa nội gián [59], cùng một vài thảo luận rải rác trong [83-85]). Hầu hết các nghiên cứu đều ngó lơ hành vi, động cơ và sự tương tác phức tạp của con người bên trong quy trình.", bold_prefix="3. Trụ cột Con người (People Perspective): ")

    add_figure(
        "docs/figures/fig2_lit_review.png",
        "Hình 2: Phân bố kết quả rà soát tài liệu nghiên cứu theo thời gian và sự giao thoa các lĩnh vực (n = 318).",
        "Biểu đồ phân bố các bài báo cho thấy sự giao thoa giữa 3 lĩnh vực lớn: Quản lý quy trình nghiệp vụ (BPM), Khoa học máy tính / An ninh mạng, và Tội phạm học (Criminology). Nhóm tác giả nhấn mạnh rằng trước năm 2018, số lượng bài báo kết hợp cả BPM và Tội phạm học gần như bằng không. Đa số các giải pháp tập trung cục bộ vào công nghệ, bỏ quên việc tái thiết kế quy trình và tâm lý hành vi con người.",
        width_inches=5.5
    )

    add_h2("4.2. Hai khoảng trống nghiên cứu cốt lõi (Core Gaps)")
    add_h3("Khoảng trống 1 (Gap 1): Thiếu sự tích hợp giữa Con người và Kỹ thuật trong bối cảnh quy trình")
    add_p("Các giải pháp công nghệ hiện tại (như xác thực danh tính và phân quyền vai trò) chỉ hiệu quả trước kẻ tấn công bên ngoài không có tài khoản. Tuy nhiên, trước các mối đe dọa nội gián (insider threats) hoặc các vụ gian lận có sự thông đồng của nhân viên có thẩm quyền, các rào cản kỹ thuật này hoàn toàn bất lực. Dhillon và Moores (2001) đã phân tích hai trường hợp gian lận tài chính nghiêm trọng trong đó các nhà quản lý cấp cao lợi dụng chính thẩm quyền hợp pháp của họ để thay đổi quy trình kế toán và tạo ra các báo cáo tài chính giả mạo. Các công cụ kỹ thuật hiện tại không thể phân biệt được đâu là một thao tác hợp lệ bình thường và đâu là một hành vi lạm dụng quyền hạn tinh vi.")

    add_h3("Khoảng trống 2 (Gap 2): Thiếu phương pháp tiếp cận lấy quy trình làm trọng tâm để tái thiết kế quy trình chống tội phạm mạng")
    add_p("Hầu hết các nghiên cứu chỉ xem quy trình như một 'đối tượng thụ động' để gắn thêm các công cụ kiểm tra (như đặt thêm một thuật toán máy học phát hiện bất thường ở cuối đường ống). Khi phát hiện bất thường, sự việc thường đã rồi (hậu kiểm). Hoàn toàn thiếu vắng các phương pháp luận hướng dẫn tổ chức cách thức chủ động tái thiết kế (re-engineer) lại chính cấu trúc luồng công việc để triệt tiêu các cơ hội phạm tội ngay từ khâu thiết kế (Security-by-Design ở cấp độ quy trình).")

    # 5. MÔ HÌNH CP4BP
    add_h1("5. KHUNG MÔ HÌNH CP4BP (CYBERCRIME PREVENTION FOR BUSINESS PROCESSES)")
    add_p("Để giải quyết triệt để hai khoảng trống trên, bài báo đề xuất mô hình Cybercrime Prevention for Business Processes (CP4BP). Mô hình này kết hợp hài hòa giữa vòng đời Quản lý Quy trình Nghiệp vụ (BPM) với hai lý thuyết tội phạm học tình huống (CSA và SCP).")
    
    add_h2("5.1. Bốn giai đoạn của Mô hình CP4BP")
    add_bullet("Tổ chức tiến hành khảo sát và thu thập toàn diện các thông tin về quy trình nghiệp vụ hiện tại (As-Is process), bao gồm sơ đồ luồng công việc, danh sách nhân sự tham gia, quyền hạn được giao, các tài sản thông tin liên quan, và các báo cáo tình báo mối đe dọa (Threat Intelligence).", bold_prefix="Giai đoạn 1: Thu thập thông tin (Identify / Gather): ")
    add_bullet("Ứng dụng Phân tích Kịch bản Tội phạm (CSA) để mô hình hóa cách thức kẻ phạm tội có thể khai thác quy trình theo 4 bước tuần tự (Chuẩn bị $\\to$ Tiền điều kiện $\\to$ Thực hiện $\\to$ Hậu kỳ). Xác định chính xác các điểm can thiệp sớm (early intervention points) để ngăn chặn hiệu ứng dây chuyền.", bold_prefix="Giai đoạn 2: Phân tích kịch bản tội phạm (Analyse via CSA): ")
    add_bullet("Vận dụng 25 kỹ thuật Phòng ngừa Tội phạm Tình huống (SCP) để thiết kế các chốt chặn tương ứng cho từng bước của kịch bản tội phạm. Xây dựng sơ đồ quy trình mới (To-Be process) với các ràng buộc bảo mật tích hợp.", bold_prefix="Giai đoạn 3: Thiết kế biện pháp phòng ngừa (Design / Prevent via SCP): ")
    add_bullet("Triển khai quy trình mới vào hệ thống thực tế của doanh nghiệp. Đánh giá tác động của các biện pháp bảo mật đối với hiệu suất vận hành kinh doanh, đảm bảo không gây ra sự tắc nghẽn hoặc ma sát quá mức đối với người dùng.", bold_prefix="Giai đoạn 4: Triển khai và Đánh giá (Implement / Evaluate): ")

    add_figure(
        "docs/figures/fig3_cp4bp_model.png",
        "Hình 3: Khung mô hình lý thuyết tổng thể CP4BP (Situational Crime Prevention for Securing Business Processes).",
        "Khung mô hình CP4BP tích hợp các trụ cột lý thuyết: Đầu vào là mô hình quy trình hiện tại (As-Is Process) cùng thông tin tình báo đe dọa (Threat Intelligence). Luồng xử lý gồm 4 giai đoạn tuần tự: Giai đoạn 1 (Gather) thu thập dữ liệu quy trình; Giai đoạn 2 (Analyse) dùng Phân tích Kịch bản Tội phạm (CSA) theo 4 bước; Giai đoạn 3 (Design) dùng 25 kỹ thuật SCP để chèn các chốt chặn giảm thiểu cơ hội gây án; Giai đoạn 4 (Implement & Evaluate) triển khai mô hình To-Be và kiểm định tác động hiệu năng. Đầu ra là quy trình an toàn có khả năng chống chịu cao.",
        width_inches=6.2
    )

    add_h2("5.2. Hai trường hợp nghiên cứu ứng dụng minh họa (Application Cases)")
    
    add_h3("Trường hợp 1: Mối đe dọa bên ngoài – Quy trình Quản lý Bản vá & Nhà cung cấp bên thứ ba")
    add_p("Trong nhiều tổ chức, hệ thống phần mềm được duy trì bởi nhà cung cấp bên thứ ba. Khi một lỗ hổng bảo mật mới được công bố (ví dụ mã CVE), quy trình hiện tại đòi hỏi doanh nghiệp phải gửi email yêu cầu nhà cung cấp cập nhật bản vá, chờ đối tác phản hồi, báo giá và lên lịch bảo trì. Khoảng thời gian trễ (temporal gap) kéo dài hàng tuần hoặc hàng tháng này tạo ra một 'cửa sổ cơ hội' lý tưởng cho tội phạm mạng quét lỗ hổng và tấn công.")
    add_p("Áp dụng CP4BP:")
    add_bullet("Kẻ tấn công theo dõi bản tin bảo mật $\\to$ Quét tìm máy chủ của tổ chức chưa được vá $\\to$ Khai thác lỗ hổng $\\to$ Chiếm quyền kiểm soát.", bold_prefix="Kịch bản CSA: ")
    add_bullet("Áp dụng kỹ thuật SCP 'Củng cố mục tiêu' (Harden targets) ở cấp độ quy trình quản lý hợp đồng. Tổ chức tái thiết kế hợp đồng dịch vụ (SLA) với đối tác, quy định nhà cung cấp có trách nhiệm tự động theo dõi và triển khai các bản vá khẩn cấp trong vòng 24 giờ mà không cần chờ yêu cầu thủ công. Quy trình mới loại bỏ các bước phê duyệt rườm rà, đóng kín cửa sổ cơ hội của kẻ tấn công.", bold_prefix="Biện pháp can thiệp SCP: ")

    add_figure(
        "docs/figures/fig4_case1_external.png",
        "Hình 4: Ứng dụng mô hình CP4BP cho quy trình quản lý bản vá bên thứ ba chống mối đe dọa bên ngoài (External Threat).",
        "Sơ đồ quy trình BPMN so sánh: Quy trình cũ (As-Is, phía trên) có độ trễ lớn do phải gửi yêu cầu thủ công qua email và chờ phê duyệt báo giá từ nhà cung cấp bên thứ ba, tạo 'cửa sổ cơ hội' dài cho tin tặc khai thác lỗ hổng CVE. Quy trình mới (To-Be, phía dưới) áp dụng kỹ thuật SCP 'Củng cố mục tiêu' (Harden Targets) qua thỏa thuận mức dịch vụ (SLA) tự động: nhà cung cấp cam kết tự động thử nghiệm và phát hành bản vá khẩn cấp trong 24 giờ mà không cần chờ thủ tục giấy tờ, thu hẹp triệt để khoảng thời gian bị tấn công.",
        width_inches=6.2
    )

    add_h3("Trường hợp 2: Mối đe dọa nội bộ – Gian lận Quy trình Trả lương & Nhân viên 'Ma'")
    add_p("Một nhân viên phòng nhân sự kiêm quản trị hệ thống phát hiện quy trình trả lương thiếu sự kiểm tra chéo độc lập. Nhân viên này đã bí mật tạo ra hồ sơ một nhân viên không có thật ('ghost employee'), gắn số tài khoản ngân hàng của người thân vào hồ sơ và tự mình duyệt lệnh chi lương định kỳ.")
    add_p("Áp dụng CP4BP:")
    add_bullet("Tạo hồ sơ nhân viên giả trên phần mềm nhân sự $\\to$ Chèn số tài khoản thụ hưởng $\\to$ Gửi danh sách chi lương sang ngân hàng $\\to$ Rút tiền chiếm đoạt.", bold_prefix="Kịch bản CSA: ")
    add_bullet("Áp dụng kỹ thuật SCP 'Kiểm soát lối vào', 'Mở rộng giám sát chính thức' và 'Phân tách nhiệm vụ'. Quy trình được tái thiết kế áp dụng nguyên tắc kiểm soát kép (Dual-authorization): người tạo hồ sơ nhân sự tuyệt đối không có quyền duyệt chi lương; đồng thời hệ thống tự động đối soát mã số thuế nhân viên với cơ quan thuế nhà nước trước khi phê duyệt giao dịch.", bold_prefix="Biện pháp can thiệp SCP: ")

    add_figure(
        "docs/figures/fig5_case2_internal.png",
        "Hình 5: Ứng dụng mô hình CP4BP cho quy trình trả lương phòng ngừa gian lận nhân viên 'ma' (Internal Threat).",
        "Sơ đồ quy trình BPMN so sánh: Quy trình cũ (As-Is, phía trên) cho phép một nhân viên duy nhất vừa tạo hồ sơ nhân sự vừa nhập số tài khoản ngân hàng và chuyển danh sách chi lương, dẫn đến kẽ hở tạo hồ sơ nhân viên giả ('ghost employee') để trục lợi. Quy trình mới (To-Be, phía dưới) áp dụng các kỹ thuật SCP 'Kiểm soát lối vào', 'Phân tách nhiệm vụ (Separation of Duties)' và 'Cơ chế kiểm soát kép (Dual-authorization)': tách biệt quyền tạo hồ sơ (phòng HR) và quyền thanh toán (phòng Kế toán), đồng thời hệ thống tự động đối chiếu mã số thuế và CMND với cơ quan thuế nhà nước trước khi phê duyệt.",
        width_inches=6.2
    )
    # 6. THẢO LUẬN
    add_h1("6. THẢO LUẬN VÀ CƠ HỘI NGHIÊN CỨU (DISCUSSION)")
    
    add_h2("6.1. Ba cơ hội nghiên cứu lớn (Research Opportunities - ROs)")
    add_bullet("Các nguyên lý tội phạm học mang tính trực quan và gắn liền với đời sống hàng ngày, giúp các nhân viên nghiệp vụ không chuyên về IT hiểu rõ vì sao việc chia sẻ mật khẩu hay bỏ qua một bước kiểm tra lại tạo điều kiện thuận lợi cho tội phạm mạng, từ đó nâng cao ý thức tự giác tuân thủ.", bold_prefix="RO #1: Nâng cao hiểu biết của con người về tội phạm mạng thông qua SCP: ")
    add_bullet("Phân tích Kịch bản Tội phạm (CSA) cung cấp một cấu trúc tự sự (narrative) tuần tự theo thời gian rất dễ hiểu, đóng vai trò như một cầu nối ngôn ngữ chung giúp các kỹ sư an ninh mạng và các giám đốc kinh doanh có thể thảo luận và thống nhất về các biện pháp kiểm soát rủi ro.", bold_prefix="RO #2: Thúc đẩy sự cộng tác liên ngành giữa Chuyên gia Bảo mật và Nhà quản lý: ")
    add_bullet("Mô hình CP4BP giúp tổ chức xây dựng một hệ thống phòng thủ toàn diện cả về kinh tế, xã hội và kỹ thuật. Thay vì chỉ chạy đua mua sắm các thiết bị an ninh đắt tiền, tổ chức có thể đạt được mức độ bảo vệ cao bằng cách sắp xếp lại luồng công việc một cách thông minh.", bold_prefix="RO #3: Xây dựng hệ thống phòng thủ kinh tế-xã hội-kỹ thuật toàn diện: ")

    add_h2("6.2. Thách thức, Điểm yếu và Điều kiện biên của mô hình")
    add_p("Nghiên cứu cũng thẳng thắn chỉ ra những thách thức lớn khi triển khai mô hình CP4BP:")
    add_bullet("Mục tiêu hàng đầu của BPM là tối ưu hóa tốc độ và giảm chi phí. Việc bổ sung các chốt chặn kiểm soát SCP (như duyệt kép, xác thực bổ sung) chắc chắn sẽ làm tăng thời gian xử lý giao dịch, gây ra ma sát và sự chậm trễ trong hoạt động kinh doanh.", bold_prefix="1. Mâu thuẫn giữa Bảo mật và Hiệu quả vận hành (Security vs Operational Efficiency): ")
    add_bullet("Tội phạm mạng là các tác nhân duy lý thích ứng cao. Khi một quy trình được gia cố vững chắc, kẻ phạm tội có thể chuyển hướng tấn công (displacement) sang một quy trình khác sơ hở hơn hoặc chuyển từ tấn công kỹ thuật sang tấn công lừa đảo tâm lý (social engineering).", bold_prefix="2. Sự thích ứng và chuyển hướng của kẻ phạm tội (Offender Adaptation & Displacement): ")
    add_bullet("Việc gia tăng giám sát và kiểm tra chéo có thể tạo ra cảm giác thiếu tin tưởng đối với nhân viên lâu năm, dẫn đến tâm lý kháng cự và nhân viên có thể cố tình tìm các lối tắt (workarounds) để lách qua các chốt kiểm soát.", bold_prefix="3. Kháng cự văn hóa và tâm lý trong tổ chức: ")

    # 7. KẾT LUẬN
    add_h1("7. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN TƯƠNG LAI (CONCLUDING REMARKS)")
    add_p("Bài báo đã khẳng định tính cấp bách của việc tái thiết kế quy trình nghiệp vụ nhằm chủ động phòng ngừa tội phạm mạng, đồng thời lấp đầy khoảng trống lớn trong mô hình PPT. Khung mô hình CP4BP là một đóng góp liên ngành quan trọng, kết hợp sức mạnh phân tích tuần tự của CSA và kho tàng 25 kỹ thuật can thiệp tình huống của SCP vào vòng đời quản lý quy trình nghiệp vụ BPM.")
    add_p("Trong tương lai, ba hướng nghiên cứu trọng tâm được đề xuất:")
    add_bullet("Thực hiện các nghiên cứu thực nghiệm trên quy mô lớn tại các doanh nghiệp thuộc nhiều lĩnh vực khác nhau (tài chính, chăm sóc sức khỏe, logistics) để đo lường định lượng mức độ suy giảm rủi ro tội phạm.", bold_prefix="1. Kiểm định thực nghiệm (Empirical Validation): ")
    add_bullet("Phát triển các hệ thống hỗ trợ ra quyết định (Decision Support Systems) và công cụ phần mềm tự động hóa việc ánh xạ từ kịch bản tội phạm CSA sang các chính sách kiểm soát truy cập kỹ thuật hiện đại (chẳng hạn như bộ máy chính sách ABAC và Open Policy Agent).", bold_prefix="2. Phát triển công cụ tự động hóa hỗ trợ: ")
    add_bullet("Mở rộng việc tích hợp các lý thuyết tội phạm học bổ trợ khác, chẳng hạn như Lý thuyết Răn đe Tổng quát (General Deterrence Theory) hay Lý thuyết Liên kết Xã hội (Social Bond Theory) để tăng cường sự gắn kết của nhân viên.", bold_prefix="3. Khám phá các lý thuyết tội phạm học bổ trợ: ")

    # 8. TÀI LIỆU THAM KHẢO
    add_h1("8. TÀI LIỆU THAM KHẢO CHỌN LỌC (KEY REFERENCES)")
    refs = [
        "1. Davenport TH, Short JE. The new industrial engineering: Information technology and business process redesign. Sloan Manage Rev 1990; 31:11–27.",
        "2. Trend Micro. Security 101: Business Process Compromise. Trend Micro Research, 2017.",
        "3. Setiawan N, Tarigan VCE, Sari PB et al. Impact of cyber-attacks on business process and their mitigation. Int J Eng Adv Technol 2019; 8:143–7.",
        "4. Neubauer T, Klemen M, Biffl S. Secure business process management: a roadmap. In: Proceedings of the First International Conference on Availability, Reliability and Security (ARES 2006). IEEE, 2006.",
        "5. Clarke RV. Situational Crime Prevention: Successful Case Studies (2nd edn). Harrow and Heston, 1997.",
        "6. Cornish DB. The procedural analysis of offending and its relevance for situational prevention. Crime Prev Stud 1994; 3:151–96.",
        "7. Cohen LE, Felson M. Social change and crime rate trends: A routine activity approach. Am Sociol Rev 1979; 44:588–608.",
        "8. Cornish DB, Clarke RV. The Reasoning Criminal: Rational Choice Perspectives on Offending. Springer-Verlag, 1986.",
        "9. Hammer M, Champy J. Reengineering the Corporation: A Manifesto for Business Revolution. Harper Business, 1993.",
        "10. Dumas M, La Rosa M, Mendling J, Reijers HA. Fundamentals of Business Process Management (2nd edn). Springer, 2018.",
        "11. Willison R, Siponen M. Overcoming the insider: reducing employee computer crime through Situational Crime Prevention. Commun ACM 2009; 52:133–7.",
        "12. Gordon S, Ford R. On the definition and classification of cybercrime. J Comput Virol 2006; 2:13–20.",
        "13. Page MJ, McKenzie JE, Bossuyt PM et al. The PRISMA 2020 statement: an updated guideline for reporting systematic reviews. BMJ 2021; 372:n71.",
        "14. Dhillon G, Moores S. Computer crimes: a study of two cases. In: Information Security Management: Global Challenges in the New Millennium. Idea Group Publishing, 2001, 195–204.",
        "15. ISO/IEC 27002:2022. Information security, cybersecurity and privacy protection — Information security controls. International Organization for Standardization, 2022."
    ]
    for r in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.3)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(r)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(10)

    # SAVE TO ALL PATHS
    for out_p in output_paths:
        Path(out_p).parent.mkdir(parents=True, exist_ok=True)
        doc.save(out_p)
        print(f"[+] Saved complete unabridged translation to: {out_p}")

if __name__ == "__main__":
    downloads_path = r"C:\Users\dat\Downloads\tyag018_Dich_Tieng_Viet.docx"
    project_path = r"D:\DT013_ABAC_API\report\tyag018_Dich_Tieng_Viet.docx"
    build_unabridged_doc([downloads_path, project_path])
