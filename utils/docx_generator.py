"""
Module for generating lesson plan documents in .docx format
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from datetime import datetime


class LessonPlanGenerator:
    """Generate lesson plan documents"""

    def __init__(self):
        self.doc = None

    def create_lesson_plan(self, lesson_data):
        """
        Create a lesson plan document with the provided data
        
        Args:
            lesson_data (dict): Dictionary containing lesson information
        
        Returns:
            Document: Generated Word document
        """
        self.doc = Document()
        self._set_document_margins()
        self._add_header(lesson_data)
        self._add_objectives(lesson_data)
        self._add_materials(lesson_data)
        self._add_teaching_methods(lesson_data)
        self._add_class_preparation(lesson_data)
        self._add_lesson_content(lesson_data)
        self._add_assessment(lesson_data)
        self._add_self_study(lesson_data)
        self._add_reflection(lesson_data)
        self._add_signatures(lesson_data)
        
        return self.doc

    def _set_document_margins(self):
        """Set document margins"""
        sections = self.doc.sections
        for section in sections:
            section.top_margin = Inches(0.5)
            section.bottom_margin = Inches(0.5)
            section.left_margin = Inches(0.75)
            section.right_margin = Inches(0.75)

    def _add_header(self, data):
        """Add lesson plan header"""
        # Lesson plan number and information
        header_table = self.doc.add_table(rows=4, cols=2)
        header_table.autofit = False
        
        rows = header_table.rows
        rows[0].cells[0].text = "GIÁO ÁN SỐ:"
        rows[0].cells[1].text = data.get("lesson_number", "")
        
        rows[1].cells[0].text = "Thời gian thực hiện:"
        rows[1].cells[1].text = data.get("implementation_time", "")
        
        rows[2].cells[0].text = "Tên bài học trước:"
        rows[2].cells[1].text = data.get("previous_lesson", "")
        
        rows[3].cells[0].text = "Thực hiện từ ngày:"
        rows[3].cells[1].text = f"{data.get('start_date', '')} đến ngày: {data.get('end_date', '')}"
        
        # Lesson title
        title = self.doc.add_paragraph()
        title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        title_run = title.add_run("TÊN BÀI: " + data.get("lesson_title", ""))
        title_run.font.size = Pt(14)
        title_run.font.bold = True
        
        # Description if any
        if data.get("lesson_description"):
            desc = self.doc.add_paragraph(data.get("lesson_description", ""))
            desc.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

    def _add_objectives(self, data):
        """Add learning objectives"""
        self.doc.add_heading("MỤC TIÊU CỦA BÀI:", level=1)
        self.doc.add_paragraph("Sau khi học xong bài này người học có khả năng:")
        
        # Knowledge objective
        p = self.doc.add_paragraph()
        p.add_run("Kiến thức: ").bold = True
        p.add_run(data.get("knowledge_objective", ""))
        
        # Skills objective
        p = self.doc.add_paragraph()
        p.add_run("Kỹ năng: ").bold = True
        p.add_run(data.get("skills_objective", ""))
        
        # Attitude/Competency objective
        p = self.doc.add_paragraph()
        p.add_run("Năng lực tự chủ và trách nhiệm: ").bold = True
        p.add_run(data.get("competency_objective", ""))

    def _add_materials(self, data):
        """Add teaching materials and equipment"""
        self.doc.add_heading("ĐỒ DÙNG VÀ TRANG THIẾT BỊ DẠY HỌC:", level=1)
        
        materials = data.get("materials", [])
        if isinstance(materials, list):
            for material in materials:
                self.doc.add_paragraph(material, style='List Bullet')
        else:
            self.doc.add_paragraph(materials, style='List Bullet')

    def _add_teaching_methods(self, data):
        """Add teaching methods"""
        self.doc.add_heading("HÌNH THỨC TỔ CHỨC DẠY HỌC:", level=1)
        
        methods = data.get("teaching_methods", [])
        if isinstance(methods, list):
            for method in methods:
                self.doc.add_paragraph(method, style='List Bullet')
        else:
            self.doc.add_paragraph(methods, style='List Bullet')

    def _add_class_preparation(self, data):
        """Add class preparation section"""
        self.doc.add_heading("I. ỔN ĐỊNH LỚP HỌC:", level=1)
        
        p = self.doc.add_paragraph()
        p.add_run("Thời gian: ").bold = True
        p.add_run(data.get("preparation_time", ""))
        
        p = self.doc.add_paragraph()
        p.add_run("Nội dung thực hiện: ").bold = True
        p.add_run(data.get("preparation_content", ""))

    def _add_lesson_content(self, data):
        """Add main lesson content"""
        self.doc.add_heading("II. THỰC HIỆN BÀI HỌC:", level=1)
        
        # Create table for lesson content
        table = self.doc.add_table(rows=6, cols=5)
        table.style = 'Light Grid Accent 1'
        
        # Header row
        header_cells = table.rows[0].cells
        header_cells[0].text = "TT"
        header_cells[1].text = "NỘI DUNG"
        header_cells[2].text = "HOẠT ĐỘNG CỦA GIÁO VIÊN"
        header_cells[3].text = "HOẠT ĐỘNG CỦA HỌC SINH"
        header_cells[4].text = "THỜI GIAN"
        
        # Content rows
        lesson_sections = data.get("lesson_sections", [
            {"number": 1, "title": "Dẫn nhập", "teacher_activity": "", "student_activity": "", "time": ""},
            {"number": 2, "title": "Giới thiệu chủ đề", "teacher_activity": "", "student_activity": "", "time": ""},
            {"number": 3, "title": "Giải quyết vấn đề", "teacher_activity": "", "student_activity": "", "time": ""},
            {"number": 4, "title": "Kết thúc vấn đề", "teacher_activity": "", "student_activity": "", "time": ""},
            {"number": 5, "title": "Hướng dẫn tự học", "teacher_activity": "", "student_activity": "", "time": ""}
        ])
        
        for idx, section in enumerate(lesson_sections, 1):
            row = table.rows[idx]
            row.cells[0].text = str(section.get("number", idx))
            row.cells[1].text = section.get("title", "")
            row.cells[2].text = section.get("teacher_activity", "")
            row.cells[3].text = section.get("student_activity", "")
            row.cells[4].text = section.get("time", "")

    def _add_assessment(self, data):
        """Add assessment/reflection section"""
        self.doc.add_heading("III. RÚT KINH NGHIỆM TỔ CHỨC THỰC HIỆN:", level=1)
        
        assessment = data.get("assessment", "")
        self.doc.add_paragraph(assessment)

    def _add_self_study(self, data):
        """Add self-study guidance"""
        self.doc.add_heading("IV. HƯỚNG DẪN TỰ HỌC:", level=1)
        
        self_study = data.get("self_study", "")
        self.doc.add_paragraph(self_study)

    def _add_reflection(self, data):
        """Add teacher reflection"""
        self.doc.add_heading("V. NHẬN XÉT VÀ KIẾN NGHỊ:", level=1)
        
        reflection = data.get("reflection", "")
        self.doc.add_paragraph(reflection)

    def _add_signatures(self, data):
        """Add signature section"""
        self.doc.add_paragraph()
        
        signature_table = self.doc.add_table(rows=2, cols=4)
        signature_table.autofit = False
        
        header_row = signature_table.rows[0]
        header_row.cells[0].text = "TRƯỞNG KHOA"
        header_row.cells[1].text = "TRƯỞNG TỔ MÔN"
        header_row.cells[2].text = "GIÁO VIÊN"
        header_row.cells[3].text = f"Ngày {datetime.now().day} tháng {datetime.now().month} năm {datetime.now().year}"
        
        signature_row = signature_table.rows[1]
        signature_row.cells[0].text = data.get("head_of_department", "")
        signature_row.cells[1].text = data.get("head_of_group", "")
        signature_row.cells[2].text = data.get("teacher_name", "")
        signature_row.cells[3].text = ""

    def save_document(self, filename):
        """Save document to file"""
        self.doc.save(filename)
