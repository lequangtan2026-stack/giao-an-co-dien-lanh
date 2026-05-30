"""
Main GUI window for the lesson plan application
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
from datetime import datetime
import sys

# Add parent directory to path for imports
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from utils.docx_generator import LessonPlanGenerator
from utils.file_handler import FileHandler


class LessonPlanApp:
    """Main application class for lesson plan creation"""

    def __init__(self, root):
        self.root = root
        self.root.title("Soạn Giáo Án - Cơ Điện Lạnh")
        self.root.geometry("1000x700")
        
        self.file_handler = FileHandler()
        self.lesson_generator = LessonPlanGenerator()
        self.current_lesson_data = {}
        
        self._load_subjects()
        self._create_widgets()

    def _load_subjects(self):
        """Load subjects from JSON configuration"""
        config_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 
                                   "config", "subjects.json")
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
                self.subjects = data.get('subjects', [])
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể tải danh mục chuyên đề: {str(e)}")
            self.subjects = []

    def _create_widgets(self):
        """Create GUI widgets"""
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Title
        title_label = ttk.Label(main_frame, text="SOẠN GIÁO ÁN - CƠ ĐIỆN LẠNH", 
                               font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=10)
        
        # Create notebook (tabs)
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Tabs
        self._create_basic_info_tab()
        self._create_objectives_tab()
        self._create_content_tab()
        self._create_lesson_sections_tab()
        
        # Button frame
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=2, column=0, columnspan=2, pady=10, sticky=(tk.W, tk.E))
        
        ttk.Button(button_frame, text="Lưu Giáo Án (.docx)", 
                  command=self._save_lesson_plan).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Xóa Tất Cả", 
                  command=self._clear_all).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Mở Thư Mục Lưu", 
                  command=self._open_output_folder).pack(side=tk.LEFT, padx=5)

    def _create_basic_info_tab(self):
        """Create basic information tab"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Thông Tin Cơ Bản")
        
        frame = ttk.Frame(tab, padding="10")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Lesson number
        ttk.Label(frame, text="Số Giáo Án:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.lesson_number = ttk.Entry(frame, width=30)
        self.lesson_number.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Subject
        ttk.Label(frame, text="Chuyên Đề:").grid(row=1, column=0, sticky=tk.W, pady=5)
        subject_names = [s['name'] for s in self.subjects]
        self.subject_combo = ttk.Combobox(frame, values=subject_names, width=28, state='readonly')
        self.subject_combo.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Lesson title
        ttk.Label(frame, text="Tên Bài Học:").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.lesson_title = ttk.Entry(frame, width=30)
        self.lesson_title.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Previous lesson
        ttk.Label(frame, text="Bài Học Trước:").grid(row=3, column=0, sticky=tk.W, pady=5)
        self.previous_lesson = ttk.Entry(frame, width=30)
        self.previous_lesson.grid(row=3, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Start date
        ttk.Label(frame, text="Ngày Bắt Đầu:").grid(row=4, column=0, sticky=tk.W, pady=5)
        self.start_date = ttk.Entry(frame, width=30)
        self.start_date.grid(row=4, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # End date
        ttk.Label(frame, text="Ngày Kết Thúc:").grid(row=5, column=0, sticky=tk.W, pady=5)
        self.end_date = ttk.Entry(frame, width=30)
        self.end_date.grid(row=5, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Implementation time
        ttk.Label(frame, text="Thời Gian Thực Hiện:").grid(row=6, column=0, sticky=tk.W, pady=5)
        self.implementation_time = ttk.Entry(frame, width=30)
        self.implementation_time.grid(row=6, column=1, sticky=(tk.W, tk.E), pady=5)

    def _create_objectives_tab(self):
        """Create objectives tab"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Mục Tiêu")
        
        frame = ttk.Frame(tab, padding="10")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Knowledge objective
        ttk.Label(frame, text="Mục Tiêu Kiến Thức:").grid(row=0, column=0, sticky=(tk.W, tk.N), pady=5)
        self.knowledge_objective = tk.Text(frame, height=4, width=70)
        self.knowledge_objective.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Skills objective
        ttk.Label(frame, text="Mục Tiêu Kỹ Năng:").grid(row=1, column=0, sticky=(tk.W, tk.N), pady=5)
        self.skills_objective = tk.Text(frame, height=4, width=70)
        self.skills_objective.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Competency objective
        ttk.Label(frame, text="Mục Tiêu Năng Lực:").grid(row=2, column=0, sticky=(tk.W, tk.N), pady=5)
        self.competency_objective = tk.Text(frame, height=4, width=70)
        self.competency_objective.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5)

    def _create_content_tab(self):
        """Create content tab"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Nội Dung & Trang Thiết Bị")
        
        frame = ttk.Frame(tab, padding="10")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Materials
        ttk.Label(frame, text="Đồ Dùng & Trang Thiết Bị:").grid(row=0, column=0, sticky=(tk.W, tk.N), pady=5)
        self.materials = tk.Text(frame, height=6, width=70)
        self.materials.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Teaching methods
        ttk.Label(frame, text="Hình Thức Tổ Chức Dạy Học:").grid(row=1, column=0, sticky=(tk.W, tk.N), pady=5)
        self.teaching_methods = tk.Text(frame, height=6, width=70)
        self.teaching_methods.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Preparation content
        ttk.Label(frame, text="Nội Dung Ổn Định Lớp Học:").grid(row=2, column=0, sticky=(tk.W, tk.N), pady=5)
        self.preparation_content = tk.Text(frame, height=4, width=70)
        self.preparation_content.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5)

    def _create_lesson_sections_tab(self):
        """Create lesson sections tab"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Nội Dung Bài Học")
        
        frame = ttk.Frame(tab, padding="10")
        frame.pack(fill=tk.BOTH, expand=True)
        
        # Create text area for lesson sections
        ttk.Label(frame, text="Nội Dung Chi Tiết Các Phần Bài Học:").pack(anchor=tk.W, pady=5)
        self.lesson_sections = tk.Text(frame, height=20, width=80)
        self.lesson_sections.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # Instructions
        instructions = ttk.Label(frame, 
                                text="Hướng dẫn: Nhập từng phần bài học (1. Dẫn nhập, 2. Giới thiệu chủ đề, "
                                     "3. Giải quyết vấn đề, 4. Kết thúc vấn đề, 5. Hướng dẫn tự học)",
                                foreground="gray")
        instructions.pack(anchor=tk.W)

    def _collect_form_data(self):
        """Collect data from all form fields"""
        data = {
            'lesson_number': self.lesson_number.get(),
            'subject': self.subject_combo.get(),
            'lesson_title': self.lesson_title.get(),
            'previous_lesson': self.previous_lesson.get(),
            'start_date': self.start_date.get(),
            'end_date': self.end_date.get(),
            'implementation_time': self.implementation_time.get(),
            'knowledge_objective': self.knowledge_objective.get("1.0", tk.END).strip(),
            'skills_objective': self.skills_objective.get("1.0", tk.END).strip(),
            'competency_objective': self.competency_objective.get("1.0", tk.END).strip(),
            'materials': self.materials.get("1.0", tk.END).strip(),
            'teaching_methods': self.teaching_methods.get("1.0", tk.END).strip(),
            'preparation_content': self.preparation_content.get("1.0", tk.END).strip(),
            'lesson_sections': self.lesson_sections.get("1.0", tk.END).strip(),
        }
        return data

    def _save_lesson_plan(self):
        """Save lesson plan to DOCX file"""
        data = self._collect_form_data()
        
        # Validate required fields
        if not data['lesson_title'] or not data['subject']:
            messagebox.showwarning("Cảnh báo", "Vui lòng nhập Tên Bài Học và chọn Chuyên Đề!")
            return
        
        try:
            # Generate document
            doc = self.lesson_generator.create_lesson_plan(data)
            
            # Generate filename
            filename = self.file_handler.generate_filename(
                data['subject'], 
                data['lesson_number']
            )
            
            # Save document
            self.lesson_generator.save_document(filename)
            
            # Save data as JSON backup
            self.file_handler.save_lesson_data(data)
            
            messagebox.showinfo("Thành Công", f"Giáo án đã được lưu:\n{filename}")
            
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể lưu giáo án: {str(e)}")

    def _clear_all(self):
        """Clear all form fields"""
        if messagebox.askyesno("Xác Nhận", "Bạn có chắc chắn muốn xóa tất cả thông tin?"):
            self.lesson_number.delete(0, tk.END)
            self.subject_combo.set('')
            self.lesson_title.delete(0, tk.END)
            self.previous_lesson.delete(0, tk.END)
            self.start_date.delete(0, tk.END)
            self.end_date.delete(0, tk.END)
            self.implementation_time.delete(0, tk.END)
            self.knowledge_objective.delete("1.0", tk.END)
            self.skills_objective.delete("1.0", tk.END)
            self.competency_objective.delete("1.0", tk.END)
            self.materials.delete("1.0", tk.END)
            self.teaching_methods.delete("1.0", tk.END)
            self.preparation_content.delete("1.0", tk.END)
            self.lesson_sections.delete("1.0", tk.END)

    def _open_output_folder(self):
        """Open the output folder in file explorer"""
        folder_path = self.file_handler.get_output_directory()
        try:
            if os.name == 'nt':  # Windows
                os.startfile(folder_path)
            elif os.name == 'posix':  # macOS and Linux
                os.system(f'open "{folder_path}"')
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể mở thư mục: {str(e)}")


def main():
    """Main entry point"""
    root = tk.Tk()
    app = LessonPlanApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
