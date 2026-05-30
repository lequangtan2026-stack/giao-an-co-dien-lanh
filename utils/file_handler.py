"""
Module for handling file operations
"""

import os
import json
from pathlib import Path
from datetime import datetime


class FileHandler:
    """Handle file operations for lesson plans"""

    def __init__(self, output_dir="output"):
        self.output_dir = output_dir
        self._create_output_directory()

    def _create_output_directory(self):
        """Create output directory if it doesn't exist"""
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)

    def generate_filename(self, subject_name, lesson_number):
        """Generate a filename for the lesson plan"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        sanitized_subject = subject_name.replace(" ", "_").replace("/", "_")
        filename = f"Giao_an_{sanitized_subject}_{lesson_number}_{timestamp}.docx"
        return os.path.join(self.output_dir, filename)

    def save_lesson_data(self, lesson_data, json_filename=None):
        """Save lesson data to JSON file for backup"""
        if json_filename is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            json_filename = f"lesson_data_{timestamp}.json"
        
        filepath = os.path.join(self.output_dir, json_filename)
        
        with open(filepath, 'w', encoding='utf-8') as f:
            json.dump(lesson_data, f, ensure_ascii=False, indent=2)
        
        return filepath

    def load_lesson_data(self, json_filename):
        """Load lesson data from JSON file"""
        filepath = os.path.join(self.output_dir, json_filename)
        
        if not os.path.exists(filepath):
            return None
        
        with open(filepath, 'r', encoding='utf-8') as f:
            return json.load(f)

    def get_output_directory(self):
        """Get the output directory path"""
        return os.path.abspath(self.output_dir)

    def list_saved_lessons(self):
        """List all saved lesson plans"""
        lessons = []
        if os.path.exists(self.output_dir):
            for file in os.listdir(self.output_dir):
                if file.endswith('.docx') or file.endswith('.json'):
                    filepath = os.path.join(self.output_dir, file)
                    file_size = os.path.getsize(filepath)
                    modified_time = os.path.getmtime(filepath)
                    lessons.append({
                        'filename': file,
                        'path': filepath,
                        'size': file_size,
                        'modified': datetime.fromtimestamp(modified_time)
                    })
        return sorted(lessons, key=lambda x: x['modified'], reverse=True)
