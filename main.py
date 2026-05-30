#!/usr/bin/env python3
"""
Main entry point for the Lesson Plan Application
Ứng dụng Soạn Giáo Án - Cơ Điện Lạnh
"""

import sys
import os

# Add current directory to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from gui.main_window import main


if __name__ == "__main__":
    main()
