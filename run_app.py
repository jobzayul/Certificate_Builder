"""
run_app.py - ตัวเปิดโปรแกรมหน้าต่างกราฟิก (GUI) Automate Certificate Engine
"""

import sys
import os

# เพิ่มพาธโปรเจกต์
current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)

from cert_pipeline.app_gui import launch

if __name__ == "__main__":
    print("🚀 กำลังเปิดหน้าต่างโปรแกรม Automate HK Certificate Engine...")
    launch()
