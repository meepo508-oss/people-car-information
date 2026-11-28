"""จุดเริ่มต้นสำหรับ Vercel (Python Serverless Function)"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from app.main import app  # noqa: E402,F401
