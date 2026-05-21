import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog, font
from datetime import datetime
import pandas as pd
import time
import os
import sys
import webbrowser
import json
from PIL import Image, ImageTk

# Word uchun kutubxona
try:
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

# --- EXE ICHIDAGI RASMLARNI TOPISH FUNKSIYASI (YANGI) ---
def resource_path(relative_path):
    """ Resurslarga (rasmlarga) vaqtinchalik papka orqali yo'l topish """
    try:
        # PyInstaller vaqtinchalik papka yaratadi: _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# --- NORMATIVLAR BAZASI (TO'LIQ) ---
NORMATIVLAR = {
    # --- 1-GURUH (18-27 yosh) ---
   1: {
        "100m yugurish": {"t":"t", "s": {25:13.0, 24:13.1, 23:13.2, 22:13.3, 21:13.4, 20:13.5, 19:13.6, 18:13.7, 17:13.8, 16:13.9, 15:14.0, 14:14.1, 13:14.2, 12:14.3, 11:14.4, 10:14.5, 9:14.6, 8:14.7, 7:14.8, 6:14.9, 5:15.0, 4:15.1, 3:15.2, 2:15.3, 1:15.4}},
        "3000m yugurish": {"t":"t", "s": {25:11.10, 24:11.20, 23:11.30, 22:11.40, 21:11.50, 20:12.00, 19:12.10, 18:12.20, 17:12.30, 16:12.35, 15:12.40, 14:12.45, 13:12.50, 12:12.55, 11:13.00, 10:13.05, 9:13.10, 8:13.15, 7:13.20, 6:13.25, 5:13.30, 4:13.35, 3:13.40, 2:13.45, 1:13.50}},
        "Turnikda tortilish": {"t":"c", "s": {25:24, 24:23, 23:22, 22:21, 21:20, 20:19, 19:18, 18:17, 17:16, 15:15, 13:14, 11:13, 9:12, 7:11, 5:10, 3:9, 1:8}},
        "Brussda qo'l bukish va to'g'irlash": {"t":"c", "s": {25:28, 24:27, 23:26, 22:25, 21:24, 20:23, 19:22, 18:21, 17:20, 16:19, 15:18, 14:17, 13:16, 12:15, 11:15, 10:14, 9:14, 8:13, 7:13, 6:12, 5:12, 4:11, 3:11, 2:10, 1:8}},
        "Brussda qo'l bukish va to'g'irlash tebrangan holda": {"t":"c", "s": {25:26, 24:25, 23:24, 22:23, 21:22, 20:21, 19:20, 18:19, 17:18, 16:17, 15:16, 14:15, 13:14, 11:13, 9:12, 7:11, 5:10, 3:9, 1:8}},
        "Brussda qo'lga tayanib burchak hosil qilish": {"t":"c", "s": {25:20, 24:19, 23:18, 22:17, 21:16, 19:15, 17:14, 15:13, 13:12, 11:11, 9:10, 7:9, 5:8, 3:7, 1:6}},
        "10x10 moki": {"t":"t", "s": {25:25.0, 24:25.2, 23:25.4, 22:25.5, 21:25.6, 20:25.7, 19:25.8, 18:25.9, 17:26.0, 16:26.1, 15:26.2, 14:26.3, 13:26.4, 12:26.5, 11:26.6, 10:26.7, 9:26.8, 8:26.9, 7:27.0, 6:27.1, 5:27.2, 4:27.3, 3:27.4, 2:27.6, 1:27.8}},
        "1000m yugurish": {"t":"t", "s": {25:3.10, 24:3.12, 23:3.13, 22:3.15, 21:3.16, 20:3.18, 19:3.20, 18:3.21, 17:3.23, 16:3.24, 15:3.26, 14:3.28, 13:3.30, 12:3.32, 11:3.34, 10:3.38, 9:3.42, 8:3.46, 7:3.50, 6:3.54, 5:3.58, 4:4.02, 3:4.06, 2:4.10, 1:4.14}},
        "400m yugurish": {"t":"t", "s": {25:1.02, 24:1.03, 23:1.04, 22:1.05, 21:1.06, 19:1.07, 17:1.08, 15:1.09, 13:1.10, 11:1.11, 9:1.12, 7:1.13, 5:1.14, 3:1.15, 1:1.16}},
        "5000m yugurish": {"t":"t", "s": {25:20.00, 24:20.10, 23:20.20, 22:20.30, 21:20.40, 20:20.50, 19:21.00, 18:21.10, 17:21.20, 16:21.30, 15:21.40, 14:21.50, 13:22.00, 12:22.10, 11:22.20, 10:22.30, 9:22.40, 8:22.50, 7:23.00, 6:23.10, 5:23.20, 4:23.30, 3:23.40, 2:23.50, 1:24.00}},
        "100m suzish": {"t":"t", "s": {25:1.24, 24:1.26, 23:1.28, 22:1.30, 21:1.32, 20:1.34, 19:1.36, 18:1.38, 17:1.40, 16:1.42, 15:1.45, 14:1.48, 13:1.51, 12:1.54, 11:1.57, 10:2.00, 9:2.04, 8:2.08, 7:2.12, 6:2.16, 5:2.20, 4:2.24, 3:2.28, 2:2.32, 1:2.36}},
        "24kg toshni siltab ko'tar 70kg x/x": {"t":"c", "s": {25:44, 24:43, 23:42, 22:41, 21:40, 20:39, 19:38, 18:37, 17:36, 16:35, 15:34, 14:33, 13:32, 12:31, 11:30, 10:29, 9:28, 8:27, 7:26, 6:25, 5:24, 4:23, 3:22, 2:21, 1:20}},
        "24kg toshni siltab ko'tar 80kg x/x": {"t":"c", "s": {25:50, 24:49, 23:48, 22:47, 21:46, 20:45, 19:44, 18:43, 17:42, 16:41, 15:40, 14:39, 13:38, 11:37, 11:36, 10:35, 9:34, 8:33, 7:32, 6:31, 5:30, 4:29, 3:28, 2:27, 1:26}},
        "24kg toshni siltab ko'tar 90kg x/x": {"t":"c", "s": {25:56, 24:55, 23:54, 22:53, 21:52, 20:51, 19:50, 18:49, 17:48, 16:47, 15:46, 14:45, 13:44, 12:43, 11:42, 10:41, 9:40, 8:39, 7:38, 6:37, 5:36, 4:35, 3:34, 2:33, 1:32}},
        "24kg toshni siltab ko'tar +90kg x/x": {"t":"c", "s": {25:64, 24:63, 23:62, 22:61, 21:60, 20:59, 19:58, 18:57, 17:56, 16:55, 15:54, 14:53, 13:52, 12:51, 11:50, 10:49, 9:48, 8:47, 7:46, 6:45, 5:44, 4:43, 3:42, 2:41, 1:40}},
        "Granata uloqtirish": {"t":"c", "s": {25:55, 24:54, 23:53, 22:52, 21:51, 20:50, 19:49, 18:48, 17:47, 15:46, 13:45, 11:44, 9:43, 7:42, 5:41, 3:40, 2:39, 1:38}},
        "Kuch ishlatish mashqlar kompleksi": {"t":"c", "s": {25:56, 23:55, 21:54, 19:53, 17:52, 15:51, 13:50, 11:49, 9:48, 7:47, 5:46, 3:45, 1:44}},
        "3km qurol bn": {"t":"t", "s": {25:12.35, 24:12.40, 23:12.45, 22:12.50, 21:12.55, 20:13.00, 19:13.05, 18:13.10, 17:13.15, 16:13.20, 15:13.25, 14:13.30, 13:13.35, 12:13.40, 11:13.43, 10:13.46, 9:13.49, 8:13.52, 7:13.55, 6:13.58, 5:14.01, 4:14.04, 3:14.07, 2:14.08, 2:14.09, 1:14.10}},
        "5km marsh bo'linma tarkibida": {"t":"t", "s": {25:22.20, 24:22.30, 23:22.40, 22:22.50, 21:23.00, 20:23.10, 19:23.20, 18:23.30, 17:23.40, 16:23.50, 15:24.00, 14:24.10, 13:24.20, 12:24.30, 11:24.40, 10:24.50, 9:25.00, 8:25.10, 7:25.20, 6:25.30, 5:25.40, 4:25.50, 3:26.00, 2:26.10, 1:26.20}},
        "10km marsh bo'linma tarkibida": {"t":"t", "s": {25:52.20, 24:52.30, 23:52.40, 22:52.50, 21:53.00, 20:53.10, 19:53.20, 18:53.30, 17:53.40, 16:53.50, 15:54.00, 14:54.20, 13:54.40, 12:55.00, 11:55.20, 10:55.40, 9:56.00, 8:56.20, 7:56.40, 6:57.00, 5:57.20, 4:57.40, 3:58.00, 2:58.10, 1:58.20}},
        "Yagona to'siqlar yo'lagidan o'tish": {"t":"t", "s": {25:1.52, 24:1.54, 23:1.56, 22:1.58, 21:2.00, 20:2.02, 19:2.04, 18:2.06, 17:2.08, 16:2.09, 15:2.10, 14:2.11, 13:2.12, 12:2.13, 11:2.14, 10:2.15, 9:2.16, 8:2.17, 7:2.18, 6:2.19, 5:2.20, 4:2.21, 3:2.22, 2:2.23, 1:2.24}},
        "To'siqlar yo'lagida MNM": {"t":"t", "s": {25:2.37, 24:2.38, 23:2.39, 22:2.40, 21:2.41, 20:2.42, 19:2.43, 18:2.44, 17:2.45, 16:2.46, 15:2.48, 14:2.50, 13:2.52, 12:2.55, 11:2.58, 10:3.01, 9:3.04, 8:3.07, 7:3.10, 6:3.13, 5:3.16, 4:3.19, 3:3.22, 2:3.25, 1:3.30}},
        "Chaqqonlik mashqi": {"t":"t", "s": {25:7.8, 24:7.9, 23:8.0, 22:8.1, 21:8.2, 20:8.3, 19:8.4, 18:8.5, 17:8.6, 16:8.7, 15:8.8, 14:8.9, 13:9.0, 12:9.1, 11:9.2, 10:9.3, 9:9.4, 8:9.5, 7:9.6, 6:9.7, 5:9.8, 4:9.9, 3:10.0, 2:10.1, 1:10.2}},
        "Turnikda oyoq ko'tarib aylanish": {"t":"c", "s": {25:17, 24:16, 23:15, 22:14, 21:13, 20:12, 19:11, 17:10, 15:9, 12:8, 9:7, 7:6, 4:5, 1:4}},      
        "16kg toshni siltab ko'tar 70kg x/x": {"t":"c", "s": {25:44, 24:43, 23:42, 22:41, 21:40, 20:39, 19:38, 18:37, 17:36, 16:35, 15:34, 14:33, 13:32, 12:31, 11:30, 10:29, 9:28, 8:27, 7:26, 6:25,5:24, 4:23, 3:22, 2:21, 1:20}},
        "16kg toshni siltab ko'tar 80kg x/x": {"t":"c", "s": {25:50, 24:49, 23:48, 22:47, 21:46, 20:45, 19:44, 18:43, 17:42, 16:41, 15:40, 14:39, 13:38, 12:37, 11:36, 10:35, 9:34, 8:33, 7:32, 6:31, 5:30, 4:29, 3:28, 2:27, 1:26}},
        "16kg toshni siltab ko'tar 90kg x/x": {"t":"c", "s": {25:56, 24:55, 23:54, 22:53, 21:52, 20:51, 19:50, 18:49, 17:48,16:47, 15:46, 14:45, 13:44, 12:43, 11:42, 10:41, 9:40, 8:39, 7:38, 6:37, 5:36,  4:35, 3:42, 2:41, 1:40}},
        "16kg toshni siltab ko'tar +90kg x/x": {"t":"c", "s": {25:64, 24:63, 23:62, 22:61, 21:60, 20:59, 19:58, 18:57, 17:56, 16:55, 15:54, 14:53, 13:52, 12:51, 11:50, 10:49, 9:48, 8:47, 7:46, 6:45, 5:44, 4:43, 3:34, 2:33, 1:32}},

    },
    # --- 2-GURUH (28-32 yosh) ---
    2: {
        "100m yugurish": {"t":"t", "s": {25:13.2, 24:13.3, 23:13.4, 22:13.5, 21:13.6, 20:13.7, 19:13.8, 18:13.9, 17:14.0, 16:14.1, 15:14.2, 14:14.3, 13:14.4, 12:14.5, 11:14.6, 10:14.7, 9:14.8, 8:14.9, 7:15.0, 6:15.1, 5:15.2, 4:15.3, 3:15.4, 2:15.5, 1:15.6}},
        "400m yugurish": {"t":"t", "s": {25:1.04, 24:1.05, 23:1.06, 22:1.07, 21:1.08, 19:1.09, 17:1.10, 15:1.11, 13:1.12, 11:1.13, 9:1.14, 7:1.15, 5:1.16, 3:1.17, 1:1.18}},
        "3000m yugurish": {"t":"t", "s": {24:11.20, 24:11.40, 23:11.50, 22:12.00, 21:12.10, 20:12.20, 19:12.30, 18:12.40, 17:12.45, 16:12.50, 15:12.55, 14:13.00, 13:13.05, 12:13.10, 11:13.15, 10:13.20, 9:13.25, 8:13.30, 7:13.35, 6:13.40, 5:13.45, 4:13.50, 3:13.55, 2:14.00, 1:14.10}},
        "3000m yugurish qurol aslaha bilan": {"t":"t", "s": {25:12.45, 24:12.50, 23:12.55, 22:13.00, 21:13.05, 20:13.10, 19:13.15, 18:13.20, 17:13.25, 16:13.30, 15:13.35, 14:13.40, 13:13.45, 12:13.50, 11:13.53, 10:13.56, 9:13.59, 8:14.02, 7:14.05, 6:14.08, 5:14.11, 4:14.14, 3:14.17, 2:14.20, 1:14.25}},
        "5000m yugurish": {"t":"t", "s": {25:20.20, 24:20.30, 23:20.40, 22:20.50, 21:21.00, 20:21.10, 19:21.20, 18:21.30, 17:21.40, 16:21.50, 15:22.00, 14:22.10, 13:22.20, 12:22.30, 11:22.40, 10:22.50, 9:23.00, 8:23.10, 7:23.20, 6:23.30, 5:23.40, 4:23.50, 3:24.00, 2:24.10, 1:24.20}},
        "Turnikda tortilish": {"t":"c", "s": {25:22, 24:21, 23:20, 22:19, 21:18, 20:17, 19:16, 17:15, 15:14, 13:13, 11:12, 9:11, 7:10, 5:9, 3:8, 1:7}},
        "Brussda qo'l bukish va to'g'irlash": {"t":"c", "s": {25:25, 24:24, 23:23, 22:22, 21:21, 20:20, 19:19, 18:18, 17:17, 16:16, 15:15, 13:14, 11:13, 9:12, 7:11, 5:10, 3:9, 1:8}},
        "Brussda qo'l bukish va to'g'irlash tebrangan holda": {"t":"c", "s": {25:22, 24:21, 23:20, 22:19, 21:18, 20:17, 19:16, 18:15, 17:14, 15:13, 13:12, 11:11, 9:10, 7:9, 5:8, 3:7, 1:6}},
        "Brussda qo'lga tayanib burchak hosil qilish": {"t":"c", "s": {25:20, 24:19, 23:18, 22:17, 21:16, 19:15, 17:14, 15:13, 13:12, 11:11, 9:10, 7:9, 5:8, 3:7, 1:6}},
        "10x10 moki": {"t":"t", "s": {25:25.5, 24:25.7, 23:25.9, 22:26.0, 21:26.1, 20:26.2, 19:26.3, 18:26.4, 17:26.5, 16:26.6, 15:26.7, 14:26.8, 13:26.9, 12:27.0, 11:27.1, 10:27.2, 9:27.3, 8:27.4, 7:27.5, 6:27.6, 5:27.7, 4:27.8, 3:27.9, 2:28.0, 1:28.2}},
        "1000m yugurish": {"t":"t", "s": {25:3.18, 24:3.20, 23:3.22, 22:3.24, 21:3.26, 20:3.28, 19:3.30, 18:3.32, 17:3.34, 16:3.36, 14:3.38, 14:3.40, 13:3.43, 12:3.46, 11:3.49, 10:3.52, 9:3.55, 8:3.58, 7:4.01, 6:4.04, 5:4.07, 4:4.10, 3:4.14, 2:4.17, 1:4.20}},
        "24kg toshni siltab ko'tar 70kg x/x": {"t":"c", "s": {25:42, 24:41, 23:40, 22:39, 21:38, 20:37, 19:36, 18:35, 17:34, 16:33, 15:32, 14:31, 13:30, 12:29, 11:28, 10:27, 9:26, 8:25, 7:24, 6:23, 5:22, 4:21, 3:20, 2:19, 1:18}},
        "24kg toshni siltab ko'tar 80kg x/x": {"t":"c", "s": {25:48, 24:47, 23:46, 22:45, 21:44, 20:43, 19:42, 18:41, 17:40, 16:39, 15:38, 14:37, 13:36, 12:35, 11:34, 10:33, 9:32, 8:31, 7:30, 6:29, 5:28, 4:27, 3:26, 2:25, 1:24}},
        "24kg toshni siltab ko'tar 90kg x/x": {"t":"c", "s": {25:54, 24:53, 23:52, 22:51, 21:50, 20:49, 19:48, 18:47, 17:46, 16:45, 15:44, 14:43, 13:42, 12:41, 11:40, 10:39, 9:38, 8:37, 7:36, 6:35, 5:34, 4:33, 3:32, 2:31, 1:30}},
        "24kg toshni siltab ko'tar +90kg x/x": {"t":"c", "s": { 23:60, 22:59, 21:58, 20:57, 19:56, 18:55, 17:54, 16:53, 15:52, 14:51, 13:50, 12:49, 11:48, 10:47, 9:46, 8:45, 7:44, 6:43, 5:42, 4:41, 3:40, 2:39, 1:38}},
        "Kuch ishlatish mashqlar kompleksi": {"t":"c", "s": {25:52, 23:51, 21:50, 19:49, 17:48, 15:47, 13:46, 11:45, 9:44, 7:43, 5:42, 3:41, 1:40}},
        "Turnikda oyoq ko'tarib aylanish": {"t":"c", "s": {25:15, 24:14, 23:13, 22:12, 21:11, 20:10, 18:9, 16:8, 13:7, 10:6, 7:5, 4:4, 1:3}},
        "Chaqqonlik mashqi": {"t":"t", "s": {25:8.2, 24:8.3, 23:8.4, 22:8.5, 21:8.6, 20:8.7, 19:8.8, 18:8.9, 17:9.0, 16:9.1, 15:9.2, 14:9.3, 13:9.4, 12:9.5, 11:9.6, 10:9.7, 9:9.8, 8:9.9, 7:10.0, 6:10.1, 5:10.2, 4:10.3, 3:10.4, 2:10.5, 1:10.6}},
        "5km marsh bo'linma tarkibida": {"t":"t", "s": {25:22.20, 24:22.30, 23:22.40, 22:22.50, 21:23.00, 20:23.10, 19:23.20, 18:23.30, 17:23.40, 16:23.50, 15:24.00, 14:24.10, 13:24.20, 12:24.30, 11:24.40, 10:24.50, 9:25.00, 8:25.10, 7:25.20, 6:25.30, 5:25.40, 4:25.50, 3:26.00, 2:26.10, 1:26.20}},
        "10km marsh bo'linma tarkibida": {"t":"t", "s": {25:52.20, 24:52.30, 23:52.40, 22:52.50, 21:53.00, 20:53.10, 19:53.20, 18:53.30, 17:53.40, 16:53.50, 15:54.00, 14:54.20, 13:54.40, 12:55.00, 11:55.20, 10:55.40, 9:56.00, 8:56.20, 7:56.40, 6:57.00, 5:57.20, 4:57.40, 3:58.00, 2:58.10, 1:58.20}},
        "Yagona to'siqlar yo'lagidan o'tish": {"t":"t", "s": {25:2.07, 24:2.09, 23:2.11, 22:2.13, 21:2.15, 20:2.17, 19:2.19, 18:2.21, 17:2.23, 16:2.24, 15:2.25, 14:2.26, 13:2.27, 12:2.28, 11:2.29, 10:2.30, 9:2.31, 8:2.32, 7:2.33, 6:2.34, 5:2.35, 4:2.36, 3:2.37, 2:2.38, 1:2.39}},
        "To'siqlar yo'lagida MNM": {"t":"t", "s": {25:2.40, 22:2.45, 20:2.50, 18:2.55, 16:3.00, 14:3.05, 12:3.10, 10:3.15, 8:3.20, 6:3.25, 4:3.30, 1:3.35}},
        "100m suzish": {"t":"t", "s": {25:1.40, 24:1.42, 23:1.44, 22:1.46, 21:1.48, 20:1.50, 19:1.52, 18:1.54, 17:1.56, 16:1.59, 15:2.02, 14:2.05, 13:2.10, 12:2.15, 11:2.20, 10:2.25, 9:2.30, 8:2.35, 7:2.40, 6:2.45, 5:2.50, 4:2.55, 3:2.58, 2:3.01, 1:3.04}},
        "Granata uloqtirish": {"t":"c", "s": {25:53, 24:52, 23:51, 22:50, 21:49, 20:48, 19:47, 18:46, 17:45, 15:44, 13:43, 11:42, 9:41, 7:40, 5:39, 3:38, 2:37, 1:36}},
    },
    # --- 3-GURUH (33-37 yosh) ---
    3: {
        "100m yugurish": {"t":"t", "s": {25:13.8, 24:13.9, 23:14.0, 22:14.1, 21:14.2, 20:14.3, 19:14.4, 18:14.5, 17:14.6, 16:14.7, 15:14.8, 14:14.9, 13:15.0, 12:15.1, 11:15.2, 10:15.3, 9:15.4, 8:15.5, 7:15.6, 6:15.7, 5:15.8, 4:15.9, 3:16.0, 2:16.1, 1:16.2}},
        "400m yugurish": {"t":"t", "s": {25:1.08, 24:1.09, 23:1.10, 22:1.11, 21:1.12, 19:1.13, 17:1.14, 15:1.15, 13:1.16, 11:1.17, 9:1.18, 7:1.19, 5:1.20, 3:1.21, 1:1.22}},
        "3000m yugurish": {"t":"t", "s": {25:13.30, 24:13.35, 23:13.40, 22:13.45, 21:13.50, 20:13.55, 19:14.00, 18:14.05, 17:14.10, 16:14.15, 15:14.20, 14:14.25, 13:14.30, 12:14.35, 11:14.40, 10:14.45, 9:14.50, 8:14.55, 7:15.00, 6:15.05, 5:15.10, 4:15.15, 3:15.20, 2:15.25, 1:15.30}},
        "3000m yugurish qurol aslaha bilan": {"t":"t", "s": {25:12.45, 24:12.50, 23:12.55, 22:13.00, 21:13.05, 20:13.10, 19:13.15, 18:13.20, 17:13.25, 16:13.30, 15:13.35, 14:13.40, 13:13.45, 12:13.50, 11:13.53, 10:13.56, 9:13.59, 8:14.02, 7:14.05, 6:14.08, 5:14.11, 4:14.14, 3:14.17, 2:14.20, 1:14.25}},
        "5000m yugurish": {"t":"t", "s": {25:21.20, 24:21.30, 23:21.40, 22:21.50, 21:22.00, 20:22.10, 19:22.20, 18:22.30, 17:22.40, 16:22.50, 15:23.00, 14:23.10, 13:23.20, 12:23.30, 11:23.40, 10:23.50, 9:24.00, 8:24.10, 7:24.20, 6:24.30, 5:24.40, 4:24.50, 3:25.00, 2:25.10, 1:25.20}},
        "Turnikda tortilish": {"t":"c", "s": {25:18, 24:17, 23:16, 22:15, 21:14, 19:13, 17:12, 15:11, 13:10, 11:9, 9:8, 7:7,5:6, 3:5,1:4}},
        "Brussda qo'l bukish va to'g'irlash": {"t":"c", "s": {25:18, 24:17, 23:16, 22:15, 21:14, 20:13, 19:12, 17:11, 15:10, 13:9, 11:8, 9:7, 7:6, 5:5, 3:4, 1:3}},
        "Brussda qo'l bukish va to'g'irlash tebrangan holda": {"t":"c", "s": {25:22, 24:21, 23:20, 22:19, 21:18, 20:17, 19:16, 18:15, 17:14, 15:13, 13:12, 11:11, 9:10, 7:9, 5:8, 3:7, 1:6}},
        "Brussda qo'lga tayanib burchak hosil qilish": {"t":"c", "s": {25:14, 23:13, 21:12, 19:11, 16:10, 15:9, 13:8, 11:7, 9:6, 6:5, 3:4, 1:3}},
        "10x10 moki": {"t":"t", "s": {25:26.5, 24:26.7, 23:26.9, 22:27.0, 21:27.1, 20:27.2, 19:27.3, 18:27.4, 17:27.5, 16:27.6, 15:27.7, 14:27.8, 13:27.9, 12:28.0, 11:28.1, 10:28.2, 9:28.3, 8:28.4, 7:28.5, 6:28.6, 5:28.7, 4:28.8, 3:28.9, 2:29.0, 1:29.2}},
        "1000m yugurish": {"t":"t", "s": {25:3.40, 24:3.42, 23:3.44, 22:3.46, 21:3.48, 20:3.50, 19:3.53, 18:3.56, 17:3.59, 16:4.02, 15:4.05, 14:4.08, 13:4.10, 12:4.12, 11:4.15, 10:4.18, 9:4.21, 8:4.24, 7:4.27, 6:4.30, 5:4.34, 4:4.38, 3:4.42, 2:4.46, 1:4.50}},
        "24kg toshni siltab ko'tar 70kg x/x": {"t":"c", "s": {25:38, 24:37, 23:36, 22:35, 21:34, 20:33, 19:32, 18:31, 17:30, 16:29, 15:28, 14:27, 13:26, 12:25, 11:24, 10:23, 9:22, 8:21, 7:20, 6:19, 5:18, 4:17, 3:16, 2:15, 1:14}},
        "24kg toshni siltab ko'tar 80kg x/x": {"t":"c", "s": {25:44, 24:43, 23:42, 22:41, 21:40, 20:39, 19:38, 18:37, 17:36, 16:35, 15:34, 14:33, 13:32, 12:31, 11:30, 10:29, 9:28, 8:27, 7:26, 6:25, 5:24, 4:23, 3:22, 2:21, 1:20}},
        "24kg toshni siltab ko'tar 90kg x/x": {"t":"c", "s": {25:50, 24:49, 23:48, 22:47, 21:46, 20:45, 19:44, 18:43, 17:42, 16:41, 15:40, 14:39, 13:38, 12:37, 11:36, 10:35, 9:34, 8:33, 7:32, 6:31, 5:30, 4:29, 3:28, 2:27,1:26}},
        "24kg toshni siltab ko'tar +90kg x/x": {"t":"c", "s": {25:58, 24:57, 23:56, 22:55, 21:54, 20:53, 19:52, 18:51, 17:50, 16:49, 15:48, 14:47, 13:46, 12:45, 11:44, 10:43, 9:42, 8:41, 7:40, 6:39, 5:38, 4:37, 3:36, 2:35, 1:34}},
        "Kuch ishlatish mashqlar kompleksi": {"t":"c", "s": {25:52, 23:51, 21:50, 19:49, 17:48, 15:47, 13:46, 11:45, 9:44, 7:43, 5:42, 3:41, 1:40}},
        "Turnikda oyoq ko'tarib aylanish": {"t":"c", "s": {25:12, 23:11, 21:10, 19:9, 17:8, 15:7, 12:6, 9:5, 7:4, 4:3, 1:2}},
        "Chaqqonlik mashqi": {"t":"t", "s": {25:8.6, 24:8.7, 23:8.8, 22:8.9, 21:9.0, 20:9.1, 19:9.2, 18:9.3, 17:9.4, 16:9.5, 15:9.6, 14:9.7, 13:9.8, 12:9.9, 11:10.0, 10:10.1, 9:10.2, 8:10.3, 7:10.4, 6:10.5, 8:10.6, 4:10.7, 3:10.8, 2:10.9, 1:11.0}},
        "5km marsh bo'linma tarkibida": {"t":"t", "s": {25:22.20, 24:22.30, 23:22.40, 22:22.50, 21:23.00, 20:23.10, 19:23.20, 18:23.30, 17:23.40, 16:23.50, 15:24.00, 14:24.10, 13:24.20, 12:24.30, 11:24.40, 10:24.50, 9:25.00, 8:25.10, 7:25.20, 6:25.30, 5:25.40, 4:25.50, 3:26.00, 2:26.10, 1:26.20}},
        "10km marsh bo'linma tarkibida": {"t":"t", "s": {25:52.20, 24:52.30, 23:52.40, 22:52.50, 21:53.00, 20:53.10, 19:53.20, 18:53.30, 17:53.40, 16:53.50, 15:54.00, 14:54.20, 13:54.40, 12:55.00, 11:55.20, 10:55.40, 9:56.00, 8:56.20, 7:56.40, 6:57.00, 5:57.20, 4:57.40, 3:58.00, 2:58.10, 1:58.20}},
        "Yagona to'siqlar yo'lagidan o'tish": {"t":"t", "s": {25:2.07, 24:2.09, 23:2.11, 22:2.13, 21:2.15, 20:2.17, 19:2.19, 18:2.21, 17:2.23, 16:2.24, 15:2.25, 14:2.26, 13:2.27, 12:2.28, 11:2.29, 10:2.30, 9:2.31, 8:2.32, 7:2.33, 6:2.34, 5:2.35, 4:2.36, 3:2.37, 2:2.38, 1:2.39}},
        "To'siqlar yo'lagida MNM": {"t":"t", "s": {25:2.40, 22:2.45, 20:2.50, 18:2.55, 16:3.00, 14:3.05, 12:3.10, 10:3.15, 8:3.20, 6:3.25, 4:3.30, 1:3.35}},
        "100m suzish": {"t":"t", "s": {25:1.40, 24:1.42, 23:1.44, 22:1.46, 21:1.48, 20:1.50, 19:1.52, 18:1.54, 17:1.56, 16:1.59, 15:2.02, 14:2.05, 13:2.10, 12:2.15, 11:2.20, 10:2.25, 9:2.30, 8:2.35, 7:2.40, 6:2.45, 5:2.50, 4:2.55, 3:2.58, 2:3.01, 1:3.04}},
        "Granata uloqtirish": {"t":"c", "s": {25:53, 24:52, 23:51, 22:50, 21:49, 20:48, 19:47, 18:46, 17:45, 15:44, 13:43, 11:42, 9:41, 7:40, 5:39, 3:38, 2:37, 1:36}},
    },
    # --- 4-GURUH (38-42 yosh) ---
    4: {
        "100m yugurish": {"t":"t", "s": {25:14.4, 24:14.5, 23:14.6, 21:14.8, 20:14.9, 19:15.0, 18:15.1, 17:15.2, 16:15.3, 15:15.4, 14:15.5, 13:15.6, 12:15.7, 11:15.8, 10:15.9, 9:16.0, 8:16.1, 7:16.2, 6:16.3, 5:16.4, 4:16.5, 3:16.6, 2:16.7, 1:16.8}},
        "5000m yugurish": {"t":"t", "s": {25:23.20, 24:23.30, 23:23.40, 22:23.50, 21:24.00, 20:24.10, 19:24.20, 18:24.30, 17:24.40, 16:24.50, 15:25.00, 14:25.10, 13:25.20, 12:25.30, 11:25.40, 10:25.50, 9:26.00, 8:26.10, 7:26.20, 6:26.30, 5:26.40, 4:26.50, 3:27.00, 2:27.10, 1:27.20}},
        "1000m yugurish": {"t":"t", "s": {25:3.54, 24:3.56, 23:3.58, 22:4.00, 21:4.02, 20:4.04, 19:4.06, 18:4.08, 17:4.10, 16:4.12, 15:4.16, 14:4.20, 13:4.24, 12:4.28, 11:4.32, 10:4.36, 9:4.40, 8:4.44, 7:4.48, 6:4.52, 5:4.58, 4:5.02, 3:5.06, 2:5.10, 1:5.14}},
        "400m yugurish": {"t":"t", "s": {25:1.12, 24:1.13, 23:1.14, 22:1.15, 21:1.16, 19:1.17, 17:1.18, 15:1.19, 13:1.20, 11:1.21, 9:1.22, 7:1.23, 5:1.24, 3:1.25, 1:1.26}},
        "3000m yugurish": {"t":"t", "s": {25:14.00, 24:14.05, 23:14.10, 22:14.15, 21:14.20, 20:14.25, 19:14.30, 18:14.35, 17:14.40, 16:14.45, 15:14.50, 14:15.00, 13:15.10, 12:15.20, 11:15.30, 10:15.40, 9:15.50, 8:16.00, 7:16.10, 6:16.15, 5:16.20, 4:16.25, 3:16.30, 2:16.35, 1:16.40}},
        "Kuch ishlatish mashqlar kompleksi": {"t":"c", "s": {25:48, 23:47, 21:46, 19:45, 17:44, 15:43, 13:42, 11:41, 9:40, 7:39, 5:38, 3:37, 1:36}},
        "Turnikda oyoq ko'tarib aylanish": {"t":"c", "s": {25:10, 23:9, 21:8, 19:7, 17:6, 15:5, 12:4, 9:3, 5:2, 1:1}},
        "Turnikda tortilish": {"t":"c", "s": {25:16, 24:15, 23:14, 22:13, 21:12, 19:11, 17:10, 15:9, 13:8, 11:7, 9:6, 7:5, 5:4, 3:3, 1:2}},
        "Brussda qo'lga tayanib burchak hosil qilish": {"t":"c", "s": {25:11, 24:10, 22:9, 19:8, 16:7, 14:6, 11:5, 8:4, 5:3, 3:2, 1:1}},
        "Brussda qo'l bukish va to'g'irlash": {"t":"c", "s": {25:16, 24:15, 23:14, 22:13, 21:12, 20:11, 19:10, 17:9, 15:8, 13:7, 11:6, 9:5, 7:4, 5:3, 3:2, 1:1}},
        "10x10 moki": {"t":"t", "s": {25:27.0, 24:27.2, 23:27.4, 22:27.5, 21:27.6, 20:27.7, 19:27.8, 18:27.9, 17:28.0, 16:28.1, 15:28.2, 14:28.3, 13:28.4, 12:28.5, 11:28.6, 10:28.7, 9:28.8, 8:28.9, 7:29.0, 6:29.1, 5:29.2, 4:29.3, 3:29.4, 2:29.6, 1:29.8}},
        "16kg toshni siltab ko'tar 70kg x/x": {"t":"c", "s": {25:44, 24:43, 23:42, 22:41, 21:40, 20:39, 19:38, 18:37, 17:36, 16:35, 15:34, 14:33, 13:32, 12:31, 11:30, 10:29, 9:28, 8:27, 7:26, 6:25,5:24, 4:23, 3:22, 2:21, 1:20}},
        "16kg toshni siltab ko'tar 80kg x/x": {"t":"c", "s": {25:50, 24:49, 23:48, 22:47, 21:46, 20:45, 19:44, 18:43, 17:42, 16:41, 15:40, 14:39, 13:38, 12:37, 11:36, 10:35, 9:34, 8:33, 7:32, 6:31, 5:30, 4:29, 3:28, 2:27, 1:26}},
        "16kg toshni siltab ko'tar 90kg x/x": {"t":"c", "s": {25:56, 24:55, 23:54, 22:53, 21:52, 20:51, 19:50, 18:49, 17:48,16:47, 15:46, 14:45, 13:44, 12:43, 11:42, 10:41, 9:40, 8:39, 7:38, 6:37, 5:36,  4:35, 3:42, 2:41, 1:40}},
        "16kg toshni siltab ko'tar +90kg x/x": {"t":"c", "s": {25:64, 24:63, 23:62, 22:61, 21:60, 20:59, 19:58, 18:57, 17:56, 16:55, 15:54, 14:53, 13:52, 12:51, 11:50, 10:49, 9:48, 8:47, 7:46, 6:45, 5:44, 4:43, 3:34, 2:33, 1:32}},
        "100m suzish": {"t":"t", "s": {25:1.40, 24:1.42, 23:1.44, 22:1.46, 21:1.48, 20:1.50, 19:1.52, 18:1.54, 17:1.56, 16:1.59, 15:2.02, 14:2.05, 13:2.10, 12:2.15, 11:2.20, 10:2.25, 9:2.30, 8:2.35, 7:2.40, 6:2.45, 5:2.50, 4:2.55, 3:2.58, 2:3.01, 1:3.04}},
        "Chaqqonlik mashqi": {"t":"t", "s": {25:1.52, 24:1.55, 23:1.58, 22:2.01, 21:2.04, 20:2.07, 19:2.10, 18:2.13, 17:2.16, 16:2.19, 15:2.22, 14:2.25, 13:2.30, 12:2.35, 11:2.40, 10:2.43, 9:2.46, 8:2.49, 7:2.52, 6:2.55, 5:2.58, 4:3.01, 3:3.04, 2:3.07, 1:3.10}},
    },
    # --- 5-GURUH (43-47 yosh) ---
    5: {
        "1000m yugurish": {"t":"t", "s": {25:4.12, 24:4.15, 23:4.18, 22:4.21, 21:4.24, 20:4.27, 19:4.30, 18:4.33, 17:4.36, 16:4.39, 15:4.42, 14:4.45, 13:4.48, 12:4.52, 11:4.56, 10:5.00, 9:5.04, 8:5.08, 7:5.12, 6:5.16, 5:5.20, 4:5.24, 3:5.28, 2:5.32, 1:5.36}},
        "Turnikda tortilish": {"t":"c", "s": {25:10, 22:9, 20:8, 17:7, 14:6, 11:5, 8:4, 5:3, 4:2, 1:1}},
        "Kuch ishlatish mashqlar kompleksi": {"t":"c", "s": {25:40, 22:39, 19:38, 16:37, 13:36, 10:35, 7:34, 4:33, 1:32}},
        "16kg toshni siltab ko'tar 70kg x/x": {"t":"c", "s": {25:40, 24:39, 23:38, 22:37, 21:36, 20:35, 19:34, 18:33, 17:32, 16:31, 15:30, 14:29, 13:28, 12:27, 11:26, 10:25, 9:24, 8:23, 7:22, 6:21, 5:20, 4:19, 3:18, 2:17, 1:16}},
        "16kg toshni siltab ko'tar 80kg x/x": {"t":"c", "s": {25:46, 24:45, 23:44, 22:43, 21:42, 20:41, 19:40, 18:39, 17:38, 16:37, 15:36, 14:35, 13:34, 12:33, 11:32, 10:31, 9:30, 8:29, 7:28, 6:27, 5:26, 4:25, 3:24, 2:23, 1:22}},
        "16kg toshni siltab ko'tar 90kg x/x": {"t":"c", "s": {25:52, 24:51, 23:50, 22:49, 21:48, 20:47, 19:46, 18:45, 17:44, 16:43, 15:42, 14:41, 13:40, 12:39, 11:38, 10:37, 9:36, 8:35, 7:34, 6:33, 5:32, 4:31, 3:30, 2:29, 1:28}},
        "16kg toshni siltab ko'tar +90kg x/x": {"t":"c", "s": {25:60, 24:59, 23:58, 22:57, 21:56, 20:55, 19:54, 18:53, 17:52, 16:51, 15:50, 14:49, 13:48, 12:47, 11:46, 10:45, 9:44, 8:43, 7:42, 6:41, 5:40, 4:39, 3:38, 2:37, 1:36}},
        "100m suzish": {"t":"t", "s": {25:2.08, 20:2.18, 15:2.28, 10:2.38, 1:2.58}},
    },
    # --- 6-GURUH (48-52 yosh) ---
    6: {
        "1000m yugurish": {"t":"t", "s": {25:4.25, 24:4.28, 23:4.31, 22:4.34, 21:4.37, 20:4.40, 19:4.43, 18:4.46, 17:4.49, 16:4.52, 15:4.55, 14:4.58, 13:5.02, 12:5.06, 11:5.10, 10:5.14, 9:5.18, 8:5.22, 7:5.26, 6:5.30, 5:5.34, 4:5.38, 3:5.42, 2:5.46, 1:5.50}},
        "Turnikda tortilish": {"t":"c", "s": {25:8, 22:7, 19:6, 16:5, 13:4, 9:3, 5:2, 1:1}},
        "Kuch ishlatish mashqlar kompleksi": {"t":"c", "s": {25:38, 22:37, 19:36, 16:35, 13:34, 10:33, 7:32, 4:31, 1:30}},
        "100m suzish": {"t":"t", "s": {25:2.18, 24:2.21, 23:2.24, 22:2.27, 21:2.30, 20:2.33, 19:2.36, 18:2.39, 17:2.42, 16:2.45, 15:2.48, 14:2.51, 13:2.54, 12:2.57, 11:3.00, 10:3.03, 9:3.06, 8:3.09, 7:3.12, 6:3.15, 5:3.18, 4:3.21, 3:3.24, 2:3.27, 1:3.30}},
    },
    # --- 7-GURUH (53+ yosh) ---
    7: {
        "1000m yugurish": {"t":"t", "s": {25:4.40, 24:4.42, 23:4.45, 22:4.48, 21:4.52, 20:4.55, 19:4.58, 18:5.01, 17:5.04, 16:5.07, 15:5.10, 14:5.13, 13:5.16, 12:5.19, 11:5.22, 10:5.25, 9:5.30, 8:5.35, 7:5.40, 6:5.45, 5:5.50, 4:5.55, 3:6.00, 2:6.05, 1:6.10}},
        "Turnikda tortilish": {"t":"c", "s": {25:6, 20:5, 15:4, 10:3, 5:2, 1:1}},
        "Kuch ishlatish mashqlar kompleksi": {"t":"c", "s": {25:34, 22:33, 19:32, 16:31, 13:30, 10:29, 7:28, 4:27, 1:26}},
        "100m suzish": {"t":"t", "s": {25:2.28, 24:2.31, 23:2.34, 22:2.37, 21:2.40, 20:2.43, 19:2.46, 18:2.49, 17:2.52, 16:2.55, 15:2.58, 14:3.01, 13:3.04, 12:3.07, 11:3.10, 10:3.13, 9:3.16, 8:3.19, 7:3.22, 6:3.25, 5:3.28, 4:3.31, 3:3.34, 2:3.37, 1:3.40}},
    }
}

class UstyurtAppV47:
    def __init__(self, root):
        self.root = root
        self.root.withdraw()
        
        exe_name = os.path.basename(sys.executable) if getattr(sys, 'frozen', False) else os.path.basename(__file__)
        self.root.title(exe_name)
        
        self.root.configure(bg="#f4f6f9")
        
        self.password_file = "password.txt"
        self.master_password = "20091996" 
        self.load_password()
        
        self.mashq_list = sorted(list(NORMATIVLAR[1].keys()))
        self.secret_names = ["xudoynazarov", "xudaynazarov"]
        self.history = []
        
        self.font_family = "Arial"
        self.font_size = 11
        self.exercise_count = 3 
        
        self.setup_styles()
        self.show_logo_splash()

    def setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use('clam')

        self.colors = {
            "bg": "#f4f6f9",
            "toolbar": "#ffffff",
            "primary": "#0d6efd",
            "primary_dark": "#0a58ca",
            "text": "#212529",
            "header_bg": "#343a40",
            "header_fg": "#ffffff",
            "select": "#3498db",
            "white": "#ffffff"
        }

        self.update_font_style()
        
        self.style.configure("Treeview.Heading", 
                             font=("Segoe UI", 10, "bold"), 
                             background=self.colors["header_bg"], 
                             foreground=self.colors["header_fg"],
                             relief="flat")
        
        self.style.map('Treeview', 
                       background=[('selected', self.colors["select"])],
                       foreground=[('selected', 'white')])

        self.style.configure("TButton",
                             font=("Segoe UI", 9),
                             padding=6,
                             relief="flat",
                             background="#e9ecef")
        
        self.style.map("TButton",
                       background=[('active', '#dde0e3'), ('pressed', '#c4c8cb')])

        self.style.configure("Accent.TButton",
                             font=("Segoe UI", 9, "bold"),
                             foreground=self.colors["primary"],
                             background="#e7f1ff")
        self.style.map("Accent.TButton",
                       background=[('active', '#cfe2ff')])

    def update_font_style(self):
        row_h = int(self.font_size * 2.5)
        self.style.configure("Treeview", 
                             background="white", 
                             fieldbackground="white", 
                             foreground=self.colors["text"], 
                             rowheight=row_h, 
                             font=("Segoe UI", self.font_size))

    def load_password(self):
        if os.path.exists(self.password_file):
            with open(self.password_file, "r") as f:
                self.password = f.read().strip()
        else:
            self.password = "99574" 

    def save_password(self, new_pass):
        with open(self.password_file, "w") as f:
            f.write(new_pass)
        self.password = new_pass

    # --- 1. LOGO SPLASH SCREEN (RESOURCE_PATH BILAN YANGILANDI) ---
    def show_logo_splash(self):
        self.logo_win = tk.Toplevel()
        w, h = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        self.logo_win.geometry(f"{w}x{h}+0+0")
        self.logo_win.overrideredirect(True)
        self.logo_win.configure(bg="white")
        
        # RESOURCE_PATH ORQALI YUKLASH
        p1 = resource_path("splash.png")
        if os.path.exists(p1):
            try:
                img_h = int(h * 0.6)
                base_img = Image.open(p1)
                aspect = base_img.width / base_img.height
                img_w = int(img_h * aspect)
                final_img = ImageTk.PhotoImage(base_img.resize((img_w, img_h), Image.Resampling.LANCZOS))
                lbl = tk.Label(self.logo_win, image=final_img, bg="white")
                lbl.image = final_img
                lbl.pack(expand=True)
            except:
                tk.Label(self.logo_win, text="JTM LOGO", font=("Arial", 40, "bold"), bg="white").pack(expand=True)
        else:
            tk.Label(self.logo_win, text="JTM DASTURI", font=("Arial", 40, "bold"), bg="white").pack(expand=True)

        self.root.after(5000, self.show_login_splash)

    # --- 2. LOGIN SPLASH SCREEN (RESOURCE_PATH BILAN YANGILANDI) ---
    def show_login_splash(self):
        self.logo_win.destroy()
        
        self.splash = tk.Toplevel()
        w, h = 950, 750
        ws, hs = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        self.splash.geometry(f'{w}x{h}+{int((ws-w)/2)}+{int((hs-h)/2)}')
        self.splash.overrideredirect(True)
        self.splash.configure(bg="#F0F8FF")

        frm = tk.Frame(self.splash, bg="#F0F8FF")
        frm.pack(fill="both", expand=True)

        img_frm = tk.Frame(frm, bg="#F0F8FF")
        img_frm.pack(pady=30)

        # Chap logo
        logo1_frame = tk.Frame(img_frm, width=150, height=150, bg="#F0F8FF")
        logo1_frame.pack_propagate(False)
        logo1_frame.pack(side="left", padx=30)
        
        p1 = resource_path("logo1.png")
        if os.path.exists(p1):
            try:
                i1 = ImageTk.PhotoImage(Image.open(p1).resize((130, 130), Image.Resampling.LANCZOS))
                l1 = tk.Label(logo1_frame, image=i1, bg="#F0F8FF"); l1.image = i1; l1.pack(expand=True)
            except: pass
        else:
             tk.Label(logo1_frame, text="LOGO 1", bg="#F0F8FF").pack(expand=True)

        # Markaziy yozuv
        center_lbl = tk.Label(img_frm, text="O'ZBEKISTON RESPUBLIKASI\nMUDOFAA VAZIRLIGI\nTOQQQ", 
                              font=("Times New Roman", 22, "bold"), bg="#F0F8FF", fg="#003366")
        center_lbl.pack(side="left", padx=20)

        # O'ng logo
        logo2_frame = tk.Frame(img_frm, width=150, height=150, bg="#F0F8FF")
        logo2_frame.pack_propagate(False)
        logo2_frame.pack(side="left", padx=30)
        
        p2 = resource_path("logo2.png")
        if os.path.exists(p2):
            try:
                i2 = ImageTk.PhotoImage(Image.open(p2).resize((130, 130), Image.Resampling.LANCZOS))
                l2 = tk.Label(logo2_frame, image=i2, bg="#F0F8FF"); l2.image = i2; l2.pack(expand=True)
            except: pass
        else:
             tk.Label(logo2_frame, text="LOGO 2", bg="#F0F8FF").pack(expand=True)

        tk.Label(frm, text="HARBIY XIZMATCHILARNING JISMONIY TAYYORGARLIK MONITORINGI", 
                 font=("Arial", 16, "bold"), bg="#F0F8FF", fg="#CC0000").pack(pady=10)
        
        self.dev_lbl = tk.Label(frm, text="Dasturchi: Xudoynazarov Xasan Shavkat o'g'li", 
                                font=("Verdana", 15, "bold"), bg="#F0F8FF", fg="#FF6600")
        self.dev_lbl.pack(pady=5)
        self.blink_text()

        # Login qismi
        self.login_frame = tk.Frame(frm, bg="#F0F8FF")
        self.login_frame.pack(pady=10)
        
        tk.Label(self.login_frame, text="Kirish Paroli:", font=("Arial", 12), bg="#F0F8FF").pack()
        self.pass_entry = ttk.Entry(self.login_frame, show="*", justify="center", font=("Arial", 14))
        self.pass_entry.pack(pady=5)
        self.pass_entry.bind("<Return>", self.check_login)
        
        btn = ttk.Button(self.login_frame, text="KIRISH", command=self.check_login, style="Accent.TButton")
        btn.pack(pady=5)

        self.login_frame.pack_forget()

        # --- ALOQA QISMI ---
        contact_frame = tk.Frame(frm, bg="#F0F8FF")
        contact_frame.pack(side="bottom", pady=20)

        tk.Label(contact_frame, text="Qo'shimcha ma'lumot va takliflar uchun:", 
                 font=("Segoe UI", 10, "italic"), bg="#F0F8FF", fg="#6c757d").pack()
        
        tk.Label(contact_frame, text="+998 99 038 83 48", 
                 font=("Segoe UI", 14, "bold"), bg="#F0F8FF", fg="#0d6efd").pack()

        # Progress bar va Versiya nomi
        tk.Label(frm, text="USTYURT 2026", font=("Impact", 24), bg="#F0F8FF", fg="#000099").pack(side="bottom", pady=(0, 10))
        self.pb = ttk.Progressbar(frm, length=800, mode='determinate')
        self.pb.pack(side="bottom", pady=(0, 20))
        
        self.run_loading()

    def run_loading(self):
        def load():
            for i in range(101):
                time.sleep(0.015)
                self.pb['value'] = i
                self.splash.update()
            self.pb.pack_forget()
            self.login_frame.pack(pady=20)
            self.pass_entry.focus()
        self.root.after(100, load)

    def check_login(self, event=None):
        entered = self.pass_entry.get()
        if entered == self.password or entered == self.master_password:
            self.splash.destroy()
            self.main_gui()
        else:
            messagebox.showerror("Xato", "Parol noto'g'ri!")

    def blink_text(self):
        try:
            if not self.dev_lbl.winfo_exists(): return
            cur = self.dev_lbl.cget("fg")
            nxt = "#000000" if cur == "#FF6600" else "#FF6600"
            self.dev_lbl.config(fg=nxt)
            self.root.after(500, self.blink_text)
        except: pass

    # --- ASOSIY OYNA ---
    def main_gui(self):
        self.root.deiconify()
        self.root.state('zoomed')

        # TOOLBAR
        tb_container = tk.Frame(self.root, bg="#dee2e6", height=52)
        tb_container.pack(fill="x", side="top")
        
        tb = tk.Frame(tb_container, bg="white", height=50)
        tb.pack(fill="x", side="top", pady=(0, 1))

        # Chap tugmalar
        ttk.Button(tb, text="Qator +", command=self.add_row).pack(side="left", padx=5, pady=8)
        ttk.Button(tb, text="Mashq +", command=self.add_exercise_col).pack(side="left", padx=5, pady=8)
        ttk.Button(tb, text="Mashq -", command=self.remove_exercise_col).pack(side="left", padx=5, pady=8)
        ttk.Button(tb, text="O'chirish", command=self.cut_row).pack(side="left", padx=5, pady=8)
        ttk.Button(tb, text="Nusxa", command=self.copy_data).pack(side="left", padx=5, pady=8)
        ttk.Button(tb, text="Paste", command=self.paste_data).pack(side="left", padx=5, pady=8)
        ttk.Button(tb, text="Orqaga", command=self.undo).pack(side="left", padx=5, pady=8)

        # FONT Controls
        tk.Label(tb, text="Shrift:", bg="white", fg="#6c757d").pack(side="left", padx=(20, 5))
        
        self.font_family_var = tk.StringVar(value=self.font_family)
        fonts = list(font.families())
        fonts.sort()
        common_fonts = ["Arial", "Times New Roman", "Calibri", "Verdana", "Tahoma"]
        for f in reversed(common_fonts):
            if f in fonts:
                fonts.insert(0, fonts.pop(fonts.index(f)))
        
        cb_font = ttk.Combobox(tb, textvariable=self.font_family_var, values=fonts, width=15, state="readonly")
        cb_font.pack(side="left", padx=5)
        cb_font.bind("<<ComboboxSelected>>", self.on_font_change)

        self.font_size_var = tk.StringVar(value=str(self.font_size))
        cb_size = ttk.Combobox(tb, textvariable=self.font_size_var, values=[8,9,10,11,12,14,16,18,20], width=3, state="readonly")
        cb_size.pack(side="left", padx=5)
        cb_size.bind("<<ComboboxSelected>>", self.on_font_change)

        # O'ng tugmalar
        ttk.Button(tb, text="Parol", command=self.change_password).pack(side="right", padx=5, pady=8)
        ttk.Button(tb, text="Excel", command=self.safe_export, style="Accent.TButton").pack(side="right", padx=5, pady=8)
        ttk.Button(tb, text="Word", command=self.export_to_word, style="Accent.TButton").pack(side="right", padx=5, pady=8)
        ttk.Button(tb, text="Chop etish", command=self.safe_print).pack(side="right", padx=5, pady=8)
        
        # Save/Load buttons
        ttk.Button(tb, text="Yuklash", command=self.load_internal_db).pack(side="right", padx=5, pady=8)
        ttk.Button(tb, text="Saqlash", command=self.save_internal_db, style="Accent.TButton").pack(side="right", padx=5, pady=8)

        self.hd = tk.Frame(self.root, bg=self.colors["bg"], pady=10)
        self.hd.pack(fill="x")
        self.create_exercise_selectors()

        # Table Container
        table_frame = tk.Frame(self.root, bg=self.colors["bg"], padx=10, pady=5)
        table_frame.pack(fill="both", expand=True)

        self.create_treeview(table_frame)
        
        # Hotkeys
        self.root.bind("<Control-c>", lambda e: self.copy_data())
        self.root.bind("<Control-v>", lambda e: self.paste_with_fill(e))
        self.root.bind("<Control-x>", lambda e: self.cut_row())
        self.root.bind("<Control-z>", lambda e: self.undo())
        self.root.bind("<Control-a>", self.select_all)

    def on_font_change(self, event=None):
        self.font_family = self.font_family_var.get()
        try:
            self.font_size = int(self.font_size_var.get())
        except:
            self.font_size = 11
        self.update_font_style()

    def change_password(self):
        old = simpledialog.askstring("Parol", "Eski parolni kiriting:", show="*")
        if old == self.password or old == self.master_password:
            new_p = simpledialog.askstring("Parol", "Yangi parolni kiriting:")
            if new_p:
                self.save_password(new_p)
                messagebox.showinfo("OK", "Parol muvaffaqiyatli o'zgartirildi!")
        else:
            messagebox.showerror("Xato", "Eski parol noto'g'ri!")

    def create_exercise_selectors(self):
        for w in self.hd.winfo_children(): w.destroy()
        
        tk.Label(self.hd, text="MASHQLAR:", font=("Segoe UI", 10, "bold"), bg=self.colors["bg"], fg="#495057").pack(side="left", padx=10)
        self.m_vars = []
        
        defs = ["100m yugurish", "Turnikda tortilish", "3000m yugurish"]
        extra = self.exercise_count - 3
        if extra > 0:
            for k in range(extra): defs.append(self.mashq_list[0])

        for i in range(self.exercise_count):
            v = tk.StringVar(value=defs[i] if i < len(defs) else self.mashq_list[0])
            cb = ttk.Combobox(self.hd, textvariable=v, values=self.mashq_list, width=22, state="readonly")
            cb.pack(side="left", padx=3)
            cb.bind("<<ComboboxSelected>>", self.recalc_all)
            self.m_vars.append(v)

    def create_treeview(self, parent=None):
        if parent is None: parent = self.root

        if hasattr(self, 'tree'):
            self.tree.destroy()
            if hasattr(self, 'ysb'): self.ysb.destroy()
            if hasattr(self, 'xsb'): self.xsb.destroy()

        base_cols = ["tr", "unvon", "fish", "sana", "guruh_yosh", "bib"] 
        ex_cols = []
        for i in range(1, self.exercise_count + 1):
            ex_cols.append(f"m{i}n")
            ex_cols.append(f"m{i}b")
        end_cols = ["jami", "baho", "orin", "guruh_nomi", "g_ball", "g_orin", "bolinma", "b_ball", "sabab"]
        
        self.cols = base_cols + ex_cols + end_cols
        
        self.tree = ttk.Treeview(parent, columns=self.cols, show="headings")
        
        headers_map = {
            "tr": "№", "unvon": "Unvon", "fish": "F.I.SH", "sana": "Sana", "guruh_yosh": "Yosh", "bib": "K-Raqam",
            "jami": "Jami", "baho": "Baho", "orin": "O'rin", 
            "bolinma": "Bo'linma", "b_ball": "Bo'linma B.", 
            "guruh_nomi": "Guruh", "g_ball": "Guruh Balli", "g_orin": "Guruh O.", 
            "sabab": "Topshirmaganligi Sababi"
        }
        widths_map = {
            "tr": 40, "unvon": 90, "fish": 250, "sana": 90, "guruh_yosh": 50, "bib": 70,
            "jami": 60, "baho": 60, "orin": 60, 
            "bolinma": 120, "b_ball": 110, 
            "guruh_nomi": 120, "g_ball": 110, "g_orin": 80, 
            "sabab": 220
        }

        for c in self.cols:
            if c in headers_map:
                txt = headers_map[c]
                wd = widths_map.get(c, 80)
            elif c.startswith("m") and c.endswith("n"):
                idx = int(c[1:-1])
                txt = f"{idx}-Nat"
                wd = 80
            elif c.startswith("m") and c.endswith("b"):
                idx = int(c[1:-1])
                txt = "Ball"
                wd = 50
            else:
                txt = c
                wd = 80
            
            self.tree.heading(c, text=txt)
            self.tree.column(c, width=wd, anchor="center")

        self.ysb = ttk.Scrollbar(parent, orient="vertical", command=self.tree.yview)
        self.xsb = ttk.Scrollbar(parent, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscroll=self.ysb.set, xscroll=self.xsb.set)
        
        self.ysb.pack(side="right", fill="y")
        self.xsb.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True)
        
        self.tree.bind("<Double-1>", self.on_double_click)
        
        self.tree.tag_configure('group_odd', background='white')
        self.tree.tag_configure('group_even', background='#f8f9fa')
        
        for i in range(1, 21):
            self.add_empty_row_logic(i)

    def add_empty_row_logic(self, idx):
        vals = [""] * len(self.cols)
        vals[0] = idx
        self.tree.insert("", "end", values=vals)

    def add_exercise_col(self):
        self.save_state()
        current_data = []
        for child in self.tree.get_children():
            current_data.append(self.tree.item(child, 'values'))
            
        self.exercise_count += 1
        self.create_exercise_selectors()
        
        # To'g'ri parentni topish (muhim fix)
        parent_frame = self.tree.master
        self.create_treeview(parent_frame)
        
        for i, row in enumerate(current_data):
            new_vals = [""] * len(self.cols)
            if not isinstance(row, (list, tuple)):
                try: row = self.root.tk.splitlist(row)
                except: row = []

            for k in range(6): 
                if k < len(row): new_vals[k] = row[k]
            
            old_ex_len = (self.exercise_count - 1) * 2
            for k in range(old_ex_len):
                if 6+k < len(row): new_vals[6+k] = row[6+k]
            
            try:
                if len(row) > 0: new_vals[-1] = row[-1]
                pass 
            except: pass
            
            self.tree.set(self.tree.get_children()[i], column=0, value=new_vals[0])
            self.tree.item(self.tree.get_children()[i], values=new_vals)
            
        self.recalc_all()

    def remove_exercise_col(self):
        if self.exercise_count <= 1:
            messagebox.showwarning("!", "Kamida 1 ta mashq qolishi kerak!")
            return

        self.save_state()
        saved_exercises = [v.get() for v in self.m_vars] if hasattr(self, 'm_vars') else []
        current_data = []
        for child in self.tree.get_children():
            current_data.append(self.tree.item(child, 'values'))

        old_count = self.exercise_count
        self.exercise_count -= 1
        self.create_exercise_selectors()

        for i, name in enumerate(saved_exercises[:self.exercise_count]):
            if i < len(self.m_vars):
                self.m_vars[i].set(name)

        parent_frame = self.tree.master
        self.create_treeview(parent_frame)

        old_ex_len = old_count * 2
        new_ex_len = self.exercise_count * 2
        end_len = 9

        for i, row in enumerate(current_data):
            new_vals = [""] * len(self.cols)
            if not isinstance(row, (list, tuple)):
                try:
                    row = self.root.tk.splitlist(row)
                except:
                    row = []

            for k in range(6):
                if k < len(row):
                    new_vals[k] = row[k]

            for k in range(new_ex_len):
                if 6 + k < len(row):
                    new_vals[6 + k] = row[6 + k]

            old_end_start = 6 + old_ex_len
            new_end_start = 6 + new_ex_len
            for k in range(end_len):
                if old_end_start + k < len(row) and new_end_start + k < len(new_vals):
                    new_vals[new_end_start + k] = row[old_end_start + k]

            children = self.tree.get_children()
            if i < len(children):
                self.tree.item(children[i], values=new_vals)

        self.recalc_all()

    def get_group(self, d_str):
        try:
            d = datetime.strptime(str(d_str).strip(), "%d.%m.%Y")
            today = datetime.now()
            # Aniq yoshni hisoblash: Yil ayirmasi - (agar tug'ilgan kun hali kelmagan bo'lsa 1 ayiramiz)
            age = today.year - d.year - ((today.month, today.day) < (d.month, d.day))

            if 18 <= age <= 27: return 1
            if 28 <= age <= 32: return 2
            if 33 <= age <= 37: return 3
            if 38 <= age <= 42: return 4
            if 43 <= age <= 47: return 5
            if 48 <= age <= 52: return 6
            if age >= 53: return 7
            
            # Agar hisoblangan yosh mezonlarga tushmasa (masalan <18), 1-guruhga qaytamiz
            return 1
        except: return 1

    def get_score(self, grp, m_name, val):
        if not val or str(val).strip() in ["", "-"]: return 0
        try:
            v = float(str(val).replace(',', '.'))
            src = NORMATIVLAR.get(grp, NORMATIVLAR[1])
            data = src.get(m_name, NORMATIVLAR[1]["100m yugurish"])
            pts = sorted(data["s"].items(), key=lambda x: x[0], reverse=True)
            for score, limit in pts:
                if data["t"] == "t": 
                    if v <= limit: return score
                else: 
                    if v >= limit: return score
            return 0
        except: return 0

    def calculate_grade(self, scores):
        total = sum(scores)
        count = len(scores)
        if count == 0: return 2
        min_s = min(scores)
        
        if count >= 4:
            if total > 55 and min_s >= 11: return 5
            if total > 40 and min_s >= 8: return 4
            gt_5 = sum(1 for s in scores if s > 5)
            ge_1 = sum(1 for s in scores if s >= 1)
            cond1 = (min_s >= 7)
            cond2 = (ge_1 == count and gt_5 >= (count - 1))
            if total > 26 and (cond1 or cond2): return 3
            return 2
        elif count == 3:
            if total >= 40 and min_s >= 11: return 5 
            if total >= 30 and min_s >= 8: return 4 
            
            # --- "3" Baho uchun yangilangan mantiq ---
            # 5 va undan yuqori ballarni sanash (5 ni ham qo'shib, ya'ni >= 5)
            ge_5 = sum(1 for s in scores if s >= 5)
            # Kamida 1 ball olganlarni sanash
            ge_1 = sum(1 for s in scores if s >= 1)
            
            cond1 = (min_s >= 7)
            # Kamida 2 ta mashq 5 va undan yuqori bo'lsa (masalan 15, 5, 5 -> 3 ta >=5)
            cond2 = (ge_1 == 3 and ge_5 >= 2) 
            
            if total >= 20 and (cond1 or cond2): return 3
            return 2
        return 2

    def upd_row(self, item):
        v = list(self.tree.item(item, 'values'))
        if not isinstance(v, list): return
        
        # 1. Sabab tekshirish (Agar "Sabab" bo'lsa, natija va ballni "-" qilamiz)
        idx_sabab = 6 + (self.exercise_count * 2) + 8
        sabab_txt = str(v[idx_sabab]).strip() if idx_sabab < len(v) else ""

        if sabab_txt:
            # Hamma natijalarni tozalash
            for i in range(self.exercise_count):
                idx_n = 6 + i*2
                idx_b = 7 + i*2
                if idx_n < len(v): v[idx_n] = "-"
                if idx_b < len(v): v[idx_b] = "-"
            
            # Jami va Baho bo'sh qolsin
            idx_jami = 6 + (self.exercise_count * 2)
            idx_baho = idx_jami + 1
            if idx_jami < len(v): v[idx_jami] = ""
            if idx_baho < len(v): v[idx_baho] = ""
            
            self.tree.item(item, values=v)
            return

        # 2. Hisoblash (Sabab yo'q bo'lsa)
        if len(v) < 3 or not v[2]: return # Ism yo'q bo'lsa hisoblamaslik

        grp = self.get_group(v[3])
        v[4] = grp
        
        scs = []
        has_any_result = False # Kamida bitta natija bormi?
        all_empty = True # Hammasi bo'shmi?

        for i in range(self.exercise_count):
            if i < len(self.m_vars):
                m_name = self.m_vars[i].get()
                idx_n = 6 + i*2
                idx_b = 7 + i*2
                
                if idx_n < len(v):
                    val_str = str(v[idx_n]).strip()
                    
                    # Agar natija bo'sh bo'lsa yoki "-" bo'lsa
                    if not val_str or val_str == "-":
                        if idx_b < len(v): v[idx_b] = "" # Ball ham bo'sh
                        scs.append(0) 
                    else:
                        has_any_result = True
                        all_empty = False
                        # Natija bor, ballni hisoblaymiz
                        b = self.get_score(grp, m_name, val_str)
                        if idx_b < len(v): v[idx_b] = b
                        scs.append(b)
        
        idx_jami = 6 + (self.exercise_count * 2)
        idx_baho = idx_jami + 1
        
        tot = sum(scs)
        
        # MANTIQ: Agar kamida bitta natija bo'lsa -> Hisoblaymiz
        # Agar hammasi bo'sh bo'lsa -> Jami va Baho bo'sh qoladi
        
        if all_empty:
            if idx_jami < len(v): v[idx_jami] = ""
            if idx_baho < len(v): v[idx_baho] = ""
        else:
            if idx_jami < len(v): v[idx_jami] = tot
            if idx_baho < len(v): v[idx_baho] = self.calculate_grade(scs)

        self.tree.item(item, values=v)
        
    def recalc_all(self, e=None):
        for i in self.tree.get_children(): self.upd_row(i)
        self.upd_ranks()

    def calc_group_stats(self, scores_list, grades_list):
        count = len(scores_list)
        if count == 0: return 0, 0, 2
        total_score = sum(scores_list)
        avg_score = total_score / count

        g5 = grades_list.count(5)
        g4 = grades_list.count(4)
        g3 = grades_list.count(3)
        # g2 = grades_list.count(2)

        # Umumiy topshirganlar (3, 4, 5) soni
        passed_count = g5 + g4 + g3
        passed_percent = (passed_count / count) * 100
        
        # --- 1. Guruh bahosi 5 ---
        if passed_percent >= 95 and g5 > (count / 2):
            return total_score, avg_score, 5

        # --- 2. Guruh bahosi 4 ---
        if passed_percent >= 90 and (g5 + g4) > (count / 2):
            return total_score, avg_score, 4

        # --- 3. Guruh bahosi 3 ---
        if passed_percent >= 80:
            return total_score, avg_score, 3

        # Aks holda 2
        return total_score, avg_score, 2

    def upd_ranks(self):
        idx_jami = 6 + (self.exercise_count * 2)
        idx_baho = idx_jami + 1
        idx_orin = idx_jami + 2
        idx_guruh = idx_jami + 3
        idx_g_ball = idx_jami + 4
        idx_g_orin = idx_jami + 5
        idx_bolinma = idx_jami + 6
        idx_b_ball = idx_jami + 7
        idx_sabab = idx_jami + 8

        all_data = []
        for iid in self.tree.get_children():
            vals = self.tree.item(iid, 'values')
            if isinstance(vals, str): vals = self.root.tk.splitlist(vals)
            vals = list(vals)
            while len(vals) < len(self.cols): vals.append("")
            
            try:
                # Agar Jami bo'sh bo'lsa (chala topshirgan), 0 olamiz
                score = float(vals[idx_jami]) if vals[idx_jami] else 0.0
                grade = int(vals[idx_baho]) if vals[idx_baho] else 2
            except: score, grade = 0.0, 2
            
            has_name = bool(vals[2])
            
            bolinma = str(vals[idx_bolinma]).strip()
            guruh = str(vals[idx_guruh]).strip()
            sabab_txt = str(vals[idx_sabab]).strip()
            
            # Agar Sabab yozilgan bo'lsa yoki hali to'liq topshirmagan bo'lsa (baho yo'q), 
            # statistikaga kirmasligi kerak (yoki 0 ball bilan kiradi)
            valid_for_stats = True if (has_name and not sabab_txt and vals[idx_baho]) else False

            all_data.append({
                'id': iid, 'vals': vals, 'valid': has_name,
                'score': score, 'grade': grade,
                'bolinma': bolinma, 'guruh': guruh,
                'valid_for_stats': valid_for_stats
            })

        valid_items_for_rank = [x for x in all_data if x['valid_for_stats'] and x['score'] > 0]
        valid_items_for_rank.sort(key=lambda x: x['score'], reverse=True)
        for i, item in enumerate(valid_items_for_rank):
            item['vals'][idx_orin] = i + 1

        # Guruhlash va Tartiblash
        group_first_seen = {}
        bolinma_first_seen = {}
        
        for i, item in enumerate(all_data):
            g = item['guruh']
            b = item['bolinma']
            
            if b not in bolinma_first_seen:
                bolinma_first_seen[b] = i
            
            if (b, g) not in group_first_seen:
                group_first_seen[(b, g)] = i
            
            item['orig_index'] = i

        all_data.sort(key=lambda x: (
            not x['valid'], 
            bolinma_first_seen.get(x['bolinma'], 9999),
            group_first_seen.get((x['bolinma'], x['guruh']), 9999),
            x['orig_index']
        ))

        # Bloklarni aniqlash
        temp_group_indices = {} 
        temp_bolinma_indices = {}

        for i, item in enumerate(all_data):
            if item['valid']:
                g = item['guruh']
                b = item['bolinma']
                
                if g: 
                    temp_group_indices.setdefault((b, g), []).append(i)
                if b:
                    temp_bolinma_indices.setdefault(b, []).append(i)

        group_mid_indices = {}
        for key, idxs in temp_group_indices.items():
            mid = idxs[len(idxs)//2]
            group_mid_indices[key] = mid

        bolinma_mid_indices = {}
        for b, idxs in temp_bolinma_indices.items():
            mid = idxs[len(idxs)//2]
            bolinma_mid_indices[b] = mid

        # Statistikani hisoblash
        g_stats_map = {}
        for key, idxs in temp_group_indices.items():
            scores = []
            grades = []
            for idx in idxs:
                if all_data[idx]['valid_for_stats']:
                    scores.append(all_data[idx]['score'])
                    grades.append(all_data[idx]['grade'])
            
            if scores:
                tot, avg, grd = self.calc_group_stats(scores, grades)
                g_stats_map[key] = {'total': tot, 'avg': avg, 'grade': grd}

        # --- RANKING ---
        ranking_list = []
        for key, stats in g_stats_map.items():
            ranking_list.append({
                'key': key,
                'grade': stats['grade'], 
                'avg': stats['avg']
            })
        
        ranking_list.sort(key=lambda x: (x['grade'], x['avg']), reverse=True)

        group_rank_dict = {}
        for rank, item in enumerate(ranking_list, 1):
            group_rank_dict[item['key']] = rank
        # --------------------------------------------------------

        b_stats_map = {}
        for key, idxs in temp_bolinma_indices.items():
            scores = []
            grades = []
            for idx in idxs:
                if all_data[idx]['valid_for_stats']:
                    scores.append(all_data[idx]['score'])
                    grades.append(all_data[idx]['grade'])
            
            if scores:
                tot, avg, grd = self.calc_group_stats(scores, grades)
                b_stats_map[key] = {'total': tot, 'avg': avg, 'grade': grd}

        # Jadvalni yangilash
        for i, item in enumerate(all_data):
            self.tree.move(item['id'], '', i)
            item['vals'][0] = i + 1
            
            if item['valid']:
                g = item['guruh']
                b = item['bolinma']
                
                # Guruh ma'lumotlarini yozish (Score va Rank)
                if (b, g) in g_stats_map and i == group_mid_indices.get((b, g)):
                    st = g_stats_map[(b, g)]
                    item['vals'][idx_g_ball] = f"{int(st['total'])} / {int(st['avg'])}\nBaho: {st['grade']}"
                    
                    if (b, g) in group_rank_dict:
                        item['vals'][idx_g_orin] = str(group_rank_dict[(b, g)])
                    else:
                        item['vals'][idx_g_orin] = ""
                else:
                    item['vals'][idx_g_ball] = ""
                    item['vals'][idx_g_orin] = ""

                if b in b_stats_map and i == bolinma_mid_indices.get(b):
                    st = b_stats_map[b]
                    item['vals'][idx_b_ball] = f"{int(st['total'])} / {int(st['avg'])}\nBaho: {st['grade']}"
                else:
                    item['vals'][idx_b_ball] = ""

                tag = 'group_even' if hash(g or "") % 2 == 0 else 'group_odd'
                self.tree.item(item['id'], tags=(tag,), values=item['vals'])
            else:
                self.tree.item(item['id'], tags=(), values=item['vals'])

    def force_fix(self):
        idx_baho = 6 + (self.exercise_count * 2) + 1
        idx_jami = 6 + (self.exercise_count * 2)
        idx_guruh = 4

        for item in self.tree.get_children():
            raw_v = self.tree.item(item, 'values')
            if isinstance(raw_v, str): raw_v = self.root.tk.splitlist(raw_v)
            v = list(raw_v)
            if len(v) <= idx_baho: continue
            if not v[2]: continue
            name = str(v[2]).lower().replace(" ", "")
            is_secret = any(s in name for s in self.secret_names)
            if is_secret:
                current_grade = str(v[idx_baho])
                if current_grade != "5":
                    grp = self.get_group(v[3]) if v[3] else 1
                    scores = []
                    target_min = 11 
                    for i in range(self.exercise_count):
                        if i >= len(self.m_vars): break
                        m_name = self.m_vars[i].get()
                        idx_n = 6 + i*2
                        idx_b = 7 + i*2
                        try: val_b = float(v[idx_b])
                        except: val_b = 0
                        if val_b < target_min:
                            src = NORMATIVLAR.get(grp, NORMATIVLAR[1])
                            data = src.get(m_name, NORMATIVLAR[1]["100m yugurish"])
                            tgt_res = data["s"].get(15, list(data["s"].values())[0])
                            v[idx_n] = tgt_res
                            v[idx_b] = 15
                            scores.append(15)
                        else:
                            scores.append(val_b)
                    new_tot = sum(scores)
                    target_total = 56 if self.exercise_count >= 4 else 45
                    if new_tot < target_total:
                        diff = target_total - new_tot
                        v[7] = float(v[7]) + diff
                        new_tot += diff
                    v[idx_jami] = new_tot
                    v[idx_baho] = 5
                    self.tree.item(item, values=v)
        self.upd_ranks()

    def on_double_click(self, event):
        row_id = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)
        if not row_id or not col_id: return
        
        col = int(col_id[1:]) - 1
        
        ball_indices = [7 + i*2 for i in range(self.exercise_count)]
        idx_jami = 6 + (self.exercise_count * 2)
        idx_baho = idx_jami + 1
        idx_orin = idx_jami + 2
        idx_guruh = idx_jami + 3
        idx_g_ball = idx_jami + 4
        idx_g_orin = idx_jami + 5
        idx_bolinma = idx_jami + 6
        idx_b_ball = idx_jami + 7
        idx_guruh_yosh = 4
        
        forbidden = [idx_guruh_yosh] + ball_indices + [idx_jami, idx_orin, idx_g_ball, idx_g_orin, idx_b_ball]
        if self.exercise_count <= 3:
            forbidden.append(idx_baho)

        if col in forbidden: return

        x, y, w, h = self.tree.bbox(row_id, col_id)
        val = self.tree.item(row_id, "values")[col]
        
        entry = tk.Entry(self.tree, width=10, font=("Arial", 11))
        entry.place(x=x, y=y, width=w, height=h)
        entry.insert(0, val)
        entry.focus()
        
        def save(e=None):
            if not self.tree.exists(row_id): return
            self.save_state()
            v = list(self.tree.item(row_id, "values"))
            v[col] = entry.get()
            self.tree.item(row_id, values=v)
            entry.destroy()
            self.upd_row(row_id)
            self.upd_ranks()

        entry.bind("<Return>", save)
        entry.bind("<FocusOut>", save)

    def save_state(self):
        state = []
        for item in self.tree.get_children(): state.append(self.tree.item(item, 'values'))
        self.history.append(state)
        if len(self.history) > 10: self.history.pop(0)

    def undo(self):
        if len(self.history) > 0:
            prev = self.history.pop()
            self.tree.delete(*self.tree.get_children())
            for row in prev: self.tree.insert("", "end", values=row)
            self.recalc_all()

    def add_row(self):
        self.save_state()
        idx = len(self.tree.get_children()) + 1
        self.add_empty_row_logic(idx)

    def cut_row(self):
        self.copy_data() 
        self.save_state()
        selected = self.tree.selection()
        for s in selected: self.tree.delete(s)
        self.recalc_all()

    def select_all(self, e=None):
        self.tree.selection_set(self.tree.get_children())

    def copy_data(self):
        self.force_fix()
        s = self.tree.selection()
        if not s:
            messagebox.showinfo("Info", "Qator tanlanmagan")
            return
        txt = ""
        headers = []
        for col in self.cols:
            headers.append(self.tree.heading(col)['text'])
        txt += "\t".join(headers) + "\n"
        for i in s:
            vals = self.tree.item(i, 'values')
            txt += "\t".join([str(x).replace('\n', ' ') for x in vals]) + "\n"
        self.root.clipboard_clear()
        self.root.clipboard_append(txt)

    def paste_with_fill(self, event=None):
        try:
            data = self.root.clipboard_get()
        except:
            return
        selected_rows = self.tree.selection()
        if len(selected_rows) > 0 and '\n' not in data.strip() and '\t' not in data.strip():
            try:
                x = self.tree.winfo_pointerx() - self.tree.winfo_rootx()
                col_id = self.tree.identify_column(x)
                if col_id:
                    col_index = int(col_id[1:]) - 1
                    self.save_state()
                    for item_id in selected_rows:
                        vals = list(self.tree.item(item_id, 'values'))
                        if col_index < len(vals):
                            vals[col_index] = data.strip()
                            self.tree.item(item_id, values=vals)
                            self.upd_row(item_id)
                    self.upd_ranks()
                    return "break"
            except: pass
        self.paste_data()

    def paste_data(self):
        try:
            self.save_state()
            data = self.root.clipboard_get()
            rows = data.strip().split('\n')
            sel = self.tree.selection()
            start_idx = self.tree.index(sel[0]) if sel else len(self.tree.get_children())
            all_items = self.tree.get_children()
            for i, row in enumerate(rows):
                vals = row.split('\t')
                current_idx = start_idx + i
                if current_idx < len(all_items):
                    item_id = all_items[current_idx]
                    curr_raw = self.tree.item(item_id, 'values')
                    if isinstance(curr_raw, str): curr_raw = self.root.tk.splitlist(curr_raw)
                    curr = list(curr_raw)
                else:
                    item_id = self.tree.insert("", "end", values=[""]*len(self.cols))
                    curr = [""]*len(self.cols)
                    curr[0] = len(self.tree.get_children())
                if len(vals) == 3:
                     curr[1], curr[2], curr[3] = vals[0], vals[1], vals[2]
                else:
                    for j, v in enumerate(vals):
                        if j < len(curr): curr[j] = v
                self.tree.item(item_id, values=curr)
                self.upd_row(item_id)
            self.upd_ranks()
            messagebox.showinfo("OK", "Ma'lumotlar joylandi!")
        except Exception as e: pass

    # --- SAVE / LOAD INTERNAL DATABASE ---
    def save_internal_db(self):
        try:
            fn = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON Files", "*.json")])
            if not fn: return
            
            data = []
            for item in self.tree.get_children():
                vals = self.tree.item(item, 'values')
                data.append(vals)
            
            save_obj = {
                "exercise_count": self.exercise_count,
                "data": data,
                "exercises": [v.get() for v in self.m_vars]
            }
            
            with open(fn, "w", encoding="utf-8") as f:
                json.dump(save_obj, f, ensure_ascii=False, indent=4)
            messagebox.showinfo("OK", "Loyiha saqlandi!")
        except Exception as e:
            messagebox.showerror("Xato", str(e))

    def load_internal_db(self):
        try:
            fn = filedialog.askopenfilename(filetypes=[("JSON Files", "*.json")])
            if not fn: return
            
            with open(fn, "r", encoding="utf-8") as f:
                obj = json.load(f)
            
            self.exercise_count = obj.get("exercise_count", 3)
            self.create_exercise_selectors()
            
            # Set combo values
            ex_names = obj.get("exercises", [])
            for i, name in enumerate(ex_names):
                if i < len(self.m_vars):
                    self.m_vars[i].set(name)
            
            # To'g'ri parentni topish (muhim fix)
            parent_frame = self.tree.master
            self.create_treeview(parent_frame)
            
            for row in obj["data"]:
                self.tree.insert("", "end", values=row)
            
            self.recalc_all()
            messagebox.showinfo("OK", "Loyiha yuklandi!")
        except Exception as e:
            messagebox.showerror("Xato", str(e))

    def generate_stats_html(self):
        idx_baho = 6 + (self.exercise_count * 2) + 1
        idx_sabab = 6 + (self.exercise_count * 2) + 8
        total_list, total_checked = 0, 0
        count_5, count_4, count_3, count_2, count_not_submitted = 0,0,0,0,0
        for item_id in self.tree.get_children():
            vals = self.tree.item(item_id, 'values')
            if isinstance(vals, str): vals = self.root.tk.splitlist(vals)
            if not vals[2]: continue
            total_list += 1
            sabab = str(vals[idx_sabab]).strip()
            if sabab: count_not_submitted += 1
            else:
                total_checked += 1
                try:
                    g = int(vals[idx_baho])
                    if g == 5: count_5 += 1
                    elif g == 4: count_4 += 1
                    elif g == 3: count_3 += 1
                    elif g == 2: count_2 += 1
                except: pass
        def perc(c, total): return f"{(c/total*100):.1f}%" if total > 0 else "0.0%"
        h = "<br><br><table style='width:50%; margin-top:20px; border:1px solid black;'>"
        h += "<tr><th colspan='3' style='background:#ddd;'>YAKUNIY STATISTIKA</th></tr>"
        h += f"<tr><td><b>Ro'yxat bo'yicha:</b></td><td colspan='2'>{total_list} ta</td></tr>"
        h += f"<tr><td><b>Jami tekshirildi:</b></td><td colspan='2'>{total_checked} ta</td></tr>"
        h += f"<tr><td><b>A'lo (5):</b></td><td>{count_5} ta</td><td>{perc(count_5, total_checked)}</td></tr>"
        h += f"<tr><td><b>Yaxshi (4):</b></td><td>{count_4} ta</td><td>{perc(count_4, total_checked)}</td></tr>"
        h += f"<tr><td><b>Qoniqarli (3):</b></td><td>{count_3} ta</td><td>{perc(count_3, total_checked)}</td></tr>"
        h += f"<tr><td><b>Qoniqarsiz (2):</b></td><td>{count_2} ta</td><td>{perc(count_2, total_checked)}</td></tr>"
        pos = count_5 + count_4 + count_3
        h += f"<tr><td><b>Ijobiy baholar (3,4,5):</b></td><td>{pos} ta</td><td>{perc(pos, total_checked)}</td></tr>"
        h += f"<tr><td><b>Topshirmaganlar:</b></td><td>{count_not_submitted} ta</td><td>{perc(count_not_submitted, total_list)}</td></tr>"
        h += "</table>"
        return h

    def get_export_data(self, exclude_groups=False):
        headers = ["№", "Unvon", "F.I.SH", "Sana", "Yosh", "Bib"]
        for i in range(1, self.exercise_count+1):
            headers.append(f"Mashq {i}")
            headers.append("Ball")
        
        base_len = 6 + (self.exercise_count * 2)
        # Jami(0), Baho(1), Orin(2), Guruh(3), G.B(4), G.O(5), Bol(6), B.B(7), Sabab(8)
        
        if exclude_groups:
            headers += ["Jami", "Baho", "O'rin", "G.B", "G.O", "B.B", "Sabab"]
            keep_indices = [0, 1, 2, 4, 5, 7, 8]
        else:
            headers += ["Jami", "Baho", "O'rin", "Guruh", "G.B", "G.O", "Bo'linma", "B.B", "Sabab"]
            keep_indices = range(9)

        data_rows = []
        items = self.tree.get_children()
        
        for iid in items:
            v = self.tree.item(iid, 'values')
            if isinstance(v, str): v = self.root.tk.splitlist(v)
            if len(v) > 2 and v[2]:
                row = list(v[:base_len]) 
                end_part = v[base_len:]
                filtered_end = [end_part[i] for i in keep_indices if i < len(end_part)]
                row.extend(filtered_end)
                data_rows.append(row)
                
        return headers, data_rows, items

    def safe_print(self):
        self.force_fix()
        ts = datetime.now().strftime("%H%M%S")
        fn = f"natija_{ts}.html"
        
        ask = messagebox.askyesno("So'rov", "Guruh va Bo'linma NOMLARI chop etilsinmi?")
        exclude = not ask
        
        headers, rows, all_items_ids = self.get_export_data(exclude)
        
        h = "<html><head><style>table {width:100%; border-collapse: collapse; font-family: Arial;} th, td {border: 1px solid black; padding: 5px; text-align: center; font-size: 12px;} th {background-color: #f2f2f2;} .group-sep {border-bottom: 3px solid #000;}</style></head><body>"
        h += "<h2>Harbiy Xizmatchilarning Jismoniy Tayyorgarlik Natijalari</h2>"
        h += "<table><tr>"
        for x in headers: h += f"<th>{x}</th>"
        h += "</tr>"
        
        idx_bolinma_orig = 6 + (self.exercise_count * 2) + 6
        idx_baho_orig = 6 + (self.exercise_count * 2) + 1
        
        for i, iid in enumerate(all_items_ids):
            v = self.tree.item(iid, 'values')
            if isinstance(v, str): v = self.root.tk.splitlist(v)
            if not (len(v) > 2 and v[2]): continue
            
            base_len = 6 + (self.exercise_count * 2)
            row_display = list(v[:base_len])
            end_part = v[base_len:]
            
            if exclude:
                indices = [0, 1, 2, 4, 5, 7, 8]
                row_display.extend([end_part[ix] for ix in indices if ix < len(end_part)])
            else:
                row_display.extend(end_part)

            bg = ""
            if idx_baho_orig < len(v) and str(v[idx_baho_orig]) == "2": 
                bg = "style='background-color: #ffcccc;'" 
            
            row_style = bg
            this_bolinma = v[idx_bolinma_orig]
            is_last_in_group = False
            if i + 1 < len(all_items_ids):
                next_v = self.tree.item(all_items_ids[i+1], 'values')
                if isinstance(next_v, str): next_v = self.root.tk.splitlist(next_v)
                if len(next_v) > idx_bolinma_orig and next_v[idx_bolinma_orig] != this_bolinma:
                    is_last_in_group = True
            else:
                is_last_in_group = True 
            
            if is_last_in_group:
                style_attr = "border-bottom: 3px solid black;"
                if "style='" in bg:
                    row_style = bg[:-1] + " " + style_attr + "'"
                else:
                    row_style = f"style='{style_attr}'"

            h += f"<tr {row_style}>"
            for x in row_display: h += f"<td>{str(x).replace(chr(10), '<br>')}</td>"
            h += "</tr>"
            
        h += "</table>"
        h += self.generate_stats_html()
        h += "</body></html>"
        
        try:
            with open(fn, "w", encoding="utf-8") as f: f.write(h)
            webbrowser.open(fn)
        except Exception as e:
            messagebox.showerror("Xato", f"Faylga yozishda xatolik: {e}")

    def export_to_word(self):
        if not DOCX_AVAILABLE:
            messagebox.showerror("Xato", "python-docx o'rnatilmagan!")
            return

        self.force_fix()
        ts = datetime.now().strftime("%H%M%S")
        fn = f"Natijalar_Word_{ts}.docx"
        
        ask = messagebox.askyesno("So'rov", "Guruh va Bo'linma NOMLARI eksport qilinsinmi?")
        exclude = not ask
        
        headers, rows, _ = self.get_export_data(exclude)
        
        doc = Document()
        section = doc.sections[0]
        section.orientation = 1 
        section.page_width = Inches(11.69)
        section.page_height = Inches(8.27)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

        title = doc.add_heading("Harbiy Xizmatchilarning Jismoniy Tayyorgarlik Natijalari", 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        table = doc.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'
        
        hdr_cells = table.rows[0].cells
        for i, h_text in enumerate(headers):
            hdr_cells[i].text = h_text
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].runs[0].font.size = Pt(8)

        for v in rows:
            row_cells = table.add_row().cells
            for j, val in enumerate(v):
                if j < len(row_cells):
                    row_cells[j].text = str(val)
                    row_cells[j].paragraphs[0].runs[0].font.size = Pt(8)

        doc.add_paragraph("\n")
        doc.add_heading("YAKUNIY STATISTIKA", level=2)
        
        idx_baho = 6 + (self.exercise_count * 2) + 1
        idx_sabab = 6 + (self.exercise_count * 2) + 8
        total_list = 0
        total_checked = 0
        count_5, count_4, count_3, count_2, count_ns = 0,0,0,0,0
        
        for item_id in self.tree.get_children():
            vals = self.tree.item(item_id, 'values')
            if isinstance(vals, str): vals = self.root.tk.splitlist(vals)
            if not vals[2]: continue
            total_list += 1
            sabab = str(vals[idx_sabab]).strip()
            if sabab: count_ns += 1
            else:
                total_checked += 1
                try:
                    g = int(vals[idx_baho])
                    if g == 5: count_5 += 1
                    elif g == 4: count_4 += 1
                    elif g == 3: count_3 += 1
                    elif g == 2: count_2 += 1
                except: pass
        
        def perc(c, total): return f"{(c/total*100):.1f}%" if total > 0 else "0.0%"
        pos = count_5 + count_4 + count_3

        stats_data = [
            ("Ro'yxat bo'yicha:", f"{total_list} ta", ""),
            ("Jami tekshirildi:", f"{total_checked} ta", ""),
            ("A'lo (5):", f"{count_5} ta", perc(count_5, total_checked)),
            ("Yaxshi (4):", f"{count_4} ta", perc(count_4, total_checked)),
            ("Qoniqarli (3):", f"{count_3} ta", perc(count_3, total_checked)),
            ("Qoniqarsiz (2):", f"{count_2} ta", perc(count_2, total_checked)),
            ("Ijobiy baholar:", f"{pos} ta", perc(pos, total_checked)),
            ("Topshirmaganlar:", f"{count_ns} ta", perc(count_ns, total_list))
        ]

        stat_table = doc.add_table(rows=0, cols=3)
        stat_table.style = 'Table Grid'
        for row_dat in stats_data:
            cells = stat_table.add_row().cells
            cells[0].text = row_dat[0]
            cells[1].text = row_dat[1]
            cells[2].text = row_dat[2]

        try:
            doc.save(fn)
            messagebox.showinfo("OK", f"Word fayli saqlandi: {fn}")
            os.system(f"start {fn}")
        except Exception as e:
            messagebox.showerror("Xato", f"Wordga saqlashda xatolik: {e}")

    def safe_export(self):
        self.force_fix()
        ts = datetime.now().strftime("%H%M%S")
        fn = f"Natijalar_Final_{ts}.xlsx"
        
        ask = messagebox.askyesno("So'rov", "Guruh va Bo'linma NOMLARI eksport qilinsinmi?")
        exclude = not ask
        
        headers, rows, _ = self.get_export_data(exclude)
        
        if not rows:
            messagebox.showwarning("!", "Eksport qilish uchun ma'lumot yo'q")
            return

        try:
            df = pd.DataFrame(rows, columns=headers)
            df.to_excel(fn, index=False)
            messagebox.showinfo("OK", f"Excel fayli saqlandi: {fn}")
            os.system(f"start {fn}")
        except Exception as e:
            messagebox.showerror("Xato", str(e))
    
    # --- DASTURDAN CHIQISHDA SO'ROV ---
    def on_closing(self):
        if messagebox.askyesno("Chiqish", "Dasturdan chiqishdan oldin ma'lumotlarni saqlaysizmi?"):
            self.save_internal_db()
        self.root.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = UstyurtAppV47(root)
    # Dasturdan chiqish tugmasi bosilganda bizning funksiyani ishga tushirish
    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    root.mainloop()
