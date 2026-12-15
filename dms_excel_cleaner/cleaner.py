# -*- coding: utf-8 -*-
"""DMS Excel Cleaner - local Windows desktop application."""
from __future__ import annotations
import sys, traceback, shutil
from pathlib import Path
from datetime import datetime
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QFileDialog, QLineEdit, QComboBox, QTableWidget,
    QTableWidgetItem, QMessageBox, QGroupBox, QFormLayout, QTabWidget,
    QPlainTextEdit
)
from openpyxl import load_workbook
from engine import APP_NAME, clean_workbook

APP_VERSION = "1.0.1"

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} | نسخه {APP_VERSION}")
        self.resize(1050, 760)
        self.file_path: Path | None = None
        self.output_path: Path | None = None
        self.result = None
        root = QWidget(); self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        title = QLabel(APP_NAME)
        title.setStyleSheet("font-size:24px;font-weight:700;color:#174a70")
        subtitle = QLabel("پاک‌سازی محلی فایل‌های خرابی، ضرب و OEE ـ مستقل از بازه تاریخ")
        subtitle.setStyleSheet("color:#555;font-size:13px")
        layout.addWidget(title); layout.addWidget(subtitle)
        self.tabs = QTabWidget(); layout.addWidget(self.tabs)

        tab = QWidget(); v = QVBoxLayout(tab); self.tabs.addTab(tab, "پاک‌سازی فایل")
        grp = QGroupBox("۱) انتخاب فایل Excel"); form = QFormLayout(grp)
        row = QHBoxLayout(); self.path_edit = QLineEdit(); self.path_edit.setReadOnly(True)
        btn = QPushButton("انتخاب فایل..."); btn.clicked.connect(self.choose_file)
        row.addWidget(self.path_edit); row.addWidget(btn); form.addRow("فایل ورودی:", row)
        self.profile = QComboBox(); self.profile.addItems(["قواعد مرجع Before / After ارسالی"])
        form.addRow("پروفایل پاک‌سازی:", self.profile); v.addWidget(grp)
        date_note = QLabel("قاعده تاریخ: هیچ فیلتر زمانی اعمال نمی‌شود. گزارش ۲۴ ساعته، ۷۲ ساعته، هفتگی، ماهانه و تجمعی با همین قواعد پردازش می‌شود؛ تمام ردیف‌های داده بررسی می‌شوند.")
        date_note.setWordWrap(True); date_note.setStyleSheet("background:#eaf4fb;padding:10px;border-radius:6px;color:#174a70")
        v.addWidget(date_note)
        buttons = QHBoxLayout()
        clean = QPushButton("۲) پاک‌سازی و پیش‌نمایش"); clean.clicked.connect(self.run_clean)
        export = QPushButton("۳) ذخیره خروجی پاک‌سازی‌شده"); export.clicked.connect(self.export_file); export.setObjectName("primary")
        buttons.addWidget(clean); buttons.addWidget(export); v.addLayout(buttons)
        self.summary = QLabel("هنوز فایلی انتخاب نشده است."); self.summary.setWordWrap(True)
        self.summary.setStyleSheet("padding:10px;background:#f3f5f7;border-radius:6px"); v.addWidget(self.summary)
        self.table = QTableWidget(); self.table.setAlternatingRowColors(True); v.addWidget(self.table)

        sendtab = QWidget(); sv = QVBoxLayout(sendtab); self.tabs.addTab(sendtab, "اتصال به DMS")
        info = QLabel("ارسال شبکه‌ای در این نسخه فعال نیست. فایل خام هرگز ارسال نمی‌شود. پس از تعیین قرارداد API و احراز هویت DMS، فقط خروجی تأییدشده ارسال خواهد شد.")
        info.setWordWrap(True); sv.addWidget(info)
        self.send_status = QLabel("وضعیت: تولید خروجی محلی فعال است؛ اتصال سرور در مرحله بعدی توسعه انجام می‌شود.")
        self.send_status.setWordWrap(True); sv.addWidget(self.send_status)

        logtab = QWidget(); lv = QVBoxLayout(logtab); self.tabs.addTab(logtab, "گزارش عملیات")
        self.log = QPlainTextEdit(); self.log.setReadOnly(True); lv.addWidget(self.log)
        self.log_msg("برنامه آماده است. پردازش فایل به‌صورت محلی انجام می‌شود.")
        self.setStyleSheet("QPushButton{padding:9px 14px;border-radius:5px;background:#e6edf2} QPushButton#primary{background:#176b45;color:white;font-weight:600} QLineEdit{padding:7px} QTableWidget{gridline-color:#ddd}")

    def log_msg(self, message: str):
        self.log.appendPlainText(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {message}")

    def choose_file(self):
        p, _ = QFileDialog.getOpenFileName(self, "انتخاب فایل Excel", "", "Excel (*.xlsx *.xlsm)")
        if p:
            self.file_path = Path(p); self.path_edit.setText(p); self.result = None; self.output_path = None
            self.summary.setText("فایل انتخاب شد. برای شناسایی و پاک‌سازی کلیک کنید.")
            self.table.clear(); self.table.setRowCount(0); self.table.setColumnCount(0)
            self.log_msg("انتخاب فایل: " + p)

    def run_clean(self):
        if not self.file_path:
            QMessageBox.warning(self, "فایل انتخاب نشده", "ابتدا فایل Excel را انتخاب کنید."); return
        try:
            outdir = Path.home() / "Documents" / "DMS_Cleaner_Output"
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = outdir / f"{self.file_path.stem}_cleaned_{stamp}.xlsx"
            self.result = clean_workbook(self.file_path, dest)
            self.output_path = dest; r = self.result
            kind_name = {"repair":"خرابی قالب", "stroke":"ضرب قالب", "oee":"OEE"}[r["kind"]]
            self.summary.setText(
                f"نوع فایل: {kind_name}\nردیف ورودی: {r['input_rows']:,} | ردیف خروجی: {r['output_rows']:,} | ردیف حذف‌شده: {r['removed_rows']:,}\n"
                f"ستون ورودی: {r['input_columns']} | ستون خروجی: {r['output_columns']} | ستون حذف‌شده: {r['removed_columns']}\n"
                f"خروجی آماده: {dest}\nهیچ فیلتر تاریخ اعمال نشده است."
            )
            ow = load_workbook(dest, data_only=True, read_only=True); ws = ow.active
            self.table.setColumnCount(len(r["headers"])); self.table.setHorizontalHeaderLabels(r["headers"]); self.table.setRowCount(0)
            for row in ws.iter_rows(min_row=2, max_row=min(ws.max_row, 21), values_only=True):
                rr = self.table.rowCount(); self.table.insertRow(rr)
                for c, val in enumerate(row): self.table.setItem(rr, c, QTableWidgetItem("" if val is None else str(val)))
            ow.close(); self.table.resizeColumnsToContents()
            self.log_msg(f"پاک‌سازی موفق: {r['input_rows']} -> {r['output_rows']} ردیف؛ {r['input_columns']} -> {r['output_columns']} ستون")
            QMessageBox.information(self, "پاک‌سازی انجام شد", "پاک‌سازی با موفقیت انجام شد. خروجی در پوشه Documents\\DMS_Cleaner_Output ذخیره شد.")
        except Exception as e:
            self.log_msg("خطا: " + str(e)); self.log_msg(traceback.format_exc())
            QMessageBox.critical(self, "خطا در پاک‌سازی", str(e))

    def export_file(self):
        if not self.output_path or not self.output_path.exists():
            QMessageBox.warning(self, "خروجی موجود نیست", "ابتدا فایل را پاک‌سازی کنید."); return
        suggested = "cleaned_" + self.file_path.stem + ".xlsx"
        p, _ = QFileDialog.getSaveFileName(self, "ذخیره خروجی", suggested, "Excel (*.xlsx)")
        if p:
            target = Path(p)
            if target.suffix.lower() != ".xlsx": target = target.with_suffix(".xlsx")
            shutil.copy2(self.output_path, target); self.log_msg("ذخیره خروجی: " + str(target))
            QMessageBox.information(self, "ذخیره شد", f"فایل خروجی ذخیره شد:\n{target}")

def main():
    app = QApplication(sys.argv); app.setLayoutDirection(Qt.RightToLeft)
    window = MainWindow(); window.show(); sys.exit(app.exec())

if __name__ == "__main__": main()
