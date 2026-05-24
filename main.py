import sys
import sqlite3
import os
import shutil
import time
import subprocess
import random
try:
    from PIL import Image
    import openpyxl
except ImportError:
    print("Внимание: Устанавливаю поддержку всех форматов фото (Pillow) и Excel (openpyxl)... Ждите...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "Pillow", "openpyxl"])
    from PIL import Image
    import openpyxl

from PySide6.QtWidgets import (QApplication, QMainWindow, QTableWidget, 
                             QTableWidgetItem, QVBoxLayout, QPushButton, 
                             QWidget, QLineEdit, QLabel, QComboBox, QHBoxLayout, 
                             QMessageBox, QDialog, QTabWidget, QHeaderView, QFrame, 
                             QTextEdit, QFileDialog, QGroupBox, QGridLayout)
from PySide6.QtGui import QColor, QPixmap, QImage, QIcon, QPalette
from PySide6.QtCore import Qt, QProcess

# --- НАСТРОЙКИ ПУТЕЙ И КОНФИГУРАЦИИ ---
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))


os.chdir(BASE_DIR)

CONFIG_PATH = os.path.join(BASE_DIR, "db_config.txt")

def get_db_path():
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            path = f.read().strip()
            if path and os.path.exists(path): return path
    return os.path.join(BASE_DIR, "inventory.db")

DB_PATH = get_db_path()
IMG_DIR = os.path.join(BASE_DIR, "stored_photos")

# Темно-красный цвет (#700000) для всего кода
STYLE_SHEET = """
QMainWindow { background-color: #f8f9fa; }
QGroupBox { font-weight: bold; border: 2px solid #700000; border-radius: 6px; margin-top: 12px; padding-top: 10px; }
QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 3px; color: #700000; }
QLabel { color: #333; }
QPushButton { background-color: #700000; color: white; border-radius: 4px; padding: 8px; font-weight: bold; border: none; }
QPushButton:hover { background-color: #4A0000; }
QLineEdit, QComboBox, QTextEdit { border: 1px solid #ced4da; padding: 6px; background: white; border-radius: 4px; }
QTableWidget { background: white; border: 1px solid #dee2e6; selection-background-color: #ffe5e5; selection-color: black; }
QHeaderView::section { background-color: #700000; color: white; font-weight: bold; padding: 4px; }
"""

class SettingsDialog(QDialog):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Настройки")
        self.setFixedSize(450, 200)
        self.setStyleSheet(STYLE_SHEET)
        layout = QVBoxLayout(self)
        
        layout.addWidget(QLabel("<b>Текущий путь к базе данных:</b>"))
        self.lbl_path = QLabel(DB_PATH)
        self.lbl_path.setWordWrap(True)
        layout.addWidget(self.lbl_path)
        
        self.btn_change = QPushButton("СМЕНИТЬ БАЗУ ДАННЫХ")
        self.btn_change.clicked.connect(self.change_db)
        layout.addWidget(self.btn_change)
        
        layout.addStretch()

    def change_db(self):
        f, _ = QFileDialog.getOpenFileName(self, "Выбор базы данных", "", "Файлы базы данных (*.db *.sqlite);;Все файлы (*.*)")
        if f:
            try:
                test_conn = sqlite3.connect(f)
                test_conn.execute("SELECT 1")
                test_conn.close()
                
                with open(CONFIG_PATH, "w", encoding="utf-8") as file:
                    file.write(f)
                
                QMessageBox.information(self, "Успешно", "Путь к базе данных изменен.\nПрограмма будет перезапущена.")
                QProcess.startDetached(sys.executable, sys.argv)
                QApplication.quit()
            except Exception as e:
                QMessageBox.critical(self, "Ошибка", f"Файл поврежден или не является базой данных SQLite.\n\nОшибка: {str(e)}")

class AddEditDialog(QDialog):
    def __init__(self, depts, stats, data=None, current_user_dept=None):
        super().__init__()
        self.setWindowTitle("Данные техники")
        self.setFixedSize(450, 750)
        self.setStyleSheet(STYLE_SHEET)
        layout = QVBoxLayout(self)
        
        self.name = QLineEdit(placeholderText="Название модели")
        
        inv_lay = QHBoxLayout()
        self.inv = QLineEdit(placeholderText="Инвентарный номер")
        self.inv.setReadOnly(True)
        self.btn_gen_inv = QPushButton("🔄")
        self.btn_gen_inv.setFixedSize(32, 32)
        self.btn_gen_inv.clicked.connect(self.generate_inv)
        inv_lay.addWidget(self.inv); inv_lay.addWidget(self.btn_gen_inv)
        
        self.dept = QComboBox(); self.dept.addItems(depts)
        self.status = QComboBox(); self.status.addItems(stats)
        
        self.status_desc = QTextEdit()
        self.status_desc.setMaximumHeight(80)
        self.status_desc.setPlaceholderText("Опишите текущий статус (например: отправлен в ремонт)...")
        
        self.desc = QTextEdit()
        self.img_path = ""; self.current_photo_name = data['p'] if data else ""

        layout.addWidget(QLabel("Модель:")); layout.addWidget(self.name)
        layout.addWidget(QLabel("Инвентарный номер:")); layout.addLayout(inv_lay)
        layout.addWidget(QLabel("Отдел:")); layout.addWidget(self.dept)
        layout.addWidget(QLabel("Статус:")); layout.addWidget(self.status)
        layout.addWidget(QLabel("Описание статуса:")); layout.addWidget(self.status_desc)
        layout.addWidget(QLabel("Описание:")); layout.addWidget(self.desc)
        
        self.btn_img = QPushButton("📸 ВЫБРАТЬ ФОТО")
        self.btn_img.clicked.connect(self.pick_image)
        self.lbl_info = QLabel(f"Файл: {self.current_photo_name}" if self.current_photo_name else "Фото не выбрано")
        layout.addWidget(self.btn_img); layout.addWidget(self.lbl_info)

        if data:
            self.name.setText(data['m']); self.inv.setText(data['i'])
            self.dept.setCurrentText(data['d']); self.status.setCurrentText(data['s'])
            self.desc.setText(data['desc'])
            self.status_desc.setText(data.get('sd', ''))
        else:
            if "В резерве" in stats: self.status.setCurrentText("В резерве")
            if current_user_dept and current_user_dept in depts: self.dept.setCurrentText(current_user_dept)
            self.generate_inv()

        btn_save = QPushButton("СОХРАНИТЬ"); btn_save.setFixedHeight(40); btn_save.clicked.connect(self.accept)
        layout.addWidget(btn_save)

    def generate_inv(self):
        dept_str = self.dept.currentText()
        prefix = dept_str[:3].upper() if dept_str else "XXX"
        unique_suffix = str(int(time.time()))[-4:] + str(random.randint(10, 99))
        date_part = time.strftime("%Y%m")
        self.inv.setText(f"{prefix}-{date_part}-{unique_suffix}")

    def pick_image(self):
        f, _ = QFileDialog.getOpenFileName(self, "Выбор изображения", "", "Изображения (*.jpg *.jpeg *.png *.webp *.bmp)")
        if f:
            self.img_path = f
            self.lbl_info.setText(f"Выбрано: {os.path.basename(f)}")

class FactoryApp(QMainWindow):
    def __init__(self, role, user, dept_id):
        super().__init__()
        self.role, self.user, self.user_dept_id = role, user, dept_id
        self.setWindowTitle(f"Учёт ВТ — {self.user}")
        self.resize(1300, 850)
        self.setStyleSheet(STYLE_SHEET)

        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)
        self.tab_inv = QWidget()
        self.init_inv_ui()
        self.tabs.addTab(self.tab_inv, "📋 Реестр техники")

        if self.role == 'admin':
            self.tab_adm = QWidget()
            self.init_adm_ui()
            self.tabs.addTab(self.tab_adm, "⚙️ Возможности админа")

        self.refresh_all()

    def init_inv_ui(self):
        layout = QHBoxLayout(self.tab_inv)
        left_side = QVBoxLayout()
        
        search_box = QGroupBox("Фильтры")
        s_lay = QGridLayout(search_box)
        self.s_id = QLineEdit(); self.s_id.setPlaceholderText("ID")
        self.s_model = QLineEdit(); self.s_model.setPlaceholderText("Модель")
        self.s_inv = QLineEdit(); self.s_inv.setPlaceholderText("Инвентарный номер")
        self.f_dept = QComboBox(); self.f_status = QComboBox()
        
        s_lay.addWidget(QLabel("ID:"), 0, 0); s_lay.addWidget(self.s_id, 0, 1)
        s_lay.addWidget(QLabel("Модель:"), 0, 2); s_lay.addWidget(self.s_model, 0, 3)
        s_lay.addWidget(QLabel("Инвентарный номер:"), 0, 4); s_lay.addWidget(self.s_inv, 0, 5)
        s_lay.addWidget(QLabel("Отдел:"), 1, 0); s_lay.addWidget(self.f_dept, 1, 1, 1, 2)
        s_lay.addWidget(QLabel("Статус:"), 1, 3); s_lay.addWidget(self.f_status, 1, 4, 1, 2)
        
        btn_reset = QPushButton("🔄 Сброс")
        btn_reset.clicked.connect(self.reset_filters)
        s_lay.addWidget(btn_reset, 2, 5)

        for w in [self.s_id, self.s_model, self.s_inv]: w.textChanged.connect(self.refresh_all)
        self.f_dept.currentIndexChanged.connect(self.refresh_all)
        self.f_status.currentIndexChanged.connect(self.refresh_all)

        act_lay = QHBoxLayout()
        self.btn_add = QPushButton("+ ДОБАВИТЬ")
        self.btn_edit = QPushButton("✏️ ИЗМЕНИТЬ")
        self.btn_del = QPushButton("❌ УДАЛИТЬ")
        self.btn_add.clicked.connect(self.open_add)
        self.btn_edit.clicked.connect(self.open_edit)
        self.btn_del.clicked.connect(self.do_delete)
        act_lay.addWidget(self.btn_add); act_lay.addWidget(self.btn_edit); act_lay.addWidget(self.btn_del)
        
        act_lay.addStretch() # Отправляем следующие элементы вправо
        
        # ДОБАВЛЕНА КНОПКА ЭКСПОРТА СПРАВА СВЕРХУ
        self.btn_export = QPushButton("📊 ОТЧЕТ EXCEL")
        self.btn_export.clicked.connect(self.export_excel)
        act_lay.addWidget(self.btn_export)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["ID", "Модель", "Инвентарный номер", "Отдел", "Статус"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.itemSelectionChanged.connect(self.load_details)
        
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)

        self.table.setColumnWidth(0, 45)   # ID
        self.table.setColumnWidth(1, 260)  # Модель
        self.table.setColumnWidth(2, 150)  # Инвентарный номер
        self.table.setColumnWidth(3, 320)  # Отдел
        
        header.setSectionResizeMode(4, QHeaderView.Stretch)

        self.table.setSelectionBehavior(QTableWidget.SelectRows) 
        
        left_side.addWidget(search_box); left_side.addLayout(act_lay); left_side.addWidget(self.table)

        self.btn_settings = QPushButton("⚙️ НАСТРОЙКИ СИСТЕМЫ")
        self.btn_settings.setFixedHeight(35)
        self.btn_settings.clicked.connect(self.open_settings)
        left_side.addWidget(self.btn_settings)

        right_panel = QFrame(); right_panel.setFixedWidth(350); right_panel.setStyleSheet("background: white;")
        r_lay = QVBoxLayout(right_panel)

        self.lbl_pic = QLabel("Выберите технику")
        self.lbl_pic.setFixedSize(320, 240); self.lbl_pic.setAlignment(Qt.AlignCenter)
        self.lbl_pic.setStyleSheet("border: 2px solid #700000; background: #fff;")
        self.lbl_pic.setScaledContents(True)

        self.lbl_card_model = QLabel("<b>Модель:</b> -")
        self.lbl_card_inv = QLabel("<b>Инвентарный номер:</b> -")
        self.lbl_card_dept = QLabel("<b>Отдел:</b> -")
        self.lbl_card_status = QLabel("<b>Статус:</b> -")
        self.lbl_card_status_desc = QLabel("<b>Описание статуса:</b> -")
        self.lbl_card_status_desc.setWordWrap(True)

        self.txt_desc = QTextEdit(); self.txt_desc.setReadOnly(True)

        r_lay.addWidget(QLabel("ВИЗУАЛЬНЫЙ ОСМОТР:")); r_lay.addWidget(self.lbl_pic)
        r_lay.addWidget(self.lbl_card_model); r_lay.addWidget(self.lbl_card_inv)
        r_lay.addWidget(self.lbl_card_dept); r_lay.addWidget(self.lbl_card_status)
        r_lay.addWidget(self.lbl_card_status_desc)
        r_lay.addWidget(QLabel("ТЕХ. ОПИСАНИЕ:")); r_lay.addWidget(self.txt_desc)
        
        layout.addLayout(left_side, 3); layout.addWidget(right_panel)

    def export_excel(self):
        path, _ = QFileDialog.getSaveFileName(self, "Сохранить отчет Excel", "Отчет_Инвентаризация.xlsx", "Excel Files (*.xlsx);;All Files (*)")
        if path:
            try:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Реестр техники"
                
                # Заголовки
                headers = ["ID", "Модель", "Инвентарный номер", "Отдел", "Статус"]
                ws.append(headers)
                
                # Данные из таблицы
                for row in range(self.table.rowCount()):
                    row_data = []
                    for col in range(self.table.columnCount()):
                        item = self.table.item(row, col)
                        row_data.append(item.text() if item else "")
                    ws.append(row_data)
                
                wb.save(path)
                QMessageBox.information(self, "Успех", f"Отчет успешно сохранен!\n\nПуть: {path}")
            except Exception as e:
                QMessageBox.critical(self, "Ошибка", f"Не удалось сохранить Excel файл:\n{str(e)}")

    def open_settings(self):
        SettingsDialog().exec()

    def load_details(self):
        row = self.table.currentRow()
        if row < 0:
            self.lbl_pic.clear(); self.lbl_pic.setText("Выберите технику"); return
        
        tid = self.table.item(row, 0).text()
        conn = sqlite3.connect(DB_PATH)
        res = conn.execute("SELECT photo, desc, model, inv_num, dept, status, status_desc FROM equipment WHERE id=?", (tid,)).fetchone()
        conn.close()
        
        if res:
            self.lbl_card_model.setText(f"<b>Модель:</b> {res[2]}")
            self.lbl_card_inv.setText(f"<b>Инвентарный номер:</b> {res[3]}")
            self.lbl_card_dept.setText(f"<b>Отдел:</b> {res[4]}")
            self.lbl_card_status.setText(f"<b>Статус:</b> {res[5]}")
            self.lbl_card_status_desc.setText(f"<b>Описание статуса:</b> {res[6] if res[6] else '-'}")
            self.txt_desc.setText(res[1] if res[1] else "")
            
            if res[0]:
                path = os.path.join(IMG_DIR, res[0])
                if os.path.exists(path):
                    pix = QPixmap(path)
                    if pix.isNull():
                        try:
                            pil_img = Image.open(path).convert("RGBA")
                            data = pil_img.tobytes("raw", "RGBA")
                            q_img = QImage(data, pil_img.width, pil_img.height, QImage.Format_RGBA8888)
                            pix = QPixmap.fromImage(q_img)
                        except Exception as e: print(f"Ошибка загрузки фото: {e}")
                    if not pix.isNull():
                        self.lbl_pic.setPixmap(pix.scaled(320, 240, Qt.KeepAspectRatio, Qt.SmoothTransformation))
                    else: self.lbl_pic.setText("⚠️ Ошибка формата")
                else: self.lbl_pic.setText("⚠️ Файл не найден")
            else: self.lbl_pic.setText("Фото отсутствует")

    def populate_color_combo(self, combo):
        combo.clear()
        colors = {"Нет цвета": "", "Красный": "#FFCCCC", "Зеленый": "#CCFFCC", 
                  "Синий": "#CCCCFF", "Желтый": "#FFFFCC", "Оранжевый": "#FFE5B4", "Серый": "#E0E0E0"}
        for name, hex_val in colors.items():
            if hex_val:
                pix = QPixmap(15, 15); pix.fill(QColor(hex_val))
                combo.addItem(QIcon(pix), name, hex_val)
            else:
                combo.addItem("Нет цвета", "")

    def refresh_all(self):
        try:
            conn = sqlite3.connect(DB_PATH); cur = conn.cursor()
            cur.execute("SELECT name FROM departments"); self.depts = [r[0] for r in cur.fetchall()]
            cur.execute("SELECT name, color FROM statuses"); stat_data = cur.fetchall()
            self.stats = [r[0] for r in stat_data]
            self.stat_colors = {r[0]: r[1] for r in stat_data}
            
            if self.role == 'admin':
                self.cb_del_dept.blockSignals(True); self.cb_del_dept.clear(); self.cb_del_dept.addItems(self.depts); self.cb_del_dept.blockSignals(False)
                self.cb_del_stat.blockSignals(True); self.cb_del_stat.clear(); self.cb_del_stat.addItems(self.stats); self.cb_del_stat.blockSignals(False)
                self.cb_edit_stat.blockSignals(True); self.cb_edit_stat.clear(); self.cb_edit_stat.addItems(self.stats); self.cb_edit_stat.blockSignals(False)
                self.cb_edit_dept.blockSignals(True); self.cb_edit_dept.clear(); self.cb_edit_dept.addItems(self.depts); self.cb_edit_dept.blockSignals(False)
                self.cb_link_dept.blockSignals(True); self.cb_link_dept.clear(); self.cb_link_dept.addItems(["Нет привязки"] + self.depts); self.cb_link_dept.blockSignals(False)
                
                cur.execute("SELECT username FROM users"); users = [r[0] for r in cur.fetchall()]
                self.cb_edit_user.blockSignals(True); self.cb_edit_user.clear(); self.cb_edit_user.addItems(users); self.cb_edit_user.blockSignals(False)
                self.cb_link_user_dept.blockSignals(True); self.cb_link_user_dept.clear(); self.cb_link_user_dept.addItems(["Нет привязки"] + self.depts); self.cb_link_user_dept.blockSignals(False)

            for cb, items, label in [(self.f_dept, self.depts, "Все отделы"), (self.f_status, self.stats, "Все статусы")]:
                cb.blockSignals(True); curr = cb.currentText(); cb.clear()
                cb.addItems([label] + items); cb.setCurrentText(curr if curr in ([label] + items) else label); cb.blockSignals(False)

            allowed_depts = []
            if self.user_dept_id and self.role != 'admin':
                cur.execute("SELECT name, linked_dept_id FROM departments WHERE id=?", (self.user_dept_id,))
                d_res = cur.fetchone()
                if d_res:
                    allowed_depts.append(d_res[0])
                    if d_res[1]:
                        cur.execute("SELECT name FROM departments WHERE id=?", (d_res[1],))
                        l_res = cur.fetchone()
                        if l_res: allowed_depts.append(l_res[0])

            sql = "SELECT id, model, inv_num, dept, status FROM equipment WHERE 1=1"; params = []
            if allowed_depts:
                placeholders = ','.join('?' * len(allowed_depts))
                sql += f" AND dept IN ({placeholders})"
                params.extend(allowed_depts)

            if self.s_id.text(): sql += " AND id LIKE ?"; params.append(f"%{self.s_id.text()}%")
            if self.s_model.text(): sql += " AND model LIKE ?"; params.append(f"%{self.s_model.text()}%")
            if self.s_inv.text(): sql += " AND inv_num LIKE ?"; params.append(f"%{self.s_inv.text()}%")
            if self.f_dept.currentText() != "Все отделы": sql += " AND dept = ?"; params.append(self.f_dept.currentText())
            if self.f_status.currentText() != "Все статусы": sql += " AND status = ?"; params.append(self.f_status.currentText())

            cur.execute(sql, params); rows = cur.fetchall(); self.table.setRowCount(0)
            for idx, r in enumerate(rows):
                self.table.insertRow(idx)
                for c, val in enumerate(r):
                    item = QTableWidgetItem(str(val))
                    if c == 4 and r[4] in self.stat_colors and self.stat_colors[r[4]]: 
                        item.setBackground(QColor(self.stat_colors[r[4]]))
                    self.table.setItem(idx, c, item)
            
            if self.role == 'admin':
                cur.execute("SELECT u.id, u.username, u.role, d.name FROM users u LEFT JOIN departments d ON u.dept_id = d.id"); u_rows = cur.fetchall()
                self.u_table.setRowCount(0)
                for idx, r in enumerate(u_rows):
                    self.u_table.insertRow(idx); [self.u_table.setItem(idx, c, QTableWidgetItem(str(v) if v else "Нет привязки")) for c, v in enumerate(r)]
            conn.close()
        except Exception as e: print(e)

    def init_adm_ui(self):
        main_lay = QVBoxLayout(self.tab_adm)
        top_row = QHBoxLayout()

        gb_dept = QGroupBox("УПРАВЛЕНИЕ ПОДРАЗДЕЛЕНИЯМИ")
        d_lay = QVBoxLayout(gb_dept)
        self.in_dept = QLineEdit(placeholderText="Название нового отдела...")
        btn_d = QPushButton("➕ ДОБАВИТЬ"); btn_d.clicked.connect(self.add_dept)
        self.cb_del_dept = QComboBox() 
        btn_del_d = QPushButton("🗑️ УДАЛИТЬ ВЫБРАННЫЙ"); btn_del_d.clicked.connect(self.del_dept)
        d_lay.addWidget(QLabel("Добавить:")); d_lay.addWidget(self.in_dept); d_lay.addWidget(btn_d)
        d_lay.addSpacing(10); d_lay.addWidget(QLabel("Удалить из списка:")); d_lay.addWidget(self.cb_del_dept); d_lay.addWidget(btn_del_d)
        
        d_lay.addSpacing(10); d_lay.addWidget(QLabel("Изменить привязку отдела:"));
        edit_d_lay = QHBoxLayout()
        self.cb_edit_dept = QComboBox(); self.cb_link_dept = QComboBox()
        btn_edit_d = QPushButton("Обновить привязку"); btn_edit_d.clicked.connect(self.update_dept_link)
        edit_d_lay.addWidget(self.cb_edit_dept); edit_d_lay.addWidget(QLabel("->")); edit_d_lay.addWidget(self.cb_link_dept); edit_d_lay.addWidget(btn_edit_d)
        d_lay.addLayout(edit_d_lay)
        top_row.addWidget(gb_dept)

        gb_stat = QGroupBox("УПРАВЛЕНИЕ СТАТУСАМИ")
        s_lay = QVBoxLayout(gb_stat)
        self.in_stat = QLineEdit(placeholderText="Название статуса...")
        btn_s = QPushButton("➕ ДОБАВИТЬ"); btn_s.clicked.connect(self.add_status)
        self.cb_del_stat = QComboBox() 
        btn_del_s = QPushButton("🗑️ УДАЛИТЬ ВЫБРАННЫЙ"); btn_del_s.clicked.connect(self.del_status)
        s_lay.addWidget(QLabel("Добавить:")); s_lay.addWidget(self.in_stat); s_lay.addWidget(btn_s)
        s_lay.addSpacing(10); s_lay.addWidget(QLabel("Удалить из списка:")); s_lay.addWidget(self.cb_del_stat); s_lay.addWidget(btn_del_s)
        
        s_lay.addSpacing(10); s_lay.addWidget(QLabel("Изменить цвет статуса:"));
        edit_s_lay = QHBoxLayout()
        self.cb_edit_stat = QComboBox(); self.cb_color = QComboBox()
        self.populate_color_combo(self.cb_color)
        btn_edit_s = QPushButton("Обновить цвет"); btn_edit_s.clicked.connect(self.update_status_color)
        edit_s_lay.addWidget(self.cb_edit_stat); edit_s_lay.addWidget(self.cb_color); edit_s_lay.addWidget(btn_edit_s)
        s_lay.addLayout(edit_s_lay)
        top_row.addWidget(gb_stat)

        main_lay.addLayout(top_row)

        gb_user = QGroupBox("УПРАВЛЕНИЕ ПОЛЬЗОВАТЕЛЯМИ")
        u_lay = QGridLayout(gb_user)
        self.un = QLineEdit(); self.up = QLineEdit(); self.ur = QComboBox(); self.ur.addItems(["operator", "admin"])
        u_lay.addWidget(QLabel("Логин:"), 0, 0); u_lay.addWidget(self.un, 0, 1)
        u_lay.addWidget(QLabel("Пароль:"), 1, 0); u_lay.addWidget(self.up, 1, 1)
        u_lay.addWidget(QLabel("Роль:"), 2, 0); u_lay.addWidget(self.ur, 2, 1)
        btn_u = QPushButton("СОЗДАТЬ ЮЗЕРА"); btn_u.clicked.connect(self.add_user)
        u_lay.addWidget(btn_u, 3, 0, 1, 2)
        
        u_lay.addWidget(QLabel("Изменить привязку юзера:"), 4, 0, 1, 2)
        self.cb_edit_user = QComboBox(); self.cb_link_user_dept = QComboBox()
        btn_edit_u = QPushButton("Обновить привязку"); btn_edit_u.clicked.connect(self.update_user_link)
        u_lay.addWidget(self.cb_edit_user, 5, 0); u_lay.addWidget(self.cb_link_user_dept, 5, 1); u_lay.addWidget(btn_edit_u, 6, 0, 1, 2)
        
        main_lay.addWidget(gb_user)

        self.u_table = QTableWidget(0, 4); self.u_table.setHorizontalHeaderLabels(["ID", "Логин", "Роль", "Привязан к Отделу"])
        self.u_table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        btn_del_u = QPushButton("УДАЛИТЬ ВЫБРАННОГО ЮЗЕРА"); btn_del_u.clicked.connect(self.del_user)
        main_lay.addWidget(self.u_table); main_lay.addWidget(btn_del_u)

    def reset_filters(self):
        self.s_id.clear(); self.s_model.clear(); self.s_inv.clear()
        self.f_dept.setCurrentIndex(0); self.f_status.setCurrentIndex(0); self.refresh_all()

    def get_current_user_dept_name(self):
        if not self.user_dept_id: return None
        conn = sqlite3.connect(DB_PATH)
        r = conn.execute("SELECT name FROM departments WHERE id=?", (self.user_dept_id,)).fetchone()
        conn.close()
        return r[0] if r else None

    def open_add(self):
        d = AddEditDialog(self.depts, self.stats, current_user_dept=self.get_current_user_dept_name())
        if d.exec():
            img = ""
            if d.img_path:
                ext = os.path.splitext(d.img_path)[1].lower()
                img = f"img_{int(time.time())}{ext}"
                if not os.path.exists(IMG_DIR): os.makedirs(IMG_DIR)
                shutil.copy(d.img_path, os.path.join(IMG_DIR, img))
            conn = sqlite3.connect(DB_PATH)
            conn.execute("INSERT INTO equipment (model, inv_num, dept, status, desc, photo, status_desc) VALUES (?,?,?,?,?,?,?)",
                         (d.name.text(), d.inv.text(), d.dept.currentText(), d.status.currentText(), d.desc.toPlainText(), img, d.status_desc.toPlainText()))
            conn.commit(); conn.close(); self.refresh_all()

    def open_edit(self):
        row = self.table.currentRow()
        if row < 0: return
        tid = self.table.item(row, 0).text()
        conn = sqlite3.connect(DB_PATH)
        r = conn.execute("SELECT model, inv_num, dept, status, desc, photo, status_desc FROM equipment WHERE id=?", (tid,)).fetchone()
        conn.close()
        
        d = AddEditDialog(self.depts, self.stats, {'m':r[0],'i':r[1],'d':r[2],'s':r[3],'desc':r[4],'p':r[5], 'sd':r[6]})
        if d.exec():
            img = r[5]
            if d.img_path:
                ext = os.path.splitext(d.img_path)[1].lower()
                img = f"upd_{int(time.time())}{ext}"
                if not os.path.exists(IMG_DIR): os.makedirs(IMG_DIR)
                shutil.copy(d.img_path, os.path.join(IMG_DIR, img))
            
            new_status = d.status.currentText()
            conn = sqlite3.connect(DB_PATH)
            conn.execute("UPDATE equipment SET model=?, inv_num=?, dept=?, status=?, desc=?, photo=?, status_desc=? WHERE id=?",
                         (d.name.text(), d.inv.text(), d.dept.currentText(), new_status, d.desc.toPlainText(), img, d.status_desc.toPlainText(), tid))
            
            if r[3] != new_status:
                conn.execute("INSERT INTO equipment_logs (equipment_id, user_id, action, timestamp, details) VALUES (?, ?, ?, ?, ?)",
                             (tid, self.user, "Смена статуса", time.strftime("%Y-%m-%d %H:%M:%S"), f"{r[3]} -> {new_status}"))
            
            conn.commit(); conn.close(); self.refresh_all(); self.load_details()
            
    def do_delete(self):
        row = self.table.currentRow()
        if row < 0: return

        # Создаем кастомное окно
        msg = QMessageBox(self)
        msg.setWindowTitle("удаление нескольких элементов")
        msg.setText("<p align='center' style='font-size: 14px;'>вы уверены что хотите удалить запись ?</p>")
        
        # Настраиваем кнопки
        btn_yes = msg.addButton("Да", QMessageBox.YesRole)
        btn_no = msg.addButton("Нет", QMessageBox.NoRole)
        msg.setDefaultButton(btn_no)

        # Стиль окна (белый фон, темный текст, бордовые кнопки под стиль ПАО «Красное знамя»)
        msg.setStyleSheet("""
            QMessageBox { background-color: white; }
            QLabel { color: #333; min-width: 350px; min-height: 50px; }
            QPushButton { 
                background-color: #700000; 
                border: 1px solid #ccc; 
                border-radius: 4px; 
                padding: 6px 20px; 
                min-width: 80px; 
            }
            QPushButton:hover { background-color: #700000; border: 1px solid #bbb; }
        """)

        msg.exec()

        if msg.clickedButton() == btn_yes:
            conn = sqlite3.connect(DB_PATH)
            conn.execute("DELETE FROM equipment WHERE id=?", (self.table.item(row, 0).text(),))
            conn.commit()
            conn.close()
            self.refresh_all()
            self.load_details()

    def add_dept(self):
        t = self.in_dept.text().strip()
        if t:
            conn = sqlite3.connect(DB_PATH); conn.execute("INSERT OR IGNORE INTO departments (name) VALUES (?)", (t,))
            conn.commit(); conn.close(); self.in_dept.clear(); self.refresh_all()

    def update_dept_link(self):
        d_name = self.cb_edit_dept.currentText()
        l_name = self.cb_link_dept.currentText()
        if d_name:
            conn = sqlite3.connect(DB_PATH)
            l_id = None
            if l_name != "Нет привязки":
                res = conn.execute("SELECT id FROM departments WHERE name=?", (l_name,)).fetchone()
                if res: l_id = res[0]
            conn.execute("UPDATE departments SET linked_dept_id=? WHERE name=?", (l_id, d_name))
            conn.commit(); conn.close(); self.refresh_all()

    def del_dept(self):
        t = self.cb_del_dept.currentText()
        if t and QMessageBox.question(self, "Удаление", f"Удалить отдел '{t}'?") == QMessageBox.Yes:
            conn = sqlite3.connect(DB_PATH); conn.execute("DELETE FROM departments WHERE name=?", (t,))
            conn.commit(); conn.close(); self.refresh_all()

    def add_status(self):
        t = self.in_stat.text().strip()
        if t:
            conn = sqlite3.connect(DB_PATH); conn.execute("INSERT OR IGNORE INTO statuses (name) VALUES (?)", (t,))
            conn.commit(); conn.close(); self.in_stat.clear(); self.refresh_all()

    def update_status_color(self):
        s_name = self.cb_edit_stat.currentText()
        c_val = self.cb_color.currentData()
        if s_name:
            conn = sqlite3.connect(DB_PATH)
            conn.execute("UPDATE statuses SET color=? WHERE name=?", (c_val, s_name))
            conn.commit(); conn.close(); self.refresh_all()

    def del_status(self):
        t = self.cb_del_stat.currentText()
        if t and QMessageBox.question(self, "Удаление", f"Удалить статус '{t}'?") == QMessageBox.Yes:
            conn = sqlite3.connect(DB_PATH); conn.execute("DELETE FROM statuses WHERE name=?", (t,))
            conn.commit(); conn.close(); self.refresh_all()

    def add_user(self):
        u, p, r = self.un.text().strip(), self.up.text().strip(), self.ur.currentText()
        if u and p:
            conn = sqlite3.connect(DB_PATH)
            try: conn.execute("INSERT INTO users (username, password, role) VALUES (?,?,?)", (u,p,r)); conn.commit()
            except: QMessageBox.warning(self, "Ошибка", "Логин занят")
            conn.close(); self.un.clear(); self.up.clear(); self.refresh_all()

    def update_user_link(self):
        u_name = self.cb_edit_user.currentText()
        d_name = self.cb_link_user_dept.currentText()
        if u_name:
            conn = sqlite3.connect(DB_PATH)
            d_id = None
            if d_name != "Нет привязки":
                res = conn.execute("SELECT id FROM departments WHERE name=?", (d_name,)).fetchone()
                if res: d_id = res[0]
            conn.execute("UPDATE users SET dept_id=? WHERE username=?", (d_id, u_name))
            conn.commit(); conn.close(); self.refresh_all()

    def del_user(self):
        row = self.u_table.currentRow()
        if row > -1:
            if self.u_table.item(row, 1).text() == self.user: return
            conn = sqlite3.connect(DB_PATH); conn.execute("DELETE FROM users WHERE id=?", (self.u_table.item(row, 0).text(),))
            conn.commit(); conn.close(); self.refresh_all()

class LoginDialog(QDialog):
    def __init__(self):
        super().__init__(); self.setWindowTitle("Вход"); self.setFixedSize(300, 200); self.setStyleSheet(STYLE_SHEET)
        l = QVBoxLayout(self); self.u = QLineEdit(placeholderText="Логин"); self.p = QLineEdit(placeholderText="Пароль")
        self.p.setEchoMode(QLineEdit.Password); b = QPushButton("ВОЙТИ"); b.clicked.connect(self.auth)
        l.addWidget(QLabel("АВТОРИЗАЦИЯ")); l.addWidget(self.u); l.addWidget(self.p); l.addWidget(b); self.res = None
    
    def auth(self):
        try:
            conn = sqlite3.connect(DB_PATH)
            r = conn.execute("SELECT role, username, dept_id FROM users WHERE username=? AND password=?", (self.u.text(), self.p.text())).fetchone()
            conn.close()
            if r: 
                self.res = r
                self.accept()
            else: 
                QMessageBox.warning(self, "Ошибка", "Неверный логин или пароль!")
        except Exception as e:
            QMessageBox.critical(self, "Критическая ошибка", f"Ошибка при подключении к базе данных:\n{str(e)}")

if __name__ == "__main__":
    # --- БЛОКИРОВКА СИСТЕМНОЙ ТЕМЫ WINDOWS ---
    os.environ["QT_QPA_PLATFORM"] = "windows:darkmode=0"
    os.environ["QT_COLOR_MODE"] = "light"
    
    app = QApplication(sys.argv)
    
    app.setStyle("Fusion")
    palette = QPalette()
    palette.setColor(QPalette.Window, QColor("#f8f9fa"))
    palette.setColor(QPalette.WindowText, Qt.black)
    palette.setColor(QPalette.Base, Qt.white)
    palette.setColor(QPalette.Text, Qt.black)
    palette.setColor(QPalette.Button, QColor("#f8f9fa"))
    palette.setColor(QPalette.ButtonText, Qt.black)
    app.setPalette(palette)
    
    if not os.path.exists(IMG_DIR): os.makedirs(IMG_DIR)
    
    conn = sqlite3.connect(DB_PATH); cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS users (id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, role TEXT, dept_id INTEGER)")
    cur.execute("CREATE TABLE IF NOT EXISTS departments (id INTEGER PRIMARY KEY, name TEXT UNIQUE, linked_dept_id INTEGER)")
    cur.execute("CREATE TABLE IF NOT EXISTS statuses (id INTEGER PRIMARY KEY, name TEXT UNIQUE, color TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS equipment (id INTEGER PRIMARY KEY AUTOINCREMENT, model TEXT, inv_num TEXT, dept TEXT, status TEXT, desc TEXT, photo TEXT, status_desc TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS equipment_logs (id INTEGER PRIMARY KEY AUTOINCREMENT, equipment_id INTEGER, user_id TEXT, action TEXT, timestamp TEXT, details TEXT)")
    
    try: cur.execute("ALTER TABLE equipment ADD COLUMN status_desc TEXT")
    except: pass
    try: cur.execute("ALTER TABLE users ADD COLUMN dept_id INTEGER")
    except: pass
    try: cur.execute("ALTER TABLE departments ADD COLUMN linked_dept_id INTEGER")
    except: pass
    try: cur.execute("ALTER TABLE statuses ADD COLUMN color TEXT")
    except: pass
    
    for s in ["В резерве", "Работает", "В ремонте", "Списано"]: cur.execute("INSERT OR IGNORE INTO statuses (name) VALUES (?)", (s,))
 
    if not cur.execute("SELECT * FROM users WHERE username='admin'").fetchone():
        cur.execute("INSERT INTO users (username, password, role) VALUES ('admin', 'admin777', 'admin')")
    conn.commit(); conn.close()
    
    log = LoginDialog()
    if log.exec():
        win = FactoryApp(log.res[0], log.res[1], log.res[2]); win.show(); sys.exit(app.exec())