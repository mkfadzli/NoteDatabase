import sys
import os
import json
import openpyxl
import logging
import traceback
from pathlib import Path
from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
                             QListWidget, QListWidgetItem, QTextEdit, QPushButton, QLineEdit, QMessageBox, 
                             QFileDialog, QLabel, QDialog, QDialogButtonBox, QGraphicsDropShadowEffect, QGridLayout,
                             QColorDialog, QFontDialog)
from PyQt6.QtGui import QIcon, QColor, QFont
from PyQt6.QtCore import Qt, QTimer, pyqtSignal
import psutil
from datetime import datetime
import subprocess
try:
    import winreg
except ImportError:
    winreg = None

APP_NAME = "NoteDatabase"


def app_data_dir():
    base_dir = os.getenv("APPDATA")
    if base_dir:
        return Path(base_dir) / APP_NAME
    return Path.home() / f".{APP_NAME.lower()}"


DATA_DIR = app_data_dir()
DATA_FILE = DATA_DIR / "app_data.json"
LOG_FILE = DATA_DIR / "app.log"


def resource_path(relative_path):
    if hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / relative_path
    return Path(__file__).resolve().parent / relative_path


class AddNoteDialog(QDialog):
    def __init__(self, parent=None, font_settings=None):
        super().__init__(parent)
        self.font_settings = font_settings
        self.setWindowTitle("Add Note")
        self.layout = QVBoxLayout(self)

        self.title_label = QLabel("Title:")
        self.title_input = QLineEdit()
        self.content_label = QLabel("Content:")
        self.content_input = QTextEdit()

        self.layout.addWidget(self.title_label)
        self.layout.addWidget(self.title_input)
        self.layout.addWidget(self.content_label)
        self.layout.addWidget(self.content_input)

        self.buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        self.layout.addWidget(self.buttons)

        self.apply_font_settings()
        self.apply_dark_theme()

        self.setMinimumWidth(900)
        self.setMinimumHeight(600)

    def apply_font_settings(self):
        if self.font_settings:
            title_font = self.font_settings['title']['font']
            content_font = self.font_settings['content']['font']
            title_color = self.font_settings['title']['color']
            content_color = self.font_settings['content']['color']

            self.title_input.setFont(title_font)
            self.title_input.setStyleSheet(f"color: {title_color.name()};")
            self.content_input.setFont(content_font)
            self.content_input.setStyleSheet(f"color: {content_color.name()};")

    def apply_dark_theme(self):
        self.setStyleSheet("""
            QDialog {
                background-color: #2E2E2E;
                color: #FFFFFF;
            }
            QLabel {
                color: #FFFFFF;
            }
            QLineEdit, QTextEdit {
                background-color: #3E3E3E;
                color: #FFFFFF;
                border: 1px solid #5E5E5E;
            }
            QPushButton {
                background-color: #4E4E4E;
                color: #FFFFFF;
                border: none;
                padding: 5px 10px;
            }
            QPushButton:hover {
                background-color: #5E5E5E;
            }
        """)

    def get_input(self):
        return self.title_input.text(), self.content_input.toPlainText()

class SettingsDialog(QDialog):
    settings_changed = pyqtSignal()

    def __init__(self, parent=None, font_settings=None):
        super().__init__(parent)
        self.font_settings = font_settings
        self.setWindowTitle("Settings")
        self.layout = QVBoxLayout(self)

        # Set font size for the entire dialog
        dialog_font = QFont()
        dialog_font.setPointSize(10)
        self.setFont(dialog_font)

        # Create a grid layout for the buttons
        button_grid = QGridLayout()

        self.title_font_button = QPushButton("Entry Font")
        self.title_color_button = QPushButton("Entry Color")
        self.content_font_button = QPushButton("Note Font")
        self.content_color_button = QPushButton("Note Color")     

        self.title_font_button.clicked.connect(self.change_title_font)
        self.title_color_button.clicked.connect(self.change_title_color)
        self.content_font_button.clicked.connect(self.change_content_font)
        self.content_color_button.clicked.connect(self.change_content_color)       

        # Style and add buttons to the grid layout
        self.style_button(self.title_font_button, "#4CAF50")  # Green
        self.style_button(self.title_color_button, "#9C27B0")  # Purple
        self.style_button(self.content_font_button, "#4CAF50")  # Green
        self.style_button(self.content_color_button, "#9C27B0")  # Purple

        button_grid.addWidget(self.title_font_button, 0, 0)
        button_grid.addWidget(self.title_color_button, 0, 1)
        button_grid.addWidget(self.content_font_button, 1, 0)
        button_grid.addWidget(self.content_color_button, 1, 1)

        # Add the grid layout to the main layout
        self.layout.addLayout(button_grid)

        self.buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Close
        )
        self.buttons.rejected.connect(self.reject)
        self.layout.addWidget(self.buttons)

        self.setMinimumWidth(300)
        self.setMinimumHeight(110)

    def style_button(self, button, color):
        button.setStyleSheet(f"""
            QPushButton {{
                background-color: {color};
                color: white;
                border: none;
                border-radius: 4px;
                padding: 6px 12px;
                font-size: 12px;
                font-weight: bold;
            }}
            QPushButton:hover {{
                background-color: {self.lighten_color(color)};
            }}
            QPushButton:pressed {{
                background-color: {self.darken_color(color)};
            }}
        """)

    def change_title_color(self):
        try:
            color = QColorDialog.getColor(initial=self.font_settings['title']['color'])
            if color.isValid():
                self.font_settings['title']['color'] = color
                self.settings_changed.emit()
        except Exception as e:
            logging.error(f"Error changing title color: {str(e)}")

    def change_content_color(self):
        try:
            color = QColorDialog.getColor(initial=self.font_settings['content']['color'])
            if color.isValid():
                self.font_settings['content']['color'] = color
                self.settings_changed.emit()
        except Exception as e:
            logging.error(f"Error changing content color: {str(e)}")

    def change_title_font(self):
        try:
            font, ok = QFontDialog.getFont(self.font_settings['title']['font'])
            if ok:
                self.font_settings['title']['font'] = font
                self.settings_changed.emit()
        except Exception as e:
            logging.error(f"Error changing title font: {str(e)}")

    def change_content_font(self):
        try:
            font, ok = QFontDialog.getFont(self.font_settings['content']['font'])
            if ok:
                self.font_settings['content']['font'] = font
                self.settings_changed.emit()
        except Exception as e:
            logging.error(f"Error changing content font: {str(e)}")

    @staticmethod
    def lighten_color(color, factor=0.1):
        color = QColor(color)
        h, s, l, _ = color.getHsl()
        return QColor.fromHsl(h, s, min(int(l * (1 + factor)), 255), color.alpha()).name()

    @staticmethod
    def darken_color(color, factor=0.1):
        color = QColor(color)
        h, s, l, _ = color.getHsl()
        return QColor.fromHsl(h, s, max(int(l * (1 - factor)), 0), color.alpha()).name()

class NoteDatabase(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("NoteDatabase")
        self.setWindowIcon(QIcon(str(resource_path("myicon.ico"))))
        self.setGeometry(100, 100, 1250, 750)
        self.center_window()

        self.notes = {}
        self.default_font = QFont("Cambria", 11)
        self.font_settings = {
            'title': {'font': QFont(self.default_font), 'color': QColor("#FFFFFF")},
            'content': {'font': QFont(self.default_font), 'color': QColor("#E0E0E0")}
        }
        self.load_data()

        self.init_ui()
        self.apply_dark_theme()

        self.timer = QTimer(self)
        self.timer.timeout.connect(self.update_system_info)
        self.timer.start(1000)

    def init_ui(self):
        main_widget = QWidget()
        main_layout = QVBoxLayout()

        self.search_bar = QLineEdit()
        self.search_bar.setPlaceholderText("Search notes...")
        self.search_bar.textChanged.connect(self.filter_notes)
        main_layout.addWidget(self.search_bar)

        content_layout = QHBoxLayout()

        self.note_list = QListWidget()
        self.note_list.itemClicked.connect(self.display_note)
        self.note_list.setDragDropMode(QListWidget.DragDropMode.InternalMove)
        content_layout.addWidget(self.note_list, 1)

        self.note_display = QTextEdit()
        self.note_display.setReadOnly(True)
        content_layout.addWidget(self.note_display, 2)

        main_layout.addLayout(content_layout)

        button_grid = QGridLayout()
        buttons = [
            ("Add Note", self.add_note, "#4CAF50"),
            ("Edit Note", self.edit_note, "#2196F3"),
            ("Delete Note", self.delete_note, "#F44336"),
            ("Import Note", self.import_note, "#FF9800"),
            ("Export Note", self.export_note, "#9C27B0"),
            ("MS Outlook", self.open_outlook, "#4CAF50"),
            ("MS Excel", self.open_excel, "#2196F3"),
            ("MS Word", self.open_word, "#F44336"),
            ("MS PowerPoint", self.open_powerpoint, "#FF9800"),
            ("Notepad++", self.open_notepadpp, "#9C27B0"),
        ]

        for i, (text, func, color) in enumerate(buttons):
            button = QPushButton(text)
            button.clicked.connect(func)
            self.style_button(button, color)
            button_grid.addWidget(button, i // 5, i % 5)

        settings_button = QPushButton("Settings")
        settings_button.clicked.connect(self.open_settings)
        self.style_button(settings_button, "#607D8B")
        button_grid.addWidget(settings_button, 2, 0, 1, 5)

        main_layout.addLayout(button_grid)

        footer_layout = QHBoxLayout()
        
        self.system_info_label = QLabel()
        self.system_info_label.setStyleSheet("color: #BBBBBB; font-size: 12px;")
        footer_layout.addWidget(self.system_info_label, 1, Qt.AlignmentFlag.AlignLeft)
        
        footer_message = QLabel("Written in Python by Fadzli Abdullah")
        footer_message.setAlignment(Qt.AlignmentFlag.AlignCenter)
        footer_message.setStyleSheet("color: #BBBBBB; font-size: 12px;")
        footer_layout.addWidget(footer_message, 1, Qt.AlignmentFlag.AlignCenter)
        
        self.date_time_label = QLabel()
        self.date_time_label.setAlignment(Qt.AlignmentFlag.AlignRight)
        self.date_time_label.setStyleSheet("color: #BBBBBB; font-size: 12px;")
        footer_layout.addWidget(self.date_time_label, 1, Qt.AlignmentFlag.AlignRight)
        
        main_layout.addSpacing(10)
        main_layout.addLayout(footer_layout)

        main_widget.setLayout(main_layout)
        self.setCentralWidget(main_widget)

        self.update_note_list()
        self.update_system_info()

    def open_settings(self):
        try:
            dialog = SettingsDialog(self, self.font_settings)
            dialog.settings_changed.connect(self.update_font_settings)
            dialog.exec()
            self.save_data()
        except Exception as e:
            logging.error(f"Error in open_settings: {str(e)}")
            logging.error(traceback.format_exc())
            QMessageBox.critical(self, "Error", f"An error occurred while opening settings: {str(e)}")

    def update_font_settings(self):
        self.update_note_list()
        current_item = self.note_list.currentItem()
        if current_item:
            self.display_note(current_item)

    def get_office_path(self, app_name):
        if winreg is None:
            return None

        try:
            key_path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{}.exe".format(app_name)
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path, 0, winreg.KEY_READ)
            value, _ = winreg.QueryValueEx(key, "")
            return value
        except OSError as e:
            logging.error(f"Error accessing registry for {app_name}: {str(e)}")
            return None

    def launch_application(self, app_name, fallback_cmd):
        try:
            path = self.get_office_path(app_name)
            if path and os.path.exists(path):
                subprocess.Popen([path])
            else:
                subprocess.Popen(fallback_cmd)
        except Exception as e:
            logging.error(f"Error launching {app_name}: {str(e)}")
            QMessageBox.warning(self, "Application Error", f"Unable to launch {app_name}. Please check if it's installed correctly.")

    def open_outlook(self):
        self.launch_application("OUTLOOK", ["outlook"])

    def open_excel(self):
        self.launch_application("EXCEL", ["excel"])

    def open_word(self):
        self.launch_application("WINWORD", ["winword"])

    def open_powerpoint(self):
        self.launch_application("POWERPNT", ["powerpnt"])

    def open_notepadpp(self):
        try:
            common_paths = [
                r"C:\Program Files\Notepad++\notepad++.exe",
                r"C:\Program Files (x86)\Notepad++\notepad++.exe",
            ]
            
            for path in common_paths:
                if os.path.exists(path):
                    subprocess.Popen([path])
                    return
            
            subprocess.Popen(["notepad++"])
        except Exception as e:
            logging.error(f"Error launching Notepad++: {str(e)}")
            QMessageBox.warning(self, "Application Error", "Unable to launch Notepad++. Please check if it's installed correctly.")

    def update_system_info(self):
        cpu_percent = psutil.cpu_percent()
        ram_percent = psutil.virtual_memory().percent
        self.system_info_label.setText(f"CPU: {cpu_percent:.1f}% | RAM: {ram_percent:.1f}%")
        
        current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.date_time_label.setText(current_time)

    def apply_dark_theme(self):
        self.setStyleSheet("""
            QMainWindow, QWidget {
                background-color: #1E1E1E;
                color: #FFFFFF;
            }
            QLineEdit {
                background-color: #2E2E2E;
                border: 1px solid #3E3E3E;
                border-radius: 4px;
                padding: 5px 10px;
                color: #FFFFFF;
            }
            QListWidget {
                background-color: #2E2E2E;
                border: 1px solid #3E3E3E;
                border-radius: 4px;
                padding: 5px;
                color: #FFFFFF;
            }
            QListWidget::item {
                padding: 5px;
                border-bottom: 1px solid #3E3E3E;
            }
            QListWidget::item:selected {
                background-color: #4E4E4E;
            }
            QTextEdit {
                background-color: #2E2E2E;
                border: 1px solid #3E3E3E;
                border-radius: 4px;
                padding: 10px;
                color: #FFFFFF;
            }
            
            /* Updated CSS for Edit Note right-click menu */
            QMenu {
                background-color: #2E2E2E;
                color: #FFFFFF;
                border: 1px solid #3E3E3E;
            }
            QMenu::item {
                background-color: transparent;
                padding: 5px 20px;
                font-size: 14px;
            }
            QMenu::item:selected, QMenu::item:hover {
                background-color: #4E4E4E;
                color: #E0E0E0;
            }
        """)

        font_file = resource_path("ANDALEMO.TTF")
        app_font = QFont("Andale Mono" if font_file.exists() else "Consolas", 12)
        QApplication.setFont(app_font)

    def style_button(self, button, color):
        button.setStyleSheet(f"""
            QPushButton {{
                background-color: {color};
                color: white;
                border: none;
                border-radius: 4px;
                padding: 6px 12px;
                font-size: 12px;
                font-weight: bold;
            }}
            QPushButton:hover {{
                background-color: {self.lighten_color(color)};
            }}
            QPushButton:pressed {{
                background-color: {self.darken_color(color)};
            }}
        """)
        shadow = QGraphicsDropShadowEffect()
        shadow.setBlurRadius(5)
        shadow.setColor(QColor(0, 0, 0, 80))
        shadow.setOffset(0, 2)
        button.setGraphicsEffect(shadow)

    @staticmethod
    def lighten_color(color, factor=0.1):
        color = QColor(color)
        h, s, l, _ = color.getHsl()
        return QColor.fromHsl(h, s, min(int(l * (1 + factor)), 255), color.alpha()).name()

    @staticmethod
    def darken_color(color, factor=0.1):
        color = QColor(color)
        h, s, l, _ = color.getHsl()
        return QColor.fromHsl(h, s, max(int(l * (1 - factor)), 0), color.alpha()).name()

    def center_window(self):
        qr = self.frameGeometry()
        cp = self.screen().availableGeometry().center()
        qr.moveCenter(cp)
        self.move(qr.topLeft())

    def load_data(self):
        if DATA_FILE.exists():
            with DATA_FILE.open("r", encoding="utf-8") as f:
                data = json.load(f)
                self.notes = data.get('notes', {})
                
                # Load color settings
                color_settings = data.get('color_settings', {})
                if color_settings:
                    self.font_settings['title']['color'] = QColor(color_settings.get('title', "#FFFFFF"))
                    self.font_settings['content']['color'] = QColor(color_settings.get('content', "#E0E0E0"))
                
                # Load font settings
                font_settings = data.get('font_settings', {})
                if font_settings:
                    title_font = font_settings.get('title', {})
                    content_font = font_settings.get('content', {})
                    
                    self.font_settings['title']['font'] = QFont(
                        title_font.get('family', "Cambria"),
                        title_font.get('size', 11),
                        title_font.get('weight', QFont.Weight.Normal),
                        title_font.get('italic', False)
                    )
                    
                    self.font_settings['content']['font'] = QFont(
                        content_font.get('family', "Cambria"),
                        content_font.get('size', 11),
                        content_font.get('weight', QFont.Weight.Normal),
                        content_font.get('italic', False)
                    )

    def save_data(self):
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        data = {
            'notes': self.notes,
            'color_settings': {
                'title': self.font_settings['title']['color'].name(),
                'content': self.font_settings['content']['color'].name()
            },
            'font_settings': {
                'title': {
                    'family': self.font_settings['title']['font'].family(),
                    'size': self.font_settings['title']['font'].pointSize(),
                    'weight': self.font_settings['title']['font'].weight(),
                    'italic': self.font_settings['title']['font'].italic()
                },
                'content': {
                    'family': self.font_settings['content']['font'].family(),
                    'size': self.font_settings['content']['font'].pointSize(),
                    'weight': self.font_settings['content']['font'].weight(),
                    'italic': self.font_settings['content']['font'].italic()
                }
            }
        }
        with DATA_FILE.open("w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)

    def update_note_list(self):
        self.note_list.clear()
        for title in self.notes.keys():
            item = QListWidgetItem(title)
            item.setFont(self.font_settings['title']['font'])
            item.setForeground(self.font_settings['title']['color'])
            self.note_list.addItem(item)

    def filter_notes(self):
        search_text = self.search_bar.text().lower()
        for i in range(self.note_list.count()):
            item = self.note_list.item(i)
            item.setHidden(search_text not in item.text().lower())

    def display_note(self, item):
        content = self.notes[item.text()]
        self.note_display.clear()
        self.note_display.setFont(self.font_settings['content']['font'])
        self.note_display.setTextColor(self.font_settings['content']['color'])
        self.note_display.setText(content)

    def add_note(self):
        dialog = AddNoteDialog(self, self.font_settings)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            title, content = dialog.get_input()
            if title and content:
                self.notes[title] = content
                self.save_data()
                self.update_note_list()

    def edit_note(self):
        current_item = self.note_list.currentItem()
        if current_item:
            title = current_item.text()
            dialog = AddNoteDialog(self, self.font_settings)
            dialog.setWindowTitle("Edit Note")
            dialog.title_input.setText(title)
            dialog.content_input.setPlainText(self.notes[title])
            if dialog.exec() == QDialog.DialogCode.Accepted:
                new_title, new_content = dialog.get_input()
                if new_title and new_content:
                    if new_title != title:
                        del self.notes[title]
                    self.notes[new_title] = new_content
                    self.save_data()
                    self.update_note_list()
                    self.display_note(self.note_list.findItems(new_title, Qt.MatchFlag.MatchExactly)[0])

    def delete_note(self):
        current_item = self.note_list.currentItem()
        if current_item:
            reply = QMessageBox.question(self, "Delete Note", 
                                         f"Are you sure you want to delete '{current_item.text()}'?",
                                         QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                del self.notes[current_item.text()]
                self.save_data()
                self.update_note_list()
                self.note_display.clear()

    def import_note(self):
        file_name, _ = QFileDialog.getOpenFileName(self, "Import Notes", "", "Excel Files (*.xlsx)")
        if file_name:
            try:
                wb = openpyxl.load_workbook(file_name)
                ws = wb.active
                imported_count = 0
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if len(row) >= 2 and row[0] and row[1]:
                        title, content = row[0], row[1]
                        self.notes[title] = content
                        imported_count += 1
                
                if imported_count > 0:
                    self.save_data()
                    self.update_note_list()
                    QMessageBox.information(self, "Import Successful", f"{imported_count} note(s) have been imported successfully.")
                else:
                    QMessageBox.warning(self, "Import Failed", "No valid notes found in the selected file.")
            except Exception as e:
                QMessageBox.critical(self, "Import Error", f"An error occurred while importing notes: {str(e)}")

    def export_note(self):
        if not self.notes:
            QMessageBox.warning(self, "Export Failed", "There are no notes to export.")
            return

        file_name, _ = QFileDialog.getSaveFileName(self, "Export Notes", "notes.xlsx", "Excel Files (*.xlsx)")
        if file_name:
            try:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.append(["Title", "Content"])  # Header row
                for title, content in self.notes.items():
                    ws.append([title, content])
                wb.save(file_name)
                QMessageBox.information(self, "Export Successful", f"All notes have been exported successfully to {file_name}.")
            except Exception as e:
                QMessageBox.critical(self, "Export Error", f"An error occurred while exporting notes: {str(e)}")

if __name__ == "__main__":
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, filename=LOG_FILE, filemode='w',
                        format='%(asctime)s - %(levelname)s - %(message)s')
    app = QApplication(sys.argv)
    window = NoteDatabase()
    window.show()
    sys.exit(app.exec())
