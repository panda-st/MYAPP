import sys
import os
import bcrypt
import pandas as pd
import numpy as np
from datetime import datetime
import json
import smtplib
import logging
import shutil
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import openpyxl
from openpyxl.utils import get_column_letter
from PySide6.QtWidgets import (QMessageBox, QWidget)
from PySide6.QtCore import Qt
import matplotlib 
matplotlib.use('QtAgg')
import matplotlib.pyplot as plt
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
import seaborn as sns
from PySide6.QtWidgets import QCompleter
from datetime import datetime, timedelta
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
                               QLabel, QLineEdit, QPushButton, QTableWidget, QTableWidgetItem,
                               QComboBox, QDateEdit, QMessageBox, QStackedWidget, QFrame,
                               QHeaderView, QScrollArea, QGroupBox, QTextEdit, QTreeWidget,
                               QTreeWidgetItem, QSplitter, QTabWidget, QCalendarWidget,
                               QDialog, QDialogButtonBox, QFormLayout, QSpinBox, QCheckBox,
                               QFileDialog, QToolBar, QStatusBar, QToolButton, QMenu,
                               QInputDialog, QProgressBar, QSizePolicy, QGridLayout, QListView,
                               QAbstractItemView, QStyledItemDelegate)
from PySide6.QtCore import (Qt, QDate, QSize, QTimer, Signal, QSettings, QRect, QPoint, QDateTime )
from PySide6.QtGui import (QIcon, QPixmap, QFont, QPalette, QColor, QAction, QPainter, QBrush, 
                         QLinearGradient, QDesktopServices, QGuiApplication, QClipboard, 
                         QStandardItemModel, QStandardItem, QDoubleValidator, QIntValidator)

DATA_DIR = "datawtl"
os.makedirs(DATA_DIR, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(os.path.join(DATA_DIR, "app.log")),
        logging.StreamHandler()
    ]
)

PRODUCTS_CODIFIED = os.path.join(DATA_DIR, "products_codified.xlsx")
PRODUCTS_NONCODIFIED = os.path.join(DATA_DIR, "products_noncodified.xlsx")
PRODUCTS_ALL = os.path.join(DATA_DIR, "products_all.xlsx")
USERS_FILE = os.path.join(DATA_DIR, "users_roles.xlsx")
LOGS_FILE = os.path.join(DATA_DIR, "logs_movements.xlsx")
SETTINGS_FILE = os.path.join(DATA_DIR, "app_settings.json")
BACKUP_DIR = os.path.join(DATA_DIR, "backups")
os.makedirs(BACKUP_DIR, exist_ok=True)

PRIMARY_COLOR = "#20B2AA"
SECONDARY_COLOR = "#FFFFFF"
ACCENT_COLOR = "#000000"
LIGHT_GRAY = "#F5F5F5"
DARK_GRAY = "#333333"
BORDER_COLOR = "#DDDDDD"
SUCCESS_COLOR = "#4CAF50"
WARNING_COLOR = "#FF9800"
ERROR_COLOR = "#F44336"

WBS_HIERARCHY = {
    "15": {"name": "HSE", "children": {"15.11": {"name": "HSE", "children": {"15.11.01": {"name": "HSE"}}}}},
    "55": {"name": "sous-traitance", "children": {
        "55.11": {"name": "sous-traitance civil", "children": {"55.11.01": {"name": "sous-traitance civil"}}},
        "55.12": {"name": "présentation maintenance", "children": {"55.12.01": {"name": "présentation maintenance"}}},
        "55.16": {"name": "autre", "children": {"55.16.01": {"name": "frais divers"}}},
        "55.17": {"name": "autre", "children": {
            "55.17.01": {"name": "sécurité (gardiens)"},
            "55.17.02": {"name": "jardinage"},
            "55.17.03": {"name": "élimination des déchets/boues"},
            "55.17.06": {"name": "sous-traitance divers"}
        }}
    }},
    "60": {"name": "opération", "children": {
        "60.11": {"name": "consommables", "children": {"60.11.01": {"name": "consommables"}}},
        "60.12": {"name": "utilitaires", "children": {
            "60.12.01": {"name": "carburant"},
            "60.12.02": {"name": "huile et graisse"},
            "60.12.03": {"name": "gaz"},
            "60.12.04": {"name": "électricité"},
            "60.12.05": {"name": "eau"}
        }},
        "60.13": {"name": "des pièces de rechange", "children": {
            "60.13.01": {"name": "mécanique et électromécanique"},
            "60.13.02": {"name": "vannes et composants"},
            "60.13.03": {"name": "instrumentation"},
            "60.13.04": {"name": "électrique"},
            "60.13.05": {"name": "automatisation et informatique"},
            "60.13.06": {"name": "cogénérateur"}
        }},
        "60.15": {"name": "produits chimiques", "children": {
            "60.15.01": {"name": "général/autre"},
            "60.15.07": {"name": "polymère"},
            "60.15.08": {"name": "chaux vive"},
            "60.15.09": {"name": "acide sulfurique"},
            "60.15.12": {"name": "caustique"},
            "60.15.13": {"name": "eau de javel"},
            "60.15.14": {"name": "FeCl3"}
        }},
        "60.16": {"name": "laboratoire", "children": {
            "60.16.01": {"name": "équipement laboratoire"},
            "60.16.02": {"name": "kit de test de laboratoire"},
            "60.16.04": {"name": "produits chimiques de laboratoire"}
        }}
    }},
    "65": {"name": "services", "children": {
        "65.14": {"name": "laboratoire", "children": {"65.14": {"name": "laboratoire externes"}}},
        "65.15": {"name": "independents", "children": {
            "65.15.01": {"name": "personnel intérimaire"},
            "65.15.02": {"name": "personnel indépendant"}
        }}
    }},
    "70": {"name": "variable", "children": {
        "70.11": {"name": "divers", "children": {
            "70.11.01": {"name": "assurances"},
            "70.11.03": {"name": "communication (téléphone, mobile, donnés..)"},
            "70.11.04": {"name": "fournitures de bureau (entretien, documents..)"},
            "70.11.06": {"name": "flotte locale : location, entretien, carburant..."}
        }},
        "70.12": {"name": "frais de déplacement", "children": {"70.12.01": {"name": "frais de déplacement"}}},
        "70.13": {"name": "coûts financiers et juridiques", "children": {"70.13": {"name": "coûts financiers et juridiques"}}},
        "70.14": {"name": "obligation contractuelle (O&M)", "children": {"70.14": {"name": "obligation contractuelle (O&M)"}}}
    }},
    "75": {"name": "Ressources internes", "children": {
        "75.99": {"name": "salaire de projet", "children": {"75.99": {"name": "salaire de projet"}}}
    }}
}

LOCATIONS = ["AE2", "B15", "B8", "E1", "E4", "F2", "F3", "G1"]
SUPPLIER_REFS = [
    "830588", "01348893", "131872444", "1322626", "286386", "2901-0298-01", "2901-1095-00",
    "2901-1872-00", "2901350000", "2901-3504-00", "2904500012", "2904500014", "42088711",
    "42285824", "47113120", "51S265-0011-001", "5598030", "6018910", "6018953", "6018954",
    "6571701", "6571703", "6656801", "7ML180301ML", "803288", "803291", "8162300", "825965",
    "826212", "9010633", "9021/150", "BQ7EGG+OR/ID2K/2K8/3K", "LCW054", "MAP006092",
    "MAP006046", "MAP006094", "MAP006058", "MAP006097", "MAP006660", "MAP4006015",
    "MAP4006016", "MAP4006017", "MAP4006018", "MAP4006019", "MAP4006020", "Vides"
]
WTL_CODES = [
    "B-EP-CM-KIT-2901-0298-01", "B-EP-CM-KIT-2901-1095-00", "B-EP-CM-KIT-2901-1872-00",
    "B-EP-CM-KIT-2901350000", "B-EP-CM-KIT-2901-3504-00", "B-EP-CM-KIT-2904500012",
    "B-EP-CM-KIT-2904500014", "B-EP-CM-KIT-RING-P6-R100-UBG-SN-570110", "B-EP-DR-KIT-ACCESSORY",
    "B-EP-GE-COGEN-KIT-BTE-COV-P7A", "B-EP-MX-KIT-286386", "B-EP-MX-KIT-6656801",
    "B-EP-MX-KIT-803288", "B-EP-MX-KIT-8162300", "B-EP-MX-RING-825965", "B-EP-PM-CEDM-KIT-42285824",
    "B-EP-PM-CEDM-KIT-47113120", "B-EP-PM-CEDM-KIT-KL01AGD", "B-EP-PM-CEDM-KIT-Map006046",
    "B-EP-PM-CEDM-KIT-MAP006094", "B-EP-PM-CEDM-KIT-MAP006097", "B-EP-PM-CEDM-KIT-MAP4006015",
    "B-EP-PM-CEDM-KIT-MAP4006016", "B-EP-PM-CEDM-KIT-MAP4006017", "B-EP-PM-CEDM-KIT-MAP4006018",
    "B-EP-PM-CEDM-KIT-MAP4006019", "B-EP-PM-CEDM-KIT-MAP4006020", "B-EP-PM-CEDM-SEAL-01322626",
    "B-EP-PM-CESU-KIT-01348893", "B-EP-PM-CESU-KIT-5598030", "B-EP-PM-CESU-KIT-6018910",
    "B-EP-PM-CESU-KIT-6018953", "B-EP-PM-CESU-KIT-6018954", "B-EP-PM-CESU-KIT-6571701",
    "B-EP-PM-CESU-KIT-803291", "B-EP-PM-CESU-KIT-830588", "B-EP-PM-CESU-KIT-MAP006660",
    "B-EP-PM-CESU-RING-826212", "B-EP-PM-CESU-SEAL-5598030", "B-EP-SN-FLAM-ECARD-ID2K/2K8/3K",
    "B-EP-SN-02-CAP-9021150", "B-EP-SP-BELP-KIT-131872444", "B-EP-SP-RABR-KIT-51-S265-0011-001",
    "B-EP-TR-CONN-7ML180301ML", "B-EP-VG-VRK-BFV-KIT-42088711", "B-OP-LABO-TK-SO3-REAG-LCW054",
    "B-OP-MCONS-FSUR-O-9010633"
]
INTERNAL_CODES = [
    "COG-0597", "1-0239", "1-0245", "1-0249", "LA-926", "M-0312", "M-0314", "M-0315", "M-0338",
    "M-0349", "M-0351", "M-0352", "M-0353", "M-0382", "M-0383", "M-0384", "M-0408", "M-0410",
    "M-0411", "M-0412", "M-0413", "M-0420", "M-0482", "M-0515", "M-0516", "M-0541", "M-0602",
    "M-0611", "M-0636", "M-0637", "M-0638", "M-0639", "M-0643", "M-0667", "M-0668", "M-0669",
    "M-0670", "M-0748", "M-0784", "M-0785", "M-0786", "M-0787", "M-0788", "M-0789", "M-0790",
    "M-0792", "M-0813"
]


def handle_errors(func):
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except Exception as e:
            logging.exception(f"Error in {func.__name__}")
            if args and isinstance(args[0], QWidget):
                try:
                    QMessageBox.critical(args[0], "Erreur", f"Une erreur s'est produite: {str(e)}")
                except Exception:
                    pass
            return None
    return wrapper


class DataStorage:
    @staticmethod
    @handle_errors
    def load_excel(file_path, sheet_name=0):
        if os.path.exists(file_path):
            try:
                return pd.read_excel(file_path, sheet_name=sheet_name, engine='openpyxl')
            except Exception:
                logging.exception("Failed to read Excel file")
                return pd.DataFrame()
        return pd.DataFrame()

    @staticmethod
    @handle_errors
    def save_excel(df, file_path, sheet_name="Sheet1"):
        try:
            if os.path.exists(file_path):
                with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
            else:
                df.to_excel(file_path, sheet_name=sheet_name, index=False, engine='openpyxl')
            return True
        except Exception:
            logging.exception("Failed to save Excel file")
            return False

    @staticmethod
    @handle_errors
    def load_users():
        df = DataStorage.load_excel(USERS_FILE)
        if df is None or df.empty:
            pw = bcrypt.hashpw(b"admin123", bcrypt.gensalt()).decode()
            default_users = pd.DataFrame([{
                "email": "admin@waterleau.com",
                "password": pw,
                "role": "manager",
                "full_name": "Administrator",
                "phone": "",
                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }])
            DataStorage.save_excel(default_users, USERS_FILE)
            return default_users
        return df

    @staticmethod
    @handle_errors
    def save_users(df):
        return DataStorage.save_excel(df, USERS_FILE)

    @staticmethod
    @handle_errors
    def load_products(codified=True):
        file_path = PRODUCTS_CODIFIED if codified else PRODUCTS_NONCODIFIED
        return DataStorage.load_excel(file_path)

    @staticmethod
    @handle_errors
    def save_products(df, codified=True):
        file_path = PRODUCTS_CODIFIED if codified else PRODUCTS_NONCODIFIED
        return DataStorage.save_excel(df, file_path)

    @staticmethod
    @handle_errors
    def load_logs():
        return DataStorage.load_excel(LOGS_FILE)

    @staticmethod
    @handle_errors
    def save_logs(df):
        return DataStorage.save_excel(df, LOGS_FILE)

    @staticmethod
    @handle_errors
    def add_log_entry(user_email, action, details):
        logs_df = DataStorage.load_logs()
        if logs_df is None or logs_df.empty:
            logs_df = pd.DataFrame(columns=["timestamp", "user_email", "action", "details"])
        new_log = pd.DataFrame([{
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "user_email": user_email,
            "action": action,
            "details": details
        }])
        logs_df = pd.concat([logs_df, new_log], ignore_index=True)
        DataStorage.save_logs(logs_df)

    @staticmethod
    @handle_errors
    def create_backup():
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(BACKUP_DIR, f"backup_{timestamp}")
        os.makedirs(backup_path, exist_ok=True)
        files_to_backup = [PRODUCTS_CODIFIED, PRODUCTS_NONCODIFIED, USERS_FILE, LOGS_FILE, SETTINGS_FILE]
        for file_path in files_to_backup:
            if os.path.exists(file_path):
                try:
                    shutil.copy2(file_path, backup_path)
                except Exception:
                    logging.exception(f"Failed to backup {file_path}")
        return backup_path

class SettingsManager:
    def __init__(self):
        self.settings = self.load_settings()

    @handle_errors
    def load_settings(self):
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception:
                logging.exception("Failed to load settings, using defaults")
                return self.default_settings()
        return self.default_settings()

    def default_settings(self):
        return {
            "email_notifications": True,
            "sms_notifications": False,
            "low_stock_threshold": 10,
            "smtp_server": "smtp.gmail.com",
            "smtp_port": 587,
            "email_sender": "",
            "email_password": "",
            "sms_gateway": "",
            "sms_api_key": "",
            "currency_rate": 10.5,
            "language": "fr",
            "theme": "light",
            "auto_backup": True,
            "backup_interval_hours": 24,
            "last_backup": None
        }

    @handle_errors
    def save_settings(self):
        try:
            with open(SETTINGS_FILE, 'w', encoding='utf-8') as f:
                json.dump(self.settings, f, indent=4, ensure_ascii=False)
            return True
        except Exception:
            logging.exception("Failed to save settings")
            return False

    def get(self, key, default=None):
        return self.settings.get(key, default)

    @handle_errors
    def set(self, key, value):
        self.settings[key] = value
        return self.save_settings()

class NotificationManager:
    def __init__(self, settings_manager: SettingsManager):
        self.settings = settings_manager

    @handle_errors
    def send_email(self, recipient, subject, message):
        if not self.settings.get("email_notifications", False):
            return False
        sender = self.settings.get("email_sender", "")
        password = self.settings.get("email_password", "")
        if not sender or not password:
            logging.warning("Email sender or password not configured")
            return False
        try:
            msg = MIMEMultipart()
            msg['From'] = sender
            msg['To'] = recipient
            msg['Subject'] = subject
            msg.attach(MIMEText(message, 'plain'))
            server = smtplib.SMTP(self.settings.get("smtp_server", "smtp.gmail.com"), self.settings.get("smtp_port", 587))
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(sender, password)
            server.sendmail(sender, [recipient], msg.as_string())
            server.quit()
            return True
        except Exception:
            logging.exception("Email sending error")
            return False

    @handle_errors
    def send_sms(self, phone_number, message):
        if not self.settings.get("sms_notifications", False):
            return False
        logging.info(f"SMS to {phone_number}: {message}")
        return True

    @handle_errors
    def send_low_stock_alert(self, product_name, current_stock, threshold):
        users_df = DataStorage.load_users()
        if users_df is None or users_df.empty:
            return
        managers = users_df[users_df.get('role') == 'manager']
        subject = f"Alerte Stock Faible: {product_name}"
        message = f"Le produit {product_name} a un stock de {current_stock}, en dessous du seuil de {threshold}."
        for _, manager in managers.iterrows():
            self.send_email(manager.get('email', ''), subject, message)
            phone = manager.get('phone', '')
            if phone:
                self.send_sms(phone, message)

    @handle_errors
    def send_password_reset_code(self, email, code):
        subject = "Réinitialisation de mot de passe"
        message = f"Votre code de réinitialisation est: {code}\nCe code est valable pendant 15 minutes."
        return self.send_email(email, subject, message)

class HierarchicalComboBox(QComboBox):
    def __init__(self, items_dict, parent=None):
        super().__init__(parent)
        self.items_dict = items_dict
        self.setEditable(True)
        self.completer = QCompleter(self)
        self.completer.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
        self.completer.setModel(self.model())
        self.setCompleter(self.completer)
        
        self.lineEdit().setPlaceholderText("Rechercher...")
        self.populate_tree()
        
    def populate_tree(self):
        self.clear()
        self.addItem("")
        
        def add_items(parent, items, level=0):
            for key, value in items.items():
                item_text = f"{key} - {value['name']}" if 'name' in value else key
                if 'children' in value and value['children']:
                    parent.addItem("  " * level + item_text)
                    add_items(parent, value['children'], level + 1)
                else:
                    parent.addItem("  " * level + item_text)
        
        add_items(self, self.items_dict)


class ModernTableWidget(QTableWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAlternatingRowColors(True)
        self.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.horizontalHeader().setStretchLastSection(True)
        self.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.verticalHeader().setVisible(False)
        self.setStyleSheet(f"""
            QTableWidget {{
                gridline-color: {BORDER_COLOR};
                background-color: {SECONDARY_COLOR};
                alternate-background-color: {LIGHT_GRAY};
                border: 1px solid {BORDER_COLOR};
                border-radius: 4px;
            }}
            QTableWidget::item {{
                padding: 6px;
                border-bottom: 1px solid {BORDER_COLOR};
            }}
            QTableWidget::item:selected {{
                background-color: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
            }}
            QHeaderView::section {{
                background-color: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
                font-weight: bold;
                padding: 8px;
                border: none;
                border-right: 1px solid #1a9c94;
            }}
            QHeaderView::section:last {{
                border-right: none;
            }}
        """)
    
    @handle_errors
    def populate(self, df):
        self.setRowCount(0)
        if df.empty:
            self.setColumnCount(0)
            return
        
        self.setColumnCount(len(df.columns))
        self.setHorizontalHeaderLabels(df.columns)
        
        self.setRowCount(len(df))
        for row_idx, row in df.iterrows():
            for col_idx, value in enumerate(row):
                item = QTableWidgetItem(str(value) if pd.notna(value) else "")
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.setItem(row_idx, col_idx, item)
        
        self.resizeColumnsToContents()

class CalendarWidget(QCalendarWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setStyleSheet(f"""
            QCalendarWidget {{
                background-color: {SECONDARY_COLOR};
                border: 1px solid {BORDER_COLOR};
                border-radius: 4px;
            }}
            QCalendarWidget QToolButton {{
                background-color: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
                font-weight: bold;
                border-radius: 4px;
                min-width: 80px;
            }}
            QCalendarWidget QMenu {{
                background-color: {SECONDARY_COLOR};
                border: 1px solid {BORDER_COLOR};
            }}
            QCalendarWidget QSpinBox {{
                background-color: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
                font-weight: bold;
                border-radius: 4px;
                padding: 2px;
            }}
            QCalendarWidget QAbstractItemView:enabled {{
                color: {DARK_GRAY};
                selection-background-color: {PRIMARY_COLOR};
                selection-color: {SECONDARY_COLOR};
            }}
        """)

class PasswordResetDialog(QDialog):
    def __init__(self, email, notification_manager, parent=None):
        super().__init__(parent)
        self.email = email
        self.notification_manager = notification_manager
        self.reset_code = str(np.random.randint(100000, 999999))
        self.code_expiry = datetime.now() + timedelta(minutes=15)
        
        self.setWindowTitle("Réinitialisation du mot de passe")
        self.setModal(True)
        self.resize(400, 300)
        
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        
        title = QLabel("Réinitialisation du mot de passe")
        title.setStyleSheet(f"font-size: 18px; font-weight: bold; color: {DARK_GRAY}; margin-bottom: 20px;")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(title)
        
        info_label = QLabel(f"Un code de vérification a été envoyé à {self.email}")
        info_label.setWordWrap(True)
        layout.addWidget(info_label)
        
        self.code_input = QLineEdit()
        self.code_input.setPlaceholderText("Entrez le code de vérification")
        layout.addWidget(QLabel("Code de vérification:"))
        layout.addWidget(self.code_input)
        
        self.new_password_input = QLineEdit()
        self.new_password_input.setPlaceholderText("Nouveau mot de passe")
        self.new_password_input.setEchoMode(QLineEdit.EchoMode.Password)
        layout.addWidget(QLabel("Nouveau mot de passe:"))
        layout.addWidget(self.new_password_input)
        
        self.confirm_password_input = QLineEdit()
        self.confirm_password_input.setPlaceholderText("Confirmer le mot de passe")
        self.confirm_password_input.setEchoMode(QLineEdit.EchoMode.Password)
        layout.addWidget(QLabel("Confirmer le mot de passe:"))
        layout.addWidget(self.confirm_password_input)
        
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.verify_code_and_reset)
        button_box.rejected.connect(self.reject)
        
        layout.addWidget(button_box)
        
        self.notification_manager.send_password_reset_code(self.email, self.reset_code)
    
    @handle_errors
    def verify_code_and_reset(self):
        if datetime.now() > self.code_expiry:
            QMessageBox.warning(self, "Code expiré", "Le code de vérification a expiré. Veuillez recommencer.")
            self.reject()
            return
        
        if self.code_input.text() != self.reset_code:
            QMessageBox.warning(self, "Code incorrect", "Le code de vérification est incorrect.")
            return
        
        if self.new_password_input.text() != self.confirm_password_input.text():
            QMessageBox.warning(self, "Erreur", "Les mots de passe ne correspondent pas.")
            return
        
        if len(self.new_password_input.text()) < 6:
            QMessageBox.warning(self, "Erreur", "Le mot de passe doit contenir au moins 6 caractères.")
            return
        
        users_df = DataStorage.load_users()
        user_index = users_df[users_df['email'] == self.email].index
        
        if len(user_index) == 0:
            QMessageBox.warning(self, "Erreur", "Utilisateur non trouvé.")
            return
        
        try:
            hashed_password = bcrypt.hashpw(self.new_password_input.text().encode(), bcrypt.gensalt()).decode()
            users_df.at[user_index[0], 'password'] = hashed_password
            DataStorage.save_users(users_df)
            
            QMessageBox.information(self, "Succès", "Mot de passe réinitialisé avec succès.")
            self.accept()
        except Exception as e:
            QMessageBox.critical(self, "Erreur", f"Erreur lors de la réinitialisation: {str(e)}")

class LoginWindow(QWidget):
    login_success = Signal(str, str)
    
    def __init__(self):
        super().__init__()
        self.settings_manager = SettingsManager()
        self.notification_manager = NotificationManager(self.settings_manager)
        
        self.setWindowTitle("Waterleau Fès - Connexion")
        self.setGeometry(100, 100, 1000, 700)
        self.setup_ui()
        
    def setup_ui(self):
        main_layout = QVBoxLayout()
        main_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        main_layout.setSpacing(0)
        main_layout.setContentsMargins(0, 0, 0, 0)
        watermark = QLabel(self)
        watermark.setPixmap(self.create_watermark_logo())
        watermark.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignRight)
        watermark.setGeometry(self.width() - 60, 10, 40, 40)
        
        container = QFrame()
        container.setObjectName("loginContainer")
        container.setStyleSheet(f"""
            #loginContainer {{
                background-color: {SECONDARY_COLOR};
                border-radius: 0;
                border: none;
            }}
        """)
        
        layout = QHBoxLayout(container)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        
        left_panel = QFrame()
        left_panel.setObjectName("leftPanel")
        left_panel.setStyleSheet(f"""
            #leftPanel {{
                background-color: {PRIMARY_COLOR};
                border-radius: 0;
            }}
        """)
        left_panel.setFixedWidth(400)
        
        left_layout = QVBoxLayout(left_panel)
        left_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        left_layout.setSpacing(30)
        left_layout.setContentsMargins(40, 40, 40, 40)
        
        logo_label = QLabel("WATERLEAU")
        logo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo_label.setStyleSheet(f"""
            font-family: 'Arial', sans-serif;
            font-size: 32px;
            font-weight: bold;
            color: {SECONDARY_COLOR};
            background-color: transparent;
            padding: 20px 0;
        """)
        left_layout.addWidget(logo_label)
        
        title_label = QLabel("STATION D'ÉPURATION DES EAUX USÉES DE LA VILLE DE FÈS")
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_label.setStyleSheet(f"""
            font-size: 16px;
            font-weight: bold;
            color: {SECONDARY_COLOR};
            background-color: transparent;
            line-height: 1.5;
        """)
        title_label.setWordWrap(True)
        left_layout.addWidget(title_label)
        
        left_layout.addStretch()
        
        version_label = QLabel("Version 1.0.0 by stouri")
        version_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        version_label.setStyleSheet(f"""
            font-size: 12px;
            color: rgba(255, 255, 255, 0.7);
            background-color: transparent;
            margin-top: 20px;
        """)
        left_layout.addWidget(version_label)
        
        right_panel = QFrame()
        right_panel.setStyleSheet(f"""
            background-color: {SECONDARY_COLOR};
            border-radius: 0;
        """)
        
        right_layout = QVBoxLayout(right_panel)
        right_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        right_layout.setSpacing(30)
        right_layout.setContentsMargins(60, 60, 60, 60)
        
        login_label = QLabel("Connexion")
        login_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        login_label.setStyleSheet(f"""
            font-size: 28px;
            font-weight: bold;
            color: {DARK_GRAY};
            margin-bottom: 10px;
        """)
        right_layout.addWidget(login_label)
        
        form_container = QFrame()
        form_container.setStyleSheet("""
            background-color: transparent;
        """)
        
        form_layout = QVBoxLayout(form_container)
        form_layout.setSpacing(20)
        
        email_layout = QVBoxLayout()
        email_label = QLabel("Adresse email")
        email_label.setStyleSheet(f"font-weight: bold; color: {DARK_GRAY};")
        self.email_input = QLineEdit()
        self.email_input.setPlaceholderText("saisissez votre adresse email")
        self.email_input.setStyleSheet(f"""
            QLineEdit {{
                padding: 12px;
                border: 1px solid {BORDER_COLOR};
                border-radius: 4px;
                font-size: 14px;
                background-color: {SECONDARY_COLOR};
            }}
            QLineEdit:focus {{
                border: 2px solid {PRIMARY_COLOR};
            }}
        """)
        email_layout.addWidget(email_label)
        email_layout.addWidget(self.email_input)
        form_layout.addLayout(email_layout)
        
        password_layout = QVBoxLayout()
        password_label = QLabel("Mot de passe")
        password_label.setStyleSheet(f"font-weight: bold; color: {DARK_GRAY};")
        self.password_input = QLineEdit()
        self.password_input.setPlaceholderText("saisissez votre mot de passe")
        self.password_input.setEchoMode(QLineEdit.EchoMode.Password)
        self.password_input.setStyleSheet(f"""
            QLineEdit {{
                padding: 12px;
                border: 1px solid {BORDER_COLOR};
                border-radius: 4px;
                font-size: 14px;
                background-color: {SECONDARY_COLOR};
            }}
            QLineEdit:focus {{
                border: 2px solid {PRIMARY_COLOR};
            }}
        """)
        password_layout.addWidget(password_label)
        password_layout.addWidget(self.password_input)
        form_layout.addLayout(password_layout)
        
        login_btn = QPushButton("Se connecter")
        login_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        login_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
                font-weight: bold;
                padding: 14px;
                border: none;
                border-radius: 4px;
                font-size: 16px;
            }}
            QPushButton:hover {{
                background-color: #1a9c94;
            }}
            QPushButton:pressed {{
                background-color: #15857e;
            }}
            QPushButton:disabled {{
                background-color: #a0a0a0;
            }}
        """)
        login_btn.clicked.connect(self.attempt_login)
        form_layout.addWidget(login_btn)
        
        forgot_btn = QPushButton("Mot de passe oublié ?")
        forgot_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        forgot_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: transparent;
                color: {PRIMARY_COLOR};
                text-decoration: none;
                border: none;
                padding: 8px;
                font-size: 13px;
            }}
            QPushButton:hover {{
                color: #1a9c94;
                text-decoration: underline;
            }}
        """)
        forgot_btn.clicked.connect(self.show_password_recovery)
        form_layout.addWidget(forgot_btn, alignment=Qt.AlignmentFlag.AlignCenter)
        
        right_layout.addWidget(form_container)
        
        layout.addWidget(left_panel)
        layout.addWidget(right_panel)
        
        main_layout.addWidget(container)
        self.setLayout(main_layout)
        
        self.setStyleSheet(f"""
            QWidget {{
                font-family: 'Segoe UI', Arial, sans-serif;
            }}
        """)
        
        self.email_input.setFocus()
    
    def create_watermark_logo(self):
        pixmap = QPixmap(40, 40)
        pixmap.fill(Qt.GlobalColor.transparent)
        
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        
        painter.setPen(QColor(PRIMARY_COLOR))
        painter.setFont(QFont("Arial", 24, QFont.Weight.Bold))
        painter.drawText(QRect(0, 0, 40, 40), Qt.AlignmentFlag.AlignCenter, "W")
        
        painter.end()
        return pixmap
    
    @handle_errors
    def attempt_login(self):
        email = self.email_input.text().strip()
        password = self.password_input.text().strip()
        
        if not email or not password:
            QMessageBox.warning(self, "Erreur", "Veuillez remplir tous les champs.")
            return
        
        users_df = DataStorage.load_users()
        user = users_df[users_df['email'] == email]
        
        if user.empty:
            QMessageBox.warning(self, "Erreur", "Email ou mot de passe incorrect.")
            return
        
        user_data = user.iloc[0]
        hashed_password = user_data['password']
        
        try:
            if bcrypt.checkpw(password.encode(), hashed_password.encode()):
                self.login_success.emit(email, user_data['role'])
            else:
                QMessageBox.warning(self, "Erreur", "Email ou mot de passe incorrect.")
        except Exception as e:
            QMessageBox.critical(self, "Erreur", f"Erreur d'authentification: {str(e)}")
    
    @handle_errors
    def show_password_recovery(self):
        email = self.email_input.text().strip()
        if not email:
            QMessageBox.warning(self, "Erreur", "Veuillez d'abord saisir votre adresse email.")
            return
        
        users_df = DataStorage.load_users()
        if email not in users_df['email'].values:
            QMessageBox.warning(self, "Erreur", "Aucun compte associé à cette adresse email.")
            return
        
        dialog = PasswordResetDialog(email, self.notification_manager, self)
        dialog.exec()

class MainWindow(QMainWindow):
    def __init__(self, user_email, user_role):
        super().__init__()
        self.user_email = user_email
        self.user_role = user_role
        self.settings_manager = SettingsManager()
        self.notification_manager = NotificationManager(self.settings_manager)
        
        self.codified_df = pd.DataFrame()
        self.noncodified_df = pd.DataFrame()
        self.users_df = pd.DataFrame()
        self.movements_df = pd.DataFrame()
        
        self.setWindowTitle("Gs Wtl - Gestion de Stock Waterleau Fès")
        self.setGeometry(50, 50, 1400, 900)
    
        self.backup_timer = QTimer()
        self.backup_timer.timeout.connect(self.check_auto_backup)
        self.backup_timer.start(3600000)  # Check every hour
        
        self.setup_ui()
        self.load_data()
        
    def setup_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QHBoxLayout(central_widget)
        main_layout.setSpacing(0)
        main_layout.setContentsMargins(0, 0, 0, 0)
        
        sidebar = QFrame()
        sidebar.setObjectName("sidebar")
        sidebar.setFixedWidth(250)
        sidebar.setStyleSheet(f"""
            #sidebar {{
                background-color: {DARK_GRAY};
                color: {SECONDARY_COLOR};
                border: none;
            }}
        """)
        
        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setSpacing(15)
        sidebar_layout.setContentsMargins(0, 20, 0, 20)
        
        logo_widget = QWidget()
        logo_layout = QVBoxLayout(logo_widget)
        logo_layout.setSpacing(10)
        logo_layout.setContentsMargins(20, 10, 20, 20)
        logo_label = QLabel()
        logo_pixmap = self.create_watermark_logo()
        logo_label.setPixmap(logo_pixmap)
        logo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo_layout.addWidget(logo_label)
        
        title_label = QLabel("WATERLEAU")
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_label.setStyleSheet(f"""
            font-size: 20px;
            font-weight: bold;
            color: {SECONDARY_COLOR};
            padding: 10px 0;
            border-bottom: 1px solid #555;
        """)
        logo_layout.addWidget(title_label)
        
        user_label = QLabel(f"{self.user_email}\n{self.user_role.capitalize()}")
        user_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        user_label.setStyleSheet("""
            font-size: 12px;
            color: #CCC;
            padding: 5px 0;
        """)
        user_label.setWordWrap(True)
        logo_layout.addWidget(user_label)
        
        sidebar_layout.addWidget(logo_widget)
        
        nav_widget = QWidget()
        nav_layout = QVBoxLayout(nav_widget)
        nav_layout.setSpacing(5)
        nav_layout.setContentsMargins(10, 0, 10, 0)
        
        nav_buttons = [
            ("Tableau de bord", self.show_dashboard),
            ("Produits", self.show_products),
            ("Mouvements", self.show_movements),
            ("Rapports", self.show_reports),
        ]
        
        if self.user_role == "manager":
            nav_buttons.append(("Utilisateurs", self.show_users))
        
        nav_buttons.extend([
            ("Paramètres", self.show_settings),
            ("Déconnexion", self.logout)
        ])
        
        for text, callback in nav_buttons:
            btn = QPushButton(text)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setStyleSheet(f"""
                QPushButton {{
                    background-color: transparent;
                    color: {SECONDARY_COLOR};
                    text-align: left;
                    padding: 12px 15px;
                    border: none;
                    border-radius: 4px;
                    font-size: 14px;
                    font-weight: bold;
                }}
                QPushButton:hover {{
                    background-color: #444;
                }}
                QPushButton:pressed {{
                    background-color: #555;
                }}
            """)
            btn.clicked.connect(callback)
            nav_layout.addWidget(btn)
        
        sidebar_layout.addWidget(nav_widget)
        sidebar_layout.addStretch()
        
        content_widget = QWidget()
        content_widget.setStyleSheet(f"""
            background-color: {LIGHT_GRAY};
            border: none;
        """)
        
        content_layout = QVBoxLayout(content_widget)
        content_layout.setSpacing(0)
        content_layout.setContentsMargins(0, 0, 0, 0)
        
        header = QFrame()
        header.setObjectName("header")
        header.setFixedHeight(60)
        header.setStyleSheet(f"""
            #header {{
                background-color: {SECONDARY_COLOR};
                border-bottom: 1px solid {BORDER_COLOR};
                padding: 0 20px;
            }}
        """)
        
        header_layout = QHBoxLayout(header)
        header_layout.setContentsMargins(20, 0, 20, 0)
        
        self.title_label = QLabel("Tableau de Bord")
        self.title_label.setObjectName("headerTitle")
        self.title_label.setStyleSheet(f"""
            #headerTitle {{
                font-size: 18px;
                font-weight: bold;
                color: {DARK_GRAY};
            }}
        """)
        header_layout.addWidget(self.title_label)
        
        header_layout.addStretch()
        refresh_btn = QPushButton("Actualiser")
        refresh_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
                padding: 5px 10px;
                border: none;
                border-radius: 3px;
                font-weight: bold;
            }}
        """)
        refresh_btn.clicked.connect(self.load_data)
        header_layout.addWidget(refresh_btn)
        
        user_info = QLabel(f"Connecté en tant que: {self.user_email} ({self.user_role})")
        user_info.setStyleSheet(f"color: {DARK_GRAY}; font-size: 12px; font-weight: bold;")
        header_layout.addWidget(user_info)
        
        content_layout.addWidget(header)
        
        self.stacked_widget = QStackedWidget()
        self.stacked_widget.setStyleSheet(f"""
            background-color: {LIGHT_GRAY};
            border: none;
        """)
        
        self.dashboard_page = self.create_dashboard_page()
        self.products_page = self.create_products_page()
        self.movements_page = self.create_movements_page()
        self.reports_page = self.create_reports_page()
        self.users_page = self.create_users_page()
        self.settings_page = self.create_settings_page()
        
        self.stacked_widget.addWidget(self.dashboard_page)
        self.stacked_widget.addWidget(self.products_page)
        self.stacked_widget.addWidget(self.movements_page)
        self.stacked_widget.addWidget(self.reports_page)
        self.stacked_widget.addWidget(self.users_page)
        self.stacked_widget.addWidget(self.settings_page)
        
        content_layout.addWidget(self.stacked_widget)
        
        main_layout.addWidget(sidebar)
        main_layout.addWidget(content_widget)
        
        self.statusBar().showMessage(f"Prêt - Connecté en tant que {self.user_email}")
    
    def create_watermark_logo(self):
        pixmap = QPixmap(40, 40)
        pixmap.fill(Qt.GlobalColor.transparent)
        
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        
        painter.setPen(QColor(PRIMARY_COLOR))
        painter.setFont(QFont("Arial", 24, QFont.Weight.Bold))
        painter.drawText(QRect(0, 0, 40, 40), Qt.AlignmentFlag.AlignCenter, "W")
        
        painter.end()
        return pixmap
    
    @handle_errors
    def create_dashboard_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(20)
        layout.setContentsMargins(20, 20, 20, 20)
        
        title = QLabel("Tableau de Bord")
        title.setStyleSheet(f"font-size: 24px; font-weight: bold; color: {DARK_GRAY}; margin-bottom: 10px;")
        layout.addWidget(title)
        
        stats_layout = QHBoxLayout()
        stats_layout.setSpacing(15)
        
        total_products = len(self.codified_df) + len(self.noncodified_df)
        total_movements = len(self.movements_df) if not self.movements_df.empty else 0
        
        stats_data = [
            {"title": "Produits Totaux", "value": total_products, "color": PRIMARY_COLOR},
            {"title": "Produits Codifiés", "value": len(self.codified_df), "color": PRIMARY_COLOR},
            {"title": "Produits Non Codifiés", "value": len(self.noncodified_df), "color": PRIMARY_COLOR},
            {"title": "Mouvements", "value": total_movements, "color": PRIMARY_COLOR}
        ]
        
        for stat in stats_data:
            card = QFrame()
            card.setStyleSheet(f"""
                background-color: {SECONDARY_COLOR};
                border-radius: 8px;
                border: 1px solid {BORDER_COLOR};
                padding: 15px;
            """)
            
            card_layout = QVBoxLayout(card)
            card_layout.setSpacing(10)
            
            value_label = QLabel(str(stat["value"]))
            value_label.setStyleSheet(f"""
                font-size: 28px;
                font-weight: bold;
                color: {stat["color"]};
            """)
            value_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            
            title_label = QLabel(stat["title"])
            title_label.setStyleSheet(f"""
                font-size: 14px;
                color: {DARK_GRAY};
                font-weight: bold;
            """)
            title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            
            card_layout.addWidget(value_label)
            card_layout.addWidget(title_label)
            
            stats_layout.addWidget(card)
        
        layout.addLayout(stats_layout)
        
        content_splitter = QSplitter(Qt.Orientation.Horizontal)
        
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)
        
        calendar_label = QLabel("Calendrier")
        calendar_label.setStyleSheet(f"font-size: 16px; font-weight: bold; color: {DARK_GRAY}; margin-bottom: 10px;")
        left_layout.addWidget(calendar_label)
        
        calendar = CalendarWidget()
        left_layout.addWidget(calendar)
        
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 0, 0, 0)
        
        activities_label = QLabel("Activités Récentes")
        activities_label.setStyleSheet(f"font-size: 16px; font-weight: bold; color: {DARK_GRAY}; margin-bottom: 10px;")
        right_layout.addWidget(activities_label)
        
        activities_frame = QFrame()
        activities_frame.setStyleSheet(f"""
            background-color: {SECONDARY_COLOR};
            border-radius: 8px;
            border: 1px solid {BORDER_COLOR};
        """)
        
        activities_layout = QVBoxLayout(activities_frame)
        
        recent_movements = self.movements_df.tail(10) if not self.movements_df.empty else pd.DataFrame()
        if not recent_movements.empty:
            for _, movement in recent_movements.iterrows():
                activity_item = QLabel(f"• {movement.get('timestamp', '')} - {movement.get('action', '')}")
                activity_item.setStyleSheet(f"padding: 5px; color: {DARK_GRAY}; font-weight: bold;")
                activity_item.setWordWrap(True)
                activities_layout.addWidget(activity_item)
        else:
            no_activity = QLabel("Aucune activité récente")
            no_activity.setStyleSheet(f"padding: 10px; color: #777; font-style: italic; font-weight: bold;")
            no_activity.setAlignment(Qt.AlignmentFlag.AlignCenter)
            activities_layout.addWidget(no_activity)
        
        right_layout.addWidget(activities_frame)
        
        content_splitter.addWidget(left_widget)
        content_splitter.addWidget(right_widget)
        content_splitter.setSizes([400, 600])
        
        layout.addWidget(content_splitter)
        
        return page

    @handle_errors
    def create_products_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        title = QLabel("Gestion des Produits")
        title.setStyleSheet(f"font-size: 24px; font-weight: bold; color: {DARK_GRAY};")
        layout.addWidget(title)
 
        tabs = QTabWidget()
        tabs.setStyleSheet(f"""
            QTabWidget::pane {{
                border: 1px solid {BORDER_COLOR};
                border-radius: 5px;
            }}
            QTabBar::tab {{
                background: {LIGHT_GRAY};
                border: 1px solid {BORDER_COLOR};
                padding: 8px 15px;
                margin-right: 2px;
                border-top-left-radius: 5px;
                border-top-right-radius: 5px;
                font-weight: bold;
            }}
            QTabBar::tab:selected {{
                background: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
            }}
        """)
        

        tabs.addTab(self.create_products_codified_tab(), "Produits Codifiés")
        tabs.addTab(self.create_products_noncodified_tab(), "Produits Non Codifiés")
        tabs.addTab(self.create_products_all_tab(), "Tous les Produits")
        tabs.addTab(self.create_import_export_tab(), "Import/Export")
        
        layout.addWidget(tabs)
        
        return page

    @handle_errors
    def create_products_codified_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(10, 10, 10, 10)
        
        action_layout = QHBoxLayout()
        action_layout.setSpacing(10)
        
        buttons = [
            ("Nouveau Produit", lambda: self.add_product(True), PRIMARY_COLOR),
            ("Entrée Stock", self.product_entry, PRIMARY_COLOR),
            ("Sortie Stock", self.product_exit, PRIMARY_COLOR),
            ("Supprimer", self.delete_product, ERROR_COLOR),
            ("Actualiser", self.load_data, PRIMARY_COLOR),
        ]
        
        for text, callback, color in buttons:
            btn = QPushButton(text)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setStyleSheet(f"""
                QPushButton {{
                    background-color: {color};
                    color: white;
                    font-weight: bold;
                    padding: 10px 15px;
                    border: none;
                    border-radius: 4px;
                    font-size: 14px;
                }}
                QPushButton:hover {{
                    background-color: {color};
                    opacity: 0.9;
                }}
            """)
            btn.clicked.connect(callback)
            action_layout.addWidget(btn)
        
        action_layout.addStretch()
        layout.addLayout(action_layout)
        

        filter_layout = QHBoxLayout()
        filter_layout.addWidget(QLabel("Rechercher:"))
        
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Rechercher dans tous les champs...")
        self.search_input.textChanged.connect(self.filter_products)
        filter_layout.addWidget(self.search_input)
        
        filter_layout.addWidget(QLabel("Filtrer par:"))
        self.filter_combo = QComboBox()
        self.filter_combo.addItems(["Tous", "Code WBS", "Emplacement", "Ref fournisseur", "Code WTL"])
        filter_layout.addWidget(self.filter_combo)
        
        layout.addLayout(filter_layout)
        
        self.products_table = ModernTableWidget()
        self.products_table.populate(self.codified_df)
        layout.addWidget(self.products_table)
        
        return tab

    @handle_errors
    def create_products_noncodified_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(10, 10, 10, 10)
        
        action_layout = QHBoxLayout()
        action_layout.setSpacing(10)
        
        buttons = [
            ("Nouveau Produit", lambda: self.add_product(False), PRIMARY_COLOR),
            ("Entrée Stock", self.product_entry, PRIMARY_COLOR),
            ("Sortie Stock", self.product_exit, PRIMARY_COLOR),
            ("Supprimer", self.delete_product, ERROR_COLOR),
            ("Actualiser", self.load_data, PRIMARY_COLOR),
        ]
        
        for text, callback, color in buttons:
            btn = QPushButton(text)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setStyleSheet(f"""
                QPushButton {{
                    background-color: {color};
                    color: white;
                    font-weight: bold;
                    padding: 10px 15px;
                    border: none;
                    border-radius: 4px;
                    font-size: 14px;
                }}
                QPushButton:hover {{
                    background-color: {color};
                    opacity: 0.9;
                }}
            """)
            btn.clicked.connect(callback)
            action_layout.addWidget(btn)
        
        action_layout.addStretch()
        layout.addLayout(action_layout)
        
        self.noncodified_table = ModernTableWidget()
        self.noncodified_table.populate(self.noncodified_df)
        layout.addWidget(self.noncodified_table)
        
        return tab

    @handle_errors
    def create_products_all_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(10, 10, 10, 10)
        
        action_layout = QHBoxLayout()
        action_layout.setSpacing(10)
        
        export_btn = QPushButton("Exporter Excel")
        export_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {SUCCESS_COLOR};
                color: white;
                font-weight: bold;
                padding: 10px 15px;
                border: none;
                border-radius: 4px;
                font-size: 14px;
            }}
        """)
        export_btn.clicked.connect(self.export_all_products)
        action_layout.addWidget(export_btn)
        
        action_layout.addStretch()
        layout.addLayout(action_layout)
        
        self.all_products_table = ModernTableWidget()
        all_products = pd.concat([self.codified_df, self.noncodified_df], ignore_index=True)
        self.all_products_table.populate(all_products)
        layout.addWidget(self.all_products_table)
        
        return tab

    @handle_errors
    def create_import_export_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(10, 10, 10, 10)
    
        import_group = QGroupBox("Importer des données")
        import_group.setStyleSheet(f"""
            QGroupBox {{
                font-weight: bold;
                border: 2px solid {PRIMARY_COLOR};
                border-radius: 5px;
                margin-top: 10px;
                padding-top: 15px;
            }}
            QGroupBox::title {{
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px 0 5px;
                color: {PRIMARY_COLOR};
            }}
        """)
        
        import_layout = QVBoxLayout(import_group)
        
        import_btn = QPushButton("Sélectionner fichier Excel")
        import_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY_COLOR};
                color: white;
                font-weight: bold;
                padding: 10px;
                border: none;
                border-radius: 4px;
            }}
        """)
        import_btn.clicked.connect(self.import_excel_file)
        import_layout.addWidget(import_btn)
        
        self.import_preview = ModernTableWidget()
        self.import_preview.setMaximumHeight(200)
        import_layout.addWidget(self.import_preview)
        
        confirm_import_btn = QPushButton("Confirmer l'import")
        confirm_import_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {SUCCESS_COLOR};
                color: white;
                font-weight: bold;
                padding: 10px;
                border: none;
                border-radius: 4px;
            }}
        """)
        confirm_import_btn.clicked.connect(self.confirm_import)
        import_layout.addWidget(confirm_import_btn)
        
        layout.addWidget(import_group)
        
        export_group = QGroupBox("Exporter des données")
        export_group.setStyleSheet(f"""
            QGroupBox {{
                font-weight: bold;
                border: 2px solid {PRIMARY_COLOR};
                border-radius: 5px;
                margin-top: 10px;
                padding-top: 15px;
            }}
            QGroupBox::title {{
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px 0 5px;
                color: {PRIMARY_COLOR};
            }}
        """)
        
        export_layout = QVBoxLayout(export_group)
        
        export_options = QHBoxLayout()
        export_options.addWidget(QLabel("Exporter:"))
        
        self.export_type = QComboBox()
        self.export_type.addItems(["Tous les produits", "Produits codifiés", "Produits non codifiés", "Période spécifique"])
        export_options.addWidget(self.export_type)
        
        self.export_start_date = QDateEdit(QDate.currentDate().addMonths(-1))
        self.export_end_date = QDateEdit(QDate.currentDate())
        export_options.addWidget(QLabel("Du:"))
        export_options.addWidget(self.export_start_date)
        export_options.addWidget(QLabel("Au:"))
        export_options.addWidget(self.export_end_date)
        
        export_layout.addLayout(export_options)
        
        export_btn = QPushButton("Exporter vers Excel")
        export_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY_COLOR};
                color: white;
                font-weight: bold;
                padding: 10px;
                border: none;
                border-radius: 4px;
            }}
        """)
        export_btn.clicked.connect(self.export_data)
        export_layout.addWidget(export_btn)
        
        layout.addWidget(export_group)
        layout.addStretch()
        
        return tab

    @handle_errors
    def create_movements_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        title = QLabel("Mouvements de Stock")
        title.setStyleSheet(f"font-size: 24px; font-weight: bold; color: {DARK_GRAY};")
        layout.addWidget(title)
        
        action_layout = QHBoxLayout()
        action_layout.setSpacing(10)
        
        entry_btn = QPushButton("Entrée Produit")
        entry_btn.setStyleSheet(f"padding: 10px; font-weight: bold; background-color: {PRIMARY_COLOR}; color: white;")
        entry_btn.clicked.connect(self.product_entry)
        
        exit_btn = QPushButton("Sortie Produit")
        exit_btn.setStyleSheet(f"padding: 10px; font-weight: bold; background-color: {PRIMARY_COLOR}; color: white;")
        exit_btn.clicked.connect(self.product_exit)
        
        filter_btn = QPushButton("Filtrer")
        filter_btn.setStyleSheet(f"padding: 10px; font-weight: bold; background-color: {PRIMARY_COLOR}; color: white;")
        filter_btn.clicked.connect(self.filter_movements)
        
        action_layout.addWidget(entry_btn)
        action_layout.addWidget(exit_btn)
        action_layout.addWidget(filter_btn)
        action_layout.addStretch()
        
        layout.addLayout(action_layout)
      
        filter_layout = QHBoxLayout()
        filter_layout.addWidget(QLabel("Période:"))
        
        self.movement_start_date = QDateEdit(QDate.currentDate().addMonths(-1))
        self.movement_end_date = QDateEdit(QDate.currentDate())
        filter_layout.addWidget(self.movement_start_date)
        filter_layout.addWidget(QLabel("à"))
        filter_layout.addWidget(self.movement_end_date)
        
        filter_layout.addWidget(QLabel("Type:"))
        self.movement_type = QComboBox()
        self.movement_type.addItems(["Tous", "ENTRY", "EXIT"])
        filter_layout.addWidget(self.movement_type)
        
        layout.addLayout(filter_layout)
        
        self.movements_table = ModernTableWidget()
        self.movements_table.populate(self.movements_df)
        layout.addWidget(self.movements_table)
        
        return page

    @handle_errors
    def create_reports_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        title = QLabel("Rapports et Statistiques")
        title.setStyleSheet(f"font-size: 24px; font-weight: bold; color: {DARK_GRAY};")
        layout.addWidget(title)
        
        tabs = QTabWidget()
        tabs.setStyleSheet(f"""
            QTabWidget::pane {{
                border: 1px solid {BORDER_COLOR};
                border-radius: 5px;
            }}
            QTabBar::tab {{
                background: {LIGHT_GRAY};
                border: 1px solid {BORDER_COLOR};
                padding: 8px 15px;
                margin-right: 2px;
                border-top-left-radius: 5px;
                border-top-right-radius: 5px;
                font-weight: bold;
            }}
            QTabBar::tab:selected {{
                background: {PRIMARY_COLOR};
                color: {SECONDARY_COLOR};
            }}
        """)
        
        tabs.addTab(self.create_calendar_report_tab(), "Calendrier")
        tabs.addTab(self.create_charts_tab(), "Graphiques")
        tabs.addTab(self.create_statistics_tab(), "Statistiques")
        tabs.addTab(self.create_activity_report_tab(), "Rapport d'activité")
        
        layout.addWidget(tabs)
        
        return page

    @handle_errors
    def create_calendar_report_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(10, 10, 10, 10)
        
        calendar = CalendarWidget()
        calendar.clicked.connect(self.on_calendar_date_selected)
        layout.addWidget(calendar)
        
        range_layout = QHBoxLayout()
        range_layout.addWidget(QLabel("Du:"))
        self.start_date = QDateEdit()
        self.start_date.setDate(QDate.currentDate().addMonths(-1))
        range_layout.addWidget(self.start_date)
        
        range_layout.addWidget(QLabel("Au:"))
        self.end_date = QDateEdit()
        self.end_date.setDate(QDate.currentDate())
        range_layout.addWidget(self.end_date)
        
        filter_btn = QPushButton("Filtrer")
        filter_btn.setStyleSheet(f"padding: 8px; font-weight: bold; background-color: {PRIMARY_COLOR}; color: white;")
        filter_btn.clicked.connect(self.filter_movements_by_date)
        range_layout.addWidget(filter_btn)
        
        layout.addLayout(range_layout)
        
        self.filtered_table = ModernTableWidget()
        layout.addWidget(self.filtered_table)
        
        return tab

    @handle_errors
    def create_charts_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(10, 10, 10, 10)
        
        chart_layout = QHBoxLayout()
        chart_layout.addWidget(QLabel("Type de graphique:"))
        
        self.chart_type = QComboBox()
        self.chart_type.addItems(["Stock par catégorie", "Mouvements mensuels", "Valeur du stock", "Top 10 produits"])
        self.chart_type.currentTextChanged.connect(self.update_chart)
        chart_layout.addWidget(self.chart_type)
        
        layout.addLayout(chart_layout)
        
        self.chart_widget = QWidget()
        self.chart_layout = QVBoxLayout(self.chart_widget)
        layout.addWidget(self.chart_widget)
        
    
        self.update_chart()
        
        return tab

    @handle_errors
    def create_statistics_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(10, 10, 10, 10)
        
        stats_label = QLabel("Statistiques détaillées")
        stats_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        stats_label.setStyleSheet(f"font-size: 16px; font-weight: bold; color: {DARK_GRAY}; margin-bottom: 20px;")
        layout.addWidget(stats_label)
        
  
        total_products = len(self.codified_df) + len(self.noncodified_df)
        total_movements = len(self.movements_df) if not self.movements_df.empty else 0
        
     
        stats_grid = QGridLayout()
        
        stats_data = [
            ("Produits totaux", total_products, PRIMARY_COLOR),
            ("Mouvements totaux", total_movements, PRIMARY_COLOR),
            ("Produits codifiés", len(self.codified_df), PRIMARY_COLOR),
            ("Produits non codifiés", len(self.noncodified_df), PRIMARY_COLOR),
        ]
        
        row, col = 0, 0
        for title, value, color in stats_data:
            card = QFrame()
            card.setStyleSheet(f"""
                background-color: {SECONDARY_COLOR};
                border: 1px solid {BORDER_COLOR};
                border-radius: 8px;
                padding: 15px;
            """)
            
            card_layout = QVBoxLayout(card)
            
            value_label = QLabel(str(value))
            value_label.setStyleSheet(f"""
                font-size: 24px;
                font-weight: bold;
                color: {color};
            """)
            value_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            
            title_label = QLabel(title)
            title_label.setStyleSheet(f"""
                font-size: 14px;
                color: {DARK_GRAY};
                font-weight: bold;
            """)
            title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            
            card_layout.addWidget(value_label)
            card_layout.addWidget(title_label)
            
            stats_grid.addWidget(card, row, col)
            col += 1
            if col > 1:
                col = 0
                row += 1
        
        layout.addLayout(stats_grid)
        layout.addStretch()
        
        return tab

    @handle_errors
    def create_activity_report_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(15)
        layout.setContentsMargins(10, 10, 10, 10)
        
        period_layout = QHBoxLayout()
        period_layout.addWidget(QLabel("Période:"))
        
        self.report_start_date = QDateEdit(QDate.currentDate().addMonths(-1))
        self.report_end_date = QDateEdit(QDate.currentDate())
        period_layout.addWidget(self.report_start_date)
        period_layout.addWidget(QLabel("à"))
        period_layout.addWidget(self.report_end_date)
        
        generate_btn = QPushButton("Générer rapport")
        generate_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY_COLOR};
                color: white;
                font-weight: bold;
                padding: 8px 15px;
                border: none;
                border-radius: 4px;
            }}
        """)
        generate_btn.clicked.connect(self.generate_activity_report)
        period_layout.addWidget(generate_btn)
        
        layout.addLayout(period_layout)
        
        self.report_text = QTextEdit()
        self.report_text.setStyleSheet(f"""
            QTextEdit {{
                background-color: {SECONDARY_COLOR};
                border: 1px solid {BORDER_COLOR};
                border-radius: 4px;
                padding: 10px;
            }}
        """)
        layout.addWidget(self.report_text)
        
        return tab

    @handle_errors
    def create_users_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        if self.user_role != "manager":
            warning_label = QLabel("Accès non autorisé. Seuls les managers peuvent gérer les utilisateurs.")
            warning_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            warning_label.setStyleSheet("color: red; font-weight: bold; font-size: 16px;")
            layout.addWidget(warning_label)
            return page
        
        title = QLabel("Gestion des Utilisateurs")
        title.setStyleSheet(f"font-size: 24px; font-weight: bold; color: {DARK_GRAY};")
        layout.addWidget(title)
        
        action_layout = QHBoxLayout()
        action_layout.setSpacing(10)
        
        add_user_btn = QPushButton("Ajouter Utilisateur")
        add_user_btn.setStyleSheet(f"padding: 10px; font-weight: bold; background-color: {PRIMARY_COLOR}; color: white;")
        add_user_btn.clicked.connect(self.add_user)
        
        edit_user_btn = QPushButton("Modifier Utilisateur")
        edit_user_btn.setStyleSheet(f"padding: 10px; font-weight: bold; background-color: {PRIMARY_COLOR}; color: white;")
        edit_user_btn.clicked.connect(self.edit_user)
        
        delete_user_btn = QPushButton("Supprimer Utilisateur")
        delete_user_btn.setStyleSheet(f"padding: 10px; font-weight: bold; background-color: {ERROR_COLOR}; color: white;")
        delete_user_btn.clicked.connect(self.delete_user)
        
        action_layout.addWidget(add_user_btn)
        action_layout.addWidget(edit_user_btn)
        action_layout.addWidget(delete_user_btn)
        action_layout.addStretch()
        
        layout.addLayout(action_layout)
        
        self.users_table = ModernTableWidget()
        self.users_table.populate(self.users_df)
        layout.addWidget(self.users_table)
        
        return page
    @handle_errors
    def create_settings_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        title = QLabel("Paramètres de l'Application")
        title.setStyleSheet(f"font-size: 24px; font-weight: bold; color: {DARK_GRAY};")
        layout.addWidget(title)
        
        form_widget = QWidget()
        form_layout = QFormLayout(form_widget)
        form_layout.setSpacing(15)
        
        self.email_notif = QCheckBox()
        self.email_notif.setChecked(self.settings_manager.get("email_notifications", True))
        form_layout.addRow("Notifications par email:", self.email_notif)
        
        self.smtp_server = QLineEdit(self.settings_manager.get("smtp_server", ""))
        form_layout.addRow("Serveur SMTP:", self.smtp_server)
        
        self.smtp_port = QSpinBox()
        self.smtp_port.setRange(1, 65535)
        self.smtp_port.setValue(self.settings_manager.get("smtp_port", 587))
        form_layout.addRow("Port SMTP:", self.smtp_port)
        
        self.email_sender = QLineEdit(self.settings_manager.get("email_sender", ""))
        form_layout.addRow("Email expéditeur:", self.email_sender)
        
        self.email_password = QLineEdit(self.settings_manager.get("email_password", ""))
        self.email_password.setEchoMode(QLineEdit.EchoMode.Password)
        form_layout.addRow("Mot de passe email:", self.email_password)
        
        self.low_stock_threshold = QSpinBox()
        self.low_stock_threshold.setRange(1, 100)
        self.low_stock_threshold.setValue(self.settings_manager.get("low_stock_threshold", 10))
        self.low_stock_threshold.setSuffix("%")
        form_layout.addRow("Seuil d'alerte stock faible:", self.low_stock_threshold)
        
        self.currency_rate = QLineEdit(str(self.settings_manager.get("currency_rate", 10.5)))
        form_layout.addRow("Taux de change EUR/MAD:", self.currency_rate)
        
        self.auto_backup = QCheckBox()
        self.auto_backup.setChecked(self.settings_manager.get("auto_backup", True))
        form_layout.addRow("Sauvegarde automatique:", self.auto_backup)
        
        self.backup_interval = QSpinBox()
        self.backup_interval.setRange(1, 168)
        self.backup_interval.setValue(self.settings_manager.get("backup_interval_hours", 24))
        self.backup_interval.setSuffix(" heures")
        form_layout.addRow("Intervalle de sauvegarde:", self.backup_interval)
        
        backup_btn = QPushButton("Sauvegarde manuelle")
        backup_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY_COLOR};
                color: white;
                font-weight: bold;
                padding: 10px;
                border: none;
                border-radius: 4px;
            }}
        """)
        backup_btn.clicked.connect(self.manual_backup)
        form_layout.addRow("", backup_btn)
        
        save_btn = QPushButton("Enregistrer les paramètres")
        save_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {SUCCESS_COLOR};
                color: white;
                font-weight: bold;
                padding: 10px;
                border: none;
                border-radius: 4px;
            }}
        """)
        save_btn.clicked.connect(self.save_settings)
        form_layout.addRow(save_btn)
        
        layout.addWidget(form_widget)
        
        return page

    @handle_errors
    def load_data(self):
        self.users_df = DataStorage.load_users()
        self.codified_df = DataStorage.load_products(True)
        self.noncodified_df = DataStorage.load_products(False)
        self.movements_df = DataStorage.load_logs()
        
        if hasattr(self, 'products_table'):
            self.products_table.populate(self.codified_df)
        
        if hasattr(self, 'noncodified_table'):
            self.noncodified_table.populate(self.noncodified_df)
        
        if hasattr(self, 'all_products_table'):
            all_products = pd.concat([self.codified_df, self.noncodified_df], ignore_index=True)
            self.all_products_table.populate(all_products)
        
        if hasattr(self, 'users_table') and self.user_role == "manager":
            self.users_table.populate(self.users_df)
        
        if hasattr(self, 'movements_table'):
            self.movements_table.populate(self.movements_df)
        
        self.statusBar().showMessage("Données actualisées avec succès")
    
    @handle_errors
    def show_dashboard(self):
        self.stacked_widget.setCurrentWidget(self.dashboard_page)
        self.title_label.setText("Tableau de Bord")
    
    @handle_errors
    def show_products(self):
        self.stacked_widget.setCurrentWidget(self.products_page)
        self.title_label.setText("Gestion des Produits")
    
    @handle_errors
    def show_movements(self):
        self.stacked_widget.setCurrentWidget(self.movements_page)
        self.title_label.setText("Mouvements de Stock")
    
    @handle_errors
    def show_reports(self):
        self.stacked_widget.setCurrentWidget(self.reports_page)
        self.title_label.setText("Rapports et Statistiques")
    
    @handle_errors
    def show_users(self):
        if self.user_role == "manager":
            self.stacked_widget.setCurrentWidget(self.users_page)
            self.title_label.setText("Gestion des Utilisateurs")
        else:
            QMessageBox.warning(self, "Accès refusé", "Seuls les managers peuvent accéder à la gestion des utilisateurs.")
    
    @handle_errors
    def show_settings(self):
        self.stacked_widget.setCurrentWidget(self.settings_page)
        self.title_label.setText("Paramètres de l'Application")
    
    @handle_errors
    def logout(self):
        self.close()

    @handle_errors
    def add_product(self, codified=True):
        dialog = QDialog(self)
        dialog.setWindowTitle("Ajouter un produit")
        dialog.setModal(True)
        dialog.resize(600, 800)
        
        layout = QVBoxLayout(dialog)
        
        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)
        
        form_widget = QWidget()
        form_layout = QFormLayout(form_widget)
        
    
        fields = [
            ("Date", QDateEdit(QDate.currentDate())),
            ("Code WBS", HierarchicalComboBox(WBS_HIERARCHY)),
            ("Emplacement", QComboBox()),
            ("Ref fournisseur", QComboBox()),
            ("Code WTL", QComboBox()),
            ("Code interne", QComboBox()),
            ("Désignation", QLineEdit()),
            ("Fournisseur/marque", QLineEdit()),
            ("Stock début du mois", QLineEdit()),
            ("Entrée magasin", QLineEdit()),
            ("N° PO", QLineEdit()),
            ("Date d'entrée", QDateEdit(QDate.currentDate())),
            ("Sortie magasin", QLineEdit()),
            ("Date de sortie", QDateEdit(QDate.currentDate())),
            ("Stock fin du mois", QLineEdit()),
            ("PU MAD HT", QLineEdit()),
            ("Valeur stock début du mois MAD HT", QLineEdit()),
            ("Valeur stock entrée magasin MAD HT", QLineEdit()),
            ("Valeur stock sortie magasin MAD HT", QLineEdit()),
            ("Valeur stock fin du mois MAD HT", QLineEdit()),
            ("PU EUR HT", QLineEdit()),
            ("Valeur stock début du mois EUR HT", QLineEdit()),
            ("Valeur stock entrée magasin EUR HT", QLineEdit()),
            ("Valeur sortie magasin EUR HT", QLineEdit()),
            ("Valeur stock fin du mois EUR HT", QLineEdit()),
            ("Valeur totale stock début du mois MAD HT", QLineEdit()),
            ("Valeur totale stock entrée magasin MAD HT", QLineEdit()),
            ("Valeur totale sortie magasin MAD HT", QLineEdit()),
            ("Valeur totale stock fin du mois MAD HT", QLineEdit())
        ]
        
        form_fields = {}
        for field_name, field_widget in fields:
            form_fields[field_name] = field_widget
            form_layout.addRow(field_name, field_widget)
        
        form_fields["Emplacement"].addItems(LOCATIONS)
        form_fields["Emplacement"].setEditable(True)
        
        form_fields["Ref fournisseur"].addItems(SUPPLIER_REFS)
        form_fields["Ref fournisseur"].setEditable(True)
        
        form_fields["Code WTL"].addItems(WTL_CODES)
        form_fields["Code WTL"].setEditable(True)
        
        form_fields["Code interne"].addItems(INTERNAL_CODES)
        form_fields["Code interne"].setEditable(True)
        
        scroll_area.setWidget(form_widget)
        layout.addWidget(scroll_area)
        
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        
        layout.addWidget(button_box)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            product_data = {}
            for field_name, field_widget in form_fields.items():
                if isinstance(field_widget, (QDateEdit, QDateEdit)):
                    product_data[field_name] = field_widget.date().toString("yyyy-MM-dd")
                else:
                    product_data[field_name] = field_widget.text()
            
            df = self.codified_df if codified else self.noncodified_df
            if df.empty:
                df = pd.DataFrame(columns=product_data.keys())
            
            new_row = pd.DataFrame([product_data])
            df = pd.concat([df, new_row], ignore_index=True)
            
            if codified:
                self.codified_df = df
                DataStorage.save_products(df, True)
            else:
                self.noncodified_df = df
                DataStorage.save_products(df, False)
            
            DataStorage.add_log_entry(self.user_email, "ADD_PRODUCT", f"Added product: {product_data.get('Désignation', 'N/A')}")
            
            self.load_data()
            
            QMessageBox.information(self, "Succès", "Produit ajouté avec succès.")

    @handle_errors
    def product_entry(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Entrée de Produit")
        dialog.setModal(True)
        dialog.resize(400, 300)
        
        layout = QVBoxLayout(dialog)
        
        form = QFormLayout()
        
        product_combo = QComboBox()
        all_products = pd.concat([self.codified_df, self.noncodified_df], ignore_index=True)
        if not all_products.empty and "Désignation" in all_products.columns:
            product_combo.addItems(all_products["Désignation"].unique().tolist())
        
        quantity = QSpinBox()
        quantity.setMinimum(1)
        quantity.setMaximum(10000)
        
        date_input = QDateEdit(QDate.currentDate())
        
        notes = QLineEdit()
        
        form.addRow("Produit:", product_combo)
        form.addRow("Quantité:", quantity)
        form.addRow("Date:", date_input)
        form.addRow("Notes:", notes)
        
        layout.addLayout(form)
        
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        
        layout.addWidget(button_box)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            movement_data = {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "user_email": self.user_email,
                "action": "ENTRY",
                "details": f"Produit: {product_combo.currentText()}, Quantité: {quantity.value()}, Notes: {notes.text()}"
            }
            
            movements_df = DataStorage.load_logs()
            if movements_df.empty:
                movements_df = pd.DataFrame(columns=["timestamp", "user_email", "action", "details"])
            
            new_movement = pd.DataFrame([movement_data])
            movements_df = pd.concat([movements_df, new_movement], ignore_index=True)
            DataStorage.save_logs(movements_df)
            
            DataStorage.add_log_entry(self.user_email, "PRODUCT_ENTRY", f"PRODUCT_ENTRY: {product_combo.currentText()}, Quantity: {quantity.value()}")
            
            QMessageBox.information(self, "Succès", "Entrée de produit enregistrée avec succès.")
            self.load_data()

    @handle_errors
    def product_exit(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Sortie de Produit")
        dialog.setModal(True)
        dialog.resize(400, 300)
        
        layout = QVBoxLayout(dialog)
        
        form = QFormLayout()
        
        product_combo = QComboBox()
        all_products = pd.concat([self.codified_df, self.noncodified_df], ignore_index=True)
        if not all_products.empty and "Désignation" in all_products.columns:
            product_combo.addItems(all_products["Désignation"].unique().tolist())
        
        quantity = QSpinBox()
        quantity.setMinimum(1)
        quantity.setMaximum(10000)
        
        date_input = QDateEdit(QDate.currentDate())
        
        notes = QLineEdit()
        
        form.addRow("Produit:", product_combo)
        form.addRow("Quantité:", quantity)
        form.addRow("Date:", date_input)
        form.addRow("Notes:", notes)
        
        layout.addLayout(form)
        
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        
        layout.addWidget(button_box)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            movement_data = {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "user_email": self.user_email,
                "action": "EXIT",
                "details": f"Produit: {product_combo.currentText()}, Quantité: {quantity.value()}, Notes: {notes.text()}"
            }
            
            movements_df = DataStorage.load_logs()
            if movements_df.empty:
                movements_df = pd.DataFrame(columns=["timestamp", "user_email", "action", "details"])
            
            new_movement = pd.DataFrame([movement_data])
            movements_df = pd.concat([movements_df, new_movement], ignore_index=True)
            DataStorage.save_logs(movements_df)
            
            DataStorage.add_log_entry(self.user_email, "PRODUCT_EXIT", f"PRODUCT_EXIT: {product_combo.currentText()}, Quantity: {quantity.value()}")
            
            QMessageBox.information(self, "Succès", "Sortie de produit enregistrée avec succès.")
            self.load_data()

    @handle_errors
    def delete_product(self):
        selected_table = None
        if hasattr(self, 'products_table') and self.products_table.hasFocus():
            selected_table = self.products_table
            df = self.codified_df
            codified = True
        elif hasattr(self, 'noncodified_table') and self.noncodified_table.hasFocus():
            selected_table = self.noncodified_table
            df = self.noncodified_df
            codified = False
        else:
            QMessageBox.warning(self, "Erreur", "Veuillez sélectionner un produit à supprimer.")
            return
        
        selected_rows = selected_table.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Aucune sélection", "Veuillez sélectionner un produit à supprimer.")
            return
        
        row_idx = selected_rows[0].row()
        if row_idx >= len(df):
            QMessageBox.warning(self, "Erreur", "Index produit invalide.")
            return
        
        product_data = df.iloc[row_idx]
        product_name = product_data.get('Désignation', 'N/A')
        
        if QMessageBox.question(self, "Confirmation", f"Êtes-vous sûr de vouloir supprimer le produit {product_name}?") == QMessageBox.StandardButton.Yes:
            df.drop(row_idx, inplace=True)
            df.reset_index(drop=True, inplace=True)
            
            if codified:
                self.codified_df = df
                DataStorage.save_products(df, True)
            else:
                self.noncodified_df = df
                DataStorage.save_products(df, False)
            
            DataStorage.add_log_entry(self.user_email, "DELETE_PRODUCT", f"Deleted product: {product_name}")
            
            QMessageBox.information(self, "Succès", "Produit supprimé avec succès.")
            self.load_data()

    @handle_errors
    def add_user(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Ajouter un utilisateur")
        dialog.setModal(True)
        dialog.resize(400, 300)
        
        layout = QVBoxLayout(dialog)
        
        form = QFormLayout()
        
        email_input = QLineEdit()
        password_input = QLineEdit()
        password_input.setEchoMode(QLineEdit.EchoMode.Password)
        full_name_input = QLineEdit()
        phone_input = QLineEdit()
        
        role_combo = QComboBox()
        role_combo.addItems(["manager", "responsable", "support", "magasinier"])
        
        form.addRow("Email:", email_input)
        form.addRow("Mot de passe:", password_input)
        form.addRow("Nom complet:", full_name_input)
        form.addRow("Téléphone:", phone_input)
        form.addRow("Rôle:", role_combo)
        
        layout.addLayout(form)
        
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        
        layout.addWidget(button_box)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            if not email_input.text() or not password_input.text():
                QMessageBox.warning(self, "Champs requis", "L'email et le mot de passe sont obligatoires.")
                return
            
            users_df = DataStorage.load_users()
            if email_input.text() in users_df['email'].values:
                QMessageBox.warning(self, "Utilisateur existant", "Un utilisateur avec cet email existe déjà.")
                return
            
            try:
                hashed_password = bcrypt.hashpw(password_input.text().encode(), bcrypt.gensalt()).decode()
            except Exception as e:
                QMessageBox.critical(self, "Erreur", f"Erreur lors du hachage du mot de passe: {str(e)}")
                return
            
            new_user = pd.DataFrame([{
                "email": email_input.text(),
                "password": hashed_password,
                "role": role_combo.currentText(),
                "full_name": full_name_input.text(),
                "phone": phone_input.text(),
                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }])
            
            users_df = pd.concat([users_df, new_user], ignore_index=True)
            DataStorage.save_users(users_df)
            
            DataStorage.add_log_entry(self.user_email, "ADD_USER", f"Added user: {email_input.text()}")
            
            QMessageBox.information(self, "Succès", "Utilisateur ajouté avec succès.")
            self.load_data()

    @handle_errors
    def edit_user(self):
        selected_rows = self.users_table.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Aucune sélection", "Veuillez sélectionner un utilisateur à modifier.")
            return
        
        row_idx = selected_rows[0].row()
        if row_idx >= len(self.users_df):
            QMessageBox.warning(self, "Erreur", "Index utilisateur invalide.")
            return
        
        user_data = self.users_df.iloc[row_idx]
        
        dialog = QDialog(self)
        dialog.setWindowTitle("Modifier l'utilisateur")
        dialog.setModal(True)
        dialog.resize(400, 300)
        
        layout = QVBoxLayout(dialog)
        
        form = QFormLayout()
        
        email_input = QLineEdit(user_data['email'])
        email_input.setEnabled(False)
        password_input = QLineEdit()
        password_input.setPlaceholderText("Laisser vide pour ne pas changer")
        password_input.setEchoMode(QLineEdit.EchoMode.Password)
        full_name_input = QLineEdit(user_data.get('full_name', ''))
        phone_input = QLineEdit(user_data.get('phone', ''))
        
        role_combo = QComboBox()
        role_combo.addItems(["manager", "responsable", "support", "magasinier"])
        role_combo.setCurrentText(user_data['role'])
        
        form.addRow("Email:", email_input)
        form.addRow("Nouveau mot de passe:", password_input)
        form.addRow("Nom complet:", full_name_input)
        form.addRow("Téléphone:", phone_input)
        form.addRow("Rôle:", role_combo)
        
        layout.addLayout(form)
        
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        
        layout.addWidget(button_box)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.users_df.at[row_idx, 'full_name'] = full_name_input.text()
            self.users_df.at[row_idx, 'phone'] = phone_input.text()
            self.users_df.at[row_idx, 'role'] = role_combo.currentText()
            
            if password_input.text():
                try:
                    hashed_password = bcrypt.hashpw(password_input.text().encode(), bcrypt.gensalt()).decode()
                    self.users_df.at[row_idx, 'password'] = hashed_password
                except Exception as e:
                    QMessageBox.critical(self, "Erreur", f"Erreur lors du hachage du mot de passe: {str(e)}")
                    return
            
            DataStorage.save_users(self.users_df)
            
            DataStorage.add_log_entry(self.user_email, "EDIT_USER", f"Edited user: {user_data['email']}")
            
            QMessageBox.information(self, "Succès", "Utilisateur modifié avec succès.")
            self.load_data()

    @handle_errors
    def delete_user(self):
        selected_rows = self.users_table.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Aucune sélection", "Veuillez sélectionner un utilisateur à supprimer.")
            return
        
        row_idx = selected_rows[0].row()
        if row_idx >= len(self.users_df):
            QMessageBox.warning(self, "Erreur", "Index utilisateur invalide.")
            return
        
        user_data = self.users_df.iloc[row_idx]
        
        if user_data['email'] == self.user_email:
            QMessageBox.warning(self, "Opération impossible", "Vous ne pouvez pas supprimer votre propre compte.")
            return
        
        if QMessageBox.question(self, "Confirmation", f"Êtes-vous sûr de vouloir supprimer l'utilisateur {user_data['email']}?") == QMessageBox.StandardButton.Yes:
            self.users_df.drop(row_idx, inplace=True)
            self.users_df.reset_index(drop=True, inplace=True)
            
            DataStorage.save_users(self.users_df)
            
            DataStorage.add_log_entry(self.user_email, "DELETE_USER", f"Deleted user: {user_data['email']}")
            
            QMessageBox.information(self, "Succès", "Utilisateur supprimé avec succès.")
            self.load_data()

    @handle_errors
    def filter_movements_by_date(self):
        start_date = self.start_date.date().toString("yyyy-MM-dd")
        end_date = self.end_date.date().toString("yyyy-MM-dd")
        
        movements_df = DataStorage.load_logs()
        if not movements_df.empty and "timestamp" in movements_df.columns:
            try:
                movements_df['date'] = pd.to_datetime(movements_df['timestamp']).dt.date
                start_date_obj = QDate.fromString(start_date, "yyyy-MM-dd").toPython()
                end_date_obj = QDate.fromString(end_date, "yyyy-MM-dd").toPython()
                
                filtered_df = movements_df[
                    (movements_df['date'] >= start_date_obj) & 
                    (movements_df['date'] <= end_date_obj)
                ]
                self.filtered_table.populate(filtered_df.drop(columns=['date']))
            except Exception as e:
                QMessageBox.warning(self, "Erreur", f"Erreur lors du filtrage: {str(e)}")
        else:
            self.filtered_table.setRowCount(0)

    @handle_errors
    def filter_movements(self):
        start_date = self.movement_start_date.date().toString("yyyy-MM-dd")
        end_date = self.movement_end_date.date().toString("yyyy-MM-dd")
        movement_type = self.movement_type.currentText()
        
        movements_df = DataStorage.load_logs()
        if not movements_df.empty and "timestamp" in movements_df.columns:
            try:
                movements_df['date'] = pd.to_datetime(movements_df['timestamp']).dt.date
                start_date_obj = QDate.fromString(start_date, "yyyy-MM-dd").toPython()
                end_date_obj = QDate.fromString(end_date, "yyyy-MM-dd").toPython()
                
                filtered_df = movements_df[
                    (movements_df['date'] >= start_date_obj) & 
                    (movements_df['date'] <= end_date_obj)
                ]
                
                if movement_type != "Tous":
                    filtered_df = filtered_df[filtered_df['action'] == movement_type]
                
                self.movements_table.populate(filtered_df.drop(columns=['date']))
            except Exception as e:
                QMessageBox.warning(self, "Erreur", f"Erreur lors du filtrage: {str(e)}")
        else:
            self.movements_table.setRowCount(0)

    @handle_errors
    def filter_products(self):
        search_text = self.search_input.text().lower()
        filter_type = self.filter_combo.currentText()
        
        if not search_text:
            self.products_table.populate(self.codified_df)
            return
        
        if filter_type == "Tous":
            filtered_df = self.codified_df.applymap(lambda x: str(x).lower().contains(search_text) if pd.notna(x) else False)
            filtered_df = self.codified_df[filtered_df.any(axis=1)]
        else:
            if filter_type in self.codified_df.columns:
                filtered_df = self.codified_df[self.codified_df[filter_type].astype(str).str.lower().str.contains(search_text)]
            else:
                filtered_df = self.codified_df
        
        self.products_table.populate(filtered_df)

    @handle_errors
    def update_chart(self, chart_type=None):
    
      for i in reversed(range(self.chart_layout.count())):
          widget = self.chart_layout.itemAt(i).widget()
          if widget:
            widget.setParent(None)
    
      chart_type = self.chart_type.currentText() if chart_type is None else chart_type
    
  
      fig = Figure(figsize=(10, 6))
      canvas = FigureCanvas(fig)
    
   
      canvas_widget = QWidget()
      canvas_layout = QVBoxLayout(canvas_widget)
      canvas_layout.addWidget(canvas)
    
      ax = fig.add_subplot(111)
    
      if chart_type == "Stock par catégorie":
         categories = ['Mécanique', 'Électrique', 'Chimique', 'Autre']
         values = [120, 85, 65, 40]
        
         ax.bar(categories, values, color=PRIMARY_COLOR)
         ax.set_title('Stock par Catégorie')
         ax.set_ylabel('Quantité')
    
      elif chart_type == "Mouvements mensuels":
         months = ['Jan', 'Fév', 'Mar', 'Avr', 'Mai', 'Jun']
         entries = [45, 52, 48, 60, 55, 58]
         exits = [30, 35, 40, 38, 42, 45]
        
         x = range(len(months))
         ax.bar(x, entries, width=0.4, label='Entrées', color=PRIMARY_COLOR)
         ax.bar([i + 0.4 for i in x], exits, width=0.4, label='Sorties', color=PRIMARY_COLOR)
         ax.set_xticks([i + 0.2 for i in x])
         ax.set_xticklabels(months)
         ax.set_title('Mouvements Mensuels')
         ax.set_ylabel('Quantité')
         ax.legend()
    
      elif chart_type == "Valeur du stock":
          categories = ['Mécanique', 'Électrique', 'Chimique', 'Autre']
          values_mad = [45000, 32000, 28000, 15000]
          values_eur = [4286, 3048, 2667, 1429]
        
          x = range(len(categories))
          ax.bar(x, values_mad, width=0.4, label='MAD', color=PRIMARY_COLOR)
          ax.bar([i + 0.4 for i in x], values_eur, width=0.4, label='EUR', color=PRIMARY_COLOR)
          ax.set_xticks([i + 0.2 for i in x])
          ax.set_xticklabels(categories)
          ax.set_title('Valeur du Stock par Catégorie')
          ax.set_ylabel('Valeur')
          ax.legend()
    
      elif chart_type == "Top 10 produits":
       
        products = ['Produit A', 'Produit B', 'Produit C', 'Produit D', 'Produit E', 
                   'Produit F', 'Produit G', 'Produit H', 'Produit I', 'Produit J']
        quantities = [150, 130, 120, 110, 100, 90, 80, 70, 60, 50]
        
        ax.barh(products, quantities, color=PRIMARY_COLOR)
        ax.set_title('Top 10 Produits par Quantité')
        ax.set_xlabel('Quantité')
    
        self.chart_layout.addWidget(canvas_widget)
        canvas.draw()

    @handle_errors
    def generate_activity_report(self):
        start_date = self.report_start_date.date().toString("yyyy-MM-dd")
        end_date = self.report_end_date.date().toString("yyyy-MM-dd")
        
        movements_df = DataStorage.load_logs()
        if not movements_df.empty and "timestamp" in movements_df.columns:
            try:
                movements_df['date'] = pd.to_datetime(movements_df['timestamp']).dt.date
                start_date_obj = QDate.fromString(start_date, "yyyy-MM-dd").toPython()
                end_date_obj = QDate.fromString(end_date, "yyyy-MM-dd").toPython()
                
                filtered_df = movements_df[
                    (movements_df['date'] >= start_date_obj) & 
                    (movements_df['date'] <= end_date_obj)
                ]
                
                
                report_text = f"RAPPORT D'ACTIVITÉ\n"
                report_text += f"Période: {start_date} à {end_date}\n"
                report_text += f"Total des mouvements: {len(filtered_df)}\n\n"
                
               
                entry_count = len(filtered_df[filtered_df['action'] == 'ENTRY'])
                exit_count = len(filtered_df[filtered_df['action'] == 'EXIT'])
                
                report_text += f"Entrées: {entry_count}\n"
                report_text += f"Sorties: {exit_count}\n\n"
                
               
                report_text += "Activités récentes:\n"
                for _, movement in filtered_df.tail(10).iterrows():
                    report_text += f"- {movement.get('timestamp', '')}: {movement.get('action', '')} - {movement.get('details', '')}\n"
                
                self.report_text.setPlainText(report_text)
                
            except Exception as e:
                QMessageBox.warning(self, "Erreur", f"Erreur lors de la génération du rapport: {str(e)}")
        else:
            self.report_text.setPlainText("Aucune donnée disponible pour la période sélectionnée.")

    @handle_errors
    def on_calendar_date_selected(self, date):
        selected_date = date.toString("yyyy-MM-dd")
        
        movements_df = DataStorage.load_logs()
        if not movements_df.empty and "timestamp" in movements_df.columns:
            try:
                movements_df['date'] = pd.to_datetime(movements_df['timestamp']).dt.date
                selected_date_obj = QDate.fromString(selected_date, "yyyy-MM-dd").toPython()
                
                filtered_df = movements_df[movements_df['date'] == selected_date_obj]
                self.filtered_table.populate(filtered_df.drop(columns=['date']))
            except Exception as e:
                QMessageBox.warning(self, "Erreur", f"Erreur lors du filtrage: {str(e)}")
        else:
            self.filtered_table.setRowCount(0)

    @handle_errors
    def import_excel_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Sélectionner un fichier Excel", "", "Excel Files (*.xlsx *.xls)"
        )
        
        if file_path:
            try:
                df = pd.read_excel(file_path)
                self.import_preview.populate(df.head(10))  # Show first 10 rows as preview
                self.current_import_file = file_path
                self.current_import_df = df
                
                QMessageBox.information(self, "Succès", f"Fichier importé avec succès. {len(df)} lignes chargées.")
            except Exception as e:
                QMessageBox.critical(self, "Erreur", f"Erreur lors de l'import: {str(e)}")

    @handle_errors
    def confirm_import(self):
        if not hasattr(self, 'current_import_df') or self.current_import_df.empty:
            QMessageBox.warning(self, "Aucune donnée", "Veuillez d'abord importer un fichier.")
            return
        
        
        import_type, ok = QInputDialog.getItem(
            self, "Type d'import", "Sélectionnez le type d'import:",
            ["Produits codifiés", "Produits non codifiés"], 0, False
        )
        
        if ok and import_type:
            try:
                if import_type == "Produits codifiés":
                    self.codified_df = pd.concat([self.codified_df, self.current_import_df], ignore_index=True)
                    DataStorage.save_products(self.codified_df, True)
                else:
                    self.noncodified_df = pd.concat([self.noncodified_df, self.current_import_df], ignore_index=True)
                    DataStorage.save_products(self.noncodified_df, False)
                
                DataStorage.add_log_entry(self.user_email, "IMPORT_DATA", f"Imported {len(self.current_import_df)} rows to {import_type}")
                
                QMessageBox.information(self, "Succès", f"Données importées avec succès dans {import_type}.")
                self.load_data()
                
            except Exception as e:
                QMessageBox.critical(self, "Erreur", f"Erreur lors de l'import: {str(e)}")

    @handle_errors
    def export_data(self):
        export_type = self.export_type.currentText()
        start_date = self.export_start_date.date().toString("yyyy-MM-dd")
        end_date = self.export_end_date.date().toString("yyyy-MM-dd")
        
        if export_type == "Tous les produits":
            df = pd.concat([self.codified_df, self.noncodified_df], ignore_index=True)
        elif export_type == "Produits codifiés":
            df = self.codified_df.copy()
        elif export_type == "Produits non codifiés":
            df = self.noncodified_df.copy()
        elif export_type == "Période spécifique":
           
            movements_df = DataStorage.load_logs()
            if not movements_df.empty and "timestamp" in movements_df.columns:
                try:
                    movements_df['date'] = pd.to_datetime(movements_df['timestamp']).dt.date
                    start_date_obj = QDate.fromString(start_date, "yyyy-MM-dd").toPython()
                    end_date_obj = QDate.fromString(end_date, "yyyy-MM-dd").toPython()
                    
                    df = movements_df[
                        (movements_df['date'] >= start_date_obj) & 
                        (movements_df['date'] <= end_date_obj)
                    ].drop(columns=['date'])
                except Exception as e:
                    QMessageBox.warning(self, "Erreur", f"Erreur lors du filtrage: {str(e)}")
                    return
            else:
                df = pd.DataFrame()
        
        if df.empty:
            QMessageBox.warning(self, "Aucune donnée", "Aucune donnée à exporter pour les critères sélectionnés.")
            return
        
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Exporter vers Excel", "", "Excel Files (*.xlsx)"
        )
        
        if file_path:
            try:
                df.to_excel(file_path, index=False)
                QMessageBox.information(self, "Succès", f"Données exportées avec succès vers {file_path}")
                
                DataStorage.add_log_entry(self.user_email, "EXPORT_DATA", f"Exported {len(df)} rows to {file_path}")
                
            except Exception as e:
                QMessageBox.critical(self, "Erreur", f"Erreur lors de l'export: {str(e)}")

    @handle_errors
    def export_all_products(self):
        all_products = pd.concat([self.codified_df, self.noncodified_df], ignore_index=True)
        
        if all_products.empty:
            QMessageBox.warning(self, "Aucune donnée", "Aucun produit à exporter.")
            return
        
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Exporter tous les produits", "", "Excel Files (*.xlsx)"
        )
        
        if file_path:
            try:
                all_products.to_excel(file_path, index=False)
                QMessageBox.information(self, "Succès", f"Tous les produits exportés avec succès vers {file_path}")
                
                DataStorage.add_log_entry(self.user_email, "EXPORT_ALL_PRODUCTS", f"Exported {len(all_products)} products to {file_path}")
                
            except Exception as e:
                QMessageBox.critical(self, "Erreur", f"Erreur lors de l'export: {str(e)}")

    @handle_errors
    def save_settings(self):
        self.settings_manager.set("email_notifications", self.email_notif.isChecked())
        self.settings_manager.set("smtp_server", self.smtp_server.text())
        self.settings_manager.set("smtp_port", self.smtp_port.value())
        self.settings_manager.set("email_sender", self.email_sender.text())
        self.settings_manager.set("email_password", self.email_password.text())
        self.settings_manager.set("low_stock_threshold", self.low_stock_threshold.value())
        self.settings_manager.set("auto_backup", self.auto_backup.isChecked())
        self.settings_manager.set("backup_interval_hours", self.backup_interval.value())
        
        try:
            rate = float(self.currency_rate.text())
            self.settings_manager.set("currency_rate", rate)
        except ValueError:
            QMessageBox.warning(self, "Erreur", "Le taux de change doit être un nombre valide.")
            return
        
        QMessageBox.information(self, "Succès", "Paramètres enregistrés avec succès.")

    @handle_errors
    def manual_backup(self):
        backup_path = DataStorage.create_backup()
        QMessageBox.information(self, "Sauvegarde", f"Sauvegarde créée avec succès dans: {backup_path}")

    @handle_errors
    def check_auto_backup(self):
        if not self.settings_manager.get("auto_backup", True):
            return
        
        last_backup = self.settings_manager.get("last_backup")
        backup_interval = self.settings_manager.get("backup_interval_hours", 24)
        
        now = datetime.now()
        needs_backup = False
        
        if last_backup:
            last_backup_date = datetime.strptime(last_backup, "%Y-%m-%d %H:%M:%S")
            time_diff = now - last_backup_date
            needs_backup = time_diff.total_seconds() >= backup_interval * 3600
        else:
            needs_backup = True
        
        if needs_backup:
            backup_path = DataStorage.create_backup()
            self.settings_manager.set("last_backup", now.strftime("%Y-%m-%d %H:%M:%S"))
            self.statusBar().showMessage(f"Sauvegarde automatique créée: {backup_path}")

class App:
    def __init__(self):
        self.app = QApplication(sys.argv)
        self.login_window = LoginWindow()
        self.main_window = None
        
        self.login_window.login_success.connect(self.on_login_success)
        
    def on_login_success(self, email, role):
        self.login_window.hide()
        self.main_window = MainWindow(email, role)
        self.main_window.show()
        
    def run(self):
        self.login_window.show()
        return self.app.exec()

if __name__ == "__main__":
    print("=" * 50)
    print("info :")
    print("gmail: admin@waterleau.com")
    print("m.p: admin123")
    print("=" * 50)
    
    application = App()
    sys.exit(application.run())