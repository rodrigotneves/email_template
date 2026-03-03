import sys
import ctypes
import json
import os
import re
from datetime import datetime
import win32com.client as win32
from jinja2 import Template
from PySide6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QTextEdit,
    QLineEdit,
    QPushButton,
    QComboBox,
    QLabel,
    QFormLayout,
    QScrollArea,
    QMessageBox,
    QCheckBox,
    QRadioButton,
    QFrame,
    QListWidget,
    QDialog,
    QTableWidget,
    QTableWidgetItem,
    QAbstractItemView,
    QHeaderView,
)
from PySide6.QtGui import QIcon

WINDOW_TITLE = "Template Master" # Título da janela, usado para o atalho e identificação do aplicativo no Windows.
APP_TITLE = "Template Master" # Título interno do aplicativo, para identificação no windows
DOMINIMO = "empresa" # Ajuste para o appid do aplicativo, garantindo que o atalho e ícone funcionem corretamente no Windows.
VERSION = "V1"

# --- CLASSE DE CONTATO E GERENCIADOR ---
class Contact:
    def __init__(self, name, email):
        self.name = name
        self.email = email

    def to_dict(self):
        return {"name": self.name, "email": self.email}


class ContactManager:
    FILE_NAME = "contacts.json"

    @staticmethod
    def load_contacts():
        if os.path.exists(ContactManager.FILE_NAME):
            try:
                with open(ContactManager.FILE_NAME, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    return [Contact(d["name"], d["email"]) for d in data]
            except:
                return []
        return []

    @staticmethod
    def save_contacts(contacts):
        with open(ContactManager.FILE_NAME, "w", encoding="utf-8") as f:
            json.dump([c.to_dict() for c in contacts], f, indent=4, ensure_ascii=False)


# --- JANELA DE SELEÇÃO DE DESTINATÁRIOS ---
class RecipientSelector(QDialog):
    def __init__(self, parent=None, pre_selected_to=None, pre_selected_cc=None):
        super().__init__(parent)
        self.setWindowTitle("Gerenciar Contatos")
        self.resize(800, 500)
        self.contacts = ContactManager.load_contacts()
        self.selected_to = list(pre_selected_to) if pre_selected_to else []
        self.selected_cc = list(pre_selected_cc) if pre_selected_cc else []
        self.init_ui()

    def init_ui(self):
        layout = QHBoxLayout(self)
        col1 = QVBoxLayout()
        col1.addWidget(QLabel("<b>Base de Contatos</b>"))
        self.table_all = QTableWidget()
        self.table_all.setColumnCount(2)
        self.table_all.setHorizontalHeaderLabels(["Nome", "Email"])
        self.table_all.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_all.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_all.setSelectionMode(QAbstractItemView.SingleSelection)
        self.load_table_data()
        col1.addWidget(self.table_all)

        btns_db = QHBoxLayout()
        btn_add_new = QPushButton("＋ Novo")
        btn_add_new.clicked.connect(self.create_new_contact)
        btn_delete_db = QPushButton("🗑️ Excluir da Base")
        btn_delete_db.setStyleSheet("color: #c62828;")
        btn_delete_db.clicked.connect(self.delete_contact_from_db)
        btns_db.addWidget(btn_add_new)
        btns_db.addWidget(btn_delete_db)
        col1.addLayout(btns_db)
        layout.addLayout(col1)

        col_btns = QVBoxLayout()
        col_btns.addStretch()
        btn_to = QPushButton("Para >>")
        btn_to.clicked.connect(self.add_to_to)
        btn_cc = QPushButton("Cc >>")
        btn_cc.clicked.connect(self.add_to_cc)
        col_btns.addWidget(btn_to)
        col_btns.addWidget(btn_cc)
        col_btns.addStretch()
        layout.addLayout(col_btns)

        col3 = QVBoxLayout()
        col3.addWidget(QLabel("<b>Para:</b>"))
        self.list_to = QListWidget()
        self.refresh_list(self.list_to, self.selected_to)
        col3.addWidget(self.list_to)
        btn_rem_to = QPushButton("Remover")
        btn_rem_to.clicked.connect(
            lambda: self.remove_item(self.list_to, self.selected_to)
        )
        col3.addWidget(btn_rem_to)

        col3.addWidget(QLabel("<b>Cc:</b>"))
        self.list_cc = QListWidget()
        self.refresh_list(self.list_cc, self.selected_cc)
        col3.addWidget(self.list_cc)
        btn_rem_cc = QPushButton("Remover")
        btn_rem_cc.clicked.connect(
            lambda: self.remove_item(self.list_cc, self.selected_cc)
        )
        col3.addWidget(btn_rem_cc)

        btn_ok = QPushButton("Confirmar")
        btn_ok.setStyleSheet("background-color: #4CAF50; color: white; height: 35px;")
        btn_ok.clicked.connect(self.accept)
        col3.addWidget(btn_ok)
        layout.addLayout(col3)

    def load_table_data(self):
        self.table_all.setRowCount(0)
        self.contacts = ContactManager.load_contacts()
        for row, contact in enumerate(self.contacts):
            self.table_all.insertRow(row)
            self.table_all.setItem(row, 0, QTableWidgetItem(contact.name))
            self.table_all.setItem(row, 1, QTableWidgetItem(contact.email))

    def create_new_contact(self):
        d = QDialog(self)
        d.setWindowTitle("Novo Contato")
        l = QFormLayout(d)
        i_name, i_email = QLineEdit(), QLineEdit()
        l.addRow("Nome:", i_name)
        l.addRow("Email:", i_email)
        btn = QPushButton("Salvar")
        btn.clicked.connect(
            lambda: d.accept() if i_name.text() and i_email.text() else None
        )
        l.addRow(btn)
        if d.exec():
            new_c = Contact(i_name.text(), i_email.text())
            self.contacts.append(new_c)
            ContactManager.save_contacts(self.contacts)
            self.load_table_data()

    def delete_contact_from_db(self):
        row = self.table_all.currentRow()
        if row < 0:
            return
        email = self.table_all.item(row, 1).text()
        reply = QMessageBox.question(
            self,
            "Confirmar",
            f"Excluir permanentemente {email} da base?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if reply == QMessageBox.Yes:
            self.contacts = [c for c in self.contacts if c.email != email]
            ContactManager.save_contacts(self.contacts)
            self.load_table_data()

    def refresh_list(self, list_widget, source_list):
        list_widget.clear()
        for email in source_list:
            name = next(
                (c.name for c in self.contacts if c.email == email), "Desconhecido"
            )
            list_widget.addItem(f"{name} <{email}>")

    def add_to_to(self):
        row = self.table_all.currentRow()
        if row >= 0:
            email = self.table_all.item(row, 1).text()
            if email not in self.selected_to:
                self.selected_to.append(email)
            self.refresh_list(self.list_to, self.selected_to)

    def add_to_cc(self):
        row = self.table_all.currentRow()
        if row >= 0:
            email = self.table_all.item(row, 1).text()
            if email not in self.selected_cc:
                self.selected_cc.append(email)
            self.refresh_list(self.list_cc, self.selected_cc)

    def remove_item(self, list_widget, source_list):
        row = list_widget.currentRow()
        if row >= 0:
            source_list.pop(row)
            self.refresh_list(list_widget, source_list)

    def get_results(self):
        return self.selected_to, self.selected_cc


# --- APLICAÇÃO PRINCIPAL ---
class EmailTemplateApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(WINDOW_TITLE)
        self.resize(1200, 900)
        # Define o ícone da janela (ajuste o nome do arquivo se necessário)
        if hasattr(sys, '_MEIPASS'):
            icon_path = os.path.join(sys._MEIPASS, "logo.ico")
        else:
            icon_path = "logo.ico"
            
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self.data_file = "data_storage.json"
        self.last_text_widget = None
        QApplication.instance().focusChanged.connect(self.on_focus_changed)
        self.db = self.load_data()
        self.current_inputs = {}
        self.temp_to, self.temp_cc = None, None
        self.current_fixed_to, self.current_fixed_cc = [], []

        self.init_ui()

        if self.combo_templates.count() > 0:
            self.load_template(self.combo_templates.currentText())
        else:
            self.update_live_preview()


    def get_current_greeting(self):
        hora = datetime.now().hour
        if 5 <= hora < 12:
            return "Bom dia"
        elif 12 <= hora < 18:
            return "Boa tarde"
        else:
            return "Boa noite"

    def get_recipient_names_string(self):
        tpl_name = self.combo_templates.currentText()
        tpl_data = self.db["templates"].get(tpl_name, {})
        emails_para = (
            self.temp_to if self.temp_to is not None else tpl_data.get("fixed_to", [])
        )
        if not emails_para:
            return ""
        contacts = ContactManager.load_contacts()
        names = []
        for email in emails_para:
            full_name = next((c.name for c in contacts if c.email == email), "Cliente")
            names.append(full_name.split()[0])
        if len(names) == 1:
            return names[0]
        elif len(names) > 1:
            return ", ".join(names[:-1]) + " e " + names[-1]
        return ""

    def on_focus_changed(self, old, new):
        if new == self.edit_subject:
            self.last_text_widget = self.edit_subject
        elif new == self.edit_body:
            self.last_text_widget = self.edit_body

    def load_data(self):
        default = {"templates": {}, "presets": {}}
        if os.path.exists(self.data_file):
            try:
                with open(self.data_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if "templates" not in data:
                        data["templates"] = {}
                    if "presets" not in data:
                        data["presets"] = {}
                    return data
            except:
                pass
        return default

    def save_data(self):
        with open(self.data_file, "w", encoding="utf-8") as f:
            json.dump(self.db, f, indent=4, ensure_ascii=False)

    def init_ui(self):
        self.main_widget = QWidget()
        self.main_layout = QVBoxLayout(self.main_widget)

        # NAVEGAÇÃO
        nav_layout = QHBoxLayout()
        self.combo_templates = QComboBox()
        self.combo_templates.addItems(self.db["templates"].keys())
        self.combo_templates.currentTextChanged.connect(self.load_template)

        btn_new = QPushButton("＋ Novo Template")
        btn_new.clicked.connect(self.clear_for_new)

        # BOTÃO CONFIG/ESTRUTURA (SÓ ENGRENAGEM)
        self.btn_switch_edit = QPushButton("⚙️")
        self.btn_switch_edit.setFixedWidth(40)
        self.btn_switch_edit.setToolTip("Editar Estrutura do Template")
        self.btn_switch_edit.clicked.connect(self.switch_to_edit)

        btn_delete_tpl = QPushButton("🗑️ Excluir Template")
        btn_delete_tpl.setStyleSheet("color: #c62828;")
        btn_delete_tpl.clicked.connect(self.delete_current_template)

        nav_layout.addWidget(QLabel("Template:"))
        nav_layout.addWidget(self.combo_templates, 1)
        nav_layout.addWidget(btn_new)
        nav_layout.addWidget(self.btn_switch_edit)  # Posicionado entre Novo e Excluir
        nav_layout.addWidget(btn_delete_tpl)
        self.main_layout.addLayout(nav_layout)

        # MODO VISUALIZAÇÃO
        self.view_container = QWidget()
        view_master = QHBoxLayout(self.view_container)
        left_view = QVBoxLayout()
        self.view_to_display = QLineEdit()
        self.view_to_display.setReadOnly(True)
        self.view_cc_display = QLineEdit()
        self.view_cc_display.setReadOnly(True)

        left_view.addWidget(QLabel("<b>Para:</b>"))
        left_view.addWidget(self.view_to_display)
        left_view.addWidget(QLabel("<b>Cc:</b>"))
        left_view.addWidget(self.view_cc_display)

        self.scroll_fill = QScrollArea()
        self.scroll_fill.setWidgetResizable(True)
        self.fill_form_widget = QWidget()
        self.fill_form_layout = QFormLayout(self.fill_form_widget)
        self.scroll_fill.setWidget(self.fill_form_widget)

        self.btn_contacts_view = QPushButton("👥 Selecionar Contatos")
        self.btn_contacts_view.clicked.connect(self.open_contacts_view)
        self.btn_generate = QPushButton("🚀 GERAR NO OUTLOOK")
        self.btn_generate.setStyleSheet(
            "background-color: #2e7d32; color: white; height: 50px; font-weight: bold;"
        )
        self.btn_generate.clicked.connect(self.generate_outlook_draft)

        left_view.addWidget(QLabel("<b>Campos:</b>"))
        left_view.addWidget(self.scroll_fill, 1)
        left_view.addWidget(self.btn_contacts_view)
        left_view.addWidget(self.btn_generate)

        # Preview
        right_view = QVBoxLayout()
        self.preview_area = QFrame()
        self.preview_area.setStyleSheet(
            "background-color: white; border: 1px solid #aaa;"
        )
        prev_layout = QVBoxLayout(self.preview_area)
        self.prev_subject = QLabel("Assunto...")
        self.prev_subject.setStyleSheet(
            "font-weight: bold; font-size: 14px; border-bottom: 2px solid #eee; padding: 5px; color: #000;"
        )
        self.prev_subject.setWordWrap(True)
        self.prev_body = QTextEdit()
        self.prev_body.setReadOnly(True)
        self.prev_body.setStyleSheet(
            "border: none; font-family: Calibri; font-size: 11pt; color: #000;"
        )
        prev_layout.addWidget(self.prev_subject)
        prev_layout.addWidget(self.prev_body)
        right_view.addWidget(QLabel("<b>Preview:</b>"))
        right_view.addWidget(self.preview_area)
        view_master.addLayout(left_view, 1)
        view_master.addLayout(right_view, 1)
        self.main_layout.addWidget(self.view_container)

        # MODO EDIÇÃO
        self.edit_container = QWidget()
        edit_master = QHBoxLayout(self.edit_container)
        left_col = QVBoxLayout()
        self.in_template_name = QLineEdit()
        self.edit_subject = QLineEdit()
        self.edit_subject.textChanged.connect(self.update_live_preview)
        self.edit_body = QTextEdit()
        self.edit_body.textChanged.connect(self.update_live_preview)
        self.edit_to_display = QLineEdit()
        self.edit_to_display.setReadOnly(True)
        self.edit_cc_display = QLineEdit()
        self.edit_cc_display.setReadOnly(True)
        btn_fixed_contacts = QPushButton("👥 Destinatários Fixos")
        btn_fixed_contacts.clicked.connect(self.open_fixed_contacts)

        left_col.addWidget(QLabel("<b>Nome do Template:</b>"))
        left_col.addWidget(self.in_template_name)
        left_col.addWidget(QLabel("<b>Destinatários Fixos:</b>"))
        left_col.addWidget(self.edit_to_display)
        left_col.addWidget(self.edit_cc_display)
        left_col.addWidget(btn_fixed_contacts)
        left_col.addWidget(QLabel("<b>Assunto:</b>"))
        left_col.addWidget(self.edit_subject)
        left_col.addWidget(QLabel("<b>Corpo:</b>"))
        left_col.addWidget(self.edit_body)

        btn_save = QPushButton("💾 Salvar")
        btn_save.setStyleSheet("background-color: #1565c0; color: white; height: 40px;")
        btn_save.clicked.connect(self.save_and_back)
        left_col.addWidget(btn_save)

        # Coluna Variáveis
        right_col = QVBoxLayout()
        self.ph_list_widget = QListWidget()
        self.ph_list_widget.itemClicked.connect(self.load_ph_config)
        ph_form = QFrame()
        ph_l = QVBoxLayout(ph_form)
        self.in_ph_name = QLineEdit()
        self.rb_list, self.rb_text = QRadioButton("Lista"), QRadioButton("Texto")
        self.rb_list.setChecked(True)
        self.check_save = QCheckBox("Histórico")
        self.check_save.setChecked(True)
        btn_ph_action = QHBoxLayout()
        b_save_ph, b_ins_ph = QPushButton("Salvar Config"), QPushButton("Inserir {{ }}")
        b_save_ph.clicked.connect(self.save_ph_config)
        b_ins_ph.clicked.connect(self.insert_ph_tag)
        btn_ph_action.addWidget(b_save_ph)
        btn_ph_action.addWidget(b_ins_ph)
        ph_l.addWidget(QLabel("ID da Variável:"))
        ph_l.addWidget(self.in_ph_name)
        type_box = QHBoxLayout()
        type_box.addWidget(self.rb_text)
        type_box.addWidget(self.rb_list)
        ph_l.addLayout(type_box)
        ph_l.addWidget(self.check_save)
        ph_l.addLayout(btn_ph_action)

        right_col.addWidget(QLabel("<b>Variáveis Disponíveis:</b>"))
        right_col.addWidget(self.ph_list_widget)
        b_del = QPushButton("Remover Selecionada")
        b_del.clicked.connect(self.delete_ph_config)
        right_col.addWidget(b_del)
        right_col.addWidget(ph_form)

        edit_master.addLayout(left_col, 2)
        edit_master.addLayout(right_col, 1)
        self.main_layout.addWidget(self.edit_container)
        self.edit_container.hide()
        self.setCentralWidget(self.main_widget)

    def delete_current_template(self):
        name = self.combo_templates.currentText()
        if not name:
            return
        reply = QMessageBox.question(
            self,
            "Confirmar Exclusão",
            f"Excluir template '{name}'?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if reply == QMessageBox.Yes:
            if name in self.db["templates"]:
                del self.db["templates"][name]
                self.save_data()
                index = self.combo_templates.findText(name)
                self.combo_templates.removeItem(index)
                if self.combo_templates.count() > 0:
                    self.load_template(self.combo_templates.currentText())
                else:
                    self.clear_for_new()
                    self.view_container.hide()
                    self.edit_container.show()

    def insert_ph_tag(self, tag=None):
        if not tag:
            tag = self.in_ph_name.text().strip().lower().replace(" ", "_")
        if tag:
            text_tag = "{{ " + tag + " }}"
            t = self.last_text_widget if self.last_text_widget else self.edit_body
            if isinstance(t, QLineEdit):
                t.insert(text_tag)
            else:
                t.insertPlainText(text_tag)
            t.setFocus()

    def load_template(self, name):
        if name in self.db["templates"]:
            tpl = self.db["templates"][name]
            self.in_template_name.setText(name)
            self.edit_subject.setText(tpl.get("subject", ""))
            self.edit_body.setPlainText(tpl.get("body", ""))
            self.current_fixed_to, self.current_fixed_cc = (
                tpl.get("fixed_to", []),
                tpl.get("fixed_cc", []),
            )
            self.temp_to, self.temp_cc = None, None
            self.setup_fill_interface(tpl)
            self.update_contact_displays()
            self.edit_container.hide()
            self.view_container.show()
            self.update_live_preview()

    def save_and_back(self):
        name = self.in_template_name.text().strip()
        if name:
            if name not in self.db["templates"]:
                self.db["templates"][name] = {"ph_configs": {}}
            self.db["templates"][name].update(
                {
                    "subject": self.edit_subject.text(),
                    "body": self.edit_body.toPlainText(),
                    "fixed_to": self.current_fixed_to,
                    "fixed_cc": self.current_fixed_cc,
                }
            )
            self.save_data()
            if self.combo_templates.findText(name) == -1:
                self.combo_templates.addItem(name)
            self.combo_templates.setCurrentText(name)
            self.load_template(name)

    def generate_outlook_draft(self):
        tpl_name = self.combo_templates.currentText()
        if not tpl_name:
            return
        data = {ph: combo.currentText() for ph, combo in self.current_inputs.items()}
        data["saudacao"] = self.get_current_greeting()
        data["nome_contato"] = self.get_recipient_names_string()
        tpl_data = self.db["templates"][tpl_name]
        final_to = (
            self.temp_to if self.temp_to is not None else tpl_data.get("fixed_to", [])
        )
        final_cc = (
            self.temp_cc if self.temp_cc is not None else tpl_data.get("fixed_cc", [])
        )
        try:
            sub = Template(self.edit_subject.text()).render(data)
            body = (
                Template(self.edit_body.toPlainText())
                .render(data)
                .replace("\n", "<br>")
            )
            outlook = win32.Dispatch("outlook.application")
            mail = outlook.CreateItem(0)
            mail.To = "; ".join(list(set(final_to)))
            mail.CC = "; ".join(list(set(final_cc)))
            mail.Subject = sub
            mail.HTMLBody = (
                f"<html><body style='font-family: Calibri;'>{body}</body></html>"
            )
            mail.Display()
        except Exception as e:
            QMessageBox.critical(self, "Erro", str(e))

    def switch_to_edit(self):
        self.view_container.hide()
        self.edit_container.show()
        self.refresh_ph_list()

    def save_ph_config(self):
        ph, tpl = (
            self.in_ph_name.text().strip().lower().replace(" ", "_"),
            self.in_template_name.text().strip(),
        )
        if ph and tpl:
            if tpl not in self.db["templates"]:
                self.db["templates"][tpl] = {"ph_configs": {}}
            self.db["templates"][tpl]["ph_configs"][ph] = {
                "type": "list" if self.rb_list.isChecked() else "text",
                "save": self.check_save.isChecked(),
            }
            self.save_data()
            self.refresh_ph_list()

    def delete_ph_config(self):
        item = self.ph_list_widget.currentItem()
        if item and "[GLOBAL]" not in item.text():
            ph, tpl = item.text().split(" ")[0], self.in_template_name.text()
            if ph in self.db["templates"].get(tpl, {}).get("ph_configs", {}):
                del self.db["templates"][tpl]["ph_configs"][ph]
                self.save_data()
                self.refresh_ph_list()

    def load_ph_config(self, item):
        if "[GLOBAL]" in item.text():
            tag = item.text().split(" ")[0]
            self.insert_ph_tag(tag)
            return
        ph = item.text().split(" ")[0]
        cfg = (
            self.db["templates"]
            .get(self.in_template_name.text(), {})
            .get("ph_configs", {})
            .get(ph)
        )
        if cfg:
            self.in_ph_name.setText(ph)
            self.rb_list.setChecked(cfg["type"] == "list")
            self.rb_text.setChecked(cfg["type"] == "text")
            self.check_save.setChecked(cfg["save"])

    def refresh_ph_list(self):
        self.ph_list_widget.clear()
        self.ph_list_widget.addItem("saudacao [GLOBAL]")
        self.ph_list_widget.addItem("nome_contato [GLOBAL]")
        configs = (
            self.db["templates"]
            .get(self.in_template_name.text(), {})
            .get("ph_configs", {})
        )
        for ph, cfg in configs.items():
            self.ph_list_widget.addItem(
                f"{ph} [{'L' if cfg['type'] == 'list' else 'T'}]"
            )

    def setup_fill_interface(self, data):
        while self.fill_form_layout.count():
            it = self.fill_form_layout.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        self.current_inputs = {}
        full_text = data.get("subject", "") + " " + data.get("body", "")
        placeholders = list(set(re.findall(r"\{\{\s*(\w+)\s*\}\}", full_text)))
        for ph in sorted(placeholders):
            if ph in ["saudacao", "nome_contato"]:
                continue
            cfg = data.get("ph_configs", {}).get(ph, {"type": "list", "save": True})
            combo = QComboBox()
            combo.setEditable(True)
            if cfg["save"] and ph in self.db["presets"]:
                combo.addItems(self.db["presets"][ph])
                if cfg["type"] == "text":
                    combo.setCurrentText(self.db["presets"][ph][-1])
                else:
                    combo.setCurrentIndex(-1)
            combo.editTextChanged.connect(self.update_live_preview)
            self.current_inputs[ph] = combo
            self.fill_form_layout.addRow(ph.replace("_", " ").capitalize() + ":", combo)
        self.update_live_preview()

    def update_live_preview(self):
        data = {ph: combo.currentText() for ph, combo in self.current_inputs.items()}
        data["saudacao"] = self.get_current_greeting()
        data["nome_contato"] = self.get_recipient_names_string()
        r_sub, r_body = self.edit_subject.text(), self.edit_body.toPlainText()
        try:
            p_sub, p_body = Template(r_sub).render(data), Template(r_body).render(data)
            self.prev_subject.setText(f"Assunto: {p_sub if p_sub.strip() else r_sub}")
            self.prev_body.setPlainText(p_body if p_body.strip() else r_body)
        except:
            self.prev_subject.setText(f"Assunto: {r_sub}")
            self.prev_body.setPlainText(r_body)

    def update_contact_displays(self):
        c = ContactManager.load_contacts()

        def res(lst):
            return ", ".join(
                [next((x.name for x in c if x.email == e), e) for e in lst]
            )

        self.edit_to_display.setText(res(self.current_fixed_to))
        self.edit_cc_display.setText(res(self.current_fixed_cc))
        t_to = self.temp_to if self.temp_to is not None else self.current_fixed_to
        t_cc = self.temp_cc if self.temp_cc is not None else self.current_fixed_cc
        self.view_to_display.setText(res(t_to))
        self.view_cc_display.setText(res(t_cc))
        self.update_live_preview()

    def open_fixed_contacts(self):
        d = RecipientSelector(self, self.current_fixed_to, self.current_fixed_cc)
        if d.exec():
            self.current_fixed_to, self.current_fixed_cc = d.get_results()
            self.update_contact_displays()

    def open_contacts_view(self):
        tpl = self.db["templates"].get(self.combo_templates.currentText(), {})
        d = RecipientSelector(
            self,
            self.temp_to if self.temp_to is not None else tpl.get("fixed_to", []),
            self.temp_cc if self.temp_cc is not None else tpl.get("fixed_cc", []),
        )
        if d.exec():
            self.temp_to, self.temp_cc = d.get_results()
            self.update_contact_displays()

    def clear_for_new(self):
        self.in_template_name.clear()
        self.edit_subject.clear()
        self.edit_body.clear()
        self.current_fixed_to, self.current_fixed_cc = [], []
        self.temp_to = self.temp_cc = None
        self.update_contact_displays()
        self.view_container.hide()
        self.edit_container.show()
        self.update_live_preview()


if __name__ == "__main__":
    myappid = f'{DOMINIMO.lower()}.{APP_TITLE.replace(" ", "").lower()}.{VERSION.lower()}'
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    w = EmailTemplateApp()
    w.show()
    sys.exit(app.exec())
