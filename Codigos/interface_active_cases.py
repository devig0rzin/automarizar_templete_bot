"""Interface Active Cases Automation para processamento de Active Cases BOT."""

from __future__ import annotations

import argparse
import math
import os
import shutil
import sys
from pathlib import Path

from PyQt5.QtCore import QObject, QRectF, QThread, QTimer, Qt, pyqtSignal
from PyQt5.QtGui import QBrush, QColor, QFont, QIcon, QPainter, QPen, QPixmap
from PyQt5.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGraphicsDropShadowEffect,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

import auth_store
import automatizar_template_bot as engine


INK = "#111B25"
MUTED = "#586976"
CANVAS = "#F1F5F5"
PAPER = "#FFFFFD"
LINE = "#D9E2E3"
DEEP = "#111B25"
DEEP_SOFT = "#1C2C38"
ACCENT = "#258C99"
ACCENT_BRIGHT = "#75C5C8"
ACCENT_WASH = "#E4F0F1"
DANGER = "#BD554A"
DANGER_WASH = "#F8E9E7"
SUCCESS = "#237A67"
SUCCESS_WASH = "#E5F1ED"
ASSETS = Path(__file__).resolve().parent / "assets"
LOGO = ASSETS / "company_logo.png"
LOGO_ICON = ASSETS / "company_logo.ico"
ICON = LOGO_ICON if LOGO_ICON.exists() else LOGO if LOGO.exists() else ASSETS / "app.ico"

STYLE = f"""
QWidget {{
    background: {CANVAS};
    color: {INK};
    font-family: "Outfit", "Segoe UI";
    font-size: 10pt;
}}
QLabel {{
    background: transparent;
    color: {INK};
}}
QLabel#brand {{
    color: {PAPER};
    font-size: 16pt;
    font-weight: 700;
}}
QLabel#brandAccent {{
    color: {ACCENT_BRIGHT};
    font-size: 16pt;
    font-weight: 700;
}}
QLabel#eyebrow {{
    color: {ACCENT};
    font-size: 9pt;
    font-weight: 700;
    letter-spacing: 2px;
}}
QFrame#nav QLabel#eyebrow {{
    color: {ACCENT_BRIGHT};
}}
QLabel#heading {{
    color: {INK};
    font-size: 27pt;
    font-weight: 600;
}}
QLabel#whiteHeading {{
    color: {PAPER};
    font-size: 30pt;
    font-weight: 600;
}}
QLabel#section {{
    color: {INK};
    font-size: 14pt;
    font-weight: 600;
}}
QLabel#body {{
    color: {MUTED};
}}
QLabel#navBody {{
    color: #AAB7BA;
}}
QLabel#meta {{
    color: {MUTED};
    font-size: 9pt;
    font-weight: 600;
}}
QFrame#nav {{
    background: {DEEP};
}}
QFrame#paper {{
    background: {PAPER};
    border: 1px solid {LINE};
    border-radius: 15px;
}}
QFrame#sideCard {{
    background: rgba(28, 44, 56, 0.72);
    border: 1px solid rgba(117, 197, 200, 0.16);
    border-radius: 12px;
}}
QFrame#sideMini {{
    background: rgba(255, 255, 255, 0.035);
    border: 1px solid rgba(117, 197, 200, 0.11);
    border-radius: 8px;
}}
QFrame#dropzone {{
    background: #F8FBFA;
    border: 1px dashed #B6D1D4;
    border-radius: 12px;
}}
QFrame#statusIdle {{
    background: #F7FAFA;
    border: 1px solid {LINE};
    border-radius: 10px;
}}
QFrame#statusSuccess {{
    background: {SUCCESS_WASH};
    border: 1px solid #B9D9D0;
    border-radius: 10px;
}}
QFrame#statusError {{
    background: {DANGER_WASH};
    border: 1px solid #EAC1BC;
    border-radius: 10px;
}}
QLineEdit {{
    background: white;
    color: {INK};
    border: 1px solid {LINE};
    border-radius: 8px;
    padding: 14px 14px;
    min-height: 25px;
}}
QLineEdit:focus {{
    border: 1px solid {ACCENT};
}}
QPushButton {{
    background: {ACCENT};
    color: white;
    border: none;
    border-radius: 8px;
    padding: 12px 20px;
    font-weight: 600;
}}
QPushButton:hover {{
    background: #197986;
    border: 1px solid rgba(255,255,255,0.10);
}}
QPushButton:pressed {{
    background: #166B76;
    padding-top: 13px;
    padding-bottom: 11px;
}}
QPushButton:disabled {{
    background: #E0E7E8;
    color: #6B7C84;
    border: 1px solid #D2DCDD;
}}
QPushButton#secondary {{
    color: {INK};
    background: white;
    border: 1px solid {LINE};
}}
QPushButton#secondary:hover {{
    border: 1px solid #B7D3D6;
    background: #F7FBFB;
    color: {ACCENT};
}}
QPushButton#secondary:pressed {{
    background: #EDF5F5;
}}
QPushButton#tertiary {{
    color: {ACCENT};
    background: transparent;
    border: none;
    padding-left: 10px;
    padding-right: 10px;
}}
QPushButton#tertiary:hover {{
    background: {ACCENT_WASH};
}}
QPushButton#tertiary:pressed {{
    background: #D8EBED;
}}
QPushButton#navActive {{
    color: #D9E1E1;
    background: {DEEP_SOFT};
    border: none;
    border-left: 3px solid {ACCENT_BRIGHT};
    text-align: left;
    padding-left: 16px;
}}
QPushButton#navAction {{
    color: #D9E1E1;
    background: transparent;
    border: 1px solid rgba(117,197,200,0.18);
}}
QPushButton#navAction:hover {{
    background: {DEEP_SOFT};
    border: 1px solid rgba(117,197,200,0.34);
}}
QPushButton#danger {{
    color: {DANGER};
    background: white;
    border: 1px solid #EAC1BC;
}}
QListWidget {{
    background: #F8FBFA;
    border: 1px solid {LINE};
    border-radius: 8px;
    padding: 6px;
}}
QListWidget::item {{
    padding: 10px;
    border-radius: 6px;
}}
QListWidget::item:selected {{
    background: {ACCENT_WASH};
    color: {INK};
}}
QProgressBar {{
    border: none;
    background: #DCE7E8;
    border-radius: 3px;
    height: 6px;
}}
QProgressBar::chunk {{
    background: {ACCENT};
    border-radius: 3px;
}}
"""


def lbl(text: str, name: str = "body") -> QLabel:
    result = QLabel(text)
    result.setObjectName(name)
    result.setWordWrap(True)
    return result


def vector_icon(name: str) -> QIcon:
    return QIcon(str(ASSETS / name))


def add_brand(layout: QVBoxLayout, width: int) -> None:
    if LOGO.exists():
        logo = QLabel()
        pixmap = QPixmap(str(LOGO))
        if not pixmap.isNull():
            logo.setPixmap(pixmap.scaledToWidth(width, Qt.SmoothTransformation))
            logo.setFixedWidth(width + 8)
            logo.setStyleSheet("background: transparent;")
            layout.addWidget(logo, alignment=Qt.AlignLeft)
            return
    mark = QHBoxLayout()
    mark.setSpacing(3)
    mark.addWidget(lbl("Active", "brand"))
    mark.addWidget(lbl("Bot", "brandAccent"))
    mark.addStretch()
    layout.addLayout(mark)


def apply_card_shadow(frame: QFrame) -> None:
    shadow = QGraphicsDropShadowEffect(frame)
    shadow.setBlurRadius(22)
    shadow.setOffset(0, 8)
    shadow.setColor(QColor(17, 27, 37, 18))
    frame.setGraphicsEffect(shadow)


class SidebarCodeAnimation(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.lines = (
            "<html lang=\"pt-BR\">",
            "  <body data-flow=\"active-cases\">",
            "    <source file=\"active_cases.xlsx\" />",
            "    <filter department=\"BOT\" />",
            "    <template name=\"active_cases_template\" />",
            "  </body>",
            "</html>",
        )
        self.tick = 34
        self.total_chars = sum(len(line) + 1 for line in self.lines)
        self.setFixedHeight(154)
        self.timer = QTimer(self)
        self.timer.setInterval(55)
        self.timer.timeout.connect(self._advance)
        self.timer.start()

    def _advance(self) -> None:
        self.tick = (self.tick + 1) % 210
        self.update()

    def _visible_chars(self) -> int:
        if self.tick < 105:
            return min(self.total_chars, int(self.total_chars * (self.tick / 105)))
        if self.tick < 142:
            return self.total_chars
        return max(0, int(self.total_chars * (1 - ((self.tick - 142) / 68))))

    def paintEvent(self, event) -> None:
        del event
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        rect = QRectF(0.5, 0.5, self.width() - 1, self.height() - 1)
        painter.setPen(QPen(QColor(117, 197, 200, 32), 1))
        painter.setBrush(QBrush(QColor(28, 44, 56, 150)))
        painter.drawRoundedRect(rect, 12, 12)

        painter.setPen(Qt.NoPen)
        for index, color in enumerate((QColor(117, 197, 200, 210), QColor(37, 140, 153, 160), QColor(170, 183, 186, 120))):
            painter.setBrush(color)
            painter.drawEllipse(14 + index * 13, 13, 5, 5)

        painter.setFont(QFont("Segoe UI", 7, QFont.DemiBold))
        painter.setPen(QColor(170, 183, 186, 135))
        painter.drawText(QRectF(52, 8, self.width() - 70, 16), Qt.AlignVCenter, "active_cases.html")

        painter.setFont(QFont("Consolas", 8))
        remaining = self._visible_chars()
        cursor_x = 17
        cursor_y = 38
        for index, text in enumerate(self.lines):
            if remaining <= 0:
                break
            visible_text = text[: max(0, min(len(text), remaining))]
            remaining -= len(visible_text) + 1
            alpha = 120 + int(70 * math.sin((self.tick + index * 5) / 12) ** 2)
            color = QColor(170, 183, 186, alpha)
            if any(token in visible_text for token in ("filter", "template", "BOT")):
                color = QColor(117, 197, 200, min(alpha + 45, 230))
            y = 40 + index * 15
            painter.setPen(color)
            painter.drawText(16, y, visible_text)
            cursor_x = 16 + painter.fontMetrics().horizontalAdvance(visible_text)
            cursor_y = y

        cursor_on = (self.tick // 3) % 2 == 0
        painter.setPen(QPen(QColor(117, 197, 200, 220 if cursor_on else 40), 2))
        painter.drawLine(cursor_x + 3, cursor_y - 10, cursor_x + 3, cursor_y + 2)
        painter.setPen(QPen(QColor(37, 140, 153, 120), 1))
        for x in range(18, self.width() - 18, 38):
            painter.drawPoint(x, self.height() - 18)


class SidebarPipelineAnimation(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.tick = 0
        self.labels = ("Entrada", "BOT", "Saída")
        self.setFixedHeight(136)
        self.timer = QTimer(self)
        self.timer.setInterval(60)
        self.timer.timeout.connect(self._advance)
        self.timer.start()

    def _advance(self) -> None:
        self.tick = (self.tick + 1) % 220
        self.update()

    def paintEvent(self, event) -> None:
        del event
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        rect = QRectF(0.5, 0.5, self.width() - 1, self.height() - 1)
        painter.setPen(QPen(QColor(117, 197, 200, 28), 1))
        painter.setBrush(QBrush(QColor(28, 44, 56, 118)))
        painter.drawRoundedRect(rect, 12, 12)

        track_y = 94
        left = 28
        right = self.width() - 28
        painter.setPen(QPen(QColor(117, 197, 200, 82), 2))
        painter.drawLine(left, track_y, right, track_y)
        painter.setPen(QPen(QColor(37, 140, 153, 70), 1))
        for x in range(left + 12, right, 24):
            painter.drawLine(x, track_y - 6, x + 8, track_y - 6)

        progress = (self.tick % 180) / 180
        robot_x = left + (right - left) * progress
        bob = math.sin(self.tick / 5) * 3
        leg = math.sin(self.tick / 4) * 6
        robot_y = 54 + bob

        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(QColor(117, 197, 200, 42)))
        painter.drawEllipse(int(robot_x - 21), int(track_y - 7), 42, 10)

        painter.setPen(QPen(QColor(117, 197, 200, 170), 1.3))
        painter.setBrush(QBrush(QColor(17, 27, 37)))
        painter.drawRoundedRect(QRectF(robot_x - 14, robot_y - 22, 28, 20), 7, 7)
        painter.drawRoundedRect(QRectF(robot_x - 11, robot_y + 1, 22, 22), 6, 6)
        painter.drawLine(int(robot_x), int(robot_y - 22), int(robot_x), int(robot_y - 30))
        painter.setBrush(QBrush(QColor(117, 197, 200, 210)))
        painter.drawEllipse(int(robot_x - 3), int(robot_y - 34), 6, 6)
        painter.setBrush(QBrush(QColor(117, 197, 200, 230)))
        painter.drawEllipse(int(robot_x - 7), int(robot_y - 15), 4, 4)
        painter.drawEllipse(int(robot_x + 3), int(robot_y - 15), 4, 4)

        painter.setPen(QPen(QColor(117, 197, 200, 150), 2))
        painter.drawLine(int(robot_x - 9), int(robot_y + 22), int(robot_x - 16 - leg), int(track_y - 2))
        painter.drawLine(int(robot_x + 9), int(robot_y + 22), int(robot_x + 16 + leg), int(track_y - 2))
        painter.drawLine(int(robot_x - 11), int(robot_y + 7), int(robot_x - 20), int(robot_y + 14 - leg / 2))
        painter.drawLine(int(robot_x + 11), int(robot_y + 7), int(robot_x + 20), int(robot_y + 14 + leg / 2))

        painter.setFont(QFont("Segoe UI", 8, QFont.DemiBold))
        for x, label in ((left, "Entrada"), (self.width() // 2, "BOT"), (right, "Saída")):
            active_alpha = 210 if abs(robot_x - x) < 24 else 105
            painter.setPen(Qt.NoPen)
            painter.setBrush(QBrush(QColor(37, 140, 153, active_alpha)))
            painter.drawEllipse(x - 4, track_y - 4, 8, 8)
            painter.setPen(QColor(170, 183, 186, 150))
            painter.drawText(QRectF(x - 35, track_y + 13, 70, 18), Qt.AlignCenter, label)


class ProcessingWorker(QObject):
    finished = pyqtSignal(dict)
    failed = pyqtSignal(str)

    def __init__(self, path: Path) -> None:
        super().__init__()
        self.path = path

    def run(self) -> None:
        try:
            self.finished.emit(engine.processar(self.path, "BOT"))
        except Exception as error:
            self.failed.emit(str(error))


class LoginView(QWidget):
    authenticated = pyqtSignal(dict)

    def __init__(self) -> None:
        super().__init__()
        self._build()

    def _brand(self, layout: QVBoxLayout) -> None:
        add_brand(layout, 118)

    def _build(self) -> None:
        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        nav = QFrame()
        nav.setObjectName("nav")
        nav.setFixedWidth(370)
        side = QVBoxLayout(nav)
        side.setContentsMargins(38, 38, 38, 38)
        self._brand(side)
        side.addSpacing(90)
        side.addWidget(lbl("BOT AUTOMATION  /  AUTOMAÇÃO", "eyebrow"))
        side.addSpacing(18)
        side.addWidget(lbl("Processamento\nActive Cases", "whiteHeading"))
        side.addSpacing(16)
        copy = lbl("Prepare bases operacionais com segurança, padronização e rastreabilidade.", "navBody")
        copy.setMaximumWidth(270)
        side.addWidget(copy)
        side.addSpacing(20)
        side.addWidget(SidebarCodeAnimation())
        side.addStretch()
        side.addWidget(lbl("FLUXO INTERNO", "eyebrow"))
        side.addSpacing(8)
        owner = lbl("Workflow Owner", "whiteHeading")
        owner.setStyleSheet("font-size: 16pt; font-weight: 600;")
        side.addWidget(owner)
        side.addWidget(lbl("BOT Operations", "navBody"))

        center = QWidget()
        content = QVBoxLayout(center)
        content.setContentsMargins(80, 60, 80, 60)
        content.addStretch()
        card = QFrame()
        card.setObjectName("paper")
        apply_card_shadow(card)
        card.setMaximumWidth(455)
        form = QVBoxLayout(card)
        form.setContentsMargins(42, 38, 42, 38)
        form.setSpacing(0)
        form.addWidget(lbl("ACESSO SEGURO", "eyebrow"))
        form.addSpacing(16)
        form.addWidget(lbl("Acesso ao Sistema", "heading"))
        form.addSpacing(8)
        form.addWidget(lbl("Utilize seu login individual para processar arquivos Active Cases."))
        form.addSpacing(29)
        form.addWidget(lbl("Usuário", "meta"))
        form.addSpacing(7)
        self.username = QLineEdit()
        self.username.setPlaceholderText("ex.: admin")
        form.addWidget(self.username)
        form.addSpacing(16)
        form.addWidget(lbl("Senha", "meta"))
        form.addSpacing(7)
        self.password = QLineEdit()
        self.password.setEchoMode(QLineEdit.Password)
        self.password.setPlaceholderText("Digite sua senha")
        self.password.returnPressed.connect(self._authenticate)
        form.addWidget(self.password)
        self.error = QLabel("")
        self.error.setStyleSheet(f"color: {DANGER}; padding-top: 9px;")
        self.error.setMinimumHeight(36)
        form.addWidget(self.error)
        enter = QPushButton("Entrar")
        enter.setIcon(vector_icon("arrow-light.svg"))
        enter.clicked.connect(self._authenticate)
        form.addWidget(enter)
        form.addSpacing(22)
        form.addWidget(lbl("Credenciais individuais e acesso rastreável.", "meta"))
        content.addWidget(card, alignment=Qt.AlignHCenter)
        content.addStretch()
        root.addWidget(nav)
        root.addWidget(center, 1)
        self.username.setFocus()

    def reset(self) -> None:
        self.username.clear()
        self.password.clear()
        self.error.clear()
        self.username.setFocus()

    def _authenticate(self) -> None:
        user = auth_store.authenticate(self.username.text(), self.password.text())
        if not user:
            self.error.setText("Usuário ou senha inválidos.")
            self.password.clear()
            self.password.setFocus()
            return
        self.error.clear()
        self.authenticated.emit(user)


class AccessManagerDialog(QDialog):
    def __init__(self, current_user: dict, parent=None) -> None:
        super().__init__(parent)
        self.current_user = current_user
        self.setWindowTitle("Active Cases Automation | Gerenciar acessos")
        self.setMinimumSize(780, 520)
        self._build()
        self.reload()

    def _build(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(28, 25, 28, 25)
        layout.setSpacing(18)
        layout.addWidget(lbl("GERENCIAR ACESSOS", "eyebrow"))
        layout.addWidget(lbl("Usuários autorizados", "heading"))
        layout.addWidget(lbl("Cadastre estagiários, redefina senhas e encerre acessos quando necessário."))

        columns = QHBoxLayout()
        columns.setSpacing(20)
        self.users = QListWidget()
        self.users.currentRowChanged.connect(self.selection_changed)
        columns.addWidget(self.users, 4)

        form_card = QFrame()
        form_card.setObjectName("paper")
        form = QVBoxLayout(form_card)
        form.setContentsMargins(22, 20, 22, 20)
        form.addWidget(lbl("NOVO ACESSO", "eyebrow"))
        self.new_name = QLineEdit()
        self.new_name.setPlaceholderText("Nome completo")
        self.new_login = QLineEdit()
        self.new_login.setPlaceholderText("login, ex.: maria_silva")
        self.new_password = QLineEdit()
        self.new_password.setEchoMode(QLineEdit.Password)
        self.new_password.setPlaceholderText("Senha inicial")
        self.new_admin = QCheckBox("Administrador")
        for field in (self.new_name, self.new_login, self.new_password, self.new_admin):
            form.addWidget(field)
        add = QPushButton("Cadastrar usuário")
        add.clicked.connect(self.add_user)
        form.addWidget(add)
        form.addSpacing(18)
        form.addWidget(lbl("USUÁRIO SELECIONADO", "eyebrow"))
        self.selected_info = lbl("Selecione um usuário na lista.")
        form.addWidget(self.selected_info)
        self.reset_password_input = QLineEdit()
        self.reset_password_input.setEchoMode(QLineEdit.Password)
        self.reset_password_input.setPlaceholderText("Nova senha")
        form.addWidget(self.reset_password_input)
        reset = QPushButton("Redefinir senha")
        reset.setObjectName("secondary")
        reset.clicked.connect(self.reset_password)
        form.addWidget(reset)
        self.toggle_button = QPushButton("Desativar acesso")
        self.toggle_button.setObjectName("danger")
        self.toggle_button.clicked.connect(self.toggle_access)
        form.addWidget(self.toggle_button)
        columns.addWidget(form_card, 5)
        layout.addLayout(columns, 1)
        close = QPushButton("Fechar")
        close.setObjectName("secondary")
        close.clicked.connect(self.accept)
        layout.addWidget(close, alignment=Qt.AlignRight)

    def reload(self) -> None:
        self.records = auth_store.list_users()
        self.users.clear()
        for user in self.records:
            state = "Ativo" if user.get("active", True) else "Desativado"
            self.users.addItem(f"{user['display_name']}  |  {user['username']}  |  {state}")
        if self.records:
            self.users.setCurrentRow(0)

    def selected(self) -> dict | None:
        row = self.users.currentRow()
        return self.records[row] if 0 <= row < len(self.records) else None

    def selection_changed(self) -> None:
        user = self.selected()
        if not user:
            return
        self.selected_info.setText(f"{user['display_name']} ({user['username']})\nPerfil: {user['role']}")
        active = user.get("active", True)
        self.toggle_button.setText("Desativar acesso" if active else "Reativar acesso")
        self.toggle_button.setEnabled(user["username"] != self.current_user["username"])

    def add_user(self) -> None:
        try:
            auth_store.add_user(
                self.new_login.text(),
                self.new_name.text(),
                self.new_password.text(),
                self.new_admin.isChecked(),
            )
        except ValueError as error:
            QMessageBox.warning(self, "Cadastro não realizado", str(error))
            return
        self.new_name.clear()
        self.new_login.clear()
        self.new_password.clear()
        self.new_admin.setChecked(False)
        self.reload()
        QMessageBox.information(self, "Acesso criado", "Usuário cadastrado com sucesso.")

    def reset_password(self) -> None:
        user = self.selected()
        if not user:
            return
        try:
            auth_store.reset_password(user["username"], self.reset_password_input.text())
        except ValueError as error:
            QMessageBox.warning(self, "Senha não alterada", str(error))
            return
        self.reset_password_input.clear()
        QMessageBox.information(self, "Senha atualizada", "Nova senha registrada com sucesso.")

    def toggle_access(self) -> None:
        user = self.selected()
        if not user or user["username"] == self.current_user["username"]:
            return
        auth_store.set_active(user["username"], not user.get("active", True))
        self.reload()


class OperationsView(QWidget):
    logout_requested = pyqtSignal()

    def __init__(self) -> None:
        super().__init__()
        self.user: dict | None = None
        self.file: Path | None = None
        self.last_output: Path | None = None
        self.thread: QThread | None = None
        self.worker: ProcessingWorker | None = None
        self._build()

    def _build(self) -> None:
        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        nav = QFrame()
        nav.setObjectName("nav")
        nav.setFixedWidth(272)
        nav_layout = QVBoxLayout(nav)
        nav_layout.setContentsMargins(26, 30, 26, 28)
        add_brand(nav_layout, 110)
        nav_layout.addSpacing(42)
        nav_layout.addWidget(lbl("OPERAÇÃO", "eyebrow"))
        nav_layout.addSpacing(12)
        active = QPushButton("Active Cases BOT")
        active.setObjectName("navActive")
        active.setFocusPolicy(Qt.NoFocus)
        nav_layout.addWidget(active)
        nav_layout.addSpacing(24)
        flow = QFrame()
        flow.setObjectName("sideCard")
        flow_layout = QVBoxLayout(flow)
        flow_layout.setContentsMargins(14, 13, 14, 13)
        flow_layout.setSpacing(8)
        flow_layout.addWidget(lbl("ECONOMIZAR TEMPO É AQUI", "eyebrow"))
        flow_copy = lbl("Automação simples para transformar bases Active Cases em entregas prontas, sem retrabalho manual.", "navBody")
        flow_copy.setStyleSheet("line-height: 150%;")
        flow_layout.addWidget(flow_copy)
        nav_layout.addWidget(flow)
        nav_layout.addSpacing(18)
        nav_layout.addWidget(SidebarPipelineAnimation())
        nav_layout.addStretch()
        self.nav_user = lbl("", "navBody")
        nav_layout.addWidget(lbl("USUÁRIO ATUAL", "eyebrow"))
        nav_layout.addSpacing(8)
        nav_layout.addWidget(self.nav_user)
        logout = QPushButton("Encerrar sessão")
        logout.setObjectName("navAction")
        logout.setIcon(vector_icon("logout-light.svg"))
        logout.setFocusPolicy(Qt.NoFocus)
        logout.clicked.connect(self.logout_requested.emit)
        nav_layout.addSpacing(16)
        nav_layout.addWidget(logout)

        main = QWidget()
        page = QVBoxLayout(main)
        page.setContentsMargins(36, 29, 36, 28)
        page.setSpacing(20)
        header = QHBoxLayout()
        titles = QVBoxLayout()
        titles.addWidget(lbl("BOT AUTOMATION  /  ACTIVE CASES", "eyebrow"))
        titles.addSpacing(5)
        titles.addWidget(lbl("Processamento diário", "heading"))
        titles.addWidget(lbl("Prepare o arquivo final com segurança usando o template oficial Active Cases Automation."))
        header.addLayout(titles)
        header.addStretch()
        self.admin_button = QPushButton("Gerenciar acessos")
        self.admin_button.setObjectName("secondary")
        self.admin_button.setIcon(vector_icon("users.svg"))
        self.admin_button.clicked.connect(self.manage_access)
        header.addWidget(self.admin_button)
        page.addLayout(header)

        content = QHBoxLayout()
        content.setSpacing(17)
        card = QFrame()
        card.setObjectName("paper")
        apply_card_shadow(card)
        process = QVBoxLayout(card)
        process.setContentsMargins(28, 25, 28, 26)
        process.setSpacing(0)
        process.addWidget(lbl("PREPARAR ENTREGA", "eyebrow"))
        process.addSpacing(13)
        process.addWidget(lbl("Arquivo de origem", "section"))
        process.addSpacing(7)
        process.addWidget(lbl("Selecione a base exportada do ANT ou utilize o arquivo disponível na pasta Entrada."))
        process.addSpacing(20)
        dropzone = QFrame()
        dropzone.setObjectName("dropzone")
        drop = QVBoxLayout(dropzone)
        drop.setContentsMargins(23, 22, 23, 22)
        drop.addWidget(lbl("ARQUIVO ACTIVE CASES  /  XLSX", "eyebrow"))
        self.file_name = lbl("Nenhum arquivo selecionado", "section")
        drop.addWidget(self.file_name)
        self.file_detail = lbl("A base será validada antes do processamento.")
        drop.addWidget(self.file_detail)
        drop.addSpacing(10)
        choose_row = QHBoxLayout()
        choose = QPushButton("Selecionar arquivo")
        choose.setObjectName("secondary")
        choose.setIcon(vector_icon("file.svg"))
        choose.clicked.connect(self.choose_file)
        entry = QPushButton("Usar pasta Entrada")
        entry.setObjectName("secondary")
        entry.setIcon(vector_icon("upload.svg"))
        entry.clicked.connect(self.load_entry)
        choose_row.addWidget(choose)
        choose_row.addWidget(entry)
        choose_row.addStretch()
        drop.addLayout(choose_row)
        process.addWidget(dropzone)
        process.addSpacing(16)
        self.status_frame = QFrame()
        self.status_frame.setObjectName("statusIdle")
        status = QVBoxLayout(self.status_frame)
        status.setContentsMargins(15, 12, 15, 12)
        self.status_title = lbl("Aguardando arquivo", "section")
        self.status_title.setStyleSheet("font-size: 11pt;")
        self.status_text = lbl("Selecione uma base para iniciar.")
        status.addWidget(self.status_title)
        status.addWidget(self.status_text)
        process.addWidget(self.status_frame)
        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.hide()
        process.addSpacing(14)
        process.addWidget(self.progress)
        process.addSpacing(17)
        actions = QHBoxLayout()
        self.process_button = QPushButton("Processar arquivo")
        self.process_button.setIcon(vector_icon("check-light.svg"))
        self.process_button.setEnabled(False)
        self.process_button.clicked.connect(self.start_processing)
        self.output_button = QPushButton("Abrir resultado")
        self.output_button.setObjectName("tertiary")
        self.output_button.setIcon(vector_icon("arrow.svg"))
        self.output_button.setEnabled(False)
        self.output_button.clicked.connect(self.open_output)
        actions.addWidget(self.process_button)
        actions.addWidget(self.output_button)
        actions.addStretch()
        process.addLayout(actions)
        content.addWidget(card, 7)

        right = QVBoxLayout()
        briefing = QFrame()
        briefing.setObjectName("paper")
        apply_card_shadow(briefing)
        quick = QVBoxLayout(briefing)
        quick.setContentsMargins(22, 20, 22, 21)
        quick.addWidget(lbl("ETAPAS DO PROCESSO", "eyebrow"))
        for number, text in (("01", "Selecionar arquivo"), ("02", "Aplicar filtro BOT"), ("03", "Gerar entrega final")):
            row = QHBoxLayout()
            n = lbl(number, "meta")
            n.setStyleSheet(f"color: {ACCENT}; font-weight: 700;")
            n.setFixedWidth(36)
            row.addWidget(n)
            row.addWidget(lbl(text))
            quick.addLayout(row)
        right.addWidget(briefing)
        metrics = QFrame()
        metrics.setObjectName("paper")
        apply_card_shadow(metrics)
        metric_layout = QVBoxLayout(metrics)
        metric_layout.setContentsMargins(22, 20, 22, 20)
        metric_layout.addWidget(lbl("MONITORAMENTO", "eyebrow"))
        self.counts: dict[str, QLabel] = {}
        for key, name in (("Entrada", "Entrada"), ("Saida", "Saída"), ("Processados", "Processados"), ("Erros", "Erros")):
            row = QHBoxLayout()
            icon = QLabel()
            icon.setPixmap(vector_icon("folder.svg").pixmap(16, 16))
            icon.setFixedWidth(22)
            row.addWidget(icon)
            row.addWidget(lbl(name))
            value = lbl("0", "meta")
            value.setStyleSheet(f"color: {ACCENT}; font-weight: 700;")
            row.addWidget(value, alignment=Qt.AlignRight)
            metric_layout.addLayout(row)
            self.counts[key] = value
        open_folder = QPushButton("Abrir pasta de saída")
        open_folder.setObjectName("secondary")
        open_folder.setIcon(vector_icon("folder.svg"))
        open_folder.clicked.connect(lambda: os.startfile(engine.SAIDA))
        metric_layout.addSpacing(8)
        metric_layout.addWidget(open_folder)
        right.addWidget(metrics)
        right.addStretch()
        content.addLayout(right, 4)
        page.addLayout(content, 1)
        footer = QHBoxLayout()
        footer.addWidget(lbl("ACTIVE CASES AUTOMATION  |  OPERAÇÃO BOT AUTOMATION", "meta"))
        footer.addStretch()
        footer.addWidget(lbl("by Workflow Owner", "meta"))
        page.addLayout(footer)

        root.addWidget(nav)
        root.addWidget(main, 1)

    def set_user(self, user: dict) -> None:
        self.user = user
        self.nav_user.setText(f"{user['display_name']}\n{user['role']}")
        self.admin_button.setVisible(bool(user.get("is_admin")))
        self.refresh_counts()

    def choose_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Selecionar Active Cases", str(engine.ROOT), "Excel (*.xlsx)")
        if not path:
            return
        source = Path(path)
        if not engine.arquivo_aceito(source):
            QMessageBox.warning(self, "Arquivo não reconhecido", "O nome deve conter active-cases.")
            return
        prepared = source if source.parent.resolve() == engine.ENTRADA.resolve() else engine.caminho_unico(engine.ENTRADA, source.name)
        if prepared != source:
            shutil.copy2(source, prepared)
        self.prepare_file(prepared)

    def load_entry(self) -> None:
        pending = engine.arquivos_pendentes()
        if not pending:
            QMessageBox.information(self, "Entrada vazia", "Coloque um arquivo na pasta Entrada.")
            return
        self.prepare_file(pending[0])

    def prepare_file(self, path: Path) -> None:
        self.file = path
        self.file_name.setText(path.name)
        self.file_detail.setText(f"{path.stat().st_size / (1024 * 1024):.1f} MB  |  pronto para processar")
        self.set_status("Arquivo preparado", "Clique em Processar arquivo para continuar.", "idle")
        self.process_button.setEnabled(True)
        self.output_button.setEnabled(False)
        self.refresh_counts()

    def set_status(self, title: str, text: str, state: str) -> None:
        self.status_frame.setObjectName({"idle": "statusIdle", "success": "statusSuccess", "error": "statusError"}[state])
        self.status_frame.style().unpolish(self.status_frame)
        self.status_frame.style().polish(self.status_frame)
        self.status_title.setText(title)
        self.status_text.setText(text)
        color = SUCCESS if state == "success" else DANGER if state == "error" else INK
        self.status_title.setStyleSheet(f"font-size: 11pt; color: {color};")

    def start_processing(self) -> None:
        if self.file is None or self.thread is not None:
            return
        self.process_button.setEnabled(False)
        self.output_button.setEnabled(False)
        self.progress.show()
        self.set_status("Processando arquivo", "O Excel está preenchendo o template oficial.", "idle")
        self.thread = QThread(self)
        self.worker = ProcessingWorker(self.file)
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.finished.connect(self.processing_finished)
        self.worker.failed.connect(self.processing_failed)
        self.worker.finished.connect(self.thread.quit)
        self.worker.failed.connect(self.thread.quit)
        self.thread.finished.connect(self.cleanup_thread)
        self.thread.start()

    def processing_finished(self, result: dict) -> None:
        self.progress.hide()
        self.last_output = result["saida"]
        count = result.get("quantidade")
        message = f"{count:,} registros BOT copiados. Entrega pronta.".replace(",", ".") if count else "Entrega pronta."
        self.set_status("Processamento concluído", message, "success")
        self.output_button.setEnabled(True)
        self.file = None
        self.refresh_counts()

    def processing_failed(self, error: str) -> None:
        self.progress.hide()
        self.set_status("Falha no processamento", error.splitlines()[0], "error")
        self.file = None
        self.refresh_counts()
        QMessageBox.critical(self, "Erro", error)

    def cleanup_thread(self) -> None:
        self.worker = None
        self.thread = None

    def open_output(self) -> None:
        if self.last_output and self.last_output.exists():
            os.startfile(self.last_output)

    def manage_access(self) -> None:
        if self.user and self.user.get("is_admin"):
            AccessManagerDialog(self.user, self).exec_()

    def refresh_counts(self) -> None:
        for name, folder in (("Entrada", engine.ENTRADA), ("Saida", engine.SAIDA), ("Processados", engine.PROCESSADOS), ("Erros", engine.ERROS)):
            self.counts[name].setText(str(len(list(folder.glob("*.xlsx")))))

    def busy(self) -> bool:
        return self.thread is not None


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Active Cases Automation | Active Cases BOT")
        self.setMinimumSize(1160, 740)
        self.resize(1220, 780)
        if ICON.exists():
            self.setWindowIcon(QIcon(str(ICON)))
        self.stack = QStackedWidget()
        self.login = LoginView()
        self.operations = OperationsView()
        self.login.authenticated.connect(self.open_operations)
        self.operations.logout_requested.connect(self.logout)
        self.stack.addWidget(self.login)
        self.stack.addWidget(self.operations)
        self.setCentralWidget(self.stack)

    def open_operations(self, user: dict) -> None:
        self.operations.set_user(user)
        self.stack.setCurrentWidget(self.operations)

    def logout(self) -> None:
        if self.operations.busy():
            QMessageBox.warning(self, "Processamento ativo", "Aguarde o processamento terminar.")
            return
        self.login.reset()
        self.stack.setCurrentWidget(self.login)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--smoke-test", action="store_true")
    parser.add_argument("--login-test", action="store_true")
    parser.add_argument("--preview", choices=("login", "operations"))
    args = parser.parse_args()
    engine.preparar_pastas()
    auth_store.ensure_store()
    app = QApplication(sys.argv[:1])
    app.setStyleSheet(STYLE)
    window = MainWindow()
    if args.login_test:
        window.login.username.setText("admin")
        window.login.password.setText("senha_errada")
        window.login._authenticate()
        if window.stack.currentWidget() is not window.login or not window.login.error.text():
            raise RuntimeError("Login incorreto não foi rejeitado.")
        window.login.username.setText("admin")
        window.login.password.setText("ChangeMe123!")
        window.login._authenticate()
        if window.stack.currentWidget() is not window.operations or not window.operations.user.get("is_admin"):
            raise RuntimeError("Login administrador não foi aceito.")
        window.logout()
        print("Login validado: usuário admin autenticado como administrador.")
        return 0
    if args.smoke_test:
        window.show()
        app.processEvents()
        window.close()
        return 0
    if args.preview:
        if args.preview == "operations":
            user = auth_store.authenticate("admin", "ChangeMe123!")
            window.open_operations(user)
        window.show()
        app.processEvents()
        path = Path(__file__).resolve().parent / f"preview-{args.preview}.png"
        window.grab().save(str(path))
        print(path)
        window.close()
        return 0
    window.show()
    return app.exec_()


if __name__ == "__main__":
    raise SystemExit(main())
