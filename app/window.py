from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
import re
import sys
import tempfile
from openpyxl import load_workbook

from PySide6.QtCore import Qt, QTimer, QDate, Signal
from PySide6.QtGui import QIcon, QIntValidator, QImage, QPixmap, QColor, QBrush, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QGridLayout,
    QTabWidget, QTableWidget, QTableWidgetItem, QPushButton, QLabel,
    QLineEdit, QMessageBox, QFileDialog, QComboBox, QSpinBox, QDateEdit,
    QCheckBox, QTextEdit, QListWidget, QListWidgetItem, QInputDialog,
    QGroupBox, QHeaderView, QAbstractItemView, QScrollArea,
)

from app.config import APP_DATA, DATABASE_PATH, INCOMING_FOLDER, READY_FOLDER, ARCHIVE_JOURNAL_DEFAULT
from app.database import Database
from app.file_manager import FileManager
from app.services.file_watcher import FileWatcher
from app.services.archive_importer import read_archive_journal
from app.services.protocol_ocr import normalize_protocol, recognize_protocol_candidates
from app.services.report_exporter import export_report

MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
          "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]


def _qdate(value):
    if not value:
        return None
    try:
        d = date.fromisoformat(str(value)[:10])
        return QDate(d.year, d.month, d.day)
    except (ValueError, TypeError):
        return None


def _display_date(value):
    if not value:
        return ""
    try:
        return datetime.fromisoformat(str(value)[:10]).strftime("%d.%m.%Y")
    except (ValueError, TypeError):
        return str(value)


def make_protocol_filename(protocol, organization):
    protocol_text = str(protocol or "").strip().replace("/", "-")
    organization_text = re.sub(r'[\"\'«»“”‘’]', "", str(organization or "")).strip()
    return " ".join(part for part in (protocol_text, organization_text) if part)



class OptionalDate(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.enabled = QCheckBox("Указать")
        self.date = QDateEdit(QDate.currentDate())
        self.date.setCalendarPopup(True)
        self.date.setDisplayFormat("dd.MM.yyyy")
        self.date.setEnabled(False)
        self.enabled.toggled.connect(self.date.setEnabled)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.enabled)
        layout.addWidget(self.date)

    def set_value(self, value):
        qd = _qdate(value)
        self.enabled.setChecked(qd is not None)
        if qd:
            self.date.setDate(qd)

    def value(self):
        return self.date.date().toString("yyyy-MM-dd") if self.enabled.isChecked() else None


class RecordDialog(QDialog):
    def __init__(self, parent=None, data=None, executors=None):
        super().__init__(parent)
        self.setWindowTitle("Запись первичной документации")
        self.setMinimumWidth(540)
        data = dict(data or {})
        form = QFormLayout(self)

        self.executor = QComboBox()
        self.executor.setEditable(True)
        self.executor.addItems(executors or [])
        self.executor.setCurrentText(data.get("executor", ""))

        self.month = QComboBox()
        self.month.setEditable(True)
        self.month.addItems(MONTHS)
        self.month.setCurrentText(str(data.get("month", "")).capitalize())
        self.year = QSpinBox()
        self.year.setRange(2000, 2100)
        self.year.setValue(int(data.get("year") or date.today().year))

        self.protocol = QLineEdit(str(data.get("protocol") or ""))
        self.organization = QLineEdit(str(data.get("organization") or ""))
        self.workplaces = QSpinBox()
        self.workplaces.setRange(0, 100000)
        self.workplaces.setValue(int(data.get("workplaces") or 0))
        self.admin_amount = QLineEdit("" if data.get("admin_amount") in (None, "") else str(data.get("admin_amount")))
        self.admin_amount.setPlaceholderText("По умолчанию")
        self.admin_amount.setValidator(QIntValidator(0, 100000000, self))

        self.admin_done = OptionalDate()
        self.assembled = OptionalDate()
        self.yandex_uploaded = OptionalDate()
        for widget, key in ((self.admin_done, "admin_done_date"), (self.assembled, "assembled_date"),
                            (self.yandex_uploaded, "yandex_uploaded_date")):
            widget.set_value(data.get(key))

        self.notes = QTextEdit()
        self.notes.setMaximumHeight(75)
        self.notes.setPlainText(data.get("notes") or "")

        form.addRow("Исполнитель", self.executor)
        form.addRow("Месяц", self.month)
        form.addRow("Год", self.year)
        form.addRow("Номер протокола", self.protocol)
        form.addRow("Организация", self.organization)
        form.addRow("Рабочих мест", self.workplaces)
        form.addRow("Сумма за админ. работу, ₽ (пусто — по умолчанию)", self.admin_amount)
        form.addRow("Административная работа выполнена", self.admin_done)
        form.addRow("Документы собраны", self.assembled)
        form.addRow("Выгружено на Яндекс.Диск", self.yandex_uploaded)
        form.addRow("Комментарий", self.notes)

        buttons = QHBoxLayout()
        save, cancel = QPushButton("Сохранить"), QPushButton("Отмена")
        save.clicked.connect(self.accept)
        cancel.clicked.connect(self.reject)
        buttons.addStretch()
        buttons.addWidget(cancel)
        buttons.addWidget(save)
        form.addRow(buttons)

    def data(self):
        return {
            "executor": self.executor.currentText().strip(),
            "month": self.month.currentText().strip().casefold(),
            "year": self.year.value(),
            "protocol": self.protocol.text().strip(),
            "organization": self.organization.text().strip(),
            "workplaces": self.workplaces.value(),
            "admin_amount": int(self.admin_amount.text()) if self.admin_amount.text().strip() else None,
            "admin_done_date": self.admin_done.value(),
            "assembled_date": self.assembled.value(),
            "yandex_uploaded_date": self.yandex_uploaded.value(),
            "notes": self.notes.toPlainText().strip(),
        }

    def accept(self):
        if not self.protocol.text().strip() or not self.organization.text().strip():
            QMessageBox.warning(self, "Не заполнены данные", "Укажите номер протокола и организацию.")
            return
        if not self.executor.currentText().strip() or not self.month.currentText().strip():
            QMessageBox.warning(self, "Не заполнены данные", "Укажите исполнителя и месяц.")
            return
        super().accept()


class BatchDialog(QDialog):
    FIELDS = [
        ("primary_given_date", "Первичка отдана в работу"),
        ("primary_returned_date", "Первичка возвращена исполнителем"),
        ("primary_report_date", "Отчёт по первичке сдан руководителю"),
        ("primary_paid_date", "Первичка оплачена"),
        ("admin_report_date", "Отчёт по админ. работе сдан"),
        ("admin_paid_date", "Админ. работа оплачена"),
    ]

    def __init__(self, parent, executors, data=None):
        super().__init__(parent)
        self.setWindowTitle("Контроль партии")
        self.setMinimumWidth(560)
        data = dict(data or {})
        form = QFormLayout(self)
        self.executor = QComboBox()
        self.executor.setEditable(True)
        self.executor.addItems(executors)
        self.executor.setCurrentText(data.get("executor", ""))
        self.month = QComboBox()
        self.month.setEditable(True)
        self.month.addItems(MONTHS)
        self.month.setCurrentText(str(data.get("month", "")).capitalize())
        form.addRow("Исполнитель", self.executor)
        form.addRow("Месяц", self.month)

        self.dates = {}
        for key, label in self.FIELDS:
            field = OptionalDate()
            field.set_value(data.get(key))
            self.dates[key] = field
            form.addRow(label, field)
        self.comment = QLineEdit(str(data.get("comment") or ""))
        form.addRow("Комментарий", self.comment)

        buttons = QHBoxLayout()
        save, cancel = QPushButton("Сохранить"), QPushButton("Отмена")
        save.clicked.connect(self.accept)
        cancel.clicked.connect(self.reject)
        buttons.addStretch()
        buttons.addWidget(cancel)
        buttons.addWidget(save)
        form.addRow(buttons)

    def data(self):
        result = {"executor": self.executor.currentText().strip(),
                  "month": self.month.currentText().strip().casefold(),
                  "comment": self.comment.text().strip()}
        result.update({key: field.value() for key, field in self.dates.items()})
        return result

    def accept(self):
        if not self.executor.currentText().strip() or not self.month.currentText().strip():
            QMessageBox.warning(self, "Не заполнены данные", "Укажите исполнителя и месяц.")
            return
        super().accept()


class BatchManagerDialog(QDialog):
    HEADERS = [
        "Исполнитель", "Месяц", "Год", "Статус партии", "Организаций", "Первичка отдана",
        "Первичка возвращена", "К получению, ₽", "Моя доля, ₽",
        "Отчёт по первичке сдан", "Первичка оплачена", "Админ. выполнено",
        "Админ. сумма, ₽", "Отчёт по админке сдан", "Админка оплачена", "Комментарий",
    ]
    FIELDS = [
        "primary_given_date", "primary_returned_date", "primary_report_date",
        "primary_paid_date", "admin_report_date", "admin_paid_date",
    ]

    def __init__(self, parent, db):
        super().__init__(parent)
        self.db = db
        self.rates = db.get_rates()
        self.setWindowTitle("Контроль партий")
        self.resize(1450, 650)
        layout = QVBoxLayout(self)
        hint = QLabel("Даты вводите в формате ДД.ММ.ГГГГ. Даты и комментарии сохраняются автоматически после изменения ячейки.")
        layout.addWidget(hint)
        self.table = QTableWidget(0, len(self.HEADERS))
        self.table.setHorizontalHeaderLabels(self.HEADERS)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(15, QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.table)
        self._load_rows()
        self.table.itemChanged.connect(self._autosave_row)
        buttons = QHBoxLayout()
        add = QPushButton("Добавить партию")
        save = QPushButton("Сохранить изменения")
        close = QPushButton("Закрыть")
        add.clicked.connect(self.add_batch)
        save.clicked.connect(self.save)
        close.clicked.connect(self.accept)
        buttons.addWidget(add)
        buttons.addStretch()
        buttons.addWidget(save)
        buttons.addWidget(close)
        layout.addLayout(buttons)

    def _load_rows(self):
        batches = [dict(row) for row in self.db.list_batches()]
        records = self.db.list_records()
        aggregates = {}
        for rec in records:
            key = (rec["executor"], rec["month"], rec["year"])
            item = aggregates.setdefault(key, {"count": 0, "workplaces": 0, "admin_count": 0})
            item["count"] += 1
            item["workplaces"] += int(rec["workplaces"] or 0)
            if rec["admin_done_date"]:
                item["admin_count"] += 1
        batches = [batch for batch in batches
                   if aggregates.get((batch["executor"], batch["month"], batch["year"]), {}).get("count", 0) > 0]
        self.table.setRowCount(len(batches))
        for r, batch in enumerate(batches):
            if batch.get("primary_paid_date") and batch.get("admin_paid_date"):
                status = "Оплачена"
            elif batch.get("primary_paid_date") or batch.get("admin_paid_date"):
                status = "Частично оплачена"
            elif batch.get("primary_returned_date"):
                status = "Возвращена"
            elif batch.get("primary_given_date"):
                status = "В работе"
            else:
                status = "Не передана"
            totals = aggregates.get((batch["executor"], batch["month"], batch["year"]), {})
            workplaces = totals.get("workplaces", 0)
            admin_count = totals.get("admin_count", 0)
            values = [
                batch["executor"], batch["month"], batch["year"], status, totals.get("count", 0),
                _display_date(batch.get("primary_given_date")),
                _display_date(batch.get("primary_returned_date")),
                sum(int(rec.get("workplaces") or 0) * int(rec.get("primary_rate") if rec.get("primary_rate") is not None else self.rates["primary_rate"])
                    for rec in records if rec["executor"] == batch["executor"] and rec["month"] == batch["month"] and rec["year"] == batch["year"]),
                sum(int(rec.get("workplaces") or 0) * int(rec.get("primary_share_rate") if rec.get("primary_share_rate") is not None else self.rates["primary_share_rate"])
                    for rec in records if rec["executor"] == batch["executor"] and rec["month"] == batch["month"] and rec["year"] == batch["year"]),
                _display_date(batch.get("primary_report_date")),
                _display_date(batch.get("primary_paid_date")),
                admin_count, sum((int(rec.get("admin_amount")) if rec.get("admin_amount") not in (None, "") else int(rec.get("admin_rate") if rec.get("admin_rate") is not None else self.rates["admin_rate"])) for rec in records if rec["executor"] == batch["executor"] and rec["month"] == batch["month"] and rec["year"] == batch["year"] and rec.get("admin_done_date")),
                _display_date(batch.get("admin_report_date")),
                _display_date(batch.get("admin_paid_date")),
                batch.get("comment") or "",
            ]
            for c, value in enumerate(values):
                item = QTableWidgetItem(str(value if value is not None else ""))
                if c in (0, 1, 2, 3, 4, 7, 8, 11, 12):
                    item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.table.setItem(r, c, item)

    def _save_row(self, r):
        executor = self.table.item(r, 0).text().strip()
        month = self.table.item(r, 1).text().strip().casefold()
        year = int(self.table.item(r, 2).text())
        if not executor or not month:
            raise ValueError("Не заполнены исполнитель или месяц.")
        data = {"executor": executor, "month": month, "year": year,
                "comment": self.table.item(r, 15).text().strip()}
        for i, field in zip((5, 6, 9, 10, 13, 14), self.FIELDS):
            data[field] = self._to_iso(self.table.item(r, i).text())
        self.db.save_batch(data)

    def _autosave_row(self, item):
        if item.column() not in (5, 6, 9, 10, 13, 14, 15):
            return
        try:
            self._save_row(item.row())
        except (ValueError, TypeError):
            # A date may be temporarily incomplete while the user is editing it.
            return

    def add_batch(self):
        value, ok = QInputDialog.getText(
            self, "Новая партия", "Введите исполнителя и месяц через дефис (например: Лилия - февраль):"
        )
        if not ok or not value.strip():
            return
        parts = value.rsplit("-", 1)
        if len(parts) != 2 or not all(part.strip() for part in parts):
            QMessageBox.warning(self, "Неверный формат", "Укажите исполнителя и месяц через дефис.")
            return
        year, ok = QInputDialog.getInt(self, "Год партии", "Год:", date.today().year, 2000, 2100)
        if not ok:
            return
        row = self.table.rowCount()
        self.table.insertRow(row)
        values = [parts[0].strip(), parts[1].strip().casefold(), str(year), "Не передана", "0",
                  "", "", "0", "0", "", "", "0", "0", "", "", ""]
        self.table.blockSignals(True)
        for c, value in enumerate(values):
            self.table.setItem(row, c, QTableWidgetItem(value))
        self.table.blockSignals(False)
        self._save_row(row)

    @staticmethod
    def _to_iso(value):
        value = (value or "").strip()
        if not value:
            return None
        for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(value, fmt).date().isoformat()
            except ValueError:
                pass
        raise ValueError(f"Неверная дата «{value}». Используйте ДД.ММ.ГГГГ.")

    def save(self):
        try:
            for r in range(self.table.rowCount()):
                try:
                    self._save_row(r)
                except ValueError as exc:
                    raise ValueError(f"Строка {r + 1}: {exc}") from exc
            QMessageBox.information(self, "Сохранено", "Данные по партиям обновлены.")
            self.accept()
        except Exception as exc:
            QMessageBox.warning(self, "Не удалось сохранить", str(exc))


class ReportPreviewDialog(QDialog):
    REPORTS = [
        ("summary", "Сводка по партиям"),
        ("manager", "Отчёт руководителю"),
        ("annual", "Годовой отчет"),
    ]

    def __init__(self, parent, records, batches, years, default_year, rates, database):
        super().__init__()
        self.db = database
        self.setWindowTitle("Отчётность")
        self.resize(1450, 850)
        self.records = [dict(r) for r in records]
        self.batches = [dict(b) for b in batches]
        self.rates = dict(rates)
        self.years = [str(y) for y in years]
        self.temp_dir = tempfile.TemporaryDirectory()
        self.pages = {}
        layout = QVBoxLayout(self)
        self.tabs = QTabWidget()
        layout.addWidget(self.tabs)

        for report_type, title in self.REPORTS:
            page = QWidget()
            page_layout = QVBoxLayout(page)
            controls = QHBoxLayout()
            controls.addWidget(QLabel("Год:"))
            year_box = QComboBox()
            year_box.addItems(self.years)
            year_box.setCurrentText(str(default_year))
            controls.addWidget(year_box)
            party_box = None
            kind_box = None
            if report_type == "manager":
                controls.addSpacing(12)
                controls.addWidget(QLabel("Партия:"))
                party_box = QComboBox()
                party_box.setMinimumWidth(220)
                controls.addWidget(party_box)
                controls.addSpacing(12)
                controls.addWidget(QLabel("Вид отчёта:"))
                kind_box = QComboBox()
                kind_box.addItem("Первичка", "primary")
                kind_box.addItem("Административная работа", "admin")
                controls.addWidget(kind_box)
                progress_label = QLabel()
                progress_label.setStyleSheet("color: #526779; font-weight: 600;")
                controls.addWidget(progress_label)
                search_box = QLineEdit()
                search_box.setPlaceholderText("Поиск по протоколу или организации…")
                search_box.setClearButtonEnabled(True)
                search_box.setMaximumWidth(250)
                controls.addWidget(search_box)
                search_prev = QPushButton("↑")
                search_prev.setToolTip("Предыдущее совпадение")
                search_prev.setEnabled(False)
                controls.addWidget(search_prev)
                search_next = QPushButton("↓")
                search_next.setToolTip("Следующее совпадение")
                search_next.setEnabled(False)
                controls.addWidget(search_next)
                search_count = QLabel("")
                search_count.setMinimumWidth(90)
                controls.addWidget(search_count)
                reset_checks = QPushButton("Сбросить отметки")
                reset_checks.setToolTip("Снять все галочки для выбранной партии")
                reset_checks.clicked.connect(self.clear_current_primary_checks)
                controls.addWidget(reset_checks)
            else:
                progress_label = None
                reset_checks = None
                search_box = None
                search_prev = None
                search_next = None
                search_count = None
            controls.addStretch()
            export_button = QPushButton("Выгрузить этот отчёт")
            controls.addWidget(export_button)
            page_layout.addLayout(controls)
            table = QTableWidget()
            table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            table.setAlternatingRowColors(True)
            table.setWordWrap(True)
            table.verticalHeader().setDefaultSectionSize(25)
            table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
            page_layout.addWidget(table)
            self.pages[report_type] = {
                "year": year_box, "party": party_box, "kind": kind_box,
                "table": table, "export": export_button,
                "progress": progress_label, "reset_checks": reset_checks,
                "search": search_box, "search_prev": search_prev,
                "search_next": search_next, "search_count": search_count,
                "search_matches": [], "search_index": -1, "search_originals": {},
            }
            if report_type == "manager":
                table.itemChanged.connect(self.on_manager_check_changed)
                search_box.textChanged.connect(self.search_manager_table)
                search_prev.clicked.connect(lambda _=False: self.navigate_manager_search(-1))
                search_next.clicked.connect(lambda _=False: self.navigate_manager_search(1))
                shortcut = QShortcut(QKeySequence.StandardKey.Find, page)
                shortcut.activated.connect(lambda box=search_box: (box.setFocus(), box.selectAll()))
                page.manager_search_shortcut = shortcut
            year_box.currentTextChanged.connect(lambda _=None, t=report_type: self.refresh_page(t))
            if party_box:
                party_box.currentTextChanged.connect(lambda _=None, t=report_type: self.refresh_page(t))
                kind_box.currentIndexChanged.connect(lambda _=None, t=report_type: self.refresh_page(t))
            export_button.clicked.connect(lambda _=False, t=report_type: self.export_page(t))
            self.tabs.addTab(page, title)
        self.tabs.currentChanged.connect(
            lambda index: self.refresh_page(self.REPORTS[index][0])
        )
        self.refresh_page("summary")
        self.tabs.setCurrentIndex(0)

    def _parties(self, year):
        return sorted({
            f'{r.get("executor") or ""} - {r.get("month") or ""}'.strip(" -")
            for r in self.records if int(r.get("year") or year) == int(year)
            and (r.get("executor") or r.get("month"))
        }, key=str.casefold)

    def _settings(self, report_type):
        page = self.pages[report_type]
        year = int(page["year"].currentText())
        party = page["party"].currentText() if page["party"] else ""
        kind = page["kind"].currentData() if page["kind"] else "primary"
        return year, party, kind

    def refresh_page(self, report_type):
        page = self.pages[report_type]
        year = int(page["year"].currentText())
        if page["party"]:
            current = page["party"].currentText()
            parties = self._parties(year)
            page["party"].blockSignals(True)
            page["party"].clear()
            page["party"].addItems(parties)
            if current in parties:
                page["party"].setCurrentText(current)
            page["party"].blockSignals(False)
        year, party, kind = self._settings(report_type)
        if report_type == "manager" and not party:
            parties = self._parties(year)
            party = parties[0] if parties else ""
            if page["party"] and party:
                page["party"].setCurrentText(party)
        preview_path = Path(self.temp_dir.name) / f"preview_{report_type}_{year}_{kind}.xlsx"
        try:
            export_report(None, preview_path, self.records, self.batches,
                          year, report_type=report_type, party=party, manager_kind=kind, rates=self.rates)
            wb = load_workbook(preview_path, data_only=True, read_only=False)
            sheet_suffix = {"summary": "Сводка по партиям", "manager": "Отчёт руководителю",
                            "annual": "Годовой отчет"}[report_type]
            ws = wb[f"{year} {sheet_suffix}"]
            visible = []
            max_col = ws.max_column
            for row_num in range(1, ws.max_row + 1):
                values = [ws.cell(row_num, col).value for col in range(1, max_col + 1)]
                if report_type == "annual" or any(value not in (None, "") for value in values):
                    visible.append((row_num, values))
            table = page["table"]
            self._clear_manager_search_highlights()
            table.blockSignals(True)
            table.clear()
            use_checklist = report_type == "manager" and kind == "primary"
            column_offset = 1 if use_checklist else 0
            table.setRowCount(len(visible))
            table.setColumnCount(max_col + column_offset)
            headers = (["Получено"] if use_checklist else []) + [
                chr(64+c) if c <= 26 else str(c) for c in range(1, max_col + 1)
            ]
            table.setHorizontalHeaderLabels(headers)
            table.setVerticalHeaderLabels([str(row_num) for row_num, _ in visible])
            checklist_records = []
            if use_checklist:
                checklist_records = sorted(
                    [r for r in self.records
                     if int(r.get("year") or year) == year
                     and f'{r.get("executor") or ""} - {r.get("month") or ""}'.strip(" -").casefold() == party.casefold()],
                    key=lambda r: str(r.get("protocol") or ""),
                )
            checked_ids = self.db.list_primary_return_checks(
                [int(r["id"]) for r in checklist_records]
            ) if use_checklist else set()
            for ri, (source_row, values) in enumerate(visible):
                if use_checklist and 2 <= source_row <= len(checklist_records) + 1:
                    record = checklist_records[source_row - 2]
                    check_item = QTableWidgetItem()
                    check_item.setFlags(
                        Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable |
                        Qt.ItemFlag.ItemIsUserCheckable
                    )
                    check_item.setCheckState(
                        Qt.CheckState.Checked if int(record["id"]) in checked_ids
                        else Qt.CheckState.Unchecked
                    )
                    check_item.setData(Qt.ItemDataRole.UserRole, int(record["id"]))
                    table.setItem(ri, 0, check_item)
                for ci, value in enumerate(values):
                    if value is None:
                        continue
                    text = value.strftime("%d.%m.%Y") if isinstance(value, (datetime, date)) else str(value)
                    item = QTableWidgetItem(text)
                    if ws.cell(source_row, ci + 1).font.bold:
                        font = item.font()
                        font.setBold(True)
                        item.setFont(font)
                    table.setItem(ri, ci + column_offset, item)
            if use_checklist:
                table.setColumnWidth(0, 82)
                self._update_primary_check_progress(checklist_records, checked_ids)
            elif report_type == "manager" and page["progress"]:
                page["progress"].clear()
            table.resizeColumnsToContents()
            if use_checklist:
                table.setColumnWidth(0, 38)
            table.blockSignals(False)
            wb.close()
            if report_type == "manager":
                self.search_manager_table()
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка предпросмотра", str(exc))

    def _clear_manager_search_highlights(self):
        page = self.pages.get("manager")
        if not page:
            return
        table = page["table"]
        for (row, column), background in page["search_originals"].items():
            item = table.item(row, column)
            if item is not None:
                item.setBackground(background)
        page["search_originals"].clear()

    def search_manager_table(self, *_):
        page = self.pages["manager"]
        table = page["table"]
        self._clear_manager_search_highlights()
        query = page["search"].text().strip().casefold()
        matches = []
        if query:
            # In the manager report, the first two columns are protocol and organization.
            offset = 1 if page["kind"].currentData() == "primary" else 0
            for row in range(1, table.rowCount()):
                protocol_item = table.item(row, offset)
                organization_item = table.item(row, offset + 1)
                protocol = protocol_item.text() if protocol_item else ""
                organization = organization_item.text() if organization_item else ""
                if protocol.strip().casefold() == "итого":
                    continue
                if protocol.casefold().find(query) >= 0 or organization.casefold().find(query) >= 0:
                    matches.append(row)
                    for column in range(table.columnCount()):
                        item = table.item(row, column)
                        if item is not None:
                            page["search_originals"][(row, column)] = QBrush(item.background())
                            item.setBackground(QColor("#FFF2A8"))
        page["search_matches"] = matches
        page["search_index"] = 0 if matches else -1
        if matches:
            self._focus_manager_search_match()
        else:
            table.clearSelection()
            if query:
                page["search_count"].setText("Не найдено")
            else:
                page["search_count"].clear()
        page["search_prev"].setEnabled(len(matches) > 1)
        page["search_next"].setEnabled(len(matches) > 1)

    def _focus_manager_search_match(self):
        page = self.pages["manager"]
        matches = page["search_matches"]
        if not matches:
            return
        index = page["search_index"]
        row = matches[index]
        table = page["table"]
        # Keep the find result as a background highlight, not a row selection.
        # This leaves the vertical header unselected; manual clicks still select normally.
        table.clearSelection()
        table.scrollToItem(table.item(row, 0) or table.item(row, 1))
        page["search_count"].setText(f"{index + 1} из {len(matches)}")

    def navigate_manager_search(self, direction):
        page = self.pages["manager"]
        matches = page["search_matches"]
        if not matches:
            return
        page["search_index"] = (page["search_index"] + direction) % len(matches)
        self._focus_manager_search_match()

    def _current_primary_records(self):
        year, party, kind = self._settings("manager")
        if kind != "primary" or not party:
            return []
        return sorted(
            [r for r in self.records
             if int(r.get("year") or year) == year
             and f'{r.get("executor") or ""} - {r.get("month") or ""}'.strip(" -").casefold() == party.casefold()],
            key=lambda r: str(r.get("protocol") or ""),
        )

    def _update_primary_check_progress(self, records=None, checked_ids=None):
        page = self.pages["manager"]
        if not page["progress"]:
            return
        records = self._current_primary_records() if records is None else records
        ids = [int(r["id"]) for r in records]
        checked_ids = self.db.list_primary_return_checks(ids) if checked_ids is None else checked_ids
        page["progress"].setText(f"Журналы получены: {len(checked_ids)} из {len(ids)}")
        page["reset_checks"].setEnabled(bool(checked_ids))

    def on_manager_check_changed(self, item):
        if item.column() != 0 or not item.data(Qt.ItemDataRole.UserRole):
            return
        record_id = int(item.data(Qt.ItemDataRole.UserRole))
        self.db.set_primary_return_checked(
            record_id, item.checkState() == Qt.CheckState.Checked
        )
        self._update_primary_check_progress()

    def clear_current_primary_checks(self):
        records = self._current_primary_records()
        if not records:
            return
        answer = QMessageBox.question(
            self, "Сброс отметок",
            "Снять все отметки проверки первички для выбранной партии?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        ids = [int(r["id"]) for r in records]
        self.db.clear_primary_return_checks(ids)
        self.refresh_page("manager")

    def export_page(self, report_type):
        year, party, kind = self._settings(report_type)
        suffix = {
            "summary": "Сводка_по_партиям",
            "annual": "Годовой_отчет",
            "manager": "Отчет_руководителю_" + ("Первичка" if kind == "primary" else "Административная_работа"),
        }[report_type]
        default = str(APP_DATA / f"{suffix}_{year}_{date.today():%Y-%m-%d}.xlsx")
        output, _ = QFileDialog.getSaveFileName(self, "Сохранить отчёт", default, "Excel (*.xlsx)")
        if not output:
            return
        if not output.lower().endswith(".xlsx"):
            output += ".xlsx"
        try:
            export_report(None, output, self.records, self.batches,
                          year, report_type=report_type, party=party, manager_kind=kind, rates=self.rates)
            QMessageBox.information(self, "Экспорт готов", f"Отчёт сохранён:\n{output}")
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка экспорта", str(exc))

    def closeEvent(self, event):
        self.temp_dir.cleanup()
        super().closeEvent(event)


class PdfPreviewScrollArea(QScrollArea):
    wheel_scrolled = Signal(int)
    resized = Signal()

    def wheelEvent(self, event):
        delta = event.angleDelta().y()
        if delta:
            self.wheel_scrolled.emit(1 if delta > 0 else -1)
            event.accept()
            return
        super().wheelEvent(event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.resized.emit()


class MainWindow(QMainWindow):
    scan_files_changed = Signal()
    COLUMNS = [
        ("executor", "Исполнитель"), ("month", "Месяц"), ("year", "Год"), ("protocol", "№ протокола"),
        ("organization", "Организация"), ("workplaces", "Мест"),
        ("fee", "К получению, ₽"), ("share", "Моя доля, ₽"),
        ("admin", "Админ, ₽"), ("archive_index", "Индекс дела"),
        ("assembled_date", "Документы собраны"), ("scanned_date", "Отсканированы"),
        ("yandex_uploaded_date", "Яндекс.Диск"),
    ]

    def __init__(self):
        super().__init__()
        self.setWindowTitle("YURKON Archive")
        icon_root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
        self.setWindowIcon(QIcon(str(icon_root / "icon.ico")))
        self.resize(1450, 820)
        self.db = Database(DATABASE_PATH)
        self.file_manager = FileManager(INCOMING_FOLDER, READY_FOLDER)
        self.current_pdf = None
        self.current_archive_record = None
        self.preview_page_index = 0
        self.preview_page_count = 0
        self.preview_zoom = 1.0
        self.ocr_pdf_path = None
        self.ocr_retry_path = None
        self.ocr_retry_count = 0
        self.backup_path = APP_DATA / "backups" / "yurkon_archive_autobackup.sqlite3"
        self._build_ui()
        self.refresh_table()
        self.refresh_scan_queue()
        self.scan_files_changed.connect(self.refresh_scan_queue)
        self.watcher = FileWatcher(INCOMING_FOLDER, self.scan_files_changed.emit)
        self.watcher.start()
        self._backup_timer = QTimer(self)
        self._backup_timer.setInterval(120000)
        self._backup_timer.timeout.connect(self.create_auto_backup)
        self._backup_timer.start()
        self.statusBar().showMessage(
            f"База: {DATABASE_PATH} · Записей архива: {self.db.archive_count()}"
        )

    def _build_ui(self):
        tabs = QTabWidget()
        self.tabs = tabs
        self.setCentralWidget(tabs)
        tabs.addTab(self._build_registry_tab(), "Учёт организаций")
        tabs.addTab(self._build_scanner_tab(), "Обработка сканов")
        tabs.addTab(self._build_settings_tab(), "Настройки")

    def _build_registry_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        toolbar = QHBoxLayout()
        actions = [
            ("Добавить запись", self.add_record),
            ("Изменить", self.edit_record),
            ("Удалить", self.delete_record),
            ("Контроль партий", self.manage_batches),
            ("Импорт архива", self.import_archive),
            ("Очистить журнал архива", self.clear_archive_journal),
            ("Загрузить отчетность", self.import_legacy),
            ("Выгрузить отчёт", self.export_reports),
        ]
        for label, callback in actions:
            button = QPushButton(label)
            button.clicked.connect(callback)
            toolbar.addWidget(button)
        layout.addLayout(toolbar)

        search_row = QHBoxLayout()
        search_row.addWidget(QLabel("Поиск"))
        self.search = QLineEdit()
        self.search.setPlaceholderText("Организация, протокол, исполнитель, месяц, год или индекс дела")
        self.search.setClearButtonEnabled(True)
        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.timeout.connect(self.refresh_table)
        self.search.textChanged.connect(lambda _text: self._search_timer.start(250))
        search_row.addWidget(self.search)
        layout.addLayout(search_row)

        filter_grid = QGridLayout()
        self.filter_boxes = {}
        filter_specs = (("year", "Год"), ("executor", "Исполнитель"), ("month", "Месяц"),
                        ("organization", "Организация"), ("protocol", "Протокол"),
                        ("archive_index", "Индекс дела"),
                        ("assembled", "Документы собраны"), ("scanned", "Отсканированы"),
                        ("yandex", "Яндекс.Диск"))
        for index, (key, label) in enumerate(filter_specs):
            grid_row, group = divmod(index, 4)
            filter_grid.addWidget(QLabel(label), grid_row, group * 2)
            combo = QComboBox()
            combo.setMaximumWidth(190)
            combo.addItem("Все", "")
            combo.currentIndexChanged.connect(self.refresh_table)
            self.filter_boxes[key] = combo
            filter_grid.addWidget(combo, grid_row, group * 2 + 1)
        layout.addLayout(filter_grid)

        filter_actions = QHBoxLayout()
        reset_filters = QPushButton("Сбросить фильтр")
        reset_filters.clicked.connect(self.reset_filters)
        filter_actions.addWidget(reset_filters)
        self.bulk_yandex_checkbox = QCheckBox("Яндекс.Диск: все отображаемые")
        self.bulk_yandex_checkbox.setToolTip(
            "Отметить или снять отметку Яндекс.Диск только у организаций, "
            "которые сейчас отображаются в таблице."
        )
        self.bulk_yandex_checkbox.clicked.connect(self.set_visible_yandex_status)
        filter_actions.addWidget(self.bulk_yandex_checkbox)
        filter_actions.addStretch()
        comment_legend = QLabel("💬 — есть комментарий")
        comment_legend.setToolTip("У организаций с этим значком заполнено поле комментария.")
        comment_legend.setStyleSheet("color: #64748b;")
        filter_actions.addWidget(comment_legend)
        layout.addLayout(filter_actions)

        self.table = QTableWidget(0, len(self.COLUMNS) + 1)
        self.table.setHorizontalHeaderLabels(["ID"] + [item[1] for item in self.COLUMNS])
        self.table.setColumnHidden(0, True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.doubleClicked.connect(self.edit_record)
        self.table.itemChanged.connect(self.update_status_from_table)
        self._filter_values_cache = {}
        header = self.table.horizontalHeader()
        # Avoid ResizeToContents over thousands of rows on every refresh.
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        for column, width in {
            1: 125, 2: 95, 3: 65, 4: 115, 5: 260, 6: 65, 7: 105,
            8: 100, 9: 90, 10: 150, 11: 110, 12: 110, 13: 110,
        }.items():
            self.table.setColumnWidth(column, width)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.table)
        self.summary = QLabel()
        layout.addWidget(self.summary)
        return page

    def _build_scanner_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)

        files_group = QGroupBox("Новые PDF в папке сканера")
        files_layout = QVBoxLayout(files_group)
        self.scan_file_label = QLabel("Новых PDF нет")
        self.scan_queue = QListWidget()
        self.scan_queue.currentItemChanged.connect(self.select_pdf)
        files_layout.addWidget(self.scan_file_label)
        files_layout.addWidget(self.scan_queue)

        preview_group = QGroupBox("Предпросмотр PDF")
        preview_layout = QVBoxLayout(preview_group)
        preview_toolbar = QHBoxLayout()
        self.preview_prev_button = QPushButton("← Предыдущая")
        self.preview_prev_button.clicked.connect(self.show_previous_preview_page)
        self.preview_page_label = QLabel("Страница —")
        self.preview_page_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_next_button = QPushButton("Следующая →")
        self.preview_next_button.clicked.connect(self.show_next_preview_page)
        self.preview_zoom_out_button = QPushButton("−")
        self.preview_zoom_out_button.setToolTip("Уменьшить масштаб")
        self.preview_zoom_out_button.clicked.connect(lambda: self.zoom_preview(1 / 1.25))
        self.preview_zoom_label = QLabel("Вписать")
        self.preview_zoom_label.setMinimumWidth(52)
        self.preview_zoom_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_zoom_in_button = QPushButton("+")
        self.preview_zoom_in_button.setToolTip("Увеличить масштаб")
        self.preview_zoom_in_button.clicked.connect(lambda: self.zoom_preview(1.25))
        self.preview_fit_button = QPushButton("Вписать")
        self.preview_fit_button.setToolTip("Показать страницу целиком")
        self.preview_fit_button.clicked.connect(self.fit_preview)
        preview_toolbar.addWidget(self.preview_prev_button)
        preview_toolbar.addStretch()
        preview_toolbar.addWidget(self.preview_page_label)
        preview_toolbar.addStretch()
        preview_toolbar.addWidget(self.preview_zoom_out_button)
        preview_toolbar.addWidget(self.preview_zoom_label)
        preview_toolbar.addWidget(self.preview_zoom_in_button)
        preview_toolbar.addWidget(self.preview_fit_button)
        preview_toolbar.addWidget(self.preview_next_button)
        preview_layout.addLayout(preview_toolbar)

        self.preview_scroll = PdfPreviewScrollArea()
        self.preview_scroll.setWidgetResizable(False)
        self.preview_scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_scroll.wheel_scrolled.connect(
            lambda direction: self.show_previous_preview_page()
            if direction > 0 else self.show_next_preview_page()
        )
        self.preview_scroll.resized.connect(self._fit_preview_on_resize)
        self.preview_image = QLabel("Выберите PDF для просмотра")
        self.preview_image.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_image.setMinimumSize(1, 1)
        self.preview_scroll.setWidget(self.preview_image)
        preview_layout.addWidget(self.preview_scroll)

        scan_content = QHBoxLayout()
        scan_content.addWidget(files_group, 1)
        scan_content.addWidget(preview_group, 3)
        layout.addLayout(scan_content, 3)

        search_group = QGroupBox("Поиск организации по номеру протокола")
        search_layout = QVBoxLayout(search_group)
        row = QHBoxLayout()
        self.scan_protocol = QLineEdit()
        self.scan_protocol.setPlaceholderText("Например, 7609/2024")
        self.scan_protocol.returnPressed.connect(self.search_archive)
        find = QPushButton("Найти")
        find.clicked.connect(self.search_archive)
        row.addWidget(self.scan_protocol)
        row.addWidget(find)
        search_layout.addLayout(row)
        self.ocr_status = QLabel("Номер протокола будет распознан автоматически при выборе PDF.")
        self.ocr_status.setWordWrap(True)
        search_layout.addWidget(self.ocr_status)

        self.archive_results = QListWidget()
        self.archive_results.currentItemChanged.connect(self.select_archive_record)
        search_layout.addWidget(self.archive_results)
        self.archive_detail = QLabel("Выберите найденную запись архива.")
        self.archive_detail.setWordWrap(True)
        search_layout.addWidget(self.archive_detail)
        self.rename_button = QPushButton("Переименовать и перенести PDF")
        self.rename_button.clicked.connect(self.move_scanned_pdf)
        self.rename_button.setEnabled(False)
        search_layout.addWidget(self.rename_button)
        layout.addWidget(search_group, 1)
        return page

    def _build_settings_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        rates_group = QGroupBox("Суммы для расчёта отчётности")
        form = QFormLayout(rates_group)
        rates = self.db.get_rates()
        self.primary_rate_input = QSpinBox()
        self.primary_rate_input.setRange(0, 1000000)
        self.primary_rate_input.setValue(rates["primary_rate"])
        self.primary_share_input = QSpinBox()
        self.primary_share_input.setRange(0, 1000000)
        self.primary_share_input.setValue(rates["primary_share_rate"])
        self.admin_rate_input = QSpinBox()
        self.admin_rate_input.setRange(0, 1000000)
        self.admin_rate_input.setValue(rates["admin_rate"])
        form.addRow("Оплата за 1 рабочее место, ₽", self.primary_rate_input)
        form.addRow("Моя доля за 1 рабочее место, ₽", self.primary_share_input)
        form.addRow("Административная работа по умолчанию, ₽", self.admin_rate_input)
        save_rates = QPushButton("Сохранить суммы")
        save_rates.clicked.connect(self.save_rates)
        form.addRow(save_rates)
        layout.addWidget(rates_group)

        backup_group = QGroupBox("Резервное копирование")
        backup_layout = QVBoxLayout(backup_group)
        backup_info = QLabel(
            "Программа автоматически обновляет одну резервную копию раз в 2 минуты "
            "и при каждом штатном закрытии. Все сохранённые изменения также сразу "
            "записываются в основную базу данных."
        )
        backup_info.setWordWrap(True)
        backup_layout.addWidget(backup_info)
        self.backup_path_label = QLabel(f"Файл копии: {self.backup_path}")
        self.backup_path_label.setWordWrap(True)
        backup_layout.addWidget(self.backup_path_label)
        buttons = QHBoxLayout()
        create_backup = QPushButton("Создать копию сейчас")
        create_backup.clicked.connect(self.backup_database)
        restore_backup = QPushButton("Восстановить из копии")
        restore_backup.clicked.connect(self.restore_database)
        buttons.addWidget(create_backup)
        buttons.addWidget(restore_backup)
        buttons.addStretch()
        backup_layout.addLayout(buttons)
        layout.addWidget(backup_group)
        layout.addStretch()
        return page

    def save_rates(self):
        try:
            self.db.save_rates({
                "primary_rate": self.primary_rate_input.value(),
                "primary_share_rate": self.primary_share_input.value(),
                "admin_rate": self.admin_rate_input.value(),
            })
            self.refresh_table()
            self.statusBar().showMessage("Суммы для расчётов сохранены.", 5000)
        except Exception as exc:
            QMessageBox.warning(self, "Не удалось сохранить суммы", str(exc))

    def clear_archive_journal(self):
        count = self.db.archive_count()
        if count == 0:
            QMessageBox.information(self, "Журнал архива", "В журнале нет импортированных записей.")
            return
        answer = QMessageBox.warning(
            self,
            "Очистка журнала архива",
            f"Будет очищен только импортированный справочник архивных дел ({count} записей).\n\n"
            "Основной учёт организаций, партии, суммы, статусы, настройки и PDF-файлы "
            "не затрагиваются. Перед очисткой будет создана отдельная резервная копия базы.\n\n"
            "Продолжить?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            self.backup_path.parent.mkdir(parents=True, exist_ok=True)
            safety_path = self.backup_path.with_name(
                f"yurkon_archive_before_clear_{datetime.now():%Y%m%d_%H%M%S}.sqlite3"
            )
            self.db.backup_to(safety_path)
        except Exception as exc:
            QMessageBox.critical(
                self, "Очистка отменена",
                f"Не удалось создать резервную копию. Данные не изменены.\n\n{exc}",
            )
            return
        try:
            deleted = self.db.clear_archive_records()
            self.refresh_table()
            self.statusBar().showMessage(
                f"Журнал архива очищен: удалено {deleted} записей. Копия: {safety_path}", 15000
            )
            QMessageBox.information(
                self, "Журнал архива очищен",
                f"Удалено записей: {deleted}\nРезервная копия: {safety_path}",
            )
        except Exception as exc:
            QMessageBox.critical(
                self, "Ошибка очистки",
                f"Не удалось очистить журнал архива. Резервная копия сохранена.\n\n{exc}",
            )

    def create_auto_backup(self):
        try:
            self.backup_path.parent.mkdir(parents=True, exist_ok=True)
            self.db.backup_to(self.backup_path)
            if hasattr(self, "backup_path_label"):
                self.backup_path_label.setText(f"Файл копии: {self.backup_path} · обновлено автоматически")
            return True
        except Exception as exc:
            self.statusBar().showMessage(f"Не удалось создать резервную копию: {exc}", 10000)
            return False

    def backup_database(self):
        if self.create_auto_backup():
            QMessageBox.information(self, "Резервная копия", f"Резервная копия обновлена:\n{self.backup_path}")
        else:
            QMessageBox.critical(self, "Ошибка резервного копирования", "Не удалось создать резервную копию. Подробности — в строке состояния.")

    def restore_database(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите резервную копию для восстановления",
            str(self.backup_path if self.backup_path.exists() else APP_DATA / "backups"),
            "Резервная копия SQLite (*.sqlite3 *.db)"
        )
        if not path:
            return
        answer = QMessageBox.warning(
            self, "Восстановление базы",
            "Текущие данные будут заменены данными из выбранной резервной копии. "
            "Перед восстановлением программа сохранит текущую базу в автоматическую копию. Продолжить?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            safety_path = self.backup_path.with_name(
                f"yurkon_archive_before_restore_{datetime.now():%Y%m%d_%H%M%S}.sqlite3"
            )
            self.db.backup_to(safety_path)
            self.db.restore_from(path)
            self.refresh_table()
            self.refresh_scan_queue()
            rates = self.db.get_rates()
            self.primary_rate_input.setValue(rates["primary_rate"])
            self.primary_share_input.setValue(rates["primary_share_rate"])
            self.admin_rate_input.setValue(rates["admin_rate"])
            QMessageBox.information(self, "Восстановление завершено", "Данные восстановлены из резервной копии.")
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка восстановления", str(exc))

    def reset_filters(self):
        if hasattr(self, "search"):
            self.search.clear()
        for combo in getattr(self, "filter_boxes", {}).values():
            combo.blockSignals(True)
            combo.setCurrentIndex(0)
            combo.blockSignals(False)
        self.refresh_table()

    def refresh_table(self, *_):
        if not hasattr(self, "table"):
            return
        rows = self.db.list_records()
        search_text = self.search.text() if hasattr(self, "search") else ""
        matching_ids = (
            {record["id"] for record in self.db.list_records(search_text)}
            if search_text.strip() else None
        )
        if hasattr(self, "filter_boxes"):
            filter_values = {
                key: sorted({str(r[key]) for r in rows if r.get(key)})
                for key in ("year", "executor", "month", "organization", "protocol", "archive_index")
            }
            for key, values in filter_values.items():
                combo = self.filter_boxes[key]
                selected = combo.currentData()
                if self._filter_values_cache.get(key) != values:
                    combo.blockSignals(True)
                    combo.clear()
                    combo.addItem("Все", "")
                    for value in values:
                        combo.addItem(value, value)
                    idx = combo.findData(selected)
                    if idx >= 0:
                        combo.setCurrentIndex(idx)
                    elif key == "year":
                        current_idx = combo.findData(str(date.today().year))
                        if current_idx >= 0:
                            combo.setCurrentIndex(current_idx)
                    combo.blockSignals(False)
                    self._filter_values_cache[key] = values
            for key in ("assembled", "scanned", "yandex"):
                combo = self.filter_boxes[key]
                if self._filter_values_cache.get(key) != ["yes", "no"]:
                    selected = combo.currentData()
                    combo.blockSignals(True)
                    combo.clear()
                    combo.addItem("Все", "")
                    combo.addItem("Есть", "yes")
                    combo.addItem("Нет", "no")
                    idx = combo.findData(selected)
                    if idx >= 0:
                        combo.setCurrentIndex(idx)
                    combo.blockSignals(False)
                    self._filter_values_cache[key] = ["yes", "no"]
            filtered = []
            for record in rows:
                ok = True
                for key in ("year", "executor", "month", "organization", "protocol", "archive_index"):
                    value = self.filter_boxes[key].currentData()
                    if value and str(record.get(key) or "") != value:
                        ok = False
                for key, field in (("assembled", "assembled_date"), ("scanned", "scanned_date"),
                                   ("yandex", "yandex_uploaded_date")):
                    value = self.filter_boxes[key].currentData()
                    if value == "yes" and not record[field]:
                        ok = False
                    if value == "no" and record[field]:
                        ok = False
                if ok:
                    filtered.append(record)
            rows = filtered
        if matching_ids is not None:
            rows = [record for record in rows if record["id"] in matching_ids]

        self.table.blockSignals(True)
        self.table.setRowCount(len(rows))
        rates = self.db.get_rates()
        total_workplaces = total_fee = total_share = total_admin = 0
        for row_num, record in enumerate(rows):
            # Удаляем виджет комментария от предыдущего содержимого этой строки.
            # Иначе после смены фильтра он может остаться поверх другой организации.
            self.table.removeCellWidget(row_num, 5)
            workplaces = int(record["workplaces"] or 0)
            fee = workplaces * int(record.get("primary_rate") if record.get("primary_rate") is not None else rates["primary_rate"])
            share = workplaces * int(record.get("primary_share_rate") if record.get("primary_share_rate") is not None else rates["primary_share_rate"])
            custom_admin = record.get("admin_amount")
            admin_rate = int(record.get("admin_rate") if record.get("admin_rate") is not None else rates["admin_rate"])
            admin = (int(custom_admin) if custom_admin not in (None, "") else admin_rate) if record["admin_done_date"] else 0
            total_workplaces += workplaces
            total_fee += fee
            total_share += share
            total_admin += admin
            values = [
                record["id"], record["executor"], record["month"], record["year"], record["protocol"],
                record["organization"], workplaces, fee, share, admin, record["archive_index"] or "",
                record["assembled_date"], record["scanned_date"], record["yandex_uploaded_date"],
            ]
            for col, value in enumerate(values):
                item = QTableWidgetItem("")
                if col in (11, 12, 13):
                    item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
                    item.setCheckState(Qt.CheckState.Checked if value else Qt.CheckState.Unchecked)
                    item.setData(Qt.ItemDataRole.UserRole, record["id"])
                else:
                    item.setText(str(value if value is not None else ""))
                if col in (0, 6, 7, 8, 9):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self.table.setItem(row_num, col, item)
                if col == 4:
                    protocol_widget = QWidget(self.table)
                    protocol_layout = QHBoxLayout(protocol_widget)
                    protocol_layout.setContentsMargins(3, 0, 2, 0)
                    protocol_layout.setSpacing(4)
                    protocol_label = QLabel(str(value if value is not None else ""))
                    copy_button = QPushButton("⧉")
                    copy_button.setToolTip("Копировать номер протокола и организацию для имени файла")
                    copy_button.setAccessibleName("Копировать номер протокола и организацию")
                    copy_button.setFlat(True)
                    copy_button.setFixedSize(28, 26)
                    copy_button.clicked.connect(
                        lambda _checked=False, p=record["protocol"], o=record["organization"]:
                            self.copy_protocol_filename(p, o)
                    )
                    protocol_layout.addWidget(protocol_label, 1)
                    protocol_layout.addWidget(copy_button)
                    self.table.setCellWidget(row_num, col, protocol_widget)
                elif col == 5 and str(record.get("notes") or "").strip():
                    organization_widget = QWidget(self.table)
                    organization_layout = QHBoxLayout(organization_widget)
                    organization_layout.setContentsMargins(3, 0, 3, 0)
                    organization_layout.setSpacing(6)
                    organization_label = QLabel(str(value if value is not None else ""))
                    comment_marker = QLabel("💬")
                    comment_marker.setToolTip("Комментарий: " + str(record["notes"]).strip())
                    comment_marker.setAccessibleName("Есть комментарий")
                    comment_marker.setStyleSheet("color: #52758f;")
                    organization_layout.addWidget(organization_label, 1)
                    organization_layout.addWidget(comment_marker)
                    self.table.setCellWidget(row_num, col, organization_widget)
        self.table.blockSignals(False)
        self._visible_admin_total = total_admin
        self.summary.setText(
            f"Записей: {len(rows)} · Рабочих мест: {total_workplaces} · "
            f"К получению: {total_fee:,} ₽ · Моя доля: {total_share:,} ₽ · "
            f"Админ. работа: {total_admin:,} ₽".replace(",", " ")
        )
        self._sync_bulk_yandex_checkbox(rows)

    def _sync_bulk_yandex_checkbox(self, rows):
        checkbox = getattr(self, "bulk_yandex_checkbox", None)
        if checkbox is None:
            return
        uploaded = sum(bool(record.get("yandex_uploaded_date")) for record in rows)
        total = len(rows)
        checkbox.blockSignals(True)
        checkbox.setChecked(bool(total) and uploaded == total)
        checkbox.setEnabled(bool(total))
        checkbox.setToolTip(
            f"Отмечено на Яндекс.Диске: {uploaded} из {total} отображаемых организаций. "
            "Нажмите, чтобы отметить все отображаемые или снять отметки только с них."
        )
        checkbox.blockSignals(False)

    def set_visible_yandex_status(self, checked):
        visible = []
        for row in range(self.table.rowCount()):
            id_item = self.table.item(row, 0)
            if id_item is None:
                continue
            record_id = int(id_item.text())
            status_item = self.table.item(row, 13)
            is_checked = bool(
                status_item and status_item.checkState() == Qt.CheckState.Checked
            )
            if is_checked != bool(checked):
                visible.append(record_id)

        if not visible:
            self.bulk_yandex_checkbox.blockSignals(True)
            self.bulk_yandex_checkbox.setChecked(bool(checked))
            self.bulk_yandex_checkbox.blockSignals(False)
            self.statusBar().showMessage("Для отображаемых организаций изменения не требуются.", 5000)
            return

        action = "проставлены" if checked else "сняты"
        prompt = (
            f"Будут {action} отметки «Яндекс.Диск» у {len(visible)} "
            f"изменяемых организаций, отображаемых в таблице.\n\n"
            "Организации, скрытые текущими фильтрами, не изменятся. Продолжить?"
        )
        answer = QMessageBox.question(
            self, "Массовая отметка Яндекс.Диск", prompt,
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            self.refresh_table()
            return

        stamp = date.today().isoformat() if checked else None
        try:
            for record_id in visible:
                self.db.update_status(record_id, "yandex_uploaded_date", stamp)
            self.refresh_table()
            self.statusBar().showMessage(
                f"Отметки «Яндекс.Диск» {action}: {len(visible)} организаций.", 7000
            )
        except Exception as exc:
            self.refresh_table()
            QMessageBox.critical(
                self, "Не удалось обновить отметки Яндекс.Диск",
                f"При массовом изменении произошла ошибка. Часть отметок могла сохраниться.\n\n{exc}",
            )

    def copy_protocol_filename(self, protocol, organization):
        filename = make_protocol_filename(protocol, organization)
        QApplication.clipboard().setText(filename)
        self.statusBar().showMessage("Скопировано для имени файла: " + filename, 5000)

    def update_status_from_table(self, item):
        if item.column() not in (11, 12, 13):
            return
        record_id = item.data(Qt.ItemDataRole.UserRole)
        if not record_id:
            return
        field = {11: "assembled_date", 12: "scanned_date", 13: "yandex_uploaded_date"}[item.column()]
        stamp = date.today().isoformat() if item.checkState() == Qt.CheckState.Checked else None
        try:
            self.db.update_status(int(record_id), field, stamp)
            row = item.row()
            if item.column() == 12 and stamp:
                assembled_item = self.table.item(row, 11)
                if assembled_item and assembled_item.checkState() != Qt.CheckState.Checked:
                    self.table.blockSignals(True)
                    assembled_item.setCheckState(Qt.CheckState.Checked)
                    self.table.blockSignals(False)
            if item.column() == 12:
                admin_item = self.table.item(row, 9)
                old_amount = int(admin_item.text() or 0) if admin_item else 0
                record = self.db.get_record(int(record_id))
                rates = self.db.get_rates()
                custom = record["admin_amount"] if record else None
                admin_rate = int(record["admin_rate"] if record["admin_rate"] is not None else rates["admin_rate"]) if record else rates["admin_rate"]
                new_amount = (int(custom) if custom not in (None, "") else admin_rate) if stamp else 0
                if admin_item:
                    admin_item.setText(str(new_amount))
                # Update the visible summary only; do not reload the full registry.
                if hasattr(self, "_visible_admin_total"):
                    self._visible_admin_total += new_amount - old_amount
                    self.summary.setText(self.summary.text().split(" · Админ. работа:")[0] +
                                         f" · Админ. работа: {self._visible_admin_total:,} ₽".replace(",", " "))
        except Exception as exc:
            QMessageBox.critical(self, "Не удалось сохранить статус", str(exc))

    def selected_record_id(self):
        row = self.table.currentRow()
        if row < 0:
            return None
        item = self.table.item(row, 0)
        return int(item.text()) if item else None

    def add_record(self):
        dialog = RecordDialog(self, executors=self.db.list_executors())
        if dialog.exec() == QDialog.DialogCode.Accepted:
            try:
                data = dialog.data()
                self.db.add_record(data)
                self.refresh_table()
                year_combo = self.filter_boxes.get("year")
                if year_combo:
                    idx = year_combo.findData(str(data["year"]))
                    if idx >= 0:
                        year_combo.setCurrentIndex(idx)
            except ValueError as exc:
                QMessageBox.warning(self, "Дубликат протокола", str(exc))

    def edit_record(self, *_):
        record_id = self.selected_record_id()
        if not record_id:
            QMessageBox.information(self, "Запись не выбрана", "Выберите строку в таблице.")
            return
        record = self.db.get_record(record_id)
        dialog = RecordDialog(self, dict(record), self.db.list_executors())
        if dialog.exec() == QDialog.DialogCode.Accepted:
            try:
                self.db.update_record(record_id, dialog.data())
                self.refresh_table()
            except ValueError as exc:
                QMessageBox.warning(self, "Дубликат протокола", str(exc))

    def delete_record(self):
        record_id = self.selected_record_id()
        if not record_id:
            QMessageBox.information(self, "Запись не выбрана", "Выберите строку в таблице.")
            return
        answer = QMessageBox.question(self, "Удалить запись", "Удалить выбранную запись?")
        if answer == QMessageBox.StandardButton.Yes:
            self.db.delete_record(record_id)
            self.refresh_table()

    def manage_batches(self):
        dialog = BatchManagerDialog(self, self.db)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.statusBar().showMessage("Данные партий сохранены.", 5000)

    def import_archive(self):
        default = ARCHIVE_JOURNAL_DEFAULT if Path(ARCHIVE_JOURNAL_DEFAULT).exists() else str(APP_DATA)
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите журнал архивных дел", default, "Excel (*.xlsx *.xlsm)"
        )
        if not path:
            return
        try:
            rows = read_archive_journal(path)
            result = self.db.import_archive_rows(rows)
            self.statusBar().showMessage(
                f'Архив: добавлено {result["added"]}, уже были {result["updated"]}, пропущено {result["skipped"]}.', 10000
            )
            QMessageBox.information(
                self, "Импорт завершён",
                f'Строк прочитано: {len(rows)}\nДобавлено: {result["added"]}\n'
                f'Уже были в базе: {result["updated"]}\nПропущено: {result["skipped"]}'
            )
            self.refresh_table()
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка импорта", str(exc))

    def import_legacy(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите книгу учёта", str(APP_DATA), "Excel (*.xlsx *.xlsm)"
        )
        if not path:
            return
        answer = QMessageBox.question(
            self, "Загрузка отчетности",
            "Будут загружены только название организации, количество рабочих мест, "
            "номер протокола, исполнитель и месяц. Суммы, статусы и контроль партий "
            "программа рассчитает самостоятельно. Повторные протоколы будут пропущены. Продолжить?"
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            result = self.db.import_legacy_workbook(path)
            self.refresh_table()
            QMessageBox.information(
                self, "Загрузка завершена",
                f'Добавлено записей: {result["imported"]}\n'
                f'Пропущено повторных протоколов: {result.get("skipped", 0)}\n'
                "Все суммы, статусы и контроль партий рассчитываются в программе."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка импорта", str(exc))

    def export_reports(self):
        records = [dict(r) for r in self.db.list_records()]
        if not records:
            QMessageBox.information(self, "Нет данных", "Сначала добавьте или загрузите организации.")
            return
        years = sorted({int(r.get("year") or date.today().year) for r in records}, reverse=True)
        current_filter = self.filter_boxes["year"].currentData()
        default_year = int(current_filter) if current_filter and str(current_filter).isdigit() and int(current_filter) in years else years[0]
        batches = [dict(b) for b in self.db.list_batches()]
        preview = ReportPreviewDialog(self, records, batches, years, default_year, self.db.get_rates(), self.db)
        preview.exec()

    def refresh_scan_queue(self):
        files = self.file_manager.get_new_files()
        selected_path = self.current_pdf
        self.scan_queue.blockSignals(True)
        self.scan_queue.clear()
        for path in files:
            item = QListWidgetItem(path.name)
            item.setData(Qt.ItemDataRole.UserRole, str(path))
            self.scan_queue.addItem(item)
            if selected_path and str(path) == str(selected_path):
                self.scan_queue.setCurrentItem(item)
        if self.scan_queue.count() and self.scan_queue.currentRow() < 0:
            self.scan_queue.setCurrentRow(0)
        self.scan_queue.blockSignals(False)
        if not files:
            self.current_pdf = None
            self.scan_file_label.setText("Новых PDF нет")
        else:
            self.scan_file_label.setText(f"В папке новых PDF: {len(files)}")
            if self.current_pdf is None:
                self.current_pdf = files[0]
        self._update_scan_button()
        self.render_pdf_preview()
        if self.current_pdf and str(self.current_pdf) != self.ocr_pdf_path:
            self._recognize_current_pdf()
        elif not self.current_pdf:
            self.ocr_pdf_path = None

    def select_pdf(self, current, _previous=None):
        if current:
            self.current_pdf = Path(current.data(Qt.ItemDataRole.UserRole))
            self.preview_page_index = 0
            self.render_pdf_preview()
            self._recognize_current_pdf()
        else:
            self.current_pdf = None
            self.clear_pdf_preview()
        self._update_scan_button()

    def clear_pdf_preview(self):
        self.preview_page_count = 0
        self.preview_page_index = 0
        self.preview_image.clear()
        self.preview_image.setText("Выберите PDF для просмотра")
        self.preview_page_label.setText("Страница —")
        self.preview_prev_button.setEnabled(False)
        self.preview_next_button.setEnabled(False)
        self.preview_zoom_label.setText("Вписать")
        self.preview_zoom_out_button.setEnabled(False)
        self.preview_zoom_in_button.setEnabled(False)

    def _fit_preview_on_resize(self):
        if self.current_pdf:
            self.render_pdf_preview()

    def zoom_preview(self, factor):
        self.preview_zoom = max(0.25, min(4.0, self.preview_zoom * factor))
        self.render_pdf_preview()

    def fit_preview(self):
        self.preview_zoom = 1.0
        self.render_pdf_preview()

    def render_pdf_preview(self):
        if not self.current_pdf:
            self.clear_pdf_preview()
            return
        try:
            import fitz

            with fitz.open(str(self.current_pdf)) as document:
                self.preview_page_count = len(document)
                if self.preview_page_count == 0:
                    self.clear_pdf_preview()
                    self.preview_image.setText("В PDF нет страниц")
                    return
                self.preview_page_index = max(
                    0, min(self.preview_page_index, self.preview_page_count - 1)
                )
                pdf_page = document.load_page(self.preview_page_index)
                viewport = self.preview_scroll.viewport().size()
                available_width = max(1, viewport.width() - 24)
                available_height = max(1, viewport.height() - 24)
                fit_scale = min(
                    available_width / max(1, pdf_page.rect.width),
                    available_height / max(1, pdf_page.rect.height),
                )
                scale = max(0.1, min(4.0, fit_scale * self.preview_zoom))
                pixmap_data = pdf_page.get_pixmap(
                    matrix=fitz.Matrix(scale, scale), alpha=False
                )
                image = QImage(
                    pixmap_data.samples,
                    pixmap_data.width,
                    pixmap_data.height,
                    pixmap_data.stride,
                    QImage.Format.Format_RGB888,
                ).copy()
                preview_pixmap = QPixmap.fromImage(image)
                self.preview_image.setPixmap(preview_pixmap)
                self.preview_image.resize(preview_pixmap.size())
            self.preview_page_label.setText(
                f"Страница {self.preview_page_index + 1} из {self.preview_page_count}"
            )
            self.preview_zoom_label.setText(f"{round(self.preview_zoom * 100)}%")
            self.preview_zoom_out_button.setEnabled(self.preview_zoom > 0.25)
            self.preview_zoom_in_button.setEnabled(self.preview_zoom < 4.0)
            self.preview_prev_button.setEnabled(self.preview_page_index > 0)
            self.preview_next_button.setEnabled(
                self.preview_page_index < self.preview_page_count - 1
            )
        except Exception as exc:
            self.preview_page_count = 0
            self.preview_page_label.setText("Не удалось открыть PDF")
            self.preview_image.setPixmap(QPixmap())
            self.preview_image.setText(f"Ошибка предпросмотра:\n{exc}")
            self.preview_prev_button.setEnabled(False)
            self.preview_next_button.setEnabled(False)

    def show_previous_preview_page(self):
        if self.preview_page_index > 0:
            self.preview_page_index -= 1
            self.render_pdf_preview()

    def show_next_preview_page(self):
        if self.preview_page_index < self.preview_page_count - 1:
            self.preview_page_index += 1
            self.render_pdf_preview()

    def _recognize_current_pdf(self):
        if not self.current_pdf:
            return
        self.ocr_pdf_path = str(self.current_pdf)
        self.current_archive_record = None
        self.archive_results.clear()
        self.archive_detail.setText("Проверяем распознанный номер.")
        self.ocr_status.setText("Распознаём номер протокола на первой странице…")
        self._update_scan_button()
        try:
            candidates = recognize_protocol_candidates(self.current_pdf)
            if not candidates:
                self.ocr_status.setText(
                    "Не удалось распознать номер протокола. Введите его вручную и нажмите «Найти»."
                )
                return

            self.scan_protocol.setText(candidates[0])
            for candidate in candidates:
                matches = self.db.find_archive(candidate)
                exact_matches = [
                    row for row in matches
                    if normalize_protocol(row["protocol"]) == normalize_protocol(candidate)
                ]
                if exact_matches:
                    self.scan_protocol.setText(candidate)
                    self.search_archive(quiet=True, exact_only=True)
                    self.ocr_status.setText(
                        f"Распознан номер {candidate}. Проверьте найденную организацию перед переименованием."
                    )
                    return

            self.ocr_status.setText(
                f"Распознан номер {candidates[0]}, но точная запись в архивном журнале не найдена. "
                "Проверьте номер или выполните поиск вручную."
            )
        except Exception as exc:
            pdf_path = str(self.current_pdf) if self.current_pdf else None
            self.ocr_pdf_path = None
            self.ocr_status.setText(
                f"Файл пока не готов для распознавания: {exc}. Повторяем попытку…"
            )
            if pdf_path:
                if self.ocr_retry_path != pdf_path:
                    self.ocr_retry_path = pdf_path
                    self.ocr_retry_count = 0
                if self.ocr_retry_count < 5:
                    self.ocr_retry_count += 1
                    QTimer.singleShot(
                        1000,
                        lambda path=pdf_path: self._retry_ocr_when_ready(path),
                    )
                else:
                    self.ocr_status.setText(
                        f"Не удалось прочитать PDF: {exc}. "
                        "Проверьте файл или выберите его повторно."
                    )
        else:
            self.ocr_retry_path = None
            self.ocr_retry_count = 0
        finally:
            self._update_scan_button()

    def _retry_ocr_when_ready(self, pdf_path):
        if (
            self.current_pdf
            and str(self.current_pdf) == pdf_path
            and self.ocr_pdf_path != pdf_path
        ):
            self._recognize_current_pdf()

    def search_archive(self, quiet=False, exact_only=False):
        protocol = self.scan_protocol.text().strip()
        self.archive_results.clear()
        self.current_archive_record = None
        if not protocol:
            if not quiet:
                QMessageBox.warning(self, "Введите номер", "Укажите номер протокола для поиска.")
            return
        matches = self.db.find_archive(protocol)
        if exact_only:
            matches = [
                row for row in matches
                if normalize_protocol(row["protocol"]) == normalize_protocol(protocol)
            ]
        if not matches:
            if not quiet:
                QMessageBox.information(
                    self, "Не найдено",
                    "Совпадений нет. Проверьте, что импортирована актуальная версия архивного журнала."
                )
            self.archive_detail.setText("Совпадений нет.")
            self._update_scan_button()
            return
        for record in matches:
            item = QListWidgetItem(
                f'{record["protocol"]} — {record["organization"]} — {record["archive_index"]}'
            )
            item.setData(Qt.ItemDataRole.UserRole, dict(record))
            self.archive_results.addItem(item)
        if len(matches) == 1:
            self.archive_results.setCurrentRow(0)
        else:
            self.archive_detail.setText(f"Найдено совпадений: {len(matches)}. Выберите нужную организацию.")
        self._update_scan_button()

    def select_archive_record(self, current, _previous=None):
        self.current_archive_record = current.data(Qt.ItemDataRole.UserRole) if current else None
        if self.current_archive_record:
            rec = self.current_archive_record
            self.archive_detail.setText(
                f'Организация: {rec["organization"]}\nПротокол: {rec["protocol"]}\nИндекс дела: {rec["archive_index"]}'
            )
        self._update_scan_button()

    def _update_scan_button(self):
        if hasattr(self, "rename_button"):
            self.rename_button.setEnabled(bool(self.current_pdf and self.current_archive_record))

    def move_scanned_pdf(self):
        if not self.current_pdf or not self.current_archive_record:
            return
        rec = self.current_archive_record
        answer = QMessageBox.question(
            self, "Подтверждение",
            f'Перенести файл {self.current_pdf.name}?\n\n{rec["organization"]}\n'
            f'Протокол: {rec["protocol"]}\nИндекс дела: {rec["archive_index"]}'
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            destination = self.file_manager.move_pdf(self.current_pdf, rec["archive_index"])
            marked = self.db.mark_scanned(
                rec["protocol"], rec["organization"], str(destination), date.today().isoformat()
            )
            if marked:
                QMessageBox.information(
                    self, "Готово",
                    f"Файл сохранён:\n{destination}\n\nОтметка «Отсканировано» проставлена."
                )
            else:
                QMessageBox.warning(
                    self, "Файл сохранён, но запись не найдена",
                    f"PDF перемещён в папку готовых сканов:\n{destination}\n\n"
                    "Но в основной таблице не найдена запись с таким номером протокола "
                    "и названием организации. Автоматическая отметка «Отсканировано» "
                    "не проставлена. Найдите нужную строку в таблице и отметьте её вручную."
                )
            self.current_pdf = None
            self.current_archive_record = None
            self.archive_detail.setText("Файл обработан. Выберите следующий PDF.")
            self.refresh_scan_queue()
            self.refresh_table()
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка обработки PDF", str(exc))

    def closeEvent(self, event):
        try:
            self.watcher.stop()
            self._backup_timer.stop()
            self.backup_path.parent.mkdir(parents=True, exist_ok=True)
            self.db.backup_to(self.backup_path)
        finally:
            self.db.close()
        super().closeEvent(event)