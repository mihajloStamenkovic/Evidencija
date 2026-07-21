"""PySide6 aplikacija za izbor PDF i Excel ulaza."""

from __future__ import annotations

import sys
import re
import calendar
import logging
import logging.handlers
import os
from collections.abc import Callable
from contextlib import contextmanager
from dataclasses import dataclass, field as dataclass_field, replace
from datetime import date, datetime, timedelta
from enum import Enum
from pathlib import Path

import pdfplumber
import pythoncom
import win32api
import win32com.client
import win32con
import win32event
import win32process
from pywintypes import com_error
from PySide6.QtCore import QDate, QSettings, QThread, Qt, Signal
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QStyle,
    QVBoxLayout,
    QWidget,
)


EXCEL_FILTER = "Excel fajlovi (*.xlsx *.xlsm *.xls *.xlsb);;Svi fajlovi (*.*)"
PDF_FILTER = "PDF fajlovi (*.pdf);;Svi fajlovi (*.*)"
SUPPORTED_EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xls", ".xlsb"}

# Aplikacijski log: greške (sa traceback-om) idu u fajl pored UI poruke, pa postoji
# trag i kad korisnik samo zatvori poruku. Vidi `_configure_logging`.
log = logging.getLogger("evidencija")


def _configure_logging() -> None:
    """Postavlja rotirajući log fajl u %LOCALAPPDATA%/EvidencijaV2/app.log.

    Idempotentno (bezbedno za višestruki poziv). Ako fajl-handler ne može da se
    napravi (npr. nedostupan direktorijum), pada na stderr da log nikad ne sruši app.
    """
    if log.handlers:
        return
    log.setLevel(logging.INFO)
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "EvidencijaV2"
    try:
        base.mkdir(parents=True, exist_ok=True)
        handler: logging.Handler = logging.handlers.RotatingFileHandler(
            base / "app.log", maxBytes=1_000_000, backupCount=3, encoding="utf-8"
        )
    except OSError:
        handler = logging.StreamHandler()
    handler.setFormatter(
        logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s")
    )
    log.addHandler(handler)


class Month(Enum):
    """Mesec za koji se vodi evidencija."""

    JANUAR = 1
    FEBRUAR = 2
    MART = 3
    APRIL = 4
    MAJ = 5
    JUN = 6
    JUL = 7
    AVGUST = 8
    SEPTEMBAR = 9
    OKTOBAR = 10
    NOVEMBAR = 11
    DECEMBAR = 12


@dataclass
class Field:
    """Vrednost ćelije zajedno sa bojama za njen prikaz u Excelu."""

    value: str = ""
    fontColor: str = "#000000"
    backgroundColor: str = "#FFFFFF"


@dataclass
class CustomDate:
    """Evidencija jednog dana zaposlenog."""

    day: int
    month: Month | None = None
    year: int | None = None
    checkIn: Field = dataclass_field(default_factory=Field)
    checkOut: Field = dataclass_field(default_factory=Field)
    businessLeave: Field = dataclass_field(default_factory=Field)
    businessLeaveReturn: Field = dataclass_field(default_factory=Field)
    personalLeave: Field = dataclass_field(default_factory=Field)
    personalLeaveReturn: Field = dataclass_field(default_factory=Field)
    # Tačno kada je odlazak sistemski „Auto exit" (nije stvarno očitavanje kartice):
    # vreme se ne upisuje ni u CHECK OUT ni u službeni povratak, a dan se izuzima
    # iz „fali odlazak" markera.
    auto_exit: bool = False

    def __setattr__(self, name: str, value: object) -> None:
        if name == "month" and value is not None and not isinstance(value, Month):
            value = Month(value)
        super().__setattr__(name, value)


@dataclass
class Employee:
    """Podaci o zaposlenom i njegovoj evidenciji za odabrani mesec."""

    name: str
    dates: list[CustomDate]
    department: str
    month: Month
    # Radno vreme zaposlenog (iz sheet-a ZAPOSLENI, kolone E i F). Prazne kolone
    # daju podrazumevano 8:00–16:00. Po ovim vremenima se računa kašnjenje:
    # kasni ulaz (CHECK IN > workStart) i rani izlaz (CHECK OUT < workEnd).
    workStart: str = "8:00"
    workEnd: str = "16:00"

    def __setattr__(self, name: str, value: object) -> None:
        """Pretvara numerički mesec u odgovarajući Month enum."""
        if name == "month" and not isinstance(value, Month):
            value = Month(value)
        super().__setattr__(name, value)


class PdfMappingError(ValueError):
    """PDF ne sadrži strukturu potrebnu za kreiranje Employee objekta."""


class EmployeeAbsentError(ValueError):
    """Zaposleni je prepoznat u PDF-u, ali nema nijedan dolazak (sva polja su --:--)."""

    def __init__(self, employee_name: str) -> None:
        super().__init__(f"{employee_name} nije došao na posao.")
        self.employee_name = employee_name


class IgnoredUserError(ValueError):
    """Strana pripada korisniku koji se namerno ne obrađuje (npr. sale za sastanke)."""


@dataclass
class PdfReadResult:
    """Zaposleni uspešno pročitani iz PDF-a i strane koje nisu mogle da se mapiraju."""

    employees: list[Employee]
    skipped_pages: list[str]
    absent_employees: list[str] = dataclass_field(default_factory=list)


class PdfEmployeeMapper:
    """Mapira Jantar/Codeks evidenciju dolazaka iz PDF-a u Employee model."""

    # Format je M/D/YYYY (američki poredak) — named grupe sprečavaju zamenu meseca i dana.
    DATE_PATTERN = re.compile(
        r"^[A-Za-z]{0,3}(?P<month>\d{1,2})/(?P<day>\d{1,2})/(?P<year>\d{4})$"
    )
    TIME_PATTERN = re.compile(r"(\d{1,2}:\d{2})")
    NAME_SEPARATOR_PATTERN = re.compile(r"(?<=[a-zčćšđž])(?=[A-ZČĆŠĐŽ])")
    # "User" vrednosti koje ne predstavljaju zaposlenog (sale za sastanke i sl.) i
    # treba ih u potpunosti preskočiti. Poredi se po normalizovanom prefiksu
    # (mala slova, bez razmaka i znakova): npr. "MeetingroomI", "Meeting roomII".
    IGNORED_USER_PREFIXES = ("meetingroom",)

    # Granice (x/top koordinate u PDF tačkama) prema fiksnom layout-u izveštaja.
    NAME_LABEL_MAX_X = 200  # oznaka ("User", "Supervisor") leži levo od ove x granice
    VALUE_MAX_X = 400  # desna granica vrednosti uz oznaku (pre desne polovine strane)
    DATE_COLUMN_MAX_X = 100  # datum dana je u prvoj koloni, levo od ove granice
    START_COLUMN = (100, 250)  # x opseg kolone sa dolaskom (vreme + akcija)
    END_COLUMN = (250, 400)  # x opseg kolone sa odlaskom (vreme + akcija)
    STATISTIC_MIN_X = 450  # statistika reda (Weekend/Absent…) je desno od ove granice
    TABLE_TOP_MIN_Y = 120  # redovi tabele dolazaka počinju ispod zaglavlja strane
    SAME_LINE_TOLERANCE = 1  # reči u istom redu uz oznaku (razlika u top < ovoga)
    LINE_GROUP_TOLERANCE = 2  # grupisanje reči u isti red (razlika u top <= ovoga)

    def map_pdf(self, pdf_path: Path) -> PdfReadResult:
        try:
            with pdfplumber.open(pdf_path) as pdf:
                if not pdf.pages:
                    raise PdfMappingError("PDF nema nijednu stranu.")

                employees: list[Employee] = []
                skipped_pages: list[str] = []
                absent_employees: list[str] = []
                for page_number, page in enumerate(pdf.pages, start=1):
                    try:
                        employees.append(self._map_page(page.extract_words(use_text_flow=True)))
                    except IgnoredUserError:
                        continue
                    except EmployeeAbsentError as absent:
                        absent_employees.append(absent.employee_name)
                    except PdfMappingError as error:
                        skipped_pages.append(f"PDF strana {page_number}: {error}")
        except OSError as error:
            raise PdfMappingError(f"PDF nije moguće otvoriti: {error}") from error

        if not employees and not absent_employees:
            raise PdfMappingError("Nijedna PDF strana nije mogla da se mapira u zaposlenog.")
        return PdfReadResult(
            employees=employees,
            skipped_pages=skipped_pages,
            absent_employees=absent_employees,
        )

    def _map_page(self, words: list[dict[str, object]]) -> Employee:
        if self._is_ignored_user(words):
            raise IgnoredUserError()
        employee_name = self._format_name(self._value_right_of_label(words, "User"))
        dates, last_date = self._extract_daily_records(words)
        if not employee_name:
            raise PdfMappingError("Nije pronađeno ime zaposlenog u PDF-u.")
        if not self._has_attendance(dates):
            # Ime je prepoznato, ali nijedan datum nema vreme (sva polja su --:--):
            # zaposleni nije došao na posao.
            raise EmployeeAbsentError(employee_name)

        dates.sort(
            key=lambda item: (
                item.year or date.today().year,
                item.month.value if item.month else 0,
                item.day,
            )
        )
        current_month = dates[-1].month
        if current_month is None:
            raise PdfMappingError("Nije moguće odrediti mesec dnevne evidencije.")
        self._mark_missing_checkouts(dates, last_date)
        return Employee(
            name=employee_name,
            dates=dates,
            department="",
            month=current_month,
        )

    @staticmethod
    def _mark_missing_checkouts(
        dates: list[CustomDate], last_date: "tuple[int, int, int] | None"
    ) -> None:
        """Označava nedostajuću odjavu praznim crvenim CHECK OUT poljem.

        Dan koji ima check-in ali nema check-out dobija praznu CHECK OUT ćeliju sa
        crvenom pozadinom (oznaka „fali odlazak"). Izuzima se samo POSLEDNJI kalendarski
        dan izveštaja (`last_date` = (godina, mesec, dan), računa i Weekend/Absent redove
        koji ne prave record): to je „danas", zaposleni možda još nije završio smenu pa
        odjava legitimno fali. Raniji dani se boje i kad „danas" nema svoj record (npr.
        danas je Absent) — inače bi juče pogrešno palo u izuzetak. Auto-exit dani se
        takođe preskaču — CHECK OUT na njima ostaje potpuno prazan (belo).
        """
        for record in dates:
            record_key = (
                record.year,
                record.month.value if record.month else 0,
                record.day,
            )
            if last_date is not None and record_key == last_date:
                continue  # poslednji dan izveštaja („danas") — odjava još može da stigne
            if record.auto_exit:
                continue
            if record.checkIn.value and not record.checkOut.value:
                record.checkOut = Field(backgroundColor="#FF0000")

    @staticmethod
    def _has_attendance(dates: list[CustomDate]) -> bool:
        """Tačno ako bar jedan datum ima upisano vreme (nije sve --:--)."""
        return any(
            record.checkIn.value
            or record.checkOut.value
            or record.businessLeave.value
            or record.businessLeaveReturn.value
            or record.personalLeave.value
            or record.personalLeaveReturn.value
            for record in dates
        )

    def _is_ignored_user(self, words: list[dict[str, object]]) -> bool:
        """Tačno kada "User" vrednost pripada sali za sastanke ili sl. korisniku.

        Vrednost se uzima u celosti (sve reči desno od oznake "User") jer naziv
        sale može biti razbijen na više reči (npr. "Meeting roomII-kartica…").
        """
        full_value = self._full_value_right_of_label(words, "User")
        normalized = re.sub(r"[^a-z0-9]", "", full_value.lower())
        return normalized.startswith(self.IGNORED_USER_PREFIXES)

    @classmethod
    def _full_value_right_of_label(cls, words: list[dict[str, object]], label: str) -> str:
        """Spaja sve reči desno od oznake u istom redu (do desne polovine strane)."""
        label_candidates = [
            word
            for word in words
            if word["text"] == label and float(word["x0"]) < cls.NAME_LABEL_MAX_X
        ]
        if not label_candidates:
            return ""

        label_word = min(label_candidates, key=lambda word: float(word["top"]))
        same_line = sorted(
            (
                word
                for word in words
                if abs(float(word["top"]) - float(label_word["top"])) < cls.SAME_LINE_TOLERANCE
                and float(label_word["x1"]) < float(word["x0"]) < cls.VALUE_MAX_X
            ),
            key=lambda word: float(word["x0"]),
        )
        return " ".join(str(word["text"]) for word in same_line)

    @classmethod
    def _value_right_of_label(cls, words: list[dict[str, object]], label: str) -> str:
        label_candidates = [
            word
            for word in words
            if word["text"] == label and float(word["x0"]) < cls.NAME_LABEL_MAX_X
        ]
        if not label_candidates:
            return ""

        label_word = min(label_candidates, key=lambda word: float(word["top"]))
        same_line = [
            word
            for word in words
            if abs(float(word["top"]) - float(label_word["top"])) < cls.SAME_LINE_TOLERANCE
            and float(word["x0"]) > float(label_word["x1"])
        ]
        if not same_line:
            return ""
        return str(min(same_line, key=lambda word: float(word["x0"]))["text"])

    def _extract_daily_records(
        self, words: list[dict[str, object]]
    ) -> "tuple[list[CustomDate], tuple[int, int, int] | None]":
        """Vraća (dnevni recordi, poslednji kalendarski dan izveštaja).

        `last_date` = (godina, mesec, dan) najkasnijeg reda u tabeli — uključuje i
        Weekend/Absent redove koji ne prave record. Koristi ga `_mark_missing_checkouts`
        da izuzme „danas" (poslednji dan) i onda kad danas nema svoj record.
        """
        lines = self._group_words_into_lines(words)
        table_lines = [line for line in lines if float(line[0]["top"]) > self.TABLE_TOP_MIN_Y]

        records: dict[tuple[int, int, int], CustomDate] = {}
        current_key: tuple[int, int, int] | None = None
        last_date: tuple[int, int, int] | None = None

        for line in table_lines:
            date_word = next(
                (
                    w
                    for w in line
                    if float(w["x0"]) < self.DATE_COLUMN_MAX_X
                    and self.DATE_PATTERN.fullmatch(str(w["text"]))
                ),
                None,
            )
            start_time, start_action = self._time_and_action_in_column(line, *self.START_COLUMN)
            end_time, end_action = self._time_and_action_in_column(line, *self.END_COLUMN)

            if date_word is not None:
                m = self.DATE_PATTERN.fullmatch(str(date_word["text"]))
                if m is None:
                    continue
                day = int(m.group("day"))
                month_num = int(m.group("month"))
                year_val = int(m.group("year"))
                # Prati poslednji kalendarski dan izveštaja PRE Weekend/Absent provere:
                # ti redovi nose datum ali ne prave record, a „danas" (poslednji dan)
                # može baš da bude Absent — tada juče ne sme da padne u izuzetak.
                row_key = (year_val, month_num, day)
                if last_date is None or row_key > last_date:
                    last_date = row_key
                statistic = self._statistic_in_line(line)
                if "Weekend" in statistic or "Absent" in statistic:
                    current_key = None
                    continue
                current_key = row_key
                record = CustomDate(day=day, month=month_num, year=year_val)
                records[current_key] = record
                self._apply_row_to_record(record, start_time, start_action, end_time, end_action)
            elif current_key is not None and (start_time or end_time):
                self._apply_row_to_record(records[current_key], start_time, start_action, end_time, end_action)

        return list(records.values()), last_date

    @classmethod
    def _group_words_into_lines(
        cls,
        words: list[dict[str, object]],
    ) -> list[list[dict[str, object]]]:
        sorted_words = sorted(words, key=lambda w: float(w["top"]))
        lines: list[list[dict[str, object]]] = []
        current_line: list[dict[str, object]] = []
        current_top: float | None = None
        for word in sorted_words:
            top = float(word["top"])
            if current_top is None or abs(top - current_top) > cls.LINE_GROUP_TOLERANCE:
                if current_line:
                    lines.append(current_line)
                current_line = [word]
                current_top = top
            else:
                current_line.append(word)
        if current_line:
            lines.append(current_line)
        return lines

    def _time_and_action_in_column(
        self, line_words: list[dict[str, object]], min_x: float, max_x: float
    ) -> tuple[str, str]:
        time_str = ""
        action_parts: list[str] = []
        for word in line_words:
            x = float(word["x0"])
            if not (min_x <= x < max_x):
                continue
            text = str(word["text"])
            m = self.TIME_PATTERN.search(text)
            if m:
                if not time_str:
                    time_str = m.group(1)
                remaining = (text[: m.start()] + " " + text[m.end() :]).strip()
                if remaining and remaining != "--:--":
                    action_parts.append(remaining)
            elif text != "--:--":
                action_parts.append(text)
        return time_str, " ".join(action_parts)

    @classmethod
    def _statistic_in_line(cls, line_words: list[dict[str, object]]) -> str:
        candidates = sorted(
            (w for w in line_words if float(w["x0"]) > cls.STATISTIC_MIN_X),
            key=lambda w: float(w["x0"]),
        )
        return " ".join(str(w["text"]) for w in candidates)

    @staticmethod
    def _make_field(time: str, action: str) -> Field:
        # Kašnjenje (crvena pozadina) se NE određuje ovde: računa ga ExcelUpdater
        # po individualnom radnom vremenu zaposlenog (kolone E/F sheet-a ZAPOSLENI).
        # Ovde se očuva samo crveni font za ručno korigovano vreme („*" prefiks).
        if not time:
            return Field()
        if "*" in action:
            return Field(value=time, fontColor="#FF0000")
        return Field(value=time)

    @staticmethod
    def _is_auto_exit(action: str) -> bool:
        """Tačno kada je odlazak sistemski „Auto exit" (token „...Autoexit").

        Razlikuje se od običnog odlaska („Exit"): auto-exit znači da osoba nije
        stvarno odjavila karticu, pa se vreme ne tretira kao odlazak.
        """
        return "auto" in action.lower()

    def _apply_row_to_record(
        self,
        record: CustomDate,
        start_time: str,
        start_action: str,
        end_time: str,
        end_action: str,
    ) -> None:
        if "Error" in start_action or "Error" in end_action:
            return
        # Auto-exit se ne upisuje ni kao odlazak ni kao službeni/privatni povratak:
        # poništi vreme odlaska i obeleži dan da preskoči „fali odlazak" marker.
        if self._is_auto_exit(end_action):
            record.auto_exit = True
            end_time, end_action = "", ""
        if "Sluzbeno" in start_action:
            record.businessLeave = self._make_field(start_time, start_action)
            if end_time:
                record.businessLeaveReturn = self._make_field(end_time, end_action)
        elif "Privatno" in start_action:
            record.personalLeave = self._make_field(start_time, start_action)
            if end_time:
                record.personalLeaveReturn = self._make_field(end_time, end_action)
        else:
            if start_time:
                record.checkIn = self._make_field(start_time, start_action)
            if end_time:
                if "Privatno" in end_action:
                    record.personalLeave = self._make_field(end_time, end_action)
                elif "Sluzbeno" in end_action:
                    record.businessLeave = self._make_field(end_time, end_action)
                else:
                    record.checkOut = self._make_field(end_time, end_action)

    def _format_name(self, raw_name: str) -> str:
        return self.NAME_SEPARATOR_PATTERN.sub(" ", raw_name).strip()


class ExcelUpdateError(ValueError):
    """Excel evidencija ne može da se ažurira prema zadatim pravilima."""


@dataclass(frozen=True)
class TableLocation:
    """Pozicija jedne mesečne tabele zaposlenog u department sheet-u."""

    sheet_name: str
    row: int
    column: int
    month: Month
    day_count: int
    employee_name: str = ""


@dataclass
class ExcelUpdateReport:
    """Rezultat ažuriranja izabranog Excel fajla."""

    updated_employees: int = 0
    written_fields: int = 0
    created_sheets: list[str] = dataclass_field(default_factory=list)
    created_tables: list[str] = dataclass_field(default_factory=list)
    skipped_employees: list[str] = dataclass_field(default_factory=list)
    skipped_tables: list[str] = dataclass_field(default_factory=list)
    preserved_cells: list[str] = dataclass_field(default_factory=list)
    department_changes: list[str] = dataclass_field(default_factory=list)

    def as_text(self, pdf_skipped_pages: list[str]) -> str:
        lines = [
            f"Ažurirani zaposleni: {self.updated_employees}",
            f"Upisana polja: {self.written_fields}",
        ]
        if self.created_sheets:
            lines.append(f"Novi sheet-ovi: {', '.join(self.created_sheets)}")
        if self.created_tables:
            lines.append(f"Nove tabele: {', '.join(self.created_tables)}")
        if self.department_changes:
            lines.append("Promena odeljenja (nova tabela u novom odeljenju):")
            lines.extend(f"• {item}" for item in self.department_changes)
        if self.preserved_cells:
            lines.append("Sačuvan ručni unos (nije pregažen):")
            lines.extend(f"• {item}" for item in self.preserved_cells)
        if self.skipped_tables:
            lines.append("Tabele koje fale (PDF ne kreira — koristi 'Generiši tabele'):")
            lines.extend(f"• {item}" for item in self.skipped_tables)
        if self.skipped_employees:
            lines.append("Preskočeni zaposleni:")
            lines.extend(f"• {item}" for item in self.skipped_employees)
        if pdf_skipped_pages:
            lines.append("Neobrađene PDF strane:")
            lines.extend(f"• {item}" for item in pdf_skipped_pages)
        return "\n".join(lines)


@dataclass(frozen=True)
class RegistryEntry:
    """Jedan red sheet-a ZAPOSLENI sa pozicijom (radi upisa nazad)."""

    name: str
    department: str
    alias: str
    work_start: str
    work_end: str
    row: int

    @property
    def table_name(self) -> str:
        """Ime pod kojim su tabele zaposlenog kreirane (alias ako postoji)."""
        return self.alias or self.name


@dataclass
class DepartmentChangeReport:
    """Rezultat promene odeljenja jednog zaposlenog."""

    employee_name: str
    old_department: str
    new_department: str
    moved_tables: list[str] = dataclass_field(default_factory=list)
    created_sheet: bool = False


@dataclass
class NewEmployeeReport:
    """Rezultat dodavanja novog zaposlenog u ZAPOSLENI i kreiranja tabele."""

    employee_name: str
    department: str
    created_sheet: bool = False
    created_table: str | None = None
    table_note: str | None = None


@dataclass
class GenerateTablesReport:
    """Rezultat grupnog generisanja mesečnih tabela za sve zaposlene."""

    month: Month
    created_sheets: list[str] = dataclass_field(default_factory=list)
    created_tables: list[str] = dataclass_field(default_factory=list)
    existing_tables: list[str] = dataclass_field(default_factory=list)
    skipped_employees: list[str] = dataclass_field(default_factory=list)

    def as_text(self) -> str:
        lines = [
            f"Mesec: {self.month.name.capitalize()}",
            f"Kreirano tabela: {len(self.created_tables)}",
        ]
        if self.created_sheets:
            lines.append(f"Novi sheet-ovi: {', '.join(self.created_sheets)}")
        lines.extend(f"• {item}" for item in self.created_tables)
        if self.existing_tables:
            lines.append(f"Već postojale (preskočeno): {len(self.existing_tables)}")
        if self.skipped_employees:
            lines.append("Preskočeni zaposleni:")
            lines.extend(f"• {item}" for item in self.skipped_employees)
        return "\n".join(lines)


@dataclass
class HolidayReport:
    """Rezultat upisa praznika (DP/VP) svim zaposlenima."""

    kind: str
    name: str
    written_blocks: int = 0
    skipped: list[str] = dataclass_field(default_factory=list)


@dataclass
class MonthlyReportRow:
    """Jedan red mesečnog izveštaja — zbirovi dana po kategoriji za zaposlenog.

    Polja brojača puni `ExcelUpdater._classify_report_block`; `name`/`department`
    se dodaju u `collect_monthly_report`. `note` nosi napomenu (npr. nema tabele).
    """

    name: str = ""
    department: str = ""
    working_days: int = 0   # normalni radni dani (pon–pet minus praznici)
    worked: int = 0         # dani sa upisanim vremenom dolaska
    annual_leave: int = 0   # GO – Godišnji odmor
    paid_leave: int = 0     # PO – Plaćeno odsustvo
    sick_leave: int = 0     # BO – Bolovanje
    unexcused: int = 0      # NI – Neopravdan izostanak
    summons: int = 0        # VSP – Vojni ili sudski poziv
    holiday: int = 0        # DP + VP – državni/verski praznik
    # Radni dan bez prepoznatog sadržaja: prazna ćelija ili nepoznat tekst (npr. typo
    # 'BOL'). Po definiciji: working_days == worked + svi kodovi + to_review, pa
    # to_review == 0 znači da je ceo mesec objašnjen. Kolona „Za proveru" u PDF-u.
    to_review: int = 0
    note: str = ""


class ExcelUpdater:
    """Pronalazi i ažurira tabele evidencije kroz nativni Microsoft Excel."""

    TABLE_HEIGHT = 9
    TABLE_START_COLUMN = 2  # B
    MONTH_OFFSET = 2  # D je mesec kada tabela počinje u B
    DAY_ROW_OFFSET = 1
    WEEKDAY_ROW_OFFSET = 2
    CHECK_IN_ROW_OFFSET = 3
    CHECK_OUT_ROW_OFFSET = 4
    BUSINESS_LEAVE_ROW_OFFSET = 5
    BUSINESS_LEAVE_RETURN_ROW_OFFSET = 6
    PERSONAL_LEAVE_ROW_OFFSET = 7
    PERSONAL_LEAVE_RETURN_ROW_OFFSET = 8
    XL_PASTE_FORMATS = -4122
    XL_PASTE_COLUMN_WIDTHS = 8  # PasteSpecial: prenesi samo širine kolona
    XL_CALCULATION_MANUAL = -4135  # isključuje automatski proračun tokom upisa
    WEEKDAYS = ("MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN")
    REGISTRY_SHEET_NAME = "ZAPOSLENI"
    # Opcioni list sa „zlatnom" tabelom koja se uvek koristi kao šablon za nove
    # tabele. Ako postoji, ima prednost nad bilo kojom postojećom tabelom (pa borderi
    # i format zavise samo od njega, ne od slučajne „prve" tabele u listu).
    TEMPLATE_SHEET_NAME = "ŠABLON"

    # Zaštita ručnog unosa: program upisuje isključivo vremena (H:MM) sa belom
    # ili crvenom pozadinom. Ćelija sa bilo čim drugim je ručni unos čoveka.
    TIME_VALUE_PATTERN = re.compile(r"^\d{1,2}:\d{2}$")
    WHITE_BGR = 16777215  # #FFFFFF
    RED_BGR = 255  # #FF0000 (BGR redosled bajtova)
    # Vikend-senčenje: u stvarnim tabelama subota/nedelja imaju sivu pozadinu na
    # redovima od naziva dana naniže (broj dana ostaje beo). Ova boja se preuzima iz
    # postojećih tabela u fajlu (Interior.Color = 11184814 ≈ RGB 170,170,174, solid).
    WEEKEND_FILL_BGR = 11184814
    XL_PATTERN_NONE = -4142  # xlNone — „bez ispune" (bela radna kolona)

    # Oznake odsustva u ćelijama (mesečni izveštaj). Pojedinačna odsustva zaposlenog
    # su kratki kodovi; praznici za sve zaposlene imaju prefiks DP-/VP- + naziv i u
    # izveštaju se sabiraju u jednu kategoriju „Praznik" (ne računaju se u radne dane).
    CATEGORY_CODES = {
        "GO": "annual_leave",   # Godišnji odmor
        "PO": "paid_leave",     # Plaćeno odsustvo
        "BO": "sick_leave",     # Bolovanje
        "NI": "unexcused",      # Neopravdan izostanak
        "VSP": "summons",       # Vojni ili sudski poziv
    }
    HOLIDAY_PREFIXES = ("DP-", "VP-")
    WORKED_LABEL = "TIME"       # interni marker dana sa upisanim vremenom dolaska
    XL_CENTER = -4108           # xlCenter (Horizontal/VerticalAlignment)

    @contextmanager
    def _open_workbook(self, excel_path: Path, *, save: bool):
        """Otvara fajl kroz nativni Excel i (po `save`) snima na uspešan izlaz.

        Svaki ulaz resetuje keš tabela (`_table_cache`) jer struktura sheet-ova
        može da se promeni između operacija. Na bilo koju grešku ili izuzetak
        izmene se odbacuju (Close SaveChanges=False).
        """
        if excel_path.suffix.lower() not in SUPPORTED_EXCEL_EXTENSIONS:
            raise ExcelUpdateError("Fajl nema podržanu Excel ekstenziju.")

        # Keš tabela po imenu sheet-a — sprečava ponovni UsedRange sken. Validan je
        # za jednu operaciju jer strukturu tabela menjaju samo metode koje dopisuju
        # u keš (_create_missing_table, _move_employee_blocks).
        self._table_cache: dict[str, list[TableLocation]] = {}
        excel = None
        excel_pid = None
        workbook = None
        pythoncom.CoInitialize()
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel_pid = self._process_id(excel)
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False
            excel.AskToUpdateLinks = False
            excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            # Operacije bez snimanja otvaraju ReadOnly=True: ne uzimaju ekskluzivni
            # write-lock, pa ga oslobađaju odmah po zatvaranju i ne blokiraju naredno
            # otvaranje (inače, ako prethodna instanca još drži lock, Excel čeka ~60 s).
            workbook = excel.Workbooks.Open(
                Filename=str(excel_path.resolve()),
                UpdateLinks=0,
                ReadOnly=not save,
                IgnoreReadOnlyRecommended=True,
                Notify=False,
                AddToMru=False,
            )
            # Ubrzanje: bez iscrtavanja ekrana i bez automatskog proračuna pri
            # svakom COM upisu (inače Excel preračunava ceo fajl posle svake
            # ćelije). Instanca je zasebna (DispatchEx) i gasi se na izlazu, pa
            # nema potrebe vraćati podešavanja — ne utiču na korisnikov Excel.
            try:
                excel.ScreenUpdating = False
                excel.Interactive = False
                excel.Calculation = self.XL_CALCULATION_MANUAL
            except com_error:
                pass
            # Ako je fajl otvoren u korisnikovom Excel-u (ili je read-only), naša
            # write-instanca ga otvori samo za čitanje pa bi Save() pao uz nejasnu
            # COM grešku. Otkrij to odmah i daj jasnu, akcionu poruku.
            if save and bool(workbook.ReadOnly):
                raise ExcelUpdateError(
                    f"Fajl '{excel_path.name}' je otvoren u drugom programu (Excel) ili je "
                    "samo za čitanje. Zatvori ga pa pokušaj ponovo."
                )
            if save:
                self._ensure_registry_first(workbook)
            yield excel, workbook
            if save:
                try:
                    excel.Calculate()
                except com_error:
                    pass
                workbook.Save()
        except (com_error, OSError) as error:
            raise ExcelUpdateError(f"Excel nije moguće ažurirati: {error}") from error
        finally:
            try:
                if workbook is not None:
                    # SaveChanges=False je namerno: ili je Save() već uspeo iznad,
                    # ili je došlo do greške i parcijalne izmene treba odbaciti.
                    workbook.Close(SaveChanges=False)
                    del workbook
            finally:
                try:
                    if excel is not None:
                        excel.Quit()
                        del excel
                finally:
                    pythoncom.CoUninitialize()
                    # Garantuj da je NAŠA Excel instanca (DispatchEx → zaseban proces)
                    # ugašena pre povratka. Reference iz tela `with` bloka mogu da je
                    # drže živom posle Quit(), pa bi sledeće otvaranje naletelo na
                    # proces koji još drži fajl i čekalo ~60 s na otključavanje.
                    if excel_pid:
                        self._terminate_process(excel_pid)

    @staticmethod
    def _process_id(excel: object) -> int | None:
        """PID Excel procesa iz njegovog prozora (None ako nije dostupan)."""
        try:
            _thread_id, pid = win32process.GetWindowThreadProcessId(int(excel.Hwnd))
            return int(pid) or None
        except (com_error, ValueError, TypeError):
            return None

    @staticmethod
    def _terminate_process(pid: int, grace_seconds: float = 1.5) -> None:
        """Sačeka da proces sam izađe; ako ne uspe u datom roku, prisilno ga gasi.

        Bezbedno za naš DispatchEx Excel: fajl je već sačuvan i zatvoren, a instanca
        je zasebna (ne dira korisnikov interaktivni Excel).
        """
        try:
            handle = win32api.OpenProcess(
                win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, pid
            )
        except win32api.error:
            return  # proces više ne postoji
        try:
            if win32event.WaitForSingleObject(
                handle, int(grace_seconds * 1000)
            ) != win32event.WAIT_OBJECT_0:
                try:
                    win32api.TerminateProcess(handle, 0)
                except win32api.error:
                    pass
        finally:
            win32api.CloseHandle(handle)

    def update(
        self,
        excel_path: Path,
        employees: list[Employee],
        progress_callback: "Callable[[int], None] | None" = None,
    ) -> ExcelUpdateReport:
        with self._open_workbook(excel_path, save=True) as (excel, workbook):
            registry_sheet = self._get_sheet(workbook, "ZAPOSLENI")
            if registry_sheet is None:
                raise ExcelUpdateError("Nedostaje obavezan prvi sheet 'ZAPOSLENI'.")

            registry = self._build_registry(registry_sheet)
            report = ExcelUpdateReport()
            total = len(employees)
            for index, employee in enumerate(employees, start=1):
                try:
                    self._enrich_employee_from_registry(registry, employee)
                    written_before = report.written_fields
                    self._write_employee(workbook, employee, report)
                    # Bez upisanog polja (npr. sve tabele zaposlenog fale) ne računa
                    # se kao ažuriran — propust je već prijavljen u skipped_tables.
                    if report.written_fields > written_before:
                        report.updated_employees += 1
                except ExcelUpdateError as error:
                    report.skipped_employees.append(f"{employee.name}: {error}")
                if progress_callback is not None and total:
                    progress_callback(int(index / total * 100))
            return report

    # ------------------------------------------------------------------
    # Registar zaposlenih (ZAPOSLENI) + odeljenja — za dijaloge i operacije
    # ------------------------------------------------------------------

    def load_registry(self, excel_path: Path) -> tuple[list[RegistryEntry], list[str]]:
        """Čita zaposlene i nazive odeljenja (sheet-ova) bez izmena fajla.

        Vraća (lista RegistryEntry, sortirana lista naziva odeljenja). Lista
        odeljenja je unija imena sheet-ova (osim ZAPOSLENI) i odeljenja upisanih
        u koloni C, pa pokriva i odeljenja koja još nemaju svoj sheet.
        """
        with self._open_workbook(excel_path, save=False) as (_excel, workbook):
            registry_sheet = self._get_sheet(workbook, "ZAPOSLENI")
            if registry_sheet is None:
                raise ExcelUpdateError("Nedostaje obavezan prvi sheet 'ZAPOSLENI'.")
            entries = self._read_registry_entries(registry_sheet)
            sheet_departments = {
                str(worksheet.Name)
                for worksheet in workbook.Worksheets
                if str(worksheet.Name) not in (self.REGISTRY_SHEET_NAME, self.TEMPLATE_SHEET_NAME)
            }
            registry_departments = {e.department for e in entries if e.department}
            departments = sorted(sheet_departments | registry_departments)
            return entries, departments

    def change_department(
        self,
        excel_path: Path,
        employee_name: str,
        new_department: str,
        progress_callback: "Callable[[int], None] | None" = None,
    ) -> DepartmentChangeReport:
        """Upisuje novo odeljenje u ZAPOSLENI i premešta tabele zaposlenog.

        Sve tabele zaposlenog (po imenu ili aliasu) iz svih ostalih sheet-ova se
        kopiraju (sa formatima, komentarima i ručnim unosom) u odeljenje-sheet i
        brišu iz starog sheet-a. Ako odeljenje-sheet ne postoji, kreira se.
        """
        new_department = new_department.strip()
        if not new_department:
            raise ExcelUpdateError("Naziv novog odeljenja je obavezan.")

        with self._open_workbook(excel_path, save=True) as (excel, workbook):
            registry_sheet = self._get_sheet(workbook, "ZAPOSLENI")
            if registry_sheet is None:
                raise ExcelUpdateError("Nedostaje obavezan prvi sheet 'ZAPOSLENI'.")

            entry = next(
                (e for e in self._read_registry_entries(registry_sheet) if e.name == employee_name),
                None,
            )
            if entry is None:
                raise ExcelUpdateError(f"'{employee_name}' nije pronađen u sheet-u ZAPOSLENI.")

            report = DepartmentChangeReport(
                employee_name=employee_name,
                old_department=entry.department,
                new_department=new_department,
            )

            # Validacija imena novog lista pre bilo kakvog upisa (atomičnost: ako je
            # ime nevalidno, ZAPOSLENI se ne menja).
            if self._get_sheet(workbook, new_department) is None:
                self._validate_sheet_name(new_department)

            # Upis novog odeljenja u kolonu C (3) reda zaposlenog.
            self._write_text(registry_sheet.Cells(entry.row, 3), new_department)

            destination = self._get_sheet(workbook, new_department)
            if destination is None:
                destination = self._create_department_sheet(workbook, new_department)
                report.created_sheet = True

            match_names = {entry.name}
            if entry.alias:
                match_names.add(entry.alias)

            worksheets = [
                worksheet
                for worksheet in list(workbook.Worksheets)
                if str(worksheet.Name)
                not in (self.REGISTRY_SHEET_NAME, self.TEMPLATE_SHEET_NAME, new_department)
            ]
            total = len(worksheets)
            for index, worksheet in enumerate(worksheets, start=1):
                report.moved_tables.extend(
                    self._move_employee_blocks(
                        excel, worksheet, destination, match_names, report.created_sheet
                    )
                )
                if progress_callback is not None and total:
                    progress_callback(int(index / total * 100))
            return report

    def add_employee(
        self,
        excel_path: Path,
        name: str,
        department: str,
        alias: str = "",
        work_start: str = "",
        work_end: str = "",
    ) -> NewEmployeeReport:
        """Dodaje zaposlenog u ZAPOSLENI i pravi tabelu za tekući mesec.

        Prvo upisuje red u sheet ZAPOSLENI (kolone B–F), zatim u odeljenje-sheet
        kreira mesečnu tabelu za tekući mesec po postojećem šablonu.
        """
        name = name.strip()
        department = department.strip()
        alias = alias.strip()
        if not name:
            raise ExcelUpdateError("Ime zaposlenog je obavezno.")
        if not department:
            raise ExcelUpdateError("Odeljenje je obavezno.")

        with self._open_workbook(excel_path, save=True) as (excel, workbook):
            registry_sheet = self._get_sheet(workbook, "ZAPOSLENI")
            if registry_sheet is None:
                raise ExcelUpdateError("Nedostaje obavezan prvi sheet 'ZAPOSLENI'.")

            entries = self._read_registry_entries(registry_sheet)
            if any(e.name == name for e in entries):
                raise ExcelUpdateError(f"'{name}' već postoji u sheet-u ZAPOSLENI.")

            # Validacija imena lista pre upisa u ZAPOSLENI (atomičnost).
            if self._get_sheet(workbook, department) is None:
                self._validate_sheet_name(department)

            used = registry_sheet.UsedRange
            next_row = int(used.Row) + int(used.Rows.Count)
            self._write_text(registry_sheet.Cells(next_row, 2), name)
            self._write_text(registry_sheet.Cells(next_row, 3), department)
            if alias:
                self._write_text(registry_sheet.Cells(next_row, 4), alias)
            if work_start:
                self._write_text(registry_sheet.Cells(next_row, 5), work_start)
            if work_end:
                self._write_text(registry_sheet.Cells(next_row, 6), work_end)

            report = NewEmployeeReport(employee_name=name, department=department)

            department_sheet = self._get_sheet(workbook, department)
            if department_sheet is None:
                department_sheet = self._create_department_sheet(workbook, department)
                report.created_sheet = True

            table_name = alias or name
            today = date.today()
            month = Month(today.month)
            # Godina tabele iz imena fajla (ne tekuća), da nazivi dana/vikendi budu
            # tačni i za fajl koji nije tekuće godine.
            table_year = self._report_year_from_path(excel_path)
            existing = self._find_employee_month_table(department_sheet, table_name, month)
            if existing is not None:
                report.table_note = "Tabela za tekući mesec već postoji — preskočeno."
                return report
            try:
                self._create_missing_table(
                    workbook, excel, department_sheet, table_name, month, table_year
                )
                report.created_table = f"{table_name} – {month.name} ({department})"
            except ExcelUpdateError as error:
                # Red je upisan; tabela nije mogla (npr. nema šablona u fajlu).
                report.table_note = f"Tabela nije kreirana: {error}"
            return report

    def generate_tables(
        self,
        excel_path: Path,
        month: Month,
        progress_callback: "Callable[[int], None] | None" = None,
    ) -> GenerateTablesReport:
        """Pravi mesečnu tabelu za sve zaposlene iz ZAPOSLENI za izabrani mesec.

        Za svakog zaposlenog sa popunjenim odeljenjem (kolona C) kreira sheet
        odeljenja ako ne postoji i mesečnu tabelu pod imenom/aliasom ako je nema.
        Postojeće tabele se preskaču (ručni unos i komentari se ne diraju), a
        zaposleni bez odeljenja ili bez dostupnog šablona se prijavljuju.
        """
        report = GenerateTablesReport(month=month)
        with self._open_workbook(excel_path, save=True) as (excel, workbook):
            registry_sheet = self._get_sheet(workbook, "ZAPOSLENI")
            if registry_sheet is None:
                raise ExcelUpdateError("Nedostaje obavezan prvi sheet 'ZAPOSLENI'.")

            # Godina iz imena fajla (Evidencija2026.xlsx → 2026), a NE tekuća godina —
            # da nazivi dana/vikendi budu tačni i kad se npr. u decembru 2026 unapred
            # prave tabele za 2027. Ako godina nije u imenu, uzima se tekuća.
            year = self._report_year_from_path(excel_path)
            entries = self._read_registry_entries(registry_sheet)
            total = len(entries)
            for index, entry in enumerate(entries, start=1):
                try:
                    self._generate_employee_table(workbook, excel, entry, month, year, report)
                except ExcelUpdateError as error:
                    report.skipped_employees.append(f"{entry.name}: {error}")
                if progress_callback is not None and total:
                    progress_callback(int(index / total * 100))
            return report

    def _generate_employee_table(
        self,
        workbook: object,
        excel: object,
        entry: RegistryEntry,
        month: Month,
        year: int,
        report: GenerateTablesReport,
    ) -> None:
        if not entry.department:
            raise ExcelUpdateError("nema odeljenje u koloni C sheet-a ZAPOSLENI")

        department_sheet = self._get_sheet(workbook, entry.department)
        if department_sheet is None:
            department_sheet = self._create_department_sheet(workbook, entry.department)
            report.created_sheets.append(entry.department)

        table_name = entry.table_name
        descriptor = f"{table_name} – {month.name} ({entry.department})"
        if self._find_employee_month_table(department_sheet, table_name, month) is not None:
            report.existing_tables.append(descriptor)
            return

        self._create_missing_table(workbook, excel, department_sheet, table_name, month, year)
        report.created_tables.append(descriptor)

    # ------------------------------------------------------------------
    # Praznici (DP/VP) — upis spojenih ćelija svim zaposlenima
    # ------------------------------------------------------------------

    def add_holiday(
        self,
        excel_path: Path,
        kind: str,
        name: str,
        start_date: date,
        end_date: date,
        progress_callback: "Callable[[int], None] | None" = None,
    ) -> HolidayReport:
        """Upisuje praznik (DP/VP) svim zaposlenima kao spojene ćelije.

        Za svaki radni dan iz opsega [start_date, end_date] (vikendi se izostavljaju)
        u tabeli svakog zaposlenog spaja redove od CHECK IN do dna tabele preko
        uzastopnih radnih kolona i upisuje „DP-<naziv>"/„VP-<naziv>". Uzastopni radni
        dani se grupišu u jedan blok; vikend ili prelaz meseca prekidaju blok.
        """
        kind = kind.strip().upper()
        if kind not in ("DP", "VP"):
            raise ExcelUpdateError("Tip praznika mora biti 'DP' ili 'VP'.")
        name = name.strip()
        if not name:
            raise ExcelUpdateError("Naziv praznika je obavezan.")
        if end_date < start_date:
            raise ExcelUpdateError("Krajnji datum ne sme biti pre početnog.")

        runs = self._holiday_runs(start_date, end_date)
        if not runs:
            raise ExcelUpdateError("U izabranom opsegu nema radnih dana (samo vikendi).")

        text = f"{kind}-{name}"
        report = HolidayReport(kind=kind, name=name)
        with self._open_workbook(excel_path, save=True) as (_excel, workbook):
            registry_sheet = self._get_sheet(workbook, "ZAPOSLENI")
            if registry_sheet is None:
                raise ExcelUpdateError("Nedostaje obavezan prvi sheet 'ZAPOSLENI'.")

            entries = self._read_registry_entries(registry_sheet)
            department_sheets: dict[str, object | None] = {}
            total = len(entries)
            for index, entry in enumerate(entries, start=1):
                department_sheet = self._cached_department_sheet(
                    workbook, department_sheets, entry.department
                )
                if department_sheet is None:
                    report.skipped.append(f"{entry.name}: nema sheet odeljenja")
                else:
                    for year, month_num, days in runs:
                        month = Month(month_num)
                        table = self._find_employee_month_table(
                            department_sheet, entry.table_name, month
                        )
                        if table is None:
                            report.skipped.append(
                                f"{entry.name} – {month.name}: nema tabele"
                            )
                            continue
                        self._merge_holiday_block(department_sheet, table, days, text)
                        report.written_blocks += 1
                if progress_callback is not None and total:
                    progress_callback(int(index / total * 100))
            return report

    @staticmethod
    def _holiday_runs(start_date: date, end_date: date) -> list[tuple[int, int, list[int]]]:
        """Grupiše radne dane iz [start, end] u nizove uzastopnih dana istog meseca.

        Vraća listu (godina, mesec, [dan, …]). Vikendi se izostavljaju i prekidaju
        niz; prelaz u drugi mesec takođe počinje novi niz.
        """
        runs: list[tuple[int, int, list[int]]] = []
        current: tuple[int, int, list[int]] | None = None
        previous: date | None = None
        day = start_date
        while day <= end_date:
            if day.weekday() < 5:  # 0=ponedeljak … 4=petak
                consecutive = (
                    current is not None
                    and previous is not None
                    and (day - previous).days == 1
                    and day.month == previous.month
                )
                if consecutive and current is not None:
                    current[2].append(day.day)
                else:
                    current = (day.year, day.month, [day.day])
                    runs.append(current)
                previous = day
            else:
                previous = None  # vikend prekida uzastopnost
            day += timedelta(days=1)
        return runs

    def _merge_holiday_block(
        self, worksheet: object, table: TableLocation, days: list[int], text: str
    ) -> None:
        """Spaja blok (CHECK IN → dno tabele × kolone dana) i upisuje tekst praznika."""
        first_column = table.column + self.MONTH_OFFSET + min(days) - 1
        last_column = table.column + self.MONTH_OFFSET + max(days) - 1
        top_row = table.row + self.CHECK_IN_ROW_OFFSET
        bottom_row = table.row + self.TABLE_HEIGHT - 1
        block = worksheet.Range(
            worksheet.Cells(top_row, first_column),
            worksheet.Cells(bottom_row, last_column),
        )
        # Pre spajanja razdvoji eventualne postojeće merge-ove i očisti sadržaj
        # (merge bi inače zadržao samo gornju-levu ćeliju ili prijavio grešku).
        block.UnMerge()
        block.ClearContents()
        block.Merge()
        top_left = worksheet.Cells(top_row, first_column)
        top_left.NumberFormat = "@"
        top_left.Value2 = text
        top_left.HorizontalAlignment = self.XL_CENTER
        top_left.VerticalAlignment = self.XL_CENTER

    # ------------------------------------------------------------------
    # Mesečni izveštaj — zbir dana po kategoriji za svakog zaposlenog
    # ------------------------------------------------------------------

    @staticmethod
    def _report_year_from_path(excel_path: Path) -> int:
        """Godina izveštaja iz imena fajla (npr. Evidencija2026.xlsx → 2026).

        Koristi se samo da se prepozna da li je izabrani mesec baš „tekući" mesec (radi
        odsecanja budućih dana). Ako godina nije u imenu, uzima se tekuća godina.
        """
        match = re.search(r"(20\d{2})", excel_path.stem)
        return int(match.group(1)) if match else date.today().year

    def collect_monthly_report(
        self,
        excel_path: Path,
        month: Month,
        progress_callback: "Callable[[int], None] | None" = None,
    ) -> list[MonthlyReportRow]:
        """Čita sve zaposlene iz ZAPOSLENI i sumira njihov mesec u MonthlyReportRow.

        Za svakog zaposlenog nalazi mesečnu tabelu (po imenu/aliasu), čita red
        CHECK IN (sadržaj) i red naziva dana (vikendi), pa broji dane po kategoriji.
        Za tekući mesec broji samo do današnjeg dana. Fajl se ne menja (save=False).
        """
        today = date.today()
        # Za tekući mesec (ista godina i mesec kao danas) budući dani još nisu uneti, pa
        # se ne broje u „za proveru" — inače bi prazan ostatak meseca lažno alarmirao.
        cutoff_day = (
            today.day
            if self._report_year_from_path(excel_path) == today.year
            and month.value == today.month
            else None
        )
        rows: list[MonthlyReportRow] = []
        with self._open_workbook(excel_path, save=False) as (_excel, workbook):
            registry_sheet = self._get_sheet(workbook, "ZAPOSLENI")
            if registry_sheet is None:
                raise ExcelUpdateError("Nedostaje obavezan prvi sheet 'ZAPOSLENI'.")

            entries = self._read_registry_entries(registry_sheet)
            department_sheets: dict[str, object | None] = {}
            total = len(entries)
            for index, entry in enumerate(entries, start=1):
                department_sheet = self._cached_department_sheet(
                    workbook, department_sheets, entry.department
                )
                table = None
                if department_sheet is not None:
                    table = self._find_employee_month_table(
                        department_sheet, entry.table_name, month
                    )
                if table is None:
                    rows.append(
                        MonthlyReportRow(
                            name=entry.name,
                            department=entry.department,
                            note="nema tabele za ovaj mesec",
                        )
                    )
                else:
                    day_labels = self._read_day_labels(department_sheet, table)
                    weekday_labels = self._read_weekday_labels(department_sheet, table)
                    counts = self._classify_report_block(
                        day_labels, weekday_labels, cutoff_day
                    )
                    rows.append(
                        replace(counts, name=entry.name, department=entry.department)
                    )
                if progress_callback is not None and total:
                    progress_callback(int(index / total * 100))
            return rows

    def _read_day_labels(self, worksheet: object, table: TableLocation) -> list[str]:
        """Vraća listu oznaka po danu (1..N) iz reda CHECK IN, sa proširenim merge-om.

        Svaki dan dobija: WORKED_LABEL (ima vreme), kod odsustva/praznika (tekst
        ćelije, prepisan preko svih kolona spojenog bloka), ili "" (prazno).
        """
        day_count = table.day_count
        check_in_row = table.row + self.CHECK_IN_ROW_OFFSET
        first_column = table.column + self.MONTH_OFFSET
        last_column = first_column + day_count - 1
        raw = worksheet.Range(
            worksheet.Cells(check_in_row, first_column),
            worksheet.Cells(check_in_row, last_column),
        ).Value2
        # Value2 jednog reda vraća skalar za jednu ćeliju, a 2D ((v1, …, vN),) za
        # više kolona — normalizuj u ravnu listu vrednosti po danu.
        if day_count == 1:
            values = (raw,)
        else:
            values = tuple(raw[0]) if raw else ()

        labels: list[str | None] = [None] * day_count
        for offset in range(min(day_count, len(values))):
            if labels[offset] is not None:
                continue  # već popunjeno proširenim merge blokom
            value = values[offset]
            if isinstance(value, bool):
                labels[offset] = ""
                continue
            if isinstance(value, (int, float)):
                # Excel vreme se čuva kao razlomak dana → dan je odrađen.
                labels[offset] = self.WORKED_LABEL
                continue
            text = self._clean_str(value)
            if not text:
                labels[offset] = ""
                continue
            if self.TIME_VALUE_PATTERN.match(text):
                labels[offset] = self.WORKED_LABEL
                continue
            # Kod odsustva/praznika: proširi preko svih kolona spojenog bloka.
            try:
                merge_area = worksheet.Cells(check_in_row, first_column + offset).MergeArea
                width = int(merge_area.Columns.Count)
            except com_error:
                width = 1
            width = max(1, min(width, day_count - offset))
            for step in range(width):
                labels[offset + step] = text
        return [label if label is not None else "" for label in labels]

    def _read_weekday_labels(self, worksheet: object, table: TableLocation) -> list[str]:
        """Vraća naziv dana (MON…SUN) po danu (1..N) iz reda naziva dana tabele.

        Po ovim oznakama `_classify_report_block` određuje vikend — nezavisno od godine,
        jer tabela već sadrži tačne dane u nedelji (upisane pri kreiranju tabele).
        """
        day_count = table.day_count
        weekday_row = table.row + self.WEEKDAY_ROW_OFFSET
        first_column = table.column + self.MONTH_OFFSET
        last_column = first_column + day_count - 1
        raw = worksheet.Range(
            worksheet.Cells(weekday_row, first_column),
            worksheet.Cells(weekday_row, last_column),
        ).Value2
        if day_count == 1:
            values = (raw,)
        else:
            values = tuple(raw[0]) if raw else ()
        return [
            self._clean_str(values[offset] if offset < len(values) else None)
            for offset in range(day_count)
        ]

    @classmethod
    def _classify_report_block(
        cls,
        day_labels: list[str],
        weekday_labels: list[str],
        cutoff_day: "int | None",
    ) -> MonthlyReportRow:
        """Broji dane po kategoriji iz oznaka po danu (čista logika, bez COM-a).

        `day_labels[i]` je sadržaj CHECK IN ćelije za dan i+1 (vidi `_read_day_labels`);
        `weekday_labels[i]` je naziv dana (MON…SUN) iz same tabele — po njemu se određuje
        vikend, nezavisno od godine (pa izveštaj za prošlu godinu ne pomera vikende).
        `cutoff_day` (ili None) je poslednji dan koji se broji: za tekući mesec to je
        „danas", da budući (još neuneti) dani ne bi pali u „za proveru".

        Praznici (DP-/VP-) se broje posebno i NE ulaze u radne dane. Radni dan bez
        vremena i bez prepoznatog koda ide u `to_review`, pa uvek važi:
        working_days == worked + svi kodovi + to_review.
        """
        row = MonthlyReportRow()
        for offset, label in enumerate(day_labels):
            day = offset + 1
            if cutoff_day is not None and day > cutoff_day:
                break
            weekday = (
                weekday_labels[offset].strip().upper()
                if offset < len(weekday_labels)
                else ""
            )
            if weekday in ("SAT", "SUN"):
                continue  # subota/nedelja (po oznaci dana iz tabele)
            text = (label or "").strip()
            if text.upper().startswith(cls.HOLIDAY_PREFIXES):
                row.holiday += 1
                continue  # praznik nije radni dan
            row.working_days += 1
            if text == cls.WORKED_LABEL:
                row.worked += 1
                continue
            attribute = cls.CATEGORY_CODES.get(text.upper())
            if attribute is not None:
                setattr(row, attribute, getattr(row, attribute) + 1)
            else:
                row.to_review += 1  # prazno ili nepoznat tekst → za ručnu proveru
        return row

    def _read_registry_entries(self, registry_sheet: object) -> list[RegistryEntry]:
        """Čita ZAPOSLENI u listu RegistryEntry (sa brojem reda), bez zaglavlja."""
        used_range = registry_sheet.UsedRange
        first_row = int(used_range.Row)
        row_count = int(used_range.Rows.Count)
        last_row = first_row + row_count - 1
        raw = registry_sheet.Range(
            registry_sheet.Cells(first_row, 2),
            registry_sheet.Cells(last_row, 6),
        ).Value2
        rows = self._matrix(raw, row_count, 5)
        entries: list[RegistryEntry] = []
        for index, row_vals in enumerate(rows):
            row_number = first_row + index
            name = self._clean_str(row_vals[0])
            if not name:
                continue
            # Red zaglavlja ("Ime"/"Odeljenje") nije zaposleni.
            if name.lower() == "ime":
                continue
            entries.append(
                RegistryEntry(
                    name=name,
                    department=self._clean_str(row_vals[1]),
                    alias=self._clean_str(row_vals[2]),
                    work_start=self._clean_str(row_vals[3]),
                    work_end=self._clean_str(row_vals[4]),
                    row=row_number,
                )
            )
        return entries

    def _move_employee_blocks(
        self,
        excel: object,
        source_sheet: object,
        destination: object,
        match_names: set[str],
        destination_is_new: bool,
    ) -> list[str]:
        """Premesti sve tabele zaposlenog iz `source_sheet` u `destination`.

        Blok jednog zaposlenog je TABLE_HEIGHT redova (svi meseci dele iste redove,
        a različiti meseci su jedan pored drugog). Kopira se pravougaonik (vrednosti,
        formati, komentari), prepišu se visine redova (i širine kolona kada je sheet
        nov), pa se izvorni redovi obrišu. Vraća listu opisa premeštenih tabela.
        """
        tables = [t for t in self._find_tables(source_sheet) if t.employee_name in match_names]
        if not tables:
            return []

        moved: list[str] = []
        # Grupiši po početnom redu (jedan blok po redu) i obrađuj odozdo da brisanje
        # redova ne pomeri indekse blokova iznad.
        for top in sorted({t.row for t in tables}, reverse=True):
            group = [t for t in tables if t.row == top]
            bottom = top + self.TABLE_HEIGHT - 1
            left = min(t.column for t in group)
            right = max(
                t.column + self.MONTH_OFFSET + t.day_count - 1 for t in group
            )

            destination_tables = self._find_tables(destination)
            dest_row = (
                max(t.row + self.TABLE_HEIGHT + 1 for t in destination_tables)
                if destination_tables
                else 2
            )

            source_range = source_sheet.Range(
                source_sheet.Cells(top, left), source_sheet.Cells(bottom, right)
            )
            source_range.Copy(Destination=destination.Cells(dest_row, left))
            excel.CutCopyMode = False

            for row_offset in range(self.TABLE_HEIGHT):
                destination.Rows(dest_row + row_offset).RowHeight = source_sheet.Rows(
                    top + row_offset
                ).RowHeight
            if destination_is_new:
                # Širine kolona se ne prenose običnim Copy-jem. Umesto petlje po
                # svakoj koloni (kod više meseci ih može biti na stotine) sve
                # širine se prenesu odjednom jednim PasteSpecial-om. Glavni Copy
                # iznad (sa komentarima) ostaje netaknut.
                source_range.Copy()
                destination.Cells(dest_row, left).PasteSpecial(
                    Paste=self.XL_PASTE_COLUMN_WIDTHS
                )
                excel.CutCopyMode = False

            for table in group:
                self._table_cache.setdefault(str(destination.Name), []).append(
                    replace(table, sheet_name=str(destination.Name), row=dest_row)
                )
                moved.append(
                    f"{table.employee_name} – {table.month.name} "
                    f"({source_sheet.Name} → {destination.Name})"
                )

            source_sheet.Rows(f"{top}:{bottom}").Delete()

        # Redovi su obrisani — keš izvornog sheet-a više nije validan.
        self._table_cache.pop(str(source_sheet.Name), None)
        return moved

    def _build_registry(
        self, registry_sheet: object
    ) -> dict[str, tuple[str, str, str, str]]:
        """Čita ZAPOSLENI sheet jednim COM pozivom.

        Vraća dict {ime: (dept, alias, pocetak_radnog_vremena, kraj_radnog_vremena)}
        iz kolona C, D, E, F.
        """
        used_range = registry_sheet.UsedRange
        first_row = int(used_range.Row)
        row_count = int(used_range.Rows.Count)
        last_row = first_row + row_count - 1
        raw = registry_sheet.Range(
            registry_sheet.Cells(first_row, 2),
            registry_sheet.Cells(last_row, 6),
        ).Value2
        rows = self._matrix(raw, row_count, 5)
        result: dict[str, tuple[str, str, str, str]] = {}
        for row_vals in rows:
            name = self._clean_str(row_vals[0])
            if not name:
                continue
            result[name] = (
                self._clean_str(row_vals[1]),  # department (kolona C)
                self._clean_str(row_vals[2]),  # alias (kolona D)
                self._clean_str(row_vals[3]),  # početak radnog vremena (kolona E)
                self._clean_str(row_vals[4]),  # kraj radnog vremena (kolona F)
            )
        return result

    def _enrich_employee_from_registry(
        self, registry: dict[str, tuple[str, str, str, str]], employee: Employee
    ) -> None:
        entry = registry.get(employee.name)
        if entry is None:
            raise ExcelUpdateError("nije pronađen u sheet-u ZAPOSLENI")

        department, alias, work_start, work_end = entry
        if not department:
            raise ExcelUpdateError("nema department u koloni C sheet-a ZAPOSLENI")
        employee.department = department

        if alias:
            employee.name = alias
        # Prazne kolone E/F → zadrži podrazumevano 8:00–16:00.
        if work_start:
            employee.workStart = work_start
        if work_end:
            employee.workEnd = work_end
        self._apply_schedule_coloring(employee)

    def _apply_schedule_coloring(self, employee: Employee) -> None:
        """Boji kašnjenja po individualnom radnom vremenu zaposlenog.

        CHECK IN dobija crvenu pozadinu ako je dolazak strogo posle početka radnog
        vremena (kasni ulaz); CHECK OUT ako je odlazak strogo pre kraja radnog
        vremena (rani izlaz). Ćelije bez vremena (prazne, npr. crveni marker „fali
        odlazak") se ne diraju, a crveni font za ručno korigovano vreme ostaje.
        """
        start = self._time_to_minutes(employee.workStart)
        end = self._time_to_minutes(employee.workEnd)
        for record in employee.dates:
            check_in = self._time_to_minutes(record.checkIn.value)
            if check_in is not None and start is not None:
                record.checkIn.backgroundColor = "#FF0000" if check_in > start else "#FFFFFF"
            check_out = self._time_to_minutes(record.checkOut.value)
            if check_out is not None and end is not None:
                record.checkOut.backgroundColor = "#FF0000" if check_out < end else "#FFFFFF"

    @classmethod
    def _time_to_minutes(cls, value: str) -> int | None:
        """Pretvara „H:MM" u minute od ponoći; vraća None za nevreme/prazno."""
        if not value or not cls.TIME_VALUE_PATTERN.match(value):
            return None
        hours, minutes = value.split(":")
        return int(hours) * 60 + int(minutes)

    def _write_employee(
        self, workbook: object, employee: Employee, report: ExcelUpdateReport
    ) -> None:
        department_sheet = self._get_sheet(workbook, employee.department)
        if department_sheet is None:
            # PDF obrada ne kreira sheet-ove ni tabele — to radi dugme „Generiši
            # tabele". Bez sheet-a odeljenja zaposleni se preskače u celosti.
            raise ExcelUpdateError(
                f"nema sheet odeljenja '{employee.department}' "
                "(napravi tabele dugmetom 'Generiši tabele')"
            )

        self._report_department_change(workbook, employee, report)

        table_cache: dict[Month, TableLocation | None] = {}
        for record in employee.dates:
            record_month = record.month or employee.month

            if record_month not in table_cache:
                table = self._find_employee_month_table(department_sheet, employee.name, record_month)
                if table is None:
                    # Nema tabele za taj mesec — PDF je ne pravi, samo prijavi.
                    report.skipped_tables.append(
                        f"{employee.name} – {record_month.name} ({employee.department})"
                    )
                table_cache[record_month] = table

            table = table_cache[record_month]
            if table is None:
                continue
            day_column = table.column + self.MONTH_OFFSET + record.day - 1
            # Praznik pobeđuje: ako je dan deo DP/VP spojenog bloka, dolazak se ne
            # upisuje (neradni dan ostaje neradni), samo se prijavi.
            if self._is_holiday_day(department_sheet, table, day_column):
                report.preserved_cells.append(
                    f"{employee.name} – {record_month.name} dan {record.day}: "
                    "praznik (DP/VP) — dolazak preskočen"
                )
                continue
            for row_offset, field in (
                (self.CHECK_IN_ROW_OFFSET, record.checkIn),
                (self.CHECK_OUT_ROW_OFFSET, record.checkOut),
                (self.BUSINESS_LEAVE_ROW_OFFSET, record.businessLeave),
                (self.BUSINESS_LEAVE_RETURN_ROW_OFFSET, record.businessLeaveReturn),
                (self.PERSONAL_LEAVE_ROW_OFFSET, record.personalLeave),
                (self.PERSONAL_LEAVE_RETURN_ROW_OFFSET, record.personalLeaveReturn),
            ):
                # Prazna podrazumevana (bela) ćelija se ne upisuje, ali prazan
                # marker sa bojom (crvena „fali odlazak" oznaka) se upisuje.
                if not field.value and field.backgroundColor == "#FFFFFF":
                    continue
                cell = department_sheet.Cells(table.row + row_offset, day_column)
                if self._should_preserve_cell(cell):
                    report.preserved_cells.append(
                        f"{employee.name} – {record_month.name} dan {record.day}: "
                        f"sačuvan ručni unos '{self._clean_str(cell.Value2)}'"
                    )
                    continue
                self._write_field(cell, field)
                report.written_fields += 1

    def _is_holiday_day(self, worksheet: object, table: TableLocation, day_column: int) -> bool:
        """Tačno kada je dan deo DP/VP prazničnog spojenog bloka.

        Praznik (`add_holiday`) spaja redove CHECK IN→dno preko radnih kolona, sa
        „DP-…"/„VP-…" u gornjoj-levoj (sidro) ćeliji. Dan je praznik ako mu je CHECK IN
        ćelija deo merge-a čije sidro počinje prazničnim prefiksom.
        """
        cell = worksheet.Cells(table.row + self.CHECK_IN_ROW_OFFSET, day_column)
        if not cell.MergeCells:
            return False
        anchor = self._clean_str(cell.MergeArea.Cells(1, 1).Value2)
        return anchor.upper().startswith(self.HOLIDAY_PREFIXES)

    def _report_department_change(
        self, workbook: object, employee: Employee, report: ExcelUpdateReport
    ) -> None:
        """Prijavljuje da zaposleni ima postojeće tabele u drugom odeljenju.

        Kada se u sheet-u ZAPOSLENI promeni odeljenje, novi PDF podaci se upisuju u
        novo odeljenje (nova tabela), a stare tabele namerno ostaju gde su. Ova
        provera (samo čitanje, koristi keširani _find_tables) daje korisniku jasan
        signal da je promena primenjena i gde su stari podaci ostali.
        """
        other_sheets = [
            str(worksheet.Name)
            for worksheet in workbook.Worksheets
            if str(worksheet.Name)
            not in (self.REGISTRY_SHEET_NAME, self.TEMPLATE_SHEET_NAME, employee.department)
            and any(
                table.employee_name == employee.name
                for table in self._find_tables(worksheet)
            )
        ]
        if other_sheets:
            report.department_changes.append(
                f"{employee.name}: upisan u odeljenje '{employee.department}', "
                f"a stare tabele ostaju u: {', '.join(other_sheets)}"
            )

    def _find_employee_month_table(
        self, worksheet: object, employee_name: str, month: Month
    ) -> TableLocation | None:
        for table in self._find_tables(worksheet):
            if table.employee_name == employee_name and table.month == month:
                return table
        return None

    def _create_missing_table(
        self,
        workbook: object,
        excel: object,
        worksheet: object,
        employee_name: str,
        month: Month,
        table_year: int,
    ) -> TableLocation:
        all_tables = self._find_tables(worksheet)
        employee_tables = [t for t in all_tables if t.employee_name == employee_name]
        if employee_tables:
            start_row = employee_tables[0].row
            start_column = max(
                table.column + self.MONTH_OFFSET + table.day_count + 1
                for table in employee_tables
            )
        else:
            start_row = (
                max(table.row + self.TABLE_HEIGHT + 1 for table in all_tables)
                if all_tables
                else 2
            )
            start_column = self.TABLE_START_COLUMN

        template = self._find_template(workbook, worksheet)
        day_count = calendar.monthrange(table_year, month.value)[1]
        self._copy_template_formats(excel, template, worksheet, start_row, start_column, day_count)
        self._fill_table_values(worksheet, start_row, start_column, employee_name, month, table_year)
        # Format šablona se kopira preko PasteSpecial(xlPasteFormats) koji prenosi i
        # spajanje ćelija; ako je šablon imao praznični (DP/VP) merge, razdvoji blok
        # podataka nove tabele — svež mesec nema praznika pa je svaki merge tu artefakt.
        # Naslovni red meseca (offset 0) se ne dira (njega _fill_table_values spaja).
        worksheet.Range(
            worksheet.Cells(start_row + self.CHECK_IN_ROW_OFFSET, start_column + self.MONTH_OFFSET),
            worksheet.Cells(
                start_row + self.TABLE_HEIGHT - 1,
                start_column + self.MONTH_OFFSET + day_count - 1,
            ),
        ).UnMerge()
        # Format je preuzet iz tuđe tabele pa siva vikend-pozadina stoji na danima koji
        # su tamo bili vikend. Preračunaj je prema stvarnom datumu ovog meseca.
        self._recolor_weekends(worksheet, start_row, start_column, day_count, table_year, month)
        location = TableLocation(
            sheet_name=str(worksheet.Name),
            row=start_row,
            column=start_column,
            month=month,
            day_count=day_count,
            employee_name=employee_name,
        )
        # Dopiši u keš da je naredne pretrage i pronalazak šablona odmah vide.
        self._table_cache.setdefault(str(worksheet.Name), []).append(location)
        return location

    def _find_template(self, workbook: object, preferred_sheet: object) -> tuple[object, TableLocation]:
        # Nova tabela prati izgled svojih „komšija": prvo se kao šablon uzima prva
        # tabela sa tekućeg lista. Borderi/font/širine su isti za svaki mesec, a
        # vikend-senčenje se ionako preračunava posebno (_recolor_weekends), pa nema
        # rizika od pogrešne sive boje. ŠABLON list je samo rezerva (može se obrisati).
        preferred_tables = self._find_tables(preferred_sheet)
        if preferred_tables:
            return preferred_sheet, preferred_tables[0]

        template_sheet = self._get_sheet(workbook, self.TEMPLATE_SHEET_NAME)
        if template_sheet is not None:
            template_tables = self._find_tables(template_sheet)
            if template_tables:
                return template_sheet, template_tables[0]

        for worksheet in workbook.Worksheets:
            if str(worksheet.Name) in (self.REGISTRY_SHEET_NAME, self.TEMPLATE_SHEET_NAME):
                continue
            tables = self._find_tables(worksheet)
            if tables:
                return worksheet, tables[0]
        raise ExcelUpdateError("nije pronađena postojeća tabela koja može da posluži kao šablon")

    def _find_tables(self, worksheet: object) -> list[TableLocation]:
        sheet_name = str(worksheet.Name)
        cached = self._table_cache.get(sheet_name)
        if cached is not None:
            return cached

        used_range = worksheet.UsedRange
        first_row = int(used_range.Row)
        first_column = int(used_range.Column)
        row_count = int(used_range.Rows.Count)
        column_count = int(used_range.Columns.Count)
        values = self._matrix(used_range.Value2, row_count, column_count)
        tables: list[TableLocation] = []

        # Vruća petlja: kod velikih sheet-ova prolazi se kroz stotine hiljada
        # ćelija, pa se mesec gleda inline (bez poziva funkcije) i ne-tekst ćelije
        # se odbacuju odmah — ogromna većina ćelija nisu nazivi meseci.
        month_members = Month.__members__
        month_offset = self.MONTH_OFFSET
        for row_offset, row_values in enumerate(values):
            for column_offset, value in enumerate(row_values):
                if not isinstance(value, str):
                    continue
                month = month_members.get(value.strip().upper())
                if month is None:
                    continue
                absolute_column = first_column + column_offset
                if absolute_column <= month_offset:
                    continue
                name_col_offset = column_offset - month_offset
                if name_col_offset < 0:
                    continue
                employee_name = self._clean_str(row_values[name_col_offset])
                if not employee_name:
                    continue
                table_column = absolute_column - self.MONTH_OFFSET
                table_row = first_row + row_offset
                tables.append(
                    TableLocation(
                        sheet_name=sheet_name,
                        row=table_row,
                        column=table_column,
                        month=month,
                        day_count=self._day_count_from_matrix(values, row_offset, column_offset),
                        employee_name=employee_name,
                    )
                )

        self._table_cache[sheet_name] = tables
        return tables

    def _copy_template_formats(
        self,
        excel: object,
        template: tuple[object, TableLocation],
        target_sheet: object,
        target_row: int,
        target_column: int,
        target_days: int,
    ) -> None:
        source_sheet, source = template
        source_day_column = source.column + self.MONTH_OFFSET

        self._paste_formats(
            excel,
            source_sheet.Range(
                source_sheet.Cells(source.row, source.column),
                source_sheet.Cells(source.row + self.TABLE_HEIGHT - 1, source.column + 1),
            ),
            target_sheet.Cells(target_row, target_column),
        )
        # Formati dana: umesto kopiranja kolonu-po-kolonu (≈30 clipboard operacija
        # po tabeli) kopira se ceo blok odjednom. „Telo" su dani koji se 1:1
        # poklapaju sa šablonom (jedan PasteSpecial), a poslednja kolona šablona
        # (sa završnom ivicom) popunjava sve preostale dane — PasteSpecial na širi
        # opseg je sam „popločava". Rezultat je identičan staroj petlji.
        day_start_col = target_column + self.MONTH_OFFSET
        last_source_col = source_day_column + source.day_count - 1
        body_len = min(target_days - 1, source.day_count - 1)
        if body_len > 0:
            self._paste_formats(
                excel,
                source_sheet.Range(
                    source_sheet.Cells(source.row, source_day_column),
                    source_sheet.Cells(source.row + self.TABLE_HEIGHT - 1, source_day_column + body_len - 1),
                ),
                target_sheet.Cells(target_row, day_start_col),
            )
        self._paste_formats(
            excel,
            source_sheet.Range(
                source_sheet.Cells(source.row, last_source_col),
                source_sheet.Cells(source.row + self.TABLE_HEIGHT - 1, last_source_col),
            ),
            target_sheet.Range(
                target_sheet.Cells(target_row, day_start_col + body_len),
                target_sheet.Cells(target_row + self.TABLE_HEIGHT - 1, day_start_col + target_days - 1),
            ),
        )

        for row_offset in range(self.TABLE_HEIGHT):
            target_sheet.Rows(target_row + row_offset).RowHeight = source_sheet.Rows(
                source.row + row_offset
            ).RowHeight
        for column_offset in range(self.MONTH_OFFSET + target_days):
            source_offset = min(column_offset, self.MONTH_OFFSET + source.day_count - 1)
            if column_offset == self.MONTH_OFFSET + target_days - 1:
                source_offset = self.MONTH_OFFSET + source.day_count - 1
            target_sheet.Columns(target_column + column_offset).ColumnWidth = source_sheet.Columns(
                source.column + source_offset
            ).ColumnWidth

    def _fill_table_values(
        self,
        worksheet: object,
        start_row: int,
        start_column: int,
        employee_name: str,
        month: Month,
        table_year: int,
    ) -> None:
        self._write_text(worksheet.Cells(start_row, start_column), employee_name)
        worksheet.Cells(start_row + self.WEEKDAY_ROW_OFFSET, start_column).Value2 = "EVIDENCIJA"

        labels = ("CHECK IN", "CHECK OUT", "SLUŽBENO", "POVRATAK", "PRIVATNO", "POVRATAK")
        for index, label in enumerate(labels, start=self.CHECK_IN_ROW_OFFSET):
            worksheet.Cells(start_row + index, start_column + 1).Value2 = label

        days_in_month = calendar.monthrange(table_year, month.value)[1]
        month_start_col = start_column + self.MONTH_OFFSET
        month_end_col = month_start_col + days_in_month - 1
        month_range = worksheet.Range(
            worksheet.Cells(start_row, month_start_col),
            worksheet.Cells(start_row, month_end_col),
        )
        month_range.Merge()
        month_range.Value2 = month.name
        # Brojevi dana i nazivi dana se upisuju u po jednom potezu (cela vrsta
        # odjednom), umesto ćeliju-po-ćeliju — ≈60 COM upisa svede se na 2.
        day_numbers = tuple(range(1, days_in_month + 1))
        weekday_names = tuple(
            self.WEEKDAYS[datetime(table_year, month.value, day).weekday()]
            for day in day_numbers
        )
        worksheet.Range(
            worksheet.Cells(start_row + self.DAY_ROW_OFFSET, month_start_col),
            worksheet.Cells(start_row + self.DAY_ROW_OFFSET, month_end_col),
        ).Value2 = (day_numbers,)
        worksheet.Range(
            worksheet.Cells(start_row + self.WEEKDAY_ROW_OFFSET, month_start_col),
            worksheet.Cells(start_row + self.WEEKDAY_ROW_OFFSET, month_end_col),
        ).Value2 = (weekday_names,)

    @staticmethod
    def _weekend_days(year: int, month: int) -> set[int]:
        """Redni brojevi dana (1..n) koji padaju u subotu ili nedelju."""
        days_in_month = calendar.monthrange(year, month)[1]
        return {
            day
            for day in range(1, days_in_month + 1)
            if date(year, month, day).weekday() >= 5  # 5=subota, 6=nedelja
        }

    def _recolor_weekends(
        self,
        worksheet: object,
        start_row: int,
        start_column: int,
        day_count: int,
        table_year: int,
        month: Month,
    ) -> None:
        """Postavi sivu pozadinu na vikend-kolone (a belu na radne) prema stvarnom datumu.

        Senči se blok od reda naziva dana (WEEKDAY_ROW_OFFSET) do poslednjeg reda
        podataka; red sa brojem dana ostaje beo, kao u postojećim tabelama. Format je
        preuzet iz druge tabele pa nasleđena siva stoji na pogrešnim danima — ova
        metoda je prebriše tačnom.
        """
        weekend = self._weekend_days(table_year, month.value)
        month_start_col = start_column + self.MONTH_OFFSET
        top = start_row + self.WEEKDAY_ROW_OFFSET
        bottom = start_row + self.PERSONAL_LEAVE_RETURN_ROW_OFFSET
        for day in range(1, day_count + 1):
            column = month_start_col + day - 1
            block = worksheet.Range(
                worksheet.Cells(top, column),
                worksheet.Cells(bottom, column),
            )
            if day in weekend:
                block.Interior.Color = self.WEEKEND_FILL_BGR
            else:
                block.Interior.Pattern = self.XL_PATTERN_NONE

    def _paste_formats(self, excel: object, source_range: object, destination: object) -> None:
        source_range.Copy()
        destination.PasteSpecial(Paste=self.XL_PASTE_FORMATS)
        excel.CutCopyMode = False

    def _should_preserve_cell(self, cell: object) -> bool:
        """Tačno kada ćelija sadrži ručni unos koji program ne sme da pregazi.

        Program upisuje samo vremena (H:MM) sa belom ili crvenom pozadinom, pa se
        kao ručni unos čuva: (1) svaki ne-prazan tekst koji nije vreme (GO, BO,
        PORODILJSKO, VRTIĆ, MUZEJ…), i (2) vreme sa ručnom bojom koju program
        nikad ne pravi (npr. siva vikend-satnica). Prazne ćelije se slobodno
        upisuju (npr. ručno crveno markirana prazna odjava se popuni kada vreme
        zaista stigne iz PDF-a).
        """
        value = self._clean_str(cell.Value2)
        if not value:
            return False
        if self.TIME_VALUE_PATTERN.match(value):
            return int(cell.Interior.Color) not in (self.WHITE_BGR, self.RED_BGR)
        return True

    def _write_field(self, cell: object, field: Field) -> None:
        cell.NumberFormat = "@"
        cell.Value2 = field.value
        cell.Font.Color = self._excel_color(field.fontColor)
        cell.Interior.Color = self._excel_color(field.backgroundColor)

    @staticmethod
    def _write_text(cell: object, value: str) -> None:
        """Upisuje string kao TEKST (NumberFormat='@').

        Sprečava da vrednost koja počinje sa = + - @ (npr. ime/odeljenje iz unosa ili
        PDF-a) Excel protumači kao formulu (formula injection)."""
        cell.NumberFormat = "@"
        cell.Value2 = value

    # Excel imena listova: maks. 31 znak, bez []:*?/\ (inače `.Name =` baca com_error).
    INVALID_SHEET_CHARS = set(r"[]:*?/\\")

    @classmethod
    def _validate_sheet_name(cls, name: str) -> None:
        if not name:
            raise ExcelUpdateError("Naziv lista (odeljenja) je obavezan.")
        if len(name) > 31:
            raise ExcelUpdateError(
                f"Naziv odeljenja '{name}' je predugačak (maks. 31 znak za Excel list)."
            )
        invalid = sorted(set(name) & cls.INVALID_SHEET_CHARS)
        if invalid:
            raise ExcelUpdateError(
                f"Naziv odeljenja '{name}' sadrži nedozvoljene znakove: {' '.join(invalid)}"
            )

    def _create_department_sheet(self, workbook: object, name: str) -> object:
        """Validira ime, dodaje novi list na kraj i inicijalizuje keš tabela."""
        self._validate_sheet_name(name)
        sheet = workbook.Worksheets.Add(
            After=workbook.Worksheets(workbook.Worksheets.Count)
        )
        sheet.Name = name
        self._table_cache[name] = []
        return sheet

    @staticmethod
    def _clean_str(value: object) -> str:
        """Pretvara vrednost COM ćelije (Value2) u string, vraćajući '' za None/prazno."""
        if value is None:
            return ""
        if isinstance(value, float) and 0.0 <= value < 1.0:
            # Excel čuva vremena kao razlomak dana; pretvara u "H:MM".
            total_minutes = round(value * 24 * 60)
            return f"{total_minutes // 60}:{total_minutes % 60:02d}"
        text = str(value).strip()
        return "" if text == "None" else text

    @staticmethod
    def _matrix(value: object, rows: int, columns: int) -> tuple[tuple[object, ...], ...]:
        if rows == 1 and columns == 1:
            return ((value,),)
        if rows == 1:
            return (tuple(value),)
        if columns == 1:
            return tuple((item,) for item in value)
        return tuple(tuple(row) for row in value)

    @staticmethod
    def _month_from_value(value: object) -> Month | None:
        if not isinstance(value, str):
            return None
        return Month.__members__.get(value.strip().upper())

    @classmethod
    def _day_count_from_matrix(
        cls,
        values: tuple[tuple[object, ...], ...],
        row_offset: int,
        column_offset: int,
    ) -> int:
        """Broj dana tabele iz već učitane matrice (bez dodatnih COM poziva).

        Red sa danima je values[row_offset + DAY_ROW_OFFSET]; broje se uzastopne
        ćelije jednake 1, 2, 3, … počev od column_offset. Excel vraća brojeve kao
        float (1.0 == 1), pa je poređenje sa count+1 bezbedno.
        """
        day_row_index = row_offset + cls.DAY_ROW_OFFSET
        count = 0
        if day_row_index < len(values):
            day_row = values[day_row_index]
            while count < 31:
                column = column_offset + count
                if column >= len(day_row) or day_row[column] != count + 1:
                    break
                count += 1
        if count == 0:
            raise ExcelUpdateError(
                "nije moguće odrediti broj dana u tabeli šablona — red sa danima je prazan."
            )
        return count

    @staticmethod
    def _get_sheet(workbook: object, sheet_name: str) -> object | None:
        try:
            return workbook.Worksheets(sheet_name)
        except com_error:
            return None

    def _cached_department_sheet(
        self, workbook: object, cache: dict[str, object | None], name: str
    ) -> object | None:
        """Sheet odeljenja uz keš — izbegava ponovljene COM pretrage u petlji po zaposlenima."""
        if not name:
            return None
        if name not in cache:
            cache[name] = self._get_sheet(workbook, name)
        return cache[name]

    def _ensure_registry_first(self, workbook: object) -> None:
        """Premesti list ZAPOSLENI na prvo mesto ako već nije tamo."""
        sheet = self._get_sheet(workbook, self.REGISTRY_SHEET_NAME)
        if sheet is None:
            return
        try:
            if int(sheet.Index) != 1:
                sheet.Move(Before=workbook.Worksheets(1))
        except com_error:
            pass

    @staticmethod
    def _excel_color(hex_color: str) -> int:
        color = hex_color.lstrip("#")
        if len(color) != 6:
            raise ExcelUpdateError(f"Neispravna boja polja: {hex_color}")
        red, green, blue = int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)
        return red | (green << 8) | (blue << 16)


class MonthlyReportPdf:
    """Renderuje mesečni izveštaj (MonthlyReportRow) u PDF preko reportlab-a."""

    HEADERS = (
        "Ime",
        "Radni\ndani",
        "Radio",
        "Godišnji\nodmor",
        "Plaćeno\nodsustvo",
        "Bolovanje",
        "Neopravdan\nizostanak",
        "Vojni/sudski\npoziv",
        "Praznik",
        "Za\nproveru",
    )
    # Kandidati za Unicode TTF font (srpska latinica: č ć ž š đ). Helvetica ih nema.
    FONT_CANDIDATES = (
        ("AppFont", r"C:\Windows\Fonts\arial.ttf", "AppFont-Bold", r"C:\Windows\Fonts\arialbd.ttf"),
        ("AppFont", r"C:\Windows\Fonts\segoeui.ttf", "AppFont-Bold", r"C:\Windows\Fonts\segoeuib.ttf"),
    )

    def render(
        self, rows: list[MonthlyReportRow], month: Month, year: int, out_path: Path
    ) -> None:
        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import ParagraphStyle
            from reportlab.lib.units import mm
            from reportlab.pdfbase import pdfmetrics
            from reportlab.pdfbase.ttfonts import TTFont
            from reportlab.platypus import (
                Paragraph,
                SimpleDocTemplate,
                Spacer,
                Table,
                TableStyle,
            )
        except ImportError as error:
            raise RuntimeError(
                "Biblioteka 'reportlab' nije instalirana. Pokreni: "
                "python -m pip install reportlab"
            ) from error

        font, bold = self._register_font(pdfmetrics, TTFont)

        title_style = ParagraphStyle(
            "Title", fontName=bold, fontSize=16, spaceAfter=10, leading=20
        )
        dept_style = ParagraphStyle(
            "Dept", fontName=bold, fontSize=12, spaceBefore=10, spaceAfter=6, leading=15
        )
        name_style = ParagraphStyle("Name", fontName=font, fontSize=8, leading=10)
        total_name_style = ParagraphStyle("TotalName", fontName=bold, fontSize=8, leading=10)
        header_style = ParagraphStyle(
            "Hdr", fontName=bold, fontSize=8, leading=9, alignment=1, textColor=colors.white
        )

        doc = SimpleDocTemplate(
            str(out_path),
            pagesize=landscape(A4),
            leftMargin=10 * mm,
            rightMargin=10 * mm,
            topMargin=12 * mm,
            bottomMargin=12 * mm,
        )
        # 10 kolona u landscape A4 (širina ~277mm iskoristivo): ime uže, brojčane kolone
        # jednake i dovoljno široke za dvorededni naslov.
        col_widths = [54 * mm] + [24.5 * mm] * (len(self.HEADERS) - 1)
        header_cells = [Paragraph(text.replace("\n", "<br/>"), header_style) for text in self.HEADERS]

        elements: list[object] = [
            Paragraph(f"Mesečni izveštaj — {month.name.capitalize()} {year}", title_style)
        ]
        for department in sorted({row.department for row in rows}, key=lambda d: d or "ZZZ"):
            dept_rows = [row for row in rows if row.department == department]
            elements.append(Paragraph(department or "(bez odeljenja)", dept_style))

            data = [header_cells]
            totals = [0] * (len(self.HEADERS) - 1)
            for row in dept_rows:
                name = row.name + (f"  ({row.note})" if row.note else "")
                nums = [
                    row.working_days, row.worked, row.annual_leave, row.paid_leave,
                    row.sick_leave, row.unexcused, row.summons, row.holiday, row.to_review,
                ]
                data.append([Paragraph(name, name_style), *nums])
                totals = [t + n for t, n in zip(totals, nums)]
            # Zbir po odeljenju na dnu tabele — direktne vrednosti, bez skrolovanja na kraj.
            data.append([Paragraph("UKUPNO", total_name_style), *totals])

            last_row = len(data) - 1
            table = Table(data, colWidths=col_widths, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1769aa")),
                ("FONTNAME", (0, 0), (-1, -1), font),
                ("FONTSIZE", (1, 1), (-1, -1), 9),
                ("ALIGN", (1, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#9fb3c8")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#eef4fa")]),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                # „UKUPNO" red — istaknut (posle ROWBACKGROUNDS da prebriše zebra-boju).
                ("FONTNAME", (0, last_row), (-1, last_row), bold),
                ("BACKGROUND", (0, last_row), (-1, last_row), colors.HexColor("#dce6f0")),
                ("LINEABOVE", (0, last_row), (-1, last_row), 0.8, colors.HexColor("#1769aa")),
            ]))
            elements.append(table)
            elements.append(Spacer(1, 6 * mm))

        doc.build(elements)

    @classmethod
    def _register_font(cls, pdfmetrics: object, ttfont_cls: object) -> tuple[str, str]:
        """Registruje TTF font sa srpskom latinicom; vraća (regular, bold) imena.

        Ako nijedan kandidat ne postoji, vraća ugrađene Helvetica fontove (bez
        garancije za č/ć/ž/š/đ, ali PDF se i dalje generiše).
        """
        for regular_name, regular_path, bold_name, bold_path in cls.FONT_CANDIDATES:
            if not Path(regular_path).is_file():
                continue
            try:
                pdfmetrics.registerFont(ttfont_cls(regular_name, regular_path))
                if Path(bold_path).is_file():
                    pdfmetrics.registerFont(ttfont_cls(bold_name, bold_path))
                else:
                    bold_name = regular_name
                return regular_name, bold_name
            except Exception:  # noqa: BLE001 — bilo koji problem sa fontom → fallback
                continue
        return "Helvetica", "Helvetica-Bold"


class ReportDialog(QDialog):
    """Formatiran izveštaj po završetku obrade."""

    def __init__(
        self,
        pdf_result: PdfReadResult,
        excel_report: ExcelUpdateReport,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Izveštaj obrade")
        self.setMinimumWidth(420)
        self.resize(440, 460)
        self.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)
        self._build_ui(pdf_result, excel_report)

    def _build_ui(self, pdf_result: PdfReadResult, excel_report: ExcelUpdateReport) -> None:
        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.setContentsMargins(20, 20, 20, 16)

        header = QLabel("Obrada je uspešno završena")
        header.setStyleSheet("font-size:17px; font-weight:700; color:#1b5e20;")
        root.addWidget(header)

        # Kartice idu u skrolabilnu oblast da prozor ostane mali i pregledan
        # i kada ima mnogo odsutnih ili upozorenja.
        content = QWidget()
        cards = QVBoxLayout(content)
        cards.setSpacing(12)
        cards.setContentsMargins(0, 0, 8, 0)

        stat_rows = [
            ("Zaposleni iz PDF-a", str(len(pdf_result.employees))),
            ("Ažurirani zaposleni", str(excel_report.updated_employees)),
            ("Upisana polja", str(excel_report.written_fields)),
        ]
        if pdf_result.absent_employees:
            stat_rows.append(("Nisu došli na posao", str(len(pdf_result.absent_employees))))
        cards.addWidget(self._card("Statistika", "#e8f5e9", "#c8e6c9", stat_rows))

        if pdf_result.absent_employees:
            cards.addWidget(self._list_card(
                "Nisu došli na posao",
                "#fbe9e7", "#ffccbc", "#bf360c",
                [f"{name} – nije došao na posao" for name in pdf_result.absent_employees],
            ))

        if excel_report.created_sheets or excel_report.created_tables:
            items = [f"Novi sheet: {name}" for name in excel_report.created_sheets]
            items += [f"Nova tabela: {name}" for name in excel_report.created_tables]
            cards.addWidget(self._list_card("Novo kreirano", "#e3f2fd", "#bbdefb", "#0d47a1", items))

        if excel_report.department_changes:
            cards.addWidget(self._list_card(
                "Promena odeljenja", "#e0f7fa", "#b2ebf2", "#006064",
                excel_report.department_changes,
            ))

        if excel_report.preserved_cells:
            cards.addWidget(self._list_card(
                "Sačuvan ručni unos", "#f3e5f5", "#e1bee7", "#6a1b9a",
                excel_report.preserved_cells,
            ))

        warnings = excel_report.skipped_employees + pdf_result.skipped_pages
        if warnings:
            cards.addWidget(self._list_card(
                "Upozorenja", "#fff8e1", "#ffe082", "#e65100", warnings
            ))

        cards.addStretch()

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setWidget(content)
        root.addWidget(scroll, 1)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        ok = QPushButton("U redu")
        ok.setObjectName("primaryButton")
        ok.setMinimumWidth(90)
        ok.clicked.connect(self.accept)
        btn_row.addWidget(ok)
        root.addLayout(btn_row)

    @staticmethod
    def _card(title: str, bg: str, border: str, rows: list[tuple[str, str]]) -> QFrame:
        card = QFrame()
        card.setStyleSheet(
            f"QFrame {{ background:{bg}; border:1px solid {border}; border-radius:6px; }}"
            "QLabel { border:none; background:transparent; }"
        )
        layout = QVBoxLayout(card)
        layout.setSpacing(6)
        layout.setContentsMargins(14, 10, 14, 10)

        title_lbl = QLabel(title)
        title_lbl.setStyleSheet("font-weight:700; font-size:13px; color:#37474f;")
        layout.addWidget(title_lbl)

        for label, value in rows:
            row_w = QWidget()
            row_l = QHBoxLayout(row_w)
            row_l.setContentsMargins(0, 0, 0, 0)
            lbl = QLabel(label)
            lbl.setStyleSheet("color:#546e7a;")
            val = QLabel(value)
            val.setStyleSheet("font-weight:600; color:#263238;")
            row_l.addWidget(lbl)
            row_l.addStretch()
            row_l.addWidget(val)
            layout.addWidget(row_w)

        return card

    @staticmethod
    def _list_card(
        title: str, bg: str, border: str, title_color: str, items: list[str]
    ) -> QFrame:
        card = QFrame()
        card.setStyleSheet(
            f"QFrame {{ background:{bg}; border:1px solid {border}; border-radius:6px; }}"
            "QLabel { border:none; background:transparent; }"
        )
        layout = QVBoxLayout(card)
        layout.setSpacing(4)
        layout.setContentsMargins(14, 10, 14, 10)

        title_lbl = QLabel(title)
        title_lbl.setStyleSheet(f"font-weight:700; font-size:13px; color:{title_color};")
        layout.addWidget(title_lbl)

        for item in items:
            lbl = QLabel(f"• {item}")
            lbl.setWordWrap(True)
            lbl.setStyleSheet("color:#37474f;")
            layout.addWidget(lbl)

        return card


class ResultDialog(QDialog):
    """Pregledan, skrolabilan prikaz rezultata jedne operacije (kartice + scroll).

    Zamena za uske `QMessageBox.information` poruke: prozor je širi, lista može
    da naraste koliko god treba (vertikalni scroll), a sekcije su obojene karte
    istog vizuelnog jezika kao `ReportDialog`. Svaka sekcija je dict:
        {"title": str, "palette": (bg, border, title_color),
         "rows": [(label, value), ...], "items": [str, ...]}
    `rows` i `items` su opcioni — karta prikazuje ono što postoji.
    """

    # Palete usklađene sa ReportDialog: (pozadina, ivica, boja naslova).
    STAT = ("#e8f5e9", "#c8e6c9", "#37474f")
    CREATED = ("#e3f2fd", "#bbdefb", "#0d47a1")
    DEPT = ("#e0f7fa", "#b2ebf2", "#006064")
    PRESERVED = ("#f3e5f5", "#e1bee7", "#6a1b9a")
    WARNING = ("#fff8e1", "#ffe082", "#e65100")

    def __init__(
        self,
        title: str,
        header: str,
        sections: list[dict],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(560)
        self.resize(640, 520)
        self.setSizeGripEnabled(True)  # korisnik može da razvuče prozor još šire
        self.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)
        self._build_ui(header, sections)

    def _build_ui(self, header: str, sections: list[dict]) -> None:
        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.setContentsMargins(20, 20, 20, 16)

        header_lbl = QLabel(header)
        header_lbl.setWordWrap(True)
        header_lbl.setStyleSheet("font-size:17px; font-weight:700; color:#1b5e20;")
        root.addWidget(header_lbl)

        content = QWidget()
        cards = QVBoxLayout(content)
        cards.setSpacing(12)
        cards.setContentsMargins(0, 0, 8, 0)
        for section in sections:
            cards.addWidget(self._card(section))
        cards.addStretch()

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setWidget(content)
        root.addWidget(scroll, 1)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        ok = QPushButton("U redu")
        ok.setObjectName("primaryButton")
        ok.setMinimumWidth(90)
        ok.clicked.connect(self.accept)
        btn_row.addWidget(ok)
        root.addLayout(btn_row)

    @staticmethod
    def _card(section: dict) -> QFrame:
        bg, border, title_color = section["palette"]
        card = QFrame()
        card.setStyleSheet(
            f"QFrame {{ background:{bg}; border:1px solid {border}; border-radius:6px; }}"
            "QLabel { border:none; background:transparent; }"
        )
        layout = QVBoxLayout(card)
        layout.setSpacing(6)
        layout.setContentsMargins(14, 10, 14, 10)

        title_lbl = QLabel(section["title"])
        title_lbl.setWordWrap(True)
        title_lbl.setStyleSheet(f"font-weight:700; font-size:13px; color:{title_color};")
        layout.addWidget(title_lbl)

        for label, value in section.get("rows", []):
            row_w = QWidget()
            row_l = QHBoxLayout(row_w)
            row_l.setContentsMargins(0, 0, 0, 0)
            lbl = QLabel(label)
            lbl.setStyleSheet("color:#546e7a;")
            val = QLabel(value)
            val.setWordWrap(True)
            val.setStyleSheet("font-weight:600; color:#263238;")
            val.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            row_l.addWidget(lbl)
            row_l.addStretch()
            row_l.addWidget(val)
            layout.addWidget(row_w)

        for item in section.get("items", []):
            lbl = QLabel(f"• {item}")
            lbl.setWordWrap(True)
            lbl.setStyleSheet("color:#37474f;")
            layout.addWidget(lbl)

        return card


class DepartmentSelector(QWidget):
    """Padajuća lista postojećih odeljenja + opcija za unos novog odeljenja."""

    NEW_DEPARTMENT_LABEL = "➕ Novo odeljenje…"

    def __init__(self, departments: list[str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        self._combo = QComboBox()
        self._combo.addItems(departments)
        self._combo.addItem(self.NEW_DEPARTMENT_LABEL)
        self._combo.currentIndexChanged.connect(self._on_changed)
        layout.addWidget(self._combo)

        self._new_input = QLineEdit()
        self._new_input.setPlaceholderText("Naziv novog odeljenja")
        self._new_input.hide()
        layout.addWidget(self._new_input)

    def _on_changed(self) -> None:
        is_new = self._combo.currentText() == self.NEW_DEPARTMENT_LABEL
        self._new_input.setVisible(is_new)
        if is_new:
            self._new_input.setFocus()

    def department(self) -> str:
        """Izabrano postojeće ili upisano novo odeljenje (očišćeno od razmaka)."""
        if self._combo.currentText() == self.NEW_DEPARTMENT_LABEL:
            return self._new_input.text().strip()
        return self._combo.currentText().strip()


class ChangeDepartmentDialog(QDialog):
    """Izbor zaposlenog i novog odeljenja za promenu odeljenja."""

    def __init__(
        self,
        entries: list[RegistryEntry],
        departments: list[str],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._entries = entries
        self.setWindowTitle("Promena odeljenja")
        self.setMinimumWidth(420)
        self.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)

        root = QVBoxLayout(self)
        root.setContentsMargins(20, 20, 20, 16)
        root.setSpacing(14)

        header = QLabel("Promeni odeljenje zaposlenog")
        header.setStyleSheet("font-size:16px; font-weight:700;")
        root.addWidget(header)

        form = QFormLayout()
        form.setSpacing(10)

        self._employee_combo = QComboBox()
        for entry in entries:
            label = f"{entry.name}  ({entry.department or 'bez odeljenja'})"
            self._employee_combo.addItem(label, entry.name)
        self._employee_combo.currentIndexChanged.connect(self._on_employee_changed)
        form.addRow("Zaposleni:", self._employee_combo)

        self._department_selector = DepartmentSelector(departments)
        form.addRow("Novo odeljenje:", self._department_selector)
        root.addLayout(form)

        self._hint = QLabel("")
        self._hint.setWordWrap(True)
        self._hint.setStyleSheet("color:#5b6470; font-size:12px;")
        root.addWidget(self._hint)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Promeni odeljenje")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

        self._on_employee_changed()

    def _on_employee_changed(self) -> None:
        entry = self._selected_entry()
        if entry is not None:
            self._hint.setText(
                f"Trenutno odeljenje: {entry.department or 'bez odeljenja'}. "
                "Postojeće tabele biće premeštene u novo odeljenje."
            )

    def _selected_entry(self) -> RegistryEntry | None:
        name = self._employee_combo.currentData()
        return next((e for e in self._entries if e.name == name), None)

    def _on_accept(self) -> None:
        department = self._department_selector.department()
        if not department:
            QMessageBox.warning(self, "Nedostaje odeljenje", "Izaberite ili unesite odeljenje.")
            return
        entry = self._selected_entry()
        if entry is not None and department == entry.department:
            QMessageBox.warning(
                self, "Isto odeljenje", "Zaposleni je već u tom odeljenju."
            )
            return
        self.accept()

    def result_values(self) -> tuple[str, str]:
        """(ime zaposlenog, novo odeljenje) — validno tek nakon prihvatanja."""
        return str(self._employee_combo.currentData()), self._department_selector.department()


class NewEmployeeDialog(QDialog):
    """Unos novog zaposlenog: ime, odeljenje, alias i radno vreme."""

    def __init__(self, departments: list[str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Novi zaposleni")
        self.setMinimumWidth(420)
        self.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)

        root = QVBoxLayout(self)
        root.setContentsMargins(20, 20, 20, 16)
        root.setSpacing(14)

        header = QLabel("Dodaj novog zaposlenog")
        header.setStyleSheet("font-size:16px; font-weight:700;")
        root.addWidget(header)

        form = QFormLayout()
        form.setSpacing(10)

        self._name_input = QLineEdit()
        self._name_input.setPlaceholderText("npr. Petrović Petar")
        form.addRow("Ime *:", self._name_input)

        self._department_selector = DepartmentSelector(departments)
        form.addRow("Odeljenje *:", self._department_selector)

        self._alias_input = QLineEdit()
        self._alias_input.setPlaceholderText("opciono — ime pod kojim se prave tabele")
        form.addRow("Alias:", self._alias_input)

        self._start_input = QLineEdit()
        self._start_input.setPlaceholderText("8:00")
        form.addRow("Početak radnog vremena:", self._start_input)

        self._end_input = QLineEdit()
        self._end_input.setPlaceholderText("16:00")
        form.addRow("Kraj radnog vremena:", self._end_input)
        root.addLayout(form)

        note = QLabel(
            "Zaposleni se upisuje u sheet ZAPOSLENI, a zatim mu se pravi tabela za "
            "tekući mesec."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color:#5b6470; font-size:12px;")
        root.addWidget(note)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Dodaj zaposlenog")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _on_accept(self) -> None:
        if not self._name_input.text().strip():
            QMessageBox.warning(self, "Nedostaje ime", "Unesite ime zaposlenog.")
            return
        if not self._department_selector.department():
            QMessageBox.warning(self, "Nedostaje odeljenje", "Izaberite ili unesite odeljenje.")
            return
        self.accept()

    def result_values(self) -> dict[str, str]:
        """Uneti podaci o zaposlenom — validno tek nakon prihvatanja."""
        return {
            "name": self._name_input.text().strip(),
            "department": self._department_selector.department(),
            "alias": self._alias_input.text().strip(),
            "work_start": self._start_input.text().strip(),
            "work_end": self._end_input.text().strip(),
        }


class GenerateTablesDialog(QDialog):
    """Izbor meseca za grupno generisanje tabela svih zaposlenih."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Generiši tabele")
        self.setMinimumWidth(400)
        self.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)

        root = QVBoxLayout(self)
        root.setContentsMargins(20, 20, 20, 16)
        root.setSpacing(14)

        header = QLabel("Generiši mesečne tabele")
        header.setStyleSheet("font-size:16px; font-weight:700;")
        root.addWidget(header)

        form = QFormLayout()
        form.setSpacing(10)
        self._month_combo = QComboBox()
        for month in Month:
            self._month_combo.addItem(month.name.capitalize(), month)
        # Podrazumevano: tekući mesec.
        self._month_combo.setCurrentIndex(self._month_combo.findData(Month(date.today().month)))
        form.addRow("Mesec:", self._month_combo)
        root.addLayout(form)

        note = QLabel(
            "Za svakog zaposlenog iz sheet-a ZAPOSLENI pravi se tabela za izabrani "
            "mesec (i sheet odeljenja ako ne postoji). Postojeće tabele se preskaču."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color:#5b6470; font-size:12px;")
        root.addWidget(note)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Generiši")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def selected_month(self) -> Month:
        """Izabrani mesec — validno tek nakon prihvatanja."""
        return self._month_combo.currentData()


class MonthlyReportDialog(QDialog):
    """Izbor meseca za generisanje mesečnog PDF izveštaja."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Mesečni izveštaj")
        self.setMinimumWidth(400)
        self.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)

        root = QVBoxLayout(self)
        root.setContentsMargins(20, 20, 20, 16)
        root.setSpacing(14)

        header = QLabel("Izgeneriši mesečni izveštaj")
        header.setStyleSheet("font-size:16px; font-weight:700;")
        root.addWidget(header)

        form = QFormLayout()
        form.setSpacing(10)
        self._month_combo = QComboBox()
        for month in Month:
            self._month_combo.addItem(month.name.capitalize(), month)
        self._month_combo.setCurrentIndex(self._month_combo.findData(Month(date.today().month)))
        form.addRow("Mesec:", self._month_combo)
        root.addLayout(form)

        note = QLabel(
            "Za svakog zaposlenog iz sheet-a ZAPOSLENI računa se broj radnih dana, "
            "koliko je radio i koliko dana po kategoriji odsustva. Rezultat je PDF."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color:#5b6470; font-size:12px;")
        root.addWidget(note)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Izgeneriši")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def selected_month(self) -> Month:
        """Izabrani mesec — validno tek nakon prihvatanja."""
        return self._month_combo.currentData()


class AddHolidayDialog(QDialog):
    """Unos praznika: tip (DP/VP), naziv i opseg neradnih datuma."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Dodaj praznik")
        self.setMinimumWidth(420)
        self.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)

        root = QVBoxLayout(self)
        root.setContentsMargins(20, 20, 20, 16)
        root.setSpacing(14)

        header = QLabel("Dodaj državni ili verski praznik")
        header.setStyleSheet("font-size:16px; font-weight:700;")
        root.addWidget(header)

        form = QFormLayout()
        form.setSpacing(10)

        self._kind_combo = QComboBox()
        self._kind_combo.addItem("Državni praznik (DP)", "DP")
        self._kind_combo.addItem("Verski praznik (VP)", "VP")
        form.addRow("Tip:", self._kind_combo)

        self._name_input = QLineEdit()
        self._name_input.setPlaceholderText("npr. Prvi maj")
        form.addRow("Naziv *:", self._name_input)

        today = QDate.currentDate()
        self._start_edit = QDateEdit(today)
        self._start_edit.setCalendarPopup(True)
        self._start_edit.setDisplayFormat("d.M.yyyy.")
        form.addRow("Od:", self._start_edit)

        self._end_edit = QDateEdit(today)
        self._end_edit.setCalendarPopup(True)
        self._end_edit.setDisplayFormat("d.M.yyyy.")
        form.addRow("Do:", self._end_edit)
        root.addLayout(form)

        note = QLabel(
            "Praznik se upisuje svim zaposlenima kao spojene ćelije (npr. „DP-Prvi maj“). "
            "Vikendi se izostavljaju; svaki radni dan iz opsega postaje neradni dan."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color:#5b6470; font-size:12px;")
        root.addWidget(note)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Dodaj praznik")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _on_accept(self) -> None:
        if not self._name_input.text().strip():
            QMessageBox.warning(self, "Nedostaje naziv", "Unesite naziv praznika.")
            return
        if self._end_edit.date() < self._start_edit.date():
            QMessageBox.warning(
                self, "Neispravan opseg", "Krajnji datum ne sme biti pre početnog."
            )
            return
        self.accept()

    def result_values(self) -> dict[str, object]:
        """Uneti podaci — validno tek nakon prihvatanja."""
        return {
            "kind": self._kind_combo.currentData(),
            "name": self._name_input.text().strip(),
            "start_date": self._start_edit.date().toPython(),
            "end_date": self._end_edit.date().toPython(),
        }


@dataclass
class SelectedFiles:
    """Putanje fajlova koje je korisnik izabrao za obradu."""

    pdf_path: Path
    excel_path: Path

    def validate(self) -> str | None:
        """Vraća poruku greške, odnosno None kada su oba fajla ispravna."""
        if not self.pdf_path.is_file():
            return "Prvo izaberite postojeći PDF fajl."
        if not self.excel_path.is_file():
            return "Prvo izaberite postojeći Excel fajl."
        return None


class SettingsManager:
    """Upravlja lokalno sačuvanim podešavanjima aplikacije."""

    DEFAULT_EXCEL_KEY = "default_excel"

    def __init__(self) -> None:
        self._settings = QSettings("EvidencijaV2", "EvidencijaV2")

    def get_default_excel(self) -> str:
        saved_path = self._settings.value(self.DEFAULT_EXCEL_KEY, "", type=str)
        if saved_path and Path(saved_path).is_file():
            return saved_path

        if saved_path:
            self.clear_default_excel()
        return ""

    def save_default_excel(self, file_path: str) -> None:
        self._settings.setValue(self.DEFAULT_EXCEL_KEY, file_path)
        self._settings.sync()

    def clear_default_excel(self) -> None:
        self._settings.remove(self.DEFAULT_EXCEL_KEY)
        self._settings.sync()


class DocumentProcessor:
    """Čita sve zaposlene iz PDF-a i upisuje evidenciju u izabrani Excel."""

    def __init__(self) -> None:
        self.pdf_mapper = PdfEmployeeMapper()
        self.excel_updater = ExcelUpdater()


class ProcessingThread(QThread):
    """Čita PDF pa upisuje u Excel na pozadinskom threadu (dvofazni napredak)."""

    processing_finished: Signal = Signal(object, object)
    processing_failed: Signal = Signal(str)
    status_updated: Signal = Signal(str)
    progress_updated: Signal = Signal(int)

    # Težine faza (zbir = 100): faza upisa je najduža pa nosi najveći deo.
    _PROGRESS_AFTER_PDF = 20
    _PROGRESS_WRITE_SPAN = 75  # 20 → 95 tokom upisa, 100 na kraju

    def __init__(self, processor: DocumentProcessor, files: SelectedFiles) -> None:
        super().__init__()
        self._processor = processor
        self._files = files

    def run(self) -> None:
        try:
            self.progress_updated.emit(0)
            self.status_updated.emit("Čitanje PDF-a…")
            pdf_result = self._processor.pdf_mapper.map_pdf(self._files.pdf_path)
            self.progress_updated.emit(self._PROGRESS_AFTER_PDF)

            self.status_updated.emit(f"Upisivanje {len(pdf_result.employees)} zaposlenih u Excel…")
            excel_report = self._processor.excel_updater.update(
                self._files.excel_path,
                pdf_result.employees,
                progress_callback=self._emit_write_progress,
            )
            self.progress_updated.emit(100)
            self.processing_finished.emit(pdf_result, excel_report)
        except Exception as error:  # noqa: BLE001 — sve ide u UI poruku, ne ruši app
            log.exception("Obrada PDF→Excel nije uspela")
            self.processing_failed.emit(str(error))

    def _emit_write_progress(self, percent: int) -> None:
        """Mapira 0–100% faze upisa u ukupni opseg 20–95%."""
        overall = self._PROGRESS_AFTER_PDF + int(percent / 100 * self._PROGRESS_WRITE_SPAN)
        self.progress_updated.emit(min(overall, 95))


class ExcelOpThread(QThread):
    """Generički pozadinski izvršilac jedne ExcelUpdater operacije.

    Zamenjuje nekadašnje skoro-identične thread klase (generate/change/holiday/
    report): primi operaciju (vezani metod) + argumente i emituje rezultat.
    Operacijama koje podržavaju napredak (`with_progress=True`) prosleđuje
    `progress_callback`; read-only/brze operacije ga izostave. Sve greške se
    loguju (sa traceback-om) i šalju u UI kao tekst — nikad ne ruše app.
    """

    finished_ok: Signal = Signal(object)
    failed: Signal = Signal(str)
    progress_updated: Signal = Signal(int)

    def __init__(
        self,
        operation: "Callable[..., object]",
        *args: object,
        with_progress: bool = True,
        **kwargs: object,
    ) -> None:
        super().__init__()
        self._operation = operation
        self._args = args
        self._kwargs = kwargs
        self._with_progress = with_progress

    def run(self) -> None:
        try:
            if self._with_progress:
                self._kwargs["progress_callback"] = self.progress_updated.emit
            result = self._operation(*self._args, **self._kwargs)
            self.progress_updated.emit(100)
            self.finished_ok.emit(result)
        except Exception as error:  # noqa: BLE001 — sve ide u UI poruku, ne ruši app
            log.exception(
                "Excel operacija '%s' nije uspela",
                getattr(self._operation, "__name__", self._operation),
            )
            self.failed.emit(str(error))


class MainWindow(QMainWindow):
    """Glavni prozor za biranje fajlova pre obrade."""

    def __init__(self) -> None:
        super().__init__()
        self.settings_manager = SettingsManager()
        self.document_processor = DocumentProcessor()
        # Sve aktivne pozadinske niti drže se ovde (sprečava GC dok rade i omogućava
        # da ih `closeEvent` sačeka). Niti se uklanjaju kad se `finished` emituje.
        self._threads: list[QThread] = []

        self.setWindowTitle("EvidencijaV2 – evidencija dolazaka")
        self.setWindowIcon(
            self.style().standardIcon(QStyle.StandardPixmap.SP_FileDialogDetailedView)
        )
        self.setMinimumWidth(720)
        self.resize(780, 580)
        self.setAcceptDrops(True)
        self._build_ui()
        self._load_default_excel()
        self._update_file_state()

    def _build_ui(self) -> None:
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(24, 24, 24, 24)
        main_layout.setSpacing(14)

        title = QLabel("Priprema obrade dokumenata")
        title.setObjectName("title")
        subtitle = QLabel("Izaberite PDF i Excel fajl, ili ih prevucite u prozor.")
        subtitle.setObjectName("subtitle")
        main_layout.addWidget(title)
        main_layout.addWidget(subtitle)

        main_layout.addWidget(self._build_processing_group())
        main_layout.addWidget(self._build_admin_group())
        main_layout.addWidget(self._build_reports_group())

        # Traka napretka i status su zajednički za sve operacije.
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFormat("%p%")
        self.progress_bar.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.progress_bar.setFixedHeight(22)
        self.progress_bar.hide()
        main_layout.addWidget(self.progress_bar)

        self.status_label = QLabel("")
        self.status_label.setObjectName("statusLabel")
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_label.hide()
        main_layout.addWidget(self.status_label)

        main_layout.addStretch()

    def _build_processing_group(self) -> QGroupBox:
        group = QGroupBox("Obrada dokumenata")
        layout = QVBoxLayout(group)
        layout.setSpacing(12)

        form = QFormLayout()
        form.setSpacing(12)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.pdf_input = QLineEdit()
        self.pdf_input.setReadOnly(True)
        self.pdf_input.setPlaceholderText("PDF fajl nije izabran")
        self.pdf_input.textChanged.connect(self._update_file_state)
        pdf_row, self.pdf_indicator = self._create_file_picker(self.pdf_input, self.choose_pdf)
        form.addRow("PDF fajl:", pdf_row)

        self.excel_input = QLineEdit()
        self.excel_input.setReadOnly(True)
        self.excel_input.setPlaceholderText("Excel fajl nije izabran")
        self.excel_input.textChanged.connect(self._update_file_state)
        excel_row, self.excel_indicator = self._create_file_picker(
            self.excel_input, self.choose_excel
        )
        form.addRow("Excel fajl:", excel_row)
        layout.addLayout(form)

        note = QLabel(
            "Izabrani Excel se automatski pamti kao podrazumevani za sledeće pokretanje."
        )
        note.setObjectName("note")
        note.setWordWrap(True)
        layout.addWidget(note)

        actions = QHBoxLayout()
        clear_button = QPushButton("Obriši podrazumevani Excel")
        clear_button.setIcon(self._icon(QStyle.StandardPixmap.SP_DialogResetButton))
        clear_button.setToolTip("Zaboravi zapamćeni Excel fajl.")
        clear_button.clicked.connect(self.clear_default_excel)
        self.start_button = QPushButton("Pokreni obradu")
        self.start_button.setObjectName("primaryButton")
        self.start_button.setIcon(self._icon(QStyle.StandardPixmap.SP_MediaPlay))
        self.start_button.setToolTip("Pročitaj PDF i upiši dolaske u izabrani Excel.")
        self.start_button.clicked.connect(self.start_processing)
        actions.addWidget(clear_button)
        actions.addStretch()
        actions.addWidget(self.start_button)
        layout.addLayout(actions)
        return group

    def _build_admin_group(self) -> QGroupBox:
        group = QGroupBox("Administracija")
        grid = QGridLayout(group)
        grid.setSpacing(10)

        self.change_department_button = QPushButton("Promeni odeljenje")
        self.change_department_button.setIcon(self._icon(QStyle.StandardPixmap.SP_BrowserReload))
        self.change_department_button.setToolTip("Premesti tabele zaposlenog u drugo odeljenje.")
        self.change_department_button.clicked.connect(self.change_department)

        self.new_employee_button = QPushButton("Novi zaposleni")
        self.new_employee_button.setIcon(self._icon(QStyle.StandardPixmap.SP_FileDialogNewFolder))
        self.new_employee_button.setToolTip("Dodaj zaposlenog u ZAPOSLENI i napravi mu tabelu.")
        self.new_employee_button.clicked.connect(self.add_employee)

        self.generate_tables_button = QPushButton("Generiši tabele")
        self.generate_tables_button.setIcon(
            self._icon(QStyle.StandardPixmap.SP_FileDialogContentsView)
        )
        self.generate_tables_button.setToolTip("Napravi mesečne tabele za sve zaposlene.")
        self.generate_tables_button.clicked.connect(self.generate_tables)

        self.add_holiday_button = QPushButton("Dodaj praznik")
        self.add_holiday_button.setIcon(self._icon(QStyle.StandardPixmap.SP_DialogApplyButton))
        self.add_holiday_button.setToolTip(
            "Upiši državni/verski praznik svim zaposlenima kao neradni dan."
        )
        self.add_holiday_button.clicked.connect(self.add_holiday)

        grid.addWidget(self.change_department_button, 0, 0)
        grid.addWidget(self.new_employee_button, 0, 1)
        grid.addWidget(self.generate_tables_button, 1, 0)
        grid.addWidget(self.add_holiday_button, 1, 1)
        return group

    def _build_reports_group(self) -> QGroupBox:
        group = QGroupBox("Izveštaji")
        layout = QVBoxLayout(group)
        self.monthly_report_button = QPushButton("Izgeneriši mesečni izveštaj")
        self.monthly_report_button.setIcon(self._icon(QStyle.StandardPixmap.SP_FileIcon))
        self.monthly_report_button.setToolTip(
            "Pravi PDF izveštaj za izabrani mesec: radni dani, rad i odsustva."
        )
        self.monthly_report_button.clicked.connect(self.generate_monthly_report)
        layout.addWidget(self.monthly_report_button)
        return group

    def _icon(self, pixmap: QStyle.StandardPixmap) -> "QIcon":
        return self.style().standardIcon(pixmap)

    def _create_file_picker(
        self, input_field: QLineEdit, callback: object
    ) -> tuple[QWidget, QLabel]:
        row_widget = QWidget()
        row_layout = QHBoxLayout(row_widget)
        row_layout.setContentsMargins(0, 0, 0, 0)
        row_layout.setSpacing(8)
        row_layout.addWidget(input_field, 1)

        indicator = QLabel("")
        indicator.setObjectName("fileIndicator")
        indicator.setFixedWidth(18)
        indicator.setAlignment(Qt.AlignmentFlag.AlignCenter)
        row_layout.addWidget(indicator)

        choose_button = QPushButton("Izaberi…")
        choose_button.setIcon(self._icon(QStyle.StandardPixmap.SP_DialogOpenButton))
        choose_button.clicked.connect(callback)
        row_layout.addWidget(choose_button)
        return row_widget, indicator

    def choose_pdf(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(self, "Izaberite PDF fajl", "", PDF_FILTER)
        if file_path:
            self.pdf_input.setText(file_path)

    def choose_excel(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(self, "Izaberite Excel fajl", "", EXCEL_FILTER)
        if not file_path:
            return

        self.excel_input.setText(file_path)
        self.settings_manager.save_default_excel(file_path)

    def _load_default_excel(self) -> None:
        saved_path = self.settings_manager.get_default_excel()
        if saved_path:
            self.excel_input.setText(saved_path)

    def clear_default_excel(self) -> None:
        self.settings_manager.clear_default_excel()
        self.excel_input.clear()

    def _files_valid(self) -> bool:
        """Tačno kada su i PDF i Excel ulaz postavljeni na postojeće fajlove."""
        return (
            bool(self.pdf_input.text())
            and Path(self.pdf_input.text()).is_file()
            and bool(self.excel_input.text())
            and Path(self.excel_input.text()).is_file()
        )

    def _update_file_state(self) -> None:
        """Osvežava „✓" indikatore i aktivnost dugmeta „Pokreni obradu"."""
        for line_edit, indicator in (
            (self.pdf_input, self.pdf_indicator),
            (self.excel_input, self.excel_indicator),
        ):
            valid = bool(line_edit.text()) and Path(line_edit.text()).is_file()
            indicator.setText("✓" if valid else "")
            indicator.setStyleSheet("color:#2e7d32; font-weight:700;" if valid else "")
        self.start_button.setEnabled(self._files_valid())

    # --- Prevuci i pusti (drag & drop) -----------------------------------

    def dragEnterEvent(self, event: object) -> None:
        if event.mimeData().hasUrls() and any(
            self._classify_dropped_path(url.toLocalFile())
            for url in event.mimeData().urls()
        ):
            event.acceptProposedAction()

    def dropEvent(self, event: object) -> None:
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            kind = self._classify_dropped_path(path)
            if kind == "pdf":
                self.pdf_input.setText(path)
            elif kind == "excel":
                self.excel_input.setText(path)
                self.settings_manager.save_default_excel(path)

    @staticmethod
    def _classify_dropped_path(path: str) -> str:
        """Vraća 'pdf' / 'excel' / '' prema ekstenziji prevučenog fajla."""
        if not path:
            return ""
        suffix = Path(path).suffix.lower()
        if suffix == ".pdf":
            return "pdf"
        if suffix in SUPPORTED_EXCEL_EXTENSIONS:
            return "excel"
        return ""

    def _validated_excel_path(self) -> Path | None:
        """Putanja izabranog Excel fajla, ili None uz upozorenje ako fajl ne valja."""
        path = Path(self.excel_input.text())
        if not path.is_file():
            QMessageBox.warning(
                self, "Excel nije spreman", "Prvo izaberite postojeći Excel fajl."
            )
            return None
        return path

    def _register_thread(self, thread: QThread) -> None:
        """Drži referencu na nit i skida je sa liste kad se završi."""
        self._threads.append(thread)
        thread.finished.connect(lambda: self._forget_thread(thread))

    def _forget_thread(self, thread: QThread) -> None:
        if thread in self._threads:
            self._threads.remove(thread)
        thread.deleteLater()

    def _run_excel_async(
        self,
        operation: "Callable[..., object]",
        *args: object,
        busy_text: str,
        on_success: "Callable[[object], None]",
        error_title: str = "Greška",
        with_progress: bool = True,
        **kwargs: object,
    ) -> None:
        """Pokreće `operation` na pozadinskoj niti uz zaključanu dugmad i napredak.

        Sav COM rad nad Excel-om ide kroz ovo (nikad na GUI niti, da se UI ne
        zaledi tokom ~sporog otvaranja/snimanja). Po završetku/grešci vraća UI u
        normalu i poziva `on_success` ili prikaže poruku.
        """
        self._set_registry_actions_enabled(False)
        self.status_label.setText(busy_text)
        self.status_label.show()
        self.progress_bar.setValue(0)
        self.progress_bar.show()

        thread = ExcelOpThread(operation, *args, with_progress=with_progress, **kwargs)
        if with_progress:
            thread.progress_updated.connect(self.progress_bar.setValue)

        def _on_ok(result: object) -> None:
            self._finish_excel_op()
            on_success(result)

        def _on_failed(message: str) -> None:
            self._finish_excel_op()
            QMessageBox.critical(self, error_title, str(message))

        thread.finished_ok.connect(_on_ok)
        thread.failed.connect(_on_failed)
        self._register_thread(thread)
        thread.start()

    def _finish_excel_op(self) -> None:
        """Vraća UI u normalu posle pozadinske Excel operacije."""
        self.progress_bar.hide()
        self.status_label.hide()
        self._set_registry_actions_enabled(True)

    def closeEvent(self, event: object) -> None:
        """Sačeka nedovršene pozadinske niti pre gašenja.

        Bez ovoga bi zatvaranje prozora tokom Excel operacije uništilo QThread koji
        još radi (pad aplikacije) i ostavilo „zombi" Excel proces sa zaključanim
        fajlom. Vidi `_open_workbook` (isti razlog se rešava i tamo).
        """
        running = [t for t in self._threads if t.isRunning()]
        if running:
            answer = QMessageBox.question(
                self,
                "Operacija u toku",
                "Operacija nad Excel-om je u toku. Sačekati da se završi pre izlaska?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if answer == QMessageBox.StandardButton.No:
                event.ignore()
                return
            QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            try:
                for thread in running:
                    thread.wait()
            finally:
                QApplication.restoreOverrideCursor()
        event.accept()

    def change_department(self) -> None:
        excel_path = self._validated_excel_path()
        if excel_path is None:
            return

        updater = self.document_processor.excel_updater
        self._run_excel_async(
            updater.load_registry,
            excel_path,
            busy_text="Učitavanje zaposlenih…",
            error_title="Greška",
            with_progress=False,
            on_success=lambda loaded: self._change_department_after_load(
                excel_path, loaded
            ),
        )

    def _change_department_after_load(self, excel_path: Path, loaded: object) -> None:
        entries, departments = loaded  # type: ignore[misc]
        if not entries:
            QMessageBox.information(
                self, "Nema zaposlenih", "Sheet ZAPOSLENI nema nijednog zaposlenog."
            )
            return

        dialog = ChangeDepartmentDialog(entries, departments, self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        employee_name, new_department = dialog.result_values()

        self._run_excel_async(
            self.document_processor.excel_updater.change_department,
            excel_path,
            employee_name,
            new_department,
            busy_text=f"Premeštanje: {employee_name} → {new_department}…",
            error_title="Greška pri promeni odeljenja",
            on_success=self._on_change_department_finished,
        )

    def _on_change_department_finished(self, report: object) -> None:
        old = report.old_department or "bez odeljenja"
        sections: list[dict] = [
            {
                "title": "Promena odeljenja",
                "palette": ResultDialog.DEPT,
                "rows": [
                    ("Zaposleni", report.employee_name),
                    ("Staro odeljenje", old),
                    ("Novo odeljenje", report.new_department),
                ],
            }
        ]
        if report.created_sheet:
            sections.append({
                "title": "Novo kreirano",
                "palette": ResultDialog.CREATED,
                "items": [f"Novi sheet: {report.new_department}"],
            })
        if report.moved_tables:
            sections.append({
                "title": f"Premešteno tabela: {len(report.moved_tables)}",
                "palette": ResultDialog.CREATED,
                "items": list(report.moved_tables),
            })
        else:
            sections.append({
                "title": "Tabele",
                "palette": ResultDialog.WARNING,
                "items": ["Zaposleni nije imao postojeće tabele za premeštanje."],
            })
        ResultDialog(
            "Odeljenje promenjeno",
            f"{report.employee_name}: {old} → {report.new_department}",
            sections,
            self,
        ).exec()

    def add_employee(self) -> None:
        excel_path = self._validated_excel_path()
        if excel_path is None:
            return

        updater = self.document_processor.excel_updater
        self._run_excel_async(
            updater.load_registry,
            excel_path,
            busy_text="Učitavanje zaposlenih…",
            error_title="Greška",
            with_progress=False,
            on_success=lambda loaded: self._add_employee_after_load(excel_path, loaded),
        )

    def _add_employee_after_load(self, excel_path: Path, loaded: object) -> None:
        _entries, departments = loaded  # type: ignore[misc]
        dialog = NewEmployeeDialog(departments, self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        values = dialog.result_values()

        self._run_excel_async(
            self.document_processor.excel_updater.add_employee,
            excel_path,
            busy_text=f"Dodavanje zaposlenog: {values['name']}…",
            error_title="Greška pri dodavanju zaposlenog",
            with_progress=False,
            on_success=self._on_add_employee_finished,
            **values,
        )

    def _on_add_employee_finished(self, report: object) -> None:
        sections: list[dict] = [
            {
                "title": "Dodat zaposleni",
                "palette": ResultDialog.STAT,
                "rows": [
                    ("Zaposleni", report.employee_name),
                    ("Odeljenje", report.department),
                ],
            }
        ]
        created: list[str] = []
        if report.created_sheet:
            created.append(f"Novi sheet: {report.department}")
        if report.created_table:
            created.append(f"Nova tabela: {report.created_table}")
        if created:
            sections.append({
                "title": "Novo kreirano",
                "palette": ResultDialog.CREATED,
                "items": created,
            })
        if report.table_note:
            sections.append({
                "title": "Napomena",
                "palette": ResultDialog.WARNING,
                "items": [report.table_note],
            })
        ResultDialog(
            "Zaposleni dodat",
            f"{report.employee_name} je dodat u odeljenje {report.department}",
            sections,
            self,
        ).exec()

    def generate_tables(self) -> None:
        excel_path = self._validated_excel_path()
        if excel_path is None:
            return

        dialog = GenerateTablesDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        month = dialog.selected_month()

        self._run_excel_async(
            self.document_processor.excel_updater.generate_tables,
            excel_path,
            month,
            busy_text=f"Generisanje tabela za {month.name}…",
            error_title="Greška pri generisanju tabela",
            on_success=self._on_generate_finished,
        )

    def _set_registry_actions_enabled(self, enabled: bool) -> None:
        """Zaključava/otključava dugmad tokom pozadinske operacije nad Excel-om."""
        self.change_department_button.setEnabled(enabled)
        self.new_employee_button.setEnabled(enabled)
        self.generate_tables_button.setEnabled(enabled)
        self.add_holiday_button.setEnabled(enabled)
        self.monthly_report_button.setEnabled(enabled)
        self.start_button.setEnabled(enabled and self._files_valid())

    def _on_generate_finished(self, report: object) -> None:
        month_name = report.month.name.capitalize()
        sections: list[dict] = [
            {
                "title": "Statistika",
                "palette": ResultDialog.STAT,
                "rows": [
                    ("Mesec", month_name),
                    ("Kreirano tabela", str(len(report.created_tables))),
                ],
            }
        ]
        if report.created_sheets:
            sections.append({
                "title": "Novi sheet-ovi",
                "palette": ResultDialog.CREATED,
                "items": list(report.created_sheets),
            })
        if report.created_tables:
            sections.append({
                "title": "Nove tabele",
                "palette": ResultDialog.CREATED,
                "items": list(report.created_tables),
            })
        if report.existing_tables:
            sections.append({
                "title": f"Već postojale (preskočeno): {len(report.existing_tables)}",
                "palette": ResultDialog.WARNING,
                "items": list(report.existing_tables),
            })
        if report.skipped_employees:
            sections.append({
                "title": "Preskočeni zaposleni",
                "palette": ResultDialog.WARNING,
                "items": list(report.skipped_employees),
            })
        ResultDialog(
            "Tabele generisane",
            f"Tabele za {month_name} su generisane",
            sections,
            self,
        ).exec()

    def add_holiday(self) -> None:
        excel_path = self._validated_excel_path()
        if excel_path is None:
            return

        dialog = AddHolidayDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        values = dialog.result_values()

        self._run_excel_async(
            self.document_processor.excel_updater.add_holiday,
            excel_path,
            str(values["kind"]),
            str(values["name"]),
            values["start_date"],
            values["end_date"],
            busy_text=f"Upisivanje praznika {values['kind']}-{values['name']}…",
            error_title="Greška pri dodavanju praznika",
            on_success=self._on_add_holiday_finished,
        )

    def _on_add_holiday_finished(self, report: object) -> None:
        sections: list[dict] = [
            {
                "title": "Praznik upisan",
                "palette": ResultDialog.STAT,
                "rows": [
                    ("Praznik", f"{report.kind}-{report.name}"),
                    ("Upisanih blokova", str(report.written_blocks)),
                ],
            }
        ]
        if report.skipped:
            # Sa scroll-om nema potrebe za skraćivanjem — prikaži sve preskočeno.
            sections.append({
                "title": f"Preskočeno: {len(report.skipped)}",
                "palette": ResultDialog.WARNING,
                "items": list(report.skipped),
            })
        ResultDialog(
            "Praznik dodat",
            f"Praznik {report.kind}-{report.name} je upisan",
            sections,
            self,
        ).exec()

    def generate_monthly_report(self) -> None:
        excel_path = self._validated_excel_path()
        if excel_path is None:
            return

        dialog = MonthlyReportDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        month = dialog.selected_month()
        # Godina iz imena fajla (Evidencija2026.xlsx → 2026), a ne tekuća — da naslov i
        # ime PDF-a budu tačni i kad se npr. u januaru pravi izveštaj za prošli decembar.
        year = ExcelUpdater._report_year_from_path(excel_path)

        self._run_excel_async(
            self.document_processor.excel_updater.collect_monthly_report,
            excel_path,
            month,
            busy_text=f"Čitanje podataka za {month.name}…",
            error_title="Greška pri pravljenju izveštaja",
            on_success=lambda rows: self._save_monthly_report(rows, month, year),
        )

    def _save_monthly_report(self, rows: object, month: Month, year: int) -> None:
        default_name = f"Mesecni izvestaj {month.name.capitalize()} {year}.pdf"
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Sačuvaj mesečni izveštaj", default_name, "PDF fajlovi (*.pdf)"
        )
        if not file_path:
            return
        try:
            MonthlyReportPdf().render(list(rows), month, year, Path(file_path))
        except Exception as error:  # noqa: BLE001 — prikaži u UI poruci, ne ruši app
            log.exception("Pravljenje PDF izveštaja nije uspelo")
            QMessageBox.critical(self, "Greška pri pravljenju PDF-a", str(error))
            return
        QMessageBox.information(
            self, "Izveštaj sačuvan", f"PDF izveštaj je sačuvan:\n{file_path}"
        )

    def start_processing(self) -> None:
        selected_files = SelectedFiles(
            pdf_path=Path(self.pdf_input.text()),
            excel_path=Path(self.excel_input.text()),
        )
        validation_error = selected_files.validate()
        if validation_error:
            QMessageBox.warning(self, "Fajlovi nisu spremni", validation_error)
            return

        # Zaključaj sve akcije (ne samo „Pokreni"): inače bi se tokom obrade mogla
        # pokrenuti druga COM operacija nad istim fajlom (drugi pisač → izgubljen upis).
        self._set_registry_actions_enabled(False)
        self.start_button.setText("Obrada u toku…")
        self.progress_bar.setValue(0)
        self.progress_bar.show()
        self.status_label.show()

        thread = ProcessingThread(self.document_processor, selected_files)
        thread.processing_finished.connect(self._on_processing_finished)
        thread.processing_failed.connect(self._on_processing_failed)
        thread.status_updated.connect(self.status_label.setText)
        thread.progress_updated.connect(self.progress_bar.setValue)
        self._register_thread(thread)
        thread.start()

    def _on_processing_finished(self, pdf_result: object, excel_report: object) -> None:
        self.progress_bar.hide()
        self.status_label.hide()
        self.start_button.setText("Pokreni obradu")
        self._set_registry_actions_enabled(True)
        self._update_file_state()
        ReportDialog(pdf_result, excel_report, self).exec()

    def _on_processing_failed(self, error_message: str) -> None:
        self.progress_bar.hide()
        self.status_label.hide()
        self.start_button.setText("Pokreni obradu")
        self._set_registry_actions_enabled(True)
        self._update_file_state()
        QMessageBox.critical(self, "Greška pri obradi", error_message)


def main() -> int:
    _configure_logging()
    app = QApplication(sys.argv)
    app.setOrganizationName("EvidencijaV2")
    app.setApplicationName("EvidencijaV2")
    app.setStyleSheet(
        """
        QWidget { font-family: 'Segoe UI'; font-size: 14px; }
        QLabel#title { font-size: 21px; font-weight: 600; }
        QLabel#subtitle, QLabel#note { color: #5b6470; }
        QLabel#fileIndicator { font-size: 15px; }
        QGroupBox {
            font-weight: 600;
            border: 1px solid #c8cdd3;
            border-radius: 8px;
            margin-top: 12px;
            padding: 12px;
        }
        QGroupBox::title {
            subcontrol-origin: margin;
            subcontrol-position: top left;
            left: 12px;
            padding: 0 6px;
            color: #37474f;
        }
        QLineEdit { padding: 8px; border: 1px solid #c8cdd3; border-radius: 4px; }
        QPushButton { padding: 8px 14px; border: 1px solid #aeb6bf; border-radius: 4px; }
        QPushButton:disabled { color: #9aa3ab; border-color: #d6dade; background: #f3f4f6; }
        QPushButton#primaryButton { background: #1769aa; border-color: #1769aa; color: white; }
        QPushButton#primaryButton:hover { background: #115a93; }
        QPushButton#primaryButton:disabled { background: #b8c4cf; border-color: #b8c4cf; color: #eef1f4; }
        QLabel#statusLabel { color: #1769aa; font-size: 13px; }
        QProgressBar {
            border: 1px solid #c8cdd3;
            background: #e8eaed;
            border-radius: 6px;
            color: #263238;
            font-size: 12px;
            font-weight: 600;
        }
        QProgressBar::chunk { background: #1769aa; border-radius: 5px; }
        """
    )
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
