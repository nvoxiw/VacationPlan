# -*- coding: utf-8 -*-
"""Создание пояснительной записки VacationPlan в формате DOCX.

Запуск: python tools/make_report.py [--allow-missing-screenshots]
Относительные пути считаются от корня проекта, а не от текущего каталога.
"""
from __future__ import annotations

import argparse
import ast
import struct
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "VacationPlan - Пояснительная записка.docx"
SHOT_DIR = ROOT / "docs" / "screenshots"
SHOTS = {
    "departments": ("departments.png", "Список подразделений"),
    "employees": ("employees.png", "Справочник сотрудников"),
    "vacation_requests": ("vacation_requests.png", "Реестр заявок на отпуск"),
    "vacation_audit": ("vacation_audit.png", "Журнал аудита изменений"),
    "employee": ("employee.png", "Рабочее место сотрудника"),
    "manager": ("manager.png", "Рабочее место руководителя"),
    "stats": ("stats.png", "Статистика использования отпусков"),
    "erd": ("erd.png", "ER-диаграмма базы данных"),
    "dfd": ("dfd.png", "Диаграмма потоков данных"),
    "team": ("team.png", "Вкладка «Команда» и форма добавления сотрудника"),
}
TEST_RESULTS = {
    "T01": "Пройдено: Windows x64",
    **dict.fromkeys(("T02", "T03", "T04", "T05", "T06", "T07", "T08", "T09", "T10", "T11", "T16"), "Пройдено: TestClient"),
    "T12": "Пройдено: SQLite",
    **dict.fromkeys(("T13", "T14", "T15"), "Пройдено: Edge"),
}
TEST_SUMMARY = (
    "Команда python -m unittest -v: 11 тестов прошли без ошибок. Они используют временные базы и проверяют "
    "отпускные заявки, остатки, статистику, историю, добавление сотрудников, параллельную подачу и миграцию. "
    "Переносимая сборка прошла браузерный прогон в Microsoft Edge. Отдельно её запустили с копией рабочей базы: "
    "в четырёх таблицах не обнаружили изменений, проверки целостности и внешних ключей прошли. Исходный файл не меняли."
)


def set_report_font(rpr) -> None:
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    fonts.attrib.clear()
    for charset in ("ascii", "hAnsi", "cs", "eastAsia"):
        fonts.set(qn(f"w:{charset}"), "Times New Roman")
    for tag in ("sz", "szCs"):
        node = rpr.find(qn(f"w:{tag}"))
        if node is None:
            node = OxmlElement(f"w:{tag}")
            rpr.append(node)
        node.set(qn("w:val"), "28")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    repeat = OxmlElement("w:tblHeader")
    repeat.set(qn("w:val"), "true")
    tr_pr.append(repeat)


def set_cell_text(cell, value, *, header=False) -> None:
    p = cell.paragraphs[0]
    p.style = "Report Table Text"
    if header:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(str(value))


class Report:
    def __init__(self):
        self.doc = Document()
        self._configure()
        self.figure_no = 0
        self.table_no = 0
        self.new_page = False
        self.chapter = ""

    def _configure(self):
        sec = self.doc.sections[0]
        self._page_layout(sec)
        styles = self.doc.styles
        defaults = styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
        set_report_font(defaults)
        defaults.find(qn("w:lang")).set(qn("w:val"), "ru-RU")
        normal = styles["Normal"]
        set_report_font(normal._element.get_or_add_rPr())
        normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        normal.paragraph_format.line_spacing = 1.5
        normal.paragraph_format.first_line_indent = Cm(1.25)
        normal.paragraph_format.space_after = normal.paragraph_format.space_before = Pt(0)

        def style(name, alignment, indent=0, spacing=1.5):
            st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            st.base_style = normal
            f = st.paragraph_format
            f.alignment = alignment
            f.first_line_indent = Cm(indent)
            f.line_spacing = spacing
            return st

        for level in (1, 2, 3):
            st = style(f"Report Section {level}", WD_ALIGN_PARAGRAPH.CENTER, spacing=259 / 240)
            st.paragraph_format.keep_with_next = st.paragraph_format.keep_together = True
            outline = OxmlElement("w:outlineLvl")
            outline.set(qn("w:val"), "9")
            st._element.pPr.append(outline)
        style("Report Table Text", WD_ALIGN_PARAGRAPH.LEFT)
        style("Report Table Caption", WD_ALIGN_PARAGRAPH.JUSTIFY).paragraph_format.keep_with_next = True
        style("Report Figure Caption", WD_ALIGN_PARAGRAPH.CENTER).paragraph_format.keep_together = True
        listing = style("Report Listing", WD_ALIGN_PARAGRAPH.JUSTIFY)
        listing.paragraph_format.keep_together = True
        listing._element.get_or_add_rPr().append(OxmlElement("w:noProof"))
        toc_title = style("Report Contents Title", WD_ALIGN_PARAGRAPH.LEFT, spacing=259 / 240)
        toc_title.paragraph_format.space_before = Pt(12)
        toc_title.paragraph_format.keep_with_next = True
        toc = style("toc 1", WD_ALIGN_PARAGRAPH.LEFT, spacing=278 / 240)
        toc._element.attrib.pop(qn("w:customStyle"), None)
        toc.paragraph_format.space_after = Pt(5)
        toc.paragraph_format.keep_together = True
        toc.paragraph_format.tab_stops.add_tab_stop(Cm(16.48), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        set_report_font(toc._element.get_or_add_rPr())

        footer = sec.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer.paragraph_format.first_line_indent = Cm(0)
        footer.paragraph_format.line_spacing = 1
        set_report_font(footer.style._element.get_or_add_rPr())
        add_field(footer, "PAGE", "1")
        settings = self.doc.settings._element
        for name in ("hideSpellingErrors", "hideGrammaticalErrors"):
            settings.insert_element_before(OxmlElement(f"w:{name}"), "w:defaultTabStop")
        update = OxmlElement("w:updateFields")
        update.set(qn("w:val"), "true")
        settings.append(update)
        self.doc.core_properties.title = "Пояснительная записка к проекту VacationPlan"
        self.doc.core_properties.subject = "База данных планирования и согласования отпусков"
        self.doc.core_properties.author = "____________________________"

    @staticmethod
    def _page_layout(sec, landscape=False):
        sec.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = (Cm(29.7), Cm(21)) if landscape else (Cm(21), Cm(29.7))
        sec.top_margin, sec.bottom_margin = (Cm(3), Cm(1.5)) if landscape else (Cm(2), Cm(2))
        sec.left_margin, sec.right_margin = (Cm(2), Cm(2)) if landscape else (Cm(3), Cm(1.5))
        sec.header_distance = sec.footer_distance = Cm(1.25)

    def p(self, text="", *, style=None, align=None, first=True, italic=False):
        p = self.doc.add_paragraph(style=style)
        if self.new_page:
            p.paragraph_format.page_break_before = True
            self.new_page = False
        if align is not None:
            p.alignment = align
        if not first:
            p.paragraph_format.first_line_indent = Cm(0)
        if text:
            p.add_run(text).italic = italic
        return p

    def h(self, text, level=1):
        if level == 1:
            self.chapter = text.split()[0] if text[0].isdigit() else ""
            if text.startswith("Приложение "):
                self.chapter = text.split()[1].rstrip(".")
            self.figure_no = self.table_no = 0
        left = level == 1 and self.chapter in {"", "1", "5"}
        p = self.p(text, style=f"Report Section {level}",
                   align=WD_ALIGN_PARAGRAPH.LEFT if left else None)
        if left:
            p.paragraph_format.first_line_indent = Cm(1.25)
        f = p.paragraph_format
        if not f.page_break_before:
            f.space_before = Pt(16)
        f.space_after = Pt(16)
        return p

    def page(self):
        self.new_page = True

    def orientation(self, landscape=False):
        sec = self.doc.add_section(WD_SECTION_START.NEW_PAGE)
        self._page_layout(sec, landscape)
        self.new_page = False

    def bullet(self, text):
        return self.p(f"– {text}")

    def table(self, headers, rows, widths=None, title=None):
        self.caption(title or " / ".join(headers), table=True)
        t = self.doc.add_table(rows=1, cols=len(headers))
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.style = "Table Grid"
        t.autofit = widths is None
        ind = OxmlElement("w:tblInd")
        ind.set(qn("w:w"), "108")
        ind.set(qn("w:type"), "dxa")
        t._tbl.tblPr.insert_element_before(ind, "w:tblLayout", "w:tblLook")
        set_repeat_table_header(t.rows[0])
        for cell, value in zip(t.rows[0].cells, headers):
            set_cell_text(cell, value, header=True)
            cell.paragraphs[0].paragraph_format.keep_with_next = True
        for row in rows:
            for cell, value in zip(t.add_row().cells, row):
                set_cell_text(cell, value)
        for row in t.rows:
            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if widths:
            for column, width in zip(t.columns, widths):
                column.width = Cm(width)
                for cell in column.cells:
                    cell.width = Cm(width)
        return t

    def caption(self, text, *, table=False, italic=False):
        if table:
            self.table_no += 1
            kind, number = "Таблица", self.table_no
        else:
            self.figure_no += 1
            kind, number = "Рисунок", self.figure_no
        index = f"{self.chapter}.{number}" if self.chapter else str(number)
        fmt = "Report Table Caption" if table else "Report Figure Caption"
        p = self.p(f"{kind} {index} – {text}", style=fmt, italic=italic)
        if table:
            p.paragraph_format.space_before = Pt(10)
        else:
            p.paragraph_format.space_after = Pt(10)
        return p

    def image(self, key, width=15.5, max_height=15):
        filename, title = SHOTS[key]
        path = SHOT_DIR / filename
        p = self.p(align=WD_ALIGN_PARAGRAPH.CENTER, first=False)
        p.paragraph_format.line_spacing = 1
        p.paragraph_format.keep_with_next = True
        if path.exists():
            with path.open("rb") as stream:
                stream.seek(16)
                px_width, px_height = struct.unpack(">II", stream.read(8))
            picture = p.add_run().add_picture(str(path), width=Cm(min(width, max_height * px_width / px_height)))
            picture._inline.docPr.set("descr", title)
        else:
            p.add_run(f"[Место для иллюстрации: {path.relative_to(ROOT)}]").italic = True
        self.caption(title, italic=key not in {"erd", "dfd", "employee", "manager"})

    def code(self, text):
        for line in text.strip("\n").splitlines():
            self.p(line or " ", style="Report Listing")

    def numbered(self, items, suffix="."):
        numbering = self.doc.part.numbering_part.element
        abstract_id = max(int(node.get(qn("w:abstractNumId"))) for node in numbering.findall(qn("w:abstractNum"))) + 1
        abstract = OxmlElement("w:abstractNum")
        abstract.set(qn("w:abstractNumId"), str(abstract_id))
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), "0")
        for tag, value in (("start", "1"), ("numFmt", "decimal"), ("suff", "space"),
                           ("lvlText", f"%1{suffix}"), ("lvlJc", "left")):
            child = OxmlElement(f"w:{tag}")
            child.set(qn("w:val"), value)
            lvl.append(child)
        rpr = OxmlElement("w:rPr")
        set_report_font(rpr)
        lvl.append(rpr)
        abstract.append(lvl)
        numbering.insert_element_before(abstract, "w:num")
        num = numbering.add_num(abstract_id)
        for text in items:
            p = self.p(text)
            props = p._p.get_or_add_pPr().get_or_add_numPr()
            props.get_or_add_ilvl().val = 0
            props.get_or_add_numId().val = num.numId


def add_field(p, instruction, placeholder):
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    p.add_run()._r.append(begin)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    p.add_run()._r.append(instr)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    p.add_run()._r.append(separate)
    p.add_run(placeholder)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    p.add_run()._r.append(end)


def field_toc(r):
    r.page()
    r.p("Содержание", style="Report Contents Title")
    p = r.p(style="toc 1")
    # Word uses the local list separator in the style mapping.
    add_field(p, 'TOC \\t "Report Section 1;1;Report Section 2;1;Report Section 3;1" \\h \\z',
              "Оглавление обновится при открытии документа в Word")


def screenshot_presence() -> list[Path]:
    return [SHOT_DIR / name for name, _ in SHOTS.values() if not (SHOT_DIR / name).is_file()]


def cover(r: Report):
    def line(text, before=0):
        p = r.p(text, align=WD_ALIGN_PARAGRAPH.CENTER, first=False)
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.keep_together = True
        return p

    for text, gap in (
        ("Министерство науки и высшего образования Российской Федерации", 0),
        ("Федеральное государственное бюджетное образовательное учреждение высшего образования", 8),
        ("«РЫБИНСКИЙ ГОСУДАРСТВЕННЫЙ АВИАЦИОННЫЙ ТЕХНИЧЕСКИЙ УНИВЕРСИТЕТ ИМЕНИ П.А. СОЛОВЬЕВА»", 0),
    ):
        line(text, before=gap).paragraph_format.line_spacing = 278 / 240
    line("Институт информационных технологий и систем управления", before=19)
    line("Кафедра математического и программного обеспечения электронных вычислительных средств")
    line("КУРСОВАЯ РАБОТА", before=24)
    line("по дисциплине", before=41)
    line("База данных")
    line("на тему: «Разработка базы данных и приложения VacationPlan для планирования и согласования отпусков»")

    for label, value, signature, gap in (
        ("Студент группы _________", "____________________", True, 34),
        ("Руководитель", "____________________", True, 20),
        ("Оценка", "__________", False, 20),
    ):
        p = r.p(f"{label}\t{value}", align=WD_ALIGN_PARAGRAPH.LEFT, first=False)
        p.paragraph_format.space_before = Pt(gap)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(16.3), WD_TAB_ALIGNMENT.RIGHT)
        p.paragraph_format.keep_with_next = signature
        if signature:
            p = r.p("\t(Подпись, дата)", align=WD_ALIGN_PARAGRAPH.LEFT, first=False)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(10.2), WD_TAB_ALIGNMENT.CENTER)

    line("Рыбинск, 2026", before=124).paragraph_format.line_spacing = 278 / 240


def build(r: Report):
    cover(r)
    r.page(); r.h("Задание")
    r.h("Наименование и основание разработки", 2)
    r.p("VacationPlan помогает вести список сотрудников команды и планировать их ежегодные отпуска. Сотрудник подаёт заявку и проверяет остаток дней. Руководитель добавляет сотрудников, сверяет периоды отпусков, принимает решения по заявкам и просматривает статистику. Основание для проектирования — задание на курсовую работу по дисциплине «Базы данных».")
    r.h("Цель и задачи", 2)
    r.p("Цель работы — спроектировать реляционную базу данных и реализовать настольное переносимое приложение с браузерным интерфейсом для учёта отпускных заявок. Программа поставляется как Windows exe и использует SQLite файл vacation_plan.db рядом с exe; отдельный сервер СУБД для демонстрационной сборки не требуется.")
    r.numbered(["описать границы предметной области, роли пользователей, документы и правила согласования;", "построить ER-модель и логическую схему отношений, определить ключи, внешние ключи и ограничения;", "описать фактическую схему SQLite и полный состав столбцов и индексов;", "реализовать операции чтения и изменения данных с транзакционной обработкой;", "подготовить интерфейс сотрудника и руководителя, выдачу реестров и статистического отчёта;", "показать выполнение типовых сценариев на демонстрационной базе и зафиксировать результаты."], suffix=")")
    r.h("Результат и календарный план", 2)
    r.table(["Этап", "Содержание результата", "Срок"], [
        ("Анализ", "Предметная область, роли, входные и выходные формы", "____________"),
        ("Проектирование", "ER-модель, отношения, ограничения, словарь данных", "____________"),
        ("Реализация", "SQLite схема, Python приложение, отчётные запросы", "____________"),
        ("Проверка и оформление", "Демонстрационные сценарии, записка, защита", "____________")])

    field_toc(r)

    r.page(); r.h("Введение")
    r.p("Планирование отпусков требует согласовать интересы сотрудника и руководителя с ограничениями годового лимита и кадрового плана. При ручном обмене сообщениями сложно быстро определить, сколько дней остаётся сотруднику, есть ли другие заявки на те же даты и кто принял решение. Запись истории отдельно от заявки также затрудняет восстановление последовательности согласования.")
    r.p("VacationPlan объединяет четыре взаимосвязанных набора сведений: подразделения, сотрудники, заявки на отпуск и историю статусов. Сотрудник подаёт запрос на период дат. Система вычисляет календарную продолжительность и проверяет годовые лимиты. Руководитель видит заявки своей команды и совпадения периодов. Итоги рассчитываются по текущим данным базы.")
    r.p("Проект ограничен учётом календарных дней отпуска, заявок и их согласования. Он не ведёт табель рабочего времени, праздничный календарь, больничные, графики смен, кадровые приказы, расчёт заработной платы и интеграцию с кадровой системой. Демонстрационная база содержит учебные записи; перед производственным использованием организации пришлось бы загрузить реальные справочники и настроить правила доступа.")
    r.p("Для разработки нужны Python 3.12 и зависимости из requirements.txt. FastAPI принимает HTTP-запросы, Jinja2 формирует HTML, а JavaScript отправляет данные форм без перехода в документацию API. Встроенный модуль sqlite3 работает с файлом на диске. PyInstaller включает интерпретатор, библиотеки и файлы интерфейса в сборку для Windows x64. На компьютере для демонстрации достаточно браузера и доступной для записи папки.")
    r.p("Рабочую схему SQLite задаёт sqlite_schema.sql. Файлы schema_postgresql.sql и reports_postgresql.sql — архивный вариант для другой СУБД. Переносимая сборка их не выполняет. Проверки API, SQLite и интерфейса описаны в разделе 12.")

    r.page(); r.h("1 Описание предметной области")
    r.h("1.1 Характеристика и границы", 2)
    r.p("Предметная область охватывает ежегодное планирование отпусков в организации с подразделениями и иерархией сотрудников. Каждый сотрудник относится к одному подразделению, может иметь назначенного руководителя и располагает годовым лимитом календарных дней. Сотрудник создаёт заявку с начальной и конечной датами. Система резервирует дни для статусов «на согласовании» и «согласована», освобождает их при отклонении или отмене и относит согласованный прошедший период к использованным дням.")
    r.p("Руководитель рассматривает заявки своей команды и добавляет сотрудников в свой отдел. Он может согласовать заявку, пока период не закончился. Совпадение дат отпусков коллег видно в графике, но не блокирует решение. Сотрудник не может подать новую заявку, если её даты пересекаются с его активной заявкой.")
    r.h("1.2 Участники и права", 2)
    r.table(["Роль", "Информационная потребность", "Действия в прототипе"], [
        ("Сотрудник", "Собственный лимит, остаток, статусы и история", "Подать заявку; просматривать свои данные; отменить заявку на согласовании либо согласованный будущий отпуск"),
        ("Руководитель", "Список сотрудников, заявки, пересечения, статистика", "Искать и добавлять сотрудников; согласовывать или отклонять заявки команды"),
        ("Администратор", "Справочники и демонстрационное состояние", "Представлен в справочнике ролей; полный интерфейс администрирования в прототипе не реализован")])
    r.p("В текущей учебной сборке роль выбирается через режим приложения и идентификатор профиля в запросе. Аутентификация, пароль, проверка личности и промышленная модель авторизации отсутствуют. Проверки менеджера ограничивают доступность команды на уровне бизнес-логики, но не заменяют защиту веб-сервиса в реальной организации.")
    r.h("1.3 Основные процессы", 2)
    r.numbered(["Сотрудник выбирает период и отправляет заявку с комментарием.", "Сервис проверяет даты, активность профиля, назначение руководителя, пересечение с активными заявками и доступные дни по каждому календарному году периода.", "В одной транзакции сервис добавляет заявку и первоначальную запись аудита.", "Руководитель открывает список команды, сверяет даты и пересечения, затем принимает решение.", "Сервис меняет статус и записывает переход в журнал. Повторное решение по уже обработанной заявке отклоняется.", "Сотрудник может отменить ожидающую заявку либо будущую согласованную заявку; событие попадает в аудит.", "Сервис рассчитывает остатки и помесячную статистику для выбранного года."])

    r.h("1.4 Правила расчёта и статусов", 2)
    r.table(["Показатель", "Правило"], [
        ("Длительность заявки", "end_date − start_date + 1 календарный день; обе граничные даты включаются"),
        ("Активные дни", "Дни заявок со статусом pending или approved, попавшие внутрь календарного года"),
        ("Ожидают решения", "Пересечение активных дней со статусом pending и выбранного года"),
        ("Запланировано", "Активное пересечение со статусом approved и end_date не раньше текущей даты"),
        ("Использовано", "Активное пересечение со статусом approved и end_date раньше текущей даты"),
        ("Доступно", "Годовой лимит минус ожидающие, запланированные и использованные дни выбранного года"),
        ("Пересечение команды", "Интервалы двух заявок пересекаются, сотрудники различны, оба статуса активны; результат информационный")])
    r.p("Заявка, переходящая через границу календарного года, делится для проверки доступности на годовые части. Столбец vacation_requests.days вычисляет число дней из дат при чтении. Для годового баланса приложение вычисляет часть периода по заявкам, а не хранит отдельный счётчик остатка.")
    r.h("1.5 Жизненный цикл заявки", 2)
    r.table(["Исходное состояние", "Событие", "Результат", "Кто выполняет"], [
        ("Нет записи", "Подача корректного периода", "pending", "Сотрудник"),
        ("pending", "Согласование", "approved", "Назначенный руководитель"),
        ("pending", "Отклонение", "rejected", "Назначенный руководитель"),
        ("pending", "Отмена", "cancelled", "Сотрудник"),
        ("approved, дата начала впереди", "Отмена", "cancelled", "Сотрудник"),
        ("approved, период завершён", "Расчёт представления", "completed label; статус в БД остаётся approved", "Приложение")])
    r.p("После окончания согласованного отпуска интерфейс показывает completed. В таблице заявок сохраняется статус approved.")

    r.page(); r.h("2 Входные документы и формы")
    r.p("Сотрудник вводит период отпуска и комментарий. Руководитель заполняет форму решения по заявке или добавляет сотрудника. Исходный состав команд программа создаёт при первом запуске на пустой базе.")
    r.h("2.1 Форма подачи заявки", 2)
    r.table(["Поле формы", "Тип / обязательность", "Проверка и назначение"], [
        ("Идентификатор сотрудника", "Целое число, обязательно", "Профиль должен существовать и быть активным"),
        ("Дата начала", "Текст ДД.ММ.ГГГГ или ГГГГ-ММ-ДД, обязательно", "Существующая дата, не раньше текущей даты"),
        ("Дата окончания", "Текст ДД.ММ.ГГГГ или ГГГГ-ММ-ДД, обязательно", "Существующая дата, не раньше даты начала"),
        ("Комментарий", "Строка до 500 символов, необязательно", "Приложение убирает пробелы по краям и сохраняет комментарий")])
    r.p("Сотрудник набирает или вставляет даты в текстовые поля. Счётчик показывает число календарных дней вместе с первой и последней датой. Браузер выводит ошибки периода при отправке и сохраняет введённые даты, чтобы сотрудник мог их исправить.")
    r.p("Форма переводит даты в ISO YYYY-MM-DD и отправляет JSON в POST /api/vacations. При успехе сервер возвращает номер заявки, число дней и статус pending. Интерфейс выбирает год начала отпуска и сбрасывает поиск и фильтры, чтобы показать новую заявку. Руководитель видит её в списке заявок команды.")
    r.h("2.2 Форма решения руководителя", 2)
    r.table(["Поле", "Тип / обязательность", "Проверка и назначение"], [
        ("Номер заявки", "Целое число в URL", "Идентифицирует запись"),
        ("Идентификатор руководителя", "Целое число, обязательно", "Роль и принадлежность заявки команде проверяются сервером"),
        ("Комментарий", "Строка до 500 символов, необязательно", "Сохраняется в записи аудита; при пустом поле используется текст действия"),
        ("Операция", "approve или reject", "Задаётся отдельным URL; допускается только для pending")])
    r.p("Операции выполняются запросами POST /api/vacations/{request_id}/approve и /reject. Нельзя согласовать завершившийся период или повторно изменить уже обработанную заявку. При отмене сотрудника сервер сверяет владельца и допустимое состояние. Строка аудита содержит старый и новый статусы, пользователя, время и пояснение.")
    r.h("2.3 Форма добавления сотрудника", 2)
    r.table(["Поле", "Тип / обязательность", "Проверка и назначение"], [
        ("Идентификатор руководителя", "manager_id, целое число", "Кабинет передаёт выбранный профиль; сервер проверяет активность и роль manager или admin"),
        ("Имя и фамилия", "full_name, до 120 символов", "Обязательное поле; имя должно содержать буквы"),
        ("Рабочая почта", "email, до 254 символов", "Обязательное поле; адрес проверяется по формату и по всему справочнику без учёта регистра"),
        ("Календарных дней отпуска в год", "annual_limit, целое число JSON", "От 1 до 366; если поле в запросе отсутствует, сервер использует 28")])
    r.p("По кнопке «Сохранить сотрудника» форма отправляет JSON в POST /api/employees. В одной транзакции сервер проверяет профиль руководителя и наличие адреса, затем добавляет запись в employees. Для нового профиля сервер задаёт роль employee, отдел и идентификатор выбранного руководителя. После HTTP 201 сотрудник доступен в списке команды, демо-профилях и годовом отчёте. При повторном адресе сервер отвечает HTTP 409, при неверных полях — HTTP 422. Схема SQLite не меняется.")
    r.h("2.4 Исходные справочные сведения", 2)
    r.p("При первом запуске на пустой базе приложение создаёт подразделения «Разработка», «Продажи», «HR» и шесть учебных профилей. Руководитель может пополнить свою команду через форму. Прототип не импортирует кадровые данные и не позволяет редактировать или удалять существующие записи через кабинет.")

    r.page(); r.h("3 Выходные документы и сообщения")
    r.p("В таблице перечислены семь отчётных форм. Кабинеты показывают их в браузере, API возвращает статистику в JSON. На вкладке «Команда» руководитель ищет сотрудников по ФИО или почте. В приложении В приведены SQL-запросы для отчётных форм; их можно выполнить на копии базы с нужными параметрами. Программа не создаёт файлы экспорта.")
    rows = [
        ("1. Карточка остатка сотрудника", "Сотрудник, лимит, ожидающие, использованные, запланированные, доступно", "Выбор + вычисление", "profile, balance, totals"),
        ("2. История отпусков сотрудника", "Интервалы, статус, длительность и комментарий", "Поиск по сотруднику + сортировка", "GET / и таблица заявок"),
        ("3. Реестр заявок команды", "Заявка, сотрудник, отдел, период, дни, статус, отправка", "Выбор по руководителю + сортировка", "REQUESTS, team"),
        ("4. Контроль пересечений команды", "Активные совпадающие даты разных сотрудников", "Поиск + сравнение интервалов", "conflicts"),
        ("5. Журнал аудита заявки", "Дата, новый статус, автор, примечание; SQL также возвращает старый статус", "Поиск по заявке + сортировка", "SELECT vacation_audit"),
        ("6. Годовой отчёт команды", "Показатели по сотрудникам и выбранному году", "Динамический параметр года + вычисление", "GET /api/reports/usage"),
        ("7. Диаграмма использованных дней", "Сумма по месяцам выбранного года", "Агрегирование SQL, сложение по месяцам в Python", "report / totals")]
    r.table(["Документ", "Состав", "Тип операции", "Источник"], rows,
            widths=(4.0, 5.2, 3.7, 3.6), title="Выходные формы и источники данных")
    r.h("3.1 Параметры и маршрутизация", 2)
    r.p("Выбор года задаётся параметром year и ограничивается диапазоном 1–9999. Для отчёта сотрудника передаётся person, для режима команды — person руководителя и mode=manager. Статусы и периоды представления могут фильтроваться в интерфейсе. Сотрудник получает личную информацию; руководитель — информацию по команде. Годовой отчёт содержит год, показатели участников и 12 месячных значений для графика.")
    r.h("3.2 Сообщения приложения", 2)
    r.table(["Ситуация", "Реакция"], [
        ("Заявка создана", "Показываются id, число дней и сообщение о резервировании"),
        ("Некорректный период или нехватка дней", "HTTP 400 с причиной и рассчитанным доступным количеством"),
        ("Найден активный дубликат", "HTTP 409, повторная заявка не создаётся"),
        ("Нет назначенного согласующего", "HTTP 409 с указанием, что требуется руководитель"),
        ("Нет записи в профиле / команде", "HTTP 404"),
        ("Статус уже обработан либо действие запрещено", "HTTP 409"),
        ("Действие требует руководителя, но роль не подходит", "HTTP 403")])
    r.h("3.3 Пример статистической формы", 2)
    r.p("На рисунке 3.1 показана вкладка «Статистика». Число над столбцом показывает сумму календарных дней закончившихся согласованных отпусков за месяц. Таблица под графиком показывает показатели по отдельным сотрудникам. Изменение года пересчитывает и таблицу, и график. Для сверки сумму 12 столбцов сравнивают с суммой столбца «Использовано» по участникам отчёта.")
    r.image("stats", width=13.2)
    r.p("Ожидающие заявки отображаются как резерв. Дни согласованного отпуска попадают в «Использовано» после его окончания. До этого отпуск учитывается в графе «Согласовано / идёт». Согласование будущего отпуска не меняет столбцы графика.")

    r.page(); r.h("4 Список ограничений и бизнес-правил")
    rules = [
        ("C01", "Имя подразделения обязательно и уникально."),
        ("C02", "ФИО обязательно; адрес электронной почты обязателен и уникален."),
        ("C03", "Роль сотрудника принадлежит employee, manager, admin."),
        ("C04", "Сотрудник ссылается на существующее подразделение; руководитель ссылается на сотрудника."),
        ("C05", "Годовой лимит по умолчанию составляет 28 дней. Схема требует положительное значение; форма и API ограничивают целое число диапазоном 1–366."),
        ("C06", "Активность сотрудника хранится целочисленным флагом is_active."),
        ("C07", "Заявка ссылается на существующего сотрудника."),
        ("C08", "Дата окончания не может предшествовать дате начала."),
        ("C09", "Количество дней положительно и вычисляется включительно по границам дат."),
        ("C10", "Разрешённые сохранённые статусы: pending, approved, rejected, cancelled."),
        ("C11", "Новая заявка начинается с pending; даты не могут быть прошедшими."),
        ("C12", "Для сотрудника запрещено пересечение дат активных заявок pending/approved."),
        ("C13", "Заявка не превышает остаток ни в одном затронутом календарном году."),
        ("C14", "Для новой заявки нужен назначенный активный профиль согласующего с ролью manager или admin."),
        ("C15", "Руководитель рассматривает только активных сотрудников своей команды."),
        ("C16", "Решение доступно только для pending; прошедший период согласовать нельзя."),
        ("C17", "Сотрудник может отменить pending или будущую approved заявку."),
        ("C18", "Каждая смена статуса и создание заявки сопровождаются записью аудита в той же транзакции."),
        ("C19", "Внешние ключи SQLite включаются при каждом соединении через PRAGMA foreign_keys=ON."),
        ("C20", "Ограничения пересечений, дат относительно текущего дня и доступного лимита реализует приложение; схема SQLite не содержит соответствующего триггера."),
        ("C21", "Текущий локальный HTTP сервис не обеспечивает аутентификацию и не предназначен для сетевого многопользовательского размещения."),
        ("C22", "Активный профиль manager или admin может добавить сотрудника в свой отдел. Редактирование и удаление профилей и подразделений через кабинет отсутствуют."),
        ("C23", "При добавлении сотрудника сервер проверяет уникальность почты без учёта регистра и диапазон лимита 1–366 дней.")]
    r.table(["Код", "Ограничение"], rules, widths=(1.3, 15.2), title="Ограничения и правила предметной области")
    r.p("SQLite вычисляет days и отвергает прямую запись в этот столбец [1]. При произвольном SQL-доступе всё ещё можно создать пересекающиеся интервалы или сменить статус без аудита. Флаг is_active не имеет CHECK на 0/1, а внешний ключ manager_id проверяет существование профиля, но не его роль и не отсутствие цикла. Для рабочих сценариев изменения проходят через приложение.")

    r.page(); r.h("5 Инфологическая модель")
    r.h("5.1 Сущности и атрибуты", 2)
    r.table(["Сущность", "Назначение", "Идентификатор", "Основные связи"], [
        ("Department", "Организационная единица", "id", "Один отдел содержит много сотрудников"),
        ("Employee", "Участник процесса, сотрудник или руководитель", "id", "Ссылается на отдел и при наличии на руководителя; имеет заявки и записи аудита"),
        ("VacationRequest", "Запрос сотрудника на отпуск и текущее состояние", "id", "Принадлежит одному сотруднику; может иметь множество событий аудита"),
        ("VacationAudit", "Событие создания или перехода статуса", "id", "Ссылается на заявку; автор может быть не задан")])
    r.h("5.2 Семантика отношений", 2)
    r.p("Связь Department–Employee имеет кардинальность 1:N: каждое значение department_id у сотрудника обязательно и ссылается на один отдел; один отдел может пока не иметь сотрудников. Employee–Employee образует рекурсивную связь руководитель–подчинённый 1:N. В SQLite manager_id допускает NULL для корневой записи и внешний ключ на employees.id для назначенного руководителя. Семантику ролей руководство проверяет приложение.")
    r.p("Связь Employee–VacationRequest имеет кардинальность 1:N. Каждая заявка относится к одному сотруднику. VacationRequest–VacationAudit также имеет кардинальность 1:N: журнал хранит последовательность событий, у каждой записи задана заявка. changed_by допускает NULL, поэтому аудиторское событие может сохраняться без ссылки на пользователя, хотя прикладные операции передают автора.")
    r.h("5.3 Идентификация и бизнес-смысл", 2)
    r.p("Суррогатные целочисленные ключи id обеспечивают устойчивую ссылку даже при изменении имени или адреса сотрудника. Email служит уникальным альтернативным ключом. Название отдела уникально. Внешние ключи не задают каскадное удаление; физическое удаление записей с зависимостями ограничивается SQLite. Для кадровой истории предпочтительно деактивировать сотрудника через is_active, сохраняя прежние заявки и аудит.")
    r.p("Диаграмма показывает четыре таблицы, их ключи и кратности связей. Она описывает фактическую схему SQLite, а не PostgreSQL вариант.")
    r.orientation(landscape=True)
    r.image("erd", width=24, max_height=15)
    r.orientation()

    r.h("6 Даталогическая модель и словарь данных").paragraph_format.space_before = Pt(0)
    r.p("В словаре перечислены таблицы VacationPlan, их поля, ключи и ограничения. Типы INTEGER и TEXT задают сродство типа SQLite, но эти таблицы не используют режим STRICT. Дата отпуска хранится в формате YYYY-MM-DD, отметка времени — в формате YYYY-MM-DD HH:MM:SS.")
    schemas = [
        ("departments", [
            ("id", "INTEGER", "нет", "PRIMARY KEY AUTOINCREMENT", "Идентификатор подразделения"),
            ("name", "TEXT", "нет", "NOT NULL, UNIQUE", "Наименование подразделения")]),
        ("employees", [
            ("id", "INTEGER", "нет", "PRIMARY KEY AUTOINCREMENT", "Идентификатор сотрудника"),
            ("full_name", "TEXT", "нет", "NOT NULL", "Фамилия, имя и отчество"),
            ("email", "TEXT", "нет", "NOT NULL, UNIQUE", "Уникальный адрес электронной почты"),
            ("role", "TEXT", "нет", "NOT NULL, CHECK employee/manager/admin", "Роль в приложении"),
            ("department_id", "INTEGER", "нет", "NOT NULL, FK departments.id", "Подразделение сотрудника"),
            ("manager_id", "INTEGER", "да", "FK employees.id", "Непосредственный руководитель"),
            ("annual_limit", "INTEGER", "нет", "DEFAULT 28, CHECK > 0", "Годовой лимит календарных дней"),
            ("is_active", "INTEGER", "нет", "DEFAULT 1", "Флаг активности; 1 — активен")]),
        ("vacation_requests", [
            ("id", "INTEGER", "нет", "PRIMARY KEY AUTOINCREMENT", "Идентификатор заявки"),
            ("employee_id", "INTEGER", "нет", "NOT NULL, FK employees.id", "Автор заявки"),
            ("start_date", "TEXT", "нет", "NOT NULL", "Начало периода, ISO YYYY-MM-DD"),
            ("end_date", "TEXT", "нет", "NOT NULL, CHECK end_date >= start_date", "Конец периода включительно"),
            ("days", "INTEGER", "нет", "VIRTUAL, NOT NULL, CHECK > 0", "Календарная длительность включительно; значение не хранится"),
            ("status", "TEXT", "нет", "DEFAULT pending; CHECK по четырём статусам", "Текущий статус процесса"),
            ("submitted_at", "TEXT", "нет", "DEFAULT CURRENT_TIMESTAMP", "Время создания записи"),
            ("decided_at", "TEXT", "да", "нет", "Время решения руководителя"),
            ("decided_by", "INTEGER", "да", "FK employees.id", "Сотрудник, принявший решение"),
            ("comment", "TEXT", "да", "нет", "Комментарий автора заявки")]),
        ("vacation_audit", [
            ("id", "INTEGER", "нет", "PRIMARY KEY AUTOINCREMENT", "Идентификатор события аудита"),
            ("request_id", "INTEGER", "нет", "NOT NULL, FK vacation_requests.id", "Заявка, к которой относится событие"),
            ("old_status", "TEXT", "да", "нет", "Статус до перехода; NULL при создании"),
            ("new_status", "TEXT", "нет", "NOT NULL", "Статус после действия"),
            ("changed_by", "INTEGER", "да", "FK employees.id", "Инициатор изменения"),
            ("changed_at", "TEXT", "нет", "DEFAULT CURRENT_TIMESTAMP", "Время события"),
            ("note", "TEXT", "да", "нет", "Причина или пояснение")])]
    for number, (table_name, cols) in enumerate(schemas, 1):
        r.h(f"6.{number} Таблица {table_name}", 2)
        r.table(["Столбец", "Тип", "NULL", "Ограничение / значение", "Содержание"], cols,
                widths=(3.4, 2.55, 1.75, 4.75, 4.05), title=f"Словарь полей {table_name}")
    r.p("Для проверки вычисляемых столбцов применяется PRAGMA table_xinfo: PRAGMA table_info не показывает их [1].")
    r.p("В таблице employees нет отдельного столбца vacation_balance. Приложение рассчитывает остаток из годового лимита и пересекающихся с годом заявок. SQLite задаёт временные отметки CURRENT_TIMESTAMP в UTC. Журнал показывает дату и автора; точное время можно проверить в БД.")

    r.h("6.5 Индексы и физическая схема", 2)
    r.table(["Индекс", "Таблица / столбцы", "Уник.", "Назначение"], [
        ("sqlite_autoindex_departments_1", "departments(name)", "Да", "Поддержка уникальности названия; создаётся ограничением UNIQUE"),
        ("sqlite_autoindex_employees_1", "employees(email)", "Да", "Поддержка уникальности адреса; создаётся ограничением UNIQUE"),
        ("idx_employees_department", "employees(department_id)", "Нет", "Поиск состава подразделения"),
        ("idx_employees_manager", "employees(manager_id)", "Нет", "Выбор сотрудников команды"),
        ("idx_requests_employee_dates", "vacation_requests(employee_id, start_date, end_date)", "Нет", "Поиск заявок сотрудника и кандидатов на интервал"),
        ("idx_requests_status_dates", "vacation_requests(status, start_date, end_date)", "Нет", "Выбор по статусу и диапазону дат"),
        ("idx_audit_request", "vacation_audit(request_id, id)", "Нет", "Упорядоченная история конкретной заявки")],
        widths=(6.8, 5.15, 1.35, 3.2), title="Индексы SQLite")
    r.p("SQLite создаёт два autoindex для UNIQUE. Столбец INTEGER PRIMARY KEY служит псевдонимом rowid и не требует отдельного индекса. Внешние ключи не задают ON DELETE CASCADE. Служебная таблица sqlite_sequence хранит последние значения AUTOINCREMENT; предметная схема к ней не обращается.")
    r.p("В составном индексе заявок первый столбец ограничивает поиск по сотруднику, а следующий даёт диапазон даты начала. Проверка даты конца может оставаться фильтром по найденным строкам: структура индекса не обещает одновременного диапазонного поиска по обеим неравенствам. План для конкретного запроса показывает EXPLAIN QUERY PLAN [2].")
    r.code("""PRAGMA table_xinfo('vacation_requests');
PRAGMA foreign_key_list('vacation_requests');
PRAGMA index_list('vacation_requests');
PRAGMA index_info('idx_requests_employee_dates');""")
    r.p("Образцы записей четырёх таблиц приведены в приложении Б. Строки справочников дают контекст, а снимки заявок и аудита позволяют проверить связи по идентификаторам.")

    r.page(); r.h("7 Нормализация и схема данных")
    r.h("7.1 Функциональные зависимости", 2)
    r.p("В departments первичный ключ id определяет name; уникальность name задаёт альтернативный кандидатный ключ. В employees ключ id определяет full_name, email, role, department_id, manager_id, annual_limit, is_active; email также уникален. В vacation_requests id определяет все атрибуты одной заявки, включая сотрудника, интервал, days, статус, отметки времени и комментарий. В vacation_audit id определяет заявку, значения старого и нового статуса, автора, время и примечание.")
    r.h("7.2 Нормальные формы", 2)
    r.p("Первая нормальная форма выполняется: каждое поле содержит одно скалярное значение, а группы заявок и событий вынесены в отдельные строки. Составные повторяющиеся списки сотрудников или событий внутри одной ячейки не хранятся.")
    r.p("Вторая нормальная форма выполняется: отношения используют одноатрибутные первичные ключи, поэтому частичная функциональная зависимость не возникает. Уникальные email и название отдела задают альтернативные одноатрибутные ключи.")
    r.p("В третьей нормальной форме отсутствуют транзитивные зависимости хранимых неключевых атрибутов от ключа. Например, название подразделения следует из department_id, поэтому его хранят в departments и получают соединением. Имя руководителя берут из связанной записи employees. Время решения хранится как характеристика заявки, а журнал сохраняет отдельные события с собственным ключом; равенство отметок времени не идентифицирует событие.")
    r.p("Для перечисленных зависимостей хранимые отношения находятся в НФБК: каждый нетривиальный детерминант содержит кандидатный ключ. Идентификатор однозначно задаёт один объект; имя подразделения и адрес сотрудника задают альтернативные ключи в своих справочниках. Пара дат не идентифицирует заявку: один и тот же период может встретиться у разных сотрудников или в нескольких уже закрытых заявках одного сотрудника.")
    r.h("7.3 Вычисляемая проекция days", 2)
    r.p("Для совместимости с существующими SELECT SQLite предоставляет days как GENERATED ALWAYS AS … VIRTUAL [1]. Детерминант (start_date, end_date) определяет вычисляемую проекцию days, которая не входит в набор независимо хранимых атрибутов. Результат SELECT с days содержит эту производную зависимость; вывод о НФБК относится к хранимым отношениям.")
    r.p("SQLite вычисляет days при чтении по формуле CAST(julianday(end_date) − julianday(start_date) AS INTEGER) + 1. INSERT принимает даты без days; попытку задать вычисляемый столбец напрямую SQLite отклоняет. При миграции старой базы приложение заменяет обычный столбец виртуальным, сохраняя прежние номера заявок и историю.")
    r.h("7.4 Текстовая схема связей", 2)
    r.code("""departments (1) ───────< employees (N)
employees   (1) ───────< employees (N)   руководитель → подчинённый
employees   (1) ───────< vacation_requests (N)
vacation_requests (1) ─< vacation_audit (N)
employees   (0..1) ────< vacation_audit (N)   автор события""")
    r.p("Индексы не меняют логические отношения. Порядок вставки демонстрационных данных сначала создаёт отделы, затем руководителей и сотрудников, после чего можно добавлять заявки и события аудита.")

    r.page(); r.h("8 Реализация серверной части")
    r.h("8.1 Состав слоя данных", 2)
    r.p("Модуль database.py открывает sqlite3 соединение, включает контроль внешних ключей, начинает транзакцию и обеспечивает commit либо rollback. Для чтения вызывается BEGIN, для записи — BEGIN IMMEDIATE. Таймаут ожидания блокировки составляет 10 секунд. После операции соединение закрывается. initialize() выполняет DDL из sqlite_schema.sql и задаёт PRAGMA user_version=2.")
    r.p("При миграции код сохраняет копию с суффиксом .pre-update.db, удаляет прежний изменяемый баланс employees.vacation_balance при его наличии и заменяет старый обычный days вычисляемым. Записи заявок, их номера и ссылки журнала сохраняются. Инициализация добавляет демонстрационный справочник, если таблица employees пуста.")
    r.h("8.2 Создание структуры SQLite", 2)
    r.p("При старте initialize() выполняет sqlite_schema.sql в транзакции. Команды CREATE TABLE и CREATE INDEX используют IF NOT EXISTS: повторный запуск сам по себе не меняет существующую структуру, поэтому обновления старых столбцов вынесены в миграцию. Приложение А содержит полный рабочий DDL и исполняемый алгоритм транзакции.")
    r.h("8.3 Чтение баланса и пересечений", 2)
    r.p("Функция totals() выбирает активные заявки, пересекающие границы указанного года, и вычисляет размер общей части интервалов через julianday(), min() и max(). FILTER разделяет ожидающие, будущие утверждённые и прошедшие утверждённые дни. COALESCE возвращает ноль для пустого набора. balance() вызывает totals() с границами года. conflicts() выбирает заявки руководителя, имеющие активный интервал пересечения с рассматриваемой заявкой.")
    r.code("""CAST(julianday(min(end_date, :end))
   - julianday(max(start_date, :start)) AS INTEGER) + 1 AS days

WHERE employee_id = :employee
  AND status IN ('pending','approved')
  AND start_date <= :end AND end_date >= :start""")
    r.p("Параметры передаются отдельно от текста SQL. Это сохраняет типизацию входных значений и исключает склейку пользовательской строки с командой запроса. Табличные имена и фрагменты запроса в коде заданы разработчиком; параметризация значений сама по себе не служит системой аутентификации.")

    r.h("8.4 Транзакции и конкурентный доступ", 2)
    r.p("Подача заявки выполняет проверку лимита, INSERT заявки и INSERT аудита внутри одного контекста db(write=True). BEGIN IMMEDIATE резервирует право записи до изменения данных. При исключении контекст выполняет rollback; при штатном выходе фиксирует обе записи commit. Поэтому сбой при создании аудита откатывает и саму заявку.")
    r.p("Согласование, отклонение и отмена также меняют заявку и добавляют аудит в одной транзакции. SQLite сериализует писателей на уровне файла. BEGIN IMMEDIATE уменьшает окно, в котором два запроса одновременно проходят проверку и затем создают пересекающиеся заявки. На высокой нагрузке одного локального файла и короткого таймаута недостаточно; серверная СУБД и отдельная модель конкурентного доступа потребовали бы повторного проектирования.")
    r.h("8.5 Запросы и виды обработки", 2)
    r.table(["Тип", "Пример в приложении", "Параметр"], [
        ("Выборка и соединение", "Сотрудники вместе с названием отдела; заявки с ФИО автора", "id / manager_id"),
        ("Поиск", "Заявки по сотруднику, заявке, статусу и пересечению дат", "employee_id, request_id, status, date"),
        ("Вычисление", "Календарные дни периода и остаток годового лимита", "year, today"),
        ("Сортировка", "Заявки команды по времени подачи; аудит по id", "сортировка фиксирована интерфейсом"),
        ("Группировка / агрегирование", "Суммы использованных дней по месяцам; итоги по сотрудникам", "year, режим"),
        ("Модификация", "INSERT сотрудника, заявки или аудита; UPDATE статуса заявки", "данные формы"),
        ("Удаление", "Пользовательское удаление заявки отсутствует; отмена хранится как статус", "не применимо")])
    r.p("Приложение реализует чтение, поиск, расчёты, сортировку, группировку, INSERT и UPDATE. Операция DELETE не предоставлена пользовательскому сценарию: сохранение заявки и её аудита важнее физического удаления, а отмена меняет статус.")

    r.h("8.6 Отчётные выборки и PostgreSQL материалы", 2)
    r.p("Архивные PostgreSQL-файлы используют EXTRACT, date_trunc, daterange, идеи GiST и PL/pgSQL. Они описывают другой вариант хранения остатка и другой набор объектов. Рабочее приложение не создаёт представления v_vacation_balances и v_team_calendar и не запускает эти сценарии. FILTER сам по себе доступен и в SQLite; несовместимость относится к полным текстам запросов и серверным объектам.")
    r.p("Кабинеты получают данные через SQL-запросы в database.py и app.py. GET /api/reports/usage возвращает year, people и used_by_month; интерфейс строит график из 12 месячных сумм. Файл sqlite_reports.sql содержит семь отдельных примеров для той же SQLite-схемы. Это диагностические и учебные запросы: exe не читает файл, а выполняет свои параметризованные запросы. Некоторые примеры выбирают подмножество полей экрана; например, шестой возвращает только использованные дни по сотрудникам.")
    r.h("8.7 План SQL-форм для семи документов", 2)
    r.table(["№", "SQL-операция", "Логика фильтрации", "Результат"], [
        ("1", "SELECT + арифметика / агрегат", "id сотрудника, год", "Баланс"),
        ("2", "SELECT + WHERE + ORDER BY", "сотрудник и активные даты", "История отпусков"),
        ("3", "JOIN + WHERE + ORDER BY", "руководитель команды", "Реестр заявок"),
        ("4", "коррелированный COUNT + диапазон дат", "разные активные сотрудники команды", "Пересечения"),
        ("5", "LEFT JOIN + ORDER BY", "номер заявки", "Журнал аудита"),
        ("6", "LEFT JOIN + GROUP BY + SUM", "год и непосредственная команда", "Годовые итоги по сотрудникам"),
        ("7", "SUM + обрезка интервалов", "начало и конец месяца", "Один столбец диаграммы")], title="Назначение выборок из sqlite_reports.sql")

    r.page(); r.h("9 Спецификация требований")
    r.h("9.1 Назначение и рабочая среда", 2)
    r.p("Сборка для Windows x64 содержит один файл dist/VacationPlan.exe. PyInstaller встраивает шаблоны, статические файлы и SQL-схему. Пользователь запускает exe, программа открывает браузер и создаёт SQLite-файл рядом с исполняемым файлом. Uvicorn принимает запросы на 127.0.0.1; свободный порт выбирает операционная система. Локальный HTTP-интерфейс не использует постоянно назначенный порт.")
    r.p("В исходной среде используются Python, FastAPI, Uvicorn, Jinja2 и python-docx для формирования этой записки. Требования к оборудованию ограничиваются устройством под Windows, современным браузером и правом записи в каталог программы для создания базы. Сетевая доступность для удалённых сотрудников не является требованием прототипа.")
    r.h("9.2 Функциональные требования", 2)
    r.table(["ID", "Требование", "Ожидаемая реакция на ошибку"], [
        ("FR-01", "Открыть режим сотрудника и выбранный профиль", "Показать доступный активный профиль либо сообщение об отсутствии"),
        ("FR-02", "Ввести обе даты текстом, проверить число дней и подать заявку", "Сохранить ввод при ошибке; отклонить неверные даты, недостаток лимита или пересечение"),
        ("FR-03", "Просмотреть собственные заявки и остаток выбранного года", "Проверить допустимый год; показать пустой список при отсутствии записей"),
        ("FR-04", "Отменить допустимую заявку", "Запретить отмену завершённого/недопустимого состояния"),
        ("FR-05", "Просмотреть команду и найти сотрудника по ФИО или почте", "Показать сообщение, если поиск не дал результатов"),
        ("FR-06", "Согласовать или отклонить pending заявку своей команды", "404 для чужой/отсутствующей заявки; 409 для повторного решения"),
        ("FR-07", "Показать совпадения периодов в команде", "Не менять статус при наличии совпадения"),
        ("FR-08", "Получить годовые показатели и помесячные суммы", "Отклонить год за пределами 1–9999 в API"),
        ("FR-09", "Хранить последовательность аудита заявок", "Откатить изменение заявки при сбое записи аудита"),
        ("FR-10", "Добавить сотрудника в отдел руководителя и показать его в команде, профилях и статистике", "Отклонить неверные поля, повторный адрес и запрос от профиля без роли manager/admin")])
    r.h("9.3 Нефункциональные требования и ограничения", 2)
    for x in ["Целостность: внешние ключи включаются для каждого соединения SQLite.", "Надёжность: write операции завершаются commit или rollback как единая единица работы.", "Переносимость демонстрации: база SQLite не требует отдельной установки сервера.", "Понятность: интерфейс показывает статусы на русском языке, даты форматирует для пользователя.", "Безопасность: в прототипе нет входа по паролю, TLS и ролевого управления сессиями; запуск локальный.", "Производительность: объём рассчитан на учебную команду; нагрузочные характеристики не заявлены.", "Ограничения реализации: правила доступности и пересечений проверяет Python, а не SQLite constraints."]:
        r.bullet(x)
    r.h("9.4 Архитектура", 2)
    r.p("Архитектура включает браузерный клиент, FastAPI приложение, модуль работы с данными и файл SQLite. HTML шаблоны формируют страницы, JavaScript формы отправляет fetch запросом JSON. FastAPI валидирует модели Pydantic, функции прикладного слоя применяют бизнес-правила, database.py управляет транзакцией. БД хранит нормализованные сущности и аудит.")

    r.page(); r.h("10 Модель функционирования и интерфейс")
    r.h("10.1 Диаграмма потоков данных", 2)
    r.p("На рисунке 10.1 сотрудник передаёт даты и комментарий, руководитель — решение и пояснение, а приложение возвращает каждому доступные заявки, историю и итоги. Обе роли используют браузер. Служба читает справочники и рассчитывает остаток из активных заявок. При изменении статуса она записывает новое состояние и событие аудита в одну транзакцию.")
    r.image("dfd")
    r.p("Диаграмма показывает потоки данных и границу локального приложения. Стрелки описывают, какие сведения между компонентами передаются; порядок проверок и отката задан алгоритмами раздела 11.")
    r.h("10.2 Меню и навигация", 2)
    r.p("Сотрудник видит форму подачи, остаток дней и свои заявки. Руководитель пользуется вкладками «Заявки», «График команды», «Статистика» и «Команда». В графике нет отклонённых и отменённых заявок, и соответствующие пункты исключены из фильтра статуса. Документация API доступна по адресу /docs. Для переключения демо-профилей пароль не нужен.")
    r.table(["Узел меню / режим", "Назначение", "Основные действия"], [
        ("Сотрудник → Заявки", "Личные интервалы и состояние рассмотрения", "Фильтр/поиск, просмотр, отмена"),
        ("Сотрудник → Новая заявка", "Ввод периода и комментария", "Проверка и отправка"),
        ("Сотрудник → Статистика", "Личные годовые показатели", "Выбор года и просмотр диаграммы"),
        ("Руководитель → Заявки", "Реестр заявок команды", "Просмотр дат, переход к решению"),
        ("Руководитель → График команды", "Активные периоды по дате начала", "Просмотр заявок и совпадений"),
        ("Руководитель → Команда", "Сотрудники команды", "Поиск по ФИО или почте, добавление сотрудника"),
        ("Руководитель → Статистика", "Годовой и месячный итог", "Выбор года, просмотр диаграммы"),
        ("API → /docs", "Проверка HTTP операций", "Просмотр схем и вызов маршрутов")], title="Схема навигации кабинетов")
    r.h("10.3 Сценарий сотрудника", 2)
    r.numbered(["Запустите VacationPlan.exe и выберите профиль в режиме «Сотрудник».", "На вкладке «Заявки» выберите «Год остатка». Сверьте показатели «Доступно», «На согласовании», «Согласовано» и «Использовано». Показатель «Согласовано» включает будущие и текущие дни.", "Введите начало и последний день отпуска в формате ДД.ММ.ГГГГ или ГГГГ-ММ-ДД. Сверьте число дней под полями.", "Нажмите «Подать заявку». После успеха приложение покажет остаток за год начала отпуска. Если появится ошибка, исправьте данные и отправьте форму снова.", "Откройте номер заявки, чтобы посмотреть историю. Отменить можно ожидающую заявку или согласованный отпуск до его начала."])
    r.image("employee")
    r.h("10.4 Сценарий руководителя", 2)
    r.numbered(["Открыть режим «Руководитель» и выбрать профиль.", "На вкладке «Заявки» найти строку на согласовании.", "Сверить даты в «Графике команды» и раскрыть число совпадений.", "Нажать «Согласовать» или «Отклонить». В открывшемся окне при необходимости оставить пояснение и подтвердить решение.", "Открыть номер заявки и проверить новое событие в истории."])
    r.image("manager", width=14)
    r.p("На вкладке «Заявки» раскройте «Сотрудники команды» в карточке с числом сотрудников. Для поиска по имени или почте откройте вкладку «Команда». Чтобы создать профиль, нажмите «Добавить сотрудника», заполните поля и нажмите «Сохранить сотрудника». На рисунке Б.5 показана форма. Если сервер отклонит запрос, исправьте поля по сообщению об ошибке.")

    r.page(); r.h("11 Алгоритмы обработки данных")
    r.h("11.1 Подача заявки", 2)
    r.code("""Получить employee_id, start_date, end_date, comment
Проверить start_date >= today и end_date >= start_date
Открыть транзакцию записи (BEGIN IMMEDIATE)
Загрузить активного сотрудника
Убедиться, что его руководитель активен и имеет роль manager или admin
Проверить отсутствие пересекающейся pending/approved заявки
Для каждого затронутого года:
    вычислить часть интервала внутри года
    вычислить доступные дни с учётом существующих заявок
    отклонить операцию, если запрошенная часть превышает остаток
Вычислить продолжительность для ответа API
Добавить vacation_requests со статусом pending, не вводя days
Добавить vacation_audit с первоначальным статусом
COMMIT; при исключении ROLLBACK
Вернуть id, days, status""")
    r.p("Разделение по году не позволяет целиком вычесть многолетний период из лимита одного года. В цикле для каждого года рассчитывается portion = min(end, 31 декабря) − max(start, 1 января) + 1. Проверка доступного остатка выполняется до INSERT, а BEGIN IMMEDIATE удерживает режим записи до завершения операции.")
    r.h("11.2 Решение и аудит", 2)
    r.code("""Начать транзакцию записи
Проверить, что профиль имеет роль manager или admin
Загрузить заявку только среди активных сотрудников указанной команды
Проверить status = pending
При согласовании проверить, что период не завершён
Обновить status, decided_at и decided_by
Добавить событие audit с old_status, new_status, автором и note
Зафиксировать обе операции; иначе откатить обе""")
    r.h("11.3 Расчёт годового баланса", 2)
    r.p("Для каждой активной заявки приложение получает длину пересечения с выбранным годом. Ожидающие заявки уменьшают доступность как резерв. Согласованная заявка относится к запланированной, пока её конец не прошёл; после окончания — к использованной. Сумма всех трёх категорий вычитается из annual_limit. Просмотр отчёта сам по себе не изменяет базу.")

    r.page(); r.h("12 Тестирование и демонстрация")
    r.p("Проводите проверку на временной SQLite-базе. Для демонстрации выберите Анну Смирнову (id 2), Олега Соколова (id 3) и руководителя Ивана Петрова (id 1). Возьмите даты не раньше сегодняшнего дня и проверьте доступные дни в каждом затронутом году.")
    checks = [
        ("T01", "Открыть переносимую сборку", "Приложение отвечает по локальному адресу и создаёт БД", "Windows x64"),
        ("T02", "Подать будущий период из пяти дней", "HTTP 201; резерв 5, доступно 23 из 28", "TestClient"),
        ("T03", "Подать обратный период через API", "HTTP 400; запись не создаётся", "TestClient"),
        ("T04", "Подать активный интервал с общей граничной датой", "HTTP 409", "TestClient"),
        ("T05", "Запросить больше лимита одного из годов", "HTTP 400; период с допустимой разбивкой принимается", "TestClient"),
        ("T06", "Согласовать заявку; затем отменить до начала", "Резерв переходит в план; после отмены доступны 28 дней", "TestClient"),
        ("T07", "Повторно согласовать ту же заявку", "HTTP 409", "TestClient"),
        ("T08", "Отклонить ожидающую заявку", "HTTP 200; остаток восстановлен", "TestClient"),
        ("T09", "Согласовать заявку чужой команды", "HTTP 404", "TestClient"),
        ("T10", "Запросить статистику с прошедшим отпуском", "Сумма месячных значений совпадает с использованными днями", "TestClient"),
        ("T11", "Открыть карточку после согласования и отмены", "В истории видно пояснение решения и событие отмены", "TestClient"),
        ("T12", "Выполнить INSERT с явным значением days", "SQLite отклоняет запись в вычисляемый столбец", "SQLite"),
        ("T13", "Ввести обратный период, исправить окончание и подать заявку", "После ошибки обе даты остаются в полях; исправленный период проходит", "Браузер"),
        ("T14", "Набрать или вставить даты в двух форматах", "Для пятидневного периода счётчик показывает 5 в обоих форматах", "Браузер"),
        ("T15", "Добавить сотрудника в кабинете и найти по почте", "Профиль виден в команде, демо-профилях и статистике нужного руководителя", "Браузер"),
        ("T16", "Отправить адрес с другим регистром, неверный лимит или профиль сотрудника", "HTTP 409, 422 или 403 соответственно; лишняя запись не появляется", "TestClient"),
    ]
    r.table(["№", "Действие", "Ожидаемый результат", "Способ / итог"],
            [(key, action, expected, TEST_RESULTS.get(key, method)) for key, action, expected, method in checks],
            widths=(1.3, 5.0, 6.25, 3.95), title="Проверки приложения")
    r.p(TEST_SUMMARY or "В таблице указаны способы проверки. Итоги прогона этой версии следует внести после запуска тестов командой python -m unittest -v и проверки интерфейса в браузере.")
    r.h("12.1 План демонстрации", 2)
    r.numbered(["Запустите переносимый exe и покажите файл базы.", "Введите даты, проверьте длительность, подайте заявку и откройте историю.", "Переключитесь на руководителя и покажите пересекающиеся интервалы.", "Примите решение по заявке и проверьте запись аудита.", "Добавьте сотрудника через вкладку «Команда» и найдите его в статистике."])

    r.page(); r.h("13 Руководство пользователя и эксплуатация")
    r.h("13.1 Запуск переносимой версии", 2)
    r.p("Скопируйте dist/VacationPlan.exe в доступную для записи папку на Windows x64 и запустите двойным щелчком. Приложение откроет браузер. Если вкладка не появилась, скопируйте адрес 127.0.0.1 со случайным портом из консольного окна. Python, Docker и PostgreSQL не нужны. Для чистого запуска достаточно exe; для переноса сохранённых заявок возьмите также vacation_plan.db.")
    r.p("Чтобы завершить работу, пользователь закрывает консольное окно приложения. Перед переносом или резервным копированием следует остановить процесс и скопировать весь файл базы. Во время работы копирование файла без согласованного snapshot может захватить промежуточное состояние. Удаление или изменение базы напрямую может нарушить демонстрационные данные.")
    r.h("13.2 Типовые ошибки", 2)
    r.table(["Сообщение / код", "Причина", "Рекомендуемое действие"], [
        ("Неверная дата или период", "Неверный формат, несуществующая дата, начало в прошлом или конец раньше начала", "Исправить даты в форме; при ошибке они остаются в полях"),
        ("409: сотрудник с такой почтой уже есть", "Адрес уже занят без учёта регистра", "Указать другой адрес"),
        ("400: доступно N дней", "Запрошенная часть превышает остаток календарного года", "Уменьшить период или выбрать другой год"),
        ("409: активная заявка", "У сотрудника уже есть pending/approved интервал с пересечением", "Проверить собственный список и изменить даты"),
        ("409: согласующий не назначен", "В employees.manager_id отсутствует действующий руководитель", "Исправить демонстрационные данные через SQLite"),
        ("404: заявка не найдена в команде", "Неверный номер или заявка относится к другой команде", "Проверить профиль и id"),
        ("Окно браузера не появилось", "Автоматическое открытие браузера не сработало", "Открыть локальный адрес, показанный в консоли")])
    r.h("13.3 Сохранность данных", 2)
    r.p("Схема использует транзакции и внешние ключи, однако резервное копирование, шифрование базы и автоматическая ротация журналов в прототипе не реализованы. Для учебного показа храните отдельную чистую копию vacation_plan.db. При миграции версия user_version помогает определить текущую структуру; старый файл при удалении vacation_balance копируется с суффиксом .pre-update.db.")

    r.page(); r.h("Заключение")
    r.p("В ходе курсового проекта спроектирована и реализована база данных VacationPlan для локального учёта заявок на ежегодный отпуск. Выделены подразделения, сотрудники, заявки и аудит статусов. Описаны роли, входные формы, семь выходных документов, ограничения целостности, словарь каждого столбца и пять индексов предметной оптимизации вместе с двумя индексами уникальности.")
    r.p("SQLite схема поддерживает первичные и внешние ключи [3], уникальность, проверки роли, положительного лимита, периода дат и сохранённого статуса. FastAPI приложение обрабатывает заявку, проверяет годовой остаток и пересечения, меняет состояние, фиксирует аудит и строит отчёт. Контекст соединения обеспечивает commit и rollback. В записке приведены архитектура, интерфейсные сценарии, алгоритмы и план проверки.")
    r.p("Хранимые отношения соответствуют НФБК для заданных функциональных зависимостей. SQLite вычисляет days из дат и не хранит длительность отдельно. Для добавления сотрудника приложение использует существующие связи employees с отделом и руководителем; новая таблица не нужна. Рабочая сборка использует SQLite, а PostgreSQL-файлы относятся к отдельному учебному варианту.")
    r.p("Текущий прототип подходит для учебной демонстрации на небольшом наборе данных. Следующие шаги развития: добавить аутентификацию и проверку ролей, экран администрирования справочников, экспорт документов, производственный журнал аудита, автоматизированный браузерный прогон в CI, календарь рабочих и праздничных дней, миграции версий схемы и резервное копирование. Для многопользовательского развёртывания следует рассмотреть серверную СУБД и сформулировать требования к размещению и безопасности.")

    r.page(); r.h("Список используемой литературы")
    refs = [
        "SQLite. Generated Columns. URL: https://www.sqlite.org/gencol.html (дата обращения: 14.12.2026).",
        "SQLite. EXPLAIN QUERY PLAN. URL: https://www.sqlite.org/eqp.html (дата обращения: 14.12.2026).",
        "SQLite. Foreign Key Support. URL: https://www.sqlite.org/foreignkeys.html (дата обращения: 14.12.2026).",
        "VacationPlan. Исходный код и материалы проекта: app.py, database.py, sqlite_schema.sql, sqlite_reports.sql, test_business_rules.py. Учебный проект, 2026.",
    ]
    r.numbered(refs)

    r.page(); r.h("Приложение А. Состав поставки и схема SQL")
    r.p("В исходном каталоге проекта находятся следующие ключевые файлы и их назначение:")
    r.table(["Файл", "Назначение"], [
        ("app.py", "Маршруты FastAPI, валидация, прикладные сценарии и запуск браузерной службы"),
        ("database.py", "SQLite соединения, транзакции, инициализация, расчёт остатка и пересечений"),
        ("sqlite_schema.sql", "Создание таблиц и индексов локального приложения"),
        ("sqlite_reports.sql", "Семь отчётных примеров и два технических запроса для SQLite"),
        ("dist/VacationPlan.exe", "Переносимый однофайловый запуск на Windows x64"),
        ("schema_postgresql.sql", "Отдельный экспериментальный вариант DDL PostgreSQL"),
        ("reports_postgresql.sql", "Архивные примеры отчётных запросов PostgreSQL"),
        ("templates/", "HTML шаблоны локального браузерного интерфейса"),
        ("build_exe.bat", "Сборка Windows exe средствами PyInstaller"),
        ("vacation_plan.db", "Локальное демонстрационное хранилище SQLite")])
    r.h("А.1 Полный листинг sqlite_schema.sql", 2)
    r.code((ROOT / "sqlite_schema.sql").read_text(encoding="utf-8"))
    r.h("А.2 Контекст транзакции", 2)
    data_source = (ROOT / "database.py").read_text(encoding="utf-8")
    db_function = next(node for node in ast.parse(data_source).body
                       if isinstance(node, ast.FunctionDef) and node.name == "db")
    r.code("\n".join(data_source.splitlines()[db_function.lineno - 2:db_function.end_lineno]))
    r.h("А.3 Примеры диагностических запросов", 2)
    r.code("""SELECT e.id, e.full_name, d.name AS department,
       e.annual_limit, e.is_active
FROM employees AS e
JOIN departments AS d ON d.id = e.department_id
ORDER BY d.name, e.full_name;

SELECT r.id, e.full_name, r.start_date, r.end_date,
       r.days, r.status, r.submitted_at
FROM vacation_requests AS r
JOIN employees AS e ON e.id = r.employee_id
WHERE e.id = ?
ORDER BY r.submitted_at DESC, r.id DESC;

SELECT a.id, a.request_id, a.old_status, a.new_status,
       a.changed_by, a.changed_at, a.note
FROM vacation_audit AS a
WHERE a.request_id = ?
ORDER BY a.id;""")
    r.p("Знак ? обозначает параметр sqlite3. Выполняйте диагностические запросы в SQLite-клиенте на копии базы. Сборка не выполняет SQL-файлы PostgreSQL.")

    r.page(); r.h("Приложение Б. Иллюстрации и демонстрационные данные")
    r.p("Снимки в разделах Б.2 и Б.3 показывают строки демонстрационной SQLite-базы. Это представления для проверки данных, а не отдельные экраны администрирования. Для прослеживания связи найдите employee_id заявки в справочнике сотрудников, а затем её id в request_id журнала.")
    r.h("Б.1 Демонстрационные роли", 2)
    r.table(["ID", "ФИО", "Роль", "Подразделение", "Связь"], [
        ("1", "Иван Петров", "manager", "Разработка", "Руководитель Анны и Олега"),
        ("2", "Анна Смирнова", "employee", "Разработка", "Подчинённая Ивана"),
        ("3", "Олег Соколов", "employee", "Разработка", "Подчинённый Ивана"),
        ("4", "Мария Волкова", "manager", "Продажи", "Руководитель Елены"),
        ("5", "Елена Кузнецова", "employee", "Продажи", "Подчинённая Марии"),
        ("6", "Наталья Орлова", "admin", "HR", "Администратор")])
    r.p("Даты будущих заявок для нового прогона выбирают относительно дня защиты. На снимках остаются данные конкретного прогона, поэтому в повторном показе номера и периоды могут отличаться.")
    r.h("Б.2 Справочные таблицы", 2)
    r.image("departments")
    r.image("employees")
    r.p("Коды department_id связывают сотрудников со справочником подразделений. У Анны и Олега одинаковый manager_id: обе заявки появятся у Ивана. Подразделение и команда связаны через разные поля; совпадение кода отдела само по себе не делает сотрудника подчинённым выбранного руководителя.")
    r.h("Б.3 Заявки и журнал событий", 2)
    r.image("vacation_requests")
    r.image("vacation_audit")
    r.p("Реестр показывает последнее состояние заявки. Журнал хранит отдельную строку для каждого действия: первая строка имеет пустой прежний статус, последующие сохраняют переход. Если несколько событий имеют одну отметку времени, порядок определяет id.")
    r.h("Б.4 Добавление сотрудника", 2)
    r.image("team")
    r.p("Отдел и руководитель берутся из выбранного профиля. После добавления сотрудника можно выбрать в режиме «Сотрудник» и найти в отчёте команды.")

    r.page(); r.h("Приложение В. Запросы к SQLite")
    r.p("Листинг из sqlite_reports.sql. Привяжите параметры запроса в SQLite-клиенте к выбранным идентификаторам и датам. Например, :employee = 2 выбирает Анну, :manager = 1 — команду Ивана. :today задаёт дату расчёта, а начало и конец отчётного окна включаются в период. Запросы чтения не меняют данные. Команды DELETE в конце оставлены как комментарий для отдельной временной базы; в кабинете их нет.")
    sql = (ROOT / "sqlite_reports.sql").read_text(encoding="utf-8")
    first, second = sql.split("-- 5. Decision timeline:", maxsplit=1)
    r.code(first)
    r.h("В.1 Аудит и статистика", 2)
    audit, monthly = second.split("-- 7. Used days for one month", maxsplit=1)
    r.code("-- 5. Decision timeline:" + audit)
    r.page()
    r.code("-- 7. Used days for one month" + monthly)


def main():
    parser = argparse.ArgumentParser(description="Создать пояснительную записку VacationPlan (DOCX)")
    parser.add_argument("--allow-missing-screenshots", action="store_true", help="оставить подписанные места для отсутствующих скриншотов")
    args = parser.parse_args()
    missing = screenshot_presence()
    if missing and not args.allow_missing_screenshots:
        print("Не найдены обязательные скриншоты:", file=sys.stderr)
        for path in missing:
            print(f"  {path}", file=sys.stderr)
        print("Сначала добавьте изображения в docs/screenshots или запустите с --allow-missing-screenshots.", file=sys.stderr)
        return 2
    r = Report()
    build(r)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    r.doc.save(OUT)
    print(f"Создан документ: {OUT}")
    print(f"Размер: {OUT.stat().st_size:,} байт")
    if missing:
        print(f"В документ добавлены места для отсутствующих иллюстраций: {len(missing)}")
    print("Откройте документ в Word и обновите оглавление целиком.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
