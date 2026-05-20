from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt


ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "Отчет_РГР_вариант_11.docx"


def set_run_font(run, name="Times New Roman", size=14, bold=False, italic=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run._element.rPr.rFonts.set(qn("w:cs"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic


def set_paragraph_format(paragraph, first_line=True):
    fmt = paragraph.paragraph_format
    fmt.line_spacing = 1.5
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    if first_line:
        fmt.first_line_indent = Cm(1.25)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def add_text_paragraph(doc: Document, text: str):
    paragraph = doc.add_paragraph()
    run = paragraph.add_run(text)
    set_run_font(run)
    set_paragraph_format(paragraph, first_line=True)
    return paragraph


def add_heading(doc: Document, text: str, level: int = 1):
    paragraph = doc.add_paragraph()
    paragraph.style = doc.styles[f"Heading {level}"]
    paragraph.alignment = (
        WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    )
    run = paragraph.add_run(text)
    set_run_font(run, size=16 if level == 1 else 14, bold=True)
    fmt = paragraph.paragraph_format
    fmt.first_line_indent = Cm(0)
    fmt.line_spacing = 1.5
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    return paragraph


def add_bullet(doc: Document, text: str):
    paragraph = doc.add_paragraph(style="List Bullet")
    run = paragraph.add_run(text)
    set_run_font(run)
    fmt = paragraph.paragraph_format
    fmt.line_spacing = 1.5
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    return paragraph


def add_number(doc: Document, text: str):
    paragraph = doc.add_paragraph(style="List Number")
    run = paragraph.add_run(text)
    set_run_font(run)
    fmt = paragraph.paragraph_format
    fmt.line_spacing = 1.5
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    return paragraph


def add_table(doc: Document, rows: list[list[str]]):
    table = doc.add_table(rows=1, cols=len(rows[0]))
    table.style = "Table Grid"
    table.autofit = True
    hdr = table.rows[0].cells
    for idx, value in enumerate(rows[0]):
        p = hdr[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(value)
        set_run_font(run, bold=True)
        p.paragraph_format.line_spacing = 1.5
    for row in rows[1:]:
        cells = table.add_row().cells
        for idx, value in enumerate(row):
            p = cells[idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(value)
            set_run_font(run)
            p.paragraph_format.line_spacing = 1.5
    return table


def add_page_number(paragraph):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_separate = OxmlElement("w:fldChar")
    fld_separate.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_separate, fld_end])


def add_toc(paragraph):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    fld_separate = OxmlElement("w:fldChar")
    fld_separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "Обновите поле содержания в Word или LibreOffice."
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_separate, text, fld_end])


def configure_page(doc: Document):
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    section.different_first_page_header_footer = True

    footer = section.footer
    footer_p = footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_page_number(footer_p)

    first_footer = section.first_page_footer
    if first_footer.paragraphs:
        first_footer.paragraphs[0].text = ""

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
    normal.font.size = Pt(14)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    for level in [1, 2]:
        style = doc.styles[f"Heading {level}"]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
        style.font.bold = True
        style.font.size = Pt(16 if level == 1 else 14)
        style.paragraph_format.line_spacing = 1.5
        style.paragraph_format.space_before = Pt(0)
        style.paragraph_format.space_after = Pt(0)
        style.paragraph_format.first_line_indent = Cm(0)


def add_title_page(doc: Document):
    lines_top = [
        "Министерство науки и высшего образования Российской Федерации",
        "ФГБОУ ВО «Новосибирский государственный университет экономики и управления»",
        "Кафедра экономической информатики",
    ]
    for item in lines_top:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(item)
        set_run_font(run)
        p.paragraph_format.line_spacing = 1.5

    for _ in range(3):
        doc.add_paragraph()

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(
        "РАСЧЕТНО-ГРАФИЧЕСКАЯ РАБОТА\n"
        "по дисциплине «Разработка программных приложений»\n"
        "на тему: «Разработка WEB-приложения для учета финансов»"
    )
    set_run_font(run, size=16, bold=True)
    title.paragraph_format.line_spacing = 1.5

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("Вариант 11")
    set_run_font(run, size=14, bold=True)
    subtitle.paragraph_format.line_spacing = 1.5

    for _ in range(3):
        doc.add_paragraph()

    right_block = [
        "Выполнил: студент группы ________",
        "______________________________",
        "(Ф.И.О.)",
        "",
        "Проверил: _____________________",
        "",
    ]
    for item in right_block:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = p.add_run(item)
        set_run_font(run)
        p.paragraph_format.line_spacing = 1.5

    for _ in range(1):
        doc.add_paragraph()

    city = doc.add_paragraph()
    city.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = city.add_run("Новосибирск\n2026")
    set_run_font(run)
    city.paragraph_format.line_spacing = 1.5


def add_code_block(doc: Document, title: str, code: str):
    add_heading(doc, title, level=2)
    for line in code.splitlines():
        p = doc.add_paragraph()
        run = p.add_run(line if line else " ")
        set_run_font(run, name="Courier New", size=10)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.first_line_indent = Cm(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT


def main():
    doc = Document()
    configure_page(doc)
    add_title_page(doc)

    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1)
    toc_p = doc.add_paragraph()
    toc_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    toc_p.paragraph_format.first_line_indent = Cm(0)
    toc_p.paragraph_format.line_spacing = 1.5
    add_toc(toc_p)
    manual_contents = [
        "Введение ........................................................................ 3",
        "Глава 1. Используемые технологии и средства разработки .......... 4",
        "1.1 Flask как основа серверной части ..................................... 4",
        "1.2 PostgreSQL и организация хранения данных ........................ 5",
        "1.3 SQLAlchemy как уровень объектно-реляционного отображения .. 5",
        "1.4 Jinja2 и построение пользовательского интерфейса .............. 6",
        "1.5 Дополнительные средства .............................................. 6",
        "Глава 2. Разработка WEB-приложения для учета финансов ......... 7",
        "2.1 Постановка задачи и структура проекта .............................. 7",
        "2.2 Проектирование базы данных .......................................... 8",
        "2.3 Реализация общей части задания ..................................... 8",
        "2.4 Реализация индивидуального варианта 11 .......................... 9",
        "2.5 Внешний сервис курсов валют ....................................... 10",
        "2.6 Проверка и тестирование работы приложения .................... 10",
        "Заключение .................................................................... 11",
        "Список использованных источников ..................................... 12",
        "Приложение А. Исходный код основного приложения ............... 13",
        "Приложение Б. Исходный код внешнего сервиса курсов ........... 19",
    ]
    for item in manual_contents:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.5
        run = p.add_run(item)
        set_run_font(run)

    doc.add_page_break()

    add_heading(doc, "ВВЕДЕНИЕ", level=1)
    intro_paragraphs = [
        "В условиях активной цифровизации финансовой деятельности особую актуальность приобретают программные средства, обеспечивающие учет доходов и расходов пользователя в удобной и наглядной форме. Приложения данного класса позволяют не только фиксировать операции, но и получать сводную информацию, анализировать личные траты и контролировать историю финансовых действий.",
        "Целью данной расчетно-графической работы является разработка WEB-приложения для учета финансов в соответствии с требованиями задания по дисциплине «Разработка программных приложений». В качестве технологической основы используется язык Python, микрофреймворк Flask, шаблонизатор Jinja2 и система управления базами данных PostgreSQL.",
        "В рамках общей части задания необходимо было реализовать регистрацию пользователей, добавление финансовых операций, просмотр списка операций и использование внешнего сервиса для получения курса валют. Индивидуальная часть варианта 11 предполагает реализацию личного кабинета пользователя, в котором должны отображаться логин, дата регистрации и количество добавленных операций.",
        "Практическая значимость работы состоит в создании завершенного программного решения, которое можно развернуть локально и проверить как через браузерный интерфейс, так и через HTTP-запросы к API. Дополнительно разработан отдельный Flask-сервис, предоставляющий статические курсы валют для конвертации операций при просмотре списка записей.",
    ]
    for text in intro_paragraphs:
        add_text_paragraph(doc, text)

    add_heading(doc, "ГЛАВА 1. ИСПОЛЬЗУЕМЫЕ ТЕХНОЛОГИИ И СРЕДСТВА РАЗРАБОТКИ", level=1)

    add_heading(doc, "1.1 Flask как основа серверной части", level=2)
    for text in [
        "Flask представляет собой легковесный веб-фреймворк для языка Python, предназначенный для построения серверных приложений и REST-подобных интерфейсов. Его ключевыми преимуществами являются простота архитектуры, прозрачная маршрутизация запросов и возможность постепенно расширять функциональность проекта без избыточной сложности.",
        "В разработанном решении Flask используется для описания HTTP-маршрутов, обработки пользовательских запросов, формирования HTML-страниц на основе шаблонов Jinja2, а также для возврата JSON-ответов. Такой подход позволяет объединить в одном приложении веб-интерфейс и API, что делает систему удобной для демонстрации и тестирования.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "1.2 PostgreSQL и организация хранения данных", level=2)
    for text in [
        "В качестве системы управления базами данных выбрана PostgreSQL. Данная СУБД широко применяется в серверной разработке благодаря надежности, поддержке транзакций, развитому языку SQL и хорошей совместимости с современными ORM-инструментами.",
        "В проекте PostgreSQL используется для хранения сведений о пользователях и их финансовых операциях. Для таблицы users предусмотрены поля идентификатора, логина, хэша пароля и даты регистрации. Таблица operations содержит идентификатор операции, дату, сумму, тип операции и ссылку на пользователя. Наличие внешнего ключа обеспечивает связь между сущностями и упрощает получение операций конкретного пользователя.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "1.3 SQLAlchemy как уровень объектно-реляционного отображения", level=2)
    for text in [
        "Для взаимодействия Flask-приложения с реляционной базой данных использована библиотека Flask-SQLAlchemy. Она позволяет описывать таблицы в виде Python-классов, выполнять выборки, создавать связи между моделями и управлять транзакциями через единый программный интерфейс.",
        "Использование ORM в данной работе позволило сделать код более читаемым, уменьшить объем ручного SQL и быстрее реализовать бизнес-логику приложения. Кроме того, SQLAlchemy обеспечивает удобную агрегацию данных, что оказалось полезным при расчете количества операций пользователя в личном кабинете.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "1.4 Jinja2 и построение пользовательского интерфейса", level=2)
    for text in [
        "Согласно условию задания, фронтенд должен быть реализован с помощью Jinja-шаблонов. Jinja2 позволяет формировать HTML-документы на стороне сервера, передавая в шаблон данные из Python-кода. Такой механизм удобно использовать в учебных проектах, где важно продемонстрировать связку backend-логики и визуального интерфейса.",
        "В приложении реализованы отдельные шаблоны для главной страницы, регистрации, авторизации, добавления операции, просмотра операций и личного кабинета. Общий шаблон base.html обеспечивает единый стиль навигации и отображение системных сообщений об успешном выполнении действий или о возникших ошибках.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "1.5 Дополнительные средства", level=2)
    for text in [
        "Для безопасного хранения паролей применяется модуль Werkzeug Security, позволяющий формировать хэш пароля и затем проверять введенное значение при авторизации. Для получения данных от внешнего сервиса курсов валют использованы средства стандартной библиотеки Python, что позволило избежать лишних внешних зависимостей.",
        "Для тестовой проверки работоспособности приложения подготовлены модульные тесты на базе unittest. Они демонстрируют корректность регистрации пользователя и формирования данных личного кабинета. Также в README-файле приведена последовательность ручной проверки через браузер и через утилиту curl.",
    ]:
        add_text_paragraph(doc, text)

    add_table(
        doc,
        [
            ["Технология", "Назначение в проекте"],
            ["Python", "Основной язык разработки серверной логики"],
            ["Flask", "Реализация веб-приложения и маршрутов"],
            ["Jinja2", "Формирование HTML-страниц на стороне сервера"],
            ["PostgreSQL", "Хранение пользователей и операций"],
            ["Flask-SQLAlchemy", "Работа с базой данных через ORM"],
            ["Werkzeug Security", "Хэширование и проверка паролей"],
        ],
    )

    add_heading(doc, "ГЛАВА 2. РАЗРАБОТКА WEB-ПРИЛОЖЕНИЯ ДЛЯ УЧЕТА ФИНАНСОВ", level=1)

    add_heading(doc, "2.1 Постановка задачи и структура проекта", level=2)
    for text in [
        "На первом этапе была проанализирована методичка и выделены обязательные элементы общей части и индивидуального варианта. В результате в структуру проекта были включены основной сервер приложения app.py, внешний сервис курсов rate_service.py, набор Jinja-шаблонов, файл зависимостей requirements.txt, инструкция запуска README.md и тесты в директории tests.",
        "Основное приложение реализует как HTML-интерфейс для пользователя, так и JSON-совместимые ответы для сценариев API-проверки. Это решение позволяет использовать браузер для демонстрации интерфейса и при необходимости выполнять запросы через curl или Postman, что удобно для подтверждения корректности работы маршрутов.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "2.2 Проектирование базы данных", level=2)
    for text in [
        "База данных включает две основные таблицы. Таблица users хранит сведения о зарегистрированных пользователях. В нее добавлено поле date, соответствующее требованиям варианта 11. Таблица operations предназначена для хранения финансовых операций и связана с таблицей users отношением «один ко многим».",
        "При проектировании была выбрана следующая логика: идентификатор пользователя хранится в сессии после успешного входа, а каждая операция привязывается к владельцу через внешний ключ user_id. В результате обеспечивается разграничение данных разных пользователей и появляется возможность выполнять выборки по владельцу операций.",
    ]:
        add_text_paragraph(doc, text)

    add_table(
        doc,
        [
            ["Таблица", "Поля", "Назначение"],
            ["users", "id, name, password_hash, date", "Хранение учетных данных пользователя и даты регистрации"],
            ["operations", "id, date, sum, user_id, type_operation", "Хранение доходных и расходных операций"],
        ],
    )

    add_heading(doc, "2.3 Реализация общей части задания", level=2)
    add_number(doc, "Регистрация пользователя реализована по маршруту GET/POST /reg. При поступлении данных выполняется проверка заполненности логина и пароля, затем проверяется отсутствие пользователя с таким же логином, после чего в базу сохраняются логин, хэш пароля и дата регистрации.")
    add_number(doc, "Авторизация реализована по маршруту GET/POST /login. После успешной проверки логина и пароля идентификатор пользователя сохраняется в сессии Flask, что дает возможность защищать остальные маршруты декоратором login_required.")
    add_number(doc, "Добавление операций реализовано по маршруту GET/POST /add_operation. Пользователь вводит тип операции, сумму и дату. Сервер проверяет, что операция добавляется от имени текущего авторизованного пользователя, и сохраняет запись в таблицу operations.")
    add_number(doc, "Просмотр операций реализован по маршруту GET /operations. Дополнительно поддерживается query-параметр currency, позволяющий выводить суммы в рублях, долларах США или евро. Для валют USD и EUR основной сервер обращается к внешнему сервису курсов.")

    add_heading(doc, "2.4 Реализация индивидуального варианта 11", level=2)
    for text in [
        "Основное отличие варианта 11 состоит в необходимости реализации личного кабинета и хранения даты регистрации пользователя. Для этого в модель User было добавлено поле registered_date, которое физически сохраняется в колонку date таблицы users. Значение даты проставляется автоматически в момент успешной регистрации пользователя.",
        "Маршрут POST /reg был доработан так, чтобы вместе с логином и хэшем пароля сохранялась текущая дата. После завершения операции пользователю отображается сообщение об успешной регистрации. При работе через JSON API сервер возвращает структуру с идентификатором пользователя, логином и датой регистрации.",
        "Для отображения личного кабинета реализован маршрут GET /lk. При обращении к нему выполняется проверка авторизации пользователя, затем сервер извлекает сведения о пользователе и отдельно рассчитывает количество связанных с ним операций через агрегатную SQL-функцию count. Далее полученные данные передаются в Jinja-шаблон lk.html.",
        "На странице личного кабинета отображаются три обязательных элемента: логин пользователя, дата регистрации и количество добавленных финансовых операций. Таким образом, требования варианта 11 выполнены в полном объеме и интегрированы в общую структуру приложения без нарушения логики остальных компонентов.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "2.5 Внешний сервис курсов валют", level=2)
    for text in [
        "Согласно методическим указаниям, дополнительно реализован отдельный Flask-сервер, обрабатывающий GET-запросы по маршруту /rate с параметром currency. Сервис принимает только два допустимых значения: USD и EUR. Для указанных валют возвращается JSON-объект с полем rate и заранее заданным статическим курсом.",
        "Если в запросе указано неизвестное значение валюты, сервис возвращает статус 400 и сообщение UNKNOWN CURRENCY. При возникновении неожиданной ошибки должен возвращаться статус 500 и сообщение UNEXPECTED ERROR. Такой сервис используется основным приложением для конвертации финансовых операций при выводе на страницу /operations.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "2.6 Проверка и тестирование работы приложения", level=2)
    for text in [
        "Проверка приложения может выполняться двумя способами. Первый способ предполагает использование браузера: пользователь проходит регистрацию, выполняет вход, добавляет несколько операций, открывает страницу списка операций и проверяет корректность отображения личного кабинета. Такой вариант удобен для визуальной демонстрации интерфейса.",
        "Второй способ основан на тестировании HTTP-запросов через утилиту curl. В README-файле проекта приведены готовые команды для регистрации, авторизации, добавления операции, просмотра операций и получения данных личного кабинета. Наличие JSON-ответов делает приложение пригодным для автоматизированной проверки и интеграционного тестирования.",
        "Дополнительно в проект включены простые модульные тесты. Первый тест подтверждает, что при регистрации сервер сохраняет дату в структуре пользователя. Второй тест проверяет маршрут личного кабинета и корректность подсчета количества операций. Синтаксис исходных файлов также был проверен компиляцией интерпретатором Python.",
    ]:
        add_text_paragraph(doc, text)

    add_table(
        doc,
        [
            ["Маршрут", "Метод", "Назначение"],
            ["/reg", "GET, POST", "Регистрация нового пользователя"],
            ["/login", "GET, POST", "Авторизация пользователя"],
            ["/logout", "POST", "Выход из системы"],
            ["/add_operation", "GET, POST", "Добавление финансовой операции"],
            ["/operations", "GET", "Просмотр операций и конвертация валюты"],
            ["/lk", "GET", "Отображение личного кабинета"],
            ["/rate", "GET", "Получение курса USD или EUR"],
        ],
    )

    add_heading(doc, "ЗАКЛЮЧЕНИЕ", level=1)
    for text in [
        "В результате выполнения расчетно-графической работы было разработано WEB-приложение для учета финансов, соответствующее требованиям общей части задания и индивидуального варианта 11. Реализованы регистрация и авторизация пользователей, добавление и просмотр операций, конвертация сумм через внешний сервис курсов валют и личный кабинет пользователя.",
        "Выполненная работа показала практическую применимость связки Flask, Jinja2 и PostgreSQL для построения серверных приложений с веб-интерфейсом. Использование ORM упростило взаимодействие с базой данных, а отдельный сервис курсов продемонстрировал возможность организации межсервисного взаимодействия даже в рамках учебного проекта.",
        "Разработанное решение можно развивать дальше: добавить редактирование операций, расширенную фильтрацию, категории, визуализацию расходов и полноценное покрытие тестами. Тем не менее уже в текущем виде проект представляет собой законченное приложение, готовое к демонстрации и защите.",
    ]:
        add_text_paragraph(doc, text)

    add_heading(doc, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1)
    sources = [
        "Flask Documentation [Электронный ресурс]. URL: https://flask.palletsprojects.com/ (дата обращения: 20.05.2026).",
        "PostgreSQL Documentation [Электронный ресурс]. URL: https://www.postgresql.org/docs/ (дата обращения: 20.05.2026).",
        "SQLAlchemy Documentation [Электронный ресурс]. URL: https://docs.sqlalchemy.org/ (дата обращения: 20.05.2026).",
        "Jinja Documentation [Электронный ресурс]. URL: https://jinja.palletsprojects.com/ (дата обращения: 20.05.2026).",
    ]
    for src in sources:
        add_number(doc, src)

    doc.add_page_break()
    add_heading(doc, "ПРИЛОЖЕНИЕ А. ИСХОДНЫЙ КОД ОСНОВНОГО ПРИЛОЖЕНИЯ", level=1)
    app_code = (ROOT / "app.py").read_text(encoding="utf-8")
    add_code_block(doc, "Листинг A.1 - app.py", app_code)

    doc.add_page_break()
    add_heading(doc, "ПРИЛОЖЕНИЕ Б. ИСХОДНЫЙ КОД ВНЕШНЕГО СЕРВИСА КУРСОВ", level=1)
    rate_code = (ROOT / "rate_service.py").read_text(encoding="utf-8")
    add_code_block(doc, "Листинг Б.1 - rate_service.py", rate_code)

    doc.save(OUTPUT)


if __name__ == "__main__":
    main()
