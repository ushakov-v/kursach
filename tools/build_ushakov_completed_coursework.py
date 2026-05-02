from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt
from PIL import Image, ImageDraw, ImageFont

from build_ushakov_expanded_report import (
    ASSET_DIR,
    ATTACK_VARIANTS,
    DETECTION_PROBABILITIES,
    EXPERIMENT_PRESETS,
    OUT_DIR,
    TIME_RANGE,
    Dataset,
    add_cover,
    add_figure,
    add_heading,
    add_note,
    add_paragraph,
    add_table,
    attack_name,
    attack_type_label,
    collab_test,
    draw_bar_chart,
    draw_heatmap,
    draw_line_chart,
    draw_surface_chart,
    ensure_dirs,
    experiment_name,
    experiment_rows,
    experiment_summary,
    fetch_data,
    fmt,
    generate_assets,
    level,
    pct,
    probability_at,
    setup_document,
    single_test,
    variant_number_for,
)


DOCX_PATH = OUT_DIR / "Курсовая_Ушаков_доработанная_по_примеру_Курсач_2_вариант_14.docx"
COMPLETED_ASSET_DIR = OUT_DIR / "completed_coursework_assets"
VISUAL_ASSET_DIR = OUT_DIR / "visual_prose_assets"


def safe_float(value: Any) -> float:
    return float(value or 0)


def add_toc(doc: Document) -> None:
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.first_line_indent = Cm(0)
    run = title.add_run("СОДЕРЖАНИЕ")
    run.bold = True
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(16)

    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run()

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "Оглавление будет обновлено при открытии документа."
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    run._r.append(placeholder)
    run._r.append(end)
    doc.add_page_break()


def add_equation(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(text)
    run.italic = True
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(13)


def add_bold_paragraph(doc: Document, title: str, text: str) -> None:
    p = doc.add_paragraph()
    run = p.add_run(title)
    run.bold = True
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)
    run2 = p.add_run(text)
    run2.font.name = "Times New Roman"
    run2._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run2.font.size = Pt(14)


def add_code_block(doc: Document, lines: list[str]) -> None:
    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(line)
        run.font.name = "Courier New"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")
        run.font.size = Pt(9)


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    fonts_dir = Path("C:/Windows/Fonts")
    font_path = fonts_dir / ("arialbd.ttf" if bold else "arial.ttf")
    if font_path.exists():
        return ImageFont.truetype(str(font_path), size)
    return ImageFont.load_default()


def draw_box(draw: ImageDraw.ImageDraw, xy: tuple[int, int, int, int], title: str, lines: list[str]) -> None:
    draw.rounded_rectangle(xy, radius=10, fill="#f8fafc", outline="#1e3a8a", width=2)
    x1, y1, x2, _ = xy
    title_font = load_font(20, True)
    text_font = load_font(16)
    draw.text((x1 + 16, y1 + 14), title, fill="#0f172a", font=title_font)
    y = y1 + 48
    for line in lines:
        draw.text((x1 + 16, y), line, fill="#334155", font=text_font)
        y += 24


def draw_arrow(draw: ImageDraw.ImageDraw, start: tuple[int, int], end: tuple[int, int]) -> None:
    draw.line((start, end), fill="#475569", width=3)
    ex, ey = end
    sx, sy = start
    if ex > sx:
        points = [(ex, ey), (ex - 12, ey - 7), (ex - 12, ey + 7)]
    elif ex < sx:
        points = [(ex, ey), (ex + 12, ey - 7), (ex + 12, ey + 7)]
    elif ey > sy:
        points = [(ex, ey), (ex - 7, ey - 12), (ex + 7, ey - 12)]
    else:
        points = [(ex, ey), (ex - 7, ey + 12), (ex + 7, ey + 12)]
    draw.polygon(points, fill="#475569")


def build_extra_assets(data: dict[str, Any]) -> dict[str, Path]:
    COMPLETED_ASSET_DIR.mkdir(parents=True, exist_ok=True)
    paths: dict[str, Path] = {}

    er_path = COMPLETED_ASSET_DIR / "er_diagram.png"
    img = Image.new("RGB", (1100, 650), "white")
    draw = ImageDraw.Draw(img)
    title_font = load_font(26, True)
    draw.text((330, 24), "ER-диаграмма базы данных SQLite", fill="#0f172a", font=title_font)
    draw_box(draw, (55, 105, 315, 250), "attacks", ["id", "attack_type", "a, b", "created_at, updated_at"])
    draw_box(draw, (420, 105, 730, 280), "experiments", ["id", "attacks_id", "p_single, p_ai", "n, k", "created_at, updated_at"])
    draw_box(draw, (810, 105, 1065, 300), "experiment_results", ["id", "experiment_id", "t", "p_attack", "p_single, p_collab", "p_single_counter"])
    draw_box(draw, (420, 390, 730, 545), "adjacency_matrices", ["id", "experiment_id", "data(JSON)", "created_at, updated_at"])
    draw_box(draw, (810, 390, 1065, 545), "matrix_edges", ["id", "adjacency_matrix_id", "x, y, weight"])
    draw_arrow(draw, (315, 180), (420, 180))
    draw_arrow(draw, (730, 190), (810, 190))
    draw_arrow(draw, (575, 280), (575, 390))
    draw_arrow(draw, (730, 468), (810, 468))
    img.save(er_path)
    paths["er"] = er_path

    mvc_path = COMPLETED_ASSET_DIR / "mvc_diagram.png"
    img = Image.new("RGB", (1100, 620), "white")
    draw = ImageDraw.Draw(img)
    draw.text((250, 28), "Архитектура Flask-приложения по схеме MVC", fill="#0f172a", font=title_font)
    draw_box(draw, (70, 135, 360, 290), "View", ["Jinja2-шаблоны", "CSS и JavaScript", "2D/3D-графики", "тепловые карты"])
    draw_box(draw, (405, 135, 700, 290), "Controller", ["маршруты Flask", "/attacks", "/experiments", "валидация форм"])
    draw_box(draw, (745, 135, 1035, 290), "Model/Service", ["SQLite", "расчет pA(t)", "Single/Collab", "жадное покрытие"])
    draw_box(draw, (405, 395, 700, 520), "Пользователь", ["создание атак", "запуск экспериментов", "анализ результатов"])
    draw_arrow(draw, (405, 210), (360, 210))
    draw_arrow(draw, (700, 210), (745, 210))
    draw_arrow(draw, (552, 395), (552, 290))
    draw_arrow(draw, (360, 235), (405, 235))
    draw_arrow(draw, (745, 235), (700, 235))
    img.save(mvc_path)
    paths["mvc"] = mvc_path

    attacks = sorted(data["attacks"], key=lambda item: (variant_number_for(item) or 99, item["attack_type"]))
    weighted_rows = []
    for attack in attacks:
        weighted_rows.append([safe_float(attack["a"]), safe_float(attack["b"])])
    paths["parameter_surface"] = COMPLETED_ASSET_DIR / "parameter_surface.png"
    draw_surface_chart(
        paths["parameter_surface"],
        "3D-сравнение параметров a и b для выбранных атак",
        weighted_rows,
        ["a", "b"],
        [f"{attack_type_label(a['attack_type'])} V{variant_number_for(a)}" for a in attacks],
        "x",
        "v",
        "P",
    )

    summaries = [experiment_summary(exp, experiment_rows(data["results"], exp["id"])) for exp in data["experiments"]]
    avg_single = {}
    avg_collab = {}
    for summary in summaries:
        variant = summary["variant"]
        key = f"{attack_type_label(summary['attack_type'])} V{variant}"
        avg_single.setdefault(key, []).append(summary["avg_single_counter"])
        avg_collab.setdefault(key, []).append(summary["avg_collab_counter"])
    labels = list(avg_collab.keys())
    paths["strategy_compare"] = COMPLETED_ASSET_DIR / "strategy_compare.png"
    draw_bar_chart(
        paths["strategy_compare"],
        "Средние значения Single' и Collab' по группам атак",
        labels,
        [sum(avg_collab[label]) / len(avg_collab[label]) for label in labels],
        "P",
    )
    return paths


def attack_variant_table() -> list[list[Any]]:
    rows: list[list[Any]] = []
    for variant, params in ATTACK_VARIANTS.items():
        rows.append(
            [
                variant,
                params["linear"]["a"],
                params["linear"]["b"],
                params["exponential"]["a"],
                params["exponential"]["b"],
            ]
        )
    return rows


def database_rows() -> list[list[str]]:
    return [
        ["attacks", "Конфигурации атак", "id, attack_type, a, b, created_at, updated_at"],
        ["experiments", "Параметры экспериментов", "id, attacks_id, p_single, p_ai, n, k"],
        ["experiment_results", "Результаты по шагам времени", "t, p_attack, p_single, p_collab, p_single_counter, p_collab_counter"],
        ["adjacency_matrices", "Матрицы смежности", "experiment_id, data(JSON)"],
        ["matrix_edges", "Ребра матрицы", "adjacency_matrix_id, x, y, weight"],
    ]


def build_summary_rows(data: dict[str, Any]) -> list[list[Any]]:
    rows: list[list[Any]] = []
    for experiment in data["experiments"]:
        summary = experiment_summary(experiment, experiment_rows(data["results"], experiment["id"]))
        rows.append(
            [
                experiment_name(experiment),
                pct(summary["max_attack"]),
                pct(summary["max_fail"]),
                pct(summary["base_single"]),
                pct(summary["base_collab"]),
                pct(summary["avg_single_counter"]),
                pct(summary["avg_collab_counter"]),
            ]
        )
    return rows


def matrix_cover_rows(data: dict[str, Any]) -> list[list[Any]]:
    rows: list[list[Any]] = []
    for matrix in data["matrices"]:
        payload = json.loads(matrix["data"])
        rows.append(
            [
                experiment_name(matrix),
                "15x15",
                ", ".join(map(str, payload["cover"])),
                len(payload["cover"]),
            ]
        )
    return rows


def add_intro(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "ВВЕДЕНИЕ", 1)
    add_paragraph(
        doc,
        "В рамках курсовой работы разработана и дополнена программная система для моделирования "
        "обнаружения уязвимостей в интерфейсах информационно-измерительных и интеллектуальных сетей. "
        "Система позволяет задавать параметры атак, проводить вычислительные эксперименты, рассчитывать "
        "вероятности одиночного и коллаборационного обнаружения, а также визуализировать результаты "
        "в виде таблиц, двумерных графиков, 3D-поверхностей и тепловых карт.",
    )
    add_paragraph(
        doc,
        "Доработка выполнена на основе текущего сайта на Flask, разработанной курсовой работы Ушакова "
        "и структуры примера «Курсач (2).pdf». В отличие от исходной версии, в отчете расширены разделы "
        "по постановке задачи, базе данных, архитектуре, интерфейсу, сценариям экспериментов и результатам "
        "исследования. В документ включены данные, которые фактически присутствуют в приложении: "
        f"{len(data['attacks'])} атак, {len(data['experiments'])} эксперимента, "
        f"{len(data['results'])} строк расчетных результатов и {len(data['matrices'])} матрицы смежности.",
    )
    add_paragraph(
        doc,
        "Объектом исследования являются процессы обнаружения уязвимостей в интеллектуальных сетях. "
        "Предметом исследования являются вероятностные методы оценки влияния атак и противодействия "
        "тестированию на результат одиночной и коллаборационной проверки.",
    )
    add_paragraph(
        doc,
        "Цель работы состоит в разработке программного инструмента и проведении модельных экспериментов "
        "для оценки устойчивости обнаружения уязвимостей при различных типах атак, параметрах интенсивности "
        "и конфигурациях коллаборационного тестирования.",
    )


def add_task_statement(doc: Document) -> None:
    add_heading(doc, "1. ПОСТАНОВКА ЗАДАЧИ", 1)
    add_paragraph(
        doc,
        "Необходимо исследовать влияние параметров интенсивности и продолжительности атак на вероятность "
        "осуществления атаки, вероятность отказа тестирования и результат обнаружения уязвимостей. "
        "Для этого требуется реализовать веб-приложение, сформировать набор атак, выполнить серию "
        "экспериментов и представить результаты в табличном и графическом виде.",
    )
    add_paragraph(
        doc,
        "Порядковый номер студента в списке группы равен I=14. Согласно правилам методических указаний "
        "для исследования используются варианты 4, 7 и 11 для параметров атак, а для вероятностей "
        "однократного обнаружения применяется вариант 4. Поэтому в работе рассматриваются значения "
        "p(t)>0,5 = 0,85 и p(t)<0,5 = 0,43.",
    )
    add_table(
        doc,
        "Таблица 1.1 - Типы и параметры атак для варианта 14",
        ["№ варианта", "a лин.", "b лин.", "a эксп.", "b эксп."],
        attack_variant_table(),
        font_size=9,
    )
    add_table(
        doc,
        "Таблица 1.2 - Вероятности однократного обнаружения уязвимости",
        ["№ варианта", "p(t)>0,5", "p(t)<0,5", "Назначение"],
        [[4, DETECTION_PROBABILITIES["high"], DETECTION_PROBABILITIES["low"], "Высокий и пониженный режим точности тестирования"]],
        font_size=9,
    )
    add_paragraph(
        doc,
        "В рамках моделирования необходимо получить классификацию уровней атак, построить графики "
        "pA(t), оценить вероятность обнаружения P(p(t)) при одиночном тестировании, рассчитать "
        "P(p(t,k)) при коллаборационной стратегии, а также учесть противодействие тестированию через "
        "множитель p_i*pA(t). Дополнительно требуется сформировать матрицу смежности M(X,Y) размером "
        "15x15 и применить жадный алгоритм выбора строк, покрывающих все столбцы.",
    )


def add_theory(doc: Document) -> None:
    add_heading(doc, "2. КРАТКИЕ ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ", 1)
    add_paragraph(
        doc,
        "Информационно-измерительные и интеллектуальные сети включают большое количество взаимодействующих "
        "узлов. При атаке на такие сети нарушитель может воздействовать на отдельные интерфейсы, каналы "
        "обмена и управляющие компоненты. Для анализа вводятся события A - атака существует, R - атака "
        "обнаружена, U - осуществляется противодействие тестированию, W - противодействие обнаружено.",
    )
    add_paragraph(
        doc,
        "Вероятность обнаружения уязвимости одним устройством обозначается p(t). Если проверка проводится "
        "несколько раз, то вероятность успешного обнаружения на k-м шаге описывается выражением:",
    )
    add_equation(doc, "P(p(t)) = p(t) · (1 - p(t))^(k-1).")
    add_paragraph(
        doc,
        "Для коллаборационного тестирования, когда из n узлов выбирается k проверяющих, применяется "
        "биномиальная модель. Она учитывает число сочетаний C(n,k) и вероятность успешного результата "
        "для выбранного количества узлов:",
    )
    add_equation(doc, "P(p(t,k)) = C(n,k) · p(t)^k · (1 - p(t))^(n-k).")
    add_paragraph(
        doc,
        "Противодействие тестированию моделируется через вероятность pA(t), зависящую от типа атаки и "
        "времени. При учете вероятности появления конкретной атаки p_i вероятность отказа тестирования "
        "принимается равной p_i·pA(t), а итоговая вероятность обнаружения уменьшается множителем "
        "(1 - p_i·pA(t)).",
    )
    add_equation(doc, "P' = (1 - p_i · pA(t)) · P.")
    add_paragraph(
        doc,
        "В работе используются две модели роста вероятности атаки: линейная и экспоненциальная. "
        "Линейная модель удобна для описания равномерного нарастания угрозы, а экспоненциальная "
        "показывает ситуацию, когда атака быстро усиливается на ранних шагах.",
    )
    add_equation(doc, "pA(t) = a · t + b.")
    add_equation(doc, "pA(t) = 1 - a · exp(-b · t).")
    add_paragraph(
        doc,
        "Для интерпретации результатов применяется трехуровневая шкала: если pA(t)<0,4, уровень считается "
        "низким; если 0,4≤pA(t)<0,7 - средним; если pA(t)≥0,7 - высоким. Эта шкала используется в таблицах "
        "классификации и при анализе графиков.",
    )


def add_model_and_database(doc: Document, data: dict[str, Any], assets: dict[str, Path], extra_assets: dict[str, Path]) -> None:
    add_heading(doc, "3. РАЗРАБОТКА МОДЕЛИ ИССЛЕДОВАНИЯ, ОСНОВНЫЕ СООТНОШЕНИЯ.", 1)
    add_paragraph(
        doc,
        "Программная модель исследования реализована на Python с использованием Flask и SQLite. "
        "Модель объединяет данные об атаках, параметрах экспериментов, результатах расчетов и матрицах "
        "смежности. Все численные значения, отображаемые на сайте и в отчете, формируются из одной базы "
        "данных, поэтому графики, таблицы и выводы согласованы между собой.",
    )
    add_figure(doc, assets["attack_profiles"], "Рисунок 3.1 - Сравнение шести профилей атак варианта 14")
    add_figure(doc, assets["attack_surface"], "Рисунок 3.2 - 3D-поверхность профилей атак варианта 14")
    add_figure(doc, extra_assets["parameter_surface"], "Рисунок 3.3 - 3D-сравнение параметров a и b для выбранных атак")
    add_paragraph(
        doc,
        "На рисунках видно, что линейные атаки нарастают более равномерно, а экспоненциальные профили "
        "могут быстро переходить в область среднего и высокого уровня. Поверхностное представление нужно "
        "для одновременного сравнения нескольких атак: по оси t изменяется время, по оси v задается "
        "вариант атаки, а по вертикальной оси P_A отображается вероятность реализации атаки.",
    )
    add_heading(doc, "3.1. Структура базы данных", 2)
    add_paragraph(
        doc,
        "Для хранения данных используется локальная база SQLite. Она достаточна для курсовой работы, "
        "так как приложение запускается локально, а объем данных ограничен набором модельных экспериментов. "
        "Структура базы данных повторяет логику предметной области: отдельные таблицы отвечают за атаки, "
        "эксперименты, результаты по временным шагам и матрицы смежности.",
    )
    add_table(doc, "Таблица 3.1 - Структура базы данных", ["Таблица", "Назначение", "Основные поля"], database_rows(), font_size=8)
    add_figure(doc, extra_assets["er"], "Рисунок 3.4 - ER-диаграмма базы данных приложения")
    add_paragraph(
        doc,
        "Связь attacks -> experiments отражает выбор конкретной атаки для эксперимента. Связь experiments "
        "-> experiment_results фиксирует результаты по каждому t от 1 до 17. Матрица смежности хранится "
        "отдельно в формате JSON, что позволяет быстро восстановить как саму матрицу, так и набор строк, "
        "выбранных жадным алгоритмом покрытия.",
    )


def add_system_structure(doc: Document, data: dict[str, Any], extra_assets: dict[str, Path]) -> None:
    add_heading(doc, "4. РАЗРАБОТКА СТРУКТУРЫ И ОПРЕДЕЛЕНИЕ ФУНКЦИЙ СИСТЕМЫ", 1)
    add_heading(doc, "4.1. Общая архитектура системы", 2)
    add_paragraph(
        doc,
        "Разработанная система представляет собой локальное веб-приложение Flask. Архитектурно она "
        "соответствует MVC-подходу: представления формируются HTML-шаблонами Jinja2, контроллерный слой "
        "реализован маршрутами Flask, а модельный и сервисный слой представлен функциями расчета и "
        "таблицами SQLite. JavaScript-модули отвечают за интерактивные 3D-графики и тепловые карты.",
    )
    add_figure(doc, extra_assets["mvc"], "Рисунок 4.1 - Модель проектирования MVC для Flask-приложения")
    add_heading(doc, "4.2. Основные функции системы", 2)
    add_table(
        doc,
        "Таблица 4.1 - Описание функциональных возможностей системы",
        ["Функция", "Описание"],
        [
            ["Создание модели атаки", "Задание типа атаки, параметров a и b, сохранение записи в базе данных."],
            ["Формирование эксперимента", "Выбор атаки, p(t), p_i, n и k для последующего расчета."],
            ["Автоматический расчет", "Формирование 17 временных точек по каждому эксперименту."],
            ["Оценка Single", "Расчет вероятности одиночного обнаружения и ее версии с противодействием."],
            ["Оценка Collab", "Расчет биномиальной вероятности коллаборационного обнаружения."],
            ["Классификация атак", "Определение низкого, среднего или высокого уровня угрозы."],
            ["Матрица смежности", "Генерация матрицы 15x15 и поиск покрытия жадным алгоритмом."],
            ["Визуализация", "Построение графиков, 3D-поверхностей, тепловых карт и таблиц."],
        ],
        font_size=8,
    )
    add_heading(doc, "4.3. Структура программных классов", 2)
    add_paragraph(
        doc,
        "Так как итоговая реализация выполнена не на Ruby on Rails, а на Flask, классы из примера "
        "представлены в Python-приложении логическими аналогами: таблицами базы данных, расчетными "
        "функциями и маршрутами. При этом назначение разделов сохранено таким же, как в примере.",
    )
    add_heading(doc, "4.3.1. Классы Attack и Probe", 3)
    add_paragraph(
        doc,
        "Логический класс Attack соответствует таблице attacks и функциям probability_at, attack_name и "
        "classification_meta. Он задает тип атаки, параметры a и b, а также вычисляет pA(t) по линейной "
        "или экспоненциальной формуле. Логический класс Probe соответствует расчетной записи проверки, "
        "которая в приложении хранится в experiment_results и содержит значения Single, Collab, Single' "
        "и Collab' для конкретного шага времени.",
    )
    add_table(
        doc,
        "Таблица 4.2 - Логические компоненты Attack и Probe",
        ["Компонент", "Поля/параметры", "Назначение"],
        [
            ["Attack", "attack_type, a, b", "Описание профиля атаки и расчет pA(t)."],
            ["Probe", "t, p(t), p_i, n, k", "Модель одной проверки на конкретном шаге времени."],
            ["Result", "p_attack, p_single, p_collab, p_single_counter, p_collab_counter", "Фиксация расчетных результатов."],
        ],
        font_size=8,
    )
    add_heading(doc, "4.3.2. Сервисный класс AttackSimulationService", 3)
    add_paragraph(
        doc,
        "Роль сервисного класса AttackSimulationService в Flask-версии выполняет набор функций run_experiment, "
        "single_test, collab_test, with_counteraction, generate_matrix и greedy_cover. Сервисная логика вынесена "
        "из шаблонов и маршрутов, поэтому при создании или редактировании эксперимента результаты пересчитываются "
        "централизованно и одинаково для сайта и отчета.",
    )
    add_code_block(
        doc,
        [
            "for t in range(1, 18):",
            "    p_attack = probability_at(attack, t)",
            "    p_fail = p_i * p_attack",
            "    single = p(t) * (1 - p(t)) ** (k - 1)",
            "    collab = C(n, k) * p(t) ** k * (1 - p(t)) ** (n - k)",
            "    single_counter = (1 - p_fail) * single",
            "    collab_counter = (1 - p_fail) * collab",
        ],
    )
    add_heading(doc, "4.3.3. Контроллер AttacksController", 3)
    add_paragraph(
        doc,
        "В Flask нет отдельного класса AttacksController, однако его роль выполняют маршруты /attacks и "
        "/experiments. Они принимают HTTP-запросы, проверяют введенные параметры, вызывают расчетные функции "
        "и передают подготовленные данные в шаблоны. Такое соответствие сохраняет смысл раздела из примера, "
        "но адаптирует его к выбранному стеку Python.",
    )
    add_table(
        doc,
        "Таблица 4.3 - Основные маршруты приложения",
        ["Маршрут", "Назначение"],
        [
            ["/attacks", "Список атак и общий анализ профилей варианта 14."],
            ["/attacks/new", "Форма создания новой атаки."],
            ["/attacks/<id>", "Детальная страница атаки с графиками и расчетами."],
            ["/experiments", "Список всех экспериментов и сводные графики."],
            ["/experiments/new", "Форма создания эксперимента."],
            ["/experiments/<id>", "Детальный анализ эксперимента, матрица смежности и графики."],
        ],
        font_size=8,
    )


def add_interface(doc: Document, assets: dict[str, Path]) -> None:
    add_heading(doc, "5. СТРУКТУРА ИНТЕРФЕЙСА", 1)
    add_paragraph(
        doc,
        "Интерфейс сайта состоит из двух основных разделов: «Атаки» и «Эксперименты». Раздел «Атаки» "
        "показывает конфигурации pA(t), сравнительные графики, тепловые карты и 3D-поверхности. Раздел "
        "«Эксперименты» содержит параметры тестирования, результаты Single и Collab, учет противодействия, "
        "матрицу смежности и вывод жадного алгоритма покрытия.",
    )
    add_figure(doc, assets["collab_surface_high"], "Рисунок 5.1 - 3D-поверхность P(p(t,k)) при p(t)=0,85")
    add_figure(doc, assets["collab_surface_low"], "Рисунок 5.2 - 3D-поверхность P(p(t,k)) при p(t)=0,43")
    add_figure(doc, assets["collab_heatmap_high"], "Рисунок 5.3 - Тепловая карта P(p(t,k)) при p(t)=0,85")
    add_figure(doc, assets["collab_heatmap_low"], "Рисунок 5.4 - Тепловая карта P(p(t,k)) при p(t)=0,43")
    add_paragraph(
        doc,
        "3D-поверхности используются для анализа зависимости результата от двух параметров одновременно: "
        "числа проверяющих k и общего числа узлов n. Тепловые карты нужны для быстрого сравнения областей, "
        "где вероятность обнаружения выше или ниже. На сайте оси подписаны буквенными обозначениями, что "
        "соответствует используемым формулам и делает графики ближе к математическому отчету.",
    )


def add_scenarios(doc: Document, data: dict[str, Any], assets: dict[str, Path]) -> None:
    add_heading(doc, "6. СЦЕНАРИИ ПРОВЕДЕНИЯ ЭКСПЕРИМЕНТОВ", 1)
    add_paragraph(
        doc,
        "Сценарии экспериментов сформированы полным перебором шести атак и четырех конфигураций "
        "тестирования. Для каждой атаки используются два значения p(t) и два набора n/k. Вероятность "
        "появления атаки p_i во всех сценариях принята равной 0,33, что соответствует равномерному "
        "распределению трех типов атак в рамках модели.",
    )
    scenario_rows = []
    attacks = sorted(data["attacks"], key=lambda item: (variant_number_for(item) or 99, item["attack_type"]))
    for attack in attacks:
        for preset in EXPERIMENT_PRESETS:
            scenario_rows.append(
                [
                    attack_name(attack),
                    fmt(preset["p_single"], 2),
                    fmt(preset["p_ai"], 2),
                    preset["n"],
                    preset["k"],
                    preset["label"],
                ]
            )
    add_table(
        doc,
        "Таблица 6.1 - Полный план 24 экспериментов",
        ["Атака", "p(t)", "p_i", "n", "k", "Режим"],
        scenario_rows,
        font_size=7,
    )
    add_figure(doc, assets["experiment_bar"], "Рисунок 6.1 - Средняя результативность Collab' по 24 экспериментам")
    add_paragraph(
        doc,
        "Каждый эксперимент выполняется на временном интервале t=1..17. На каждом шаге вычисляются pA(t), "
        "p_i*pA(t), базовые вероятности Single и Collab, а также скорректированные значения Single' и Collab'. "
        "После расчета дополнительно создается матрица смежности 15x15 и определяется набор строк, покрывающих "
        "все столбцы.",
    )


def add_results(doc: Document, data: dict[str, Any], assets: dict[str, Path], extra_assets: dict[str, Path]) -> None:
    add_heading(doc, "7. РЕЗУЛЬТАТЫ ИССЛЕДОВАНИЯ", 1)
    add_paragraph(
        doc,
        "В результате заполнения базы данных сформированы все расчетные материалы для варианта 14. "
        "Ниже приведены сводные графики, анализ атак, анализ каждого эксперимента и результаты работы "
        "жадного алгоритма покрытия матриц смежности.",
    )
    add_figure(doc, assets["attack_final_bar"], "Рисунок 7.1 - Вероятность pA(t) на конечном шаге t=17")
    add_figure(doc, extra_assets["strategy_compare"], "Рисунок 7.2 - Среднее значение Collab' по группам атак")
    add_table(
        doc,
        "Таблица 7.1 - Сводные результаты 24 экспериментов",
        ["Эксперимент", "max pA", "max pA(отк)", "Single", "Collab", "avg Single'", "avg Collab'"],
        build_summary_rows(data),
        font_size=6,
    )
    add_paragraph(
        doc,
        "Сводная таблица показывает, что при фиксированных p(t), n и k итоговая результативность зависит "
        "не только от стратегии тестирования, но и от формы роста pA(t). Экспоненциальные атаки быстрее "
        "повышают вероятность отказа, поэтому скорректированные значения Single' и Collab' снижаются сильнее.",
    )

    attacks = sorted(data["attacks"], key=lambda item: (variant_number_for(item) or 99, item["attack_type"]))
    figure_no = 3
    for attack in attacks:
        name = attack_name(attack)
        rows_for_attack = [[t, fmt(probability_at(attack, t), 4), level(probability_at(attack, t))] for t in TIME_RANGE]
        add_bold_paragraph(doc, f"Анализ атаки «{name}». ", "Ниже приведены динамика pA(t) и 3D-поверхность p_i·pA(t) для разных значений p_i.")
        line_path = VISUAL_ASSET_DIR / f"attack_{attack['id']}_line.png"
        surface_path = VISUAL_ASSET_DIR / f"attack_{attack['id']}_surface.png"
        heatmap_path = VISUAL_ASSET_DIR / f"attack_{attack['id']}_heatmap.png"
        if line_path.exists():
            add_figure(doc, line_path, f"Рисунок 7.{figure_no} - Динамика pA(t) для атаки «{name}»", width=5.8)
            figure_no += 1
        if surface_path.exists():
            add_figure(doc, surface_path, f"Рисунок 7.{figure_no} - 3D-поверхность p_i·pA(t) для атаки «{name}»", width=5.8)
            figure_no += 1
        if heatmap_path.exists():
            add_figure(doc, heatmap_path, f"Рисунок 7.{figure_no} - Тепловая карта p_i·pA(t) для атаки «{name}»", width=5.8)
            figure_no += 1
        add_table(doc, f"Таблица 7.{figure_no} - Классификация pA(t) для атаки «{name}»", ["t", "pA(t)", "Уровень"], rows_for_attack, font_size=8)
        figure_no += 1
        final_value = probability_at(attack, TIME_RANGE[-1])
        add_paragraph(
            doc,
            f"К концу интервала моделирования для атаки «{name}» значение pA(t) равно {fmt(final_value, 4)}. "
            f"Это соответствует уровню «{level(final_value)}». Таблица нужна для проверки численных значений, "
            "а графики позволяют быстрее увидеть темп роста угрозы и влияние множителя p_i.",
        )

    exp_number = 1
    for experiment in data["experiments"]:
        rows_for_exp = experiment_rows(data["results"], experiment["id"])
        summary = experiment_summary(experiment, rows_for_exp)
        exp_name = experiment_name(experiment)
        add_bold_paragraph(doc, f"Эксперимент {exp_number}. ", exp_name + ".")
        add_table(
            doc,
            f"Таблица 7.{figure_no} - Ключевые показатели эксперимента {exp_number}",
            ["Показатель", "Значение"],
            [
                ["Атака", attack_name(experiment)],
                ["p(t)", fmt(experiment["p_single"], 2)],
                ["p_i", fmt(experiment["p_ai"], 2)],
                ["n", experiment["n"]],
                ["k", experiment["k"]],
                ["max pA(t)", pct(summary["max_attack"])],
                ["max p_i·pA(t)", pct(summary["max_fail"])],
                ["avg Single'", pct(summary["avg_single_counter"])],
                ["avg Collab'", pct(summary["avg_collab_counter"])],
            ],
            font_size=8,
        )
        figure_no += 1
        surface_path = VISUAL_ASSET_DIR / f"experiment_{experiment['id']}_surface.png"
        heatmap_path = VISUAL_ASSET_DIR / f"experiment_{experiment['id']}_results_heatmap.png"
        if surface_path.exists():
            add_figure(doc, surface_path, f"Рисунок 7.{figure_no} - 3D-график результатов для эксперимента «{exp_name}»", width=5.8)
            figure_no += 1
        if heatmap_path.exists():
            add_figure(doc, heatmap_path, f"Рисунок 7.{figure_no} - Тепловая карта результатов для эксперимента «{exp_name}»", width=5.8)
            figure_no += 1
        first = rows_for_exp[0]
        last = rows_for_exp[-1]
        add_paragraph(
            doc,
            f"В эксперименте базовая вероятность Single равна {fmt(first['p_single'], 4)}, а базовая вероятность "
            f"Collab равна {fmt(first['p_collab'], 4)}. На последнем шаге t={last['t']} вероятность атаки достигает "
            f"{fmt(last['p_attack'], 4)}, поэтому Single' уменьшается до {fmt(last['p_single_counter'], 4)}, "
            f"а Collab' - до {fmt(last['p_collab_counter'], 4)}. 3D-график показывает все расчетные показатели "
            "одновременно, а тепловая карта нужна для быстрого поиска максимальных и минимальных областей.",
        )
        exp_number += 1

    add_table(
        doc,
        "Таблица 7.50 - Результаты жадного покрытия матриц смежности",
        ["Эксперимент", "Размер", "Выбранные строки", "Количество строк"],
        matrix_cover_rows(data),
        font_size=6,
    )
    matrix = json.loads(data["matrices"][0]["data"])
    add_table(
        doc,
        "Таблица 7.51 - Пример матрицы смежности M(X,Y) 15x15",
        ["i\\j"] + [str(i) for i in range(15)],
        [[i] + row for i, row in enumerate(matrix["matrix"])],
        font_size=6,
    )
    add_paragraph(
        doc,
        "Матрица смежности показывает структуру связей между множествами X и Y. Значение 1 означает наличие "
        "активной связи, значение 0 - отсутствие связи. Жадный алгоритм последовательно выбирает строки, "
        "которые покрывают наибольшее число еще не покрытых столбцов. В таблице 7.50 приведены выбранные "
        "строки для каждой матрицы, что позволяет проверить результат без выделения строк внутри самой матрицы.",
    )


def add_conclusion(doc: Document) -> None:
    add_heading(doc, "ЗАКЛЮЧЕНИЕ", 1)
    add_paragraph(
        doc,
        "В ходе выполнения курсовой работы был доработан программный комплекс на Flask для моделирования "
        "атак и оценки вероятности обнаружения уязвимостей. В соответствии с вариантом 14 сформированы "
        "атаки вариантов 4, 7 и 11, рассчитаны режимы p(t)=0,85 и p(t)=0,43, выполнены 24 эксперимента "
        "и построены графики, таблицы, тепловые карты и 3D-поверхности.",
    )
    add_paragraph(
        doc,
        "Результаты показали, что экспоненциальные атаки дают более резкий рост pA(t), а значит быстрее "
        "увеличивают вероятность отказа тестирования. Линейные атаки растут предсказуемее, поэтому их "
        "влияние легче отслеживать по временным шагам. Коллаборационная стратегия эффективна при удачном "
        "выборе n и k, однако ее результат также снижается при росте p_i·pA(t).",
    )
    add_paragraph(
        doc,
        "Доработанная курсовая работа сохраняет структуру примера «Курсач (2).pdf», но расширяет содержание "
        "за счет фактических данных сайта, подробного анализа экспериментов и дополнительных визуализаций. "
        "Таким образом, отчет отражает не только теоретическую модель, но и практическую реализацию "
        "исследования в виде работающего веб-приложения.",
    )


def add_bibliography(doc: Document) -> None:
    add_heading(doc, "БИБЛИОГРАФИЧЕСКИЙ СПИСОК", 1)
    sources = [
        "Методические указания к выполнению курсовой работы по дисциплине «Технологии интеллектуальной защиты информации». Севастополь, 2026.",
        "Flask Documentation. Pallets Projects. URL: https://flask.palletsprojects.com/",
        "SQLite Documentation. URL: https://www.sqlite.org/docs.html",
        "Stallings W. Network Security Essentials: Applications and Standards. Pearson, 2017.",
        "Bishop M. Computer Security: Art and Science. Addison-Wesley, 2018.",
        "Goodfellow I., Bengio Y., Courville A. Deep Learning. MIT Press, 2016.",
        "Барсегян А. А., Куприянов М. С., Холод И. И. Анализ данных и процессов. СПб.: БХВ-Петербург, 2009.",
        "Боев В. Д. Компьютерное моделирование. СПб.: ВАС, 2014.",
        "Халафян А. А. STATISTICA 6. Статистический анализ данных. М.: Бином-Пресс, 2007.",
    ]
    for index, source in enumerate(sources, 1):
        p = add_paragraph(doc, f"{index}. {source}")
        p.paragraph_format.first_line_indent = Cm(0)


def add_appendix(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "ПРИЛОЖЕНИЕ А", 1)
    add_paragraph(
        doc,
        "В приложении приведены фрагменты программной реализации и контрольные точки расчетов. "
        "Они нужны для того, чтобы связать математические формулы из теоретической части с фактическими "
        "значениями, сохраненными в базе данных приложения.",
    )
    add_bold_paragraph(doc, "Код расчетных функций. ", "Ниже приведен сокращенный фрагмент логики, используемой при формировании результатов.")
    add_code_block(
        doc,
        [
            "def single_test(p_t, k):",
            "    return p_t * ((1 - p_t) ** (k - 1))",
            "",
            "def collab_test(p_t, k, n):",
            "    return comb(n, k) * (p_t ** k) * ((1 - p_t) ** (n - k))",
            "",
            "def with_counteraction(probability, p_fail):",
            "    return (1 - p_fail) * probability",
        ],
    )
    appendix_rows = []
    for experiment in data["experiments"]:
        rows = experiment_rows(data["results"], experiment["id"])
        for row in rows:
            if int(row["t"]) in {1, 5, 9, 13, 17}:
                appendix_rows.append(
                    [
                        experiment_name(experiment),
                        row["t"],
                        fmt(row["p_attack"], 4),
                        fmt(safe_float(experiment["p_ai"]) * safe_float(row["p_attack"]), 4),
                        fmt(row["p_single_counter"], 4),
                        fmt(row["p_collab_counter"], 4),
                        level(safe_float(row["p_attack"])),
                    ]
                )
    add_table(
        doc,
        "Таблица А.1 - Контрольные точки по всем экспериментам",
        ["Эксперимент", "t", "pA(t)", "p_i·pA(t)", "Single'", "Collab'", "Уровень"],
        appendix_rows,
        font_size=6,
    )


def build_document() -> Path:
    ensure_dirs()
    COMPLETED_ASSET_DIR.mkdir(parents=True, exist_ok=True)
    data = fetch_data()
    assets = generate_assets(data)
    extra_assets = build_extra_assets(data)

    doc = setup_document()
    add_cover(doc)
    add_toc(doc)
    add_intro(doc, data)
    add_task_statement(doc)
    add_theory(doc)
    add_model_and_database(doc, data, assets, extra_assets)
    add_system_structure(doc, data, extra_assets)
    add_interface(doc, assets)
    add_scenarios(doc, data, assets)
    add_results(doc, data, assets, extra_assets)
    add_conclusion(doc)
    add_bibliography(doc)
    add_appendix(doc, data)
    doc.save(DOCX_PATH)
    return DOCX_PATH


if __name__ == "__main__":
    print(build_document())
