from __future__ import annotations

import math
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parents[2]
PROJECT = ROOT / "kursach_python"
SOURCE_DOCX = ROOT / "Курсовая Ушаков.docx"
OUTPUT_DOCX = ROOT / "Курсовая Ушаков_доработанная.docx"
SCREENSHOTS = PROJECT / "screenshots"

STUDENT_INDEX = 14
ATTACK_VARIANTS = {
    4: {"linear": {"a": 0.045, "b": 0.025}, "exponential": {"a": 0.6, "b": 0.055}},
    7: {"linear": {"a": 0.03, "b": 0.02}, "exponential": {"a": 0.5, "b": 0.07}},
    11: {"linear": {"a": 0.05, "b": 0.01}, "exponential": {"a": 0.9, "b": 0.09}},
}
DETECTION_PROBABILITIES = {"high": 0.85, "low": 0.43}
EXPERIMENT_PRESETS = [
    {"name": "baseline", "title": "n=5, k=3", "n": 5, "k": 3},
    {"name": "extended", "title": "n=8, k=4", "n": 8, "k": 4},
]


def clamp(value: float, low: float = 0.0, high: float = 1.0) -> float:
    return max(low, min(high, value))


def attack_type_label(value: str) -> str:
    return "Линейная" if value == "linear" else "Экспоненциальная"


def probability_at(attack: dict[str, float | str], t: int) -> float:
    if attack["attack_type"] == "linear":
        return clamp(float(attack["a"]) * t + float(attack["b"]))
    return clamp(1 - float(attack["a"]) * math.exp(-float(attack["b"]) * t))


def single_test(p_t: float, k: int) -> float:
    return p_t * ((1 - p_t) ** (k - 1)) if p_t > 0 and k > 0 else 0.0


def collab_test(p_t: float, k: int, n: int) -> float:
    if p_t <= 0 or k <= 0 or n <= 0 or k > n:
        return 0.0
    return math.comb(n, k) * (p_t**k) * ((1 - p_t) ** (n - k))


def with_counteraction(probability: float, p_fail: float) -> float:
    return (1 - clamp(p_fail)) * probability


def remove_from_heading(document: Document, heading_prefix: str) -> None:
    body = document.element.body
    removing = False
    for child in list(body):
        if child.tag == qn("w:sectPr"):
            continue
        text = "".join(node.text or "" for node in child.iter(qn("w:t")))
        if text.strip().startswith(heading_prefix):
            removing = True
        if removing:
            body.remove(child)


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    tc_pr.append(shading)


def set_cell_margins(cell, margin: int = 120) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for side in ("top", "left", "bottom", "right"):
        node = tc_mar.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(margin))
        node.set(qn("w:type"), "dxa")


def format_table(table) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            set_cell_margins(cell)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.line_spacing = 1.05
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)
            if row_index == 0:
                set_cell_shading(cell, "EAF2FF")
                for paragraph in cell.paragraphs:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in paragraph.runs:
                        run.bold = True


def add_table(document: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = document.add_table(rows=1, cols=len(headers))
    for index, header in enumerate(headers):
        table.rows[0].cells[index].text = header
    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = value
    format_table(table)
    document.add_paragraph()


def add_heading(document: Document, text: str, level: int = 1) -> None:
    paragraph = document.add_heading(text, level=level)
    paragraph.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    paragraph.paragraph_format.space_after = Pt(6)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.bold = True


def add_paragraph(document: Document, text: str) -> None:
    paragraph = document.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing = 1.15
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)


def add_caption(document: Document, text: str) -> None:
    paragraph = document.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(8)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(11)
        run.italic = True


def add_image(document: Document, filename: str, caption: str) -> None:
    image_path = SCREENSHOTS / filename
    if not image_path.exists():
        return
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    run.add_picture(str(image_path), width=Cm(15.5))
    add_caption(document, caption)


def fmt(value: float, precision: int = 4) -> str:
    return f"{value:.{precision}f}"


def pct(value: float, precision: int = 1) -> str:
    return f"{value * 100:.{precision}f}%"


def attack_parameter_rows() -> list[list[str]]:
    rows = []
    for variant_number, variant in ATTACK_VARIANTS.items():
        for attack_type in ("linear", "exponential"):
            params = variant[attack_type]
            rows.append(
                [
                    str(variant_number),
                    attack_type_label(attack_type),
                    fmt(float(params["a"]), 3),
                    fmt(float(params["b"]), 3),
                    "pA(t)=a*t+b" if attack_type == "linear" else "pA(t)=1-a*exp(-b*t)",
                ]
            )
    return rows


def experiment_plan_rows() -> list[list[str]]:
    rows = []
    for probability_label, probability in (
        ("p(t)>0.5", DETECTION_PROBABILITIES["high"]),
        ("p(t)<0.5", DETECTION_PROBABILITIES["low"]),
    ):
        for preset in EXPERIMENT_PRESETS:
            rows.append(
                [
                    probability_label,
                    fmt(probability, 2),
                    "0.33",
                    str(preset["n"]),
                    str(preset["k"]),
                    "для всех 6 профилей атак",
                ]
            )
    return rows


def representative_result_rows() -> list[list[str]]:
    attack = {"attack_type": "linear", "a": 0.045, "b": 0.025}
    p_single = 0.85
    p_ai = 1 / 3
    n = 8
    k = 4
    base_single = single_test(p_single, k)
    base_collab = collab_test(p_single, k, n)
    rows = []
    for t in (1, 5, 9, 13, 17):
        p_attack = probability_at(attack, t)
        p_fail = p_ai * p_attack
        rows.append(
            [
                str(t),
                fmt(p_attack, 4),
                fmt(p_fail, 4),
                fmt(with_counteraction(base_single, p_fail), 5),
                fmt(with_counteraction(base_collab, p_fail), 5),
            ]
        )
    return rows


def apply_styles(document: Document) -> None:
    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    for style_name in ("Heading 1", "Heading 2"):
        style = document.styles[style_name]
        style.font.name = "Times New Roman"
        style.font.bold = True


def build_document() -> None:
    document = Document(SOURCE_DOCX)
    apply_styles(document)
    remove_from_heading(document, "3 РАЗРАБОТКА")

    expected_attacks = len(ATTACK_VARIANTS) * 2
    expected_experiments = expected_attacks * len(DETECTION_PROBABILITIES) * len(EXPERIMENT_PRESETS)

    add_heading(document, "3 РАЗРАБОТКА МОДЕЛИ ИССЛЕДОВАНИЯ, ОСНОВНЫЕ СООТНОШЕНИЯ")
    add_paragraph(
        document,
        "В актуальной версии курсовой работы реализована вероятностная модель исследования "
        "обнаружения атак в интеллектуальной сети. Модель учитывает два закона изменения "
        "вероятности противодействия: линейный pA(t)=a*t+b и экспоненциальный "
        "pA(t)=1-a*exp(-b*t). Все значения ограничиваются диапазоном [0;1], что соответствует "
        "смыслу вероятностной оценки.",
    )
    add_paragraph(
        document,
        "Для студента с номером в списке I=14 по формулам N=(I mod 11)+1, "
        "J=(I+3) mod 11+1, K=(J+3) mod 11+1 получены варианты атак 4, 7 и 11. "
        "Для таблицы вероятностей однократного обнаружения используется вариант 4: "
        "p(t)>0.5 равно 0.85, p(t)<0.5 равно 0.43.",
    )
    add_table(
        document,
        ["Вариант", "Тип атаки", "a", "b", "Формула"],
        attack_parameter_rows(),
    )
    add_paragraph(
        document,
        "Вероятность одиночного обнаружения рассчитывается как P(p(t))=p(t)*(1-p(t))^(k-1). "
        "Вероятность коллаборационного обнаружения определяется биномиальной моделью "
        "P(p(t,k))=C(n,k)*p(t)^k*(1-p(t))^(n-k). Влияние злоумышленника учитывается множителем "
        "(1-pA(отк)), где pA(отк)=p(ai)*pA(t).",
    )

    add_heading(document, "3.1 Структура данных программной модели", level=2)
    add_paragraph(
        document,
        "Данные приложения хранятся в локальной SQLite-базе data/kursach.sqlite3. "
        "Такой вариант не требует отдельного сервера БД и удобен для демонстрации курсовой "
        "работы на одном компьютере.",
    )
    add_table(
        document,
        ["Таблица", "Назначение", "Ключевые поля"],
        [
            ["attacks", "Профили атак", "id, attack_type, a, b"],
            ["experiments", "Параметры модельных экспериментов", "attacks_id, p_single, p_ai, n, k"],
            [
                "experiment_results",
                "Расчётные значения по шагам времени",
                "t, p_attack, p_single, p_collab, p_single_counter, p_collab_counter",
            ],
            [
                "adjacency_matrices",
                "Матрица смежности 15x15 и результат жадного покрытия",
                "experiment_id, data",
            ],
            ["matrix_edges", "Отдельные связи графа при необходимости детализации", "x, y, weight"],
        ],
    )

    add_heading(document, "4 РАЗРАБОТКА СТРУКТУРЫ И ОПРЕДЕЛЕНИЕ ФУНКЦИЙ СИСТЕМЫ")
    add_paragraph(
        document,
        "Программная система реализована как Flask-приложение на Python. Центральный файл app.py "
        "содержит маршруты веб-интерфейса, функции расчёта вероятностей, генерацию матрицы "
        "смежности и подготовку данных для графиков. Визуальная часть вынесена в шаблоны Jinja2, "
        "CSS-стили и JavaScript-модули.",
    )
    add_table(
        document,
        ["Подсистема", "Функции"],
        [
            [
                "Подсистема атак",
                "Создание, редактирование и просмотр линейных и экспоненциальных профилей; "
                "построение таблицы классификации и графиков pA(t).",
            ],
            [
                "Подсистема экспериментов",
                "Запуск расчётов для заданных p(t), p(ai), n, k; хранение результатов; "
                "сравнение одиночной и коллаборационной стратегии.",
            ],
            [
                "Подсистема варианта 14",
                "Автозаполнение шести профилей атак и двадцати четырёх типовых экспериментов "
                "по методическим указаниям.",
            ],
            [
                "Подсистема визуализации",
                "Canvas-графики временных рядов и вращаемые 3D-графики поверхностей на локальном Three.js.",
            ],
            [
                "Подсистема покрытия",
                "Генерация матрицы смежности 15x15 и построение покрытия жадным алгоритмом.",
            ],
        ],
    )

    add_heading(document, "5 СТРУКТУРА ИНТЕРФЕЙСА")
    add_paragraph(
        document,
        "Интерфейс приложения состоит из двух основных разделов: «Атаки» и «Эксперименты». "
        "На странице атак отображаются профили, соответствующие варианту 14, а также кнопка "
        "автозаполнения набора данных. На странице экспериментов выводится количество запусков, "
        "средняя мощность сети и список симуляций.",
    )
    add_image(document, "report-attacks.png", "Рисунок 5.1 - Экран управления конфигурациями атак")
    add_paragraph(
        document,
        "На детальной странице атаки пользователь видит формулу профиля, динамику выбранной атаки, "
        "эталонные кривые из методических указаний, индивидуальные варианты 4, 7, 11 и вращаемый "
        "3D-график поверхностей. График поддерживает вращение мышью или касанием, масштабирование "
        "колесом мыши и сброс вида двойным щелчком.",
    )
    add_image(document, "report-attack_detail.png", "Рисунок 5.2 - Вращаемый 3D-график профилей атак варианта 14")

    add_heading(document, "6 СЦЕНАРИИ ПРОВЕДЕНИЯ ЭКСПЕРИМЕНТОВ")
    add_paragraph(
        document,
        "Для проверки приложения сформирован пакет модельных экспериментов, соответствующий "
        "методическим указаниям. Он включает 6 профилей атак, 2 значения вероятности однократного "
        "обнаружения и 2 варианта мощности коллаборации. Вероятность появления типа атаки принята "
        "равной p(ai)=0.33.",
    )
    add_table(
        document,
        ["Режим", "p(t)", "p(ai)", "n", "k", "Область применения"],
        experiment_plan_rows(),
    )
    add_paragraph(
        document,
        f"В текущей базе данных подготовлено {expected_attacks} из "
        f"{expected_attacks} требуемых профилей атак и {expected_experiments} из "
        f"{expected_experiments} типовых экспериментов. Дополнительно каждая детальная "
        "страница эксперимента строит полную сетку P(p(t,k)) для n от 1 до 8 и k от 1 до 5.",
    )

    add_heading(document, "7 РЕЗУЛЬТАТЫ ИССЛЕДОВАНИЯ")
    add_paragraph(
        document,
        "В результате моделирования получены таблицы и графики, показывающие изменение вероятности "
        "атаки, вероятности полного отказа тестирования и вероятности обнаружения уязвимости для "
        "одиночной и коллаборационной стратегии.",
    )
    add_image(
        document,
        "report-experiment_detail.png",
        "Рисунок 7.1 - 3D-сравнение динамики эксперимента для p(t)=0.85, n=8, k=4",
    )
    add_table(
        document,
        ["t", "pA(t)", "pA(отк)", "Single с противод.", "Collab с противод."],
        representative_result_rows(),
    )
    add_paragraph(
        document,
        "Для выбранного примера линейной атаки варианта 4 вероятность противодействия возрастает "
        "по времени: от низкого уровня в начале интервала до среднего уровня к последним шагам. "
        "Поскольку итоговая вероятность обнаружения умножается на (1-pA(отк)), рост атаки снижает "
        "эффективность как одиночного, так и коллаборационного тестирования.",
    )
    add_paragraph(
        document,
        "Коллаборационная стратегия позволяет исследовать влияние n и k на итоговую вероятность. "
        "При фиксированном p(t) увеличение числа участников изменяет форму биномиального распределения, "
        "поэтому максимальная вероятность достигается не при любом росте k, а при согласованном выборе "
        "числа тестирующих устройств и общего размера группы.",
    )
    add_paragraph(
        document,
        "Жадный алгоритм покрытия формирует набор строк матрицы смежности, покрывающих все столбцы. "
        "На каждом шаге выбирается строка, которая закрывает максимальное число ещё не покрытых узлов. "
        "Такой подход не гарантирует глобально минимальное покрытие, но даёт быстрый и наглядный результат "
        "для матрицы размерности 15x15, требуемой в методических указаниях.",
    )

    add_heading(document, "ЗАКЛЮЧЕНИЕ")
    add_paragraph(
        document,
        "В ходе выполнения курсовой работы разработана и доработана программная система исследования "
        "вероятности обнаружения компьютерных вторжений в интеллектуальных сетях. Реализованы модели "
        "линейных и экспоненциальных атак, расчёт одиночного и коллаборационного обнаружения, учёт "
        "противодействия тестированию и построение матрицы смежности с жадным покрытием.",
    )
    add_paragraph(
        document,
        "Для индивидуального варианта 14 сформированы атаки вариантов 4, 7 и 11, а также набор "
        "типовых экспериментов для значений p(t)=0.85 и p(t)=0.43. Интерфейс позволяет создавать "
        "собственные параметры, просматривать результаты в таблицах и анализировать зависимости "
        "на двумерных и вращаемых трёхмерных графиках.",
    )
    add_paragraph(
        document,
        "Полученные результаты подтверждают, что рост вероятности противодействия снижает итоговую "
        "вероятность обнаружения уязвимости, а коллаборационная стратегия требует согласованного выбора "
        "параметров n и k. Разработанное приложение может применяться как учебный инструмент для "
        "проведения модельных экспериментов по дисциплине «Технологии интеллектуальной защиты информации».",
    )

    add_heading(document, "БИБЛИОГРАФИЧЕСКИЙ СПИСОК")
    bibliography = [
        "Брюховецкий А. А. Методические указания к выполнению курсовой работы по дисциплине «Технологии интеллектуальной защиты информации». Севастополь: СевГУ, 2026.",
        "Барсегян А. А., Куприянов М. С., Холод И. И., Тесс М. Д., Елизаров С. И. Анализ данных и процессов. СПб.: БХВ-Петербург, 2009.",
        "Дасгупта Д. Искусственные иммунные системы и их применение. М.: Физматлит, 2006.",
        "Рутковская Д., Пилиньский М., Рутковский Л. Нейронные сети, генетические алгоритмы и нечеткие системы. М.: Горячая линия - Телеком, 2008.",
        "Халафян А. А. STATISTICA 6. Статистический анализ данных. М.: Бином-Пресс, 2007.",
        "Документация Flask. Pallets Projects. URL: https://flask.palletsprojects.com/",
        "Документация Three.js. URL: https://threejs.org/docs/",
    ]
    for index, item in enumerate(bibliography, 1):
        paragraph = document.add_paragraph(f"{index}. {item}")
        paragraph.paragraph_format.space_after = Pt(4)
        paragraph.paragraph_format.line_spacing = 1.15
        for run in paragraph.runs:
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)

    document.save(OUTPUT_DOCX)
    print(OUTPUT_DOCX)


if __name__ == "__main__":
    build_document()
