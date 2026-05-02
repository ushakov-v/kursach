from __future__ import annotations

import json
import math
import sqlite3
import sys
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE_DIR))

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT_DIR = BASE_DIR / "generated_report"
DOCX_PATH = OUT_DIR / "Пояснение_по_графикам_таблицам_Ушаков_вариант_14.docx"
DB_PATH = BASE_DIR / "data" / "kursach.sqlite3"

STUDENT_INDEX = 14
TIME_RANGE = list(range(1, 18))
ATTACK_VARIANTS = {
    1: {"linear": {"a": 0.03, "b": 0.01}, "exponential": {"a": 0.9, "b": 0.04}},
    2: {"linear": {"a": 0.035, "b": 0.015}, "exponential": {"a": 0.8, "b": 0.045}},
    3: {"linear": {"a": 0.04, "b": 0.02}, "exponential": {"a": 0.7, "b": 0.05}},
    4: {"linear": {"a": 0.045, "b": 0.025}, "exponential": {"a": 0.6, "b": 0.055}},
    5: {"linear": {"a": 0.05, "b": 0.03}, "exponential": {"a": 0.5, "b": 0.06}},
    6: {"linear": {"a": 0.055, "b": 0.015}, "exponential": {"a": 0.4, "b": 0.065}},
    7: {"linear": {"a": 0.03, "b": 0.02}, "exponential": {"a": 0.5, "b": 0.07}},
    8: {"linear": {"a": 0.035, "b": 0.025}, "exponential": {"a": 0.6, "b": 0.075}},
    9: {"linear": {"a": 0.04, "b": 0.03}, "exponential": {"a": 0.7, "b": 0.08}},
    10: {"linear": {"a": 0.045, "b": 0.015}, "exponential": {"a": 0.8, "b": 0.085}},
    11: {"linear": {"a": 0.05, "b": 0.01}, "exponential": {"a": 0.9, "b": 0.09}},
}
SINGLE_DETECTION_VARIANTS = {
    1: {"high": 0.7, "low": 0.49},
    2: {"high": 0.75, "low": 0.47},
    3: {"high": 0.8, "low": 0.45},
    4: {"high": 0.85, "low": 0.43},
    5: {"high": 0.9, "low": 0.41},
    6: {"high": 0.7, "low": 0.43},
    7: {"high": 0.75, "low": 0.45},
    8: {"high": 0.8, "low": 0.47},
    9: {"high": 0.85, "low": 0.49},
    10: {"high": 0.9, "low": 0.46},
    11: {"high": 0.8, "low": 0.43},
}


def fetch_rows(sql: str, params: tuple[Any, ...] = ()) -> list[dict[str, Any]]:
    with sqlite3.connect(DB_PATH) as db:
        db.row_factory = sqlite3.Row
        return [dict(row) for row in db.execute(sql, params).fetchall()]


def clamp(value: float, minimum: float = 0.0, maximum: float = 1.0) -> float:
    return max(min(float(value), maximum), minimum)


def average(items: list[dict[str, Any]], key: str) -> float:
    return sum(float(item[key]) for item in items) / len(items)


def attack_type_label(value: str) -> str:
    return "Линейная" if value == "linear" else "Экспоненциальная"


def short_number(value: Any, precision: int = 2) -> str:
    text = f"{float(value):.{precision}f}".rstrip("0").rstrip(".")
    return text or "0"


def attack_variant_number(attack: dict[str, Any] | None) -> int | None:
    if not attack:
        return None
    attack_type = attack.get("attack_type")
    a = float(attack.get("a", 0))
    b = float(attack.get("b", 0))
    for variant_number, variant in ATTACK_VARIANTS.items():
        if attack_type not in variant:
            continue
        params = variant[attack_type]
        if abs(float(params["a"]) - a) < 1e-9 and abs(float(params["b"]) - b) < 1e-9:
            return variant_number
    return None


def attack_name(attack: dict[str, Any] | None) -> str:
    if not attack:
        return "Атака без конфигурации"
    variant_number = attack_variant_number(attack)
    prefix = f"{attack_type_label(str(attack.get('attack_type')))} атака"
    if variant_number is not None:
        return f"{prefix} V{variant_number}"
    return f"{prefix} A={short_number(attack.get('a', 0), 4)}, B={short_number(attack.get('b', 0), 4)}"


def experiment_name(experiment: dict[str, Any]) -> str:
    return (
        f"{attack_name(experiment)}: "
        f"p={short_number(experiment['p_single'], 2)}, "
        f"p_i={short_number(experiment['p_ai'], 2)}, "
        f"n={experiment['n']}, k={experiment['k']}"
    )


def current_assignment() -> dict[str, Any]:
    n = (STUDENT_INDEX % 11) + 1
    j = ((STUDENT_INDEX + 3) % 11) + 1
    k = ((j + 3) % 11) + 1
    return {
        "list_index": STUDENT_INDEX,
        "attack_variants": [n, j, k],
        "detection_variant": n,
        "detection_probabilities": SINGLE_DETECTION_VARIANTS[n],
    }


def probability_at(attack: dict[str, Any], t: int) -> float:
    if attack["attack_type"] == "linear":
        return clamp(float(attack["a"]) * t + float(attack["b"]))
    return clamp(1 - float(attack["a"]) * math.exp(-float(attack["b"]) * t))


def choose(n: int, k: int) -> int:
    if k > n or k < 0:
        return 0
    return math.comb(n, k)


def single_test(p_t: float, k: int) -> float:
    if p_t <= 0 or k <= 0:
        return 0.0
    return p_t * ((1 - p_t) ** (k - 1))


def collab_test(p_t: float, k: int, n: int) -> float:
    if p_t <= 0 or k <= 0 or n <= 0:
        return 0.0
    return choose(n, k) * (p_t**k) * ((1 - p_t) ** (n - k))


def fmt(value: Any, precision: int = 4) -> str:
    if value is None:
        return "-"
    try:
        return f"{float(value):.{precision}f}"
    except (TypeError, ValueError):
        return str(value)


def pct(value: Any, precision: int = 1) -> str:
    if value is None:
        return "-"
    return f"{float(value) * 100:.{precision}f}%"


def setup_document() -> Document:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(1.6)

    styles = doc.styles
    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    styles["Normal"].font.size = Pt(12)
    styles["Normal"].paragraph_format.line_spacing = 1.15
    styles["Normal"].paragraph_format.space_after = Pt(5)
    styles["Normal"].paragraph_format.first_line_indent = Cm(0.85)

    for name, size in [("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 13)]:
        style = styles[name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(20, 32, 51)
        style.paragraph_format.first_line_indent = Cm(0)
        style.paragraph_format.space_before = Pt(10)
        style.paragraph_format.space_after = Pt(6)
    return doc


def add_paragraph(doc: Document, text: str, bold_prefix: str | None = None) -> Any:
    p = doc.add_paragraph()
    if bold_prefix and text.startswith(bold_prefix):
        run = p.add_run(bold_prefix)
        run.bold = True
        p.add_run(text[len(bold_prefix):])
    else:
        p.add_run(text)
    return p


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading(text, level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT


def set_cell_shading(cell: Any, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell: Any, top: int = 95, start: int = 105, bottom: int = 95, end: int = 105) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for key, value in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tc_mar.find(qn(f"w:{key}"))
        if node is None:
            node = OxmlElement(f"w:{key}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def style_table(table: Any, font_size: int = 9, header_fill: str = "EAF2F8") -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    table.autofit = True
    for row_index, row in enumerate(table.rows):
        if row_index == 0:
            tr_pr = row._tr.get_or_add_trPr()
            tbl_header = OxmlElement("w:tblHeader")
            tbl_header.set(qn("w:val"), "true")
            tr_pr.append(tbl_header)
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            if row_index == 0:
                set_cell_shading(cell, header_fill)
            for p in cell.paragraphs:
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                    run.font.size = Pt(font_size)
                    if row_index == 0:
                        run.bold = True


def add_table(doc: Document, caption: str, headers: list[str], body: list[list[Any]], font_size: int = 9) -> Any:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run(caption)
    r.bold = True
    r.font.size = Pt(11)

    table = doc.add_table(rows=1, cols=len(headers))
    for i, header in enumerate(headers):
        table.rows[0].cells[i].text = str(header)
    for row_data in body:
        cells = table.add_row().cells
        for i, value in enumerate(row_data):
            cells[i].text = str(value)
    style_table(table, font_size=font_size)
    doc.add_paragraph()
    return table


def add_note(doc: Document, title: str, text: str) -> None:
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_shading(cell, "F1F5F9")
    set_cell_margins(cell, top=160, start=190, bottom=160, end=190)
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(title + ". ")
    run.bold = True
    run.font.size = Pt(11)
    p.add_run(text)
    style_table(table, font_size=10, header_fill="F1F5F9")
    doc.add_paragraph()


def add_cover(doc: Document, attacks_count: int, experiments_count: int) -> None:
    for text in [
        "СЕВАСТОПОЛЬСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ",
        "Кафедра информационных технологий и систем",
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        run = p.add_run(text)
        run.font.size = Pt(12)
        run.bold = True
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run("ПОЯСНИТЕЛЬНЫЙ ДОКУМЕНТ")
    run.bold = True
    run.font.size = Pt(18)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run("по графикам, тепловым картам, таблицам и матрицам сайта")
    run.bold = True
    run.font.size = Pt(15)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run("Курсовая работа Ушакова В.А., вариант 14")
    doc.add_paragraph()
    add_note(
        doc,
        "Назначение документа",
        (
            "Документ объясняет все визуальные и табличные элементы приложения: где они находятся, "
            "какие данные используют, что показывают и как по ним делать выводы. В текущей базе данных "
            f"учтено {attacks_count} атак, {experiments_count} эксперимента, а также расчетные точки и матрицы."
        ),
    )
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run("Севастополь, 2026")
    doc.add_page_break()


def add_contents(doc: Document) -> None:
    add_heading(doc, "Содержание", 1)
    items = [
        "1. Как читать документ",
        "2. Обозначения и формулы",
        "3. Страница «Атаки»",
        "4. Страница конкретной атаки",
        "5. Страница «Эксперименты»",
        "6. Страница конкретного эксперимента",
        "7. Разбор каждой атаки",
        "8. Разбор каждого эксперимента",
        "9. Как использовать пояснения на защите",
    ]
    for item in items:
        p = doc.add_paragraph(item)
        p.paragraph_format.first_line_indent = Cm(0)
    doc.add_page_break()


def attack_summary(attack: dict[str, Any]) -> dict[str, Any]:
    values = [probability_at(attack, t) for t in TIME_RANGE]
    return {
        "start": values[0],
        "final": values[-1],
        "avg": sum(values) / len(values),
        "max": max(values),
        "risk": "высокий" if values[-1] >= 0.7 else "средний" if values[-1] >= 0.4 else "низкий",
    }


def experiment_summary(experiment: dict[str, Any], result_rows: list[dict[str, Any]]) -> dict[str, Any]:
    base_single = single_test(float(experiment["p_single"]), int(experiment["k"]))
    base_collab = collab_test(float(experiment["p_single"]), int(experiment["k"]), int(experiment["n"]))
    final = result_rows[-1]
    avg_single_counter = average(result_rows, "p_single_counter")
    avg_collab_counter = average(result_rows, "p_collab_counter")
    matrix_payload = json.loads(experiment["matrix_data"]) if isinstance(experiment.get("matrix_data"), str) else experiment.get("matrix_data")
    edge_count = 0
    cover = []
    if matrix_payload:
        matrix = matrix_payload.get("matrix", [])
        edge_count = sum(sum(int(cell) for cell in row) for row in matrix)
        cover = matrix_payload.get("cover", [])
    return {
        "base_single": base_single,
        "base_collab": base_collab,
        "final_attack": final["p_attack"],
        "final_fail": float(experiment["p_ai"]) * final["p_attack"],
        "final_single_counter": final["p_single_counter"],
        "final_collab_counter": final["p_collab_counter"],
        "avg_single_counter": avg_single_counter,
        "avg_collab_counter": avg_collab_counter,
        "better": "Collab" if avg_collab_counter > avg_single_counter else "Single",
        "edge_count": edge_count,
        "cover": cover,
    }


def element_rows_for_experiment(experiment: dict[str, Any], summary: dict[str, Any]) -> list[list[str]]:
    name = experiment_name(experiment)
    collab_word = "выше" if summary["avg_collab_counter"] > summary["avg_single_counter"] else "ниже"
    return [
        [
            "График P(p(t)) без противодействия",
            "Показывает, как меняется одиночная вероятность обнаружения при k=1..5.",
            (
                f"Для {name} базовая точка при текущем k={experiment['k']} равна "
                f"{fmt(summary['base_single'])}. Если линия убывает при росте k, это нормально: "
                "одиночная модель учитывает вероятность единственного успешного тестировщика."
            ),
        ],
        [
            "График P(p(t,k)) без противодействия",
            "Сравнивает коллаборационную вероятность для разных n и k.",
            (
                f"Текущая комбинация n={experiment['n']}, k={experiment['k']} дает базовое значение "
                f"{fmt(summary['base_collab'])}. График нужен, чтобы видеть, не является ли выбранная "
                "конфигурация слабой по сравнению с соседними сочетаниями n и k."
            ),
        ],
        [
            "3D-поверхность результатов эксперимента",
            "Сводит на одной поверхности A, F, S, S', C и C' по времени.",
            (
                f"К концу моделирования pA(t)={fmt(summary['final_attack'])}, а pA(отк)="
                f"{fmt(summary['final_fail'])}. Поверхность показывает, какие показатели остаются "
                "стабильными, а какие проседают из-за противодействия."
            ),
        ],
        [
            "Тепловая карта результатов эксперимента",
            "Дублирует сводную поверхность цветом, чтобы быстро найти большие и малые значения.",
            (
                "Яркие зоны соответствуют высоким вероятностям. В строках S' и C' видно, насколько "
                "обнаружение снижается на поздних шагах при росте вероятности атаки."
            ),
        ],
        [
            "График pA(t)",
            "Одна линия профиля атаки во времени.",
            (
                f"Начинается с pA(1) и заканчивается pA(17)={fmt(summary['final_attack'])}. "
                "Даже если линия одна, она задает главный внешний фактор для всех следующих графиков."
            ),
        ],
        [
            "График p(ai)*pA(t)",
            "Показывает вероятность полного отказа тестирования.",
            (
                f"При p(ai)={fmt(experiment['p_ai'], 2)} итоговый отказ на последнем шаге равен "
                f"{fmt(summary['final_fail'])}. Этот график объясняет, почему S' и C' ниже базовых S и C."
            ),
        ],
        [
            "График P(pA(t),p(t))",
            "Одиночное обнаружение с учетом противодействия.",
            (
                f"Финальное значение S'={fmt(summary['final_single_counter'])}. Линия обычно идет вниз, "
                "потому что множитель (1-pA(отк)) уменьшается при росте атаки."
            ),
        ],
        [
            "График P(pA(t),p(t,k))",
            "Коллаборационное обнаружение с учетом противодействия.",
            (
                f"Финальное значение C'={fmt(summary['final_collab_counter'])}. Среднее значение C' "
                f"{collab_word} среднего S', поэтому в этом эксперименте предпочтительнее {summary['better']}."
            ),
        ],
        [
            "График «С учетом противодействия»",
            "Сравнивает S' и C' на одном поле.",
            (
                f"Средние значения: S'={fmt(summary['avg_single_counter'])}, C'={fmt(summary['avg_collab_counter'])}. "
                "Это главный график для краткого вывода о том, какая стратегия эффективнее."
            ),
        ],
        [
            "Графики сравнения при p(t)=0.85 и p(t)=0.43",
            "Сравнивают методические режимы варианта 14.",
            (
                "Первый режим соответствует высокой вероятности одиночного обнаружения, второй - пониженной. "
                "Они нужны, чтобы показать, как меняется результат при разных исходных условиях."
            ),
        ],
        [
            "Сводная таблица сравнительного анализа",
            "Дает точные проценты по t, pA(t), высокому и низкому режиму p(t).",
            "Таблица нужна для отчета и защиты: по ней можно назвать конкретные значения, не считывая их с линии.",
        ],
        [
            "Графики Single и Collab по текущим параметрам",
            "Показывают базовую линию, скорректированную линию и pA(отк).",
            "Эти графики объясняют не только итог, но и механизм потерь: чем выше pA(отк), тем сильнее разрыв.",
        ],
        [
            "График сравнения Single и Collab для текущего эксперимента",
            "Показывает две скорректированные стратегии на одном поле.",
            (
                f"Он подтверждает вывод по средним значениям: в текущем эксперименте сильнее выглядит "
                f"{summary['better']}."
            ),
        ],
        [
            "Сводная таблица по введенным параметрам",
            "Фиксирует все расчетные колонки для каждого шага t.",
            "Это самая подробная таблица эксперимента: она нужна для проверки формул и переноса чисел в отчет.",
        ],
        [
            "Тепловая карта P(p(t,k))",
            "Показывает вероятность для сетки n=[1..8], k=[1..5].",
            "По карте быстро видно, какие пары n и k дают максимум при текущем p(t).",
        ],
        [
            "Таблица P(p(t,k))",
            "Точная числовая версия тепловой карты.",
            "Таблица нужна, когда требуется сослаться на конкретное значение вместо визуальной оценки цвета.",
        ],
        [
            "Матрица смежности",
            "Показывает структуру связей 15x15, где 1 - активная связь, 0 - отсутствие связи.",
            (
                f"В этой матрице активных связей: {summary['edge_count']}. Выбранные строки: "
                f"{', '.join(map(str, summary['cover']))}. Они записаны под матрицей и не подсвечиваются в самой таблице."
            ),
        ],
    ]


def add_general_sections(doc: Document, attacks: list[dict[str, Any]], experiments: list[dict[str, Any]]) -> None:
    assignment = current_assignment()
    add_heading(doc, "1. Как читать документ", 1)
    add_paragraph(
        doc,
        (
            "Пояснение построено в том же порядке, что и сайт: сначала общая страница атак, затем "
            "страница конкретной атаки, далее общая страница экспериментов и страница конкретного "
            "эксперимента. Такой порядок помогает понимать, откуда берется каждая величина: сначала "
            "выбирается профиль атаки, затем задаются параметры эксперимента, после чего рассчитываются "
            "вероятности обнаружения и формируется матрица смежности."
        ),
    )
    add_note(
        doc,
        "Главная логика чтения",
        (
            "Если график показывает pA(t), он описывает силу атаки. Если график показывает pA(отк), "
            "он описывает риск отказа тестирования. Если график показывает Single или Collab, он "
            "показывает эффективность обнаружения. Таблицы нужны для точных значений, а тепловые карты "
            "и 3D-поверхности - для быстрого визуального сравнения."
        ),
    )

    add_heading(doc, "2. Обозначения и формулы", 1)
    add_table(
        doc,
        "Таблица 2.1 - Основные обозначения",
        ["Обозначение", "Смысл", "Где встречается"],
        [
            ["t", "Шаг времени, t=1..17", "Почти все графики динамики"],
            ["p(t)", "Вероятность одиночного обнаружения", "Эксперименты, режимы 0.85 и 0.43"],
            ["p(ai)", "Вероятность появления/влияния атаки", "Расчет pA(отк)"],
            ["pA(t)", "Вероятность атаки или противодействия во времени", "Профили атак"],
            ["pA(отк)", "p(ai)*pA(t), вероятность полного отказа", "Графики отказа"],
            ["Single / S", "Одиночная стратегия обнаружения", "Графики эксперимента"],
            ["Collab / C", "Коллаборационная стратегия обнаружения", "Графики эксперимента"],
            ["S', C'", "Single и Collab с учетом противодействия", "Сравнительные графики"],
            ["n", "Количество узлов", "Коллаборационные расчеты"],
            ["k", "Количество тестировщиков", "Оси и таблицы P(p(t,k))"],
            ["M", "Элемент матрицы смежности", "Матрица 15x15"],
        ],
        font_size=9,
    )
    add_paragraph(
        doc,
        (
            "Для варианта 14 используются атаки вариантов "
            f"{', '.join(map(str, assignment['attack_variants']))}, а также два методических режима "
            f"p(t)>0.5: {assignment['detection_probabilities']['high']} и p(t)<0.5: "
            f"{assignment['detection_probabilities']['low']}."
        ),
    )

    add_heading(doc, "3. Страница «Атаки»", 1)
    add_table(
        doc,
        "Таблица 3.1 - Графики на общей странице атак",
        ["Элемент", "Для чего нужен", "Что на нем происходит"],
        [
            [
                "3D-поверхность профилей атак для варианта 14",
                "Показывает все линейные и экспоненциальные профили, которые входят в вариант студента.",
                (
                    "По X идет время t, по глубине - конкретный профиль L4, E4, L7, E7, L11, E11, "
                    "по высоте - pA(t). Чем выше поверхность к правому краю, тем сильнее атака к концу моделирования."
                ),
            ],
            [
                "Тепловая карта профилей атак",
                "Дает тот же сравнительный смысл, но через цвет.",
                (
                    "Строки соответствуют профилям атаки, столбцы - шагам времени. Темные ячейки означают "
                    "низкую вероятность атаки, яркие - высокую. Карта удобна, когда нужно быстро найти самый опасный профиль."
                ),
            ],
            [
                "Карточки конфигураций атак",
                "Показывают созданные записи в базе данных.",
                "На карточке видны тип атаки и параметры A, B; именно эти записи затем привязываются к экспериментам.",
            ],
        ],
        font_size=9,
    )

    add_heading(doc, "4. Страница конкретной атаки", 1)
    add_table(
        doc,
        "Таблица 4.1 - Все графики и таблицы страницы атаки",
        ["Элемент", "Назначение", "Как читать"],
        [
            [
                "Динамика выбранной атаки",
                "Описывает одну конкретную атаку pA(t).",
                "Даже одна линия важна: она задает уровень противодействия, который затем уменьшает эффективность тестирования.",
            ],
            [
                "Эталонные профили отказа",
                "Показывает справочные низкие, средние и высокие профили из методики.",
                "Нужен как шкала сравнения: можно понять, выбранная атака похожа на слабый, средний или сильный сценарий.",
            ],
            [
                "Сравнение типов атак при p(ai)=0.33",
                "Сравнивает среднее поведение линейных и экспоненциальных атак.",
                "Если одна линия выше другой, соответствующий тип атаки дает больший риск отказа при одинаковом p(ai).",
            ],
            [
                "Таблица индивидуальных вариантов",
                "Фиксирует параметры a и b для вариантов 4, 7 и 11.",
                "По ней объясняется, почему на графиках разные наклоны и разная скорость роста.",
            ],
            [
                "Линейные профили вариантов",
                "Сравнивает только линейные формулы.",
                "Линии растут почти равномерно; чем больше a, тем быстрее растет pA(t).",
            ],
            [
                "Экспоненциальные профили вариантов",
                "Сравнивает только экспоненциальные формулы.",
                "Линии могут быстро выходить на высокий уровень; форма зависит от a и b.",
            ],
            [
                "3D-поверхность выбранной атаки",
                "Показывает зависимость p(ai)*pA(t) от времени и p(ai).",
                "По ней видно, как один и тот же профиль атаки становится опаснее при большем p(ai).",
            ],
            [
                "Тепловая карта выбранной атаки",
                "Показывает p(ai)*pA(t) цветом.",
                "Она нужна для быстрой оценки: в каких сочетаниях t и p(ai) риск отказа становится высоким.",
            ],
            [
                "Таблица классификации ситуаций обнаружения отказов",
                "Дает эталонные числовые профили низкого, среднего и высокого уровней.",
                "Цветовая маркировка помогает связать числа с уровнем риска: низкий, средний, высокий.",
            ],
        ],
        font_size=8,
    )

    add_heading(doc, "5. Страница «Эксперименты»", 1)
    add_table(
        doc,
        "Таблица 5.1 - Графики на общей странице экспериментов",
        ["Элемент", "Для чего нужен", "Что на нем происходит"],
        [
            [
                "3D-поверхность P(p(t,k)) при p(t)=0.85",
                "Показывает коллаборационное обнаружение в благоприятном режиме p(t)>0.5.",
                "По X идет k, по глубине - n, по высоте - P(p(t,k)). Поверхность помогает увидеть максимум для разных n и k.",
            ],
            [
                "3D-поверхность P(p(t,k)) при p(t)=0.43",
                "Показывает ту же модель в менее благоприятном режиме p(t)<0.5.",
                "Форма поверхности меняется: при меньшем p(t) эффективные сочетания n и k смещаются.",
            ],
            [
                "Тепловая карта P(p(t,k)) при p(t)=0.85",
                "Быстро выделяет наиболее сильные зоны в режиме высокой вероятности.",
                "Самые яркие ячейки - лучшие сочетания n и k для коллаборационного обнаружения.",
            ],
            [
                "Тепловая карта P(p(t,k)) при p(t)=0.43",
                "Показывает слабые и сильные области при пониженном p(t).",
                "Ее удобно сравнивать с предыдущей картой, чтобы объяснить влияние p(t).",
            ],
            [
                "Карточки экспериментов",
                "Показывают все 24 созданных запуска.",
                "Карточка дает p(t), p(ai), n, k и тип атаки; по ней выбирают нужный детальный анализ.",
            ],
        ],
        font_size=8,
    )

    add_heading(doc, "6. Страница конкретного эксперимента", 1)
    add_table(
        doc,
        "Таблица 6.1 - Порядок чтения страницы эксперимента",
        ["Порядок", "Элемент", "Что понять"],
        [
            ["1", "Метрики производительности", "Какие p(t), p(ai), n и k используются в расчете."],
            ["2", "Базовые графики Single и Collab", "Как система работала бы без атаки."],
            ["3", "3D-поверхность и тепловая карта результатов", "Как все вероятности выглядят вместе."],
            ["4", "pA(t) и pA(отк)", "Насколько растет атака и какой отказ она создает."],
            ["5", "S' и C'", "Как атака снижает одиночное и коллаборационное обнаружение."],
            ["6", "Сравнительные графики и таблицы", "Какая стратегия лучше и на каких шагах."],
            ["7", "Тепловая карта и таблица P(p(t,k))", "Какие n и k потенциально выгоднее."],
            ["8", "Матрица смежности", "Как устроен тестовый граф и какие строки выбраны жадным алгоритмом."],
        ],
        font_size=9,
    )


def add_attack_breakdown(doc: Document, attacks: list[dict[str, Any]]) -> None:
    add_heading(doc, "7. Разбор каждой атаки", 1)
    rows_data = []
    for attack in attacks:
        summary = attack_summary(attack)
        rows_data.append(
            [
                attack["id"],
                attack_name(attack),
                attack_type_label(attack["attack_type"]),
                f"a={fmt(attack['a'])}, b={fmt(attack['b'])}",
                f"{fmt(summary['start'])} -> {fmt(summary['final'])}",
                (
                    f"Средний уровень {fmt(summary['avg'])}; итоговый риск {summary['risk']}. "
                    "Этот профиль определяет форму графика pA(t), 3D-поверхности p(ai)*pA(t) и тепловой карты атаки."
                ),
            ]
        )
    add_table(
        doc,
        "Таблица 7.1 - Индивидуальный смысл графиков по каждой атаке",
        ["ID", "Название", "Тип", "Параметры", "pA(1) -> pA(17)", "Комментарий"],
        rows_data,
        font_size=8,
    )
    add_paragraph(
        doc,
        (
            "Для каждой атаки на сайте повторяются одни и те же блоки анализа, но меняется профиль pA(t). "
            "Именно поэтому даже график с одной линией следует рассматривать отдельно: он определяет, какой "
            "уровень противодействия попадет в каждый связанный эксперимент."
        ),
    )


def add_experiment_breakdown(doc: Document, experiments: list[dict[str, Any]]) -> None:
    add_heading(doc, "8. Разбор каждого эксперимента", 1)
    add_note(
        doc,
        "Как читать раздел",
        (
            "Ниже каждый эксперимент разобран отдельно. Для каждого запуска указано, что означает каждый "
            "график, тепловая карта, таблица и матрица на его странице. Формулировки похожи, потому что "
            "структура страницы одинаковая, но численные выводы привязаны к конкретным p(t), p(ai), n, k и атаке."
        ),
    )

    for index, experiment in enumerate(experiments, start=1):
        result_rows = fetch_rows(
            "SELECT * FROM experiment_results WHERE experiment_id = ? ORDER BY t ASC",
            (experiment["id"],),
        )
        summary = experiment_summary(experiment, result_rows)
        if index > 1:
            doc.add_page_break()
        add_heading(doc, f"8.{index}. Эксперимент #{experiment['id']}: {experiment_name(experiment)}", 2)
        add_table(
            doc,
            f"Таблица 8.{index}.1 - Исходные параметры эксперимента #{experiment['id']}",
            ["Параметр", "Значение", "Пояснение"],
            [
                ["Атака", attack_name(experiment), "Профиль pA(t), который снижает вероятность обнаружения."],
                ["p(t)", fmt(experiment["p_single"], 4), "Вероятность одиночного обнаружения до противодействия."],
                ["p(ai)", fmt(experiment["p_ai"], 4), "Множитель для вероятности полного отказа."],
                ["n", experiment["n"], "Число узлов в коллаборационной модели."],
                ["k", experiment["k"], "Число тестировщиков."],
                ["Single base", fmt(summary["base_single"]), "Базовое одиночное обнаружение без атаки."],
                ["Collab base", fmt(summary["base_collab"]), "Базовое коллаборационное обнаружение без атаки."],
                ["Среднее S'", fmt(summary["avg_single_counter"]), "Среднее одиночное обнаружение с учетом атаки."],
                ["Среднее C'", fmt(summary["avg_collab_counter"]), "Среднее коллаборационное обнаружение с учетом атаки."],
                ["Выбранные строки матрицы", ", ".join(map(str, summary["cover"])), "Результат жадного покрытия."],
            ],
            font_size=8,
        )
        add_paragraph(
            doc,
            (
                f"В этом эксперименте итоговая вероятность атаки к шагу t=17 равна "
                f"{fmt(summary['final_attack'])}, а итоговая вероятность полного отказа pA(отк) равна "
                f"{fmt(summary['final_fail'])}. По средним скорректированным значениям более сильной "
                f"стратегией является {summary['better']}."
            ),
        )
        add_table(
            doc,
            f"Таблица 8.{index}.2 - Пояснение каждого графика, таблицы и матрицы эксперимента #{experiment['id']}",
            ["Элемент страницы", "Для чего нужен", "Что видно именно в этом эксперименте"],
            element_rows_for_experiment(experiment, summary),
            font_size=7,
        )


def add_final_section(doc: Document) -> None:
    add_heading(doc, "9. Как использовать пояснения на защите", 1)
    add_table(
        doc,
        "Таблица 9.1 - Быстрый сценарий объяснения",
        ["Шаг", "Что показать", "Что сказать"],
        [
            ["1", "Страница «Атаки»", "Сначала показывается, какие профили атак выбраны по варианту 14."],
            ["2", "Страница атаки", "Затем объясняется формула pA(t) и уровень риска выбранной атаки."],
            ["3", "Страница «Эксперименты»", "После этого показывается, как n и k влияют на P(p(t,k)) в двух режимах p(t)."],
            ["4", "Страница эксперимента", "Далее разбираются базовые вероятности, противодействие, сравнение Single и Collab."],
            ["5", "Матрица смежности", "В конце объясняется структура тестового графа и выбранные строки покрытия."],
        ],
        font_size=9,
    )
    add_paragraph(
        doc,
        (
            "Главный вывод по всем графикам такой: профиль атаки pA(t) задает рост противодействия, "
            "pA(отк)=p(ai)*pA(t) показывает потери тестирования, а графики Single/Collab демонстрируют, "
            "какая стратегия обнаружения устойчивее при заданных параметрах. Таблицы нужны для точных "
            "чисел, тепловые карты - для быстрого поиска сильных и слабых областей, 3D-поверхности - "
            "для наглядного сравнения нескольких параметров одновременно."
        ),
    )


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    attacks = fetch_rows("SELECT * FROM attacks ORDER BY id ASC")
    experiments = fetch_rows(
        """
        SELECT experiments.*, attacks.attack_type, attacks.a, attacks.b,
               adjacency_matrices.data AS matrix_data
        FROM experiments
        LEFT JOIN attacks ON attacks.id = experiments.attacks_id
        LEFT JOIN adjacency_matrices ON adjacency_matrices.experiment_id = experiments.id
        ORDER BY experiments.id ASC
        """
    )

    doc = setup_document()
    add_cover(doc, len(attacks), len(experiments))
    add_contents(doc)
    add_general_sections(doc, attacks, experiments)
    add_attack_breakdown(doc, attacks)
    add_experiment_breakdown(doc, experiments)
    add_final_section(doc)
    doc.save(DOCX_PATH)
    print(DOCX_PATH)


if __name__ == "__main__":
    main()
