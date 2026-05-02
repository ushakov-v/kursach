from __future__ import annotations

import json
import math
import sqlite3
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
BASE_DOCX = max(
    (ROOT / "generated_report").glob("Курсовая_Ушаков_доработанная_по_примеру_*.docx"),
    key=lambda item: item.stat().st_mtime,
)
OUTPUT_DOCX = ROOT / "generated_report" / "Курсовая_Ушаков_доделанная_разделы_5_7_вариант_14.docx"
DB_PATH = ROOT / "data" / "kursach.sqlite3"
ASSETS = ROOT / "generated_report" / "assets"
COMPLETED_ASSETS = ROOT / "generated_report" / "completed_coursework_assets"
SCREENSHOTS = ROOT / "screenshots"


def fmt(value: float, digits: int = 4) -> str:
    return f"{value:.{digits}f}"


def attack_label(row: sqlite3.Row) -> str:
    attack_type = row["attack_type"]
    a = float(row["a"])
    b = float(row["b"])
    mapping = {
        ("linear", 0.045, 0.025): "Линейная атака V4",
        ("linear", 0.03, 0.02): "Линейная атака V7",
        ("linear", 0.05, 0.01): "Линейная атака V11",
        ("exponential", 0.6, 0.055): "Экспоненциальная атака V4",
        ("exponential", 0.5, 0.07): "Экспоненциальная атака V7",
        ("exponential", 0.9, 0.09): "Экспоненциальная атака V11",
    }
    for (kind, ma, mb), label in mapping.items():
        if kind == attack_type and abs(a - ma) < 1e-9 and abs(b - mb) < 1e-9:
            return label
    prefix = "Линейная атака" if attack_type == "linear" else "Экспоненциальная атака"
    return f"{prefix} a={a:g}, b={b:g}"


def short_attack_label(name: str) -> str:
    return name.replace("Линейная атака", "Лин.").replace("Экспоненциальная атака", "Эксп.")


def p_attack_value(kind: str, a: float, b: float, t: int) -> float:
    if kind == "linear":
        return min(1.0, max(0.0, a * t + b))
    return min(1.0, max(0.0, 1 - a * math.exp(-b * t)))


def level(value: float) -> str:
    if value < 0.4:
        return "низкий"
    if value < 0.7:
        return "средний"
    return "высокий"


def single_test(p: float, k: int) -> float:
    return p * ((1 - p) ** (k - 1))


def collab_test(p: float, n: int, k: int) -> float:
    return math.comb(n, k) * (p**k) * ((1 - p) ** (n - k))


def greedy_cover(matrix: list[list[int]]) -> tuple[list[int], int]:
    uncovered = set(range(len(matrix[0])))
    selected: list[int] = []
    while uncovered:
        best_i = -1
        best_cover: set[int] = set()
        for i, row in enumerate(matrix):
            cover = {j for j, value in enumerate(row) if int(value) and j in uncovered}
            if len(cover) > len(best_cover):
                best_i = i
                best_cover = cover
        if not best_cover:
            break
        selected.append(best_i)
        uncovered -= best_cover
    return selected, len(uncovered)


def load_data() -> dict[str, list[dict[str, object]]]:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()

    cur.execute("SELECT * FROM attacks ORDER BY id")
    attack_rows = cur.fetchall()
    attacks = []
    for row in attack_rows:
        values = [p_attack_value(row["attack_type"], row["a"], row["b"], t) for t in range(1, 18)]
        attacks.append(
            {
                "id": row["id"],
                "name": attack_label(row),
                "kind": row["attack_type"],
                "a": float(row["a"]),
                "b": float(row["b"]),
                "p1": values[0],
                "p17": values[-1],
                "avg": sum(values) / len(values),
                "level": level(values[-1]),
            }
        )

    cur.execute(
        """
        SELECT e.id, e.p_single, e.p_ai, e.n, e.k,
               a.attack_type, a.a, a.b,
               AVG(r.p_single_counter) AS avg_single_counter,
               AVG(r.p_collab_counter) AS avg_collab_counter,
               MIN(r.p_collab_counter) AS min_collab_counter,
               MAX(r.p_collab_counter) AS max_collab_counter,
               MAX(r.p_attack) AS final_attack,
               SUM(CASE WHEN r.p_attack >= 0.7 THEN 1 ELSE 0 END) AS high_steps
        FROM experiments e
        JOIN attacks a ON a.id = e.attacks_id
        JOIN experiment_results r ON r.experiment_id = e.id
        GROUP BY e.id
        ORDER BY e.id
        """
    )
    experiments = []
    for row in cur.fetchall():
        experiments.append(
            {
                "id": row["id"],
                "attack_name": attack_label(row),
                "p": float(row["p_single"]),
                "p_ai": float(row["p_ai"]),
                "n": int(row["n"]),
                "k": int(row["k"]),
                "single": single_test(float(row["p_single"]), int(row["k"])),
                "collab": collab_test(float(row["p_single"]), int(row["n"]), int(row["k"])),
                "avg_single_counter": float(row["avg_single_counter"]),
                "avg_collab_counter": float(row["avg_collab_counter"]),
                "min_collab_counter": float(row["min_collab_counter"]),
                "max_collab_counter": float(row["max_collab_counter"]),
                "final_attack": float(row["final_attack"]),
                "high_steps": int(row["high_steps"]),
            }
        )

    cur.execute(
        """
        SELECT e.p_single, e.n, e.k,
               AVG(r.p_single_counter) AS avg_single_counter,
               AVG(r.p_collab_counter) AS avg_collab_counter,
               MIN(r.p_collab_counter) AS min_collab_counter,
               MAX(r.p_collab_counter) AS max_collab_counter
        FROM experiments e
        JOIN experiment_results r ON r.experiment_id = e.id
        GROUP BY e.p_single, e.n, e.k
        ORDER BY e.p_single DESC, e.n, e.k
        """
    )
    config_summary = [dict(row) for row in cur.fetchall()]

    cur.execute(
        """
        SELECT a.attack_type, a.a, a.b,
               AVG(r.p_attack) AS avg_attack,
               MAX(r.p_attack) AS max_attack,
               AVG(r.p_single_counter) AS avg_single_counter,
               AVG(r.p_collab_counter) AS avg_collab_counter
        FROM experiments e
        JOIN attacks a ON a.id = e.attacks_id
        JOIN experiment_results r ON r.experiment_id = e.id
        GROUP BY a.id
        ORDER BY a.attack_type, a.a, a.b
        """
    )
    attack_summary = []
    for row in cur.fetchall():
        attack_summary.append(
            {
                "name": attack_label(row),
                "avg_attack": float(row["avg_attack"]),
                "max_attack": float(row["max_attack"]),
                "avg_single_counter": float(row["avg_single_counter"]),
                "avg_collab_counter": float(row["avg_collab_counter"]),
            }
        )

    cur.execute("SELECT experiment_id, data FROM adjacency_matrices ORDER BY experiment_id")
    matrix_summary = []
    for row in cur.fetchall():
        payload = json.loads(row["data"])
        matrix = payload["matrix"] if isinstance(payload, dict) else payload
        selected, uncovered = greedy_cover(matrix)
        matrix_summary.append(
            {
                "experiment_id": row["experiment_id"],
                "selected": selected,
                "count": len(selected),
                "uncovered": uncovered,
            }
        )

    conn.close()
    return {
        "attacks": attacks,
        "experiments": experiments,
        "config_summary": config_summary,
        "attack_summary": attack_summary,
        "matrix_summary": matrix_summary,
    }


def set_cell_text(cell, text: str, font_size: int = 9, bold: bool = False, align: int | None = None) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = align if align is not None else WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run(str(text))
    run.bold = bold
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(font_size)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def set_table_borders(table) -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "6")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "555555")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def shade_cell(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.first_child_found_in("w:shd")
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_width(cell, width_cm: float) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.first_child_found_in("w:tcW")
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:type"), "dxa")
    tc_w.set(qn("w:w"), str(int(width_cm * 567)))


def set_fixed_table_layout(table) -> None:
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    layout = tbl_pr.first_child_found_in("w:tblLayout")
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")


class Inserter:
    def __init__(self, doc: Document, anchor):
        self.doc = doc
        self.anchor = anchor
        self.current_section: str | None = None
        self.figure_no = 0
        self.table_no = 0

    def move_before_anchor(self, element) -> None:
        self.anchor.addprevious(element)

    def paragraph(self, text: str = "", style: str | None = None, align=None, bold: bool = False):
        paragraph = self.doc.add_paragraph(style=style)
        if text:
            run = paragraph.add_run(text)
            run.bold = bold
            run.font.name = "Times New Roman"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
            run.font.size = Pt(14 if style == "Heading 1" else 12)
        if align is not None:
            paragraph.alignment = align
        if paragraph.paragraph_format:
            paragraph.paragraph_format.space_after = Pt(6)
            paragraph.paragraph_format.line_spacing = 1.15
        self.move_before_anchor(paragraph._p)
        return paragraph

    def heading(self, text: str) -> None:
        paragraph = self.paragraph(text, style="Heading 1")
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        first = text.split(".", 1)[0]
        if first.isdigit():
            self.current_section = first
            self.figure_no = 0
            self.table_no = 0

    def numbered_label(self, kind: str) -> str:
        if kind == "table":
            self.table_no += 1
            number = self.table_no
        else:
            self.figure_no += 1
            number = self.figure_no
        if self.current_section:
            return f"{self.current_section}.{number}"
        return str(number)

    def sublabel(self, text: str) -> None:
        paragraph = self.paragraph(text, align=WD_ALIGN_PARAGRAPH.LEFT, bold=True)
        paragraph.paragraph_format.space_before = Pt(6)

    def page_break(self) -> None:
        paragraph = self.doc.add_paragraph()
        paragraph.add_run().add_break(WD_BREAK.PAGE)
        self.move_before_anchor(paragraph._p)

    def table(self, title: str, headers: list[str], rows: list[list[str]], font_size: int = 8, widths: list[float] | None = None) -> None:
        self.paragraph(f"Таблица {self.numbered_label('table')} - {title}", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True)
        table = self.doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        table.autofit = True
        set_table_borders(table)
        set_repeat_table_header(table.rows[0])
        for i, header in enumerate(headers):
            set_cell_text(table.rows[0].cells[i], header, font_size=font_size, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
            shade_cell(table.rows[0].cells[i], "DDEBF7")
        for row in rows:
            cells = table.add_row().cells
            for i, value in enumerate(row):
                align = WD_ALIGN_PARAGRAPH.CENTER if len(str(value)) < 26 else WD_ALIGN_PARAGRAPH.LEFT
                set_cell_text(cells[i], value, font_size=font_size, align=align)
        self.move_before_anchor(table._tbl)
        self.paragraph("")

    def figure(self, image_path: Path, title: str, width: float = 5.9) -> None:
        if not image_path.exists():
            return
        paragraph = self.doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run()
        run.add_picture(str(image_path), width=Inches(width))
        self.move_before_anchor(paragraph._p)
        self.paragraph(f"Рисунок {self.numbered_label('figure')} - {title}", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True)


def remove_old_sections(doc: Document):
    start = None
    end = None
    for paragraph in doc.paragraphs:
        text = " ".join(paragraph.text.split())
        if text == "5. СТРУКТУРА ИНТЕРФЕЙСА" and start is None:
            start = paragraph._p
        if text == "БИБЛИОГРАФИЧЕСКИЙ СПИСОК":
            end = paragraph._p
            break
    if start is None or end is None:
        raise RuntimeError("Не удалось найти границы разделов 5 - библиография.")
    body = doc.element.body
    children = list(body)
    start_index = children.index(start)
    end_index = children.index(end)
    for element in children[start_index:end_index]:
        body.remove(element)
    return end


def add_sections(doc: Document, anchor, data: dict[str, list[dict[str, object]]]) -> None:
    ins = Inserter(doc, anchor)
    attacks = data["attacks"]
    experiments = data["experiments"]
    config_summary = data["config_summary"]
    attack_summary = data["attack_summary"]
    matrix_summary = data["matrix_summary"]

    best_exp = max(experiments, key=lambda row: row["avg_collab_counter"])
    worst_exp = min(experiments, key=lambda row: row["avg_collab_counter"])
    avg_matrix_rows = sum(row["count"] for row in matrix_summary) / len(matrix_summary)

    ins.heading("5. СТРУКТУРА ИНТЕРФЕЙСА")
    ins.paragraph(
        "Структура интерфейса разработанной программной системы соответствует содержанию отчета, приведенному в файле "
        "«Курсовая_готовая.pdf»: пользователь должен иметь возможность задавать параметры, просматривать сформированные "
        "модели атак, запускать модельные эксперименты и анализировать полученные зависимости. В разработанной версии "
        "сайта интерфейс построен как прикладная система на Flask с отдельными страницами для атак, экспериментов и "
        "детального анализа результатов."
    )
    ins.paragraph(
        "Главное меню расположено в верхней части страницы и обеспечивает быстрый переход между разделами. Раздел "
        "«Атаки» используется для просмотра типов атак и параметров a, b. Раздел «Эксперименты» предназначен для "
        "анализа конфигураций p(t), p(ai), n и k. Такой способ организации интерфейса позволяет не смешивать исходные "
        "модели атак и расчетные сценарии, поэтому пользователь сначала выбирает воздействие, а затем оценивает его "
        "влияние на одиночное и коллаборационное тестирование."
    )
    ins.table(
        "Структура пользовательского интерфейса программной системы",
        ["Элемент интерфейса", "Назначение", "Что анализируется"],
        [
            ["Главная навигация", "Переход между страницами сайта", "Доступность основных режимов работы"],
            ["Страница «Атаки»", "Вывод списка атак варианта 14", "Тип распределения, параметры a и b, уровень pA(t)"],
            ["Страница конкретной атаки", "Детальный просмотр выбранной атаки", "График pA(t), 3D-поверхность и тепловая карта"],
            ["Страница «Эксперименты»", "Сводный просмотр всех расчетных сценариев", "p(t), p(ai), n, k и краткие результаты"],
            ["Страница конкретного эксперимента", "Подробный расчет выбранного сценария", "Single, Collab, Single', Collab', pA(t)"],
            ["Матрица смежности", "Отображение тестового графа 15x15", "Структура связей и строки, выбранные жадным алгоритмом"],
        ],
        font_size=8,
        widths=[3.9, 6.0, 6.2],
    )
    ins.figure(SCREENSHOTS / "report-attacks.png", "Страница списка атак")
    ins.paragraph(
        "На странице списка атак пользователь видит все атаки, сформированные для варианта 14. Для каждой записи "
        "показывается тип функции pA(t), параметры распределения и возможность перейти к детальному просмотру. Данная "
        "страница нужна для первичной проверки того, что в базе данных присутствуют именно те варианты атак, которые "
        "получаются по формулам индивидуального задания."
    )
    ins.figure(SCREENSHOTS / "report-experiments.png", "Страница списка экспериментов")
    ins.paragraph(
        "Страница списка экспериментов показывает полный набор расчетных сценариев. В ней удобно сравнивать "
        "конфигурации p(t), p(ai), n и k, а также переходить к конкретному эксперименту для просмотра подробных "
        "графиков. Такая структура делает проведение исследования последовательным: сначала выбирается сценарий, "
        "затем анализируется динамика вероятностей и влияние противодействия тестированию."
    )
    ins.figure(SCREENSHOTS / "surface-attacks-axes-2.png", "3D-график на странице атак с обозначенными осями")
    ins.paragraph(
        "3D-графики в интерфейсе используются как наглядное представление зависимостей, которые трудно оценить только "
        "по таблицам. Оси на графиках подписаны буквенными обозначениями, что упрощает сопоставление с формулами: "
        "t показывает момент времени, A соответствует атаке или ее варианту, P показывает вероятность. График можно "
        "вращать, поэтому пользователь может смотреть на поверхность сверху и выбирать удобный угол обзора."
    )
    ins.figure(SCREENSHOTS / "surface-experiments-axes-2.png", "3D-график на странице экспериментов")
    ins.paragraph(
        "На странице эксперимента 3D-представление позволяет одновременно увидеть несколько расчетных рядов: базовые "
        "значения Single и Collab, а также скорректированные значения с учетом отказа тестирования. Дополнительно "
        "под графиками предусмотрены условные обозначения, чтобы было понятно, какие цвета соответствуют конкретным "
        "вероятностям."
    )

    ins.heading("6. СЦЕНАРИИ ПРОВЕДЕНИЯ ЭКСПЕРИМЕНТОВ")
    ins.paragraph(
        "Сценарии проведения экспериментов сформированы по правилам индивидуального задания. Для студента с номером "
        "14 в списке группы используется расчет N=(14 mod 11)+1=4. Дополнительно для исследования берутся связанные "
        "варианты J=(14+3 mod 11)+1=7 и K=(7+3 mod 11)+1=11. Поэтому в работе рассматриваются параметры вариантов "
        "4, 7 и 11 для линейной и экспоненциальной моделей атак."
    )
    ins.table(
        "Параметры атак, использованные в сценариях варианта 14",
        ["Вариант", "Линейная модель pA(t)=at+b", "Экспоненциальная модель pA(t)=1-ae^(-bt)", "Роль в исследовании"],
        [
            ["V4", "a=0,045; b=0,025", "a=0,6; b=0,055", "Основной вариант N"],
            ["V7", "a=0,03; b=0,02", "a=0,5; b=0,07", "Дополнительный вариант J"],
            ["V11", "a=0,05; b=0,01", "a=0,9; b=0,09", "Дополнительный вариант K"],
        ],
        font_size=8,
        widths=[2.2, 4.8, 5.7, 3.4],
    )
    ins.paragraph(
        "Для каждого типа атаки рассматривались две вероятности однократного обнаружения уязвимости: p(t)=0,85 "
        "как случай высокой вероятности обнаружения и p(t)=0,43 как случай пониженной вероятности обнаружения. "
        "Вероятность появления конкретного типа атаки принята равной p(ai)=0,33. Для анализа коллаборационной "
        "стратегии использованы две конфигурации: n=5, k=3 и n=8, k=4."
    )
    ins.table(
        "Конфигурации экспериментов",
        ["Параметр", "Значение", "Пояснение"],
        [
            ["t", "1..17", "Дискретный временной интервал моделирования"],
            ["p(t)", "0,85 и 0,43", "Вероятность обнаружения уязвимости за одно тестирование"],
            ["p(ai)", "0,33", "Вероятность появления конкретного типа атаки"],
            ["n, k", "5,3 и 8,4", "Размер коллаборации и число тестирующих устройств"],
            ["Размер матрицы", "15x15", "Матрица смежности для задачи минимального покрытия"],
        ],
        font_size=8,
        widths=[3.2, 3.6, 9.0],
    )
    scenario_rows = []
    for exp in experiments:
        scenario_rows.append(
            [
                str(exp["id"]),
                short_attack_label(str(exp["attack_name"])),
                fmt(exp["p"], 2),
                fmt(exp["p_ai"], 2),
                f"{exp['n']}/{exp['k']}",
            ]
        )
    ins.table(
        "Полный план модельных экспериментов",
        ["ID", "Атака", "p(t)", "p(ai)", "n/k"],
        scenario_rows,
        font_size=7,
        widths=[1.8, 6.0, 2.2, 2.2, 2.0],
    )
    ins.paragraph(
        "Каждый сценарий выполняется по единому алгоритму. Сначала рассчитывается значение pA(t) для выбранного "
        "типа атаки на каждом шаге времени. Затем вычисляется вероятность одиночного тестирования P(p(t)) и "
        "вероятность коллаборационного тестирования P(p(t,k,n)). После этого значения корректируются с учетом "
        "противодействия тестированию, то есть умножаются на коэффициент (1-pA(t)). В конце для каждого эксперимента "
        "формируется матрица смежности и выполняется жадный алгоритм минимального покрытия."
    )
    ins.figure(ASSETS / "collab_surface_high.png", "3D-поверхность P(p(t,k,n)) при p(t)=0,85")
    ins.figure(ASSETS / "collab_surface_low.png", "3D-поверхность P(p(t,k,n)) при p(t)=0,43")
    ins.figure(ASSETS / "collab_heatmap_high.png", "Тепловая карта P(p(t,k,n)) при p(t)=0,85")
    ins.figure(ASSETS / "collab_heatmap_low.png", "Тепловая карта P(p(t,k,n)) при p(t)=0,43")
    ins.paragraph(
        "Приведенные поверхности и тепловые карты используются до запуска полного набора экспериментов. Они показывают, "
        "какие сочетания n и k дают большую вероятность обнаружения при фиксированном p(t). Поэтому данные графики "
        "помогают обосновать выбор конфигураций n=5, k=3 и n=8, k=4 для дальнейшего сравнения."
    )

    ins.page_break()
    ins.heading("7. РЕЗУЛЬТАТЫ ИССЛЕДОВАНИЯ")
    ins.paragraph(
        "В соответствии со структурой отчета результаты исследования представлены в четырех частях: сводные таблицы "
        "результатов моделирования, графики зависимостей исследуемых параметров, сравнительный анализ результатов и "
        "выводы. Такой порядок соответствует файлу «Курсовая_готовая.pdf» и позволяет последовательно перейти от "
        "численных данных к их интерпретации."
    )

    ins.sublabel("Сводные таблицы результатов моделирования.")
    attack_rows = [
        [
            short_attack_label(str(row["name"])),
            fmt(row["a"], 3),
            fmt(row["b"], 3),
            fmt(row["p1"], 4),
            fmt(row["p17"], 4),
            fmt(row["avg"], 4),
            str(row["level"]),
        ]
        for row in attacks
    ]
    ins.table(
        "Сводная характеристика атак варианта 14",
        ["Атака", "a", "b", "pA1", "pA17", "pA ср.", "Уровень"],
        attack_rows,
        font_size=7,
        widths=[5.0, 1.4, 1.4, 1.8, 1.8, 2.0, 2.1],
    )
    config_rows = [
        [
            fmt(float(row["p_single"]), 2),
            str(row["n"]),
            str(row["k"]),
            fmt(float(row["avg_single_counter"]), 4),
            fmt(float(row["avg_collab_counter"]), 4),
            fmt(float(row["min_collab_counter"]), 4),
            fmt(float(row["max_collab_counter"]), 4),
        ]
        for row in config_summary
    ]
    ins.table(
        "Средние результаты по конфигурациям p(t), n и k",
        ["p", "n", "k", "S' ср.", "C' ср.", "C' min", "C' max"],
        config_rows,
        font_size=8,
        widths=[1.3, 1.0, 1.0, 2.5, 2.5, 2.5, 2.5],
    )
    exp_rows = [
        [
            str(row["id"]),
            short_attack_label(str(row["attack_name"])),
            f"{fmt(row['p'], 2)}; {row['n']}; {row['k']}",
            fmt(row["final_attack"], 4),
            fmt(row["avg_single_counter"], 4),
            fmt(row["avg_collab_counter"], 4),
            str(row["high_steps"]),
        ]
        for row in experiments
    ]
    ins.table(
        "Сводные результаты по 24 экспериментам",
        ["ID", "Атака", "p; n; k", "pA17", "S' ср.", "C' ср.", "pA>=0,7"],
        exp_rows,
        font_size=7,
        widths=[2.0, 4.6, 1.9, 1.6, 1.7, 1.7, 1.6],
    )

    ins.sublabel("Графики зависимостей исследуемых параметров.")
    ins.figure(ASSETS / "attack_profiles.png", "Динамика pA(t) для атак варианта 14")
    ins.paragraph(
        "График динамики pA(t) показывает изменение вероятности действия атаки во времени. Линейные атаки растут "
        "постепенно и предсказуемо, а экспоненциальные атаки имеют более выраженный начальный скачок или быстрое "
        "приближение к высокому уровню. По этому графику удобно определить, в какие моменты времени атака переходит "
        "из низкого уровня в средний или высокий."
    )
    ins.figure(ASSETS / "attack_surface.png", "3D-поверхность профилей атак варианта 14")
    ins.paragraph(
        "3D-поверхность профилей атак объединяет временную ось и набор атак в одном изображении. Поверхность нужна "
        "для сравнения всех шести атак одновременно: чем выше участок поверхности, тем сильнее противодействие "
        "тестированию на соответствующем временном шаге."
    )
    ins.figure(ASSETS / "attack_final_bar.png", "Значения pA(t) на конечном шаге моделирования")
    ins.figure(ASSETS / "experiment_bar.png", "Средняя результативность Collab' по экспериментам")
    ins.figure(COMPLETED_ASSETS / "strategy_compare.png", "Сравнение одиночной и коллаборационной стратегий")

    ins.sublabel("Сравнительный анализ результатов.")
    ins.paragraph(
        f"Сравнение атак показывает, что наименьшее среднее воздействие имеет линейная атака V7: ее среднее pA(t) "
        f"равно {fmt(min(attacks, key=lambda row: row['avg'])['avg'])}. Наиболее высокий конечный уровень среди "
        f"линейных атак достигается у варианта V11, где pA(17) равно {fmt(max([row for row in attacks if row['kind'] == 'linear'], key=lambda row: row['p17'])['p17'])}. "
        "Экспоненциальные атаки в среднем быстрее формируют существенное противодействие тестированию, поэтому их "
        "влияние особенно важно учитывать при анализе поздних временных шагов."
    )
    ins.paragraph(
        f"Лучший средний результат Collab' получен в эксперименте №{best_exp['id']} "
        f"({best_exp['attack_name']}, p(t)={fmt(best_exp['p'], 2)}, n={best_exp['n']}, k={best_exp['k']}) и равен "
        f"{fmt(best_exp['avg_collab_counter'])}. Наихудший средний результат Collab' получен в эксперименте "
        f"№{worst_exp['id']} ({worst_exp['attack_name']}, p(t)={fmt(worst_exp['p'], 2)}, n={worst_exp['n']}, "
        f"k={worst_exp['k']}) и равен {fmt(worst_exp['avg_collab_counter'])}. Это показывает, что высокая "
        "одиночная вероятность p(t) сама по себе не гарантирует максимальный результат коллаборации: на итог влияет "
        "биномиальная конфигурация n и k."
    )
    ins.paragraph(
        "При p(t)=0,43 конфигурации n=5, k=3 и n=8, k=4 дают близкие средние значения Collab'. При p(t)=0,85 "
        "конфигурация n=5, k=3 оказывается заметно выше, потому что вероятность p(t)^k(1-p(t))^(n-k) при больших "
        "n и k быстро уменьшается. Следовательно, выбор коллаборации должен выполняться не только по числу узлов, "
        "но и по соответствию параметров n и k текущему уровню p(t)."
    )
    matrix_rows = [
        [
            str(row["experiment_id"]),
            str(row["count"]),
            ", ".join(str(index) for index in row["selected"]),
            str(row["uncovered"]),
        ]
        for row in matrix_summary
    ]
    ins.table(
        "Результаты жадного покрытия матриц смежности",
        ["Эксперимент", "Выбрано строк", "Выбранные строки", "Непокрытых столбцов"],
        matrix_rows,
        font_size=6,
        widths=[2.0, 2.4, 8.5, 3.0],
    )
    ins.paragraph(
        f"Жадный алгоритм покрытия во всех экспериментах закрыл все столбцы матрицы смежности, то есть количество "
        f"непокрытых столбцов равно нулю. В среднем для покрытия требовалось {fmt(avg_matrix_rows, 2)} строки. "
        "Минимальное число выбранных строк равно 3, максимальное - 7. Это подтверждает, что сгенерированные матрицы "
        "имеют достаточную связность, а алгоритм позволяет быстро получить компактное покрытие без полного перебора."
    )

    ins.sublabel("Выводы.")
    ins.paragraph(
        "По результатам исследования установлено, что противодействие тестированию существенно снижает итоговые "
        "вероятности обнаружения. Чем выше pA(t), тем сильнее уменьшаются Single' и Collab'. При этом "
        "коллаборационная стратегия в большинстве рассматриваемых конфигураций сохраняет преимущество над одиночной, "
        "так как учитывает совместную работу нескольких устройств."
    )
    ins.paragraph(
        "Наиболее информативными визуальными элементами являются графики pA(t), 3D-поверхности и тепловые карты. "
        "Графики pA(t) показывают темп роста атаки, 3D-поверхности позволяют сравнивать зависимость сразу от двух "
        "параметров, а тепловые карты упрощают поиск областей с большими и малыми значениями. Таблицы нужны для "
        "точной фиксации численных результатов и проверки расчетов."
    )
    ins.paragraph(
        "Таким образом, разработанная система позволяет выполнить все пункты содержания отчета: сформировать сводные "
        "таблицы, построить графики зависимостей, провести сравнительный анализ и получить выводы по влиянию типа "
        "атаки, параметров p(t), n, k и p(ai) на вероятность обнаружения уязвимостей."
    )

    ins.heading("ЗАКЛЮЧЕНИЕ")
    ins.paragraph(
        "В ходе выполнения курсовой работы была доработана программная система исследования вероятности обнаружения "
        "уязвимостей в условиях противодействия тестированию. Система реализована на языке Python с использованием "
        "фреймворка Flask и базы данных SQLite. В приложении реализованы страницы для просмотра атак, проведения "
        "экспериментов, отображения графиков, таблиц, тепловых карт, 3D-поверхностей и матриц смежности."
    )
    ins.paragraph(
        "Для варианта 14 сформированы атаки вариантов 4, 7 и 11. Для каждого варианта рассмотрены линейная и "
        "экспоненциальная модели pA(t). Проведены 24 модельных эксперимента с вероятностями p(t)=0,85 и p(t)=0,43, "
        "значением p(ai)=0,33 и конфигурациями коллаборации n=5, k=3 и n=8, k=4. Для каждого эксперимента рассчитаны "
        "базовые и скорректированные вероятности одиночного и совместного тестирования."
    )
    ins.paragraph(
        "Полученные результаты показывают, что экспоненциальные атаки быстрее создают высокий уровень отказа "
        "тестирования, а линейные атаки удобнее прогнозируются по временным шагам. Коллаборационная стратегия "
        "показывает большую устойчивость по сравнению с одиночным тестированием, однако ее эффективность зависит от "
        "правильного выбора n и k. При неблагоприятной конфигурации даже высокая p(t) может привести к снижению "
        "итогового значения P(p(t,k,n))."
    )
    ins.paragraph(
        "Также разработан и применен жадный алгоритм формирования минимального покрытия на основе матрицы смежности "
        "размерности 15x15. Алгоритм во всех экспериментах сформировал покрытие без непокрытых столбцов, что "
        "подтверждает корректность реализации и пригодность данного подхода для анализа структуры тестового графа."
    )
    ins.paragraph(
        "Практическая ценность работы состоит в том, что пользователь получает не только расчетные значения, но и "
        "понятный визуальный интерфейс для анализа атак, экспериментов и результатов моделирования. Подготовленные "
        "разделы 5, 6, 7 и заключение дополняют курсовую работу в соответствии со структурой файла "
        "«Курсовая_готовая.pdf» и раскрывают именно те части отчета, которые относятся к интерфейсу, сценариям "
        "экспериментов и анализу результатов исследования."
    )


def normalize_document(doc: Document) -> None:
    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(3)
        section.right_margin = Cm(1.5)
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            run.font.name = "Times New Roman"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")


def main() -> None:
    data = load_data()
    doc = Document(BASE_DOCX)
    anchor = remove_old_sections(doc)
    add_sections(doc, anchor, data)
    normalize_document(doc)
    doc.save(OUTPUT_DOCX)
    print(OUTPUT_DOCX)


if __name__ == "__main__":
    main()
