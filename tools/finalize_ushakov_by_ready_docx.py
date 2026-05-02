from __future__ import annotations

import json
import math
import sqlite3
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
WORKSPACE = ROOT.parent
SOURCE_DOCX = WORKSPACE / "Курсовая Ушаков.docx"
OUTPUT_DOCX = ROOT / "generated_report" / "Курсовая_Ушаков_по_Курсовая_готовая_docx_вариант_14.docx"
DB_PATH = ROOT / "data" / "kursach.sqlite3"
SCREENSHOTS = ROOT / "screenshots"
ASSETS = ROOT / "generated_report" / "assets"
VISUAL_ASSETS = ROOT / "generated_report" / "visual_prose_assets"


def fmt(value: float, digits: int = 4) -> str:
    return f"{value:.{digits}f}".replace(".", ",")


def attack_name(kind: str, a: float, b: float) -> str:
    mapping = {
        ("linear", 0.045, 0.025): "Линейная атака V4",
        ("linear", 0.03, 0.02): "Линейная атака V7",
        ("linear", 0.05, 0.01): "Линейная атака V11",
        ("exponential", 0.6, 0.055): "Экспоненциальная атака V4",
        ("exponential", 0.5, 0.07): "Экспоненциальная атака V7",
        ("exponential", 0.9, 0.09): "Экспоненциальная атака V11",
    }
    for (m_kind, m_a, m_b), label in mapping.items():
        if kind == m_kind and abs(a - m_a) < 1e-9 and abs(b - m_b) < 1e-9:
            return label
    return ("Линейная атака" if kind == "linear" else "Экспоненциальная атака") + f" a={a:g}, b={b:g}"


def short_name(name: str) -> str:
    return name.replace("Линейная атака", "Лин.").replace("Экспоненциальная атака", "Эксп.")


def p_attack(kind: str, a: float, b: float, t: int) -> float:
    if kind == "linear":
        return min(1.0, max(0.0, a * t + b))
    return min(1.0, max(0.0, 1 - a * math.exp(-b * t)))


def level(value: float) -> str:
    if value < 0.4:
        return "низкий"
    if value < 0.7:
        return "средний"
    return "высокий"


def classification_rows(item: dict, p_ai: float = 0.33) -> list[list[str]]:
    rows: list[list[str]] = []
    for t in range(1, 18):
        pa = p_attack(item["kind"], item["a"], item["b"], t)
        weighted = p_ai * pa
        rows.append([str(t), fmt(pa), fmt(weighted), level(pa)])
    return rows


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


def load_data() -> tuple[list[dict], dict[int, list[dict]], dict[int, dict]]:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM attacks ORDER BY id")
    attacks = []
    for row in cur.fetchall():
        values = [p_attack(row["attack_type"], row["a"], row["b"], t) for t in range(1, 18)]
        attacks.append(
            {
                "id": row["id"],
                "kind": row["attack_type"],
                "a": float(row["a"]),
                "b": float(row["b"]),
                "name": attack_name(row["attack_type"], row["a"], row["b"]),
                "p1": values[0],
                "p17": values[-1],
                "avg": sum(values) / len(values),
                "max": max(values),
                "level": level(values[-1]),
            }
        )

    cur.execute(
        """
        SELECT e.id, e.attacks_id, e.p_single, e.p_ai, e.n, e.k,
               AVG(r.p_single_counter) AS avg_single_counter,
               AVG(r.p_collab_counter) AS avg_collab_counter,
               MIN(r.p_collab_counter) AS min_collab_counter,
               MAX(r.p_collab_counter) AS max_collab_counter,
               MAX(r.p_attack) AS final_attack
        FROM experiments e
        JOIN experiment_results r ON r.experiment_id = e.id
        GROUP BY e.id
        ORDER BY e.id
        """
    )
    experiments: dict[int, list[dict]] = {}
    for row in cur.fetchall():
        experiments.setdefault(row["attacks_id"], []).append(
            {
                "id": row["id"],
                "p": float(row["p_single"]),
                "p_ai": float(row["p_ai"]),
                "n": int(row["n"]),
                "k": int(row["k"]),
                "avg_s": float(row["avg_single_counter"]),
                "avg_c": float(row["avg_collab_counter"]),
                "min_c": float(row["min_collab_counter"]),
                "max_c": float(row["max_collab_counter"]),
                "final_attack": float(row["final_attack"]),
            }
        )
    cur.execute("SELECT experiment_id, data FROM adjacency_matrices ORDER BY experiment_id")
    matrices: dict[int, dict] = {}
    for row in cur.fetchall():
        payload = json.loads(row["data"])
        matrix = payload["matrix"] if isinstance(payload, dict) and "matrix" in payload else payload
        selected, uncovered = greedy_cover(matrix)
        matrices[int(row["experiment_id"])] = {
            "matrix": matrix,
            "selected": selected,
            "uncovered": uncovered,
        }

    conn.close()

    order = {
        "Линейная атака V4": 1,
        "Экспоненциальная атака V4": 2,
        "Линейная атака V7": 3,
        "Экспоненциальная атака V7": 4,
        "Линейная атака V11": 5,
        "Экспоненциальная атака V11": 6,
    }
    attacks.sort(key=lambda item: order.get(item["name"], 99))
    return attacks, experiments, matrices


def set_font(run, size: int = 14, bold: bool = False) -> None:
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold


def set_cell(cell, text: str, size: int = 10, bold: bool = False, center: bool = True) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run(str(text))
    set_font(run, size=size, bold=bold)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def shade(cell, fill: str = "DDEBF7") -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.first_child_found_in("w:shd")
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_borders = tbl_pr.first_child_found_in("w:tblBorders")
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        elem = tbl_borders.find(qn(f"w:{edge}"))
        if elem is None:
            elem = OxmlElement(f"w:{edge}")
            tbl_borders.append(elem)
        elem.set(qn("w:val"), "single")
        elem.set(qn("w:sz"), "6")
        elem.set(qn("w:space"), "0")
        elem.set(qn("w:color"), "555555")


class Writer:
    def __init__(self, doc: Document, anchor):
        self.doc = doc
        self.anchor = anchor
        self.figure = 1

    def before(self, element) -> None:
        self.anchor.addprevious(element)

    def page_break(self) -> None:
        p = self.doc.add_paragraph()
        p.add_run().add_break(WD_BREAK.PAGE)
        self.before(p._p)

    def paragraph(self, text: str = "", style: str = "Body Text", bold: bool = False, align=None):
        p = self.doc.add_paragraph(style=style if style in [s.name for s in self.doc.styles] else None)
        if text:
            run = p.add_run(text)
            set_font(run, size=14 if style == "Heading 1" else 12, bold=bold)
        if align is not None:
            p.alignment = align
        p.paragraph_format.first_line_indent = Inches(0.49) if style != "Heading 1" else None
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(6)
        self.before(p._p)
        return p

    def heading(self, text: str) -> None:
        p = self.paragraph(text, style="Heading 1", align=WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.first_line_indent = None

    def list_item(self, text: str) -> None:
        self.paragraph(text, style="List Paragraph")

    def caption(self, text: str) -> None:
        self.paragraph(text, style="Body Text", align=WD_ALIGN_PARAGRAPH.CENTER)

    def image(self, path: Path, caption: str, width: float = 5.8) -> None:
        if not path.exists():
            return
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(str(path), width=Inches(width))
        self.before(p._p)
        self.caption(caption)

    def table(self, caption: str, headers: list[str], rows: list[list[str]], font_size: int = 9) -> None:
        self.caption(caption)
        table = self.doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        table.autofit = True
        borders(table)
        for i, header in enumerate(headers):
            set_cell(table.rows[0].cells[i], header, size=font_size, bold=True)
            shade(table.rows[0].cells[i])
        for row in rows:
            cells = table.add_row().cells
            for i, value in enumerate(row):
                set_cell(cells[i], value, size=font_size, center=len(str(value)) < 25)
        self.before(table._tbl)
        self.paragraph("")

    def matrix_table(self, caption: str, matrix: list[list[int]], font_size: int = 5) -> None:
        headers = ["X\\Y"] + [str(i) for i in range(len(matrix[0]))]
        self.caption(caption)
        table = self.doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        table.autofit = True
        borders(table)
        for i, header in enumerate(headers):
            set_cell(table.rows[0].cells[i], header, size=font_size, bold=True)
            shade(table.rows[0].cells[i])
        for row_index, row in enumerate(matrix):
            cells = table.add_row().cells
            set_cell(cells[0], str(row_index), size=font_size, bold=True)
            shade(cells[0])
            for col_index, value in enumerate(row, start=1):
                set_cell(cells[col_index], str(value), size=font_size)
        self.before(table._tbl)
        self.paragraph("")


def remove_old_conclusion(doc: Document):
    start = None
    end = None
    for paragraph in doc.paragraphs:
        text = " ".join(paragraph.text.split()).upper()
        if text == "ЗАКЛЮЧЕНИЕ" and start is None:
            start = paragraph._p
        if text == "БИБЛИОГРАФИЧЕСКИЙ СПИСОК":
            end = paragraph._p
            break
    if start is None or end is None:
        raise RuntimeError("Не удалось найти заключение и библиографический список.")
    body = doc.element.body
    children = list(body)
    for elem in children[children.index(start) : children.index(end)]:
        body.remove(elem)
    return end


def add_ready_docx_sections(doc: Document, anchor, attacks: list[dict], experiments: dict[int, list[dict]], matrices: dict[int, dict]) -> None:
    w = Writer(doc, anchor)

    w.heading("СТРУКТУРА ИНТЕРФЕЙСА")
    w.paragraph(
        "В этой главе представлены основные элементы интерфейса разработанного сайта и поясняется их функциональное назначение. "
        "Структура раздела выполнена по образцу файла «Курсовая_готовая.docx»: сначала описываются основные представления, "
        "затем приводятся рисунки страниц и объясняется, какие действия пользователь выполняет в каждом окне."
    )
    w.paragraph(
        "Интерфейс построен на основе Flask-шаблонов, расположенных в каталоге templates. Каждое представление отвечает "
        "за отдельный этап работы пользователя: просмотр моделей атак, анализ параметров экспериментов, переход к "
        "детальным расчетам, просмотр графиков, таблиц и матриц смежности."
    )
    w.paragraph(
        "Представление attacks/index отвечает за отображение списка доступных моделей атак и управление ими. На странице "
        "показаны атаки, сформированные для варианта 14: линейные и экспоненциальные модели вариантов V4, V7 и V11. "
        "Для каждой записи выводятся тип атаки, параметры a и b, а также переход к детальному анализу."
    )
    w.image(SCREENSHOTS / "report-attacks.png", "Рисунок 5.1 - Страница attacks/index")
    w.paragraph(
        "Представление experiments/index отображает полный набор сценариев моделирования. На этой странице пользователь "
        "видит параметры p(t), p(ai), n и k. Такой интерфейс позволяет быстро сравнить конфигурации и выбрать нужный "
        "эксперимент для подробного просмотра."
    )
    w.image(SCREENSHOTS / "report-experiments.png", "Рисунок 5.2 – Страница experiments/index")
    w.paragraph(
        "Представление attack_detail используется для анализа отдельной атаки. В нём выводится динамика pA(t), графики "
        "и условные обозначения. Благодаря этому пользователь может оценить, насколько быстро растет вероятность "
        "противодействия тестированию."
    )
    w.image(SCREENSHOTS / "report-attack_detail.png", "Рисунок 5.3 – Страница детального просмотра атаки")
    w.paragraph(
        "Представление experiment_detail показывает результаты конкретного эксперимента. В нём отображаются базовые "
        "и скорректированные вероятности одиночного и коллаборационного тестирования, таблицы значений, тепловые карты "
        "и матрица смежности."
    )
    w.image(SCREENSHOTS / "report-experiment_detail.png", "Рисунок 5.4 – Страница детального просмотра эксперимента")
    w.paragraph(
        "Дополнительно в интерфейсе используются 3D-графики. Они позволяют наглядно оценивать зависимость результата "
        "от нескольких параметров одновременно. Пользователь может вращать поверхность и смотреть на нее сверху, что "
        "упрощает анализ областей с высокими и низкими значениями вероятности."
    )
    w.image(SCREENSHOTS / "surface-attacks-axes-2.png", "Рисунок 5.5 – 3D-график профилей атак")
    w.image(SCREENSHOTS / "surface-experiments-axes-2.png", "Рисунок 5.6 – 3D-график результатов эксперимента")

    w.page_break()
    w.heading("СЦЕНАРИИ ПРОВЕДЕНИЯ ЭКСПЕРИМЕНТОВ")
    w.paragraph(
        "Для проведения модельных экспериментов были разработаны сценарии, учитывающие влияние параметров атак, "
        "вероятности их появления, вероятности однократного обнаружения и параметров коллаборационного тестирования. "
        "Структура данного раздела соответствует файлу «Курсовая_готовая.docx»: сначала приводятся исходные данные, "
        "затем описывается последовательность вычислений."
    )
    w.paragraph(
        "Индивидуальный вариант определяется номером студента в списке группы. Для студента с номером 14 основной "
        "вариант равен N=(14 mod 11)+1=4. Для расширенного сравнения также используются связанные варианты V7 и V11. "
        "В результате исследуются шесть атак: три линейные и три экспоненциальные."
    )
    attack_rows = []
    for item in attacks:
        model = "pA(t)=at+b" if item["kind"] == "linear" else "pA(t)=1-aexp(-bt)"
        attack_rows.append([short_name(item["name"]), "линейная" if item["kind"] == "linear" else "экспоненциальная", fmt(item["a"], 3), fmt(item["b"], 3), model])
    w.table("Таблица 6.1 – Исходные данные", ["Обозначение", "Тип атаки", "a", "b", "Функция"], attack_rows)
    w.paragraph("Каждый тип атаки моделируется с использованием одной из следующих вероятностных функций отказа:")
    w.list_item("Линейная модель: pA(t)=at+b;")
    w.list_item("Экспоненциальная модель: pA(t)=1-aexp(-bt).")
    w.paragraph(
        "Вероятность появления каждого типа атаки фиксирована и равна p(ai)=0,33. Для проверки влияния качества "
        "однократного тестирования рассматриваются два режима: высокая вероятность обнаружения p(t)=0,85 и низкая "
        "вероятность обнаружения p(t)=0,43."
    )
    w.paragraph(
        "Коллаборационное тестирование предполагает участие нескольких тестирующих устройств. В работе используются "
        "две конфигурации: n=5, k=3 и n=8, k=4, где n — общее количество устройств, а k — число устройств, участвующих "
        "в проверке."
    )
    w.paragraph("Эксперименты проводились в следующей последовательности:")
    w.list_item("для каждого типа атаки формируются значения функции pA(t) в диапазоне t=[1;17];")
    w.list_item("для каждого временного шага вычисляется вероятность одиночного тестирования P(p(t));")
    w.list_item("для выбранных значений n и k рассчитывается вероятность коллаборационного тестирования P(p(t,k,n));")
    w.list_item("полученные значения корректируются с учетом противодействия тестированию через множитель (1-pA(t));")
    w.list_item("для каждого сценария формируется матрица смежности 15x15 и применяется жадный алгоритм покрытия.")
    w.image(VISUAL_ASSETS / "detect_surface_high.png", "Рисунок 6.1 – Поверхность P(p(t,k,n)) при p(t)=0,85")
    w.image(VISUAL_ASSETS / "detect_surface_low.png", "Рисунок 6.2 – Поверхность P(p(t,k,n)) при p(t)=0,43")

    w.page_break()
    w.heading("РЕЗУЛЬТАТЫ ИССЛЕДОВАНИЯ")
    w.paragraph(
        "В данном разделе приведены результаты исследования по шести основным моделям атак. Для каждой атаки "
        "рассматривается изменение вероятности pA(t), влияние противодействия на Single' и Collab', а также визуальная "
        "интерпретация результатов с помощью графиков."
    )

    fig_no = 1
    for number, item in enumerate(attacks, 1):
        exp_set = experiments.get(item["id"], [])
        best = max(exp_set, key=lambda exp: exp["avg_c"])
        worst = min(exp_set, key=lambda exp: exp["avg_c"])
        intensity = "линейного" if item["kind"] == "linear" else "экспоненциального"
        w.paragraph(
            f"Эксперимент {number}. {item['name']}.",
            bold=True,
        )
        w.paragraph(
            f"В данном сценарии моделируется поведение системы в условиях атаки {intensity} типа с параметрами "
            f"a={fmt(item['a'], 3)}, b={fmt(item['b'], 3)}. Моделирование проводится на интервале из 17 временных "
            f"шагов. На первом шаге значение pA(t) равно {fmt(item['p1'])}, а к последнему шагу достигает "
            f"{fmt(item['p17'])}, что соответствует уровню «{item['level']}»."
        )
        line_path = VISUAL_ASSETS / f"attack_{item['id']}_line.png"
        surface_path = VISUAL_ASSETS / f"attack_{item['id']}_surface.png"
        w.image(line_path, f"Рисунок 7.{fig_no} – Динамика вероятности атаки для модели «{item['name']}»")
        fig_no += 1
        w.paragraph(
            f"По результатам расчетов лучший средний показатель Collab' для данной атаки получен при "
            f"p(t)={fmt(best['p'], 2)}, n={best['n']}, k={best['k']} и равен {fmt(best['avg_c'])}. "
            f"Минимальный средний показатель Collab' наблюдается при p(t)={fmt(worst['p'], 2)}, "
            f"n={worst['n']}, k={worst['k']} и равен {fmt(worst['avg_c'])}. Это показывает, что на результат "
            "влияет не только тип атаки, но и выбранная конфигурация коллаборационного тестирования."
        )
        w.image(surface_path, f"Рисунок 7.{fig_no} – 3D-поверхность p(ai)·pA(t) для модели «{item['name']}»")
        fig_no += 1
        w.table(
            f"Таблица 7.{number} – Классификация ситуаций обнаружения отказов для модели «{item['name']}»",
            ["t", "pA(t)", "p(ai)·pA(t)", "Уровень"],
            classification_rows(item),
            font_size=8,
        )
        heatmap_path = VISUAL_ASSETS / f"attack_{item['id']}_heatmap.png"
        w.image(heatmap_path, f"Рисунок 7.{fig_no} – Тепловая карта p(ai)·pA(t) для модели «{item['name']}»")
        fig_no += 1

    summary_rows = []
    for item in attacks:
        exp_set = experiments.get(item["id"], [])
        avg_c = sum(exp["avg_c"] for exp in exp_set) / len(exp_set)
        avg_s = sum(exp["avg_s"] for exp in exp_set) / len(exp_set)
        summary_rows.append(
            [
                short_name(item["name"]),
                fmt(item["p1"]),
                fmt(item["p17"]),
                fmt(item["avg"]),
                fmt(avg_s),
                fmt(avg_c),
                item["level"],
            ]
        )
    w.table(
        "Таблица 7.7 – Сводная классификация вероятности атак при различных типах и параметрах",
        ["Атака", "pA(1)", "pA(17)", "Среднее pA(t)", "Среднее Single'", "Среднее Collab'", "Уровень"],
        summary_rows,
        font_size=8,
    )
    w.paragraph(
        "При сравнении линейных и экспоненциальных атак видно, что экспоненциальные модели быстрее формируют высокий "
        "уровень противодействия тестированию. Линейные сценарии растут более равномерно, поэтому их влияние легче "
        "прогнозировать по временным шагам. Наиболее устойчивые результаты получаются в тех конфигурациях, где "
        "значение p(t), n и k согласованы между собой."
    )
    w.image(ASSETS / "attack_profiles.png", f"Рисунок 7.{fig_no} – Динамика вероятности атаки во времени при различных типах и параметрах")
    fig_no += 1
    w.paragraph(
        "Обобщающий график динамики pA(t) показывает поведение всех шести атак варианта 14. Он показывает, что конечные значения "
        "pA(t) для большинства атак переходят в средний или высокий уровень. Следовательно, при длительном "
        "моделировании противодействие тестированию становится существенным фактором, который необходимо учитывать "
        "при оценке вероятности обнаружения уязвимостей."
    )

    w.page_break()
    w.paragraph("Матрицы смежности и результаты жадного покрытия.", bold=True)
    w.paragraph(
        "Для каждого эксперимента была сформирована матрица смежности M(X,Y) размерности 15x15. Значение 1 означает "
        "наличие связи между соответствующими вершинами X и Y, значение 0 означает отсутствие связи. После построения "
        "матрицы применялся жадный алгоритм покрытия: на каждом шаге выбиралась строка, закрывающая максимальное "
        "количество ещё не покрытых столбцов."
    )
    matrix_table_no = 8
    matrix_count = 0
    total_matrices = sum(1 for item in attacks for exp in experiments.get(item["id"], []) if exp["id"] in matrices)
    for item in attacks:
        w.paragraph(f"Матрицы смежности для модели «{item['name']}».", bold=True)
        for exp in sorted(experiments.get(item["id"], []), key=lambda row: row["id"]):
            matrix_info = matrices.get(exp["id"])
            if not matrix_info:
                continue
            w.matrix_table(
                f"Таблица 7.{matrix_table_no} – Матрица смежности эксперимента №{exp['id']} ({short_name(item['name'])}, p(t)={fmt(exp['p'], 2)}, n={exp['n']}, k={exp['k']})",
                matrix_info["matrix"],
                font_size=5,
            )
            w.paragraph(
                "Выбранные строки покрытия: "
                + ", ".join(str(index) for index in matrix_info["selected"])
                + f". Непокрытых столбцов: {matrix_info['uncovered']}."
            )
            matrix_table_no += 1
            matrix_count += 1
            if matrix_count % 3 == 0 and matrix_count < total_matrices:
                w.page_break()

    w.page_break()
    w.heading("ЗАКЛЮЧЕНИЕ")
    w.paragraph(
        "В ходе выполнения курсовой работы была доработана программная система, реализующая моделирование атак на "
        "информационно-измерительные сети и оценку эффективности их обнаружения. Система позволяет исследовать "
        "влияние параметров атак, вероятности появления атак, одиночной и коллаборационной стратегий тестирования "
        "на итоговую вероятность обнаружения уязвимостей."
    )
    w.paragraph(
        "Проведенные эксперименты продемонстрировали зависимость эффективности обнаружения от типа атаки, ее параметров "
        "и выбранной конфигурации тестирования. Экспоненциальные атаки показали более быстрый рост вероятности pA(t), "
        "что требует более оперативного реагирования системы защиты. Линейные атаки изменяются равномернее, поэтому "
        "их влияние проще анализировать по временным шагам."
    )
    w.paragraph(
        "Коллаборационное тестирование продемонстрировало преимущество перед одиночным в большинстве рассмотренных "
        "сценариев, однако эффективность Collab' зависит от правильного выбора n и k. При неблагоприятной комбинации "
        "параметров итоговая вероятность может снижаться даже при высокой p(t), что подтверждает необходимость "
        "модельного анализа перед выбором стратегии тестирования."
    )
    w.paragraph(
        "Разработанный интерфейс сайта позволяет просматривать атаки, запускать эксперименты, анализировать таблицы, "
        "графики, тепловые карты, 3D-поверхности и матрицы смежности. Таким образом, доработанная курсовая работа "
        "соответствует структуре файла «Курсовая_готовая.docx» и содержит расширенное описание интерфейса, сценариев "
        "проведения экспериментов, результатов исследования и итоговых выводов."
    )


def normalize_fonts(doc: Document) -> None:
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            set_font(run, size=14 if "Heading" in paragraph.style.name else 12, bold=run.bold)


def main() -> None:
    attacks, experiments, matrices = load_data()
    doc = Document(SOURCE_DOCX)
    anchor = remove_old_conclusion(doc)
    add_ready_docx_sections(doc, anchor, attacks, experiments, matrices)
    normalize_fonts(doc)
    doc.save(OUTPUT_DOCX)
    print(OUTPUT_DOCX)


if __name__ == "__main__":
    main()
