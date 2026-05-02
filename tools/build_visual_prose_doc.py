from __future__ import annotations

import json
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE_DIR / "tools"))

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw

from build_ushakov_expanded_report import (
    CHART_COLORS,
    draw_heatmap,
    draw_surface_chart,
    font,
    hex_to_rgb,
)
from build_visual_explanation_doc import (
    ATTACK_VARIANTS,
    SINGLE_DETECTION_VARIANTS,
    STUDENT_INDEX,
    TIME_RANGE,
    attack_name,
    attack_type_label,
    average,
    clamp,
    collab_test,
    current_assignment,
    experiment_name,
    fetch_rows,
    fmt,
    probability_at,
    short_number,
    single_test,
)


OUT_DIR = BASE_DIR / "generated_report"
ASSET_DIR = OUT_DIR / "visual_prose_assets"
DOCX_PATH = OUT_DIR / "Пояснение_визуальных_элементов_с_графиками_Ушаков_вариант_14.docx"


@dataclass
class Series:
    name: str
    data: list[tuple[float, float]]
    color: str


ATTACK_PROFILES = [
    {"key": "lin_n", "name": "Лин_Н", "attack_type": "linear", "a": 0.03, "b": 0.01},
    {"key": "lin_s", "name": "Лин_С", "attack_type": "linear", "a": 0.045, "b": 0.025},
    {"key": "lin_v", "name": "Лин_В", "attack_type": "linear", "a": 0.06, "b": 0.03},
    {"key": "exp_n", "name": "Exp_Н", "attack_type": "exponential", "a": 0.9, "b": 0.04},
    {"key": "exp_s", "name": "Exp_С", "attack_type": "exponential", "a": 0.7, "b": 0.07},
    {"key": "exp_v", "name": "Exp_В", "attack_type": "exponential", "a": 0.5, "b": 0.15},
]


def ensure_dirs() -> None:
    OUT_DIR.mkdir(exist_ok=True)
    ASSET_DIR.mkdir(exist_ok=True)


def profile_probability(profile: dict[str, Any], t: int) -> float:
    if profile["attack_type"] == "linear":
        return clamp(float(profile["a"]) * t + float(profile["b"]))
    import math

    return clamp(1 - float(profile["a"]) * math.exp(-float(profile["b"]) * t))


def with_counteraction(probability: float, p_fail: float) -> float:
    return (1 - clamp(p_fail)) * probability


def line_chart(
    path: Path,
    title: str,
    datasets: list[Series],
    x_label: str = "t",
    y_label: str = "P",
    y_min: float | None = None,
    y_max: float | None = None,
    width: int = 1400,
    height: int = 760,
) -> None:
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = font(25, True)
    label_font = font(17)
    tick_font = font(14)
    legend_font = font(14)
    plot = (112, 105, width - 60, height - 95)
    points = [point for ds in datasets for point in ds.data]
    x_values = [point[0] for point in points]
    y_values = [point[1] for point in points]
    x_min, x_max = min(x_values), max(x_values)
    y_min = min(y_values) if y_min is None else y_min
    y_max = max(y_values) if y_max is None else y_max
    if abs(y_max - y_min) < 1e-9:
        y_max = y_min + 0.1
    padding = max((y_max - y_min) * 0.08, 0.005)
    y_min = max(0, y_min - padding)
    y_max = min(1, y_max + padding)
    if y_max - y_min < 0.1:
        y_max = min(1, y_min + 0.1)

    def px(x: float, y: float) -> tuple[int, int]:
        x0, y0, x1, y1 = plot
        return (
            round(x0 + (x - x_min) / (x_max - x_min or 1) * (x1 - x0)),
            round(y1 - (y - y_min) / (y_max - y_min or 1) * (y1 - y0)),
        )

    draw.text((90, 35), title, fill="#0f172a", font=title_font)
    for i in range(6):
        value = y_min + (y_max - y_min) * i / 5
        _, py = px(x_min, value)
        draw.line((plot[0], py, plot[2], py), fill="#dbe3ee", width=1)
        draw.text((48, py - 9), f"{value:.2f}", fill="#475569", font=tick_font)
    for x in range(int(x_min), int(x_max) + 1, max(1, int((x_max - x_min) // 8 or 1))):
        tx, _ = px(x, y_min)
        draw.text((tx - 8, plot[3] + 18), str(x), fill="#475569", font=tick_font)
    draw.line((plot[0], plot[1], plot[0], plot[3], plot[2], plot[3]), fill="#94a3b8", width=2)
    draw.text(((plot[0] + plot[2]) // 2, height - 45), x_label, fill="#334155", font=label_font, anchor="mm")
    draw.text((25, (plot[1] + plot[3]) // 2), y_label, fill="#334155", font=label_font, anchor="mm")

    legend_x, legend_y = 90, 72
    for ds in datasets:
        color = hex_to_rgb(ds.color)
        draw.line((legend_x, legend_y + 8, legend_x + 25, legend_y + 8), fill=color, width=5)
        draw.text((legend_x + 34, legend_y - 3), ds.name, fill="#334155", font=legend_font)
        legend_x += 34 + int(draw.textlength(ds.name, font=legend_font)) + 25
        if legend_x > width - 260:
            legend_x, legend_y = 90, legend_y + 26
    for ds in datasets:
        color = hex_to_rgb(ds.color)
        coords = [px(x, y) for x, y in ds.data]
        if len(coords) > 1:
            draw.line(coords, fill=color, width=4)
        for x, y in coords:
            draw.ellipse((x - 3, y - 3, x + 3, y + 3), fill=color)
    img.save(path)


def setup_document() -> Document:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(1.5)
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


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading(text, level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT


def add_plain(doc: Document, text: str, indent: bool = True) -> None:
    p = doc.add_paragraph(text)
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)


def add_title_after_object(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(title)
    run.bold = True
    run.font.size = Pt(12)


def add_image_object(doc: Document, image_path: Path, title: str, description: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run().add_picture(str(image_path), width=Inches(6.3))
    add_title_after_object(doc, title)
    add_plain(doc, description)


def set_cell_shading(cell: Any, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell: Any, top: int = 80, start: int = 80, bottom: int = 80, end: int = 80) -> None:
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


def style_table(table: Any, font_size: int = 8, header_fill: str = "EAF2F8") -> None:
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
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.first_line_indent = Cm(0)
                paragraph.paragraph_format.space_after = Pt(0)
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                    run.font.size = Pt(font_size)
                    if row_index == 0:
                        run.bold = True


def add_table_object(
    doc: Document,
    headers: list[str],
    body: list[list[Any]],
    title: str,
    description: str,
    font_size: int = 8,
) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    for index, header in enumerate(headers):
        table.rows[0].cells[index].text = str(header)
    for row_data in body:
        cells = table.add_row().cells
        for index, value in enumerate(row_data):
            cells[index].text = str(value)
    style_table(table, font_size=font_size)
    add_title_after_object(doc, title)
    add_plain(doc, description)


def add_cover(doc: Document, attacks_count: int, experiments_count: int) -> None:
    for text in [
        "СЕВАСТОПОЛЬСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ",
        "Кафедра информационных технологий и систем",
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        run = p.add_run(text)
        run.bold = True
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run("ПОЯСНЕНИЕ ВИЗУАЛЬНЫХ ЭЛЕМЕНТОВ САЙТА")
    run.bold = True
    run.font.size = Pt(18)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run("График/таблица/матрица -> название -> текстовое объяснение")
    add_plain(
        doc,
        (
            f"Документ создан для курсовой Ушакова В.А., вариант {STUDENT_INDEX}. "
            f"В текущей базе сайта: {attacks_count} атак и {experiments_count} эксперимента. "
            "Каждый визуальный элемент сначала выводится в документе, а затем объясняется обычным текстом."
        ),
        indent=False,
    )
    doc.add_paragraph()
    p = doc.add_paragraph("Севастополь, 2026")
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.first_line_indent = Cm(0)
    doc.add_page_break()


def values_for_attack(attack: dict[str, Any]) -> list[tuple[int, float]]:
    return [(t, probability_at(attack, t)) for t in TIME_RANGE]


def attack_surface_values(attack: dict[str, Any]) -> tuple[list[list[float]], list[str]]:
    p_ai_values = [0.10, 0.33, 0.66, 1.00]
    return [[clamp(p_ai * probability_at(attack, t)) for t in TIME_RANGE] for p_ai in p_ai_values], [
        f"{p_ai:.2f}" for p_ai in p_ai_values
    ]


def collab_surface_values(p_t: float) -> list[list[float]]:
    return [[collab_test(p_t, k, n) if k <= n else 0 for k in range(1, 6)] for n in range(1, 9)]


def collab_grid_rows(p_t: float) -> list[list[str]]:
    rows = []
    for n in range(1, 9):
        values = [fmt(collab_test(p_t, k, n), 4) if k <= n else "-" for k in range(1, 6)]
        rows.append([str(n), *values])
    return rows


def load_data() -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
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
    return attacks, experiments


def result_rows(experiment_id: int) -> list[dict[str, Any]]:
    return fetch_rows("SELECT * FROM experiment_results WHERE experiment_id = ? ORDER BY t ASC", (experiment_id,))


def build_common_assets(attacks: list[dict[str, Any]]) -> dict[str, Path]:
    paths: dict[str, Path] = {}
    attack_labels = [attack_name(attack).replace(" атака ", " V") for attack in attacks]
    attack_rows = [[probability_at(attack, t) for t in TIME_RANGE] for attack in attacks]
    paths["attacks_surface"] = ASSET_DIR / "attacks_surface.png"
    draw_surface_chart(
        paths["attacks_surface"],
        "3D-поверхность профилей атак",
        attack_rows,
        [str(t) for t in TIME_RANGE],
        attack_labels,
        "t",
        "v",
        "P_A",
    )
    paths["attacks_heatmap"] = ASSET_DIR / "attacks_heatmap.png"
    draw_heatmap(
        paths["attacks_heatmap"],
        "Тепловая карта профилей атак",
        attack_rows,
        [str(t) for t in TIME_RANGE],
        attack_labels,
    )

    reference = [
        Series(profile["name"], [(t, profile_probability(profile, t)) for t in TIME_RANGE], CHART_COLORS[i])
        for i, profile in enumerate(ATTACK_PROFILES)
    ]
    paths["reference_profiles"] = ASSET_DIR / "reference_profiles.png"
    line_chart(paths["reference_profiles"], "Эталонные профили отказа", reference, "t", "P_A", 0, 1)

    weighted = []
    for label, attack_type, color in [("Линейные", "linear", CHART_COLORS[0]), ("Экспоненциальные", "exponential", CHART_COLORS[1])]:
        profiles = [profile for profile in ATTACK_PROFILES if profile["attack_type"] == attack_type]
        weighted.append(
            Series(
                label,
                [(t, sum(profile_probability(profile, t) for profile in profiles) / len(profiles)) for t in TIME_RANGE],
                color,
            )
        )
    paths["weighted_types"] = ASSET_DIR / "weighted_types.png"
    line_chart(paths["weighted_types"], "Сравнение типов атак при p(ai)=0.33", weighted, "t", "P_A", 0, 1)

    assignment = current_assignment()
    for attack_type, key, title in [
        ("linear", "linear_variants", "Линейные профили вариантов"),
        ("exponential", "exp_variants", "Экспоненциальные профили вариантов"),
    ]:
        datasets = []
        for i, variant_number in enumerate(assignment["attack_variants"]):
            profile = {"attack_type": attack_type, **ATTACK_VARIANTS[variant_number][attack_type]}
            datasets.append(Series(f"V{variant_number}", [(t, profile_probability(profile, t)) for t in TIME_RANGE], CHART_COLORS[i]))
        paths[key] = ASSET_DIR / f"{key}.png"
        line_chart(paths[key], title, datasets, "t", "P_A", 0, 1)

    for p_t, key, title in [
        (current_assignment()["detection_probabilities"]["high"], "detect_surface_high", "3D P(p(t,k)) при p(t)=0.85"),
        (current_assignment()["detection_probabilities"]["low"], "detect_surface_low", "3D P(p(t,k)) при p(t)=0.43"),
    ]:
        paths[key] = ASSET_DIR / f"{key}.png"
        draw_surface_chart(paths[key], title, collab_surface_values(p_t), [str(k) for k in range(1, 6)], [str(n) for n in range(1, 9)], "k", "n", "P")
        heat_key = key.replace("surface", "heatmap")
        paths[heat_key] = ASSET_DIR / f"{heat_key}.png"
        draw_heatmap(paths[heat_key], title.replace("3D", "Тепловая карта"), collab_surface_values(p_t), [str(k) for k in range(1, 6)], [str(n) for n in range(1, 9)])
    return paths


def classification_rows() -> list[list[str]]:
    rows = []
    for t in TIME_RANGE:
        rows.append([str(t), *[fmt(profile_probability(profile, t), 2) for profile in ATTACK_PROFILES]])
    return rows


def add_general_sections(doc: Document, attacks: list[dict[str, Any]], paths: dict[str, Path]) -> None:
    add_heading(doc, "1. Общие элементы страницы «Атаки»", 1)
    add_image_object(
        doc,
        paths["attacks_surface"],
        "3D-поверхность профилей атак для варианта 14",
        (
            "Этот график нужен для общего сравнения всех атак, которые используются в варианте 14. "
            "По горизонтальной оси идет время t, по глубине расположены конкретные профили атак, "
            "а высота поверхности показывает pA(t). Если поверхность поднимается к правому краю, "
            "значит вероятность атаки растет на поздних шагах моделирования."
        ),
    )
    add_image_object(
        doc,
        paths["attacks_heatmap"],
        "Тепловая карта профилей атак",
        (
            "Тепловая карта показывает те же значения pA(t), но цветом. Она нужна для быстрого поиска "
            "опасных зон: темные ячейки соответствуют малой вероятности атаки, яркие - высокой. "
            "По такой карте проще сразу увидеть, какой профиль быстрее становится опасным."
        ),
    )
    variant_rows = []
    for variant_number in current_assignment()["attack_variants"]:
        variant = ATTACK_VARIANTS[variant_number]
        variant_rows.append(
            [
                str(variant_number),
                fmt(variant["linear"]["a"], 3),
                fmt(variant["linear"]["b"], 3),
                fmt(variant["exponential"]["a"], 3),
                fmt(variant["exponential"]["b"], 3),
            ]
        )
    add_table_object(
        doc,
        ["Вариант", "Лин. a", "Лин. b", "Эксп. a", "Эксп. b"],
        variant_rows,
        "Таблица параметров индивидуальных вариантов",
        (
            "Эта таблица нужна как источник параметров для графиков атак. Линейные профили используют "
            "формулу pA(t)=a*t+b, а экспоненциальные - pA(t)=1-a*exp(-b*t). Поэтому различия в a и b "
            "сразу объясняют различия в наклоне линий и форме поверхностей."
        ),
    )
    add_image_object(
        doc,
        paths["reference_profiles"],
        "Эталонные профили отказа",
        (
            "На этом графике показаны справочные низкие, средние и высокие ситуации обнаружения отказов. "
            "Он нужен как шкала сравнения: выбранную атаку можно сопоставить с эталонными линиями и понять, "
            "к какому уровню риска она ближе."
        ),
    )
    add_image_object(
        doc,
        paths["weighted_types"],
        "Сравнение типов атак при p(ai)=0.33",
        (
            "Этот график сравнивает усредненное поведение линейных и экспоненциальных атак. Он нужен, "
            "чтобы показать, какой тип атаки в среднем дает более высокий риск отказа при одинаковом p(ai)."
        ),
    )
    add_image_object(
        doc,
        paths["linear_variants"],
        "Линейные профили вариантов",
        (
            "Здесь сравниваются только линейные атаки вариантов 4, 7 и 11. Линии растут почти равномерно, "
            "а скорость роста определяется коэффициентом a. Даже если линия одна или почти прямая, она важна: "
            "по ней рассчитываются все дальнейшие вероятности противодействия."
        ),
    )
    add_image_object(
        doc,
        paths["exp_variants"],
        "Экспоненциальные профили вариантов",
        (
            "Здесь сравниваются экспоненциальные атаки. Такие линии обычно растут нелинейно: сначала могут "
            "быстро выйти на заметный уровень, а затем приближаться к верхней границе. Этот график нужен, "
            "чтобы отличить динамику экспоненциального риска от линейного."
        ),
    )
    add_table_object(
        doc,
        ["t", "Лин_Н", "Лин_С", "Лин_В", "Exp_Н", "Exp_С", "Exp_В"],
        classification_rows(),
        "Таблица классификации ситуаций обнаружения отказов",
        (
            "Эта таблица является числовой версией справочных профилей. Она нужна, когда на защите или в отчете "
            "нужно назвать точное значение, а не оценивать его по графику."
        ),
        font_size=7,
    )

    add_heading(doc, "2. Общие элементы страницы «Эксперименты»", 1)
    for key, title, desc in [
        (
            "detect_surface_high",
            "3D-поверхность P(p(t,k)) при p(t)=0.85",
            "Поверхность показывает коллаборационную вероятность обнаружения в благоприятном режиме p(t)>0.5. По X идет k, по глубине - n, по высоте - P(p(t,k)). Она нужна, чтобы увидеть лучшие сочетания n и k.",
        ),
        (
            "detect_surface_low",
            "3D-поверхность P(p(t,k)) при p(t)=0.43",
            "Эта поверхность показывает ту же формулу при пониженной вероятности p(t). Сравнение с предыдущей поверхностью объясняет, насколько исходная вероятность одиночного обнаружения влияет на результат Collab.",
        ),
        (
            "detect_heatmap_high",
            "Тепловая карта P(p(t,k)) при p(t)=0.85",
            "Карта нужна для быстрого поиска сильных зон в сетке n и k. Яркие клетки показывают сочетания, где коллаборационная вероятность максимальна.",
        ),
        (
            "detect_heatmap_low",
            "Тепловая карта P(p(t,k)) при p(t)=0.43",
            "Эта карта показывает слабые и сильные области при пониженном p(t). Она полезна для сравнения с режимом 0.85: цвет сразу показывает, какие сочетания стали хуже.",
        ),
    ]:
        add_image_object(doc, paths[key], title, desc)


def add_attack_sections(doc: Document, attacks: list[dict[str, Any]]) -> None:
    add_heading(doc, "3. Разбор каждой атаки", 1)
    for attack_index, attack in enumerate(attacks, start=1):
        if attack_index > 1:
            doc.add_page_break()
        add_heading(doc, f"3.{attack_index}. {attack_name(attack)}", 2)
        safe = f"attack_{attack['id']}"
        line_path = ASSET_DIR / f"{safe}_line.png"
        line_chart(line_path, f"Динамика {attack_name(attack)}", [Series("pA(t)", values_for_attack(attack), CHART_COLORS[0])], "t", "P_A", 0, 1)
        final_value = probability_at(attack, TIME_RANGE[-1])
        add_image_object(
            doc,
            line_path,
            f"Динамика выбранной атаки: {attack_name(attack)}",
            (
                f"График показывает одну линию pA(t), но эта линия является основной для всех связанных расчетов. "
                f"Для данной атаки pA(17)={fmt(final_value)}, то есть к концу моделирования риск становится "
                f"{'высоким' if final_value >= 0.7 else 'средним' if final_value >= 0.4 else 'низким'}."
            ),
        )
        surface_values, p_ai_labels = attack_surface_values(attack)
        surface_path = ASSET_DIR / f"{safe}_surface.png"
        draw_surface_chart(surface_path, f"3D {attack_name(attack)}", surface_values, [str(t) for t in TIME_RANGE], p_ai_labels, "t", "p_i", "P_F")
        add_image_object(
            doc,
            surface_path,
            f"3D-поверхность выбранной атаки: {attack_name(attack)}",
            (
                "Поверхность показывает p(ai)*pA(t) при разных значениях p(ai). Она нужна, чтобы увидеть, "
                "как один и тот же профиль атаки становится опаснее при увеличении вероятности появления атаки."
            ),
        )
        heat_path = ASSET_DIR / f"{safe}_heatmap.png"
        draw_heatmap(heat_path, f"Тепловая карта {attack_name(attack)}", surface_values, [str(t) for t in TIME_RANGE], p_ai_labels)
        add_image_object(
            doc,
            heat_path,
            f"Тепловая карта выбранной атаки: {attack_name(attack)}",
            (
                "Карта показывает те же значения p(ai)*pA(t), что и 3D-поверхность, но через цвет. "
                "Она удобна для быстрого поиска шага времени и p(ai), где риск отказа становится максимальным."
            ),
        )


def experiment_series(experiment: dict[str, Any], results: list[dict[str, Any]]) -> dict[str, list[tuple[int, float]]]:
    return {
        "attack": [(row["t"], row["p_attack"]) for row in results],
        "fail": [(row["t"], clamp(float(experiment["p_ai"]) * row["p_attack"])) for row in results],
        "single_counter": [(row["t"], row["p_single_counter"]) for row in results],
        "collab_counter": [(row["t"], row["p_collab_counter"]) for row in results],
    }


def comparison_rows(experiment: dict[str, Any], results: list[dict[str, Any]]) -> list[list[str]]:
    probs = current_assignment()["detection_probabilities"]
    body = []
    for row in results:
        p_fail = clamp(float(experiment["p_ai"]) * row["p_attack"])
        high = with_counteraction(collab_test(probs["high"], int(experiment["k"]), int(experiment["n"])), p_fail)
        low = with_counteraction(collab_test(probs["low"], int(experiment["k"]), int(experiment["n"])), p_fail)
        body.append([str(row["t"]), fmt(row["p_attack"], 4), fmt(high, 4), fmt(low, 4)])
    return body


def runtime_rows(experiment: dict[str, Any], results: list[dict[str, Any]]) -> list[list[str]]:
    base_single = single_test(float(experiment["p_single"]), int(experiment["k"]))
    base_collab = collab_test(float(experiment["p_single"]), int(experiment["k"]), int(experiment["n"]))
    body = []
    for row in results:
        p_fail = clamp(float(experiment["p_ai"]) * row["p_attack"])
        body.append(
            [
                str(row["t"]),
                fmt(row["p_attack"], 4),
                fmt(p_fail, 4),
                fmt(base_single, 4),
                fmt(row["p_single_counter"], 4),
                fmt(base_collab, 4),
                fmt(row["p_collab_counter"], 4),
            ]
        )
    return body


def add_matrix_object(doc: Document, experiment: dict[str, Any], title: str, description: str) -> None:
    payload = json.loads(experiment["matrix_data"]) if experiment.get("matrix_data") else {"matrix": [], "cover": []}
    matrix = payload.get("matrix", [])
    cover = payload.get("cover", [])
    headers = [""] + [str(i) for i in range(len(matrix))]
    body = [[str(i), *[str(value) for value in row]] for i, row in enumerate(matrix)]
    add_table_object(doc, headers, body, title, description + f" Выбранные строки: {', '.join(map(str, cover))}.", font_size=6)


def add_experiment_sections(doc: Document, experiments: list[dict[str, Any]]) -> None:
    add_heading(doc, "4. Разбор каждого эксперимента", 1)
    for index, experiment in enumerate(experiments, start=1):
        doc.add_page_break()
        results = result_rows(experiment["id"])
        series = experiment_series(experiment, results)
        base_single = single_test(float(experiment["p_single"]), int(experiment["k"]))
        base_collab = collab_test(float(experiment["p_single"]), int(experiment["k"]), int(experiment["n"]))
        avg_single = average(results, "p_single_counter")
        avg_collab = average(results, "p_collab_counter")
        winner = "Collab" if avg_collab > avg_single else "Single"
        safe = f"experiment_{experiment['id']}"

        add_heading(doc, f"4.{index}. Эксперимент #{experiment['id']}: {experiment_name(experiment)}", 2)

        add_table_object(
            doc,
            ["Параметр", "Значение"],
            [
                ["Атака", attack_name(experiment)],
                ["p(t)", fmt(experiment["p_single"], 4)],
                ["p(ai)", fmt(experiment["p_ai"], 4)],
                ["n", experiment["n"]],
                ["k", experiment["k"]],
                ["Single base", fmt(base_single, 4)],
                ["Collab base", fmt(base_collab, 4)],
            ],
            f"Исходные параметры эксперимента #{experiment['id']}",
            (
                "Эта таблица нужна перед чтением графиков: она фиксирует исходные параметры, от которых "
                "зависят все линии, поверхности, тепловые карты и матрица в данном эксперименте."
            ),
            font_size=8,
        )

        single_path = ASSET_DIR / f"{safe}_single_base.png"
        line_chart(single_path, "Базовая вероятность одиночного тестирования", [Series("Single", [(k, single_test(float(experiment["p_single"]), k)) for k in range(1, 6)], CHART_COLORS[0])], "k", "P", 0, 1)
        add_image_object(
            doc,
            single_path,
            "Базовая вероятность P(p(t)) без противодействия",
            "График показывает одиночную вероятность обнаружения при разных k. Он нужен как исходная линия до учета атаки. Если линия падает при росте k, это отражает формулу одиночного тестирования, где учитывается вероятность одного успешного тестировщика.",
        )

        collab_base_series = []
        for n in range(1, 9):
            data = [(k, collab_test(float(experiment["p_single"]), k, n)) for k in range(1, 6) if k <= n]
            collab_base_series.append(Series(f"n={n}", data, CHART_COLORS[(n - 1) % len(CHART_COLORS)]))
        collab_path = ASSET_DIR / f"{safe}_collab_base.png"
        line_chart(collab_path, "Базовая вероятность коллаборационного тестирования", collab_base_series, "k", "P", 0, 1)
        add_image_object(
            doc,
            collab_path,
            "Базовая вероятность P(p(t,k)) без противодействия",
            "График показывает, как коллаборационная вероятность зависит от n и k без учета атаки. Он нужен для понимания, насколько удачна выбранная пара n и k еще до противодействия.",
        )

        surface_values = [
            [row["p_attack"] for row in results],
            [clamp(float(experiment["p_ai"]) * row["p_attack"]) for row in results],
            [row["p_single"] for row in results],
            [row["p_single_counter"] for row in results],
            [row["p_collab"] for row in results],
            [row["p_collab_counter"] for row in results],
        ]
        surface_path = ASSET_DIR / f"{safe}_surface.png"
        draw_surface_chart(surface_path, "3D-результаты эксперимента", surface_values, [str(row["t"]) for row in results], ["A", "F", "S", "S'", "C", "C'"], "t", "q", "P")
        add_image_object(
            doc,
            surface_path,
            "3D-поверхность результатов эксперимента",
            "Поверхность объединяет основные показатели эксперимента: вероятность атаки, отказ, Single, Single с противодействием, Collab и Collab с противодействием. Она нужна как общая картина поведения всех величин во времени.",
        )

        heat_path = ASSET_DIR / f"{safe}_results_heatmap.png"
        draw_heatmap(heat_path, "Тепловая карта результатов эксперимента", surface_values, [str(row["t"]) for row in results], ["A", "F", "S", "S'", "C", "C'"])
        add_image_object(
            doc,
            heat_path,
            "Тепловая карта результатов эксперимента",
            "Карта показывает те же ключевые показатели цветом. Она нужна, чтобы быстро найти строки и шаги времени, где вероятность высокая или низкая, не считывая каждую линию отдельно.",
        )

        for key, title, description, color in [
            ("attack", "Вероятность противодействия pA(t)", "График показывает профиль атаки во времени. Это внешний фактор, который влияет на все скорректированные вероятности обнаружения.", CHART_COLORS[0]),
            ("fail", "Вероятность полного отказа p(ai)*pA(t)", "График показывает риск отказа тестирования. Чем выше эта линия, тем сильнее снижаются Single и Collab после учета противодействия.", CHART_COLORS[1]),
            ("single_counter", "P(pA(t),p(t)) для выбранного эксперимента", "График показывает одиночное обнаружение с учетом противодействия. Он нужен, чтобы увидеть, насколько атака просаживает Single.", CHART_COLORS[2]),
            ("collab_counter", "P(pA(t),p(t,k)) для выбранного эксперимента", "График показывает коллаборационное обнаружение с учетом противодействия. Он нужен для оценки устойчивости Collab при выбранных n и k.", CHART_COLORS[3]),
        ]:
            path = ASSET_DIR / f"{safe}_{key}.png"
            line_chart(path, title, [Series(title, series[key], color)], "t", "P", 0, 1)
            add_image_object(doc, path, title, description)

        combined_path = ASSET_DIR / f"{safe}_combined_counter.png"
        line_chart(
            combined_path,
            "Обнаружение с учетом противодействия",
            [
                Series("Single", series["single_counter"], CHART_COLORS[0]),
                Series("Collab", series["collab_counter"], CHART_COLORS[1]),
            ],
            "t",
            "P",
            0,
            1,
        )
        add_image_object(
            doc,
            combined_path,
            "С учетом противодействия",
            f"График сравнивает Single и Collab после учета атаки. В среднем S'={fmt(avg_single, 4)}, C'={fmt(avg_collab, 4)}, поэтому в этом эксперименте сильнее выглядит {winner}.",
        )

        probs = current_assignment()["detection_probabilities"]
        for p_t, suffix, label in [(probs["high"], "high", "p(t)=0.85"), (probs["low"], "low", "p(t)=0.43")]:
            comp_data = []
            base = collab_test(p_t, int(experiment["k"]), int(experiment["n"]))
            for row in results:
                p_fail = clamp(float(experiment["p_ai"]) * row["p_attack"])
                comp_data.append((row["t"], with_counteraction(base, p_fail)))
            path = ASSET_DIR / f"{safe}_comparison_{suffix}.png"
            line_chart(
                path,
                f"Сравнение стратегий при {label}",
                [Series("pA(t)", series["attack"], CHART_COLORS[0]), Series("P", comp_data, CHART_COLORS[1])],
                "t",
                "P",
                0,
                1,
            )
            add_image_object(
                doc,
                path,
                f"Сравнение стратегий при {label}",
                "График показывает методический режим варианта 14: на одном поле видны вероятность атаки и вероятность обнаружения с учетом противодействия. Он нужен для сравнения высокого и низкого исходного p(t).",
            )

        add_table_object(
            doc,
            ["t", "pA(t)", "P при 0.85", "P при 0.43"],
            comparison_rows(experiment, results),
            "Сводная таблица сравнительного анализа",
            "Таблица дает точные значения для двух методических режимов. Она нужна, чтобы не оценивать значения по линии, а сразу брать готовые числа для отчета или ответа на вопрос преподавателя.",
            font_size=7,
        )

        base_single_line = [(row["t"], base_single) for row in results]
        base_collab_line = [(row["t"], base_collab) for row in results]
        runtime_single_path = ASSET_DIR / f"{safe}_runtime_single.png"
        line_chart(
            runtime_single_path,
            "Single при текущих параметрах",
            [Series("Single base", base_single_line, CHART_COLORS[0]), Series("S'", series["single_counter"], CHART_COLORS[1]), Series("pA(отк)", series["fail"], CHART_COLORS[2])],
            "t",
            "P",
            0,
            1,
        )
        add_image_object(doc, runtime_single_path, "Single: базовый и скорректированный режим", "График показывает базовую одиночную вероятность, скорректированную вероятность и отказ. Он нужен, чтобы увидеть механизм потерь: чем выше pA(отк), тем ниже S'.")
        runtime_collab_path = ASSET_DIR / f"{safe}_runtime_collab.png"
        line_chart(
            runtime_collab_path,
            "Collab при текущих параметрах",
            [Series("Collab base", base_collab_line, CHART_COLORS[0]), Series("C'", series["collab_counter"], CHART_COLORS[1]), Series("pA(отк)", series["fail"], CHART_COLORS[2])],
            "t",
            "P",
            0,
            1,
        )
        add_image_object(doc, runtime_collab_path, "Collab: базовый и скорректированный режим", "График показывает базовую коллаборационную вероятность, скорректированную вероятность и отказ. Он нужен, чтобы понять, насколько Collab устойчивее или слабее Single при тех же условиях.")

        add_table_object(
            doc,
            ["t", "pA(t)", "pA(отк)", "Single", "S'", "Collab", "C'"],
            runtime_rows(experiment, results),
            "Сводная таблица по введенным параметрам",
            "Это самая подробная таблица эксперимента. В ней собраны исходные и скорректированные значения по каждому шагу времени, поэтому она нужна для проверки формул и переноса чисел в отчет.",
            font_size=6,
        )

        collab_heat = ASSET_DIR / f"{safe}_collab_heat.png"
        grid_values = [[collab_test(float(experiment["p_single"]), k, n) if k <= n else 0 for k in range(1, 6)] for n in range(1, 9)]
        draw_heatmap(collab_heat, "P(p(t,k)) по диапазонам n и k", grid_values, [str(k) for k in range(1, 6)], [str(n) for n in range(1, 9)])
        add_image_object(
            doc,
            collab_heat,
            "Тепловая карта P(p(t,k)) по диапазонам n=[1..8], k=[1..5]",
            "Карта показывает, какие сочетания n и k дают большие значения P(p(t,k)) при текущем p(t). Она нужна для быстрого выбора более удачной конфигурации.",
        )
        add_table_object(
            doc,
            ["n \\ k", "1", "2", "3", "4", "5"],
            collab_grid_rows(float(experiment["p_single"])),
            "Таблица P(p(t,k)) по диапазонам n=[1..8], k=[1..5]",
            "Таблица является точной числовой версией тепловой карты. Она нужна, когда требуется сослаться на конкретное значение вероятности.",
            font_size=7,
        )
        doc.add_page_break()
        add_matrix_object(
            doc,
            experiment,
            "Матрица смежности",
            "Матрица показывает структуру тестового графа 15x15: 1 означает наличие активной связи, 0 - отсутствие связи. Она нужна для демонстрации структуры графа и результата жадного выбора строк.",
        )


def main() -> None:
    ensure_dirs()
    attacks, experiments = load_data()
    common_paths = build_common_assets(attacks)
    doc = setup_document()
    add_cover(doc, len(attacks), len(experiments))
    add_general_sections(doc, attacks, common_paths)
    add_attack_sections(doc, attacks)
    add_experiment_sections(doc, experiments)
    doc.save(DOCX_PATH)
    print(DOCX_PATH)


if __name__ == "__main__":
    main()
