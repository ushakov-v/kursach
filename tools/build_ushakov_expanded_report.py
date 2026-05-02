from __future__ import annotations

import json
import math
import sqlite3
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


BASE_DIR = Path(__file__).resolve().parents[1]
DB_PATH = BASE_DIR / "data" / "kursach.sqlite3"
OUT_DIR = BASE_DIR / "generated_report"
ASSET_DIR = OUT_DIR / "assets"
DOCX_PATH = OUT_DIR / "Курсовая_Ушаков_расширенная_вариант_14.docx"

STUDENT_INDEX = 14
TIME_RANGE = list(range(1, 18))
DETECTION_PROBABILITIES = {"high": 0.85, "low": 0.43}
ATTACK_VARIANTS = {
    4: {"linear": {"a": 0.045, "b": 0.025}, "exponential": {"a": 0.6, "b": 0.055}},
    7: {"linear": {"a": 0.03, "b": 0.02}, "exponential": {"a": 0.5, "b": 0.07}},
    11: {"linear": {"a": 0.05, "b": 0.01}, "exponential": {"a": 0.9, "b": 0.09}},
}
EXPERIMENT_PRESETS = [
    {"p_single": 0.85, "p_ai": 0.33, "n": 5, "k": 3, "label": "p>0.5, n=5, k=3"},
    {"p_single": 0.85, "p_ai": 0.33, "n": 8, "k": 4, "label": "p>0.5, n=8, k=4"},
    {"p_single": 0.43, "p_ai": 0.33, "n": 5, "k": 3, "label": "p<0.5, n=5, k=3"},
    {"p_single": 0.43, "p_ai": 0.33, "n": 8, "k": 4, "label": "p<0.5, n=8, k=4"},
]
CHART_COLORS = [
    "#2563eb",
    "#dc2626",
    "#059669",
    "#d97706",
    "#7c3aed",
    "#0891b2",
    "#be123c",
    "#65a30d",
]


@dataclass
class Dataset:
    name: str
    data: list[tuple[float, float]]
    color: str


def clamp(value: float, low: float = 0.0, high: float = 1.0) -> float:
    return max(low, min(high, value))


def fmt(value: Any, precision: int = 4) -> str:
    if value is None:
        return "-"
    text = f"{float(value):.{precision}f}".rstrip("0").rstrip(".")
    return text if text else "0"


def pct(value: Any, precision: int = 1) -> str:
    return f"{float(value) * 100:.{precision}f}%"


def attack_type_label(value: str) -> str:
    return "Линейная" if value == "linear" else "Экспоненциальная"


def attack_type_short(value: str) -> str:
    return "Лин." if value == "linear" else "Эксп."


def probability_at(attack: dict[str, Any], t: int) -> float:
    if attack["attack_type"] == "linear":
        return clamp(float(attack["a"]) * t + float(attack["b"]))
    return clamp(1 - float(attack["a"]) * math.exp(-float(attack["b"]) * t))


def single_test(p_t: float, k: int) -> float:
    if p_t <= 0 or k <= 0:
        return 0.0
    return p_t * ((1 - p_t) ** (k - 1))


def collab_test(p_t: float, k: int, n: int) -> float:
    if p_t <= 0 or k <= 0 or n <= 0 or k > n:
        return 0.0
    return math.comb(n, k) * (p_t**k) * ((1 - p_t) ** (n - k))


def with_counteraction(probability: float, p_fail: float) -> float:
    return (1 - clamp(p_fail)) * probability


def variant_number_for(attack: dict[str, Any]) -> int | None:
    for variant, values in ATTACK_VARIANTS.items():
        if attack["attack_type"] not in values:
            continue
        params = values[attack["attack_type"]]
        if abs(float(params["a"]) - float(attack["a"])) < 1e-9 and abs(float(params["b"]) - float(attack["b"])) < 1e-9:
            return variant
    return None


def attack_name(attack: dict[str, Any]) -> str:
    variant = variant_number_for(attack)
    prefix = f"{attack_type_label(attack['attack_type'])} атака"
    if variant:
        return f"{prefix} V{variant}"
    return f"{prefix} a={fmt(attack['a'])}, b={fmt(attack['b'])}"


def experiment_name(experiment: dict[str, Any]) -> str:
    return (
        f"{attack_name(experiment)}: p={fmt(experiment['p_single'], 2)}, "
        f"p_i={fmt(experiment['p_ai'], 2)}, n={experiment['n']}, k={experiment['k']}"
    )


def connect() -> sqlite3.Connection:
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    return connection


def fetch_data() -> dict[str, Any]:
    with connect() as db:
        attacks = [dict(row) for row in db.execute("SELECT * FROM attacks ORDER BY attack_type DESC, a, b").fetchall()]
        experiments = [
            dict(row)
            for row in db.execute(
                """
                SELECT e.*, a.attack_type, a.a, a.b
                FROM experiments e
                JOIN attacks a ON a.id = e.attacks_id
                ORDER BY a.attack_type DESC, a.a, a.b, e.p_single DESC, e.n, e.k
                """
            ).fetchall()
        ]
        results = [
            dict(row)
            for row in db.execute(
                """
                SELECT r.*, e.p_ai, e.p_single AS exp_p_single, e.n, e.k, a.attack_type, a.a, a.b, e.id AS exp_id
                FROM experiment_results r
                JOIN experiments e ON e.id = r.experiment_id
                JOIN attacks a ON a.id = e.attacks_id
                ORDER BY e.id, r.t
                """
            ).fetchall()
        ]
        matrices = [
            dict(row)
            for row in db.execute(
                """
                SELECT m.*, e.id AS exp_id, e.p_single, e.p_ai, e.n, e.k, a.attack_type, a.a, a.b
                FROM adjacency_matrices m
                JOIN experiments e ON e.id = m.experiment_id
                JOIN attacks a ON a.id = e.attacks_id
                ORDER BY e.id
                """
            ).fetchall()
        ]
    return {"attacks": attacks, "experiments": experiments, "results": results, "matrices": matrices}


def experiment_rows(results: list[dict[str, Any]], experiment_id: int) -> list[dict[str, Any]]:
    return [row for row in results if int(row["experiment_id"]) == int(experiment_id)]


def experiment_summary(experiment: dict[str, Any], rows: list[dict[str, Any]]) -> dict[str, Any]:
    p_attack_values = [float(row["p_attack"]) for row in rows]
    p_fail_values = [float(experiment["p_ai"]) * value for value in p_attack_values]
    single_counter = [float(row["p_single_counter"]) for row in rows]
    collab_counter = [float(row["p_collab_counter"]) for row in rows]
    return {
        "id": experiment["id"],
        "name": experiment_name(experiment),
        "variant": variant_number_for(experiment),
        "attack_type": experiment["attack_type"],
        "p_single": experiment["p_single"],
        "p_ai": experiment["p_ai"],
        "n": experiment["n"],
        "k": experiment["k"],
        "max_attack": max(p_attack_values),
        "max_fail": max(p_fail_values),
        "base_single": rows[0]["p_single"] if rows else 0,
        "base_collab": rows[0]["p_collab"] if rows else 0,
        "min_single_counter": min(single_counter),
        "min_collab_counter": min(collab_counter),
        "avg_single_counter": sum(single_counter) / len(single_counter),
        "avg_collab_counter": sum(collab_counter) / len(collab_counter),
    }


def level(value: float) -> str:
    if value < 0.4:
        return "низкий"
    if value < 0.7:
        return "средний"
    return "высокий"


def ensure_dirs() -> None:
    OUT_DIR.mkdir(exist_ok=True)
    ASSET_DIR.mkdir(exist_ok=True)


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    fonts_dir = Path("C:/Windows/Fonts")
    path = fonts_dir / ("arialbd.ttf" if bold else "arial.ttf")
    return ImageFont.truetype(str(path), size=size)


def hex_to_rgb(color: str) -> tuple[int, int, int]:
    color = color.lstrip("#")
    return tuple(int(color[i : i + 2], 16) for i in (0, 2, 4))


def blend(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    return tuple(round(c1[i] + (c2[i] - c1[i]) * t) for i in range(3))


def value_color(value: float, vmin: float = 0.0, vmax: float = 1.0) -> tuple[int, int, int]:
    stops = [
        (37, 52, 148),
        (0, 114, 189),
        (50, 200, 210),
        (90, 210, 110),
        (255, 230, 80),
        (220, 38, 38),
    ]
    t = clamp((value - vmin) / (vmax - vmin or 1))
    scaled = t * (len(stops) - 1)
    index = min(len(stops) - 2, int(math.floor(scaled)))
    return blend(stops[index], stops[index + 1], scaled - index)


def draw_line_chart(
    path: Path,
    title: str,
    datasets: list[Dataset],
    x_label: str = "t",
    y_label: str = "P",
    y_min: float | None = None,
    y_max: float | None = None,
    width: int = 1500,
    height: int = 850,
) -> None:
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = font(26, True)
    label_font = font(18)
    tick_font = font(16)
    legend_font = font(16)
    margin = 100
    plot = (margin, 110, width - 70, height - 105)
    points = [point for ds in datasets for point in ds.data]
    x_values = [p[0] for p in points]
    y_values = [p[1] for p in points]
    x_min, x_max = min(x_values), max(x_values)
    y_min = min(y_values) if y_min is None else y_min
    y_max = max(y_values) if y_max is None else y_max
    if abs(y_max - y_min) < 1e-9:
        y_max = y_min + 1
    pad = (y_max - y_min) * 0.08
    y_min = max(0, y_min - pad)
    y_max = min(1.0, y_max + pad)
    if y_max - y_min < 0.1:
        y_max = min(1.0, y_min + 0.1)

    def px(x: float, y: float) -> tuple[int, int]:
        x0, y0, x1, y1 = plot
        return (
            round(x0 + (x - x_min) / (x_max - x_min or 1) * (x1 - x0)),
            round(y1 - (y - y_min) / (y_max - y_min or 1) * (y1 - y0)),
        )

    draw.text((margin, 34), title, fill="#0f172a", font=title_font)
    for i in range(6):
        y = y_min + (y_max - y_min) * i / 5
        _, py = px(x_min, y)
        draw.line((plot[0], py, plot[2], py), fill="#dbe3ee", width=1)
        draw.text((20, py - 10), fmt(y, 2), fill="#475569", font=tick_font)
    for t in range(int(x_min), int(x_max) + 1, 2):
        tx, _ = px(t, y_min)
        draw.text((tx - 8, plot[3] + 18), str(t), fill="#475569", font=tick_font)

    draw.line((plot[0], plot[1], plot[0], plot[3], plot[2], plot[3]), fill="#94a3b8", width=2)
    draw.text(((plot[0] + plot[2]) // 2, height - 55), x_label, fill="#334155", font=label_font, anchor="mm")
    rotated = Image.new("RGBA", (140, 36), (255, 255, 255, 0))
    rd = ImageDraw.Draw(rotated)
    rd.text((0, 0), y_label, fill="#334155", font=label_font)
    rotated = rotated.rotate(90, expand=True)
    img.paste(rotated, (32, (plot[1] + plot[3]) // 2 - rotated.height // 2), rotated)

    legend_x = margin
    legend_y = 75
    for ds in datasets:
        color = hex_to_rgb(ds.color)
        draw.line((legend_x, legend_y + 10, legend_x + 28, legend_y + 10), fill=color, width=5)
        draw.text((legend_x + 36, legend_y), ds.name, fill="#334155", font=legend_font)
        legend_x += 36 + draw.textlength(ds.name, font=legend_font) + 26
        if legend_x > width - 250:
            legend_x = margin
            legend_y += 28
    for ds in datasets:
        color = hex_to_rgb(ds.color)
        coords = [px(x, y) for x, y in ds.data]
        if len(coords) > 1:
            draw.line(coords, fill=color, width=4)
        for x, y in coords:
            draw.ellipse((x - 3, y - 3, x + 3, y + 3), fill=color)
    img.save(path)


def draw_bar_chart(path: Path, title: str, labels: list[str], values: list[float], y_label: str = "P") -> None:
    width, height = 1500, 800
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = font(26, True)
    text_font = font(16)
    small_font = font(13)
    plot = (90, 95, width - 60, height - 150)
    draw.text((90, 34), title, fill="#0f172a", font=title_font)
    y_max = max(values) * 1.12 or 1
    y_max = min(1.0, max(0.1, y_max))
    for i in range(6):
        y = y_max * i / 5
        py = plot[3] - (y / y_max) * (plot[3] - plot[1])
        draw.line((plot[0], py, plot[2], py), fill="#dbe3ee", width=1)
        draw.text((25, py - 9), fmt(y, 2), fill="#475569", font=text_font)
    draw.line((plot[0], plot[1], plot[0], plot[3], plot[2], plot[3]), fill="#94a3b8", width=2)
    bar_area = plot[2] - plot[0]
    gap = 12
    bar_w = max(18, (bar_area - gap * (len(values) + 1)) / len(values))
    for i, value in enumerate(values):
        x0 = plot[0] + gap + i * (bar_w + gap)
        x1 = x0 + bar_w
        y0 = plot[3] - (value / y_max) * (plot[3] - plot[1])
        color = CHART_COLORS[i % len(CHART_COLORS)]
        draw.rounded_rectangle((x0, y0, x1, plot[3]), radius=5, fill=hex_to_rgb(color))
        draw.text((x0 + bar_w / 2, y0 - 20), fmt(value, 3), fill="#0f172a", font=small_font, anchor="mm")
        label = labels[i]
        draw.text((x0 + bar_w / 2, plot[3] + 18), label, fill="#334155", font=small_font, anchor="ma")
    draw.text((28, (plot[1] + plot[3]) // 2), y_label, fill="#334155", font=text_font, anchor="mm")
    img.save(path)


def draw_heatmap(
    path: Path,
    title: str,
    values: list[list[float]],
    x_labels: list[str],
    y_labels: list[str],
    vmin: float = 0.0,
    vmax: float = 1.0,
    width: int = 1400,
    height: int = 850,
) -> None:
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = font(26, True)
    text_font = font(16)
    small_font = font(13)
    draw.text((80, 34), title, fill="#0f172a", font=title_font)
    rows_count = len(values)
    cols_count = len(values[0]) if rows_count else 0
    left, top, right, bottom = 110, 110, width - 180, height - 100
    cell_w = (right - left) / cols_count
    cell_h = (bottom - top) / rows_count
    for r, row_values in enumerate(values):
        for c, value in enumerate(row_values):
            x0 = left + c * cell_w
            y0 = top + r * cell_h
            x1 = left + (c + 1) * cell_w
            y1 = top + (r + 1) * cell_h
            fill = value_color(value, vmin, vmax)
            draw.rectangle((x0, y0, x1, y1), fill=fill, outline="#ffffff")
            if cell_w > 55 and cell_h > 30:
                draw.text((x0 + cell_w / 2, y0 + cell_h / 2), fmt(value, 2), fill="#0f172a", font=small_font, anchor="mm")
    for c, label in enumerate(x_labels):
        draw.text((left + c * cell_w + cell_w / 2, bottom + 18), str(label), fill="#334155", font=text_font, anchor="ma")
    for r, label in enumerate(y_labels):
        draw.text((left - 14, top + r * cell_h + cell_h / 2), str(label), fill="#334155", font=text_font, anchor="rm")
    draw.rectangle((left, top, right, bottom), outline="#94a3b8", width=2)
    bar_x = width - 110
    bar_y = top
    bar_h = bottom - top
    for i in range(int(bar_h)):
        val = vmax - (vmax - vmin) * i / max(1, bar_h)
        draw.line((bar_x, bar_y + i, bar_x + 20, bar_y + i), fill=value_color(val, vmin, vmax))
    draw.rectangle((bar_x, bar_y, bar_x + 20, bar_y + bar_h), outline="#64748b")
    draw.text((bar_x + 30, bar_y - 8), fmt(vmax, 2), fill="#334155", font=text_font)
    draw.text((bar_x + 30, bar_y + bar_h - 8), fmt(vmin, 2), fill="#334155", font=text_font)
    img.save(path)


def project_surface(point: tuple[float, float, float], width: int, height: int, y_min: float, y_max: float) -> tuple[float, float, float]:
    x, z, y = point
    az = -0.72
    el = -0.82
    y_norm = ((y - y_min) / (y_max - y_min or 1)) * 1.45
    x1 = x * math.cos(az) - z * math.sin(az)
    z1 = x * math.sin(az) + z * math.cos(az)
    y1 = y_norm
    y2 = y1 * math.cos(el) - z1 * math.sin(el)
    z2 = y1 * math.sin(el) + z1 * math.cos(el)
    perspective = 1 / (1 + z2 * 0.18)
    scale = min(width, height) * 0.30 * perspective
    return width * 0.56 + x1 * scale, height * 0.62 - y2 * scale, z2


def draw_surface_chart(
    path: Path,
    title: str,
    values: list[list[float]],
    x_labels: list[str],
    z_labels: list[str],
    x_title: str,
    z_title: str,
    y_title: str,
    width: int = 1500,
    height: int = 900,
) -> None:
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = font(26, True)
    label_font = font(18, True)
    small_font = font(14)
    draw.text((70, 36), title, fill="#0f172a", font=title_font)
    rows_count = len(values)
    cols_count = len(values[0]) if rows_count else 0
    numeric = [v for row in values for v in row]
    y_min = min(0, min(numeric))
    y_max = max(numeric)
    y_max = y_max + (y_max - y_min) * 0.08

    def p(c: int, r: int, value: float) -> tuple[float, float, float]:
        x = -1 + 2 * c / max(1, cols_count - 1)
        z = -1 + 2 * r / max(1, rows_count - 1)
        return project_surface((x, z, value), width, height, y_min, y_max)

    corners = [
        project_surface((-1, -1, y_min), width, height, y_min, y_max),
        project_surface((1, -1, y_min), width, height, y_min, y_max),
        project_surface((-1, 1, y_min), width, height, y_min, y_max),
        project_surface((-1, -1, y_max), width, height, y_min, y_max),
    ]
    for a, b in [(0, 1), (0, 2), (0, 3)]:
        draw.line((corners[a][0], corners[a][1], corners[b][0], corners[b][1]), fill="#0f172a", width=4)
    draw.text((corners[1][0] + 10, corners[1][1] + 8), x_title, fill="#0f172a", font=label_font)
    draw.text((corners[2][0] + 8, corners[2][1] + 8), z_title, fill="#0f172a", font=label_font)
    draw.text((corners[3][0] - 20, corners[3][1] - 28), y_title, fill="#0f172a", font=label_font)
    for i in range(6):
        yv = y_min + (y_max - y_min) * i / 5
        a = project_surface((-1, -1, yv), width, height, y_min, y_max)
        b = project_surface((1, -1, yv), width, height, y_min, y_max)
        c = project_surface((-1, 1, yv), width, height, y_min, y_max)
        draw.line((a[0], a[1], b[0], b[1]), fill="#cbd5e1", width=1)
        draw.line((a[0], a[1], c[0], c[1]), fill="#cbd5e1", width=1)
        draw.text((a[0] - 58, a[1] - 8), fmt(yv, 2), fill="#475569", font=small_font)

    faces = []
    for r in range(rows_count - 1):
        for c in range(cols_count - 1):
            pts = [
                p(c, r, values[r][c]),
                p(c + 1, r, values[r][c + 1]),
                p(c + 1, r + 1, values[r + 1][c + 1]),
                p(c, r + 1, values[r + 1][c]),
            ]
            value = (values[r][c] + values[r][c + 1] + values[r + 1][c + 1] + values[r + 1][c]) / 4
            depth = sum(pt[2] for pt in pts) / 4
            faces.append((depth, value, pts))
    for _, value, pts in sorted(faces, key=lambda item: item[0], reverse=True):
        xy = [(pt[0], pt[1]) for pt in pts]
        draw.polygon(xy, fill=value_color(value, y_min, y_max), outline="#334155")
    for c, label in [(0, x_labels[0]), (cols_count - 1, x_labels[-1])]:
        pt = p(c, 0, y_min)
        draw.text((pt[0] - 8, pt[1] + 18), label, fill="#334155", font=small_font)
    for r, label in [(0, z_labels[0]), (rows_count - 1, z_labels[-1])]:
        pt = p(0, r, y_min)
        draw.text((pt[0] - 18, pt[1] + 18), label, fill="#334155", font=small_font)

    bar_x, bar_y, bar_h = width - 115, 190, 360
    for i in range(bar_h):
        val = y_max - (y_max - y_min) * i / bar_h
        draw.line((bar_x, bar_y + i, bar_x + 18, bar_y + i), fill=value_color(val, y_min, y_max))
    draw.rectangle((bar_x, bar_y, bar_x + 18, bar_y + bar_h), outline="#64748b")
    draw.text((bar_x + 28, bar_y - 8), fmt(y_max, 2), fill="#334155", font=small_font)
    draw.text((bar_x + 28, bar_y + bar_h - 8), fmt(y_min, 2), fill="#334155", font=small_font)
    img.save(path)


def generate_assets(data: dict[str, Any]) -> dict[str, Path]:
    ensure_dirs()
    paths: dict[str, Path] = {}
    attacks = sorted(data["attacks"], key=lambda item: (variant_number_for(item) or 99, item["attack_type"]))
    datasets = [
        Dataset(
            name=f"{attack_type_short(attack['attack_type'])} V{variant_number_for(attack)}",
            data=[(t, probability_at(attack, t)) for t in TIME_RANGE],
            color=CHART_COLORS[index],
        )
        for index, attack in enumerate(attacks)
    ]
    paths["attack_profiles"] = ASSET_DIR / "attack_profiles.png"
    draw_line_chart(paths["attack_profiles"], "Профили атак варианта 14", datasets, y_min=0, y_max=1)

    surface_values = [[probability_at(attack, t) for t in TIME_RANGE] for attack in attacks]
    paths["attack_surface"] = ASSET_DIR / "attack_surface.png"
    draw_surface_chart(
        paths["attack_surface"],
        "3D-поверхность профилей атак",
        surface_values,
        [str(t) for t in TIME_RANGE],
        [f"{attack_type_short(a['attack_type'])}V{variant_number_for(a)}" for a in attacks],
        "t",
        "v",
        "P_A",
    )

    for key, p_t in DETECTION_PROBABILITIES.items():
        values = [[collab_test(p_t, k, n) if k <= n else 0.0 for k in range(1, 6)] for n in range(1, 9)]
        paths[f"collab_surface_{key}"] = ASSET_DIR / f"collab_surface_{key}.png"
        draw_surface_chart(
            paths[f"collab_surface_{key}"],
            f"3D-поверхность P(p(t,k)) при p={fmt(p_t, 2)}",
            values,
            [str(k) for k in range(1, 6)],
            [str(n) for n in range(1, 9)],
            "k",
            "n",
            "P",
        )
        paths[f"collab_heatmap_{key}"] = ASSET_DIR / f"collab_heatmap_{key}.png"
        draw_heatmap(
            paths[f"collab_heatmap_{key}"],
            f"Тепловая карта P(p(t,k)) при p={fmt(p_t, 2)}",
            values,
            [str(k) for k in range(1, 6)],
            [str(n) for n in range(1, 9)],
        )

    summaries = []
    for experiment in data["experiments"]:
        summaries.append(experiment_summary(experiment, experiment_rows(data["results"], experiment["id"])))
    labels = [f"{attack_type_short(row['attack_type'])}V{row['variant']}\\np={fmt(row['p_single'],2)}\\nn{row['n']}k{row['k']}" for row in summaries]
    values = [float(row["avg_collab_counter"]) for row in summaries]
    paths["experiment_bar"] = ASSET_DIR / "experiment_bar.png"
    draw_bar_chart(paths["experiment_bar"], "Средняя результативность Collab с учетом противодействия", labels, values)

    rep = next((e for e in data["experiments"] if variant_number_for(e) == 4 and e["attack_type"] == "linear" and e["p_single"] > 0.8 and e["n"] == 8), data["experiments"][0])
    rep_rows = experiment_rows(data["results"], rep["id"])
    paths["rep_strategy"] = ASSET_DIR / "rep_strategy.png"
    draw_line_chart(
        paths["rep_strategy"],
        f"Динамика стратегий: {experiment_name(rep)}",
        [
            Dataset("pA(t)", [(r["t"], r["p_attack"]) for r in rep_rows], CHART_COLORS[0]),
            Dataset("Single'", [(r["t"], r["p_single_counter"]) for r in rep_rows], CHART_COLORS[1]),
            Dataset("Collab'", [(r["t"], r["p_collab_counter"]) for r in rep_rows], CHART_COLORS[2]),
        ],
        y_min=0,
        y_max=1,
    )

    values3d = [
        [float(r["p_attack"]) for r in rep_rows],
        [float(rep["p_ai"]) * float(r["p_attack"]) for r in rep_rows],
        [float(r["p_single"]) for r in rep_rows],
        [float(r["p_single_counter"]) for r in rep_rows],
        [float(r["p_collab"]) for r in rep_rows],
        [float(r["p_collab_counter"]) for r in rep_rows],
    ]
    paths["rep_surface"] = ASSET_DIR / "rep_surface.png"
    draw_surface_chart(
        paths["rep_surface"],
        "3D-поверхность результатов представительного эксперимента",
        values3d,
        [str(r["t"]) for r in rep_rows],
        ["A", "F", "S", "S'", "C", "C'"],
        "t",
        "q",
        "P",
    )

    matrix_row = next((m for m in data["matrices"] if int(m["exp_id"]) == int(rep["id"])), data["matrices"][0])
    matrix_payload = json.loads(matrix_row["data"])
    paths["matrix"] = ASSET_DIR / "matrix_heatmap.png"
    draw_heatmap(
        paths["matrix"],
        "Матрица смежности M(X,Y) 15x15",
        matrix_payload["matrix"],
        [str(i) for i in range(15)],
        [str(i) for i in range(15)],
        vmin=0,
        vmax=1,
    )

    final_values = [probability_at(attack, 17) for attack in attacks]
    paths["attack_final_bar"] = ASSET_DIR / "attack_final_bar.png"
    draw_bar_chart(
        paths["attack_final_bar"],
        "Итоговая вероятность pA(t) на шаге t=17",
        [f"{attack_type_short(a['attack_type'])}V{variant_number_for(a)}" for a in attacks],
        final_values,
        "P_A",
    )
    return paths


def setup_document() -> Document:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.5)
    section.different_first_page_header_footer = True
    styles = doc.styles
    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    styles["Normal"].font.size = Pt(14)
    styles["Normal"].paragraph_format.first_line_indent = Cm(1.25)
    styles["Normal"].paragraph_format.line_spacing = 1.2
    styles["Normal"].paragraph_format.space_after = Pt(6)
    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        style = styles[style_name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        style.font.color.rgb = RGBColor(15, 23, 42)
        style.paragraph_format.first_line_indent = Cm(0)
        style.paragraph_format.space_before = Pt(12)
        style.paragraph_format.space_after = Pt(8)
    styles["Heading 1"].font.size = Pt(16)
    styles["Heading 1"].font.bold = True
    styles["Heading 2"].font.size = Pt(15)
    styles["Heading 2"].font.bold = True
    styles["Heading 3"].font.size = Pt(14)
    styles["Heading 3"].font.bold = True
    add_page_number_footer(doc)
    return doc


def add_page_number_footer(doc: Document) -> None:
    section = doc.sections[0]
    footer = section.footer
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run()
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(12)

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    run._r.append(end)


def add_paragraph(doc: Document, text: str, style: str | None = None, align: WD_ALIGN_PARAGRAPH | None = None) -> Any:
    p = doc.add_paragraph(style=style)
    p.add_run(text)
    if align is not None:
        p.alignment = align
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


def set_cell_margins(cell: Any, top: int = 90, start: int = 90, bottom: int = 90, end: int = 90) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def style_table(table: Any, header_fill: str = "EAF2F8", font_size: int = 10) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for r, row in enumerate(table.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.first_line_indent = Cm(0)
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                    run.font.size = Pt(font_size)
                    if r == 0:
                        run.font.bold = True
            if r == 0:
                set_cell_shading(cell, header_fill)


def add_table(doc: Document, caption: str, headers: list[str], rows: list[list[Any]], font_size: int = 10) -> None:
    p = add_paragraph(doc, caption, align=WD_ALIGN_PARAGRAPH.CENTER)
    p.paragraph_format.first_line_indent = Cm(0)
    for run in p.runs:
        run.bold = True
    table = doc.add_table(rows=1, cols=len(headers))
    for i, header in enumerate(headers):
        table.rows[0].cells[i].text = str(header)
    for row_data in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row_data):
            cells[i].text = str(value)
    style_table(table, font_size=font_size)
    doc.add_paragraph()


def add_figure(doc: Document, image_path: Path, caption: str, width: float = 6.4) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run().add_picture(str(image_path), width=Inches(width))
    cap = add_paragraph(doc, caption, align=WD_ALIGN_PARAGRAPH.CENTER)
    cap.paragraph_format.first_line_indent = Cm(0)
    for run in cap.runs:
        run.italic = True
        run.font.size = Pt(12)


def add_note(doc: Document, title: str, text: str) -> None:
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_shading(cell, "F1F5F9")
    set_cell_margins(cell, top=140, start=160, bottom=140, end=160)
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(title + ". ")
    run.bold = True
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(12)
    run2 = p.add_run(text)
    run2.font.name = "Times New Roman"
    run2._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run2.font.size = Pt(12)
    doc.add_paragraph()


def add_cover(doc: Document) -> None:
    for text in [
        "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
        "ФЕДЕРАЛЬНОЕ ГОСУДАРСТВЕННОЕ АВТОНОМНОЕ ОБРАЗОВАТЕЛЬНОЕ УЧРЕЖДЕНИЕ ВЫСШЕГО ОБРАЗОВАНИЯ",
        "«СЕВАСТОПОЛЬСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ»",
        "ВЫСШАЯ ТЕХНОЛОГИЧЕСКАЯ ШКОЛА",
        "«СЕВАСТОПОЛЬСКИЙ ПРИБОРОСТРОИТЕЛЬНЫЙ ИНСТИТУТ»",
        "Кафедра «Информационные технологии и системы»",
    ]:
        p = add_paragraph(doc, text, align=WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.first_line_indent = Cm(0)
        for run in p.runs:
            run.font.size = Pt(11)
    doc.add_paragraph()
    p = add_paragraph(doc, "КУРСОВАЯ РАБОТА", align=WD_ALIGN_PARAGRAPH.CENTER)
    p.paragraph_format.first_line_indent = Cm(0)
    for run in p.runs:
        run.font.size = Pt(18)
        run.bold = True
    add_paragraph(doc, "по дисциплине «Технологии интеллектуальной защиты информации»", align=WD_ALIGN_PARAGRAPH.CENTER).paragraph_format.first_line_indent = Cm(0)
    add_paragraph(doc, "на тему", align=WD_ALIGN_PARAGRAPH.CENTER).paragraph_format.first_line_indent = Cm(0)
    p = add_paragraph(doc, "«Разработка методов обнаружения компьютерных вторжений в интеллектуальных сетях»", align=WD_ALIGN_PARAGRAPH.CENTER)
    p.paragraph_format.first_line_indent = Cm(0)
    for run in p.runs:
        run.bold = True
    doc.add_paragraph()
    doc.add_paragraph()
    right = add_paragraph(doc, "Выполнил: обучающийся группы ИВТ/м-25-1-о\nВ.А. Ушаков\n\nНаучный руководитель:\nА.А. Брюховецкий", align=WD_ALIGN_PARAGRAPH.RIGHT)
    right.paragraph_format.first_line_indent = Cm(0)
    for _ in range(3):
        doc.add_paragraph()
    add_paragraph(doc, "Севастополь\n2026", align=WD_ALIGN_PARAGRAPH.CENTER).paragraph_format.first_line_indent = Cm(0)
    doc.add_page_break()


def add_contents(doc: Document) -> None:
    add_heading(doc, "СОДЕРЖАНИЕ", 1)
    items = [
        "ВВЕДЕНИЕ",
        "1. ПОСТАНОВКА ЗАДАЧИ",
        "2. КРАТКИЕ ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ",
        "3. РАЗРАБОТКА МОДЕЛИ ИССЛЕДОВАНИЯ, ОСНОВНЫЕ СООТНОШЕНИЯ",
        "3.1. Структура базы данных",
        "4. РАЗРАБОТКА СТРУКТУРЫ И ОПРЕДЕЛЕНИЕ ФУНКЦИЙ СИСТЕМЫ",
        "4.1. Общая архитектура системы",
        "4.2. Основные функции системы",
        "4.3. Структура программных классов",
        "4.3.1. Модели Attack и Experiment",
        "4.3.2. Сервисные функции расчета",
        "4.3.3. Контроллеры Flask",
        "5. СТРУКТУРА ИНТЕРФЕЙСА",
        "6. СЦЕНАРИИ ПРОВЕДЕНИЯ ЭКСПЕРИМЕНТОВ",
        "7. РЕЗУЛЬТАТЫ ИССЛЕДОВАНИЯ",
        "ЗАКЛЮЧЕНИЕ",
        "БИБЛИОГРАФИЧЕСКИЙ СПИСОК",
        "ПРИЛОЖЕНИЕ А",
    ]
    page_numbers = [3, 3, 4, 5, 6, 7, 7, 7, 8, 8, 8, 8, 8, 11, 12, 17, 18, 18]
    for item, page_number in zip(items, page_numbers):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        p.add_run(f"{item}\t{page_number}")
    doc.add_page_break()


def build_report(data: dict[str, Any], assets: dict[str, Path]) -> None:
    doc = setup_document()
    add_cover(doc)
    add_contents(doc)

    attacks = sorted(data["attacks"], key=lambda item: (variant_number_for(item) or 99, item["attack_type"]))
    summaries = [experiment_summary(exp, experiment_rows(data["results"], exp["id"])) for exp in data["experiments"]]
    rep = next((e for e in data["experiments"] if variant_number_for(e) == 4 and e["attack_type"] == "linear" and e["p_single"] > 0.8 and e["n"] == 8), data["experiments"][0])
    rep_rows = experiment_rows(data["results"], rep["id"])
    matrix_payload = json.loads(next(m for m in data["matrices"] if int(m["exp_id"]) == int(rep["id"]))["data"])

    add_heading(doc, "ВВЕДЕНИЕ", 1)
    add_paragraph(doc, "В современных интеллектуальных сетях обработка данных, управление устройствами и обмен служебной информацией выполняются в распределенной среде. Рост числа подключенных узлов повышает требования к своевременному обнаружению компьютерных вторжений и уязвимостей, особенно в условиях противодействия тестированию.")
    add_paragraph(doc, "Целью курсовой работы является разработка и исследование Python-веб-приложения для моделирования вероятности обнаружения уязвимостей при одиночном и коллаборационном тестировании. В отличие от базовой версии отчета, в данной пояснительной записке приведен полный набор данных варианта 14: шесть конфигураций атак, двадцать четыре модельных эксперимента, таблицы базы данных, 2D- и 3D-графики, матрицы смежности и аналитические выводы.")
    add_paragraph(doc, "Объект исследования - процессы обнаружения уязвимостей в интеллектуальных сетях. Предмет исследования - вероятностные модели отказа тестирования, обнаружения уязвимостей и влияния параметров атак на эффективность защитной стратегии.")

    add_heading(doc, "1. ПОСТАНОВКА ЗАДАЧИ", 1)
    add_paragraph(doc, "Требуется исследовать влияние параметров интенсивности и продолжительности атак на вероятность отказа тестирования, а также определить эффективность одиночной и коллаборационной стратегий обнаружения уязвимостей.")
    add_paragraph(doc, "Вариант определяется порядковым номером студента I=14. По формулам методических указаний получены варианты атак 4, 7 и 11. Для таблицы вероятностей однократного обнаружения используется вариант 4: p(t)>0,5 равно 0,85, p(t)<0,5 равно 0,43.")
    add_table(
        doc,
        "Таблица 1.1 - Индивидуальные параметры атак варианта 14",
        ["Вариант", "Тип", "a", "b", "Формула"],
        [
            [variant, "Линейная", params["linear"]["a"], params["linear"]["b"], "pA(t)=a*t+b"]
            for variant, params in ATTACK_VARIANTS.items()
        ]
        + [
            [variant, "Экспоненциальная", params["exponential"]["a"], params["exponential"]["b"], "pA(t)=1-a*exp(-b*t)"]
            for variant, params in ATTACK_VARIANTS.items()
        ],
    )
    add_table(
        doc,
        "Таблица 1.2 - Вероятности однократного обнаружения",
        ["Режим", "Значение", "Назначение"],
        [["p(t)>0,5", "0,85", "Высокая вероятность обнаружения"], ["p(t)<0,5", "0,43", "Пониженная вероятность обнаружения"]],
    )
    add_note(doc, "Состав экспериментов", "Для каждой из шести атак выполнены четыре эксперимента: два значения p(t) и два набора мощности коллаборации n/k. Итого в базе данных хранится 24 эксперимента и 408 строк расчетных результатов.")

    add_heading(doc, "2. КРАТКИЕ ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ", 1)
    add_paragraph(doc, "Введем обозначения: A - осуществление атаки; R - атака обнаружена; U - осуществляется противодействие тестированию; W - противодействие обнаружено. Для анализа используются вероятности успешного обнаружения и вероятности отказа тестирования.")
    add_paragraph(doc, "Вероятность обнаружения уязвимости при одиночном тестировании вычисляется как P(p(t)) = p(t) * (1 - p(t))^(k-1). При коллаборационном тестировании используется биномиальная модель P(p(t,k)) = C(n,k) * p(t)^k * (1-p(t))^(n-k).")
    add_paragraph(doc, "Если злоумышленник оказывает противодействие, вводится вероятность отказа pA(отк)=p_i*pA(t). Тогда результирующая вероятность обнаружения корректируется множителем (1-pA(отк)).")
    add_table(
        doc,
        "Таблица 2.1 - Условные обозначения",
        ["Обозначение", "Расшифровка"],
        [
            ["t", "дискретный шаг времени, t=1..17"],
            ["p_i", "вероятность появления атаки выбранного типа"],
            ["p(t)", "вероятность однократного обнаружения уязвимости"],
            ["pA(t)", "вероятность противодействия или отказа тестирования во времени"],
            ["n", "общее число узлов"],
            ["k", "число тестирующих узлов"],
            ["P", "результирующая вероятность обнаружения"],
        ],
    )

    add_heading(doc, "3. РАЗРАБОТКА МОДЕЛИ ИССЛЕДОВАНИЯ, ОСНОВНЫЕ СООТНОШЕНИЯ", 1)
    add_paragraph(doc, "Программная модель реализована на Python с использованием Flask и SQLite. Веб-приложение хранит конфигурации атак, параметры экспериментов, расчетные результаты по каждому временному шагу и матрицы смежности для задачи покрытия.")
    add_paragraph(doc, "Расчетный контур состоит из функций probability_at, single_test, collab_test и with_counteraction. Они последовательно вычисляют профиль атаки, базовую вероятность обнаружения и вероятность обнаружения с учетом противодействия.")
    add_figure(doc, assets["attack_profiles"], "Рисунок 3.1 - Сравнение шести профилей атак варианта 14")
    add_figure(doc, assets["attack_surface"], "Рисунок 3.2 - 3D-поверхность профилей атак варианта 14")
    add_heading(doc, "3.1. Структура базы данных", 2)
    add_table(
        doc,
        "Таблица 3.1 - Структура базы данных приложения",
        ["Таблица", "Назначение", "Основные поля"],
        [
            ["attacks", "Конфигурации атак", "id, attack_type, a, b"],
            ["experiments", "Параметры модельных экспериментов", "attacks_id, p_single, p_ai, n, k"],
            ["experiment_results", "Результаты по шагам времени", "t, p_attack, p_single, p_collab, p_single_counter, p_collab_counter"],
            ["adjacency_matrices", "Матрица смежности и результат покрытия", "experiment_id, data"],
            ["matrix_edges", "Резервная таблица ребер", "adjacency_matrix_id, x, y, weight"],
        ],
    )
    add_table(
        doc,
        "Таблица 3.2 - Фактическое наполнение базы данных",
        ["Объект", "Количество"],
        [["Атаки", len(data["attacks"])], ["Эксперименты", len(data["experiments"])], ["Расчетные строки", len(data["results"])], ["Матрицы смежности", len(data["matrices"])]],
    )

    add_heading(doc, "4. РАЗРАБОТКА СТРУКТУРЫ И ОПРЕДЕЛЕНИЕ ФУНКЦИЙ СИСТЕМЫ", 1)
    add_heading(doc, "4.1. Общая архитектура системы", 2)
    add_paragraph(doc, "Система построена как локальное Flask-приложение. Уровень представления реализован HTML-шаблонами Jinja2 и CSS, уровень маршрутов - функциями Flask, уровень хранения - SQLite. Расчетные функции находятся в серверной части и вызываются при создании или изменении эксперимента.")
    add_table(
        doc,
        "Таблица 4.1 - Компоненты архитектуры",
        ["Компонент", "Роль"],
        [
            ["Flask routes", "обработка страниц атак, экспериментов и операций CRUD"],
            ["SQLite", "локальное хранение всех данных курсовой"],
            ["Jinja2 templates", "формирование интерфейса и таблиц"],
            ["Canvas JS", "отрисовка 2D и вращаемых 3D-графиков"],
            ["Pillow/python-docx", "генерация расширенного отчета"],
        ],
    )
    add_heading(doc, "4.2. Основные функции системы", 2)
    add_table(
        doc,
        "Таблица 4.2 - Функциональные возможности системы",
        ["Функция", "Описание"],
        [
            ["Управление атаками", "создание и просмотр линейных/экспоненциальных профилей"],
            ["Запуск экспериментов", "расчет P для заданных p(t), p_i, n, k"],
            ["Пересчет результатов", "автоматическая регенерация experiment_results и матрицы"],
            ["Визуализация", "2D-графики, 3D-поверхности, тепловые карты, таблицы"],
            ["Анализ", "сравнение режимов p(t)>0,5 и p(t)<0,5, формирование выводов"],
            ["Покрытие графа", "жадный алгоритм для матрицы смежности 15x15"],
        ],
    )
    add_heading(doc, "4.3. Структура программных классов", 2)
    add_heading(doc, "4.3.1. Модели Attack и Experiment", 3)
    add_paragraph(doc, "В Python-версии предметные сущности представлены таблицами attacks и experiments. Запись attacks хранит тип функции и параметры a, b. Запись experiments связывается с атакой и хранит значения p(t), p_i, n и k.")
    add_heading(doc, "4.3.2. Сервисные функции расчета", 3)
    add_paragraph(doc, "Функция run_experiment удаляет старые результаты эксперимента, рассчитывает значения для t=1..17 и формирует новую матрицу смежности. Такой подход гарантирует согласованность графиков, таблиц и аналитических выводов после любого изменения параметров.")
    add_heading(doc, "4.3.3. Контроллеры Flask", 3)
    add_paragraph(doc, "Маршруты /attacks и /experiments отвечают за списки объектов, маршруты /attacks/<id> и /experiments/<id> - за детальный анализ. CRUD-операции реализованы через POST-маршруты создания, обновления и удаления.")

    add_heading(doc, "5. СТРУКТУРА ИНТЕРФЕЙСА", 1)
    add_paragraph(doc, "Интерфейс состоит из двух основных разделов: «Атаки» и «Эксперименты». В разделе атак отображается общий 3D-график профилей варианта 14 и карточки всех шести конфигураций. В разделе экспериментов отображаются сводные показатели, 3D-поверхности для двух режимов p(t), а также карточки 24 экспериментов.")
    add_figure(doc, assets["collab_surface_high"], "Рисунок 5.1 - 3D-поверхность вероятности коллаборационного обнаружения при p=0,85")
    add_figure(doc, assets["collab_surface_low"], "Рисунок 5.2 - 3D-поверхность вероятности коллаборационного обнаружения при p=0,43")
    add_figure(doc, assets["collab_heatmap_high"], "Рисунок 5.3 - Тепловая карта P(p(t,k)) для режима p=0,85")
    add_figure(doc, assets["collab_heatmap_low"], "Рисунок 5.4 - Тепловая карта P(p(t,k)) для режима p=0,43")

    add_heading(doc, "6. СЦЕНАРИИ ПРОВЕДЕНИЯ ЭКСПЕРИМЕНТОВ", 1)
    add_paragraph(doc, "Сценарии сформированы полным перебором: 6 профилей атак умножаются на 2 значения p(t) и 2 набора n/k. Вероятность появления атаки принята p_i=0,33, что соответствует равномерному распределению трех типов атак.")
    scenario_rows = []
    for attack in attacks:
        for preset in EXPERIMENT_PRESETS:
            scenario_rows.append([
                attack_name(attack),
                fmt(preset["p_single"], 2),
                fmt(preset["p_ai"], 2),
                preset["n"],
                preset["k"],
                preset["label"],
            ])
    add_table(doc, "Таблица 6.1 - Полный план 24 экспериментов", ["Атака", "p(t)", "p_i", "n", "k", "Режим"], scenario_rows, font_size=8)
    add_figure(doc, assets["experiment_bar"], "Рисунок 6.1 - Средняя результативность Collab с учетом противодействия по 24 экспериментам")
    add_note(doc, "Интерпретация плана", "Пары n=5,k=3 и n=8,k=4 дают разные формы биномиального распределения. Поэтому даже при одинаковом p(t) коллаборационная вероятность может существенно отличаться.")

    add_heading(doc, "7. РЕЗУЛЬТАТЫ ИССЛЕДОВАНИЯ", 1)
    add_paragraph(doc, "В результате заполнения базы данных сформировано 24 эксперимента и 408 временных точек. Ниже приведены сводные таблицы и графики, отражающие влияние типа атаки, параметров p(t), p_i, n и k.")
    add_figure(doc, assets["attack_final_bar"], "Рисунок 7.1 - Вероятность pA(t) на конечном шаге t=17")
    add_figure(doc, assets["rep_strategy"], f"Рисунок 7.2 - Динамика стратегий для эксперимента «{experiment_name(rep)}»")
    add_figure(doc, assets["rep_surface"], "Рисунок 7.3 - 3D-поверхность расчетных показателей представительного эксперимента")
    summary_rows = [
        [
            row["name"],
            pct(row["max_attack"]),
            pct(row["max_fail"]),
            pct(row["base_single"]),
            pct(row["base_collab"]),
            pct(row["avg_single_counter"]),
            pct(row["avg_collab_counter"]),
        ]
        for row in summaries
    ]
    add_table(
        doc,
        "Таблица 7.1 - Сводные результаты 24 экспериментов",
        ["Эксперимент", "max pA", "max pA(отк)", "Single", "Collab", "avg Single'", "avg Collab'"],
        summary_rows,
        font_size=7,
    )
    rep_table_rows = [
        [
            row["t"],
            fmt(row["p_attack"], 4),
            fmt(float(rep["p_ai"]) * float(row["p_attack"]), 4),
            fmt(row["p_single"], 4),
            fmt(row["p_collab"], 4),
            fmt(row["p_single_counter"], 4),
            fmt(row["p_collab_counter"], 4),
        ]
        for row in rep_rows
    ]
    add_table(
        doc,
        f"Таблица 7.2 - Подробный протокол эксперимента «{experiment_name(rep)}»",
        ["t", "pA(t)", "pA(отк)", "Single", "Collab", "Single'", "Collab'"],
        rep_table_rows,
        font_size=8,
    )
    add_figure(doc, assets["matrix"], "Рисунок 7.4 - Матрица смежности 15x15 для представительного эксперимента")
    add_table(
        doc,
        "Таблица 7.3 - Результат жадного покрытия матрицы",
        ["Параметр", "Значение"],
        [["Размер матрицы", "15x15"], ["Выбранные строки покрытия", ", ".join(map(str, matrix_payload["cover"]))], ["Количество выбранных строк", len(matrix_payload["cover"])]],
    )
    best = max(summaries, key=lambda item: item["avg_collab_counter"])
    worst = min(summaries, key=lambda item: item["avg_collab_counter"])
    add_note(
        doc,
        "Вывод по экспериментам",
        f"Наибольшее среднее значение Collab' получено для сценария «{best['name']}» ({pct(best['avg_collab_counter'])}). Минимальное значение наблюдается для «{worst['name']}» ({pct(worst['avg_collab_counter'])}). Разница связана с формой биномиального распределения и ростом pA(t) у экспоненциальных профилей.",
    )
    add_paragraph(doc, "При p(t)=0,85 одиночный режим имеет высокую базовую вероятность на первом тесте, но при k=3 или k=4 его значение снижается из-за множителя (1-p)^(k-1). Коллаборационная стратегия чувствительна к отношению k/n: увеличение n без корректного выбора k может уменьшать вероятность точного обнаружения заданного числа успешных проверок.")
    add_paragraph(doc, "Экспоненциальная атака V11 демонстрирует наиболее быстрый рост pA(t) и уже на ранних шагах переходит в высокий уровень угрозы. Линейные атаки растут более равномерно, что облегчает прогнозирование и позволяет дольше сохранять приемлемую результативность обнаружения.")

    add_heading(doc, "ЗАКЛЮЧЕНИЕ", 1)
    add_paragraph(doc, "В ходе работы создано и исследовано Flask-приложение для моделирования обнаружения уязвимостей в интеллектуальных сетях. Для варианта 14 сформированы шесть атак, двадцать четыре эксперимента, матрицы смежности и полный набор расчетных результатов.")
    add_paragraph(doc, "Анализ показал, что тип атаки и параметры a, b существенно влияют на вероятность отказа тестирования. Наиболее опасными являются экспоненциальные профили с быстрым ростом вероятности pA(t). Коллаборационная стратегия эффективна при согласованном выборе n и k, однако не является автоматически лучшей при любых параметрах.")
    add_paragraph(doc, "Разработанный сайт и расширенный отчет позволяют проследить весь цикл исследования: от постановки задачи и математических формул до базы данных, интерфейса, графиков, 3D-поверхностей, таблиц результатов и интерпретации экспериментов.")

    add_heading(doc, "БИБЛИОГРАФИЧЕСКИЙ СПИСОК", 1)
    bibliography = [
        "Методические указания к выполнению курсовой работы по дисциплине «Технологии интеллектуальной защиты информации». Севастополь, 2026.",
        "Flask Documentation. Pallets Projects. URL: https://flask.palletsprojects.com/",
        "SQLite Documentation. URL: https://www.sqlite.org/docs.html",
        "Stallings W. Network Security Essentials: Applications and Standards. Pearson, 2017.",
        "Bishop M. Computer Security: Art and Science. Addison-Wesley, 2018.",
        "Goodfellow I., Bengio Y., Courville A. Deep Learning. MIT Press, 2016.",
    ]
    for index, item in enumerate(bibliography, 1):
        p = add_paragraph(doc, f"{index}. {item}")
        p.paragraph_format.first_line_indent = Cm(0)

    add_heading(doc, "ПРИЛОЖЕНИЕ А", 1)
    add_heading(doc, "Фрагменты программной реализации и протокол расчетов", 2)
    add_paragraph(doc, "В приложении приведен расширенный протокол контрольных временных шагов для всех 24 экспериментов. Он позволяет сопоставить исходные параметры с расчетными значениями pA(t), pA(отк), Single' и Collab'.")
    appendix_rows = []
    for experiment in data["experiments"]:
        rows_for_exp = experiment_rows(data["results"], experiment["id"])
        for row in [r for r in rows_for_exp if int(r["t"]) in {1, 5, 9, 13, 17}]:
            appendix_rows.append(
                [
                    experiment_name(experiment),
                    row["t"],
                    fmt(row["p_attack"], 4),
                    fmt(float(experiment["p_ai"]) * float(row["p_attack"]), 4),
                    fmt(row["p_single_counter"], 4),
                    fmt(row["p_collab_counter"], 4),
                    level(float(row["p_attack"])),
                ]
            )
    add_table(
        doc,
        "Таблица А.1 - Контрольные точки по всем экспериментам",
        ["Эксперимент", "t", "pA(t)", "pA(отк)", "Single'", "Collab'", "Уровень"],
        appendix_rows,
        font_size=7,
    )
    add_paragraph(doc, "Основные функции расчета в приложении:")
    code = [
        "pA(t)=a*t+b - линейная модель атаки;",
        "pA(t)=1-a*exp(-b*t) - экспоненциальная модель;",
        "P_single=p(t)*(1-p(t))^(k-1);",
        "P_collab=C(n,k)*p(t)^k*(1-p(t))^(n-k);",
        "P'= (1-p_i*pA(t))*P - учет противодействия.",
    ]
    for item in code:
        p = doc.add_paragraph(style=None)
        p.paragraph_format.first_line_indent = Cm(0)
        run = p.add_run(item)
        run.font.name = "Courier New"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")
        run.font.size = Pt(10)

    doc.save(DOCX_PATH)


def main() -> None:
    ensure_dirs()
    data = fetch_data()
    assets = generate_assets(data)
    build_report(data, assets)
    print(DOCX_PATH)


if __name__ == "__main__":
    main()
