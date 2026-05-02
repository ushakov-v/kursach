from __future__ import annotations

import json
import math
import random
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from flask import Flask, abort, flash, redirect, render_template, request, url_for


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATABASE = DATA_DIR / "kursach.sqlite3"

STUDENT_INDEX = 14
TIME_RANGE = list(range(1, 18))
CHART_COLORS = [
    "#2563eb",
    "#dc2626",
    "#059669",
    "#d97706",
    "#7c3aed",
    "#0891b2",
    "#e11d48",
    "#65a30d",
]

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

ATTACK_PROFILES = [
    {"key": "lin_n", "name": "Лин_Н", "attack_type": "linear", "a": 0.03, "b": 0.01},
    {"key": "lin_s", "name": "Лин_С", "attack_type": "linear", "a": 0.045, "b": 0.025},
    {"key": "lin_v", "name": "Лин_В", "attack_type": "linear", "a": 0.06, "b": 0.03},
    {"key": "exp_n", "name": "Exp_Н", "attack_type": "exponential", "a": 0.9, "b": 0.04},
    {"key": "exp_s", "name": "Exp_С", "attack_type": "exponential", "a": 0.7, "b": 0.07},
    {"key": "exp_v", "name": "Exp_В", "attack_type": "exponential", "a": 0.5, "b": 0.15},
]

LEVELS = [
    {"max": 0.4, "name": "Низкий", "color_class": "level-low"},
    {"max": 0.7, "name": "Средний", "color_class": "level-mid"},
    {"max": math.inf, "name": "Высокий", "color_class": "level-high"},
]


app = Flask(__name__)
app.config["SECRET_KEY"] = "kursach-flask-local"


def now_iso() -> str:
    return datetime.now().replace(microsecond=0).isoformat(sep=" ")


def clamp(value: float, low: float = 0.0, high: float = 1.0) -> float:
    return max(low, min(high, value))


def get_db() -> sqlite3.Connection:
    DATA_DIR.mkdir(exist_ok=True)
    connection = sqlite3.connect(DATABASE)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def init_db() -> None:
    DATA_DIR.mkdir(exist_ok=True)
    with get_db() as db:
        db.executescript(
            """
            CREATE TABLE IF NOT EXISTS attacks (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              attack_type TEXT NOT NULL,
              a REAL NOT NULL,
              b REAL NOT NULL,
              created_at TEXT NOT NULL,
              updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS experiments (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              attacks_id INTEGER NOT NULL,
              p_single REAL NOT NULL,
              p_ai REAL NOT NULL,
              n INTEGER NOT NULL,
              k INTEGER NOT NULL,
              created_at TEXT NOT NULL,
              updated_at TEXT NOT NULL,
              FOREIGN KEY(attacks_id) REFERENCES attacks(id)
            );

            CREATE TABLE IF NOT EXISTS experiment_results (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              experiment_id INTEGER NOT NULL,
              t INTEGER NOT NULL,
              p_attack REAL NOT NULL,
              p_single REAL NOT NULL,
              p_collab REAL NOT NULL,
              p_single_counter REAL NOT NULL,
              p_collab_counter REAL NOT NULL,
              created_at TEXT NOT NULL,
              updated_at TEXT NOT NULL,
              FOREIGN KEY(experiment_id) REFERENCES experiments(id)
            );

            CREATE TABLE IF NOT EXISTS adjacency_matrices (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              experiment_id INTEGER NOT NULL,
              data TEXT NOT NULL,
              created_at TEXT NOT NULL,
              updated_at TEXT NOT NULL,
              FOREIGN KEY(experiment_id) REFERENCES experiments(id)
            );

            CREATE TABLE IF NOT EXISTS matrix_edges (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              adjacency_matrix_id INTEGER NOT NULL,
              x INTEGER,
              y INTEGER,
              weight INTEGER,
              created_at TEXT NOT NULL,
              updated_at TEXT NOT NULL,
              FOREIGN KEY(adjacency_matrix_id) REFERENCES adjacency_matrices(id)
            );
            """
        )


def rows(sql: str, params: tuple[Any, ...] = ()) -> list[dict[str, Any]]:
    with get_db() as db:
        return [dict(row) for row in db.execute(sql, params).fetchall()]


def row(sql: str, params: tuple[Any, ...] = ()) -> dict[str, Any] | None:
    with get_db() as db:
        item = db.execute(sql, params).fetchone()
        return dict(item) if item else None


def execute(sql: str, params: tuple[Any, ...] = ()) -> int:
    with get_db() as db:
        cursor = db.execute(sql, params)
        db.commit()
        return int(cursor.lastrowid)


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
    attack = experiment.get("attack") if isinstance(experiment.get("attack"), dict) else experiment
    return (
        f"{attack_name(attack)}: "
        f"p={short_number(experiment['p_single'], 2)}, "
        f"p_i={short_number(experiment['p_ai'], 2)}, "
        f"n={experiment['n']}, k={experiment['k']}"
    )


NOTATION_LABELS = {
    "t": "шаг времени",
    "P": "вероятность",
    "P_A": "вероятность атаки",
    "P_F": "вероятность полного отказа",
    "p_i": "вероятность появления атаки",
    "k": "число тестировщиков",
    "n": "число узлов",
    "v": "вариант атаки",
    "q": "расчетный показатель",
    "i": "номер строки матрицы",
    "j": "номер столбца матрицы",
    "M": "значение элемента матрицы",
    "A": "pA(t)",
    "F": "p_i * pA(t)",
    "S": "Single",
    "S'": "Single с противодействием",
    "C": "Collab",
    "C'": "Collab с противодействием",
}


def notation_label(symbol: Any) -> str:
    key = str(symbol)
    if key in NOTATION_LABELS:
        return NOTATION_LABELS[key]
    if len(key) > 1 and key[0] in {"L", "E"} and key[1:].isdigit():
        attack_kind = "линейная атака" if key[0] == "L" else "экспоненциальная атака"
        return f"{attack_kind} варианта {key[1:]}"
    return ""


def probability_at(attack: dict[str, Any], t: int) -> float:
    if attack["attack_type"] == "linear":
        return clamp(float(attack["a"]) * t + float(attack["b"]))
    if attack["attack_type"] == "exponential":
        return clamp(1 - float(attack["a"]) * math.exp(-float(attack["b"]) * t))
    return 0.0


def probability_for(profile: dict[str, Any], t: int) -> float:
    if profile["attack_type"] == "linear":
        return clamp(profile["a"] * t + profile["b"])
    return clamp(1 - profile["a"] * math.exp(-profile["b"] * t))


def single_test(p_t: float, k: int) -> float:
    if p_t <= 0 or k <= 0:
        return 0.0
    return p_t * ((1 - p_t) ** (k - 1))


def choose(n: int, k: int) -> int:
    if k > n or k < 0:
        return 0
    return math.comb(n, k)


def collab_test(p_t: float, k: int, n: int) -> float:
    if p_t <= 0 or k <= 0 or n <= 0:
        return 0.0
    return choose(n, k) * (p_t**k) * ((1 - p_t) ** (n - k))


def with_counteraction(probability: float, p_fail: float) -> float:
    return (1 - clamp(p_fail)) * probability


def classification_meta(value: float) -> dict[str, Any]:
    return next(level for level in LEVELS if value < level["max"])


def classification_table() -> list[dict[str, Any]]:
    table = []
    for t in TIME_RANGE:
        item: dict[str, Any] = {"t": t}
        for profile in ATTACK_PROFILES:
            value = probability_for(profile, t)
            item[profile["key"]] = value
            item[f"{profile['key']}_meta"] = classification_meta(value)
        table.append(item)
    return table


def reference_failure_series() -> list[dict[str, Any]]:
    return [
        {"name": profile["name"], "data": [[t, probability_for(profile, t)] for t in TIME_RANGE]}
        for profile in ATTACK_PROFILES
    ]


def general_list_assignment(index: int) -> dict[str, Any]:
    n = (index % 11) + 1
    j = ((index + 3) % 11) + 1
    k = ((j + 3) % 11) + 1
    return {
        "list_index": index,
        "attack_variants": [n, j, k],
        "detection_variant": n,
        "detection_probabilities": SINGLE_DETECTION_VARIANTS[n],
    }


def current_assignment() -> dict[str, Any]:
    return general_list_assignment(STUDENT_INDEX)


def variant_attack_series_group(
    variant_numbers: list[int],
    attack_type: str,
) -> list[dict[str, Any]]:
    series = []
    for variant_number in variant_numbers:
        variant = ATTACK_VARIANTS[variant_number]
        params = variant[attack_type]
        data = []
        for t in TIME_RANGE:
            if attack_type == "linear":
                value = clamp(params["a"] * t + params["b"])
            else:
                value = clamp(1 - params["a"] * math.exp(-params["b"] * t))
            data.append([t, value])
        series.append({"name": f"Вариант {variant_number}", "data": data})
    return series


def variant_attack_surface_config() -> dict[str, Any]:
    assignment = current_assignment()
    z_labels = []
    values = []
    for variant_number in assignment["attack_variants"]:
        variant = ATTACK_VARIANTS[variant_number]
        for attack_type in ("linear", "exponential"):
            params = variant[attack_type]
            z_labels.append(f"{'L' if attack_type == 'linear' else 'E'}{variant_number}")
            row_values = []
            for t in TIME_RANGE:
                if attack_type == "linear":
                    value = clamp(params["a"] * t + params["b"])
                else:
                    value = clamp(1 - params["a"] * math.exp(-params["b"] * t))
                row_values.append(value)
            values.append(row_values)
    return chart3d_config(
        title=f"3D-поверхность профилей атак для варианта {STUDENT_INDEX}",
        x_labels=[str(t) for t in TIME_RANGE],
        z_labels=z_labels,
        values=values,
        x_title="t",
        z_title="v",
        y_title="P_A",
    )


def variant_attack_heatmap_config() -> dict[str, Any]:
    assignment = current_assignment()
    y_labels = []
    values = []
    for variant_number in assignment["attack_variants"]:
        variant = ATTACK_VARIANTS[variant_number]
        for attack_type in ("linear", "exponential"):
            params = variant[attack_type]
            y_labels.append(f"{'L' if attack_type == 'linear' else 'E'}{variant_number}")
            row_values = []
            for t in TIME_RANGE:
                if attack_type == "linear":
                    value = clamp(params["a"] * t + params["b"])
                else:
                    value = clamp(1 - params["a"] * math.exp(-params["b"] * t))
                row_values.append(value)
            values.append(row_values)
    return heatmap_config(
        title=f"Тепловая карта профилей атак для варианта {STUDENT_INDEX}",
        x_labels=[str(t) for t in TIME_RANGE],
        y_labels=y_labels,
        values=values,
        x_title="t",
        y_title="v",
        value_title="P_A",
    )


def failure_series_for(attack: dict[str, Any]) -> list[list[float]]:
    return [[t, probability_at(attack, t)] for t in TIME_RANGE]


def attack_surface_config(attack: dict[str, Any]) -> dict[str, Any]:
    p_ai_values = [0.1, 0.33, 0.66, 1.0]
    values = []
    for p_ai in p_ai_values:
        values.append([clamp(p_ai * probability_at(attack, t)) for t in TIME_RANGE])
    return chart3d_config(
        title=f"3D-профиль атаки #{attack['id']}: p(ai)*pA(t)",
        x_labels=[str(t) for t in TIME_RANGE],
        z_labels=[format_number(p_ai, 2) for p_ai in p_ai_values],
        values=values,
        x_title="t",
        z_title="p_i",
        y_title="P_F",
    )


def attack_heatmap_config(attack: dict[str, Any]) -> dict[str, Any]:
    p_ai_values = [0.1, 0.33, 0.66, 1.0]
    values = [
        [clamp(p_ai * probability_at(attack, t)) for t in TIME_RANGE]
        for p_ai in p_ai_values
    ]
    return heatmap_config(
        title=f"Тепловая карта отказа: {attack_name(attack)}",
        x_labels=[str(t) for t in TIME_RANGE],
        y_labels=[format_number(p_ai, 2) for p_ai in p_ai_values],
        values=values,
        x_title="t",
        y_title="p_i",
        value_title="P_F",
    )


def weighted_failure_series_by_type() -> dict[str, list[list[float]]]:
    def weighted(profiles: list[dict[str, Any]]) -> list[list[float]]:
        weight = 1.0 / 3
        return [
            [t, clamp(sum(weight * probability_for(profile, t) for profile in profiles))]
            for t in TIME_RANGE
        ]

    linear_profiles = [profile for profile in ATTACK_PROFILES if profile["attack_type"] == "linear"]
    exp_profiles = [profile for profile in ATTACK_PROFILES if profile["attack_type"] == "exponential"]
    return {"linear": weighted(linear_profiles), "exponential": weighted(exp_profiles)}


def collab_grid_for(p_t: float) -> list[dict[str, Any]]:
    grid = []
    for n in range(1, 9):
        values = {k: (collab_test(p_t, k, n) if k <= n else None) for k in range(1, 6)}
        grid.append({"n": n, "values": values})
    return grid


def collab_probability_surface_config(p_t: float, title: str | None = None) -> dict[str, Any]:
    values = []
    for n in range(1, 9):
        values.append([collab_test(p_t, k, n) if k <= n else 0.0 for k in range(1, 6)])
    return chart3d_config(
        title=title or f"3D-поверхность P(p(t,k)) при p(t)={format_number(p_t, 2)}",
        x_labels=[str(k) for k in range(1, 6)],
        z_labels=[str(n) for n in range(1, 9)],
        values=values,
        x_title="k",
        z_title="n",
        y_title="P",
    )


def collab_probability_heatmap_config(p_t: float, title: str | None = None) -> dict[str, Any]:
    values = []
    for n in range(1, 9):
        values.append([collab_test(p_t, k, n) if k <= n else None for k in range(1, 6)])
    return heatmap_config(
        title=title or f"Тепловая карта P(p(t,k)) при p(t)={format_number(p_t, 2)}",
        x_labels=[str(k) for k in range(1, 6)],
        y_labels=[str(n) for n in range(1, 9)],
        values=values,
        x_title="k",
        y_title="n",
        value_title="P",
    )


def experiment_surface_config(experiment: dict[str, Any], results: list[dict[str, Any]]) -> dict[str, Any]:
    values = [
        [float(result["p_attack"]) for result in results],
        [clamp(float(experiment["p_ai"]) * float(result["p_attack"])) for result in results],
        [float(result["p_single"]) for result in results],
        [float(result["p_single_counter"]) for result in results],
        [float(result["p_collab"]) for result in results],
        [float(result["p_collab_counter"]) for result in results],
    ]
    return chart3d_config(
        title=f"3D-результаты: {experiment_name(experiment)}",
        x_labels=[str(result["t"]) for result in results],
        z_labels=["A", "F", "S", "S'", "C", "C'"],
        values=values,
        x_title="t",
        z_title="q",
        y_title="P",
    )


def experiment_result_heatmap_config(experiment: dict[str, Any], results: list[dict[str, Any]]) -> dict[str, Any]:
    values = [
        [float(result["p_attack"]) for result in results],
        [clamp(float(experiment["p_ai"]) * float(result["p_attack"])) for result in results],
        [float(result["p_single"]) for result in results],
        [float(result["p_single_counter"]) for result in results],
        [float(result["p_collab"]) for result in results],
        [float(result["p_collab_counter"]) for result in results],
    ]
    return heatmap_config(
        title=f"Тепловая карта результатов: {experiment_name(experiment)}",
        x_labels=[str(result["t"]) for result in results],
        y_labels=["A", "F", "S", "S'", "C", "C'"],
        values=values,
        x_title="t",
        y_title="q",
        value_title="P",
    )


def generate_matrix() -> list[list[int]]:
    for _ in range(30):
        matrix = build_matrix()
        if all_columns_covered(matrix):
            return matrix
    return ensure_all_columns_covered(build_matrix())


def build_matrix() -> list[list[int]]:
    size = 15
    matrix = []
    for i in range(size):
        row_data = [0] * size
        degree = random.randint(1, 6)
        candidates = [j for j in range(size) if j != i]
        for j in random.sample(candidates, degree):
            row_data[j] = 1
        matrix.append(row_data)
    return matrix


def all_columns_covered(matrix: list[list[int]]) -> bool:
    return all(any(row_data[column] == 1 for row_data in matrix) for column in range(len(matrix)))


def ensure_all_columns_covered(matrix: list[list[int]]) -> list[list[int]]:
    size = len(matrix)
    uncovered_columns = [
        column
        for column in range(size)
        if not any(row_data[column] == 1 for row_data in matrix)
    ]
    for column in uncovered_columns:
        candidate_rows = [index for index in range(size) if index != column]
        row_index = random.choice(candidate_rows)
        if matrix[row_index].count(1) < 6:
            matrix[row_index][column] = 1
            continue
        removable = [
            index
            for index, value in enumerate(matrix[row_index])
            if value == 1 and index != column
        ]
        if removable:
            matrix[row_index][random.choice(removable)] = 0
        matrix[row_index][column] = 1
    return matrix


def greedy_cover(matrix: list[list[int]]) -> list[int]:
    size = len(matrix)
    uncovered = list(range(size))
    selected_rows = []
    while uncovered:
        best_row = None
        best_cover: list[int] = []
        for index, row_data in enumerate(matrix):
            if index in selected_rows:
                continue
            covers = [column for column in uncovered if row_data[column] == 1]
            if len(covers) > len(best_cover):
                best_cover = covers
                best_row = index
        if best_row is None or not best_cover:
            break
        selected_rows.append(best_row)
        uncovered = [column for column in uncovered if column not in best_cover]
    return selected_rows


def get_attack_or_404(attack_id: int) -> dict[str, Any]:
    attack = row("SELECT * FROM attacks WHERE id = ?", (attack_id,))
    if not attack:
        abort(404)
    return attack


def get_experiment_or_404(experiment_id: int) -> dict[str, Any]:
    experiment = row("SELECT * FROM experiments WHERE id = ?", (experiment_id,))
    if not experiment:
        abort(404)
    attack = row("SELECT * FROM attacks WHERE id = ?", (experiment["attacks_id"],))
    matrix = row("SELECT * FROM adjacency_matrices WHERE experiment_id = ?", (experiment_id,))
    experiment["attack"] = attack
    experiment["adjacency_matrix"] = matrix
    if matrix:
        experiment["matrix_data"] = json.loads(matrix["data"])
    else:
        experiment["matrix_data"] = None
    return experiment


def run_experiment(experiment_id: int) -> None:
    experiment = get_experiment_or_404(experiment_id)
    attack = experiment["attack"]
    if not attack:
        return

    created = now_iso()
    with get_db() as db:
        db.execute("DELETE FROM experiment_results WHERE experiment_id = ?", (experiment_id,))
        db.execute("DELETE FROM adjacency_matrices WHERE experiment_id = ?", (experiment_id,))

        for t in TIME_RANGE:
            attack_prob = probability_at(attack, t)
            detect_prob = clamp(float(experiment["p_single"]))
            p_single = single_test(detect_prob, int(experiment["k"]))
            p_collab = collab_test(detect_prob, int(experiment["k"]), int(experiment["n"]))
            p_fail = float(experiment["p_ai"]) * attack_prob
            db.execute(
                """
                INSERT INTO experiment_results (
                  experiment_id, t, p_attack, p_single, p_collab,
                  p_single_counter, p_collab_counter, created_at, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    experiment_id,
                    t,
                    attack_prob,
                    p_single,
                    p_collab,
                    with_counteraction(p_single, p_fail),
                    with_counteraction(p_collab, p_fail),
                    created,
                    created,
                ),
            )

        matrix = generate_matrix()
        matrix_payload = json.dumps({"matrix": matrix, "cover": greedy_cover(matrix)}, ensure_ascii=False)
        db.execute(
            """
            INSERT INTO adjacency_matrices (experiment_id, data, created_at, updated_at)
            VALUES (?, ?, ?, ?)
            """,
            (experiment_id, matrix_payload, created, created),
        )
        db.commit()


def comparison_analysis(experiment: dict[str, Any], assignment_index: int = STUDENT_INDEX) -> dict[str, Any]:
    probabilities = general_list_assignment(assignment_index)["detection_probabilities"]
    rows_data = []
    for t in TIME_RANGE:
        attack_prob = probability_at(experiment["attack"], t)
        p_fail = float(experiment["p_ai"]) * attack_prob
        high_detect = with_counteraction(
            collab_test(probabilities["high"], int(experiment["k"]), int(experiment["n"])),
            p_fail,
        )
        low_detect = with_counteraction(
            collab_test(probabilities["low"], int(experiment["k"]), int(experiment["n"])),
            p_fail,
        )
        rows_data.append(
            {
                "t": t,
                "p_attack": attack_prob,
                "p_fail": p_fail,
                "high_detect": high_detect,
                "low_detect": low_detect,
                "detection_gap": high_detect - low_detect,
            }
        )

    series = {
        "high": [
            {"name": "Вероятность атаки pA(t)", "data": [[r["t"], r["p_attack"]] for r in rows_data]},
            {
                "name": "Вероятность обнаружения P(pA(t), p(t,k))",
                "data": [[r["t"], r["high_detect"]] for r in rows_data],
            },
        ],
        "low": [
            {"name": "Вероятность атаки pA(t)", "data": [[r["t"], r["p_attack"]] for r in rows_data]},
            {
                "name": "Вероятность обнаружения P(pA(t), p(t,k))",
                "data": [[r["t"], r["low_detect"]] for r in rows_data],
            },
        ],
    }
    return {
        "detection_probabilities": probabilities,
        "rows": rows_data,
        "series": series,
        "insights": comparison_insights(rows_data, probabilities),
    }


def comparison_insights(rows_data: list[dict[str, Any]], probabilities: dict[str, float]) -> list[str]:
    peak_attack = max(rows_data, key=lambda item: item["p_attack"])
    high_avg = average(rows_data, "high_detect")
    low_avg = average(rows_data, "low_detect")
    best_gap = max(rows_data, key=lambda item: item["detection_gap"])
    medium_step = next((item["t"] for item in rows_data if item["p_attack"] >= 0.4), None)
    high_step = next((item["t"] for item in rows_data if item["p_attack"] >= 0.7), None)

    level_sentence = ""
    if medium_step:
        level_sentence += f" Уровень средней интенсивности атаки достигается начиная с t={medium_step}."
    if high_step:
        level_sentence += f" Высокий уровень достигается начиная с t={high_step}."

    return [
        (
            f"В режиме p(t)={probabilities['high']} средняя вероятность обнаружения при "
            f"коллаборационной стратегии составляет {format_number(high_avg, 4)}. "
            f"Это выше, чем в режиме p(t)={probabilities['low']}, где средняя вероятность "
            f"равна {format_number(low_avg, 4)}."
        ),
        (
            f"Переход от режима p(t)={probabilities['high']} к p(t)={probabilities['low']} "
            f"уменьшает вероятность обнаружения на каждом шаге. Наибольшая разница наблюдается "
            f"при t={best_gap['t']} и составляет {format_number(best_gap['detection_gap'], 4)}."
        ),
        (
            f"Максимальная вероятность атаки pA(t) достигается на шаге t={peak_attack['t']} "
            f"и составляет {format_number(peak_attack['p_attack'], 4)}.{level_sentence}"
        ),
        (
            "Так как вероятность атаки с ростом времени увеличивается, а итоговая вероятность "
            "обнаружения рассчитывается с учетом противодействия, на поздних шагах моделирования "
            "видно снижение эффективности обнаружения."
        ),
    ]


def runtime_comparison_analysis(experiment: dict[str, Any]) -> dict[str, Any]:
    base_single = single_test(float(experiment["p_single"]), int(experiment["k"]))
    base_collab = collab_test(float(experiment["p_single"]), int(experiment["k"]), int(experiment["n"]))
    rows_data = []
    for t in TIME_RANGE:
        attack_prob = probability_at(experiment["attack"], t)
        p_fail = float(experiment["p_ai"]) * attack_prob
        single_counter = with_counteraction(base_single, p_fail)
        collab_counter = with_counteraction(base_collab, p_fail)
        rows_data.append(
            {
                "t": t,
                "p_attack": attack_prob,
                "p_fail": p_fail,
                "single_base": base_single,
                "collab_base": base_collab,
                "single_counter": single_counter,
                "collab_counter": collab_counter,
                "single_loss": base_single - single_counter,
                "collab_loss": base_collab - collab_counter,
                "counter_advantage": collab_counter - single_counter,
            }
        )

    return {
        "rows": rows_data,
        "base_single": base_single,
        "base_collab": base_collab,
        "series": {
            "single": [
                {"name": "Single без противодействия", "data": [[r["t"], r["single_base"]] for r in rows_data]},
                {"name": "Single с противодействием", "data": [[r["t"], r["single_counter"]] for r in rows_data]},
                {"name": "pA(отк)", "data": [[r["t"], r["p_fail"]] for r in rows_data]},
            ],
            "collab": [
                {"name": "Collab без противодействия", "data": [[r["t"], r["collab_base"]] for r in rows_data]},
                {"name": "Collab с противодействием", "data": [[r["t"], r["collab_counter"]] for r in rows_data]},
                {"name": "pA(отк)", "data": [[r["t"], r["p_fail"]] for r in rows_data]},
            ],
            "counter_compare": [
                {"name": "Single с противодействием", "data": [[r["t"], r["single_counter"]] for r in rows_data]},
                {"name": "Collab с противодействием", "data": [[r["t"], r["collab_counter"]] for r in rows_data]},
            ],
        },
        "insights": runtime_insights(rows_data, base_single, base_collab),
    }


def runtime_insights(rows_data: list[dict[str, Any]], base_single: float, base_collab: float) -> list[str]:
    max_fail = max(rows_data, key=lambda item: item["p_fail"])
    max_single_loss = max(rows_data, key=lambda item: item["single_loss"])
    max_collab_loss = max(rows_data, key=lambda item: item["collab_loss"])
    max_advantage = max(rows_data, key=lambda item: item["counter_advantage"])
    avg_single_counter = average(rows_data, "single_counter")
    avg_collab_counter = average(rows_data, "collab_counter")
    better_steps = sum(1 for item in rows_data if item["counter_advantage"] > 0)

    return [
        (
            f"Базовая вероятность одиночного обнаружения без противодействия составляет "
            f"{format_number(base_single, 4)}, а базовая вероятность коллаборационного "
            f"обнаружения - {format_number(base_collab, 4)}."
        ),
        (
            f"Средняя вероятность обнаружения с учетом противодействия равна "
            f"{format_number(avg_single_counter, 4)} для Single и "
            f"{format_number(avg_collab_counter, 4)} для Collab. Коллаборационный режим "
            f"превосходит одиночный на {better_steps} из {len(rows_data)} шагов."
        ),
        (
            f"Максимальная вероятность отказа тестирования pA(отк) достигается на шаге "
            f"t={max_fail['t']} и составляет {format_number(max_fail['p_fail'], 4)}."
        ),
        (
            f"Наибольшее снижение одиночной вероятности наблюдается на шаге "
            f"t={max_single_loss['t']} и составляет {format_number(max_single_loss['single_loss'], 4)}. "
            f"Для Collab максимум снижения достигается на шаге t={max_collab_loss['t']} "
            f"и составляет {format_number(max_collab_loss['collab_loss'], 4)}."
        ),
        (
            f"Наибольший выигрыш коллаборационной стратегии достигается на шаге "
            f"t={max_advantage['t']} и составляет {format_number(max_advantage['counter_advantage'], 4)}."
        ),
    ]


def average(items: list[dict[str, Any]], key: str) -> float:
    return sum(float(item[key]) for item in items) / len(items)


def parse_float(value: str, label: str, errors: list[str]) -> float | None:
    try:
        return float(str(value).replace(",", "."))
    except (TypeError, ValueError):
        errors.append(f"{label}: укажите число")
        return None


def parse_int(value: str, label: str, errors: list[str]) -> int | None:
    try:
        return int(value)
    except (TypeError, ValueError):
        errors.append(f"{label}: укажите целое число")
        return None


def attack_form_data() -> tuple[dict[str, Any], list[str]]:
    errors: list[str] = []
    attack_type = request.form.get("attack_type", "")
    a = parse_float(request.form.get("a", ""), "Параметр A", errors)
    b = parse_float(request.form.get("b", ""), "Параметр B", errors)
    if attack_type not in {"linear", "exponential"}:
        errors.append("Тип атаки: выберите линейную или экспоненциальную атаку")
    return {"attack_type": attack_type, "a": a, "b": b}, errors


def experiment_form_data() -> tuple[dict[str, Any], list[str]]:
    errors: list[str] = []
    attacks_id = parse_int(request.form.get("attacks_id", ""), "Конфигурация атаки", errors)
    p_single = parse_float(request.form.get("p_single", ""), "p(t)", errors)
    p_ai = parse_float(request.form.get("p_ai", ""), "p(ai)", errors)
    n = parse_int(request.form.get("n", ""), "Количество узлов N", errors)
    k = parse_int(request.form.get("k", ""), "Количество тестировщиков K", errors)

    if attacks_id is not None and not row("SELECT id FROM attacks WHERE id = ?", (attacks_id,)):
        errors.append("Конфигурация атаки: выбранная запись не найдена")
    if p_single is not None and not 0 <= p_single <= 1:
        errors.append("p(t) должен быть в диапазоне от 0 до 1")
    if p_ai is not None and not 0 <= p_ai <= 1:
        errors.append("p(ai) должен быть в диапазоне от 0 до 1")
    if n is not None and not 1 <= n <= 8:
        errors.append("N должен быть целым числом от 1 до 8")
    if k is not None and not 1 <= k <= 5:
        errors.append("K должен быть целым числом от 1 до 5")
    if n is not None and k is not None and k > n:
        errors.append("K не может быть больше количества узлов N")

    return {"attacks_id": attacks_id, "p_single": p_single, "p_ai": p_ai, "n": n, "k": k}, errors


@app.template_filter("fmt")
def format_number(value: Any, precision: int = 4) -> str:
    if value is None:
        return "—"
    try:
        return f"{float(value):.{precision}f}"
    except (TypeError, ValueError):
        return str(value)


@app.template_filter("pct")
def format_percent(value: Any, precision: int = 1) -> str:
    if value is None:
        return "—"
    return f"{float(value) * 100:.{precision}f}%"


def probability_level_class(value: float | None, positive_high: bool = True) -> str:
    if value is None:
        return "prob-neutral"
    numeric_value = float(value)
    if positive_high:
        if numeric_value < 0.4:
            return "prob-danger"
        if numeric_value < 0.7:
            return "prob-warn"
        return "prob-good"
    if numeric_value < 0.4:
        return "prob-good"
    if numeric_value < 0.7:
        return "prob-warn"
    return "prob-danger"


def normalize_chart_series(series: Any) -> list[dict[str, Any]]:
    if not isinstance(series, list):
        return []
    if all(is_chart_point(item) for item in series):
        return [{"name": "Серия 1", "data": normalize_points(series)}]
    normalized = []
    for index, item in enumerate(series):
        if not isinstance(item, dict) or "data" not in item:
            continue
        normalized.append(
            {
                "name": item.get("name") or f"Серия {index + 1}",
                "data": normalize_points(item.get("data", [])),
            }
        )
    return normalized


def is_chart_point(item: Any) -> bool:
    return (
        isinstance(item, (list, tuple))
        and len(item) == 2
        and is_number(item[0])
        and is_number(item[1])
    )


def normalize_points(points: list[Any]) -> list[dict[str, float]]:
    normalized = []
    for point in points:
        if is_chart_point(point):
            normalized.append({"x": float(point[0]), "y": float(point[1])})
    return normalized


def is_number(value: Any) -> bool:
    try:
        float(value)
        return True
    except (TypeError, ValueError):
        return False


def adaptive_chart_range(values: list[float]) -> tuple[float, float]:
    if not values:
        return 0.0, 1.0
    raw_min = min(values)
    raw_max = max(values)
    spread = raw_max - raw_min
    if abs(spread) < 1e-9:
        padding = max(abs(raw_max) * 0.15, 0.001)
    else:
        padding = max(spread * 0.12, abs(raw_max) * 0.03, 0.001)
    return max(raw_min - padding, 0.0), min(raw_max + padding, 1.0)


def chart_config(
    series: Any,
    title: str = "",
    xtitle: str = "t",
    ytitle: str = "P",
    points: bool = False,
) -> dict[str, Any]:
    normalized = normalize_chart_series(series)
    values = [point["y"] for item in normalized for point in item["data"]]
    y_min, y_max = adaptive_chart_range(values)
    datasets = []
    for index, item in enumerate(normalized):
        datasets.append(
            {
                "label": item["name"],
                "data": item["data"],
                "color": CHART_COLORS[index % len(CHART_COLORS)],
            }
        )
    return {
        "title": title,
        "xtitle": xtitle,
        "ytitle": ytitle,
        "showPoints": points,
        "yMin": y_min,
        "yMax": y_max,
        "datasets": datasets,
    }


def chart3d_config(
    title: str,
    x_labels: list[str],
    z_labels: list[str],
    values: list[list[float | None]],
    x_title: str,
    z_title: str,
    y_title: str,
) -> dict[str, Any]:
    numeric_values = [
        float(value)
        for row_values in values
        for value in row_values
        if value is not None
    ]
    y_min, y_max = adaptive_chart_range(numeric_values)
    return {
        "title": title,
        "xLabels": x_labels,
        "zLabels": z_labels,
        "xTitle": x_title,
        "zTitle": z_title,
        "yTitle": y_title,
        "yMin": y_min,
        "yMax": y_max,
        "values": values,
    }


def heatmap_config(
    title: str,
    x_labels: list[str],
    y_labels: list[str],
    values: list[list[float | int | None]],
    x_title: str,
    y_title: str,
    value_title: str = "P",
    min_value: float = 0.0,
    max_value: float = 1.0,
    highlight_rows: list[int] | None = None,
) -> dict[str, Any]:
    normalized_values = [
        [None if value is None else float(value) for value in row_values]
        for row_values in values
    ]
    numeric_values = [
        value
        for row_values in normalized_values
        for value in row_values
        if value is not None
    ]
    if numeric_values:
        value_min = min(min_value, min(numeric_values))
        value_max = max(max_value, max(numeric_values))
    else:
        value_min = min_value
        value_max = max_value
    return {
        "title": title,
        "xLabels": x_labels,
        "yLabels": y_labels,
        "xTitle": x_title,
        "yTitle": y_title,
        "valueTitle": value_title,
        "minValue": value_min,
        "maxValue": value_max,
        "highlightRows": highlight_rows or [],
        "values": normalized_values,
    }


app.jinja_env.globals.update(
    STUDENT_INDEX=STUDENT_INDEX,
    ATTACK_VARIANTS=ATTACK_VARIANTS,
    attack_type_label=attack_type_label,
    attack_name=attack_name,
    experiment_name=experiment_name,
    notation_label=notation_label,
    chart_config=chart_config,
    chart3d_config=chart3d_config,
    heatmap_config=heatmap_config,
    probability_level_class=probability_level_class,
)


@app.route("/")
def home() -> Any:
    return redirect(url_for("attacks_index"))


@app.route("/attacks")
def attacks_index() -> str:
    attacks = rows("SELECT * FROM attacks ORDER BY created_at DESC, id DESC")
    return render_template(
        "attacks/index.html",
        attacks=attacks,
        assignment=current_assignment(),
        variant_attack_surface=variant_attack_surface_config(),
        variant_attack_heatmap=variant_attack_heatmap_config(),
    )


@app.route("/attacks/new")
def attack_new() -> str:
    return render_template(
        "attacks/form.html",
        attack={
            "attack_type": "linear",
            "a": ATTACK_VARIANTS[4]["linear"]["a"],
            "b": ATTACK_VARIANTS[4]["linear"]["b"],
        },
        errors=[],
        action=url_for("attack_create"),
        title="Настройка новой атаки",
        subtitle="Установите параметры для вашего эксперимента по безопасности.",
        submit_label="Сохранить атаку",
    )


@app.post("/attacks")
def attack_create() -> Any:
    attack, errors = attack_form_data()
    if errors:
        return (
            render_template(
                "attacks/form.html",
                attack=attack,
                errors=errors,
                action=url_for("attack_create"),
                title="Настройка новой атаки",
                subtitle="Проверьте введенные параметры.",
                submit_label="Сохранить атаку",
            ),
            422,
        )
    created = now_iso()
    attack_id = execute(
        """
        INSERT INTO attacks (attack_type, a, b, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?)
        """,
        (attack["attack_type"], attack["a"], attack["b"], created, created),
    )
    flash("Атака успешно создана.")
    return redirect(url_for("attack_show", attack_id=attack_id))


@app.route("/attacks/<int:attack_id>")
def attack_show(attack_id: int) -> str:
    attack = get_attack_or_404(attack_id)
    assignment = current_assignment()
    return render_template(
        "attacks/show.html",
        attack=attack,
        classification_table=classification_table(),
        reference_failure_series=reference_failure_series(),
        failure_series=failure_series_for(attack),
        attack_surface=attack_surface_config(attack),
        attack_heatmap=attack_heatmap_config(attack),
        weighted_failure_by_type=weighted_failure_series_by_type(),
        assignment=assignment,
        variant_linear_series=variant_attack_series_group(assignment["attack_variants"], "linear"),
        variant_exponential_series=variant_attack_series_group(assignment["attack_variants"], "exponential"),
    )


@app.route("/attacks/<int:attack_id>/edit")
def attack_edit(attack_id: int) -> str:
    attack = get_attack_or_404(attack_id)
    return render_template(
        "attacks/form.html",
        attack=attack,
        errors=[],
        action=url_for("attack_update", attack_id=attack_id),
        title="Редактирование атаки",
        subtitle=f"Изменение параметров для типа: {attack_type_label(attack['attack_type'])}",
        submit_label="Сохранить атаку",
    )


@app.post("/attacks/<int:attack_id>")
def attack_update(attack_id: int) -> Any:
    get_attack_or_404(attack_id)
    attack, errors = attack_form_data()
    if errors:
        attack["id"] = attack_id
        return (
            render_template(
                "attacks/form.html",
                attack=attack,
                errors=errors,
                action=url_for("attack_update", attack_id=attack_id),
                title="Редактирование атаки",
                subtitle="Проверьте введенные параметры.",
                submit_label="Сохранить атаку",
            ),
            422,
        )
    execute(
        "UPDATE attacks SET attack_type = ?, a = ?, b = ?, updated_at = ? WHERE id = ?",
        (attack["attack_type"], attack["a"], attack["b"], now_iso(), attack_id),
    )
    flash("Атака успешно обновлена.")
    return redirect(url_for("attack_show", attack_id=attack_id))


@app.post("/attacks/<int:attack_id>/delete")
def attack_delete(attack_id: int) -> Any:
    get_attack_or_404(attack_id)
    with get_db() as db:
        experiment_ids = [
            item["id"]
            for item in db.execute("SELECT id FROM experiments WHERE attacks_id = ?", (attack_id,)).fetchall()
        ]
        for experiment_id in experiment_ids:
            db.execute("DELETE FROM experiment_results WHERE experiment_id = ?", (experiment_id,))
            db.execute("DELETE FROM adjacency_matrices WHERE experiment_id = ?", (experiment_id,))
            db.execute("DELETE FROM experiments WHERE id = ?", (experiment_id,))
        db.execute("DELETE FROM attacks WHERE id = ?", (attack_id,))
        db.commit()
    flash("Атака и связанные эксперименты удалены.")
    return redirect(url_for("attacks_index"))


@app.route("/experiments")
def experiments_index() -> str:
    experiments = rows(
        """
        SELECT experiments.*, attacks.attack_type, attacks.a, attacks.b
        FROM experiments
        LEFT JOIN attacks ON attacks.id = experiments.attacks_id
        ORDER BY experiments.created_at DESC, experiments.id DESC
        """
    )
    avg_n = round(sum(item["n"] for item in experiments) / len(experiments)) if experiments else 0
    avg_connectivity = (
        sum(item["k"] / item["n"] for item in experiments if item["n"] > 0) / len(experiments)
        if experiments
        else 0
    )
    return render_template(
        "experiments/index.html",
        experiments=experiments,
        avg_n=avg_n,
        avg_connectivity=avg_connectivity,
        assignment=current_assignment(),
        detection_surface_high=collab_probability_surface_config(
            current_assignment()["detection_probabilities"]["high"],
            "3D-поверхность P(p(t,k)) при p(t)=0.85",
        ),
        detection_surface_low=collab_probability_surface_config(
            current_assignment()["detection_probabilities"]["low"],
            "3D-поверхность P(p(t,k)) при p(t)=0.43",
        ),
        detection_heatmap_high=collab_probability_heatmap_config(
            current_assignment()["detection_probabilities"]["high"],
            "Тепловая карта P(p(t,k)) при p(t)=0.85",
        ),
        detection_heatmap_low=collab_probability_heatmap_config(
            current_assignment()["detection_probabilities"]["low"],
            "Тепловая карта P(p(t,k)) при p(t)=0.43",
        ),
    )


@app.route("/experiments/new")
def experiment_new() -> str:
    attacks = rows("SELECT * FROM attacks ORDER BY created_at DESC, id DESC")
    if not attacks:
        flash("Сначала создайте конфигурацию атаки.")
    return render_template(
        "experiments/form.html",
        experiment={
            "attacks_id": "",
            "p_single": current_assignment()["detection_probabilities"]["high"],
            "p_ai": round(1 / 3, 2),
            "n": 8,
            "k": 4,
        },
        attacks=attacks,
        errors=[],
        action=url_for("experiment_create"),
        title="Запуск новой симуляции",
        subtitle="Определите параметры для анализа безопасности вашего графа.",
        submit_label="Запустить симуляцию",
    )


@app.post("/experiments")
def experiment_create() -> Any:
    experiment, errors = experiment_form_data()
    attacks = rows("SELECT * FROM attacks ORDER BY created_at DESC, id DESC")
    if errors:
        return (
            render_template(
                "experiments/form.html",
                experiment=experiment,
                attacks=attacks,
                errors=errors,
                action=url_for("experiment_create"),
                title="Запуск новой симуляции",
                subtitle="Проверьте введенные параметры.",
                submit_label="Запустить симуляцию",
            ),
            422,
        )
    created = now_iso()
    experiment_id = execute(
        """
        INSERT INTO experiments (attacks_id, p_single, p_ai, n, k, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            experiment["attacks_id"],
            experiment["p_single"],
            experiment["p_ai"],
            experiment["n"],
            experiment["k"],
            created,
            created,
        ),
    )
    run_experiment(experiment_id)
    flash("Эксперимент успешно создан.")
    return redirect(url_for("experiment_show", experiment_id=experiment_id))


@app.route("/experiments/<int:experiment_id>")
def experiment_show(experiment_id: int) -> str:
    experiment = get_experiment_or_404(experiment_id)
    results = rows(
        "SELECT * FROM experiment_results WHERE experiment_id = ? ORDER BY t ASC",
        (experiment_id,),
    )
    single_base_by_k = [[k, single_test(float(experiment["p_single"]), k)] for k in range(1, 6)]
    collab_base_by_n = []
    for n in range(1, 9):
        data = [[k, collab_test(float(experiment["p_single"]), k, n)] for k in range(1, 6) if k <= n]
        if data:
            collab_base_by_n.append({"name": f"n={n}", "data": data})
    return render_template(
        "experiments/show.html",
        experiment=experiment,
        results=results,
        collab_grid=collab_grid_for(float(experiment["p_single"])),
        comparison_analysis=comparison_analysis(experiment),
        runtime_comparison_analysis=runtime_comparison_analysis(experiment),
        single_base_by_k=single_base_by_k,
        collab_base_by_n=collab_base_by_n,
        experiment_surface=experiment_surface_config(experiment, results),
        experiment_heatmap=experiment_result_heatmap_config(experiment, results),
        collab_heatmap=collab_probability_heatmap_config(
            float(experiment["p_single"]),
            f"Тепловая карта P(p(t,k)) при p(t)={format_number(experiment['p_single'], 2)}",
        ),
    )


@app.route("/experiments/<int:experiment_id>/edit")
def experiment_edit(experiment_id: int) -> str:
    experiment = get_experiment_or_404(experiment_id)
    attacks = rows("SELECT * FROM attacks ORDER BY created_at DESC, id DESC")
    return render_template(
        "experiments/form.html",
        experiment=experiment,
        attacks=attacks,
        errors=[],
        action=url_for("experiment_update", experiment_id=experiment_id),
        title="Перенастройка симуляции",
        subtitle=f"Корректировка параметров: {experiment_name(experiment)}.",
        submit_label="Запустить симуляцию",
    )


@app.post("/experiments/<int:experiment_id>")
def experiment_update(experiment_id: int) -> Any:
    get_experiment_or_404(experiment_id)
    experiment, errors = experiment_form_data()
    attacks = rows("SELECT * FROM attacks ORDER BY created_at DESC, id DESC")
    if errors:
        experiment["id"] = experiment_id
        return (
            render_template(
                "experiments/form.html",
                experiment=experiment,
                attacks=attacks,
                errors=errors,
                action=url_for("experiment_update", experiment_id=experiment_id),
                title="Перенастройка симуляции",
                subtitle="Проверьте введенные параметры.",
                submit_label="Запустить симуляцию",
            ),
            422,
        )
    execute(
        """
        UPDATE experiments
        SET attacks_id = ?, p_single = ?, p_ai = ?, n = ?, k = ?, updated_at = ?
        WHERE id = ?
        """,
        (
            experiment["attacks_id"],
            experiment["p_single"],
            experiment["p_ai"],
            experiment["n"],
            experiment["k"],
            now_iso(),
            experiment_id,
        ),
    )
    run_experiment(experiment_id)
    flash("Эксперимент успешно обновлен.")
    return redirect(url_for("experiment_show", experiment_id=experiment_id))


@app.post("/experiments/<int:experiment_id>/delete")
def experiment_delete(experiment_id: int) -> Any:
    get_experiment_or_404(experiment_id)
    with get_db() as db:
        db.execute("DELETE FROM experiment_results WHERE experiment_id = ?", (experiment_id,))
        db.execute("DELETE FROM adjacency_matrices WHERE experiment_id = ?", (experiment_id,))
        db.execute("DELETE FROM experiments WHERE id = ?", (experiment_id,))
        db.commit()
    flash("Эксперимент удален.")
    return redirect(url_for("experiments_index"))


init_db()


if __name__ == "__main__":
    app.run(debug=True)
