from __future__ import annotations

import ast
import html
import importlib.util
import json
import math
import sys
import tempfile
from pathlib import Path
import zipfile
from xml.etree import ElementTree as ET

import csv
from io import BytesIO, StringIO

import streamlit as st

BASE_DIR = Path(__file__).resolve().parent
BUILDER_PATH = BASE_DIR / "Advanced Builder.py"
PLAYER_NAMES_CACHE_PATH = BASE_DIR / ".player_names_cache.json"
TEAM_NAME_FIXES = {
    "NY Boulders": "New York Boulders",
}


def load_builder_module() -> object:
    spec = importlib.util.spec_from_file_location("advanced_builder", str(BUILDER_PATH))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Could not load builder module from {BUILDER_PATH}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


builder = load_builder_module()


DEFAULT_METRICS = [
    "PA",
    "AVG",
    "OBP",
    "SLG",
    "OPS",
    "BB%",
    "K%",
    "HR",
    "BBE",
    "HH%",
    "Barrel%",
    "DTR+",
    "CCR+",
]

REPORT_METRIC_ITEMS = [
    "PA",
    "AVG",
    "OPS",
    "DTR+",
    "CCR+",
    "HR",
    "BBE",
    "HH%",
    "Barrel%",
]

REPORT_SECTION_ITEMS = [
    "Report Header",
    "Comprehensive Attack Plan",
    "Strengths",
    "Weaknesses",
    "Defensive Shift",
    "Contact Quality Summary",
    "Spray Chart",
    "Heat Map",
    "Stats By Pitch Type",
    "Approach By Count",
    "DTR+ / CCR+ Breakdown",
    "Stats Table / CSV Export",
]

DEFAULT_REPORT_ITEMS = REPORT_METRIC_ITEMS + REPORT_SECTION_ITEMS


def park_wall(left: int, center: int, right: int, lc: int | None = None, rc: int | None = None) -> list[tuple[int, int]]:
    left_center = lc if lc is not None else round((left + center) / 2)
    right_center = rc if rc is not None else round((center + right) / 2)
    return [(-45, left), (-22, left_center), (0, center), (22, right_center), (45, right)]


PARK_DIMENSIONS = {
    "Skylands Stadium (Sussex County)": park_wall(330, 392, 330),
    "Arsenal Business Growth Ballpark (Gateway)": park_wall(318, 385, 301),
    "Bosse Field (Evansville)": park_wall(315, 415, 315),
    "Joseph L. Bruno Stadium (Tri-City)": park_wall(325, 400, 325),
    "Campanelli Stadium (Brockton)": park_wall(320, 403, 320),
    "Clover Stadium (New York)": park_wall(323, 403, 313, lc=408),
    "EQT Park (Washington)": park_wall(320, 410, 320),
    "ForeFront Field (Lake Erie)": park_wall(325, 400, 325),
    "Grainger Stadium (Down East)": park_wall(335, 395, 335),
    "Hinchliffe Stadium (New Jersey)": park_wall(320, 385, 327),
    "Joliet Slammers Stadium (Joliet)": park_wall(330, 400, 327),
    "Ottawa Stadium (Ottawa)": park_wall(325, 404, 325),
    "Ozinga Field (Windy City)": park_wall(335, 390, 335),
    "Stade CANAC (Quebec)": park_wall(315, 385, 315),
    "Stade Quillorama (Trois-Rivieres)": park_wall(317, 372, 317),
    "Thomas More Stadium (Florence)": park_wall(325, 395, 325),
    "Trustmark Park (Mississippi)": park_wall(330, 402, 332),
    "Wintrust Field (Schaumburg)": park_wall(355, 400, 353),
    "Standard 330/400/330": park_wall(330, 400, 330),
    "Short Corners": park_wall(310, 390, 310),
    "Deep Center": park_wall(330, 420, 330),
}


PARK_DIMENSION_LABELS = {
    "Skylands Stadium (Sussex County)": [(-45, "330 LF"), (0, "392 CF"), (45, "330 RF")],
    "Arsenal Business Growth Ballpark (Gateway)": [(-45, "318 LF"), (0, "385 CF"), (45, "301 RF")],
    "Bosse Field (Evansville)": [(-45, "315 LF"), (0, "415 CF"), (45, "315 RF")],
    "Joseph L. Bruno Stadium (Tri-City)": [(-45, "325 LF"), (0, "400 CF"), (45, "325 RF")],
    "Campanelli Stadium (Brockton)": [(-45, "320 LF"), (0, "403 CF"), (45, "320 RF")],
    "Clover Stadium (New York)": [(-45, "323 LF"), (-22, "408 LC"), (0, "403 CF"), (45, "313 RF")],
    "EQT Park (Washington)": [(-45, "320 LF"), (0, "410 CF"), (45, "320 RF")],
    "ForeFront Field (Lake Erie)": [(-45, "325 LF"), (0, "400 CF"), (45, "325 RF")],
    "Grainger Stadium (Down East)": [(-45, "335 LF"), (0, "395 CF"), (45, "335 RF")],
    "Hinchliffe Stadium (New Jersey)": [(-45, "320 LF"), (0, "385 CF"), (45, "327 RF")],
    "Joliet Slammers Stadium (Joliet)": [(-45, "330 LF"), (0, "400 CF"), (45, "327 RF")],
    "Ottawa Stadium (Ottawa)": [(-45, "325 LF"), (0, "404 CF"), (45, "325 RF")],
    "Ozinga Field (Windy City)": [(-45, "335 LF"), (0, "390 CF"), (45, "335 RF")],
    "Stade CANAC (Quebec)": [(-45, "315 LF"), (0, "385 CF"), (45, "315 RF")],
    "Stade Quillorama (Trois-Rivieres)": [(-45, "317 LF"), (0, "372 CF"), (45, "317 RF")],
    "Thomas More Stadium (Florence)": [(-45, "325 LF"), (0, "395 CF"), (45, "325 RF")],
    "Trustmark Park (Mississippi)": [(-45, "330 LF"), (0, "402 CF"), (45, "332 RF")],
    "Wintrust Field (Schaumburg)": [(-45, "355 LF"), (0, "400 CF"), (45, "353 RF")],
    "Standard 330/400/330": [(-45, "330 LF"), (0, "400 CF"), (45, "330 RF")],
    "Short Corners": [(-45, "310 LF"), (0, "390 CF"), (45, "310 RF")],
    "Deep Center": [(-45, "330 LF"), (0, "420 CF"), (45, "330 RF")],
}

LEGACY_TEAM_PARKS = {
    "Aigles de Trois-Rivieres": "Stade Quillorama",
    "Aigles de Trois-Rivières": "Stade Quillorama",
    "Brockton Rox": "Campanelli Stadium",
    "Capitales de Quebec": "Canac Stadium",
    "Capitales de Québec": "Canac Stadium",
    "Down East Bird Dawgs": "Grainger Stadium",
    "Evansville Otters": "Bosse Field",
    "Florence Y'alls": "Thomas More Stadium",
    "Gateway Grizzlies": "Grizzlies Ballpark",
    "Joliet Slammers": "Duly Health and Care Field",
    "Lake Erie Crushers": "ForeFront Field",
    "Mississippi Mud Monsters": "Trustmark Park",
    "New England Knockouts": "Campanelli Stadium",
    "New Jersey Jackals": "Hinchliffe Stadium",
    "New York Boulders": "Clover Stadium",
    "Ottawa Titans": "Ottawa Stadium",
    "Quebec Capitales": "Canac Stadium",
    "Québec Capitales": "Canac Stadium",
    "Schaumburg Boomers": "Wintrust Field",
    "Sussex County Miners": "Skylands Stadium",
    "Tri-City ValleyCats": "Joseph L. Bruno Stadium",
    "Trois-Rivieres Aigles": "Stade Quillorama",
    "Trois-Rivières Aigles": "Stade Quillorama",
    "Washington Wild Things": "EQT Park",
    "Washington WildThings": "EQT Park",
    "Windy City ThunderBolts": "Ozinga Field",
    "DOW_EAS1": "Grainger Stadium",
    "EVA_OTT": "Bosse Field",
    "FLO_Y'A": "Thomas More Stadium",
    "GAT_GRI": "Grizzlies Ballpark",
    "JOL_SLA": "Duly Health and Care Field",
    "LAK_ERI24": "ForeFront Field",
    "MIS_MUD": "Trustmark Park",
    "NEW_ENG23": "Campanelli Stadium",
    "NEW_JER6": "Hinchliffe Stadium",
    "NEW_YOR13": "Clover Stadium",
    "OTT_TIT": "Ottawa Stadium",
    "QUE_CAP": "Canac Stadium",
    "SCH_BOO": "Wintrust Field",
    "SUS_COU1": "Skylands Stadium",
    "TRI_VAL": "Joseph L. Bruno Stadium",
    "TRO_AIG": "Stade Quillorama",
    "WAS_WIL3": "EQT Park",
    "WIN_CIT29": "Ozinga Field",
}

TEAM_PARKS = {
    "Aigles de Trois-Rivieres": "Stade Quillorama (Trois-Rivieres)",
    "Brockton Rox": "Campanelli Stadium (Brockton)",
    "Capitales de Quebec": "Stade CANAC (Quebec)",
    "Down East Bird Dawgs": "Grainger Stadium (Down East)",
    "Evansville Otters": "Bosse Field (Evansville)",
    "Florence Y'alls": "Thomas More Stadium (Florence)",
    "Gateway Grizzlies": "Arsenal Business Growth Ballpark (Gateway)",
    "Joliet Slammers": "Joliet Slammers Stadium (Joliet)",
    "Lake Erie Crushers": "ForeFront Field (Lake Erie)",
    "Mississippi Mud Monsters": "Trustmark Park (Mississippi)",
    "New England Knockouts": "Campanelli Stadium (Brockton)",
    "New Jersey Jackals": "Hinchliffe Stadium (New Jersey)",
    "New York Boulders": "Clover Stadium (New York)",
    "Ottawa Titans": "Ottawa Stadium (Ottawa)",
    "Quebec Capitales": "Stade CANAC (Quebec)",
    "Schaumburg Boomers": "Wintrust Field (Schaumburg)",
    "Sussex County Miners": "Skylands Stadium (Sussex County)",
    "Tri-City ValleyCats": "Joseph L. Bruno Stadium (Tri-City)",
    "Trois-Rivieres Aigles": "Stade Quillorama (Trois-Rivieres)",
    "Washington Wild Things": "EQT Park (Washington)",
    "Washington WildThings": "EQT Park (Washington)",
    "Windy City ThunderBolts": "Ozinga Field (Windy City)",
    "DOW_EAS1": "Grainger Stadium (Down East)",
    "EVA_OTT": "Bosse Field (Evansville)",
    "FLO_Y'A": "Thomas More Stadium (Florence)",
    "GAT_GRI": "Arsenal Business Growth Ballpark (Gateway)",
    "JOL_SLA": "Joliet Slammers Stadium (Joliet)",
    "LAK_ERI24": "ForeFront Field (Lake Erie)",
    "MIS_MUD": "Trustmark Park (Mississippi)",
    "NEW_ENG23": "Campanelli Stadium (Brockton)",
    "NEW_JER6": "Hinchliffe Stadium (New Jersey)",
    "NEW_YOR13": "Clover Stadium (New York)",
    "OTT_TIT": "Ottawa Stadium (Ottawa)",
    "QUE_CAP": "Stade CANAC (Quebec)",
    "SCH_BOO": "Wintrust Field (Schaumburg)",
    "SUS_COU1": "Skylands Stadium (Sussex County)",
    "TRI_VAL": "Joseph L. Bruno Stadium (Tri-City)",
    "TRO_AIG": "Stade Quillorama (Trois-Rivieres)",
    "WAS_WIL3": "EQT Park (Washington)",
    "WIN_CIT29": "Ozinga Field (Windy City)",
}


def format_pct(num: float | None) -> str:
    return f"{num:.1f}%" if num is not None else "-"


def safe_formula_eval(formula: str, context: dict[str, float]) -> float | None:
    formula = formula.strip()
    if not formula:
        return None

    allowed_names = set(context) | {"min", "max", "abs", "round"}

    def _validate(node: ast.AST) -> None:
        if isinstance(node, ast.Expression):
            _validate(node.body)
        elif isinstance(node, ast.BinOp):
            _validate(node.left)
            _validate(node.right)
            _validate(node.op)
        elif isinstance(node, ast.UnaryOp):
            _validate(node.operand)
            _validate(node.op)
        elif isinstance(node, ast.Call):
            if not isinstance(node.func, ast.Name) or node.func.id not in {"min", "max", "abs", "round"}:
                raise ValueError("Unsupported function in formula")
            for arg in node.args:
                _validate(arg)
        elif isinstance(node, ast.Name):
            if node.id not in allowed_names:
                raise ValueError(f"Unsupported name: {node.id}")
        elif isinstance(node, ast.Constant):
            if not isinstance(node.value, (int, float)):
                raise ValueError("Only numeric constants are allowed")
        elif isinstance(node, (ast.Add, ast.Sub, ast.Mult, ast.Div, ast.Mod, ast.Pow, ast.USub, ast.UAdd, ast.Load)):
            return
        elif isinstance(node, (ast.Compare, ast.BoolOp, ast.IfExp, ast.Tuple, ast.List)):
            for child in ast.iter_child_nodes(node):
                _validate(child)
        else:
            raise ValueError(f"Unsupported syntax in formula: {type(node).__name__}")

    tree = ast.parse(formula, mode="eval")
    _validate(tree)
    safe_globals = {"__builtins__": {}}
    safe_locals = {**context, "min": min, "max": max, "abs": abs, "round": round}
    return float(eval(compile(tree, "<formula>", "eval"), safe_globals, safe_locals))


def build_stat_context(player: object, split_name: str) -> dict[str, float | None]:
    st_data = player.splits[split_name]
    return {
        "PA": float(st_data.pa),
        "AB": float(st_data.ab),
        "H": float(st_data.h),
        "BB": float(st_data.bb),
        "K": float(st_data.k),
        "HR": float(st_data.hr),
        "TB": float(st_data.tb),
        "BBE": float(st_data.ev_count),
        "HH": float(st_data.hh),
        "Barrel": float(st_data.barrels),
        "AVG": float(st_data.avg),
        "OBP": float(st_data.obp),
        "SLG": float(st_data.slg),
        "OPS": float(st_data.ops),
        "AvgEV": float(st_data.avg_ev),
        "GB%": float(builder.pct(st_data.gb, st_data.bip) * 100.0) if st_data.bip else 0.0,
        "LD%": float(builder.pct(st_data.ld, st_data.bip) * 100.0) if st_data.bip else 0.0,
        "FB%": float(builder.pct(st_data.fb, st_data.bip) * 100.0) if st_data.bip else 0.0,
        "HH%": float(builder.pct(st_data.hh, st_data.ev_count) * 100.0) if st_data.ev_count else 0.0,
        "Barrel%": float(builder.pct(st_data.barrels, st_data.ev_count) * 100.0) if st_data.ev_count else 0.0,
        "BB%": float(builder.pct(st_data.bb, st_data.pa) * 100.0) if st_data.pa else 0.0,
        "K%": float(builder.pct(st_data.k, st_data.pa) * 100.0) if st_data.pa else 0.0,
        "DTR+": float(player.dtr) if player.dtr is not None else 0.0,
        "CCR+": float(player.ctr) if player.ctr is not None else 0.0,
        "DTR Rank": float(player.dtr_rank) if player.dtr_rank is not None else 0.0,
        "CCR Rank": float(player.ctr_rank) if player.ctr_rank is not None else 0.0,
    }


def build_metric_rows(players: list[object], selected_players: list[str], selected_splits: list[str], chosen_metrics: list[str]) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    metric_contexts: dict[str, tuple[str, object]] = {}

    for player in players:
        if player.display not in selected_players:
            continue
        for split_name in selected_splits:
            if split_name not in player.splits:
                continue
            context = build_stat_context(player, split_name)
            row = {"Player": player.display, "Split": split_name}
            for metric in chosen_metrics:
                if metric in context:
                    value = context[metric]
                    if metric.endswith("%"):
                        row[metric] = format_pct(value) if value is not None else "-"
                    elif isinstance(value, float) and value.is_integer():
                        row[metric] = int(value)
                    else:
                        row[metric] = round(value, 2) if isinstance(value, float) else value
                elif metric in st.session_state.custom_stats:
                    formula = st.session_state.custom_stats[metric]
                    try:
                        result = safe_formula_eval(formula, context)
                        row[metric] = round(result, 2)
                    except Exception as exc:
                        row[metric] = f"ERR: {exc}"
                else:
                    row[metric] = "-"
            rows.append(row)
    return rows


def clean_filename_part(value: str) -> str:
    cleaned = "".join(char if char.isalnum() else "_" for char in value.lower())
    return "_".join(part for part in cleaned.split("_") if part)


def build_pdf_bytes(players: list[object], selected_items: list[str], selected_splits: list[str]) -> bytes:
    spray_configs = {}
    for player in players:
        for split_name in selected_splits:
            if split_name not in player.splits:
                continue
            st_data = player.splits[split_name]
            team = display_team(player, st_data)
            park_key = f"spray_park_{player.display}_{split_name}"
            selected_park = st.session_state.get(park_key, default_park_for_team(team))
            if selected_park not in PARK_DIMENSIONS:
                selected_park = "Clover Stadium (New York)"
            spray_configs[(player.display, split_name)] = (
                PARK_DIMENSIONS[selected_park],
                PARK_DIMENSION_LABELS.get(selected_park, []),
            )
    with tempfile.TemporaryDirectory() as temp_dir:
        output_path = Path(temp_dir) / "advanced_scouting_report.pdf"
        builder.build_pdf(players, output_path, selected_items, selected_splits, spray_configs)
        return output_path.read_bytes()


def file_mtime(path: Path) -> float:
    return path.stat().st_mtime if path.exists() else 0.0


@st.cache_data(show_spinner=False)
def load_players_for_selection(
    selected_names: tuple[str, ...],
    csv_mtime: float,
    dtr_mtime: float,
    ctr_mtime: float,
) -> list[object]:
    del csv_mtime, dtr_mtime, ctr_mtime
    requested = builder.custom_player_specs("; ".join(selected_names))
    return builder.collect_players(requested)


def selected_loaded_players() -> list[object]:
    selected = set(st.session_state.get("selected_players", []))
    players = st.session_state.get("loaded_players", [])
    if not selected:
        return list(players)
    return [player for player in players if player.display in selected]


def render_pdf_sidebar_controls() -> None:
    players = selected_loaded_players()
    st.divider()
    st.header("PDF Export")
    st.caption("Builds the clean PDF packet for the selected players.")
    pdf_name_seed = clean_filename_part("_".join(player.display for player in players[:3])) or "selected_players"
    if st.button("Generate PDF report", disabled=not players):
        with st.spinner("Building PDF report..."):
            st.session_state.pdf_report_bytes = build_pdf_bytes(
                players,
                st.session_state.selected_report_items,
                st.session_state.selected_splits or ["Overall"],
            )
            st.session_state.pdf_report_filename = f"advanced_scouting_report_{pdf_name_seed}.pdf"
    if st.session_state.get("pdf_report_bytes"):
        st.download_button(
            "Download PDF report",
            data=st.session_state.pdf_report_bytes,
            file_name=st.session_state.get("pdf_report_filename", "advanced_scouting_report.pdf"),
            mime="application/pdf",
        )


def inject_report_styles() -> None:
    st.html(
        """
        <style>
        :root {
            --report-text: #1e252b;
            --report-title: #111820;
            --report-muted: #4b5963;
            --report-navy: #12324a;
            --report-teal: #147c80;
            --report-line: #d7d0c4;
            --report-soft-line: #e7dfd2;
            --report-row: rgba(215, 208, 196, .24);
            --report-table-head-text: #ffffff;
            --report-percentile-mid: #f8f6f1;
            --report-marker-ring: #ffffff;
            --report-marker-fill: #111820;
            --report-shadow: rgba(30, 37, 43, .28);
            --report-zone: #00a3ff;
            --report-zone-glow: rgba(0, 163, 255, .36);
        }
        @media (prefers-color-scheme: dark) {
            :root {
                --report-text: #edf2f7;
                --report-title: #ffffff;
                --report-muted: #b6c2cd;
                --report-navy: #7db7df;
                --report-teal: #49c3bd;
                --report-line: #41515e;
                --report-soft-line: #33424e;
                --report-row: rgba(255, 255, 255, .055);
                --report-table-head-text: #071018;
                --report-percentile-mid: #1f2933;
                --report-marker-ring: #101820;
                --report-marker-fill: #ffffff;
                --report-shadow: rgba(0, 0, 0, .45);
                --report-zone: #00f5ff;
                --report-zone-glow: rgba(0, 245, 255, .46);
            }
        }
        .block-container {max-width: 1380px; padding-top: 2.75rem;}
        .report-kicker {
            color: var(--report-muted);
            font-size: .95rem;
            font-weight: 650;
            margin-bottom: 4px;
        }
        .report-title {
            color: var(--report-title);
            font-size: 2.55rem;
            font-weight: 900;
            line-height: 1.1;
            margin-bottom: 14px;
        }
        .metric-card {
            border-top: 4px solid var(--report-navy);
            padding: 8px 0 18px;
            min-height: 78px;
        }
        .metric-label {
            color: var(--report-muted);
            font-size: .82rem;
            font-weight: 800;
            text-transform: uppercase;
            letter-spacing: .04em;
            margin-bottom: 4px;
        }
        .metric-value {
            color: var(--report-navy);
            font-size: 1.95rem;
            font-weight: 900;
            line-height: 1.15;
        }
        .section-label {
            color: var(--report-navy);
            font-size: 1.18rem;
            font-weight: 900;
            margin: 24px 0 10px;
            padding-bottom: 6px;
            border-bottom: 2px solid var(--report-navy);
        }
        .note-panel {
            border-left: 5px solid var(--report-teal);
            background: transparent;
            padding: 8px 0 8px 16px;
            color: var(--report-text);
            font-size: 1.02rem;
            line-height: 1.5;
            font-weight: 500;
        }
        .report-table {
            width: 100%;
            border-collapse: collapse;
            font-size: .92rem;
            margin-top: 4px;
        }
        .report-table th {
            color: var(--report-table-head-text);
            background: var(--report-navy);
            text-align: left;
            padding: 8px 10px;
            font-weight: 800;
        }
        .report-table td {
            color: var(--report-text);
            padding: 8px 10px;
            border-bottom: 1px solid var(--report-line);
            font-variant-numeric: tabular-nums;
        }
        .report-table tr:nth-child(even) td {
            background: var(--report-row);
        }
        .chart-panel {
            margin-top: 8px;
            overflow-x: auto;
        }
        .spray-chart {
            width: 100%;
            min-width: 520px;
            height: auto;
            color: var(--report-text);
        }
        .spray-line {
            stroke: var(--report-line);
            stroke-width: 4;
            fill: none;
        }
        .spray-note {
            color: var(--report-muted);
            font-size: .9rem;
            font-weight: 650;
            margin-top: 6px;
        }
        .heat-grid {
            display: grid;
            grid-template-columns: repeat(5, minmax(42px, 1fr));
            gap: 6px;
            max-width: 360px;
            margin: 6px auto 0;
        }
        .heat-cell {
            aspect-ratio: 1;
            border: 1px solid var(--report-marker-ring);
            display: flex;
            align-items: center;
            justify-content: center;
            color: #111820;
            font-weight: 900;
            font-variant-numeric: tabular-nums;
        }
        .heat-cell.empty {
            color: var(--report-muted);
            background: var(--report-row);
            border-color: var(--report-line);
        }
        .heat-zone {
            box-shadow:
                inset 0 0 0 5px var(--report-zone),
                0 0 0 2px var(--report-zone),
                0 0 14px var(--report-zone-glow);
        }
        .model-definition {
            color: var(--report-muted);
            font-size: .9rem;
            line-height: 1.35;
            padding: 10px 0 8px;
            border-top: 1px solid var(--report-soft-line);
        }
        .percentile-table {
            background: transparent;
            margin-top: 8px;
        }
        .percentile-group {
            display: grid;
            grid-template-columns: 92px 1fr;
            border-top: 1px solid var(--report-line);
        }
        .percentile-group:first-child {border-top: 0;}
        .percentile-model {
            color: var(--report-navy);
            font-weight: 800;
            display: flex;
            align-items: center;
            justify-content: flex-start;
            padding: 12px 10px 12px 0;
            letter-spacing: .03em;
        }
        .percentile-rows {min-width: 0;}
        .percentile-row {
            display: grid;
            grid-template-columns: minmax(150px, 1fr) 86px minmax(230px, 2.2fr) 48px;
            gap: 14px;
            align-items: center;
            padding: 10px 0;
            border-top: 1px solid var(--report-soft-line);
        }
        .percentile-row:first-child {border-top: 0;}
        .percentile-component {
            color: var(--report-text);
            font-weight: 700;
        }
        .percentile-value {
            color: var(--report-muted);
            font-variant-numeric: tabular-nums;
            text-align: right;
        }
        .percentile-track {
            position: relative;
            height: 14px;
            border-radius: 999px;
            background: linear-gradient(90deg, #2563eb 0%, var(--report-percentile-mid) 50%, #dc2626 100%);
            box-shadow: inset 0 0 0 1px rgba(30, 37, 43, .14);
        }
        .percentile-marker {
            position: absolute;
            top: 50%;
            width: 22px;
            height: 22px;
            border-radius: 50%;
            border: 3px solid var(--report-marker-ring);
            background: var(--report-marker-fill) !important;
            box-shadow: 0 1px 4px var(--report-shadow);
            transform: translate(-50%, -50%);
        }
        .percentile-number {
            font-weight: 800;
            color: var(--report-text);
            text-align: right;
            font-variant-numeric: tabular-nums;
        }
        @media (max-width: 780px) {
            .percentile-group {grid-template-columns: 1fr;}
            .percentile-model {justify-content: flex-start;}
            .percentile-row {
                grid-template-columns: 1fr 72px;
                gap: 8px 12px;
            }
            .percentile-track {grid-column: 1 / -1;}
            .percentile-number {text-align: right;}
        }
        </style>
        """
    )


def fmt_decimal(value: float) -> str:
    return f"{value:.3f}".replace("0.", ".")


def metric_card(label: str, value: str) -> None:
    st.html(
        f"""
        <div class="metric-card">
          <div class="metric-label">{label}</div>
          <div class="metric-value">{value}</div>
        </div>
        """
    )


def render_metric_grid(player: object, st_data: object, selected_items: list[str]) -> None:
    dtr_value = f"{player.dtr:.1f} #{player.dtr_rank}" if player.dtr is not None and player.dtr_rank is not None else "NQ"
    ctr_value = f"{player.ctr:.1f} #{player.ctr_rank}" if player.ctr is not None and player.ctr_rank is not None else "NQ"
    metrics = [
        ("PA", str(st_data.pa)),
        ("AVG", fmt_decimal(st_data.avg)),
        ("OPS", fmt_decimal(st_data.ops)),
        ("DTR+", dtr_value),
        ("CCR+", ctr_value),
        ("HR", str(st_data.hr)),
        ("BBE", str(st_data.ev_count)),
        ("HH%", builder.fmt_pct(st_data.hh, st_data.ev_count)),
        ("Barrel%", builder.fmt_pct(st_data.barrels, st_data.ev_count)),
    ]
    metrics = [(label, value) for label, value in metrics if label in selected_items]
    for row_start in range(0, len(metrics), 3):
        cols = st.columns(3)
        for col, (label, value) in zip(cols, metrics[row_start : row_start + 3]):
            with col:
                metric_card(label, value)


def pitch_type_rows(st_data: object) -> list[dict[str, object]]:
    rows = []
    pitch_rows = sorted(
        [(pitch, ps) for pitch, ps in st_data.pitch_types.items() if pitch != "Undefined"],
        key=lambda kv: kv[1].pitches,
        reverse=True,
    )[:8]
    for pitch, ps in pitch_rows:
        rows.append(
            {
                "Pitch": pitch,
                "P": ps.pitches,
                "Sw%": builder.fmt_pct(ps.swings, ps.pitches),
                "Whiff%": builder.fmt_pct(ps.whiffs, ps.swings),
                "Avg EV": f"{(ps.ev_sum / ps.ev_count):.1f}" if ps.ev_count else "-",
                "HH%": builder.fmt_pct(ps.hh, ps.ev_count),
                "Barrel%": builder.fmt_pct(ps.barrels, ps.ev_count),
                "HB/IVB": f"{ps.avg_hb:.1f}/{ps.avg_ivb:.1f}" if ps.movement_count else "-",
            }
        )
    return rows


def count_rows(st_data: object) -> list[dict[str, object]]:
    rows = []
    for bucket in builder.COUNT_ORDER:
        cs = st_data.counts.get(bucket, builder.CountStats())
        rows.append(
            {
                "Count": bucket,
                "P": cs.pitches,
                "Sw%": builder.fmt_pct(cs.swings, cs.pitches),
                "Chase%": builder.fmt_pct(cs.chase_swings, max(cs.pitches - cs.in_zone, 0)),
                "Whiff%": builder.fmt_pct(cs.whiffs, cs.swings),
                "CSW%": builder.fmt_pct(cs.csw, cs.pitches),
                "Avg EV": f"{(cs.ev_sum / cs.ev_count):.1f}" if cs.ev_count else "-",
            }
        )
    return rows


def render_report_table(rows: list[dict[str, object]]) -> None:
    if not rows:
        return
    headers = list(rows[0])
    head_html = "".join(f"<th>{html.escape(str(header))}</th>" for header in headers)
    body_html = []
    for row in rows:
        cells = "".join(f"<td>{html.escape(str(row.get(header, '')))}</td>" for header in headers)
        body_html.append(f"<tr>{cells}</tr>")
    st.html(
        f"""
        <table class="report-table">
          <thead><tr>{head_html}</tr></thead>
          <tbody>{''.join(body_html)}</tbody>
        </table>
        """
    )


def render_spray_chart(st_data: object, park_name: str) -> None:
    if not st_data.spray:
        st.info("No fair-ball spray sample in this split.")
        return
    image = builder.Image.new("RGBA", (1100, 650), (255, 255, 255, 0))
    draw = builder.ImageDraw.Draw(image)
    cx, cy = 550, 570
    scale = 1.08

    legend = [("1B", "Single"), ("2B", "Double"), ("3B", "Triple"), ("HR", "HomeRun")]
    lx, ly = 24, 18
    for label, result in legend:
        draw.ellipse([lx, ly + 6, lx + 22, ly + 28], fill=builder.SPRAY_COLORS[result], outline=builder.WHITE, width=2)
        draw.text((lx + 32, ly), label, font=builder.F_TINY, fill=builder.MUTED)
        lx += 110

    chalk = "#F8F6F1"
    line_color = "#B8C2B5"
    wall_specs = PARK_DIMENSIONS.get(park_name, PARK_DIMENSIONS["Clover Stadium (New York)"])

    def spray_xy(bearing: float, distance: float) -> tuple[float, float]:
        angle = math.radians(-90 + bearing * 0.9)
        r = distance * scale
        return cx + math.cos(angle) * r, cy + math.sin(angle) * r

    wall_points = [spray_xy(bearing, distance) for bearing, distance in wall_specs]
    left_foul = wall_points[0]
    right_foul = wall_points[-1]
    draw.line([cx, cy, left_foul[0], left_foul[1]], fill=chalk, width=7)
    draw.line([cx, cy, right_foul[0], right_foul[1]], fill=chalk, width=7)
    draw.line([cx, cy, left_foul[0], left_foul[1]], fill=line_color, width=2)
    draw.line([cx, cy, right_foul[0], right_foul[1]], fill=line_color, width=2)
    draw.line(wall_points, fill=line_color, width=6, joint="curve")

    def draw_dimension_label(bearing: float, text: str) -> None:
        label_distance = dict(wall_specs).get(bearing)
        if label_distance is None:
            return
        px, py = spray_xy(bearing, label_distance)
        if bearing < -30:
            anchor_x, anchor_y = px - 64, py - 4
        elif bearing > 30:
            anchor_x, anchor_y = px + 10, py - 4
        else:
            anchor_x, anchor_y = px - 24, py - 28
        bbox = draw.textbbox((anchor_x, anchor_y), text, font=builder.F_TINY)
        pad_x, pad_y = 5, 3
        draw.rounded_rectangle(
            [bbox[0] - pad_x, bbox[1] - pad_y, bbox[2] + pad_x, bbox[3] + pad_y],
            radius=6,
            fill=(255, 255, 255, 226),
            outline="#D7D0C4",
            width=1,
        )
        draw.text((anchor_x, anchor_y), text, font=builder.F_TINY, fill=builder.NAVY)

    for label_bearing, label_text in PARK_DIMENSION_LABELS.get(park_name, []):
        draw_dimension_label(label_bearing, label_text)

    def field_xy(x_ft: float, y_ft: float) -> tuple[float, float]:
        return cx + x_ft * scale, cy - y_ft * scale

    first = spray_xy(42, 90)
    second = spray_xy(0, 90 * math.sqrt(2))
    third = spray_xy(-42, 90)
    mound = field_xy(0, 60.5)

    dirt_arc_radius = 95 * scale
    mound_x, mound_y = mound
    infield_box = [
        mound_x - dirt_arc_radius,
        mound_y - dirt_arc_radius,
        mound_x + dirt_arc_radius,
        mound_y + dirt_arc_radius,
    ]
    infield_line = "#AEB9AD"
    draw.arc(infield_box, 204, 336, fill=infield_line, width=3)
    draw.line([first, second], fill=infield_line, width=2)
    draw.line([second, third], fill=infield_line, width=2)

    base_r = 4
    for base in (first, second, third):
        draw.rounded_rectangle(
            [base[0] - base_r, base[1] - base_r, base[0] + base_r, base[1] + base_r],
            radius=1,
            fill="#F8F6F1",
            outline=infield_line,
            width=1,
        )

    mound_r = 4
    draw.ellipse([mound[0] - mound_r, mound[1] - mound_r, mound[0] + mound_r, mound[1] + mound_r], fill=infield_line)

    draw_order = {"Single": 0, "Double": 1, "HomeRun": 2, "Triple": 3}
    for bearing, dist, result, ev in sorted(st_data.spray, key=lambda item: draw_order.get(item[2], -1)):
        px, py = spray_xy(bearing, min(max(dist, 30), 450))
        color = builder.SPRAY_COLORS.get(result, "#9CA3AA")
        size = 10
        draw.ellipse([px - size, py - size, px + size, py + size], fill=color, outline=builder.WHITE, width=3)

    draw.text(
        (24, 600),
        f"Fair BIP {len(st_data.spray)} | Pull {builder.fmt_pct(st_data.pull, st_data.bip)} | Center {builder.fmt_pct(st_data.center, st_data.bip)} | Oppo {builder.fmt_pct(st_data.oppo, st_data.bip)}",
        font=builder.F_TINY,
        fill=builder.MUTED,
    )
    output = BytesIO()
    image.save(output, format="PNG", optimize=True)
    st.image(output.getvalue(), use_container_width=True)


def render_heat_map(st_data: object) -> None:
    vals = [sum(cell) / len(cell) for row in st_data.heat for cell in row if cell]
    min_v, max_v = (min(vals), max(vals)) if vals else (70, 100)
    cells = []
    for r in range(5):
        for c in range(5):
            arr = st_data.heat[r][c]
            avg = sum(arr) / len(arr) if arr else None
            zone_class = " heat-zone" if 1 <= r <= 3 and 1 <= c <= 3 else ""
            if avg is None:
                cells.append(f'<div class="heat-cell empty{zone_class}">-</div>')
            else:
                cells.append(
                    f'<div class="heat-cell{zone_class}" style="background:{builder.heat_color(avg, min_v, max_v)};">{avg:.0f}</div>'
                )
    st.html(
        f"""
        <div class="chart-panel">
          <div class="heat-grid">{''.join(cells)}</div>
          <div class="spray-note">Numbers show avg EV by pitch location. Strike-zone cells are outlined.</div>
        </div>
        """
    )


def component_rows(player: object) -> list[dict[str, object]]:
    rows = []
    if player.dtr_profile:
        dtr = player.dtr_profile
        for label, value in [
            ("Damage Score", dtr.damage_score),
            ("Avg EV", dtr.avg_ev),
            ("Hard Hit %", dtr.hard_hit),
            ("Barrel %", dtr.barrel),
            ("BB %", dtr.bb),
            ("K %", dtr.k),
        ]:
            rows.append(
                {
                    "Model": "DTR+",
                    "Component": label,
                    "Value": builder.component_value(label, value) if value is not None else "-",
                    "Percentile": dtr.percentiles.get(label, "-"),
                }
            )
    if player.ctr_profile:
        ctr = player.ctr_profile
        for label, value in [
            ("CCR Score", ctr.score),
            ("Zone Contact %", ctr.zone_contact),
            ("2-Strike Contact %", ctr.two_strike_contact),
            ("In-Zone Swing %", ctr.in_zone_swing),
            ("BB %", ctr.bb),
            ("Whiff %", ctr.whiff),
            ("Chase %", ctr.chase),
            ("K %", ctr.k),
        ]:
            rows.append(
                {
                    "Model": "CCR+",
                    "Component": label,
                    "Value": builder.component_value(label, value) if value is not None else "-",
                    "Percentile": ctr.percentiles.get(label, "-"),
                }
            )
    return rows


def percentile_value(raw_percentile: object) -> int | None:
    try:
        return max(0, min(100, int(round(float(raw_percentile)))))
    except (TypeError, ValueError):
        return None


def ordinal_label(value: int | None) -> str:
    if value is None:
        return "-"
    return builder.ordinal(value)


def render_percentile_breakdown(rows: list[dict[str, object]]) -> None:
    grouped: dict[str, list[dict[str, object]]] = {}
    for row in rows:
        grouped.setdefault(str(row["Model"]), []).append(row)

    definitions = {
        "DTR+": "Damage Threat Rating Plus (DTR+) captures a hitter's damage profile relative to league average, emphasizing impact contact, exit velocity, hard-hit rate, barrel rate, walks, and strikeout control.",
        "CCR+": "Contact & Control Rating Plus (CCR+) captures a hitter's ability to control the strike zone and consistently win plate appearances through discipline and contact skill, relative to league average.",
    }
    sections = []
    for model in ["DTR+", "CCR+"]:
        model_rows = grouped.get(model)
        if not model_rows:
            continue
        row_html = []
        for row in model_rows:
            percentile = percentile_value(row.get("Percentile"))
            marker_left = percentile if percentile is not None else 0
            percentile_label = ordinal_label(percentile)
            row_html.append(
                f"""
                <div class="percentile-row">
                  <div class="percentile-component">{html.escape(str(row["Component"]))}</div>
                  <div class="percentile-value">{html.escape(str(row["Value"]))}</div>
                  <div class="percentile-track" aria-label="{html.escape(str(row["Component"]))} percentile">
                    <span class="percentile-marker" style="left: {marker_left}%;"></span>
                  </div>
                  <div class="percentile-number">{percentile_label}</div>
                </div>
                """
            )
        sections.append(
            f"""
            <div class="percentile-group">
              <div class="percentile-model">{html.escape(model)}</div>
              <div class="percentile-rows">
                <div class="model-definition">{html.escape(definitions[model])}</div>
                {''.join(row_html)}
              </div>
            </div>
            """
        )

    st.html(
        f'<div class="percentile-table">{"".join(sections)}</div>',
    )


def display_team(player: object, st_data: object) -> str:
    team_map = load_player_team_map()
    workbook_team = team_map.get(player.display.strip().lower())
    if workbook_team:
        return workbook_team
    return ", ".join(sorted(st_data.teams)) or "-"


def default_park_for_team(team: str) -> str:
    return TEAM_PARKS.get(team, "Clover Stadium (New York)")


def render_report_section(player: object, split_name: str, selected_items: list[str]) -> None:
    st_data = player.splits[split_name]
    strengths, weaknesses = builder.detailed_strengths_weaknesses(st_data)
    team = display_team(player, st_data)

    if "Report Header" in selected_items:
        st.html(
            f"""
            <div class="report-kicker">{html.escape(split_name)} Hitter Report | Team: {html.escape(team)} | Bats: {html.escape(str(st_data.side))}</div>
            <div class="report-title">{html.escape(str(player.display))}</div>
            """
        )

    render_metric_grid(player, st_data, selected_items)

    if "Comprehensive Attack Plan" in selected_items:
        st.html('<div class="section-label">Comprehensive Attack Plan</div>')
        st.html(f'<div class="note-panel">{html.escape(builder.attack_plan(player, st_data))}</div>')

    show_strengths = "Strengths" in selected_items
    show_weaknesses = "Weaknesses" in selected_items
    if show_strengths and show_weaknesses:
        left, right = st.columns(2)
        with left:
            st.html('<div class="section-label">Strengths</div>')
            for item in strengths:
                st.write(f"- {item}")
        with right:
            st.html('<div class="section-label">Weaknesses</div>')
            for item in weaknesses:
                st.write(f"- {item}")
    elif show_strengths:
        st.html('<div class="section-label">Strengths</div>')
        for item in strengths:
            st.write(f"- {item}")
    elif show_weaknesses:
        st.html('<div class="section-label">Weaknesses</div>')
        for item in weaknesses:
            st.write(f"- {item}")

    if "Defensive Shift" in selected_items:
        st.html('<div class="section-label">Defensive Shift</div>')
        st.html(f'<div class="note-panel">{html.escape(builder.defensive_shift(st_data))}</div>')
    if "Contact Quality Summary" in selected_items:
        st.caption(builder.contact_quality_text(st_data))

    if "Spray Chart" in selected_items:
        st.html('<div class="section-label">Spray Chart</div>')
        park_options = list(PARK_DIMENSIONS)
        default_park = default_park_for_team(team)
        park_key = f"spray_park_{player.display}_{split_name}"
        selected_park = st.selectbox(
            "Stadium dimensions",
            park_options,
            index=park_options.index(default_park) if default_park in park_options else 0,
            key=park_key,
        )
        render_spray_chart(st_data, selected_park)

    if "Heat Map" in selected_items:
        st.html('<div class="section-label">Heat Map</div>')
        render_heat_map(st_data)

    if "Stats By Pitch Type" in selected_items:
        st.html('<div class="section-label">Stats By Pitch Type</div>')
        rows = pitch_type_rows(st_data)
        if rows:
            render_report_table(rows)
        else:
            st.info("No pitch-type sample in this split.")

    if "Approach By Count" in selected_items:
        st.html('<div class="section-label">Approach By Count</div>')
        render_report_table(count_rows(st_data))

    if "DTR+ / CCR+ Breakdown" in selected_items:
        breakdown = component_rows(player)
        if breakdown:
            st.html('<div class="section-label">DTR+ / CCR+ Breakdown</div>')
            render_percentile_breakdown(breakdown)


def initialize_session_state() -> None:
    if "custom_stats" not in st.session_state:
        st.session_state.custom_stats = {}
    if "loaded_players" not in st.session_state:
        st.session_state.loaded_players = []
    if "selected_players" not in st.session_state:
        st.session_state.selected_players = []
    if "selected_splits" not in st.session_state:
        st.session_state.selected_splits = ["Overall"]
    if "selected_metrics" not in st.session_state:
        st.session_state.selected_metrics = DEFAULT_METRICS.copy()
    else:
        st.session_state.selected_metrics = [
            "CCR+" if item == "CTR+" else item
            for item in st.session_state.selected_metrics
            if item in DEFAULT_METRICS or item == "CTR+" or item in st.session_state.custom_stats
        ]
    if "selected_report_items" not in st.session_state:
        st.session_state.selected_report_items = DEFAULT_REPORT_ITEMS.copy()
    else:
        st.session_state.selected_report_items = [
            "DTR+ / CCR+ Breakdown" if item == "DTR+ / CTR+ Breakdown" else item
            for item in st.session_state.selected_report_items
        ]
        for item in DEFAULT_REPORT_ITEMS:
            if item not in st.session_state.selected_report_items:
                st.session_state.selected_report_items.append(item)
        st.session_state.selected_report_items = [
            item for item in st.session_state.selected_report_items if item in DEFAULT_REPORT_ITEMS
        ]
    if "name_search_query" not in st.session_state:
        st.session_state.name_search_query = ""
    if "name_search_results" not in st.session_state:
        st.session_state.name_search_results = []
    if "available_batters" not in st.session_state:
        st.session_state.available_batters = []
    if "batters_error" not in st.session_state:
        st.session_state.batters_error = ""
    if "player_picker" not in st.session_state:
        st.session_state.player_picker = []
    if "pdf_report_bytes" not in st.session_state:
        st.session_state.pdf_report_bytes = None
    if "pdf_report_filename" not in st.session_state:
        st.session_state.pdf_report_filename = "advanced_scouting_report.pdf"


def add_custom_stat(label: str, formula: str) -> tuple[bool, str]:
    label = label.strip()
    formula = formula.strip()
    if not label:
        return False, "Enter a label for the custom stat."
    if not formula:
        return False, "Enter a formula for the custom stat."
    if label in DEFAULT_METRICS or label in st.session_state.custom_stats:
        return False, "A metric with that label already exists."
    sample_player = st.session_state.loaded_players[0] if st.session_state.loaded_players else None
    if sample_player:
        sample_context = build_stat_context(sample_player, "Overall")
    else:
        sample_context = {
            "PA": 1.0,
            "AB": 1.0,
            "H": 0.0,
            "BB": 0.0,
            "K": 0.0,
            "HR": 0.0,
            "TB": 0.0,
            "BBE": 0.0,
            "HH": 0.0,
            "Barrel": 0.0,
            "AVG": 0.0,
            "OBP": 0.0,
            "SLG": 0.0,
            "OPS": 0.0,
            "AvgEV": 0.0,
            "GB%": 0.0,
            "LD%": 0.0,
            "FB%": 0.0,
            "HH%": 0.0,
            "Barrel%": 0.0,
            "BB%": 0.0,
            "K%": 0.0,
            "DTR+": 0.0,
            "CCR+": 0.0,
            "DTR Rank": 0.0,
            "CCR Rank": 0.0,
        }
    try:
        safe_formula_eval(formula, sample_context)
    except Exception as exc:
        return False, f"Invalid formula: {exc}"
    st.session_state.custom_stats[label] = formula
    return True, "Custom stat added successfully."


def source_file_signature(path: Path) -> dict[str, object]:
    stat = path.stat()
    return {
        "path": str(path.resolve()),
        "size": stat.st_size,
        "mtime": stat.st_mtime,
    }


def read_cached_player_names(path: Path) -> list[str] | None:
    if not PLAYER_NAMES_CACHE_PATH.exists():
        return None
    try:
        cache = json.loads(PLAYER_NAMES_CACHE_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    if cache.get("source") != source_file_signature(path):
        return None
    names = cache.get("names")
    if not isinstance(names, list) or not all(isinstance(name, str) for name in names):
        return None
    return names


def write_cached_player_names(path: Path, names: list[str]) -> None:
    payload = {
        "source": source_file_signature(path),
        "names": names,
    }
    PLAYER_NAMES_CACHE_PATH.write_text(json.dumps(payload, indent=2), encoding="utf-8")


def load_names_from_metric_workbook(path: Path) -> set[str]:
    names: set[str] = set()
    if not path.exists():
        return names
    workbook = builder.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = [str(cell).strip() if cell is not None else "" for cell in next(rows, ())]
        if "Name" not in headers:
            return names
        name_idx = headers.index("Name")
        for row in rows:
            if row and len(row) > name_idx and row[name_idx]:
                names.add(str(row[name_idx]).strip())
    finally:
        workbook.close()
    return names


@st.cache_data
def load_player_team_map() -> dict[str, str]:
    teams: dict[str, str] = {}
    for path in [builder.DTR_PATH, builder.CTR_PATH]:
        if not path.exists():
            continue
        workbook = builder.load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook.active
            rows = sheet.iter_rows(values_only=True)
            headers = [str(cell).strip() if cell is not None else "" for cell in next(rows, ())]
            if "Name" not in headers or "Team" not in headers:
                continue
            name_idx = headers.index("Name")
            team_idx = headers.index("Team")
            for row in rows:
                if not row or len(row) <= max(name_idx, team_idx) or not row[name_idx] or not row[team_idx]:
                    continue
                team = str(row[team_idx]).strip()
                teams[str(row[name_idx]).strip().lower()] = TEAM_NAME_FIXES.get(team, team)
        finally:
            workbook.close()
    return teams


@st.cache_data
def load_available_player_names() -> tuple[list[str], str]:
    try:
        path = builder.CSV_PATH
        cached_names = read_cached_player_names(path)
        if cached_names is not None:
            return cached_names, ""

        names = load_names_from_metric_workbook(builder.DTR_PATH)
        names.update(load_names_from_metric_workbook(builder.CTR_PATH))
        if names:
            sorted_names = sorted(names)
            write_cached_player_names(path, sorted_names)
            return sorted_names, ""

        if path.suffix.lower() == ".csv":
            names = {
                row.get("Batter", "").strip()
                for row in builder.iter_statcast_rows(path)
                if row.get("Batter")
            }
        elif path.suffix.lower() in {".xlsx", ".xlsm"}:
            names: set[str] = set()
            ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
            with zipfile.ZipFile(path) as archive:
                with archive.open("xl/worksheets/sheet1.xml") as sheet:
                    headers: list[str] | None = None
                    batter_idx: int | None = None
                    for _event, row_el in ET.iterparse(sheet, events=("end",)):
                        if row_el.tag != f"{ns}row":
                            continue
                        values: dict[int, str] = {}
                        for cell in row_el.findall(f"{ns}c"):
                            ref = cell.attrib.get("r", "")
                            idx = builder.excel_col_idx(ref)
                            if headers is None or idx == batter_idx:
                                values[idx] = builder.xlsx_cell_text(cell, ns)
                        if headers is None:
                            max_idx = max(values, default=-1)
                            headers = [values.get(idx, "") for idx in range(max_idx + 1)]
                            try:
                                batter_idx = headers.index("Batter")
                            except ValueError:
                                return [], "Workbook is missing a 'Batter' header."
                        else:
                            if batter_idx is not None:
                                batter_name = values.get(batter_idx, "")
                                if batter_name:
                                    names.add(batter_name)
                        row_el.clear()
        else:
            return [], f"Unsupported data file format: {path.name}. Use .csv, .xlsx, or .xlsm."

        if not names:
            return [], f"Loaded workbook but found no Batter values in {path.name}."
        sorted_names = sorted(names)
        write_cached_player_names(path, sorted_names)
        return sorted_names, ""
    except FileNotFoundError:
        return [], f"Data file not found: {builder.CSV_PATH.name}."
    except Exception as exc:
        return [], f"Error loading player names: {exc}"


def main() -> None:
    st.set_page_config(page_title="Advanced Scouting Report Builder", layout="wide")
    inject_report_styles()
    initialize_session_state()
    st.title("Advanced Scouting Report Builder")
    st.markdown("Search for players in the sidebar, then toggle stats and add new metrics by formula.")

    with st.sidebar:
        st.header("Players")
        if not st.session_state.available_batters and not st.session_state.batters_error:
            with st.spinner("Loading player search..."):
                batters, error = load_available_player_names()
            st.session_state.available_batters = batters
            st.session_state.batters_error = error

        if st.session_state.batters_error:
            st.warning(st.session_state.batters_error)
            if st.button("Retry player search", key="retry_batters"):
                load_available_player_names.clear()
                PLAYER_NAMES_CACHE_PATH.unlink(missing_ok=True)
                with st.spinner("Loading player search..."):
                    batters, error = load_available_player_names()
                st.session_state.available_batters = batters
                st.session_state.batters_error = error
        else:
            selected_players_from_search = st.multiselect(
                "Search players",
                options=st.session_state.available_batters,
                placeholder="Type a player name",
                key="player_picker",
            )
            if st.button("Load players", type="primary"):
                if selected_players_from_search:
                    selected_names = tuple(selected_players_from_search)
                    with st.spinner("Loading player stats..."):
                        players = load_players_for_selection(
                            selected_names,
                            file_mtime(builder.CSV_PATH),
                            file_mtime(builder.DTR_PATH),
                            file_mtime(builder.CTR_PATH),
                        )
                    if not players:
                        st.warning("No matching player stats found for that selection.")
                    st.session_state.loaded_players = players
                    st.session_state.selected_players = [player.display for player in players]
                    st.session_state.pdf_report_bytes = None
                else:
                    st.warning("Search for and select at least one player.")

            if st.session_state.loaded_players:
                if st.button("Clear players"):
                    st.session_state.loaded_players = []
                    st.session_state.selected_players = []
                    st.session_state.pdf_report_bytes = None

        st.divider()
        st.header("Displayed stats")
        st.session_state.selected_report_items = st.multiselect(
            "Report items to show",
            DEFAULT_REPORT_ITEMS,
            default=st.session_state.selected_report_items,
            key="report_items_selector",
        )

        with st.expander("CSV export columns"):
            all_metrics = DEFAULT_METRICS + list(st.session_state.custom_stats.keys())
            st.session_state.selected_metrics = st.multiselect(
                "Columns to export",
                all_metrics,
                default=st.session_state.selected_metrics,
                key="metrics_selector",
            )

        st.divider()
        st.header("Custom stats")
        with st.expander("Add a new custom stat"):
            st.markdown(
                "Formula examples: `BB% + K%`, `OPS / PA`, `AvgEV * 1.2 - HH%`, `max(AVG, .250) * 100`."
            )
            with st.form("custom_stat_form"):
                new_label = st.text_input("Label", placeholder="Example: Quality Score")
                new_formula = st.text_area("Formula", placeholder="Example: (AVG * 1000) + BB%")
                submitted = st.form_submit_button("Add custom stat")
                if submitted:
                    success, message = add_custom_stat(new_label, new_formula)
                    if success:
                        st.success(message)
                        st.session_state.selected_metrics.append(new_label)
                    else:
                        st.error(message)

        if st.session_state.custom_stats:
            st.markdown("**Custom stat formulas**")
            for label, formula in st.session_state.custom_stats.items():
                st.caption(f"{label}: `{formula}`")

        render_pdf_sidebar_controls()

    if not st.session_state.loaded_players:
        st.warning("No players loaded yet. Use the sidebar search to select players.")
        return

    all_player_names = [player.display for player in st.session_state.loaded_players]
    st.session_state.selected_players = st.multiselect(
        "Select players to display",
        all_player_names,
        default=st.session_state.selected_players or all_player_names,
        key="player_selector",
    )

    split_options = ["Overall", "vs RHP", "vs LHP"]
    st.session_state.selected_splits = st.multiselect(
        "Select splits to include",
        split_options,
        default=st.session_state.selected_splits or ["Overall"],
        key="split_selector",
    )

    if not st.session_state.selected_players:
        st.warning("Pick at least one player to see stats.")
        return
    if not st.session_state.selected_splits:
        st.warning("Pick at least one split to display.")
        return

    visible_players = [
        player
        for player in st.session_state.loaded_players
        if player.display in st.session_state.selected_players
    ]

    for player in visible_players:
        for split_name in st.session_state.selected_splits:
            if split_name not in player.splits:
                continue
            if player.splits[split_name].pa == 0:
                continue
            render_report_section(player, split_name, st.session_state.selected_report_items)

    rows = build_metric_rows(
        st.session_state.loaded_players,
        st.session_state.selected_players,
        st.session_state.selected_splits,
        st.session_state.selected_metrics,
    )

    if "Stats Table / CSV Export" not in st.session_state.selected_report_items:
        return

    with st.expander("Stats table and CSV export", expanded=False):
        if rows:
            rows = sorted(rows, key=lambda row: (row["Player"], row["Split"]))
            st.dataframe(rows, use_container_width=True)
            output = StringIO()
            writer = csv.DictWriter(output, fieldnames=rows[0].keys())
            writer.writeheader()
            writer.writerows(rows)
            st.download_button(
                "Download current table as CSV",
                data=output.getvalue().encode("utf-8"),
                file_name="hitters_stats.csv",
                mime="text/csv",
            )
        else:
            st.warning("No rows to display. Check player and split selection.")


if __name__ == "__main__":
    main()
