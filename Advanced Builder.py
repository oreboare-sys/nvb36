from __future__ import annotations

import csv
import argparse
import math
import zipfile
from collections.abc import Iterator
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont


BASE_DIR = Path(__file__).resolve().parent
CSV_PATH = BASE_DIR / "2025 updated Frontier CSV.csv"
DTR_PATH = BASE_DIR / "Frontier 2025 DTR percent index.xlsx"
CTR_PATH = BASE_DIR / "Frontier 2025 CCR plus.xlsx"

REPORTS: dict[str, dict[str, object]] = {
    "miners": {
        "output": "advanced_custom_hitters_packet.pdf",
        "players": [
            ("Sean Roby Jr.", ["Roby Jr., Sean", "Roby, Sean"]),
            ("Hunter D'Amato", ["D'Amato, Hunter"]),
            ("Edwin Mateo", ["Mateo, Edwin"]),
            ("Gabriel Maciel", ["Maciel, Gabriel"]),
            ("Mahki Backstrom", ["Backstrom, Mahki"]),
            ("Keenan O'Brien", ["O'Brien, Keenan"]),
            ("Will Zimmerman", ["Zimmerman, Will"]),
        ],
    },
    "ottawa": {
        "output": "ottawa_titans_advanced_hitters_packet.pdf",
        "players": [
            ("Jackie Urbaez", ["Urbaez, Jackie"]),
            ("Chris Davis", ["Davis, Chris"]),
            ("Christian Inoa", ["Inoa, Cristian", "Inoa, Christian"]),
            ("AJ Wright", ["Wright, AJ", "Wright, A.J."]),
            ("Aaron Castillas", ["Casillas, Aaron", "Castillas, Aaron"]),
            ("Taylor Wright", ["Wright, Taylor"]),
            ("Jackson Lyon", ["Lyon, Jackson"]),
            ("Michael Fuhrman", ["Fuhrman, Michael"]),
            ("Daniel McElveny", ["McElveny, Daniel"]),
            ("Myles Smith", ["Smith, Myles", "Smith, Miles"]),
            ("Kaiden Cardoso", ["Cardoso, Kaiden"]),
            ("Mark Hernandez", ["Hernandez, Mark"]),
            ("Justin Fogel", ["Fogel, Justin"]),
        ],
    },
}

PAGE_W, PAGE_H = 2550, 3300
MARGIN = 145
BG = "#F8F6F1"
INK = "#1E252B"
MUTED = "#64707A"
NAVY = "#12324A"
TEAL = "#147C80"
GOLD = "#C9992E"
RED = "#B84A3A"
GREEN = "#4F8A5B"
LINE = "#D7D0C4"
WHITE = "#FFFFFF"


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        "C:/Windows/Fonts/aptosdisplay-bold.ttf" if bold else "C:/Windows/Fonts/aptos.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


F_TITLE = font(82, True)
F_H1 = font(62, True)
F_H2 = font(46, True)
F_BODY = font(36)
F_SMALL = font(30)
F_TINY = font(25)
F_BOLD = font(38, True)
F_TABLE = font(28)
F_TABLE_BOLD = font(28, True)


SWINGS = {"StrikeSwinging", "FoulBall", "FoulBallNotFieldable", "FoulBallFieldable", "InPlay"}
FOUL_CALLS = {"FoulBall", "FoulBallNotFieldable", "FoulBallFieldable"}
WHIFFS = {"StrikeSwinging"}
CSW = {"StrikeCalled", "StrikeSwinging"}
STRIKES = {"StrikeCalled", "StrikeSwinging", "FoulBall", "FoulBallNotFieldable", "FoulBallFieldable", "InPlay"}
BASES = {"Single": 1, "Double": 2, "Triple": 3, "HomeRun": 4}
COUNT_ORDER = ["0-0", "0-1", "0-2", "1-0", "1-1", "1-2", "2-0", "2-1", "2-2", "3-0", "3-1", "3-2"]
FOUL_RESULTS = {"FoulBall", "FoulBallNotFieldable", "FoulBallFieldable", "Foul"}
TEAM_NAMES = {
    "DOW_EAS1": "Down East Bird Dawgs",
    "EVA_OTT": "Evansville Otters",
    "FLO_Y'A": "Florence Y'alls",
    "GAT_GRI": "Gateway Grizzlies",
    "JOL_SLA": "Joliet Slammers",
    "LAK_ERI24": "Lake Erie Crushers",
    "MIS_MUD": "Mississippi Mud Monsters",
    "NEW_ENG23": "New England Knockouts",
    "NEW_JER6": "New Jersey Jackals",
    "NEW_YOR13": "New York Boulders",
    "OTT_TIT": "Ottawa Titans",
    "QUE_CAP": "Quebec Capitales",
    "SCH_BOO": "Schaumburg Boomers",
    "SUS_COU1": "Sussex County Miners",
    "TRI_VAL": "Tri-City ValleyCats",
    "TRO_AIG": "Trois-Rivieres Aigles",
    "WAS_WIL3": "Washington Wild Things",
    "WIN_CIT29": "Windy City ThunderBolts",
}
SPRAY_COLORS = {
    "Single": "#FFD400",
    "Double": "#4169E1",
    "Triple": "#FF1493",
    "HomeRun": "#16A34A",
}


def fnum(value: str | None) -> float | None:
    try:
        if value in ("", None):
            return None
        return float(value)
    except ValueError:
        return None


def pct(num: float, den: float) -> float:
    return 100 * num / den if den else 0.0


def fmt_pct(num: float, den: float) -> str:
    return f"{pct(num, den):.1f}%"


def percentile_rank(value: float | None, values: list[float], higher_is_better: bool = True) -> int | None:
    if value is None:
        return None
    vals = sorted(v for v in values if v is not None)
    total = len(vals)
    if total == 0:
        return None
    if total == 1:
        return 100
    matches = [idx for idx, val in enumerate(vals) if val == value]
    if matches:
        avg_pos = sum(matches) / len(matches)
    else:
        below = sum(1 for val in vals if val < value)
        avg_pos = below
    if not higher_is_better:
        avg_pos = total - 1 - avg_pos
    return int(round(100 * avg_pos / (total - 1)))


def percentile_color(percentile: int) -> str:
    pct = max(0, min(100, percentile)) / 100
    if pct <= 0.5:
        t = pct / 0.5
        r = int(37 * (1 - t) + 148 * t)
        g = int(99 * (1 - t) + 163 * t)
        b = int(235 * (1 - t) + 184 * t)
    else:
        t = (pct - 0.5) / 0.5
        r = int(148 * (1 - t) + 220 * t)
        g = int(163 * (1 - t) + 38 * t)
        b = int(184 * (1 - t) + 38 * t)
    return f"#{r:02x}{g:02x}{b:02x}"


def component_value(label: str, value: float) -> str:
    suffix = "" if label in {"Damage Score", "Avg EV", "CCR Score"} else "%"
    return f"{value:.1f}{suffix}"


def ordinal(value: int) -> str:
    if 10 <= value % 100 <= 20:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(value % 10, "th")
    return f"{value}{suffix}"


@dataclass
class PitchTypeStats:
    pitches: int = 0
    swings: int = 0
    whiffs: int = 0
    in_play: int = 0
    ev_sum: float = 0.0
    ev_count: int = 0
    hh: int = 0
    barrels: int = 0
    hb_sum: float = 0.0
    ivb_sum: float = 0.0
    movement_count: int = 0

    @property
    def avg_hb(self) -> float:
        return self.hb_sum / self.movement_count if self.movement_count else 0.0

    @property
    def avg_ivb(self) -> float:
        return self.ivb_sum / self.movement_count if self.movement_count else 0.0


@dataclass
class CountStats:
    pitches: int = 0
    swings: int = 0
    whiffs: int = 0
    csw: int = 0
    in_zone: int = 0
    chase_swings: int = 0
    ev_sum: float = 0.0
    ev_count: int = 0


@dataclass
class DTRProfile:
    dtr: float
    rank: int
    total: int
    pa: int = 0
    damage_score: float | None = None
    avg_ev: float | None = None
    hard_hit: float | None = None
    barrel: float | None = None
    bb: float | None = None
    k: float | None = None
    percentiles: dict[str, int] = field(default_factory=dict)


@dataclass
class CTRProfile:
    ctr: float
    rank: int
    total: int
    pa: int = 0
    score: float | None = None
    whiff: float | None = None
    zone_contact: float | None = None
    chase: float | None = None
    k: float | None = None
    two_strike_contact: float | None = None
    bb: float | None = None
    in_zone_swing: float | None = None
    percentiles: dict[str, int] = field(default_factory=dict)


@dataclass
class SplitStats:
    label: str
    pitches: int = 0
    pa: int = 0
    ab: int = 0
    h: int = 0
    doubles: int = 0
    triples: int = 0
    hr: int = 0
    tb: int = 0
    bb: int = 0
    k: int = 0
    hbp: int = 0
    sf: int = 0
    swings: int = 0
    whiffs: int = 0
    csw: int = 0
    strikes: int = 0
    bip: int = 0
    ev_sum: float = 0.0
    ev_count: int = 0
    max_ev: float = 0.0
    hh: int = 0
    barrels: int = 0
    gb: int = 0
    ld: int = 0
    fb: int = 0
    pu: int = 0
    pull: int = 0
    center: int = 0
    oppo: int = 0
    teams: set[str] = field(default_factory=set)
    side: str = "-"
    pitch_types: dict[str, PitchTypeStats] = field(default_factory=lambda: defaultdict(PitchTypeStats))
    counts: dict[str, CountStats] = field(default_factory=lambda: defaultdict(CountStats))
    heat: list[list[list[float]]] = field(default_factory=lambda: [[[] for _ in range(5)] for _ in range(5)])
    spray: list[tuple[float, float, str, float]] = field(default_factory=list)

    @property
    def avg(self) -> float:
        return self.h / self.ab if self.ab else 0.0

    @property
    def obp(self) -> float:
        den = self.ab + self.bb + self.hbp + self.sf
        return (self.h + self.bb + self.hbp) / den if den else 0.0

    @property
    def slg(self) -> float:
        return self.tb / self.ab if self.ab else 0.0

    @property
    def ops(self) -> float:
        return self.obp + self.slg

    @property
    def avg_ev(self) -> float:
        return self.ev_sum / self.ev_count if self.ev_count else 0.0


@dataclass
class Player:
    display: str
    aliases: list[str]
    matched: set[str] = field(default_factory=set)
    dtr: float | None = None
    dtr_rank: int | None = None
    dtr_total: int = 0
    dtr_profile: DTRProfile | None = None
    ctr: float | None = None
    ctr_rank: int | None = None
    ctr_total: int = 0
    ctr_profile: CTRProfile | None = None
    splits: dict[str, SplitStats] = field(default_factory=dict)

    def __post_init__(self) -> None:
        self.splits = {
            "Overall": SplitStats("Overall"),
            "vs RHP": SplitStats("vs RHP"),
            "vs LHP": SplitStats("vs LHP"),
        }


def slash(st: SplitStats) -> str:
    return f"{st.avg:.3f}/{st.obp:.3f}/{st.slg:.3f}/{st.ops:.3f}".replace("0.", ".")


def count_bucket(balls: int, strikes: int) -> str:
    balls = min(max(balls, 0), 3)
    strikes = min(max(strikes, 0), 2)
    return f"{balls}-{strikes}"


def team_name(code: str) -> str:
    return TEAM_NAMES.get(code, code.replace("_", " ").title())


def default_aliases(display: str) -> list[str]:
    clean = display.strip()
    aliases = [clean]
    parts = clean.split()
    if len(parts) >= 2:
        first = parts[0]
        last = " ".join(parts[1:])
        aliases.append(f"{last}, {first}")
    return aliases


def custom_player_specs(raw_players: str) -> list[tuple[str, list[str]]]:
    names = [name.strip() for name in raw_players.replace("\n", ";").split(";") if name.strip()]
    return [(name, default_aliases(name)) for name in names]


def report_player_specs(report_name: str) -> list[tuple[str, list[str]]]:
    players = REPORTS[report_name]["players"]
    return [(display, list(aliases)) for display, aliases in players]  # type: ignore[misc]


def normalize_cell(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def excel_col_idx(cell_ref: str) -> int:
    col = 0
    for char in cell_ref:
        if not char.isalpha():
            break
        col = col * 26 + (ord(char.upper()) - ord("A") + 1)
    return col - 1


def xlsx_cell_text(cell: ET.Element, ns: str) -> str:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return normalize_cell("".join(text.text or "" for text in cell.iter(f"{ns}t")))
    value = cell.find(f"{ns}v")
    return normalize_cell(value.text if value is not None else "")


def iter_xlsx_rows(path: Path) -> Iterator[dict[str, str]]:
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    headers: list[str] | None = None
    with zipfile.ZipFile(path) as archive:
        with archive.open("xl/worksheets/sheet1.xml") as sheet:
            for _event, row_el in ET.iterparse(sheet, events=("end",)):
                if row_el.tag != f"{ns}row":
                    continue
                values: dict[int, str] = {}
                for cell in row_el.findall(f"{ns}c"):
                    ref = cell.attrib.get("r", "")
                    values[excel_col_idx(ref)] = xlsx_cell_text(cell, ns)
                if headers is None:
                    max_idx = max(values, default=-1)
                    headers = [values.get(idx, "") for idx in range(max_idx + 1)]
                else:
                    yield {
                        header: values.get(idx, "")
                        for idx, header in enumerate(headers)
                        if header
                    }
                row_el.clear()


def iter_statcast_rows(path: Path) -> Iterator[dict[str, str]]:
    if path.suffix.lower() == ".csv":
        with path.open("r", newline="", encoding="utf-8-sig") as source:
            reader = csv.DictReader(source)
            for row in reader:
                yield {normalize_cell(key): normalize_cell(value) for key, value in row.items() if key is not None}
        return

    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        yield from iter_xlsx_rows(path)
        return

    raise ValueError(f"Unsupported source data format: {path.name}. Use .csv, .xlsx, or .xlsm.")


def in_zone(row: dict[str, str]) -> bool:
    side = fnum(row.get("PlateLocSide"))
    height = fnum(row.get("PlateLocHeight"))
    return side is not None and height is not None and abs(side) <= 0.83 and 1.5 <= height <= 3.5


def heat_bin(row: dict[str, str]) -> tuple[int, int] | None:
    side = fnum(row.get("PlateLocSide"))
    height = fnum(row.get("PlateLocHeight"))
    if side is None or height is None:
        return None
    x = max(-1.5, min(1.5, side))
    z = max(1.0, min(4.0, height))
    col = min(4, max(0, int((x + 1.5) / 3.0 * 5)))
    row_idx = 4 - min(4, max(0, int((z - 1.0) / 3.0 * 5)))
    return row_idx, col


def add_pa(st: SplitStats, row: dict[str, str]) -> None:
    result = row.get("PlayResult", "")
    korbb = row.get("KorBB", "")
    call = row.get("PitchCall", "")
    st.pa += 1
    if korbb == "Walk":
        st.bb += 1
        return
    if call == "HitByPitch":
        st.hbp += 1
        return
    if result == "Sacrifice":
        st.sf += 1
        return
    if korbb == "Strikeout":
        st.ab += 1
        st.k += 1
        return
    if result in BASES:
        st.ab += 1
        st.h += 1
        st.tb += BASES[result]
        st.doubles += result == "Double"
        st.triples += result == "Triple"
        st.hr += result == "HomeRun"
    elif result in {"Out", "Error", "FieldersChoice"}:
        st.ab += 1


def load_dtr() -> dict[str, DTRProfile]:
    wb = load_workbook(DTR_PATH, read_only=True, data_only=True)
    ws = wb.active
    headers = [str(c).strip() if c is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    name_idx = headers.index("Name") if "Name" in headers else headers.index("last_name, first_name")
    dtr_idx = headers.index("DTR+") if "DTR+" in headers else headers.index("DTR")
    rank_idx = headers.index("Rank") if "Rank" in headers else None
    pa_idx = headers.index("PA") if "PA" in headers else None
    damage_idx = headers.index("Damage Score") if "Damage Score" in headers else None
    ev_idx = headers.index("Avg Exit Velo") if "Avg Exit Velo" in headers else None
    hh_idx = headers.index("Hard Hit %") if "Hard Hit %" in headers else None
    barrel_idx = headers.index("Barrel Batted Rate") if "Barrel Batted Rate" in headers else None
    bb_idx = headers.index("BB %") if "BB %" in headers else None
    k_idx = headers.index("K %") if "K %" in headers else None
    rows: list[tuple[str, DTRProfile]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and row[name_idx] and row[dtr_idx] is not None:
            rank = int(row[rank_idx]) if rank_idx is not None and row[rank_idx] is not None else None
            profile = DTRProfile(
                dtr=float(row[dtr_idx]),
                rank=rank or 0,
                total=0,
                pa=int(row[pa_idx]) if pa_idx is not None and row[pa_idx] is not None else 0,
                damage_score=float(row[damage_idx]) if damage_idx is not None and row[damage_idx] is not None else None,
                avg_ev=float(row[ev_idx]) if ev_idx is not None and row[ev_idx] is not None else None,
                hard_hit=float(row[hh_idx]) if hh_idx is not None and row[hh_idx] is not None else None,
                barrel=float(row[barrel_idx]) if barrel_idx is not None and row[barrel_idx] is not None else None,
                bb=float(row[bb_idx]) if bb_idx is not None and row[bb_idx] is not None else None,
                k=float(row[k_idx]) if k_idx is not None and row[k_idx] is not None else None,
            )
            rows.append((str(row[name_idx]).strip().lower(), profile))
    wb.close()
    ordered = sorted(rows, key=lambda item: item[1].dtr, reverse=True)
    total = len(ordered)
    out: dict[str, DTRProfile] = {}
    for computed_rank, (name, profile) in enumerate(ordered, start=1):
        profile.rank = profile.rank or computed_rank
        profile.total = total
        profile.percentiles = {
            "DTR+": percentile_rank(profile.dtr, [item[1].dtr for item in rows]),
            "Damage Score": percentile_rank(profile.damage_score, [item[1].damage_score for item in rows]),
            "Avg EV": percentile_rank(profile.avg_ev, [item[1].avg_ev for item in rows]),
            "Hard Hit %": percentile_rank(profile.hard_hit, [item[1].hard_hit for item in rows]),
            "Barrel %": percentile_rank(profile.barrel, [item[1].barrel for item in rows]),
            "BB %": percentile_rank(profile.bb, [item[1].bb for item in rows]),
            "K %": percentile_rank(profile.k, [item[1].k for item in rows], higher_is_better=False),
        }
        out[name] = profile
    return out


def load_ctr() -> dict[str, CTRProfile]:
    wb = load_workbook(CTR_PATH, read_only=True, data_only=True)
    ws = wb.active
    headers = [str(c).strip() if c is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    name_idx = headers.index("Name")
    ctr_idx = headers.index("CCR+") if "CCR+" in headers else headers.index("CTR+")
    rank_idx = headers.index("Rank")
    pa_idx = headers.index("PA")
    score_idx = headers.index("Contact & Control Score")
    whiff_idx = headers.index("Whiff %")
    zone_contact_idx = headers.index("Zone Contact %")
    chase_idx = headers.index("Chase %")
    k_idx = headers.index("K %")
    two_strike_idx = headers.index("2-Strike Contact %")
    bb_idx = headers.index("BB %")
    in_zone_swing_idx = headers.index("In-Zone Swing %")

    rows: list[tuple[str, CTRProfile]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and row[name_idx] and row[ctr_idx] is not None:
            profile = CTRProfile(
                ctr=float(row[ctr_idx]),
                rank=int(row[rank_idx]),
                total=0,
                pa=int(row[pa_idx]),
                score=float(row[score_idx]),
                whiff=float(row[whiff_idx]),
                zone_contact=float(row[zone_contact_idx]),
                chase=float(row[chase_idx]),
                k=float(row[k_idx]),
                two_strike_contact=float(row[two_strike_idx]),
                bb=float(row[bb_idx]),
                in_zone_swing=float(row[in_zone_swing_idx]),
            )
            rows.append((str(row[name_idx]).strip().lower(), profile))
    wb.close()
    total = len(rows)
    out: dict[str, CTRProfile] = {}
    for name, profile in rows:
        profile.total = total
        profile.percentiles = {
            "CCR+": percentile_rank(profile.ctr, [item[1].ctr for item in rows]),
            "CCR Score": percentile_rank(profile.score, [item[1].score for item in rows]),
            "Zone Contact %": percentile_rank(profile.zone_contact, [item[1].zone_contact for item in rows]),
            "2-Strike Contact %": percentile_rank(profile.two_strike_contact, [item[1].two_strike_contact for item in rows]),
            "In-Zone Swing %": percentile_rank(profile.in_zone_swing, [item[1].in_zone_swing for item in rows]),
            "BB %": percentile_rank(profile.bb, [item[1].bb for item in rows]),
            "Whiff %": percentile_rank(profile.whiff, [item[1].whiff for item in rows], higher_is_better=False),
            "Chase %": percentile_rank(profile.chase, [item[1].chase for item in rows], higher_is_better=False),
            "K %": percentile_rank(profile.k, [item[1].k for item in rows], higher_is_better=False),
        }
        out[name] = profile
    return out


def collect_players(requested: list[tuple[str, list[str]]]) -> list[Player]:
    dtr = load_dtr()
    ctr = load_ctr() if CTR_PATH.exists() else {}
    players = [Player(name, aliases) for name, aliases in requested]
    alias_map = {}
    for player in players:
        for alias in player.aliases:
            alias_map[alias.lower()] = player
            if alias.lower() in dtr:
                profile = dtr[alias.lower()]
                if player.dtr is None or profile.dtr > player.dtr:
                    player.dtr = profile.dtr
                    player.dtr_rank = profile.rank
                    player.dtr_total = profile.total
                    player.dtr_profile = profile
            if alias.lower() in ctr:
                profile = ctr[alias.lower()]
                if player.ctr is None or profile.ctr > player.ctr:
                    player.ctr = profile.ctr
                    player.ctr_rank = profile.rank
                    player.ctr_total = profile.total
                    player.ctr_profile = profile

    pa_last: dict[tuple[str, str, str, str, str, str], dict[str, str]] = {}
    for row in iter_statcast_rows(CSV_PATH):
            batter = (row.get("Batter") or "").strip()
            player = alias_map.get(batter.lower())
            if not player:
                continue
            player.matched.add(batter)
            hand = row.get("PitcherThrows", "")
            split_keys = ["Overall"]
            if hand == "Right":
                split_keys.append("vs RHP")
            elif hand == "Left":
                split_keys.append("vs LHP")

            ev = fnum(row.get("ExitSpeed"))
            angle = fnum(row.get("Angle"))
            hb = fnum(row.get("HorzBreak"))
            ivb = fnum(row.get("InducedVertBreak"))
            auto_pitch = (row.get("AutoPitchType") or "").strip()
            tagged_pitch = (row.get("TaggedPitchType") or "").strip()
            pitch_type = tagged_pitch if auto_pitch in {"", "Undefined"} else auto_pitch
            if not pitch_type:
                pitch_type = "Undefined"
            known_pitch = pitch_type != "Undefined"
            call = row.get("PitchCall", "")
            try:
                balls = int(float(row.get("Balls") or 0))
                strikes = int(float(row.get("Strikes") or 0))
            except ValueError:
                balls, strikes = 0, 0
            bucket = count_bucket(balls, strikes)
            zone = in_zone(row)

            for key in split_keys:
                st = player.splits[key]
                team = (row.get("BatterTeam") or "").strip()
                if team:
                    st.teams.add(team_name(team))
                if row.get("BatterSide"):
                    st.side = row["BatterSide"]
                st.pitches += 1
                st.strikes += call in STRIKES
                st.swings += call in SWINGS
                st.whiffs += call in WHIFFS
                st.csw += call in CSW
                cst = st.counts[bucket]
                cst.pitches += 1
                cst.swings += call in SWINGS
                cst.whiffs += call in WHIFFS
                cst.csw += call in CSW
                cst.in_zone += zone
                cst.chase_swings += (call in SWINGS) and not zone
                pst = st.pitch_types[pitch_type] if known_pitch else None
                if pst is not None:
                    pst.pitches += 1
                    pst.swings += call in SWINGS
                    pst.whiffs += call in WHIFFS
                    pst.in_play += call == "InPlay"
                    if hb is not None and ivb is not None:
                        pst.hb_sum += hb
                        pst.ivb_sum += ivb
                        pst.movement_count += 1
                if ev and ev > 0:
                    st.bip += 1
                    st.ev_sum += ev
                    st.ev_count += 1
                    st.max_ev = max(st.max_ev, ev)
                    st.hh += ev >= 95
                    barrel = ev >= 98 and angle is not None and 8 <= angle <= 32
                    st.barrels += barrel
                    if pst is not None:
                        pst.ev_sum += ev
                        pst.ev_count += 1
                        pst.hh += ev >= 95
                        pst.barrels += barrel
                    cst.ev_sum += ev
                    cst.ev_count += 1
                    heat_bucket = heat_bin(row)
                    if heat_bucket:
                        st.heat[heat_bucket[0]][heat_bucket[1]].append(ev)
                    bearing = fnum(row.get("Bearing"))
                    dist = fnum(row.get("Distance")) or fnum(row.get("LastTrackedDistance")) or 0
                    play_result = row.get("PlayResult", "")
                    tagged_hit = row.get("TaggedHitType", "")
                    auto_hit = row.get("AutoHitType", "")
                    is_foul = call in FOUL_CALLS or play_result in FOUL_RESULTS or tagged_hit in FOUL_RESULTS or auto_hit in FOUL_RESULTS
                    if bearing is not None and not is_foul and play_result in SPRAY_COLORS:
                        st.spray.append((bearing, min(dist, 430), play_result, ev))
                    if bearing is not None:
                        if bearing < -15:
                            st.pull += 1 if st.side == "Left" else 0
                            st.oppo += 1 if st.side != "Left" else 0
                        elif bearing > 15:
                            st.pull += 1 if st.side != "Left" else 0
                            st.oppo += 1 if st.side == "Left" else 0
                        else:
                            st.center += 1
                hit_type = row.get("AutoHitType") or row.get("TaggedHitType")
                st.gb += hit_type == "GroundBall"
                st.ld += hit_type == "LineDrive"
                st.fb += hit_type == "FlyBall"
                st.pu += hit_type == "Popup"

            pa_key = (
                player.display,
                row.get("GameID", ""),
                row.get("Inning", ""),
                row.get("Top/Bottom", ""),
                row.get("PAofInning", ""),
                hand,
            )
            pa_last[pa_key] = row

    for (display, _game, _inn, _half, _pa, hand), row in pa_last.items():
        player = next(p for p in players if p.display == display)
        for split in ["Overall", "vs RHP" if hand == "Right" else "vs LHP" if hand == "Left" else ""]:
            if split:
                add_pa(player.splits[split], row)

    return [p for p in players if p.splits["Overall"].pa > 0]


def new_page() -> tuple[Image.Image, ImageDraw.ImageDraw]:
    img = Image.new("RGB", (PAGE_W, PAGE_H), BG)
    return img, ImageDraw.Draw(img)


def header(draw: ImageDraw.ImageDraw, player: str, section: str, page: int) -> None:
    draw.rectangle([0, 0, PAGE_W, 118], fill=NAVY)
    draw.text((MARGIN, 34), f"{player} | {section}", font=F_SMALL, fill=WHITE)
    draw.text((PAGE_W - MARGIN - 70, 34), str(page), font=F_SMALL, fill=WHITE)


def footer(draw: ImageDraw.ImageDraw) -> None:
    draw.line([MARGIN, PAGE_H - 100, PAGE_W - MARGIN, PAGE_H - 100], fill=LINE, width=3)
    draw.text((MARGIN, PAGE_H - 70), f"Source: {CSV_PATH.name} | DTR: {DTR_PATH.name}", font=F_TINY, fill=MUTED)


def wrap(draw: ImageDraw.ImageDraw, text: str, width: int, ft: ImageFont.FreeTypeFont) -> list[str]:
    words = text.split()
    lines: list[str] = []
    cur = ""
    for word in words:
        test = word if not cur else f"{cur} {word}"
        if draw.textlength(test, font=ft) <= width:
            cur = test
        else:
            if cur:
                lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines


def text_block(draw: ImageDraw.ImageDraw, x: int, y: int, text: str, width: int, ft=F_BODY, fill=INK, leading=9) -> int:
    for line in wrap(draw, text, width, ft):
        draw.text((x, y), line, font=ft, fill=fill)
        y += ft.size + leading
    return y


def panel(draw: ImageDraw.ImageDraw, box: tuple[int, int, int, int], title: str = "") -> None:
    draw.rounded_rectangle(box, radius=24, fill=WHITE, outline=LINE, width=3)
    if title:
        draw.text((box[0] + 34, box[1] + 26), title, font=F_H2, fill=INK)


def metric(draw: ImageDraw.ImageDraw, x: int, y: int, label: str, value: str, color=TEAL, w=280) -> None:
    draw.rounded_rectangle([x, y, x + w, y + 118], radius=18, fill=WHITE, outline=LINE, width=3)
    draw.rectangle([x, y, x + 12, y + 118], fill=color)
    draw.text((x + 26, y + 22), label.upper(), font=F_TINY, fill=MUTED)
    value_font = F_BOLD
    while draw.textlength(value, font=value_font) > w - 42 and value_font.size > 28:
        value_font = font(value_font.size - 2, True)
    draw.text((x + 26, y + 62), value, font=value_font, fill=INK)


def draw_spray(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    st: SplitStats,
    wall_specs: list[tuple[int, int]] | None = None,
    dimension_labels: list[tuple[int, str]] | None = None,
) -> None:
    panel(draw, (x, y, x + w, y + h), "Spray Chart")
    legend = [("1B", "Single"), ("2B", "Double"), ("3B", "Triple"), ("HR", "HomeRun")]
    lx, ly = x + 34, y + 88
    for label, result in legend:
        draw.ellipse([lx, ly + 4, lx + 20, ly + 24], fill=SPRAY_COLORS[result], outline=WHITE, width=2)
        draw.text((lx + 28, ly), label, font=F_TINY, fill=MUTED)
        lx += 118
    cx, cy = x + w // 2, y + h - 80
    if wall_specs:
        scale = 0.88

        def spray_xy(bearing: float, distance: float) -> tuple[float, float]:
            angle = math.radians(-90 + bearing * 0.9)
            r = distance * scale
            return cx + math.cos(angle) * r, cy + math.sin(angle) * r

        wall_points = [spray_xy(bearing, distance) for bearing, distance in wall_specs]
        draw.line([cx, cy, wall_points[0][0], wall_points[0][1]], fill=LINE, width=3)
        draw.line([cx, cy, wall_points[-1][0], wall_points[-1][1]], fill=LINE, width=3)
        draw.line(wall_points, fill=LINE, width=5, joint="curve")

        labels = dimension_labels or []
        wall_lookup = dict(wall_specs)
        for bearing, text in labels:
            distance = wall_lookup.get(bearing)
            if distance is None:
                continue
            px, py = spray_xy(bearing, distance)
            tx = px - 54 if bearing < -30 else px + 8 if bearing > 30 else px - 22
            ty = py - 4 if abs(bearing) > 30 else py - 26
            bbox = draw.textbbox((tx, ty), text, font=F_TINY)
            draw.rounded_rectangle([bbox[0] - 5, bbox[1] - 3, bbox[2] + 5, bbox[3] + 3], radius=5, fill=WHITE, outline=LINE, width=1)
            draw.text((tx, ty), text, font=F_TINY, fill=NAVY)

        first = spray_xy(42, 90)
        second = spray_xy(0, 90 * math.sqrt(2))
        third = spray_xy(-42, 90)
        mound = (cx, cy - 60.5 * scale)
        arc_r = 95 * scale
        draw.arc([mound[0] - arc_r, mound[1] - arc_r, mound[0] + arc_r, mound[1] + arc_r], 204, 336, fill="#DDD6CA", width=3)
        draw.line([first, second], fill="#DDD6CA", width=2)
        draw.line([second, third], fill="#DDD6CA", width=2)
        for base in (first, second, third):
            draw.rounded_rectangle([base[0] - 4, base[1] - 4, base[0] + 4, base[1] + 4], radius=1, fill=WHITE, outline=LINE, width=1)
        draw.ellipse([mound[0] - 4, mound[1] - 4, mound[0] + 4, mound[1] + 4], fill="#DDD6CA")
    else:
        radius = min(w // 2 - 70, h - 230)
        draw.line([cx, cy, cx - radius, cy - radius], fill=LINE, width=4)
        draw.line([cx, cy, cx + radius, cy - radius], fill=LINE, width=4)
        for frac in [0.35, 0.65, 1.0]:
            r = radius * frac
            draw.arc([cx - r, cy - r, cx + r, cy + r], 205, 335, fill="#DDD6CA", width=3)
        draw.polygon([(cx, cy - radius), (cx - 42, cy - radius + 42), (cx, cy - radius + 84), (cx + 42, cy - radius + 42)], outline=LINE)

        def spray_xy(bearing: float, distance: float) -> tuple[float, float]:
            angle = math.radians(-90 + bearing * 0.9)
            r = radius * min(max(distance, 30), 430) / 430
            return cx + math.cos(angle) * r, cy + math.sin(angle) * r

    draw_order = {"Single": 0, "Double": 1, "HomeRun": 2, "Triple": 3}
    for bearing, dist, result, ev in sorted(st.spray, key=lambda item: draw_order.get(item[2], -1)):
        px, py = spray_xy(bearing, min(max(dist, 30), 450))
        color = SPRAY_COLORS.get(result, "#9CA3AA")
        size = 10
        draw.ellipse([px - size, py - size, px + size, py + size], fill=color, outline=WHITE, width=3)
    draw.text((x + 34, y + h - 48), f"Fair BIP {len(st.spray)} | Pull {fmt_pct(st.pull, st.bip)} | Center {fmt_pct(st.center, st.bip)} | Oppo {fmt_pct(st.oppo, st.bip)}", font=F_TINY, fill=MUTED)


def heat_color(value: float, min_v: float, max_v: float) -> str:
    if max_v <= min_v:
        return "#FACC15"
    mid = (min_v + max_v) / 2
    if value <= mid:
        t = max(0.0, min(1.0, (value - min_v) / (mid - min_v)))
        r = int(254 * (1 - t) + 251 * t)
        g = int(240 * (1 - t) + 146 * t)
        b = int(138 * (1 - t) + 60 * t)
    else:
        t = max(0.0, min(1.0, (value - mid) / (max_v - mid)))
        r = int(251 * (1 - t) + 220 * t)
        g = int(146 * (1 - t) + 38 * t)
        b = int(60 * (1 - t) + 38 * t)
    return f"#{r:02x}{g:02x}{b:02x}"


def draw_heatmap(draw: ImageDraw.ImageDraw, x: int, y: int, w: int, h: int, st: SplitStats) -> None:
    panel(draw, (x, y, x + w, y + h), "Heat Map")
    vals = [sum(cell) / len(cell) for row in st.heat for cell in row if cell]
    min_v, max_v = (min(vals), max(vals)) if vals else (70, 100)
    gx, gy = x + 120, y + 135
    cell = min((w - 240) // 5, (h - 250) // 5)
    for r in range(5):
        for c in range(5):
            arr = st.heat[r][c]
            avg = sum(arr) / len(arr) if arr else None
            color = heat_color(avg, min_v, max_v) if avg else "#EFEAE1"
            box = [gx + c * cell, gy + r * cell, gx + (c + 1) * cell - 8, gy + (r + 1) * cell - 8]
            draw.rectangle(box, fill=color, outline=WHITE, width=3)
            label = f"{avg:.0f}" if avg else "-"
            draw.text((box[0] + cell // 2 - 18, box[1] + cell // 2 - 18), label, font=F_TINY, fill=INK)
    zone = [gx + cell, gy + cell, gx + 4 * cell - 8, gy + 4 * cell - 8]
    draw.rectangle(zone, outline=NAVY, width=8)
    plate_y = gy + 5 * cell + 10
    plate = [(gx + 2 * cell, plate_y), (gx + 3 * cell - 8, plate_y), (gx + 3 * cell - 28, plate_y + 34), (gx + int(2.5 * cell) - 4, plate_y + 58), (gx + 2 * cell + 20, plate_y + 34)]
    draw.polygon(plate, outline=NAVY, fill=None)
    legend_y = y + h - 66
    legend = [("Cold", "#FEF08A"), ("Warm", "#FB923C"), ("Hot", "#DC2626")]
    lx = x + 34
    for label, color in legend:
        draw.rectangle([lx, legend_y + 6, lx + 28, legend_y + 34], fill=color, outline=WHITE, width=2)
        draw.text((lx + 38, legend_y), label, font=F_TINY, fill=MUTED)
        lx += 165
    draw.text((x + w - 430, legend_y), "Numbers show avg EV by pitch location.", font=F_TINY, fill=MUTED)


def draw_pitch_table(draw: ImageDraw.ImageDraw, x: int, y: int, w: int, h: int, st: SplitStats) -> None:
    panel(draw, (x, y, x + w, y + h), "Stats By Pitch Type")
    headers = ["Pitch", "P", "Sw%", "Whiff%", "AvgEV", "HH%", "Barrel%"]
    widths = [240, 90, 120, 140, 120, 120, 130]
    yy = y + 92
    xx = x + 34
    draw.rectangle([xx, yy, x + w - 34, yy + 54], fill=NAVY)
    cx = xx
    for head, width in zip(headers, widths):
        draw.text((cx + 8, yy + 12), head, font=F_TABLE_BOLD, fill=WHITE)
        cx += width
    yy += 54
    rows = sorted(
        [(pitch, ps) for pitch, ps in st.pitch_types.items() if pitch != "Undefined"],
        key=lambda kv: kv[1].pitches,
        reverse=True,
    )[:7]
    for i, (pitch, ps) in enumerate(rows):
        fill = WHITE if i % 2 == 0 else "#F0EBE2"
        draw.rectangle([xx, yy, x + w - 34, yy + 54], fill=fill)
        row = [
            pitch[:17],
            str(ps.pitches),
            fmt_pct(ps.swings, ps.pitches),
            fmt_pct(ps.whiffs, ps.swings),
            f"{(ps.ev_sum / ps.ev_count):.1f}" if ps.ev_count else "-",
            fmt_pct(ps.hh, ps.ev_count),
            fmt_pct(ps.barrels, ps.ev_count),
        ]
        cx = xx
        for val, width in zip(row, widths):
            draw.text((cx + 8, yy + 11), val, font=F_TABLE, fill=INK)
            cx += width
        yy += 54


def draw_component_card(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    title: str,
    value: float | None,
    rank: int | None,
    total: int,
    pa: int,
    items: list[tuple[str, float | None, float, str, str]],
    definition: str,
) -> None:
    x1, y1, x2, y2 = box
    draw.rounded_rectangle(box, radius=18, fill="#FBFAF7", outline=LINE, width=3)
    draw.text((x1 + 32, y1 + 28), title, font=F_H2, fill=INK)
    if value is None or rank is None:
        draw.text((x1 + 32, y1 + 92), "Not qualified", font=F_SMALL, fill=RED)
        text_block(
            draw,
            x1 + 32,
            y1 + 145,
            f"No {title} leaderboard profile found for this player. They may not meet the workbook qualification threshold.",
            x2 - x1 - 64,
            F_SMALL,
            MUTED,
            6,
        )
        return

    overall_pct = percentile_rank(float(rank), [float(i) for i in range(1, total + 1)], higher_is_better=False)
    pct_label = f"{ordinal(overall_pct)} percentile" if overall_pct is not None else "Percentile -"
    draw.text((x1 + 32, y1 + 92), f"{pct_label} | {value:.1f} | Rank #{rank} of {total}", font=F_SMALL, fill=MUTED)
    def_y = y1 + 135
    after_def_y = text_block(draw, x1 + 32, def_y, definition, x2 - x1 - 64, F_SMALL, MUTED, 6) + 22
    visible_items = [item for item in items if item[1] is not None]
    row_gap = max(54, min(78, (y2 - after_def_y - 25) // max(len(visible_items), 1)))
    label_w = 420
    pct_w = 70
    bar_w = max(250, (x2 - x1) - label_w - pct_w - 112)
    y = after_def_y
    for label, raw_value, percentile, _color, _direction in visible_items:
        if raw_value is None or percentile is None:
            continue
        value_f = float(raw_value)
        draw.text((x1 + 32, y), f"{label}: {component_value(label, value_f)}", font=F_SMALL, fill=INK)
        bar_x = x1 + 32 + label_w
        draw.rounded_rectangle([bar_x, y + 5, bar_x + bar_w, y + 42], radius=8, fill="#ECE6DC")
        fill_w = int(bar_w * min(max(percentile / 100, 0), 1))
        display_color = percentile_color(int(percentile))
        draw.rounded_rectangle([bar_x, y + 5, bar_x + fill_w, y + 42], radius=8, fill=display_color)
        draw.text((bar_x + bar_w + 16, y), f"{int(percentile)}", font=F_SMALL, fill=INK)
        y += row_gap


def draw_dtr_breakdown(draw: ImageDraw.ImageDraw, x: int, y: int, w: int, h: int, player: Player) -> None:
    panel(draw, (x, y, x + w, y + h), "DTR+ / CCR+ Breakdown")
    dtr = player.dtr_profile
    ctr = player.ctr_profile
    card_gap = 34
    card_w = (w - 68 - card_gap) // 2
    card_y = y + 105
    card_h = h - 145
    dtr_items = [
        ("Damage Score", dtr.damage_score if dtr else None, dtr.percentiles.get("Damage Score") if dtr else None, GOLD, "higher"),
        ("Avg EV", dtr.avg_ev if dtr else None, dtr.percentiles.get("Avg EV") if dtr else None, TEAL, "higher"),
        ("Hard Hit %", dtr.hard_hit if dtr else None, dtr.percentiles.get("Hard Hit %") if dtr else None, GREEN, "higher"),
        ("Barrel %", dtr.barrel if dtr else None, dtr.percentiles.get("Barrel %") if dtr else None, RED, "higher"),
        ("BB %", dtr.bb if dtr else None, dtr.percentiles.get("BB %") if dtr else None, NAVY, "higher"),
        ("K %", dtr.k if dtr else None, dtr.percentiles.get("K %") if dtr else None, "#7B8790", "lower"),
    ]
    ctr_items = [
        ("CCR Score", ctr.score if ctr else None, ctr.percentiles.get("CCR Score") if ctr else None, GOLD, "higher"),
        ("Zone Contact %", ctr.zone_contact if ctr else None, ctr.percentiles.get("Zone Contact %") if ctr else None, GREEN, "higher"),
        ("2-Strike Contact %", ctr.two_strike_contact if ctr else None, ctr.percentiles.get("2-Strike Contact %") if ctr else None, TEAL, "higher"),
        ("In-Zone Swing %", ctr.in_zone_swing if ctr else None, ctr.percentiles.get("In-Zone Swing %") if ctr else None, NAVY, "higher"),
        ("BB %", ctr.bb if ctr else None, ctr.percentiles.get("BB %") if ctr else None, NAVY, "higher"),
        ("Whiff %", ctr.whiff if ctr else None, ctr.percentiles.get("Whiff %") if ctr else None, RED, "lower"),
        ("Chase %", ctr.chase if ctr else None, ctr.percentiles.get("Chase %") if ctr else None, RED, "lower"),
        ("K %", ctr.k if ctr else None, ctr.percentiles.get("K %") if ctr else None, "#7B8790", "lower"),
    ]
    draw_component_card(
        draw,
        (x + 34, card_y, x + 34 + card_w, card_y + card_h),
        "DTR+",
        dtr.dtr if dtr else None,
        dtr.rank if dtr else None,
        dtr.total if dtr else 0,
        dtr.pa if dtr else 0,
        dtr_items,
        "Damage Threat Rating Plus (DTR+): measures a player's offensive ability to generate damage and consistently threaten pitchers through power, quality of contact, and discipline, relative to leage average.",
    )
    draw_component_card(
        draw,
        (x + 34 + card_w + card_gap, card_y, x + 34 + card_w * 2 + card_gap, card_y + card_h),
        "CCR+",
        ctr.ctr if ctr else None,
        ctr.rank if ctr else None,
        ctr.total if ctr else 0,
        ctr.pa if ctr else 0,
        ctr_items,
        "Contact & Control Rating Plus (CCR+): measures a player's offensive ability to control the strike zone and consistently win plate appearances through discipline and contact skill, relative to league average.",
    )


def draw_count_table(draw: ImageDraw.ImageDraw, x: int, y: int, w: int, h: int, st: SplitStats) -> None:
    panel(draw, (x, y, x + w, y + h), "Approach By Count")
    headers = ["Count", "P", "Sw%", "Chase%", "Whiff%", "CSW%", "AvgEV"]
    inner_w = w - 68
    base_widths = [120, 80, 120, 135, 135, 120, 130]
    scale = inner_w / sum(base_widths)
    widths = [int(width * scale) for width in base_widths]
    widths[-1] += inner_w - sum(widths)
    yy = y + 92
    xx = x + 34
    header_h = 58
    row_h = max(48, min(60, (h - 170) // len(COUNT_ORDER)))
    draw.rectangle([xx, yy, x + w - 34, yy + header_h], fill=NAVY)
    cx = xx
    for head, width in zip(headers, widths):
        draw.text((cx + 10, yy + 14), head, font=F_TABLE_BOLD, fill=WHITE)
        cx += width
    yy += header_h
    for i, bucket in enumerate(COUNT_ORDER):
        cs = st.counts.get(bucket, CountStats())
        fill = WHITE if i % 2 == 0 else "#F0EBE2"
        draw.rectangle([xx, yy, x + w - 34, yy + row_h], fill=fill)
        row = [
            bucket,
            str(cs.pitches),
            fmt_pct(cs.swings, cs.pitches),
            fmt_pct(cs.chase_swings, max(cs.pitches - cs.in_zone, 0)),
            fmt_pct(cs.whiffs, cs.swings),
            fmt_pct(cs.csw, cs.pitches),
            f"{(cs.ev_sum / cs.ev_count):.1f}" if cs.ev_count else "-",
        ]
        cx = xx
        for val, width in zip(row, widths):
            draw.text((cx + 10, yy + max(8, (row_h - F_TABLE.size) // 2 - 2)), val, font=F_TABLE, fill=INK)
            cx += width
        yy += row_h


def contact_quality_text(st: SplitStats) -> str:
    return (
        f"Avg EV {st.avg_ev:.1f}, Max EV {st.max_ev:.1f}, Hard-hit {fmt_pct(st.hh, st.ev_count)}, "
        f"Barrel {fmt_pct(st.barrels, st.ev_count)}, GB {fmt_pct(st.gb, st.bip)}, LD {fmt_pct(st.ld, st.bip)}, FB {fmt_pct(st.fb, st.bip)}."
    )


def attack_plan(player: Player, st: SplitStats) -> str:
    if st.pa == 0:
        return "No tracked plate appearances in this split."
    pitch_rows = sorted(
        [(pitch, ps) for pitch, ps in st.pitch_types.items() if pitch != "Undefined"],
        key=lambda kv: pct(kv[1].whiffs, kv[1].swings),
        reverse=True,
    )
    whiff_pitch = next((p for p, ps in pitch_rows if ps.swings >= 10), None)
    damage_pitch = None
    best_ev = -1.0
    for p, ps in st.pitch_types.items():
        if p == "Undefined":
            continue
        if ps.ev_count >= 5:
            ev = ps.ev_sum / ps.ev_count
            if ev > best_ev:
                best_ev = ev
                damage_pitch = p
    plan = []
    if st.ops >= .850:
        plan.append("Do not let him extend early; make him prove he will chase before entering the heart of the zone.")
    elif pct(st.k, st.pa) >= 25:
        plan.append("Expand with two strikes; there is usable swing-and-miss in the profile.")
    else:
        plan.append("He controls the zone enough that execution matters more than tricking him.")
    if whiff_pitch:
        plan.append(f"Best bat-miss path is {whiff_pitch}, especially once ahead.")
    if damage_pitch:
        plan.append(f"Avoid lazy {damage_pitch} in damage counts; that pitch has produced the loudest contact.")
    if pct(st.bb, st.pa) >= 12:
        plan.append("Challenge earlier in counts; he will take walks if pitchers nibble.")
    if pct(st.hh, st.ev_count) >= 30:
        plan.append("Prefer edges and changing eye levels over predictable in-zone fastballs.")
    return " ".join(plan)


def strengths_weaknesses(st: SplitStats) -> tuple[list[str], list[str]]:
    strengths: list[str] = []
    weaknesses: list[str] = []

    if st.bip:
        if pct(st.hh, st.ev_count) >= 35:
            strengths.append(f"Impact contact: {fmt_pct(st.hh, st.ev_count)} hard-hit on {st.ev_count} batted balls.")
        elif pct(st.hh, st.ev_count) < 25:
            weaknesses.append(f"Limited loud contact: {fmt_pct(st.hh, st.ev_count)} hard-hit on {st.ev_count} batted balls.")

        if pct(st.barrels, st.ev_count) >= 10:
            strengths.append(f"Barrel threat when he lifts it: {fmt_pct(st.barrels, st.ev_count)} barrel rate.")
        elif pct(st.barrels, st.ev_count) < 5:
            weaknesses.append(f"Few barrels in sample: {fmt_pct(st.barrels, st.ev_count)} barrel rate.")

        if pct(st.gb, st.bip) >= 45:
            weaknesses.append(f"Ground-ball heavy profile: {fmt_pct(st.gb, st.bip)} of BIP on the ground.")
        if pct(st.ld, st.bip) >= 25:
            strengths.append(f"Line-drive contact shows up: {fmt_pct(st.ld, st.bip)} LD rate.")

    if st.pa:
        if pct(st.bb, st.pa) >= 10:
            strengths.append(f"Will take walks: {fmt_pct(st.bb, st.pa)} BB rate.")
        elif pct(st.bb, st.pa) < 6:
            weaknesses.append(f"Limited walk pressure: {fmt_pct(st.bb, st.pa)} BB rate.")

        if pct(st.k, st.pa) <= 18:
            strengths.append(f"Controls strikeouts: {fmt_pct(st.k, st.pa)} K rate.")
        elif pct(st.k, st.pa) >= 25:
            weaknesses.append(f"Swing-and-miss risk: {fmt_pct(st.k, st.pa)} K rate.")

    if pct(st.whiffs, st.swings) >= 30:
        weaknesses.append(f"Whiff rate can be attacked: {fmt_pct(st.whiffs, st.swings)} per swing.")
    elif st.swings and pct(st.whiffs, st.swings) < 20:
        strengths.append(f"High-contact swing path: {fmt_pct(st.whiffs, st.swings)} whiff per swing.")

    if not strengths:
        strengths.append("Balanced profile without one standout attackable weakness in this split.")
    if not weaknesses:
        weaknesses.append("No major weakness jumps out from the tracked sample; execute to edges.")

    return strengths[:2], weaknesses[:2]


def detailed_strengths_weaknesses(st: SplitStats) -> tuple[list[str], list[str]]:
    strengths: list[str] = []
    weaknesses: list[str] = []

    pitch_rows = sorted(
        [(pitch, ps) for pitch, ps in st.pitch_types.items() if pitch != "Undefined"],
        key=lambda kv: kv[1].pitches,
        reverse=True,
    )
    whiff_risks = sorted(
        [(pitch, pct(ps.whiffs, ps.swings), ps) for pitch, ps in pitch_rows if ps.swings >= 8],
        key=lambda row: row[1],
        reverse=True,
    )
    damage_pitches = sorted(
        [(pitch, ps.ev_sum / ps.ev_count, ps) for pitch, ps in pitch_rows if ps.ev_count >= 5],
        key=lambda row: row[1],
        reverse=True,
    )

    if st.ev_count:
        strengths.append(
            f"Batted-ball sample: {st.ev_count} tracked balls, {st.avg_ev:.1f} avg EV, {st.max_ev:.1f} max EV, {fmt_pct(st.hh, st.ev_count)} hard-hit."
        )
        if pct(st.barrels, st.ev_count) >= 8:
            strengths.append(f"Can punish mistakes in the air: {fmt_pct(st.barrels, st.ev_count)} barrel rate with {fmt_pct(st.ld + st.fb, st.bip)} LD/FB contact.")
        if pct(st.gb, st.bip) >= 45:
            weaknesses.append(f"Ground-ball damage cap: {fmt_pct(st.gb, st.bip)} GB rate, so defenses can steal outs when positioned correctly.")

    if st.pa:
        if pct(st.bb, st.pa) >= 10:
            strengths.append(f"Zone discipline is part of the profile: {fmt_pct(st.bb, st.pa)} walk rate.")
        if pct(st.k, st.pa) >= 24:
            weaknesses.append(f"Strikeout path is available: {fmt_pct(st.k, st.pa)} K rate over {st.pa} PA.")
        elif pct(st.k, st.pa) <= 18:
            strengths.append(f"Tough to finish with strikeouts: {fmt_pct(st.k, st.pa)} K rate.")

    if whiff_risks:
        pitch, whiff_rate, ps = whiff_risks[0]
        weaknesses.append(
            f"Best swing-miss lane is {pitch}: {whiff_rate:.1f}% whiff per swing, avg shape {ps.avg_hb:.1f} HB / {ps.avg_ivb:.1f} IVB."
        )
    if damage_pitches:
        pitch, avg_ev, ps = damage_pitches[0]
        strengths.append(
            f"Does the most damage versus {pitch}: {avg_ev:.1f} avg EV, {fmt_pct(ps.hh, ps.ev_count)} hard-hit, shape {ps.avg_hb:.1f} HB / {ps.avg_ivb:.1f} IVB."
        )

    if not strengths:
        strengths.append("No standout strength in this split; treat the profile as balanced and execution-dependent.")
    if not weaknesses:
        weaknesses.append("No obvious statistical weakness in this split; attack with location quality and sequencing.")

    return strengths[:5], weaknesses[:5]


def movement_takeaways(st: SplitStats) -> list[str]:
    rows = [(pitch, ps) for pitch, ps in st.pitch_types.items() if pitch != "Undefined" and ps.pitches >= 8 and ps.movement_count]
    if not rows:
        return ["Not enough pitch-shape sample to separate movement-based strengths or weaknesses."]

    takeaways: list[str] = []
    ride = sorted(rows, key=lambda kv: kv[1].avg_ivb, reverse=True)[0]
    sweep = sorted(rows, key=lambda kv: abs(kv[1].avg_hb), reverse=True)[0]
    whiff = sorted(
        [(pitch, pct(ps.whiffs, ps.swings), ps) for pitch, ps in rows if ps.swings >= 8],
        key=lambda row: row[1],
        reverse=True,
    )
    damage = sorted(
        [(pitch, ps.ev_sum / ps.ev_count, ps) for pitch, ps in rows if ps.ev_count >= 5],
        key=lambda row: row[1],
        reverse=True,
    )

    takeaways.append(f"Most vertical carry seen: {ride[0]} at {ride[1].avg_ivb:.1f} IVB and {ride[1].avg_hb:.1f} HB.")
    takeaways.append(f"Most horizontal action seen: {sweep[0]} at {sweep[1].avg_hb:.1f} HB and {sweep[1].avg_ivb:.1f} IVB.")
    if whiff:
        takeaways.append(f"Highest whiff shape: {whiff[0][0]} at {whiff[0][1]:.1f}% whiff per swing.")
    if damage:
        takeaways.append(f"Loudest contact shape: {damage[0][0]} at {damage[0][1]:.1f} avg EV.")
    return takeaways


def defensive_shift(st: SplitStats) -> str:
    if st.bip == 0:
        return "No fair-ball sample for a shift recommendation."
    pull_rate = pct(st.pull, st.bip)
    center_rate = pct(st.center, st.bip)
    oppo_rate = pct(st.oppo, st.bip)
    batted_mix = f"Spray mix: {pull_rate:.1f}% pull, {center_rate:.1f}% center, {oppo_rate:.1f}% oppo over {st.bip} BIP."
    if pull_rate >= 45:
        side = "right side" if st.side == "Left" else "left side"
        lane = "right-center" if st.side == "Left" else "left-center"
        return (
            f"{batted_mix} Use a true pull-side shade. Put three infielders leaning to the {side}, with the middle infielder close enough to protect the bag-side ground-ball lane. "
            f"Outfield should shade one to two steps toward {lane}; do not give away the line on two-strike or late-count contact."
        )
    if oppo_rate >= 35:
        side = "left-center" if st.side == "Left" else "right-center"
        return (
            f"{batted_mix} Avoid an aggressive pull shift. Keep the infield mostly straight up, but shade the opposite-side middle infielder a step toward the hole. "
            f"The corner outfielder should protect {side}, especially when pitchers work away or use soft stuff."
        )
    if center_rate >= 45:
        return (
            f"{batted_mix} Stay balanced through the middle. Keep standard infield depth with both middle infielders pinched toward second, and shade outfielders into the gaps. "
            "The priority is taking away low line drives and firm ground balls through the middle, not overplaying either foul line."
        )
    side = "right side" if st.side == "Left" else "left side"
    return (
        f"{batted_mix} Use a light pull-side shade with normal depth. Nudge the infield toward the {side}, keep the short middle lane covered, and leave both outfield gaps playable. "
        "This profile is mixed enough that positioning discipline matters more than a heavy shift."
    )


def draw_player_page(
    draw: ImageDraw.ImageDraw,
    player: Player,
    split_name: str,
    page: int,
    selected_items: set[str] | None = None,
    spray_config: tuple[list[tuple[int, int]], list[tuple[int, str]]] | None = None,
) -> None:
    active_items = selected_items

    def shown(item: str) -> bool:
        return active_items is None or item in active_items

    st = player.splits[split_name]
    header(draw, player.display, split_name, page)
    if shown("Report Header"):
        draw.text((MARGIN, 170), player.display, font=F_TITLE, fill=INK)
        draw.text((MARGIN, 255), f"{split_name} Hitter Report | Team: {', '.join(sorted(st.teams)) or '-'} | Bats: {st.side}", font=F_SMALL, fill=MUTED)

    dtr_value = f"{player.dtr:.1f} #{player.dtr_rank}" if player.dtr is not None and player.dtr_rank is not None else "NQ"
    ctr_value = f"{player.ctr:.1f} #{player.ctr_rank}" if player.ctr is not None and player.ctr_rank is not None else "NQ"
    metrics = [
        ("PA", str(st.pa), NAVY),
        ("AVG", f"{st.avg:.3f}".replace("0.", "."), TEAL),
        ("OPS", f"{st.ops:.3f}".replace("0.", "."), GOLD),
        ("DTR+", dtr_value, GREEN),
        ("CCR+", ctr_value, NAVY),
        ("HR", str(st.hr), RED),
        ("BBE", str(st.ev_count), NAVY),
        ("HH%", fmt_pct(st.hh, st.ev_count), TEAL),
        ("Barrel%", fmt_pct(st.barrels, st.ev_count), GOLD),
    ]
    metrics = [(label, val, color) for label, val, color in metrics if shown(label)]
    if metrics:
        x = MARGIN
        metric_gap = 18
        metric_w = (PAGE_W - 2 * MARGIN - metric_gap * (len(metrics) - 1)) // len(metrics)
        for label, val, color in metrics:
            metric(draw, x, 340, label, val, color, metric_w)
            x += metric_w + metric_gap

    strengths, weaknesses = detailed_strengths_weaknesses(st)
    if shown("Comprehensive Attack Plan") or shown("Strengths") or shown("Weaknesses"):
        panel(draw, (MARGIN, 520, PAGE_W - MARGIN, 1490), "Comprehensive Attack Plan")
        if shown("Comprehensive Attack Plan"):
            draw.text((MARGIN + 48, 610), "Plan", font=F_H2, fill=NAVY)
            text_block(draw, MARGIN + 48, 680, attack_plan(player, st), PAGE_W - 2 * MARGIN - 96, F_BODY, INK, 12)
            draw.line([MARGIN + 48, 850, PAGE_W - MARGIN - 48, 850], fill=LINE, width=3)
        col_w = (PAGE_W - 2 * MARGIN - 130) // 2
        sx, wx = MARGIN + 48, MARGIN + 105 + col_w
        if shown("Strengths"):
            draw.text((sx, 910), "Strengths", font=F_H2, fill=GREEN)
            sy = 985
            for item in strengths:
                sy = text_block(draw, sx, sy, f"- {item}", col_w, F_SMALL, INK, 8)
                sy += 16
        if shown("Weaknesses"):
            draw.text((wx, 910), "Weaknesses", font=F_H2, fill=RED)
            wy = 985
            for item in weaknesses:
                wy = text_block(draw, wx, wy, f"- {item}", col_w, F_SMALL, INK, 8)
                wy += 16
        if player.dtr_rank is not None:
            draw.text((MARGIN + 48, 1415), f"DTR+ overall rank: #{player.dtr_rank} of {player.dtr_total}", font=F_SMALL, fill=MUTED)

    if shown("Spray Chart"):
        wall_specs, dimension_labels = spray_config if spray_config else (None, None)
        draw_spray(draw, MARGIN, 1560, 1100, 610, st, wall_specs, dimension_labels)
    if shown("Stats By Pitch Type"):
        draw_pitch_table(draw, MARGIN + 1160, 1560, PAGE_W - 2 * MARGIN - 1160, 610, st)
    if shown("Heat Map"):
        draw_heatmap(draw, MARGIN, 2240, 1100, 730, st)
    if shown("Approach By Count"):
        draw_count_table(draw, MARGIN + 1160, 2240, PAGE_W - 2 * MARGIN - 1160, 730, st)
    footer(draw)


def draw_pitch_analysis_page(draw: ImageDraw.ImageDraw, player: Player, split_name: str, page: int, selected_items: set[str] | None = None) -> None:
    active_items = selected_items

    def shown(item: str) -> bool:
        return active_items is None or item in active_items

    st = player.splits[split_name]
    header(draw, player.display, split_name, page)
    draw.text((MARGIN, 170), player.display, font=F_TITLE, fill=INK)
    draw.text((MARGIN, 255), f"{split_name} Hitter Report | Team: {', '.join(sorted(st.teams)) or '-'} | Bats: {st.side}", font=F_SMALL, fill=MUTED)
    if shown("Defensive Shift") or shown("Contact Quality Summary"):
        panel(draw, (MARGIN, 340, PAGE_W - MARGIN, 720), "Defensive Shift")
        if shown("Defensive Shift"):
            text_block(draw, MARGIN + 50, 440, defensive_shift(st), PAGE_W - 2 * MARGIN - 100, F_BODY, INK, 12)
        if shown("Contact Quality Summary"):
            draw.text((MARGIN + 50, 650), contact_quality_text(st), font=F_SMALL, fill=MUTED)

    if shown("DTR+ / CCR+ Breakdown"):
        draw_dtr_breakdown(draw, MARGIN, 790, PAGE_W - 2 * MARGIN, 1900, player)
    footer(draw)


def build_pdf(
    players: list[Player],
    output_path: Path,
    selected_items: list[str] | None = None,
    selected_splits: list[str] | None = None,
    spray_configs: dict[tuple[str, str], tuple[list[tuple[int, int]], list[tuple[int, str]]]] | None = None,
) -> None:
    pages: list[Image.Image] = []
    page_num = 1
    selected_set = set(selected_items) if selected_items is not None else None
    splits = selected_splits or ["Overall"]
    spray_configs = spray_configs or {}
    has_analysis_page = selected_set is None or bool(selected_set & {"Defensive Shift", "Contact Quality Summary", "DTR+ / CCR+ Breakdown"})
    for p in players:
        for split in splits:
            if split not in p.splits or p.splits[split].pa == 0:
                continue
            page, draw = new_page()
            draw_player_page(draw, p, split, page_num, selected_set, spray_configs.get((p.display, split)))
            pages.append(page)
            page_num += 1
            if has_analysis_page:
                pitch_page, draw = new_page()
                draw_pitch_analysis_page(draw, p, split, page_num, selected_set)
                pages.append(pitch_page)
                page_num += 1
    if not pages:
        return
    pages[0].save(
        output_path,
        "PDF",
        resolution=300.0,
        save_all=True,
        append_images=pages[1:],
        quality=95,
        subsampling=0,
    )


def require_file(path: Path, label: str) -> None:
    if not path.exists():
        raise FileNotFoundError(f"{label} not found: {path}")


def validate_inputs() -> None:
    require_file(CSV_PATH, "Source data file")
    require_file(DTR_PATH, "DTR workbook")
    if not CTR_PATH.exists():
        print(f"Warning: CCR workbook not found: {CTR_PATH}. CCR+ panels will show NQ.")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Build advanced hitter PDF packets.")
    parser.add_argument("--report", default="miners", choices=sorted(REPORTS), help="Saved report config to build.")
    parser.add_argument(
        "--players",
        help="Semicolon-separated display names for an ad hoc packet. Example: \"Jackie Urbaez; Chris Davis\"",
    )
    parser.add_argument("--players-file", help="Text file with one display name per line for an ad hoc packet.")
    parser.add_argument("--output", help="Output PDF filename or path. Defaults to the selected report output.")
    parser.add_argument("--csv", help=f"CSV/XLSX data file to use. Defaults to {CSV_PATH.name}.")
    parser.add_argument("--dtr", help=f"DTR workbook to use. Defaults to {DTR_PATH.name}.")
    parser.add_argument("--ctr", help="CCR workbook to use. Defaults to Frontier 2025 CCR plus.xlsx.")
    parser.add_argument("--list-reports", action="store_true", help="Show saved report configs and exit.")
    return parser.parse_args()


def main() -> None:
    global CSV_PATH, DTR_PATH, CTR_PATH
    args = parse_args()
    if args.list_reports:
        for report_name, config in REPORTS.items():
            print(f"{report_name}: {config['output']}")
        return

    if args.csv:
        CSV_PATH = Path(args.csv)
        if not CSV_PATH.is_absolute():
            CSV_PATH = BASE_DIR / CSV_PATH
    if args.dtr:
        DTR_PATH = Path(args.dtr)
        if not DTR_PATH.is_absolute():
            DTR_PATH = BASE_DIR / DTR_PATH
    if args.ctr:
        CTR_PATH = Path(args.ctr)
        if not CTR_PATH.is_absolute():
            CTR_PATH = BASE_DIR / CTR_PATH

    if args.players_file:
        requested = custom_player_specs(Path(args.players_file).read_text(encoding="utf-8"))
        default_output = "advanced_custom_hitters_packet.pdf"
    elif args.players:
        requested = custom_player_specs(args.players)
        default_output = "advanced_custom_hitters_packet.pdf"
    else:
        requested = report_player_specs(args.report)
        default_output = str(REPORTS[args.report]["output"])

    output_path = Path(args.output) if args.output else BASE_DIR / default_output
    if not output_path.is_absolute():
        output_path = BASE_DIR / output_path

    validate_inputs()
    players = collect_players(requested)
    if not players:
        requested_names = ", ".join(name for name, _aliases in requested)
        raise SystemExit(f"No matching hitters found in {CSV_PATH.name}: {requested_names}")
    build_pdf(players, output_path)
    print(f"Wrote {output_path} with {len(players)} hitters")


if __name__ == "__main__":
    main()
