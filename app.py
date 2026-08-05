"""
Skäroptimering 2D — MVP
=======================

Streamlit-app som löser 2D Cutting Stock (bin packing) för plåt- och
skivmaterial. Målet är att minimera antalet råmaterialskivor för en
given skärlista.

Kör med:  streamlit run app.py
"""

from __future__ import annotations

import io
import itertools
import json
import logging
import urllib.parse
import math
import re
from dataclasses import dataclass, field

import matplotlib

matplotlib.use("Agg")  # måste sättas före pyplot-importen

import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import Circle, Rectangle
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from rectpack import (
    SORT_AREA,
    SORT_DIFF,
    SORT_LSIDE,
    SORT_PERI,
    GuillotineBafSas,
    GuillotineBlsfSas,
    GuillotineBssfSas,
    MaxRectsBaf,
    MaxRectsBl,
    MaxRectsBlsf,
    MaxRectsBssf,
    PackingBin,
    PackingMode,
    newPacker,
)


# ---------------------------------------------------------------------------
# Konstanter
# ---------------------------------------------------------------------------

# rectpack räknar snabbast och exakt på heltal. Vi skalar därför alla mått till
# tiondels millimeter internt, så att t.ex. kerf 3,2 mm hanteras utan
# flyttalsfel, och skalar tillbaka vid utritning.
SCALE = 10

MAX_PARTS = 2000  # skyddsräcke så att en felskriven kvantitet inte fryser appen

SHAPE_RECTANGLE = "Rektangel"
SHAPE_CIRCLE = "Cirkel"
SHAPE_FREE = "Fri form"
SHAPES = (SHAPE_RECTANGLE, SHAPE_CIRCLE, SHAPE_FREE)


def true_part_area(width: float, length: float, shape: str, stated_area_m2: float | None) -> float:
    """Detaljens verkliga yta i mm², till skillnad från ämnets.

    Packningen sker alltid mot den omslutande rektangeln — en såg eller ett
    skärhuvud måste ändå ha den ytan reserverad. Men materialredovisningen ska
    utgå från vad som faktiskt blir detalj, annars döljs spillet inne i ämnet.
    """
    bounding = width * length
    if shape == SHAPE_CIRCLE:
        diameter = min(width, length)
        return math.pi * (diameter / 2) ** 2
    if shape == SHAPE_FREE and stated_area_m2 and stated_area_m2 > 0:
        return min(stated_area_m2 * 1e6, bounding)  # kan aldrig överstiga ämnet
    return bounding

THICKNESS_TOLERANCE = 0.5  # mm — hur nära två tjockleksvärden räknas som samma material

DEFAULT_STOCK = pd.DataFrame(
    [
        {"Material": "Plywood", "Tjocklek (mm)": 12.0, "Bredd (mm)": 1220.0, "Längd (mm)": 2440.0, "Pris/skiva (kr)": 450.0},
        {"Material": "Plywood", "Tjocklek (mm)": 19.0, "Bredd (mm)": 1220.0, "Längd (mm)": 2440.0, "Pris/skiva (kr)": 620.0},
        {"Material": "Spånskiva", "Tjocklek (mm)": 22.0, "Bredd (mm)": 1250.0, "Längd (mm)": 2500.0, "Pris/skiva (kr)": 390.0},
        {"Material": "Plåt", "Tjocklek (mm)": 1.5, "Bredd (mm)": 1000.0, "Längd (mm)": 2000.0, "Pris/skiva (kr)": 780.0},
    ]
)

PACK_FAMILIES: dict[str, tuple] = {
    "MaxRects – bäst materialutnyttjande": (
        MaxRectsBssf,
        MaxRectsBaf,
        MaxRectsBlsf,
        MaxRectsBl,
    ),
    "Guillotine – anpassad för skivsåg": (
        GuillotineBssfSas,
        GuillotineBafSas,
        GuillotineBlsfSas,
    ),
}

SORT_ALGOS = (SORT_AREA, SORT_PERI, SORT_LSIDE, SORT_DIFF)
BIN_ALGOS = (PackingBin.BBF, PackingBin.BFF, PackingBin.Global)

BIN_NAMES = {
    PackingBin.BBF: "bäst-passande skiva",
    PackingBin.BFF: "första lediga skiva",
    PackingBin.Global: "global",
}
SORT_NAMES = {
    SORT_AREA: "yta",
    SORT_PERI: "omkrets",
    SORT_LSIDE: "längsta sida",
    SORT_DIFF: "sidskillnad",
}

DEFAULT_PARTS = pd.DataFrame(
    [
        {"Detalj": "Gavel", "Bredd (mm)": 600.0, "Längd (mm)": 800.0, "Material": "Plywood", "Tjocklek (mm)": 19.0, "Antal": 4},
        {"Detalj": "Hylla", "Bredd (mm)": 380.0, "Längd (mm)": 1150.0, "Material": "Plywood", "Tjocklek (mm)": 19.0, "Antal": 6},
        {"Detalj": "Baksida", "Bredd (mm)": 780.0, "Längd (mm)": 1140.0, "Material": "Plywood", "Tjocklek (mm)": 12.0, "Antal": 2},
        {"Detalj": "Front", "Bredd (mm)": 496.0, "Längd (mm)": 716.0, "Material": "Plywood", "Tjocklek (mm)": 19.0, "Antal": 8},
        {"Detalj": "Sockel", "Bredd (mm)": 100.0, "Längd (mm)": 1150.0, "Material": "Plywood", "Tjocklek (mm)": 12.0, "Antal": 3},
        {"Detalj": "Plåtbeslag", "Bredd (mm)": 150.0, "Längd (mm)": 400.0, "Material": "Plåt", "Tjocklek (mm)": 1.5, "Antal": 10},
        {"Detalj": "Fläns", "Bredd (mm)": 300.0, "Längd (mm)": 300.0, "Material": "Plåt", "Tjocklek (mm)": 1.5, "Antal": 6},
    ]
)
DEFAULT_PARTS["Form"] = [SHAPE_RECTANGLE] * (len(DEFAULT_PARTS) - 1) + [SHAPE_CIRCLE]
DEFAULT_PARTS["Yta (m2)"] = None


# ---------------------------------------------------------------------------
# Användningsstatistik
# ---------------------------------------------------------------------------

_events = logging.getLogger("skaroptimering.events")


def log_event(event: str, **fields) -> None:
    """Loggar en anonym händelse, läsbar i Streamlit Cloud under «Manage app».

    Bara formen på användningen loggas — antal detaljtyper, antal skivor,
    utnyttjande. Aldrig måtten, namnen eller materialen. Skärlistan är kundens
    egen konstruktion och hör inte hemma i en statistiklogg; dessutom slipper
    man därmed hela frågan om personuppgifter i loggar.

    Att skriva till loggen i stället för till en fil är medvetet: filsystemet
    på Community Cloud nollställs vid omstart, medan loggen går att läsa direkt
    i webbgränssnittet. När appen ändå får en databas för sparade projekt är
    det här den punkt där händelserna i stället skickas dit.
    """
    payload = {"event": event, **fields}
    _events.warning("ANVANDNING %s", json.dumps(payload, ensure_ascii=False))


# --- Återkoppling -------------------------------------------------------------

CONTACT_EMAIL = "optigrom.labs@gmail.com"


def contact_link(text: str, subject: str, body: str = "") -> str:
    """Mejllänk med förifyllt ämne.

    Ämnesraden är förifylld av två skäl: mottagaren kan sortera inkorgen utan
    att öppna varje mejl, och avsändaren slipper det värsta hindret — att
    komma på vad man ska skriva i ämnesfältet på ett mejl till en främling.

    Kodningen sker med ``quote`` och inte standardens ``quote_plus``: en
    mailto-adress är ingen formulärpost, så mellanslag måste bli %20. Med
    plustecken avkodar ingen mejlklient dem tillbaka, utan de hamnar synligt i
    ämnesraden — «Skäroptimering+–+fel».
    """
    query = {"subject": subject}
    if body:
        query["body"] = body
    encoded = urllib.parse.urlencode(query, safe="", quote_via=urllib.parse.quote)
    return f"[{text}](mailto:{CONTACT_EMAIL}?{encoded})"


# ---------------------------------------------------------------------------
# Datamodell
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Placement:
    """En placerad detalj på en skiva. Alla mått i mm, faktiska (utan kerf)."""

    type_index: int
    name: str
    x: float
    y: float
    width: float
    length: float
    rotated: bool

    @property
    def area(self) -> float:
        return self.width * self.length


@dataclass
class Solution:
    sheets: list[list[Placement]] = field(default_factory=list)
    unplaced: list[str] = field(default_factory=list)
    strategy: str = ""

    @property
    def sheet_count(self) -> int:
        return len(self.sheets)

    @property
    def part_area(self) -> float:
        return sum(p.area for sheet in self.sheets for p in sheet)


# ---------------------------------------------------------------------------
# Hjälpfunktioner
# ---------------------------------------------------------------------------


def sv(value: float, decimals: int = 1) -> str:
    """Formaterar tal svenskt: decimalkomma och mellanslag som tusentalsavgränsare."""
    text = f"{value:,.{decimals}f}"
    return text.replace(",", "\u00a0").replace(".", ",")


def to_units(mm: float) -> int:
    """mm -> interna heltalsenheter (tiondels mm)."""
    return int(round(mm * SCALE))


def largest_free_rect(
    placements: list[Placement], stock_w: float, stock_l: float, trim: float
) -> tuple[float, float, float, float] | None:
    """Största sammanhängande tomma rektangeln på en skiva: (x, y, bredd, längd).

    Spillsiffran räknar all oanvänd yta som förlust, men den sista skivans rest
    är ofta en hel bit som går rakt upp på spilllagret. Den här funktionen mäter
    hur stor den biten faktiskt är, så att restmaterial kan skiljas från skrot.

    Kandidatkanterna är detaljernas egna kanter plus skivans — optimum ligger
    alltid mot minst en sådan kant, så sökningen är uttömmande.
    """
    x0, y0 = trim, trim
    x1, y1 = stock_w - trim, stock_l - trim
    if x1 <= x0 or y1 <= y0:
        return None

    blocks = [(p.x, p.y, p.x + p.width, p.y + p.length) for p in placements]
    xs = sorted({x0, x1} | {b[0] for b in blocks} | {b[2] for b in blocks})
    xs = [x for x in xs if x0 <= x <= x1]

    best: tuple[float, float, float, float] | None = None
    best_area = 0.0

    for i, xa in enumerate(xs[:-1]):
        for xb in xs[i + 1:]:
            width = xb - xa
            if width <= 0 or width * (y1 - y0) <= best_area:
                continue  # kan inte slå nuvarande bästa ens med full höjd
            # Detaljer som skär detta x-intervall blockerar sina y-intervall.
            spans = sorted(
                (max(b[1], y0), min(b[3], y1))
                for b in blocks
                if b[0] < xb and b[2] > xa
            )
            cursor = y0
            for start, end in spans:
                if start > cursor:
                    area = width * (start - cursor)
                    if area > best_area:
                        best_area, best = area, (xa, cursor, width, start - cursor)
                cursor = max(cursor, end)
                if cursor >= y1:
                    break
            if cursor < y1:
                area = width * (y1 - cursor)
                if area > best_area:
                    best_area, best = area, (xa, cursor, width, y1 - cursor)

    return best


def offcut_yield(
    offcut_w: float,
    offcut_l: float,
    parts: tuple[tuple[str, float, float, int], ...],
    kerf: float,
    rotation: bool,
) -> list[tuple[str, int]]:
    """Vilka detaljer ur skärlistan som ryms i en restbit, och hur många.

    Ett måttkrav i millimeter säger bara att biten är stor — inte att den är
    till någon nytta. Det här svarar på den fråga som faktiskt avgör om biten
    ska sparas eller kastas: går det att kapa något ur den?

    Antalet räknas som hur många som får plats radvis i den bästa av de två
    orienteringarna. Det är en undre gräns, inte en packning — en riktig
    optimering av restbiten kan ge fler.
    """
    results: list[tuple[str, int]] = []
    for name, width, length, _qty in parts:
        best = 0
        orientations = [(width, length)]
        if rotation:
            orientations.append((length, width))
        for w, l in orientations:
            if w > offcut_w or l > offcut_l:
                continue
            # Hur många ryms i bredd respektive längd, med snitt emellan.
            across = int((offcut_w + kerf) // (w + kerf))
            along = int((offcut_l + kerf) // (l + kerf))
            best = max(best, across * along)
        if best:
            results.append((name, best))
    results.sort(key=lambda r: -r[1])
    return results


def sheet_fill(sheet: list[Placement], sheet_area: float) -> float:
    """Fyllnadsgrad 0–1 för en enskild skiva."""
    if sheet_area <= 0:
        return 0.0
    return sum(p.area for p in sheet) / sheet_area


def normalise(text: str) -> str:
    """Normaliserar materialnamn för jämförelse: gemener, städat mellanslag."""
    return " ".join(str(text).strip().casefold().split())


# --- Inläsning av uppladdade filer -------------------------------------------

# Kolumnnamn vi accepterar vid uppladdning. Leverantörsfiler och orderexporter
# använder sällan exakt samma rubriker, så vi matchar mot en aliaslista i
# stället för att kräva en exakt mall.
STOCK_COLUMNS: dict[str, tuple[str, ...]] = {
    "Material": ("material", "materialtyp", "skivtyp", "artikel", "artikelnamn", "typ", "sort", "benamning"),
    "Tjocklek (mm)": ("tjocklek", "godstjocklek", "thickness", "tj"),
    "Bredd (mm)": ("bredd", "width", "b"),
    "Längd (mm)": ("langd", "length", "l"),
    "Pris/skiva (kr)": ("pris skiva", "pris per skiva", "pris", "styckpris", "apris", "price", "kostnad"),
}

PARTS_COLUMNS: dict[str, tuple[str, ...]] = {
    "Detalj": ("detalj", "namn", "benamning", "beskrivning", "artikel", "part", "name", "position"),
    "Bredd (mm)": ("bredd", "width", "b"),
    "Längd (mm)": ("langd", "length", "l"),
    "Material": ("material", "materialtyp", "skivtyp", "sort", "typ"),
    "Tjocklek (mm)": ("tjocklek", "godstjocklek", "thickness", "tj"),
    "Antal": ("antal", "kvantitet", "kvant", "styck", "st", "qty", "quantity", "amount"),
    "Form": ("form", "geometri", "shape", "typ av form"),
    "Yta (m2)": ("yta", "verklig yta", "area", "ytm2", "area m2"),
}

# Kolumner som får saknas i en uppladdad fil. En orderexport innehåller sällan
# formuppgifter — då antas rektangel, vilket är det vanliga.
OPTIONAL_PARTS_COLUMNS = frozenset({"Form", "Yta (m2)"})

NUMERIC_COLUMNS = {"Tjocklek (mm)", "Bredd (mm)", "Längd (mm)", "Pris/skiva (kr)", "Antal", "Yta (m2)"}


def column_key(name: str) -> str:
    """Normaliserar en kolumnrubrik så att 'Längd (mm)', 'langd_mm' och
    'LENGTH' hamnar på samma nyckel."""
    text = str(name).strip().casefold()
    text = re.sub(r"\(.*?\)", " ", text)  # bort med enhet inom parentes
    text = text.replace("å", "a").replace("ä", "a").replace("ö", "o")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    text = re.sub(r"\b(mm|kr|sek|st)\b", " ", text)
    return " ".join(text.split())


def coerce_numeric(series: pd.Series) -> pd.Series:
    """Tolkar tal robust: hanterar decimalkomma, tusentalsmellanslag och
    enheter som följt med i cellen ('1 220 mm', '450,50 kr')."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    cleaned = (
        series.astype(str)
        .str.replace("\u00a0", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.replace(r"[^0-9.\-]", "", regex=True)
    )
    return pd.to_numeric(cleaned, errors="coerce")


def read_uploaded_table(file) -> pd.DataFrame:
    """Läser en uppladdad CSV- eller Excel-fil till en DataFrame."""
    name = str(getattr(file, "name", "")).lower()
    if name.endswith((".xlsx", ".xlsm", ".xls")):
        return pd.read_excel(file)

    raw = file.getvalue()
    if isinstance(raw, bytes):
        raw = raw.decode("utf-8-sig", errors="replace")
    # Svenska exportfiler använder oftast semikolon och decimalkomma, men vi
    # provar de vanliga varianterna och tar den som ger flest kolumner.
    best: pd.DataFrame | None = None
    for sep in (";", ",", "\t", "|"):
        try:
            candidate = pd.read_csv(io.StringIO(raw), sep=sep)
        except Exception:
            continue
        if best is None or candidate.shape[1] > best.shape[1]:
            best = candidate
    if best is None or best.shape[1] < 2:
        raise ValueError(
            "Kunde inte tolka filen. Spara den som CSV (semikolon- eller "
            "kommaseparerad) eller som Excel-fil, och se till att första raden "
            "innehåller kolumnrubriker."
        )
    return best


def prepare_table(
    df: pd.DataFrame,
    spec: dict[str, tuple[str, ...]],
    optional: frozenset[str] = frozenset(),
) -> tuple[pd.DataFrame, list[str]]:
    """Mappar en inläst tabells kolumner mot appens schema.

    Returnerar den städade tabellen och en lista med anmärkningar. Saknas en
    obligatorisk kolumn kastas ValueError med en förklaring — bättre att stoppa
    än att tyst räkna på en tabell vi tolkat fel.
    """
    lookup: dict[str, str] = {}
    for canonical, aliases in spec.items():
        lookup[column_key(canonical)] = canonical
        for alias in aliases:
            lookup.setdefault(column_key(alias), canonical)

    rename: dict[str, str] = {}
    for raw_col in df.columns:
        canonical = lookup.get(column_key(raw_col))
        if canonical and canonical not in rename.values():
            rename[raw_col] = canonical

    out = df.rename(columns=rename)
    for column in optional:
        if column not in out.columns:
            out[column] = pd.NA
    missing = [c for c in spec if c not in out.columns and c not in optional]
    if missing:
        raise ValueError(
            "Följande kolumner saknas eller kunde inte tolkas: "
            + ", ".join(missing)
            + ". Filens rubriker lästes som: "
            + ", ".join(str(c) for c in df.columns)
            + ". Ladda ned mallen nedan för rätt format."
        )

    out = out[list(spec)].copy()
    notes: list[str] = []
    for col in spec:
        if col in NUMERIC_COLUMNS:
            before = out[col].notna().sum()
            out[col] = coerce_numeric(out[col])
            lost = int(before - out[col].notna().sum())
            if lost:
                notes.append(f"{lost} rad(er) hade ett otolkbart värde i «{col}» och lämnades tomma.")
        else:
            out[col] = out[col].astype(str).str.strip()

    if "Antal" in out.columns:
        out["Antal"] = out["Antal"].round().astype("Int64")

    before_rows = len(out)
    out = out.dropna(how="all")
    if before_rows - len(out):
        notes.append(f"{before_rows - len(out)} tom(ma) rad(er) togs bort.")

    # Rader som saknar ett obligatoriskt värde sorteras bort av valideringen
    # längre fram. Bättre att säga det direkt vid uppladdningen än att låta
    # användaren undra vart en artikel tog vägen.
    required = [c for c in spec if c in NUMERIC_COLUMNS and c not in optional]
    if required:
        incomplete = int(out[required].isna().any(axis=1).sum())
        if incomplete:
            notes.append(
                f"{incomplete} rad(er) saknar värde i någon av kolumnerna "
                f"{', '.join(required)} och kommer att hoppas över vid beräkningen."
            )

    return out.reset_index(drop=True), notes


def template_bytes(df: pd.DataFrame, sheet_name: str = "Mall") -> bytes:
    """Mall att ladda ned som Excel — formatet inköp och produktion redan
    arbetar i. Rubrikraden låses och kolumnerna breddas så att filen går att
    fylla i direkt utan att först städas."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        worksheet = writer.sheets[sheet_name]
        for i, column in enumerate(df.columns, start=1):
            width = max(len(str(column)), *(len(str(v)) for v in df[column])) + 4
            worksheet.column_dimensions[get_column_letter(i)].width = min(width, 28)
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0E5C63")
        worksheet.freeze_panes = "A2"
    return buffer.getvalue()


def group_by_material_thickness(
    parts: tuple[tuple[str, float, float, str, float, int, str, float | None], ...],
) -> dict[tuple[str, float], tuple]:
    """Grupperar detaljer (namn, bredd, längd, material, tjocklek, antal) per
    (material, tjocklek).

    Både material och tjocklek avgör vilken skiva en detalj kan ligga på — två
    material kan råka dela tjocklek utan att vara utbytbara (t.ex. 19 mm
    plywood och 19 mm MDF), så gruppnyckeln måste vara paret, inte tjockleken
    ensam. Tjockleken avrundas till närmaste tiondels mm för att tåla
    inmatningsavrundning; materialnamnet normaliseras (gemener, städat
    mellanslag) så att "Plywood" och "plywood " räknas som samma grupp.
    """
    groups: dict[tuple[str, float], list[tuple[str, float, float, int]]] = {}
    extras: dict[tuple[str, float], list[tuple[str, float]]] = {}
    labels: dict[tuple[str, float], str] = {}
    for name, width, length, material, thickness, qty, shape, stated in parts:
        key = (normalise(material), round(thickness, 1))
        # Packningen sker mot den omslutande rektangeln; formen bärs vid sidan
        # av så att redovisningen kan skilja detalj från ämne.
        groups.setdefault(key, []).append((name, width, length, qty))
        extras.setdefault(key, []).append((shape, true_part_area(width, length, shape, stated)))
        labels.setdefault(key, str(material).strip())
    return {
        k: (labels[k], tuple(v), tuple(s for s, _a in extras[k]), tuple(a for _s, a in extras[k]))
        for k, v in sorted(groups.items(), key=lambda kv: (kv[0][0], kv[0][1]))
    }


def solution_true_area(solution: Solution, true_areas: tuple[float, ...]) -> float:
    """Summan av detaljernas verkliga yta — inte ämnenas."""
    return sum(true_areas[p.type_index] for sheet in solution.sheets for p in sheet)


def match_stock(material: str, thickness: float, stock: pd.DataFrame) -> pd.Series | None:
    """Hittar den råmaterialrad vars material OCH tjocklek matchar en
    detaljgrupp. Materialet jämförs normaliserat (skiftläge/mellanslag
    ignoreras); tjockleken inom ``THICKNESS_TOLERANCE``.

    Finns flera rader som matchar båda (t.ex. samma material/tjocklek från två
    leverantörer) väljs den med lägst pris per kvadratmeter.
    """
    same_material = stock[stock["Material"].map(normalise) == normalise(material)]
    if same_material.empty:
        return None
    candidates = same_material[(same_material["Tjocklek (mm)"] - thickness).abs() <= THICKNESS_TOLERANCE]
    if candidates.empty:
        return None
    price_per_m2 = candidates["Pris/skiva (kr)"] / (
        candidates["Bredd (mm)"] * candidates["Längd (mm)"] / 1e6
    )
    return candidates.loc[price_per_m2.idxmin()]


# ---------------------------------------------------------------------------
# Optimering
# ---------------------------------------------------------------------------


def _pack_once(
    bin_w: int,
    bin_l: int,
    rects: list[tuple[int, int, int, str]],
    bin_algo,
    pack_algo,
    sort_algo,
    rotation: bool,
    kerf_units: int,
    trim_mm: float,
) -> tuple[list[list[Placement]], list[str]]:
    """Kör en packning med en given algoritmkombination.

    ``rects`` är (bredd, längd, typindex, namn) i interna enheter *inklusive*
    kerf. Returnerar skivor med faktiska mått i mm samt namn på detaljer som
    inte fick plats.
    """
    packer = newPacker(
        mode=PackingMode.Offline,
        bin_algo=bin_algo,
        pack_algo=pack_algo,
        sort_algo=sort_algo,
        rotation=rotation,
    )

    for rid, (w, l, _type_index, _name) in enumerate(rects):
        packer.add_rect(w, l, rid)

    # I värsta fall behövs en skiva per detalj. rectpack skapar skivorna lazy,
    # så ett högt tak kostar ingenting.
    packer.add_bin(bin_w, bin_l, count=max(1, len(rects)))
    packer.pack()

    sheets: list[list[Placement]] = []
    placed: set[int] = set()

    for abin in packer:
        if len(abin) == 0:
            continue  # rectpack kan lämna öppna, tomma skivor efter sig
        placements: list[Placement] = []
        for rect in abin:
            rid = rect.rid
            placed.add(rid)
            src_w, _src_l, type_index, name = rects[rid]
            placements.append(
                Placement(
                    type_index=type_index,
                    name=name,
                    # Kerfen ligger som en osynlig remsa till höger om och
                    # ovanför detaljen — därför ritas råa x/y men reducerade mått.
                    x=trim_mm + rect.x / SCALE,
                    y=trim_mm + rect.y / SCALE,
                    width=(rect.width - kerf_units) / SCALE,
                    length=(rect.height - kerf_units) / SCALE,
                    rotated=rect.width != src_w,
                )
            )
        placements.sort(key=lambda p: (p.y, p.x))
        sheets.append(placements)

    unplaced = [rects[rid][3] for rid in range(len(rects)) if rid not in placed]
    return sheets, unplaced


@st.cache_data(show_spinner=False)
def solve(
    parts: tuple[tuple[str, float, float, int], ...],
    stock_w: float,
    stock_l: float,
    kerf: float,
    trim: float,
    rotation: bool,
    family: str,
    thorough: bool,
) -> Solution:
    """Packar skärlistan på så få skivor som möjligt.

    Kerf-modell: varje detalj växer med en kerf i bredd och längd, och skivan
    växer med en kerf. Det motsvarar att varje snitt "ägs" av detaljen till
    vänster om/under det — den yttersta detaljen mot skivkanten belastas alltså
    inte med ett snitt som inte finns.
    """
    kerf_units = to_units(kerf)
    usable_w = stock_w - 2 * trim
    usable_l = stock_l - 2 * trim
    bin_w = to_units(usable_w) + kerf_units
    bin_l = to_units(usable_l) + kerf_units

    rects: list[tuple[int, int, int, str]] = []
    for type_index, (name, width, length, qty) in enumerate(parts):
        w_units = to_units(width) + kerf_units
        l_units = to_units(length) + kerf_units
        for _ in range(qty):
            rects.append((w_units, l_units, type_index, name))

    if not rects:
        return Solution()

    algos = PACK_FAMILIES[family]
    candidates = []
    if thorough:
        # Packningen är kvadratisk i antalet detaljer. Vid långa skärlistor
        # smalnar vi av sökningen i stället för att låta användaren vänta.
        heavy = len(rects) > 300
        bin_algos = (PackingBin.BBF, PackingBin.Global) if heavy else BIN_ALGOS
        pack_algos = algos[:2] if heavy else algos
        sort_algos = (SORT_AREA, SORT_LSIDE) if heavy else SORT_ALGOS
        for bin_algo in bin_algos:
            for pack_algo in pack_algos:
                for sort_algo in sort_algos:
                    candidates.append((bin_algo, pack_algo, sort_algo))
    else:
        candidates.append((PackingBin.BBF, algos[0], SORT_AREA))

    sheet_area = stock_w * stock_l
    best: tuple[tuple, Solution] | None = None

    for bin_algo, pack_algo, sort_algo in candidates:
        sheets, unplaced = _pack_once(
            bin_w, bin_l, rects, bin_algo, pack_algo, sort_algo,
            rotation, kerf_units, trim,
        )
        # Sortera fullast skiva först — resten blir en användbar spillbit.
        sheets.sort(key=lambda s: sheet_fill(s, sheet_area), reverse=True)
        # Rangordning: (1) alla detaljer placerade, (2) minsta antal skivor,
        # (3) mest koncentrerad fyllnad, dvs. sista skivan så tom som möjligt.
        concentration = sum(sheet_fill(s, sheet_area) ** 2 for s in sheets)
        score = (len(unplaced), len(sheets), -concentration)

        if best is None or score < best[0]:
            strategy = (
                f"{pack_algo.__name__}, sortering på {SORT_NAMES[sort_algo]}, "
                f"skivval: {BIN_NAMES[bin_algo]}"
            )
            best = (score, Solution(sheets, unplaced, strategy))

    assert best is not None
    return best[1]


def candidate_sides(
    group_parts: tuple[tuple[str, float, float, int], ...],
    kerf: float,
    trim: float,
    lo: float,
    hi: float,
    max_terms: int = 4,
) -> list[float]:
    """Kandidatmått för en skivsida, härledda ur detaljernas egna mått.

    En skiva utnyttjas bäst när dess mått är ett helt antal detaljer plus
    snitten mellan dem. Kombinationerna tas med upprepning, så både «fyra
    likadana i bredd» och «en gavel plus en hylla» kommer med — det senare är
    ofta det som ger den täta raden, och rena multiplar av ett enda mått hade
    missat det helt.
    """
    dimensions = sorted({d for _n, w, l, _q in group_parts for d in (w, l)})
    if not dimensions:
        return []

    sides: set[float] = set()
    for terms in range(1, max_terms + 1):
        for combo in itertools.combinations_with_replacement(dimensions, terms):
            side = sum(combo) + kerf * (terms - 1) + 2 * trim
            if side > hi:
                continue  # sorterade mått: längre kombinationer blir bara större
            if side >= lo:
                sides.add(round(side, 1))
    return sorted(sides)


def suggest_formats(
    group_parts: tuple[tuple[str, float, float, int], ...],
    kerf: float,
    trim: float,
    rotation: bool,
    family: str,
    thorough: bool,
    lo: float,
    hi: float,
    batch: int = 1,
    limit: int = 10,
) -> list[dict]:
    """Föreslår skivformat som ger minst spill för den här skärlistan.

    Två steg: först rangordnas alla kandidatpar med en teoretisk övre gräns för
    utnyttjandet (detaljyta delat med det minsta antal skivor ytan kan rymmas
    på), sedan packas bara toppkandidaterna på riktigt. Den teoretiska gränsen
    kostar ingenting att räkna och sållar bort de flesta formaten, så att den
    dyra packningen bara körs där den kan ge något.
    """
    part_area = sum(w * l * q for _n, w, l, q in group_parts) * batch
    if part_area <= 0:
        return []

    sides = candidate_sides(group_parts, kerf, trim, lo, hi)
    if not sides:
        return []

    ranked: list[tuple[float, float, float]] = []
    for width in sides:
        for length in sides:
            if length < width:
                continue  # (a, b) och (b, a) är samma skiva
            area = width * length
            sheets = max(1, math.ceil(part_area / area))
            ranked.append((part_area / (sheets * area), width, length))

    ranked.sort(reverse=True)

    suggestions: list[dict] = []
    for _bound, width, length in ranked:
        if len(suggestions) >= limit:
            break
        evaluation = evaluate_format(
            group_parts, width, length, kerf, trim, rotation, family, thorough, batch=batch
        )
        if evaluation is None:
            continue
        suggestions.append(
            {
                "width": width,
                "length": length,
                "sheets": evaluation["sheets"],
                "utilisation": evaluation["utilisation"],
                "part_count": evaluation["part_count"],
            }
        )

    suggestions.sort(key=lambda s: -s["utilisation"])
    return suggestions


def evaluate_format(
    group_parts: tuple[tuple[str, float, float, int], ...],
    stock_w: float,
    stock_l: float,
    kerf: float,
    trim: float,
    rotation: bool,
    family: str,
    thorough: bool,
    batch: int = 1,
) -> dict | None:
    """Packar en detaljgrupp mot ett tänkt skivformat och returnerar nyckeltal.

    Används för att jämföra format mot varandra — inklusive format du inte har
    på lager utan skulle behöva beställa. Returnerar None om formatet är
    oanvändbart (någon detalj får inte plats).
    """
    if batch > 1:
        group_parts = tuple((n, w, l, q * batch) for n, w, l, q in group_parts)
    if 2 * trim >= min(stock_w, stock_l):
        return None
    if oversized_parts(group_parts, stock_w, stock_l, kerf, trim, rotation):
        return None

    solution = solve(group_parts, stock_w, stock_l, kerf, trim, rotation, family, thorough)
    if solution.sheet_count == 0 or solution.unplaced:
        return None

    total_area = solution.sheet_count * stock_w * stock_l
    part_count = sum(len(s) for s in solution.sheets)
    return {
        "sheets": solution.sheet_count,
        "utilisation": solution.part_area / total_area if total_area else 0.0,
        "part_count": part_count,
        "sheet_area_m2": stock_w * stock_l / 1e6,
        "total_area_m2": total_area / 1e6,
    }


def oversized_parts(
    parts: tuple[tuple[str, float, float, int], ...],
    stock_w: float,
    stock_l: float,
    kerf: float,
    trim: float,
    rotation: bool,
) -> list[str]:
    """Detaljer som aldrig kan få plats på en skiva, oavsett packning."""
    usable_w = stock_w - 2 * trim + kerf
    usable_l = stock_l - 2 * trim + kerf
    too_big = []
    for name, width, length, _qty in parts:
        w, l = width + kerf, length + kerf
        fits = (w <= usable_w and l <= usable_l) or (
            rotation and l <= usable_w and w <= usable_l
        )
        if not fits:
            too_big.append(f"{name} ({sv(width, 0)} × {sv(length, 0)} mm)")
    return too_big


# ---------------------------------------------------------------------------
# Visualisering
# ---------------------------------------------------------------------------


# Ritningens färger — samma tokens som gränssnittet, så att skärm och utskrift
# hör ihop.
DRAW_INK = "#14181C"      # grafit
DRAW_PENCIL = "#6B7480"   # blyerts, måttsättning
DRAW_SHEET = "#EFF1EE"    # ritblad, skivans yta
DRAW_ACCENT = "#123B52"   # bläck, accent
DRAW_RULE = "#C9CEC9"     # hjälplinjer


def draw_sheet(
    sheet: list[Placement],
    stock_w: float,
    stock_l: float,
    trim: float,
    index: int,
    total: int,
    palette: dict[int, str],
    offcut_min: float = 0.0,
    material: str = "",
    thickness: float | None = None,
    kerf: float = 0.0,
    cut_list: tuple = (),
    rotation: bool = True,
    shapes: tuple[str, ...] = (),
) -> plt.Figure:
    """Ritar skärplanen för en skiva enligt ritningskonvention.

    Planen är produktens verkliga leverans — den skrivs ut och tas med till
    sågen. Därför följer den samma uppbyggnad som en teknisk ritning:
    måttsatta ytterkanter med pilterminerade måttlinjer, och ett ritningshuvud
    längst ned med de uppgifter som behövs för att veta att man kapar rätt sak
    i rätt material. Detaljerna ritas med sina faktiska mått; mellanrummen är
    snitten.
    """
    # Långsidan liggande — läsbarare på skärm och i A4-liggande utskrift.
    transpose = stock_l > stock_w
    canvas_w, canvas_h = (stock_l, stock_w) if transpose else (stock_w, stock_l)

    scale = 10.2 / max(canvas_w, canvas_h)  # tum per mm
    dim_band = canvas_h * 0.075   # utrymme för måttlinje under skivan
    title_band = canvas_h * 0.135  # ritningshuvud
    left_pad = canvas_w * 0.075   # utrymme för måttlinje till vänster

    fig_h = (canvas_h + dim_band + title_band) * scale + 0.55
    fig, ax = plt.subplots(figsize=(canvas_w * scale + 0.4, fig_h))
    fig.patch.set_facecolor("#FFFFFF")

    ax.set_xlim(-left_pad, canvas_w * 1.015)
    ax.set_ylim(-(dim_band + title_band), canvas_h * 1.03)
    ax.set_aspect("equal")
    ax.axis("off")

    # --- Skivan -------------------------------------------------------------
    ax.add_patch(
        Rectangle((0, 0), canvas_w, canvas_h, facecolor=DRAW_SHEET,
                  edgecolor=DRAW_INK, linewidth=1.4, zorder=1)
    )

    if trim > 0:
        tw, th = canvas_w - 2 * trim, canvas_h - 2 * trim
        if tw > 0 and th > 0:
            ax.add_patch(
                Rectangle((trim, trim), tw, th, facecolor="none",
                          edgecolor=DRAW_PENCIL, linewidth=0.7,
                          linestyle=(0, (4, 3)), zorder=2)
            )

    # --- Detaljerna ---------------------------------------------------------
    seen_types: dict[int, str] = {}

    for order, p in enumerate(sheet, start=1):
        x, y = (p.y, p.x) if transpose else (p.x, p.y)
        w, h = (p.length, p.width) if transpose else (p.width, p.length)
        seen_types.setdefault(p.type_index, p.name)

        shape = shapes[p.type_index] if p.type_index < len(shapes) else SHAPE_RECTANGLE

        if shape == SHAPE_RECTANGLE:
            ax.add_patch(
                Rectangle((x, y), w, h, facecolor=palette[p.type_index],
                          edgecolor=DRAW_INK, linewidth=0.9, zorder=3)
            )
        else:
            # Ämnet ritas blekt, detaljen i sin färg — operatören måste se att
            # rektangeln är reserverad yta och inte det som ska bli detalj.
            ax.add_patch(
                Rectangle((x, y), w, h, facecolor="#F2F3F1",
                          edgecolor=DRAW_INK, linewidth=0.9, zorder=3)
            )
            if shape == SHAPE_CIRCLE:
                ax.add_patch(
                    Circle((x + w / 2, y + h / 2), min(w, h) / 2,
                           facecolor=palette[p.type_index], edgecolor=DRAW_INK,
                           linewidth=0.9, zorder=4)
                )
            else:
                inset_x, inset_y = w * 0.11, h * 0.11
                ax.add_patch(
                    Rectangle((x + inset_x, y + inset_y), w - 2 * inset_x, h - 2 * inset_y,
                              facecolor=palette[p.type_index], edgecolor=DRAW_INK,
                              linewidth=0.8, linestyle=(0, (4, 2)), zorder=4)
                )

        # Varje detalj måste gå att identifiera. Vi provar nummer + namn + mått,
        # sedan nummer + namn, och till sist enbart numret — som alltid ritas,
        # vid behov med bakgrundsplatta. Numret är kolumnen "Nr" i detaljlistan.
        pts_w, pts_h = w * scale * 72, h * scale * 72

        def fits(text: str, floor: float) -> float | None:
            lines = text.split("\n")
            longest = max(len(line) for line in lines)
            size = min(pts_h / (1.7 * len(lines)), pts_w / (0.58 * longest), 10.5)
            return size if size >= floor else None

        full = f"{order}. {p.name}\n{sv(w, 0)} × {sv(h, 0)}"
        short = f"{order}. {p.name}"

        size = fits(full, 5.0)
        if size is not None:
            ax.text(x + w / 2, y + h / 2, full, ha="center", va="center",
                    fontsize=size, color=DRAW_INK, zorder=5, linespacing=1.4)
            continue

        size = fits(short, 4.5)
        if size is not None:
            ax.text(x + w / 2, y + h / 2, short, ha="center", va="center",
                    fontsize=size, color=DRAW_INK, zorder=5)
            continue

        cramped = min(pts_w, pts_h) < 8
        ax.text(
            x + w / 2, y + h / 2, str(order), ha="center", va="center",
            fontsize=5.5, color=DRAW_INK, zorder=6,
            bbox=dict(boxstyle="round,pad=0.15", facecolor="#FFFFFF",
                      edgecolor="none", alpha=0.85) if cramped else None,
        )

    # --- Restbiten ----------------------------------------------------------
    offcut = largest_free_rect(sheet, stock_w, stock_l, trim) if offcut_min > 0 else None
    if offcut and min(offcut[2], offcut[3]) >= offcut_min:
        ox, oy, ow, oh = offcut
        rx, ry = (oy, ox) if transpose else (ox, oy)
        rw, rh = (oh, ow) if transpose else (ow, oh)
        ax.add_patch(
            Rectangle((rx, ry), rw, rh, facecolor="none", edgecolor=DRAW_ACCENT,
                      linewidth=1.2, linestyle=(0, (5, 3)), zorder=6)
        )
        if min(rw, rh) * scale * 72 >= 26:
            # Vad biten duger till avgör om den ska sparas — måttet ensamt
            # säger bara att den är stor.
            fits = offcut_yield(ow, oh, cut_list, kerf, rotation) if cut_list else []
            label = f"RESTBIT\n{sv(rw, 0)} × {sv(rh, 0)}"
            if fits:
                label += f"\nrymmer {fits[0][1]} st {fits[0][0]}"
            elif cut_list:
                label += "\ningen detalj ryms"
            ax.text(rx + rw / 2, ry + rh / 2, label,
                    ha="center", va="center", fontsize=7.5, color=DRAW_ACCENT,
                    zorder=7, linespacing=1.4, fontweight="medium")

    # --- Måttsättning enligt ritningskonvention -----------------------------
    def dimension(p1, p2, text, offset_axis: str) -> None:
        """Måttlinje med pilterminering och måtthjälplinjer."""
        (x1, y1), (x2, y2) = p1, p2
        ax.annotate(
            "", xy=(x1, y1), xytext=(x2, y2),
            arrowprops=dict(arrowstyle="<|-|>", color=DRAW_PENCIL, linewidth=0.7,
                            shrinkA=0, shrinkB=0, mutation_scale=7),
            zorder=8,
        )
        if offset_axis == "x":
            ax.plot([x1, x1], [0, y1 * 0.82], color=DRAW_RULE, lw=0.6, zorder=7)
            ax.plot([x2, x2], [0, y2 * 0.82], color=DRAW_RULE, lw=0.6, zorder=7)
            ax.text((x1 + x2) / 2, y1, text, ha="center", va="center",
                    fontsize=7.5, color=DRAW_PENCIL, zorder=9,
                    bbox=dict(facecolor="#FFFFFF", edgecolor="none", pad=1.6))
        else:
            ax.plot([0, x1 * 0.82], [y1, y1], color=DRAW_RULE, lw=0.6, zorder=7)
            ax.plot([0, x2 * 0.82], [y2, y2], color=DRAW_RULE, lw=0.6, zorder=7)
            ax.text(x1, (y1 + y2) / 2, text, ha="center", va="center", rotation=90,
                    fontsize=7.5, color=DRAW_PENCIL, zorder=9,
                    bbox=dict(facecolor="#FFFFFF", edgecolor="none", pad=1.6))

    y_dim = -dim_band * 0.52
    dimension((0, y_dim), (canvas_w, y_dim), f"{sv(canvas_w, 0)}", "x")
    x_dim = -left_pad * 0.52
    dimension((x_dim, 0), (x_dim, canvas_h), f"{sv(canvas_h, 0)}", "y")

    # --- Ritningshuvud ------------------------------------------------------
    top = -dim_band
    bottom = -(dim_band + title_band)
    ax.add_patch(
        Rectangle((0, bottom), canvas_w, title_band, facecolor="#FFFFFF",
                  edgecolor=DRAW_INK, linewidth=1.0, zorder=8)
    )

    fill = sheet_fill(sheet, stock_w * stock_l)
    material_line = material or "—"
    if thickness is not None:
        material_line = f"{material_line}  {sv(thickness, 1)} mm"

    cells = [
        ("MATERIAL", material_line),
        ("SKIVFORMAT", f"{sv(stock_w, 0)} × {sv(stock_l, 0)} mm"),
        ("SNITTBREDD", f"{sv(kerf, 1)} mm"),
        ("DETALJER", f"{len(sheet)} st"),
        ("UTNYTTJANDE", f"{sv(fill * 100, 1)} %"),
        ("SPILL", f"{sv((1 - fill) * 100, 1)} %"),
        ("SKIVA", f"{index} av {total}"),
    ]

    cell_w = canvas_w / len(cells)
    inner = cell_w * 0.86  # marginal innanför cellens skiljelinje

    def fit_text(text: str, ideal: float, floor: float) -> tuple[str, float]:
        """Krymper texten så den ryms i cellen, och kortar av först när
        teckenstorleken nått sitt golv. Ett materialnamn får aldrig rinna in i
        grannfältet — då blir ritningshuvudet oläsbart just där det ska vara
        mest pålitligt."""
        if not text:
            return text, ideal
        needed = 0.58 * ideal / 72 * len(text) / scale
        if needed <= inner:
            return text, ideal
        shrunk = inner * scale * 72 / (0.58 * len(text))
        if shrunk >= floor:
            return text, shrunk
        max_chars = max(4, int(inner * scale * 72 / (0.58 * floor)))
        return text[: max_chars - 1] + "…", floor

    for i, (label, value) in enumerate(cells):
        cx = i * cell_w
        if i:
            ax.plot([cx, cx], [bottom, top], color=DRAW_INK, lw=0.6, zorder=9)
        # Spärrad versaltext är ritningsannotationens konvention. matplotlib
        # saknar letter-spacing, så mellanrummen sätts i strängen.
        label_text, label_size = fit_text(" ".join(label), 5.2, 4.0)
        ax.text(cx + cell_w * 0.07, top - title_band * 0.30, label_text,
                ha="left", va="center", fontsize=label_size, color=DRAW_PENCIL, zorder=9)
        value_text, value_size = fit_text(value, 7.8, 5.4)
        ax.text(cx + cell_w * 0.07, top - title_band * 0.68, value_text,
                ha="left", va="center", fontsize=value_size, color=DRAW_INK, zorder=9)

    # Färglegend: namnet finns alltid på ritningen, även när rutan är för liten.
    if seen_types:
        handles = [
            Rectangle((0, 0), 1, 1, facecolor=palette[t], edgecolor=DRAW_INK, linewidth=0.5)
            for t in sorted(seen_types)
        ]
        ax.legend(
            handles, [seen_types[t] for t in sorted(seen_types)],
            loc="upper center", bbox_to_anchor=(0.5, -0.015),
            ncol=min(len(seen_types), 5), frameon=False, fontsize=7.5,
            handlelength=1.0, handleheight=1.0, columnspacing=1.5,
        )

    fig.tight_layout()
    return fig


PART_COLOURS = (
    "#BFD6D9", "#D8DFCD", "#EDDFC2", "#CFD6E4", "#E5D2D2",
    "#CDDCC7", "#EDE8D8", "#CBD8E2", "#DFD3DC", "#D9DDC6",
)


def build_palette(parts_count: int) -> dict[int, str]:
    """Ljusa, dämpade fält som tål grafitfärgad text ovanpå och går att skilja
    åt även när skärplanen skrivs ut i svartvitt."""
    return {i: PART_COLOURS[i % len(PART_COLOURS)] for i in range(parts_count)}


# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------


def placements_dataframe(solution: Solution, thickness: float | None = None, material: str | None = None) -> pd.DataFrame:
    rows = []
    for sheet_no, sheet in enumerate(solution.sheets, start=1):
        for pos, p in enumerate(sheet, start=1):
            row = {}
            if thickness is not None:
                row["Tjocklek (mm)"] = thickness
                row["Material"] = material
            row.update(
                {
                    "Skiva": sheet_no,
                    "Nr": pos,
                    "Detalj": p.name,
                    "Bredd (mm)": round(p.width, 1),
                    "Längd (mm)": round(p.length, 1),
                    "X (mm)": round(p.x, 1),
                    "Y (mm)": round(p.y, 1),
                    "Roterad": "Ja" if p.rotated else "Nej",
                }
            )
            rows.append(row)
    return pd.DataFrame(rows)


def cutting_plan_pdf(figures: list[plt.Figure]) -> bytes:
    buffer = io.BytesIO()
    with PdfPages(buffer) as pdf:
        for fig in figures:
            pdf.savefig(fig, bbox_inches="tight")
    return buffer.getvalue()


def figure_png(fig: plt.Figure) -> bytes:
    buffer = io.BytesIO()
    fig.savefig(buffer, format="png", dpi=160, bbox_inches="tight")
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Gränssnitt
# ---------------------------------------------------------------------------

st.set_page_config(page_title="Skäroptimering 2D", page_icon="▦", layout="wide")

# Utseendet får inte hänga på att .streamlit/config.toml ligger rätt. Allt som
# CSS kan nå sätts därför härifrån — bakgrund OCH textfärg tillsammans, aldrig
# den ena ärvd. Det var precis den frikopplingen som gav vit text på vit platta
# och sedan svart text på svart botten.
st.markdown(
    """
    <style>
      @import url('https://fonts.googleapis.com/css2?family=Archivo:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap');

      :root {
        --botten: #0E1117;   /* sidbakgrund */
        --yta:    #161B22;   /* paneler och kort */
        --text:   #FFFFFF;
        --dampad: #AEB9C4;   /* etiketter, sekundär text */
        --accent: #5AA9CB;   /* ljusad bläckblå */
        --linje:  #2A313A;
      }

      /* --- Grundytor ----------------------------------------------------- */
      .stApp,
      [data-testid="stAppViewContainer"],
      [data-testid="stHeader"],
      [data-testid="stBottomBlockContainer"] {
        background: var(--botten) !important;
      }
      [data-testid="stSidebar"] {
        background: var(--yta) !important;
        border-right: 1px solid var(--linje);
      }

      /* --- All text vit, aldrig ärvd ------------------------------------- */
      .stApp, .stApp p, .stApp span, .stApp li, .stApp label, .stApp h1,
      .stApp h2, .stApp h3, .stApp h4, .stApp div,
      [data-testid="stMarkdownContainer"],
      [data-testid="stWidgetLabel"] p,
      [data-testid="stFileUploaderDropzoneInstructions"] * {
        color: var(--text) !important;
      }
      html, body, [class*="css"], .stApp { font-family: 'Archivo', system-ui, sans-serif; }
      .block-container { padding-top: 2rem; max-width: 1340px; }

      /* --- Rubrik -------------------------------------------------------- */
      .verktyg-namn {
        font-size: 1.5rem !important; font-weight: 600; letter-spacing: -0.015em;
        color: var(--text) !important; margin: 0;
        /* Radhöjd och överkant sätts explicit. Ärvd radhöjd blir för snäv för
           prickarna på Å, Ä och Ö, som sitter högre än versalhöjden — toppen
           kapas då bort. Felet syns inte alls på engelsk text. */
        line-height: 1.85 !important; padding-top: 0.12rem; overflow: visible;
      }
      .verktyg-jobb {
        font-size: 0.9rem !important; color: var(--dampad) !important; margin: 0.3rem 0 0 0;
        line-height: 1.5 !important;
      }
      .verktyg-regel { height: 2px; background: var(--accent); width: 42px; margin: 0.85rem 0 0 0; }

      /* --- Sektionshuvud. Numret är inte dekor — stegen görs i ordning. --- */
      .sekt { display: flex; align-items: baseline; gap: 0.7rem; margin: 2.3rem 0 0.15rem 0;
              border-top: 1px solid var(--linje); padding-top: 0.85rem; }
      .sekt-nr {
        font-family: 'IBM Plex Mono', monospace; font-size: 0.74rem;
        color: var(--accent) !important; letter-spacing: 0.08em;
        line-height: 1.5 !important;
      }
      .sekt-titel {
        font-size: 1.08rem !important; font-weight: 600;
        color: var(--text) !important; letter-spacing: -0.005em;
        line-height: 1.4 !important;
      }
      .sekt-text {
        font-size: 0.88rem !important; color: var(--dampad) !important;
        margin: 0.15rem 0 0.9rem 0; max-width: 64ch; line-height: 1.5;
      }

      /* --- Ritningshuvud: samma uppbyggnad som stämpeln på skärplanen ---- */
      .huvud { border: 1px solid var(--linje); background: var(--yta);
               margin: 0.4rem 0 1.1rem 0; }
      .huvud-rad { display: grid; grid-template-columns: repeat(auto-fit, minmax(132px, 1fr)); }
      .huvud-cell { padding: 0.6rem 0.85rem; border-right: 1px solid var(--linje); }
      .huvud-cell:last-child { border-right: none; }
      .huvud-etikett {
        font-size: 0.58rem !important; letter-spacing: 0.16em; text-transform: uppercase;
        color: var(--dampad) !important; display: block; margin-bottom: 0.22rem;
        line-height: 1.5 !important;
      }
      .huvud-varde {
        font-family: 'IBM Plex Mono', monospace; font-size: 0.88rem !important;
        color: var(--text) !important; font-variant-numeric: tabular-nums;
        white-space: nowrap; line-height: 1.45 !important;
      }

      /* --- Stegremsa: arbetsgången, synlig innan man rullat ------------- */
      .steg { display: grid; grid-template-columns: repeat(auto-fit, minmax(215px, 1fr));
              border: 1px solid var(--linje); margin: 1.2rem 0 0.5rem 0; }
      .steg-cell { padding: 0.85rem 1rem; border-right: 1px solid var(--linje); }
      .steg-cell:last-child { border-right: none; }
      .steg-cell.ut { border-top: 2px solid var(--accent); background: rgba(90, 169, 203, 0.06); }
      .steg-nr { font-family: 'IBM Plex Mono', monospace; font-size: 0.7rem;
                 color: var(--accent) !important; letter-spacing: 0.08em;
                 line-height: 1.5 !important; }
      .steg-titel { font-weight: 600; font-size: 0.92rem !important;
                    color: var(--text) !important; margin-left: 0.55rem;
                    line-height: 1.45 !important; }
      .steg-text { font-size: 0.82rem !important; color: var(--dampad) !important;
                   margin: 0.32rem 0 0 0; line-height: 1.45; }

      /* --- KPI: siffrorna är instrumentet, därför monospace -------------- */
      div[data-testid="stMetric"] {
        background: var(--yta) !important;
        border: 1px solid var(--linje);
        border-top: 2px solid var(--accent);
        border-radius: 0; padding: 0.8rem 1rem;
      }
      div[data-testid="stMetricLabel"], div[data-testid="stMetricLabel"] p {
        color: var(--dampad) !important; font-size: 0.62rem !important;
        font-weight: 500 !important; letter-spacing: 0.16em; text-transform: uppercase;
        line-height: 1.6 !important;
      }
      div[data-testid="stMetricValue"] {
        color: var(--text) !important;
        font-family: 'IBM Plex Mono', monospace !important;
        font-size: 1.5rem !important; font-weight: 500 !important;
        font-variant-numeric: tabular-nums; line-height: 1.4 !important;
      }

      /* --- Kontroller ---------------------------------------------------- */
      .stButton > button {
        border-radius: 2px; font-weight: 500;
        background: var(--yta) !important; color: var(--text) !important;
        border: 1px solid var(--linje) !important;
      }
      .stButton > button[kind="primary"],
      [data-testid="stBaseButton-primary"] {
        background: var(--accent) !important; color: var(--botten) !important;
        border: 1px solid var(--accent) !important; font-weight: 600;
      }
      [data-testid="stFileUploader"] section,
      [data-testid="stFileUploaderDropzone"] {
        background: var(--yta) !important; border: 1px dashed var(--linje) !important;
        border-radius: 2px;
      }
      [data-testid="stAlert"],
      [data-testid="stAlert"] > div,
      [data-testid="stNotification"],
      [data-testid="stAlertContainer"] {
        background: var(--yta) !important; border-radius: 2px;
        border-left: 3px solid var(--accent);
        color: var(--text) !important;
      }
      div[data-testid="stDataFrame"] { font-variant-numeric: tabular-nums; }
      hr { border-color: var(--linje); }

      /* Skärplanen är ljus även här — den skrivs ut på papper. Ramen skiljer
         den från bakgrunden så att den läses som ett dokument, inte som ett hål. */
      [data-testid="stImage"] img, [data-testid="stPyplotChart"] {
        border: 1px solid var(--linje); border-radius: 2px; background: #FFFFFF;
      }

      /* --- Golvkrav ------------------------------------------------------ */
      *:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
      @media (prefers-reduced-motion: reduce) {
        * { animation-duration: 0.01ms !important; transition-duration: 0.01ms !important; }
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# Tabellerna ritas på canvas av Streamlits datagrid och kan inte nås med CSS —
# de följer bara temat i config.toml. Saknas filen blir tabellerna ljusa medan
# resten är mörkt, så det säger vi till om i stället för att låta det se trasigt ut.
def theme_is_light() -> bool | None:
    """Är Streamlits eget tema ljust? None när det inte går att avgöra.

    Tabellerna ritas på canvas av Streamlits datagrid och kan inte nås med CSS —
    de följer bara temat i config.toml. Blir de ljusa mot ett mörkt gränssnitt
    ser det trasigt ut, så det är värt att påpeka. Men en varning som ropar varg
    är sämre än ingen varning alls: kan vi inte avgöra saken säkert, tiger vi.
    """
    # Nyare Streamlit rapporterar webbläsarens faktiskt aktiva tema.
    try:
        actual = st.context.theme.type
        if actual:
            return str(actual).lower() != "dark"
    except Exception:
        pass

    # Äldre versioner: läs konfigurationen i stället. Flera nycklar, eftersom
    # vilken som är satt varierar mellan versioner.
    for option, dark_values in (
        ("theme.base", {"dark"}),
        ("theme.backgroundColor", {"#0e1117", "#161b22"}),
    ):
        try:
            value = st.get_option(option)
        except Exception:
            continue
        if value:
            return str(value).lower() not in dark_values

    return None  # inget svar gick att lita på


if theme_is_light() is True:
    st.info(
        "Tabellerna ritas i Streamlits ljusa tema medan gränssnittet är mörkt. "
        "Lägg mappen **.streamlit** med **config.toml** i katalogen du startar "
        "appen från och starta om, så följer de varandra."
    )


def title_block(cells: list[tuple[str, str]]) -> None:
    """Ritningshuvud i gränssnittet — samma fält och ordning som stämpeln på
    den utskrivna skärplanen, så att skärm och papper går att läsa likadant."""
    body = "".join(
        f'<div class="huvud-cell"><span class="huvud-etikett">{label}</span>'
        f'<span class="huvud-varde">{value}</span></div>'
        for label, value in cells
    )
    st.markdown(f'<div class="huvud"><div class="huvud-rad">{body}</div></div>',
                unsafe_allow_html=True)


def section(number: str | None, title: str, description: str = "") -> None:
    """Sektionshuvud. Numret sätts bara på de tre stegen som måste göras i tur
    och ordning — råmaterial, skärlista, resultat."""
    eyebrow = f'<span class="sekt-nr">{number}</span>' if number else ""
    st.markdown(
        f'<div class="sekt">{eyebrow}<span class="sekt-titel">{title}</span></div>'
        + (f'<p class="sekt-text">{description}</p>' if description else ""),
        unsafe_allow_html=True,
    )


STEPS = (
    ("01", "Råmaterial in", "Vad ni kan köpa: material, tjocklek, skivmått och pris. "
                            "Fyll i eller ladda upp leverantörens lista.", False),
    ("02", "Detaljer in", "Vad ni ska tillverka: mått, material och antal. "
                          "Fyll i eller ladda upp ordern.", False),
    ("03", "Skärplan ut", "Antal skivor, spill, materialkostnad och en måttsatt "
                          "ritning att ta med till sågen.", True),
)

st.markdown(
    '<p class="verktyg-namn">Skäroptimering 2D</p>'
    '<p class="verktyg-jobb">Ladda upp era mått — få tillbaka minsta möjliga '
    'materialåtgång och en färdig skärplan. För plåt, plywood och skivmaterial.</p>'
    '<div class="verktyg-regel"></div>'
    + '<div class="steg">'
    + "".join(
        f'<div class="steg-cell{" ut" if is_output else ""}">'
        f'<span class="steg-nr">{number}</span>'
        f'<span class="steg-titel">{title}</span>'
        f'<p class="steg-text">{text}</p></div>'
        for number, title, text, is_output in STEPS
    )
    + '</div>',
    unsafe_allow_html=True,
)

# --- Sidopanel: maskininställningar ------------------------------------------

with st.sidebar:
    st.header("Maskin")
    kerf = st.number_input(
        "Snittbredd, kerf (mm)", min_value=0.0, max_value=50.0, value=3.0, step=0.1,
        help="Materialet som klingan äter upp per snitt. Läggs på detaljernas mått före packning.",
    )
    trim = st.number_input(
        "Kantbeskärning per sida (mm)", min_value=0.0, max_value=200.0, value=0.0, step=5.0,
        help="Kapas bort runt hela skivan innan detaljerna placeras, t.ex. skadad fabrikskant.",
    )
    offcut_min = st.number_input(
        "Minsta användbara restbit (mm)", min_value=0.0, max_value=2000.0, value=200.0, step=50.0,
        help="Restbitar med båda sidor över detta mått räknas som återanvändbart "
             "material och märks ut i skärplanen. Mindre bitar är skrot.",
    )
    rotation = st.checkbox(
        "Tillåt rotation av detaljer", value=True,
        help="Stäng av när materialet har fiberriktning eller borstad yta som måste följas.",
    )

    st.header("Optimering")
    family = st.radio("Snittmönster", list(PACK_FAMILIES), index=0)
    thorough = st.checkbox(
        "Sök bästa lösning", value=True,
        help="Testar flera algoritmer och sorteringar och behåller den bästa. Tar någon sekund extra.",
    )

    st.divider()
    st.markdown(
        "**Saknar du något?**  \n"
        + contact_link("Skriv en rad till mig", "Skäroptimering – saknad funktion",
                       "Vad försökte du göra, och vad saknades?")
        + "  \n"
        + contact_link("Något blev fel", "Skäroptimering – fel",
                       "Vad gjorde du när det blev fel?")
    )

# --- Gemensam hantering av uppladdade tabeller --------------------------------

st.session_state.setdefault("stock_df", DEFAULT_STOCK.copy())
st.session_state.setdefault("parts_df", DEFAULT_PARTS.copy())
st.session_state.setdefault("stock_nonce", 0)
st.session_state.setdefault("parts_nonce", 0)


def handle_upload(upload, spec: dict, state_key: str, sig_key: str, nonce_key: str,
                  optional: frozenset = frozenset()) -> None:
    """Läser in en uppladdad fil till motsvarande tabell, en gång per fil."""
    if upload is None:
        return
    signature = (upload.name, getattr(upload, "size", None))
    if st.session_state.get(sig_key) == signature:
        return
    try:
        table, notes = prepare_table(read_uploaded_table(upload), spec, optional)
    except ValueError as exc:
        st.error(str(exc))
        return
    except Exception as exc:  # trasig fil, fel format, skadad Excel
        st.error(f"Filen kunde inte läsas: {exc}")
        return

    log_event("uppladdning", tabell=state_key, rader=len(table),
              filtyp=str(upload.name).rsplit(".", 1)[-1].lower())
    st.session_state[state_key] = table
    st.session_state[sig_key] = signature
    st.session_state[nonce_key] += 1
    st.success(f"Läste in {len(table)} rader från {upload.name}.")
    for note in notes:
        st.warning(note)


# --- Råmaterial ---------------------------------------------------------------

section("01", "Råmaterial in",
        "Vad du kan köpa in från leverantören. En rad per material, tjocklek "
        "och format — eller ladda upp sortimentslistan.")

su1, su2 = st.columns([3, 1])
stock_upload = su1.file_uploader(
    "Ladda upp sortimentslista (CSV eller Excel)",
    type=["csv", "xlsx", "xlsm", "xls"],
    key="stock_upload",
    help="Rubriker tolkas automatiskt: material, tjocklek, bredd, längd, pris.",
)
su2.download_button(
    "Ladda ned mall (Excel)",
    data=template_bytes(DEFAULT_STOCK, "Råmaterial"),
    file_name="mall_ramaterial.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)
handle_upload(stock_upload, STOCK_COLUMNS, "stock_df", "stock_sig", "stock_nonce")

stock_edited = st.data_editor(
    st.session_state.stock_df,
    num_rows="dynamic",
    use_container_width=True,
    hide_index=True,
    key=f"stock_editor_{st.session_state.stock_nonce}",
    column_config={
        "Material": st.column_config.TextColumn("Material", width="medium"),
        "Tjocklek (mm)": st.column_config.NumberColumn("Tjocklek (mm)", min_value=0.1, step=0.5, format="%.1f"),
        "Bredd (mm)": st.column_config.NumberColumn("Bredd (mm)", min_value=1.0, step=10.0, format="%.0f"),
        "Längd (mm)": st.column_config.NumberColumn("Längd (mm)", min_value=1.0, step=10.0, format="%.0f"),
        "Pris/skiva (kr)": st.column_config.NumberColumn("Pris/skiva (kr)", min_value=0.0, step=10.0, format="%.0f"),
    },
)

stock = stock_edited.dropna(
    subset=["Tjocklek (mm)", "Bredd (mm)", "Längd (mm)", "Pris/skiva (kr)"]
).copy()
stock = stock[
    (stock["Tjocklek (mm)"] > 0) & (stock["Bredd (mm)"] > 0) & (stock["Längd (mm)"] > 0)
]
stock["Material"] = [
    str(m).strip() if str(m).strip() and str(m) != "nan" else "Material"
    for m in stock["Material"]
]

# --- Skärlista --------------------------------------------------------------

section("02", "Detaljer in",
        "Detaljerna du ska tillverka. Fyll i för hand eller ladda upp en order "
        "från affärssystemet.")

pu1, pu2 = st.columns([3, 1])
parts_upload = pu1.file_uploader(
    "Ladda upp skärlista / order (CSV eller Excel)",
    type=["csv", "xlsx", "xlsm", "xls"],
    key="parts_upload",
    help="Rubriker tolkas automatiskt: detalj, bredd, längd, material, tjocklek, antal.",
)
pu2.download_button(
    "Ladda ned mall (Excel)",
    data=template_bytes(DEFAULT_PARTS, "Skärlista"),
    file_name="mall_skarlista.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)
handle_upload(parts_upload, PARTS_COLUMNS, "parts_df", "parts_sig", "parts_nonce", OPTIONAL_PARTS_COLUMNS)

seen_materials: dict[str, str] = {}
# Rullgardinsmenyn måste rymma både sortimentets material och de som redan
# står i skärlistan — annars kraschar editorn på ett uppladdat värde som inte
# finns i sortimentet, i stället för att låta valideringen förklara felet.
existing = st.session_state.parts_df["Material"] if "Material" in st.session_state.parts_df else []
for m in list(stock["Material"]) + list(existing):
    key = normalise(m)
    if key and key != "nan" and key not in seen_materials:
        seen_materials[key] = str(m).strip()
stock_materials = sorted(seen_materials.values())
material_column = (
    st.column_config.SelectboxColumn("Material", options=stock_materials, width="medium")
    if stock_materials
    else st.column_config.TextColumn("Material", width="medium")
)

edited = st.data_editor(
    st.session_state.parts_df,
    num_rows="dynamic",
    use_container_width=True,
    hide_index=True,
    key=f"parts_editor_{st.session_state.parts_nonce}",
    column_config={
        "Detalj": st.column_config.TextColumn("Detalj", width="medium"),
        "Bredd (mm)": st.column_config.NumberColumn("Bredd (mm)", min_value=1.0, step=1.0, format="%.1f"),
        "Längd (mm)": st.column_config.NumberColumn("Längd (mm)", min_value=1.0, step=1.0, format="%.1f"),
        "Material": material_column,
        "Tjocklek (mm)": st.column_config.NumberColumn("Tjocklek (mm)", min_value=0.1, step=0.5, format="%.1f"),
        "Antal": st.column_config.NumberColumn("Antal", min_value=1, step=1, format="%d"),
        "Form": st.column_config.SelectboxColumn(
            "Form", options=list(SHAPES), width="small",
            help="Icke-rektangulära detaljer packas mot sin omslutande rektangel, "
                 "men redovisas med sin verkliga yta.",
        ),
        "Yta (m2)": st.column_config.NumberColumn(
            "Yta (m²)", min_value=0.0, step=0.01, format="%.3f",
            help="Anges bara för fri form: detaljens verkliga yta enligt CAD. "
                 "Lämnas tom antas hela ämnet bli detalj.",
        ),
    },
)

clean = edited.dropna(subset=["Bredd (mm)", "Längd (mm)", "Tjocklek (mm)", "Antal"]).copy()
clean = clean[(clean["Bredd (mm)"] > 0) & (clean["Längd (mm)"] > 0) & (clean["Antal"] > 0)]
clean["Detalj"] = [
    str(name).strip() if str(name).strip() and str(name) != "nan" else f"Detalj {i + 1}"
    for i, name in enumerate(clean["Detalj"])
]
clean["Material"] = [str(m).strip() if str(m).strip() and str(m) != "nan" else "" for m in clean["Material"]]

def _shape_of(row) -> str:
    value = str(row.get("Form", "") or "").strip()
    return value if value in SHAPES else SHAPE_RECTANGLE


def _stated_area(row) -> float | None:
    value = row.get("Yta (m2)")
    return float(value) if pd.notna(value) and float(value) > 0 else None


parts = tuple(
    (str(r["Detalj"]), float(r["Bredd (mm)"]), float(r["Längd (mm)"]), str(r["Material"]),
     float(r["Tjocklek (mm)"]), int(r["Antal"]), _shape_of(r), _stated_area(r))
    for _, r in clean.iterrows()
)
total_parts = sum(p[5] for p in parts)

run = st.button("Optimera", type="primary", use_container_width=False)

# --- Validering och körning -------------------------------------------------

if run:
    problems = []
    if stock.empty:
        problems.append("Råmaterialtabellen är tom. Lägg till minst en skivtyp med material, tjocklek, mått och pris.")
    if not parts:
        problems.append("Skärlistan är tom. Lägg till minst en detalj med bredd, längd, material, tjocklek och antal.")
    if total_parts > MAX_PARTS:
        problems.append(
            f"Skärlistan innehåller {sv(total_parts, 0)} detaljer. "
            f"Sänk antalet till högst {sv(MAX_PARTS, 0)} för att hålla körtiden nere."
        )
    if not problems:
        blank = [p[0] for p in parts if not p[3]]
        if blank:
            problems.append(
                "Följande detaljer saknar material: " + ", ".join(sorted(set(blank)))
                + ". Ange vilket material i råmaterialtabellen varje detalj ska tillverkas av."
            )

    groups: dict[tuple[str, float], tuple] = {}
    matches: dict[tuple[str, float], pd.Series] = {}
    if not problems:
        groups = group_by_material_thickness(parts)
        missing = []
        for key, (label, group_parts, _shapes, _areas) in groups.items():
            _material_norm, thickness = key
            match = match_stock(label, thickness, stock)
            if match is None:
                missing.append(f"{label} {sv(thickness, 1)} mm")
            else:
                matches[key] = match

        if missing:
            available = ", ".join(
                f"{m} {sv(t, 1)} mm" for m, t in sorted(set(zip(stock["Material"], stock["Tjocklek (mm)"])))
            )
            problems.append(
                "Hittar ingen matchande skivtyp i råmaterialtabellen för: " + ", ".join(missing)
                + f" (tillgängligt: {available}). Lägg till en rad med rätt material och tjocklek, "
                + "eller rätta stavningen/tjockleken i skärlistan."
            )

        for key, match in matches.items():
            label, thickness = groups[key][0], key[1]
            group_parts = groups[key][1]
            stock_w, stock_l = match["Bredd (mm)"], match["Längd (mm)"]
            if 2 * trim >= min(stock_w, stock_l):
                problems.append(
                    f"Kantbeskärningen äter upp hela skivan för {label} {sv(thickness, 1)} mm "
                    f"({sv(stock_w, 0)} × {sv(stock_l, 0)} mm)."
                )
                continue
            too_big = oversized_parts(group_parts, stock_w, stock_l, kerf, trim, rotation)
            if too_big:
                problems.append(
                    f"Följande detaljer i {label} {sv(thickness,1)} mm är större än den användbara skivytan "
                    f"({sv(stock_w, 0)} × {sv(stock_l, 0)} mm): " + ", ".join(too_big)
                )

    if problems:
        for problem in problems:
            st.error(problem)
        st.session_state.pop("results", None)
    else:
        results = {}
        with st.spinner("Beräknar skärplan …"):
            for key, match in matches.items():
                label, group_parts, shapes, true_areas = groups[key]
                thickness = key[1]
                stock_w, stock_l, price = match["Bredd (mm)"], match["Längd (mm)"], match["Pris/skiva (kr)"]
                solution = solve(group_parts, stock_w, stock_l, kerf, trim, rotation, family, thorough)
                results[key] = {
                    "solution": solution,
                    "parts": group_parts,
                    "shapes": shapes,
                    "true_areas": true_areas,
                    "material": label,
                    "thickness": thickness,
                    "stock_w": stock_w,
                    "stock_l": stock_l,
                    "price": price,
                }
        log_event(
            "optimering",
            detaljtyper=len(parts),
            detaljer=int(total_parts),
            grupper=len(results),
            skivor=sum(r["solution"].sheet_count for r in results.values()),
            utnyttjande=round(
                sum(solution_true_area(r["solution"], r["true_areas"]) for r in results.values())
                / max(1e-9, sum(r["solution"].sheet_count * r["stock_w"] * r["stock_l"] for r in results.values())),
                3,
            ),
            rotation=rotation,
            noggrann=thorough,
        )
        st.session_state.results = results
        st.session_state.context = (trim, kerf, offcut_min)

# --- Resultat ---------------------------------------------------------------

if "results" in st.session_state:
    results: dict[tuple, dict] = st.session_state.results
    trim, kerf, offcut_min = st.session_state.context

    any_unplaced = any(g["solution"].unplaced for g in results.values())
    if all(g["solution"].sheet_count == 0 for g in results.values()):
        st.error("Ingen detalj kunde placeras. Kontrollera skivformat, mått och kantbeskärning.")
        st.stop()

    # --- Total, över alla tjocklekar -----------------------------------------
    grand_sheets = sum(g["solution"].sheet_count for g in results.values())
    grand_cost = sum(g["solution"].sheet_count * g["price"] for g in results.values())
    grand_used = sum(solution_true_area(g["solution"], g["true_areas"]) for g in results.values())
    grand_blank = sum(
        g["solution"].part_area - solution_true_area(g["solution"], g["true_areas"])
        for g in results.values()
    )
    grand_total_area = sum(
        g["solution"].sheet_count * g["stock_w"] * g["stock_l"] for g in results.values()
    )
    grand_util = grand_used / grand_total_area if grand_total_area else 0.0

    section("03", "Skärplan ut")
    if len(results) > 1:
        st.caption(f"Sammanslaget över {len(results)} tjocklekar/material — se uppdelning per tjocklek nedan.")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Antal skivor", sv(grand_sheets, 0))
    c2.metric("Materialutnyttjande", f"{sv(grand_util * 100, 1)} %")
    c3.metric("Spill", f"{sv((1 - grand_util) * 100, 1)} %", help="Skivyta som inte blir detaljer, inklusive resten av sista skivan i varje tjocklek.")
    c4.metric("Materialkostnad", f"{sv(grand_cost, 2)} kr")

    if any_unplaced:
        for g in results.values():
            if g["solution"].unplaced:
                st.warning(
                    f"{g['material']} {sv(g['thickness'], 1)} mm: {len(g['solution'].unplaced)} detaljer "
                    "kunde inte placeras: " + ", ".join(sorted(set(g["solution"].unplaced)))
                )

    all_tables = []
    all_figs_combined = []

    # --- En sektion per material/tjocklek -------------------------------------
    for group_key, g in results.items():
        solution: Solution = g["solution"]
        stock_w, stock_l, price, material, thickness = g["stock_w"], g["stock_l"], g["price"], g["material"], g["thickness"]
        parts = g["parts"]
        key = f"{normalise(material)}_{thickness:g}".replace(" ", "-")

        st.divider()
        st.subheader(f"{material} — {sv(thickness, 1)} mm")

        if solution.sheet_count == 0:
            st.error("Ingen detalj i den här tjockleken kunde placeras.")
            continue

        sheet_area = stock_w * stock_l
        used_area = solution_true_area(solution, g["true_areas"])
        blank_waste = solution.part_area - used_area
        total_area = solution.sheet_count * sheet_area
        utilisation = used_area / total_area if total_area else 0.0
        total_cost = solution.sheet_count * price
        placed_count = sum(len(s) for s in solution.sheets)

        best_offcut, best_offcut_sheet = None, None
        for sheet_no, sheet in enumerate(solution.sheets, start=1):
            candidate = largest_free_rect(sheet, stock_w, stock_l, trim)
            if candidate and (best_offcut is None or candidate[2] * candidate[3] > best_offcut[2] * best_offcut[3]):
                best_offcut, best_offcut_sheet = candidate, sheet_no

        title_block([
            ("Material", f"{material} {sv(thickness, 1)}\u00a0mm"),
            ("Skivformat", f"{sv(stock_w, 0)}\u00a0×\u00a0{sv(stock_l, 0)}\u00a0mm"),
            ("Snittbredd", f"{sv(kerf, 1)}\u00a0mm"),
            ("Detaljer", f"{sv(placed_count, 0)}\u00a0st"),
            ("Skivor", f"{sv(solution.sheet_count, 0)}\u00a0st"),
            ("Utnyttjande", f"{sv(utilisation * 100, 1)}\u00a0%"),
            ("Spill", f"{sv((1 - utilisation) * 100, 1)}\u00a0%"),
            ("Kostnad", f"{sv(total_cost, 0)}\u00a0kr"),
        ])
        st.caption(f"Bästa strategi: {solution.strategy}.")
        if blank_waste > 0:
            st.caption(
                f"Av spillet ligger **{sv(blank_waste / 1e6, 2)} m²** "
                f"({sv(blank_waste / total_area * 100, 1)} % av skivytan) inne i ämnena — "
                "material som reserveras för icke-rektangulära detaljer men inte blir detalj. "
                "Det är den kostnad rektangelpackningen tar ut på formdelarna."
            )
        if best_offcut and min(best_offcut[2], best_offcut[3]) >= offcut_min > 0:
            reusable = best_offcut[2] * best_offcut[3]
            fits = offcut_yield(best_offcut[2], best_offcut[3], parts, kerf, rotation)
            andel = reusable / (total_area - used_area) * 100 if total_area > used_area else 0
            if fits:
                duger = "Räcker till " + ", ".join(f"{n} st {namn}" for namn, n in fits[:3])
                if len(fits) > 3:
                    duger += " m.fl."
            else:
                duger = "Ingen detalj ur skärlistan ryms i den — räkna den som skrot"
            st.caption(
                f"Största sammanhängande restbit: **{sv(best_offcut[2], 0)} × {sv(best_offcut[3], 0)} mm** "
                f"({sv(reusable / 1e6, 2)} m²) på skiva {best_offcut_sheet}, "
                f"{sv(andel, 0)} % av spillet. {duger}."
            )

        palette = build_palette(len(parts))

        show_all = st.checkbox("Visa alla skivor", value=solution.sheet_count <= 4, key=f"showall_{key}")
        if show_all:
            selected = list(range(solution.sheet_count))
        else:
            choice = st.selectbox(
                "Skiva",
                range(solution.sheet_count),
                format_func=lambda i: f"Skiva {i + 1} av {solution.sheet_count}"
                f" — {sv(sheet_fill(solution.sheets[i], sheet_area) * 100, 1)} % fylld",
                key=f"sheet_select_{key}",
            )
            selected = [choice]

        for i in selected:
            fig = draw_sheet(solution.sheets[i], stock_w, stock_l, trim, i + 1, solution.sheet_count,
                             palette, offcut_min, material, thickness, kerf, parts, rotation, g["shapes"])
            st.pyplot(fig, use_container_width=True)
            st.download_button(
                "Ladda ned som PNG",
                data=figure_png(fig),
                file_name=f"skarplan_{key}mm_skiva_{i + 1}.png",
                mime="image/png",
                key=f"png_{key}_{i}",
            )
            plt.close(fig)

        table = placements_dataframe(solution, thickness, material)
        all_tables.append(table)
        with st.expander(f"Detaljlista, {sv(thickness, 1)} mm"):
            st.dataframe(table, use_container_width=True, hide_index=True)

        all_figs_combined.extend(
            draw_sheet(sheet, stock_w, stock_l, trim, i + 1, solution.sheet_count,
                       palette, offcut_min, material, thickness, kerf, parts, rotation, g["shapes"])
            for i, sheet in enumerate(solution.sheets)
        )

    # --- Offertunderlag: föreslå format och material --------------------------
    st.divider()
    section(None, "Offertunderlag — format och material med minst spill")
    st.caption(
        "Appen räknar fram vilka skivformat som skulle ge minst spill för just "
        "den här skärlistan, och jämför dem med sortimentet. Ett specialbeställt "
        "mått kan bli billigare än ett standardformat som utnyttjas dåligt — "
        "brytpunkten visar vad det får kosta."
    )

    group_choice = st.selectbox(
        "Material och tjocklek",
        list(results),
        format_func=lambda k: f"{results[k]['material']} {sv(results[k]['thickness'], 1)} mm",
        key="cmp_group",
    )
    g = results[group_choice]
    base_parts = g["parts"]

    largest_side = max(max(w, l) for _n, w, l, _q in base_parts)
    floor_side = largest_side + kerf + 2 * trim

    o1, o2, o3 = st.columns(3)
    batch = o1.number_input(
        "Antal satser i beställningen", min_value=1, max_value=100, value=1, step=1, key="cmp_batch",
        help="Multiplicerar hela skärlistan. Resten av sista skivan är en fast förlust — "
             "med fler satser slås den ut på fler detaljer.",
    )
    max_side = o2.number_input(
        "Största skivmått leverantören klarar (mm)",
        min_value=float(round(floor_side)), max_value=8000.0, value=max(3000.0, float(round(floor_side))),
        step=100.0, key="cmp_max",
        help="Sätter taket för vilka specialmått som föreslås.",
    )
    n_suggestions = o3.number_input(
        "Antal förslag", min_value=3, max_value=20, value=8, step=1, key="cmp_n"
    )

    if st.button("Föreslå format", type="primary", key="cmp_run"):
        rows: list[dict] = []

        # 1. Sortimentet i rätt material och tjocklek — referensen att slå.
        same_group = stock[
            (stock["Material"].map(normalise) == normalise(g["material"]))
            & ((stock["Tjocklek (mm)"] - g["thickness"]).abs() <= THICKNESS_TOLERANCE)
        ]
        # 2. Samma tjocklek men annat material — bara ett förslag, eftersom
        #    materialbytet är ett funktionskrav och inte enbart en prisfråga.
        other_material = stock[
            (stock["Material"].map(normalise) != normalise(g["material"]))
            & ((stock["Tjocklek (mm)"] - g["thickness"]).abs() <= THICKNESS_TOLERANCE)
        ]

        with st.spinner("Packar mot sortiment och kandidatformat …"):
            for source, frame in (("Sortiment", same_group), ("Annat material", other_material)):
                for _, r in frame.iterrows():
                    evaluation = evaluate_format(
                        base_parts, float(r["Bredd (mm)"]), float(r["Längd (mm)"]),
                        kerf, trim, rotation, family, thorough, batch=int(batch),
                    )
                    if evaluation is None:
                        continue
                    price = float(r["Pris/skiva (kr)"])
                    total = evaluation["sheets"] * price
                    rows.append({
                        "Källa": source,
                        "Material": str(r["Material"]),
                        "Format": f"{sv(r['Bredd (mm)'], 0)} × {sv(r['Längd (mm)'], 0)}",
                        "Skivor": evaluation["sheets"],
                        "_util": evaluation["utilisation"],
                        "_price": price,
                        "_total": total,
                        "_per_part": total / evaluation["part_count"],
                        "Kommentar": "" if source == "Sortiment" else "Kontrollera att materialet duger funktionellt",
                    })

            # 3. Format som skulle ge minst spill, härledda ur detaljmåtten.
            for suggestion in suggest_formats(
                base_parts, kerf, trim, rotation, family, thorough,
                floor_side, float(max_side), batch=int(batch), limit=int(n_suggestions),
            ):
                rows.append({
                    "Källa": "Förslag",
                    "Material": g["material"],
                    "Format": f"{sv(suggestion['width'], 0)} × {sv(suggestion['length'], 0)}",
                    "Skivor": suggestion["sheets"],
                    "_util": suggestion["utilisation"],
                    "_price": None,
                    "_total": None,
                    "_per_part": None,
                    "Kommentar": "",
                })

        log_event("offertjamforelse", kandidater=len(rows), satser=int(batch))

        if not rows:
            st.warning(
                "Inget format kunde packas. Höj taket för skivmått eller kontrollera "
                "att detaljerna får plats på en skiva."
            )
        else:
            comparison = pd.DataFrame(rows).sort_values("_util", ascending=False).reset_index(drop=True)
            priced = comparison.dropna(subset=["_total"])

            if not priced.empty:
                cheapest = priced.loc[priced["_total"].idxmin()]
                best_total = float(cheapest["_total"])
                for i, row in comparison.iterrows():
                    if row["_total"] is None and row["Skivor"]:
                        breakeven = best_total / row["Skivor"]
                        comparison.at[i, "Kommentar"] = f"Lönar sig under {sv(breakeven, 0)} kr/skiva"

                least_waste = comparison.iloc[0]
                st.success(
                    f"**Minst spill:** {least_waste['Material']} {least_waste['Format']} mm — "
                    f"{sv((1 - least_waste['_util']) * 100, 1)} % spill på "
                    f"{sv(least_waste['Skivor'], 0)} skivor.  \n"
                    f"**Billigast av de prissatta:** {cheapest['Material']} {cheapest['Format']} mm — "
                    f"{sv(best_total, 0)} kr totalt, {sv((1 - cheapest['_util']) * 100, 1)} % spill."
                )

            display = pd.DataFrame({
                "Källa": comparison["Källa"],
                "Material": comparison["Material"],
                "Format (mm)": comparison["Format"],
                "Skivor": comparison["Skivor"].map(lambda v: sv(v, 0)),
                "Utnyttjande": comparison["_util"].map(lambda v: f"{sv(v * 100, 1)} %"),
                "Spill": comparison["_util"].map(lambda v: f"{sv((1 - v) * 100, 1)} %"),
                "Pris/skiva": comparison["_price"].map(lambda v: f"{sv(v, 0)} kr" if pd.notna(v) else "offert"),
                "Totalt": comparison["_total"].map(lambda v: f"{sv(v, 0)} kr" if pd.notna(v) else "—"),
                "Kr/detalj": comparison["_per_part"].map(lambda v: f"{sv(v, 2)}" if pd.notna(v) else "—"),
                "Kommentar": comparison["Kommentar"],
            })
            st.dataframe(display, use_container_width=True, hide_index=True)
            st.caption(
                "Förslagen är mått som får detaljerna att gå jämnt upp, med snitten inräknade. "
                "«Lönar sig under X kr/skiva» är priset där specialmåttet blir lika dyrt som "
                "billigaste kända alternativ — den siffran tar du till leverantören. "
                "Jämförelsen räknar inte med frakt, verktygskostnad eller minsta orderkvantitet "
                "för specialmått, och ett materialbyte måste alltid vägas mot hållfasthet och yta."
            )

    # --- Samlad export --------------------------------------------------------
    st.divider()
    section(None, "Export")
    combined = pd.concat(all_tables, ignore_index=True) if all_tables else pd.DataFrame()

    e1, e2 = st.columns(2)
    e1.download_button(
        "Ladda ned detaljlista (CSV)",
        data=combined.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
        file_name="detaljlista.csv",
        mime="text/csv",
        use_container_width=True,
        disabled=combined.empty,
    )
    e2.download_button(
        "Ladda ned alla skärplaner (PDF)",
        data=cutting_plan_pdf(all_figs_combined) if all_figs_combined else b"",
        file_name="skarplan.pdf",
        mime="application/pdf",
        use_container_width=True,
        disabled=not all_figs_combined,
    )
    for fig in all_figs_combined:
        plt.close(fig)

    st.divider()
    st.markdown(
        "**Stämmer det här med hur din verkstad faktiskt jobbar?**  \n"
        + contact_link(
            "Berätta vad som saknas",
            "Skäroptimering – återkoppling",
            "Jag körde en skärlista och det här saknades / stämde inte:\n\n",
        )
        + " — jag läser allt och svarar."
    )

    with st.expander("Så räknar appen"):
        st.markdown(
            f"""
**Tjocklek.** Detaljer grupperas hårt per tjocklek — en detalj packas aldrig ihop med
en detalj i en annan tjocklek, eftersom det inte går att kapa ut i verkligheten. Varje
tjocklek matchas mot den skivtyp i råmaterialtabellen som har samma tjocklek (± {THICKNESS_TOLERANCE:g} mm).
Finns flera skivtyper med samma tjocklek väljs den med lägst pris per kvadratmeter.

**Form.** Icke-rektangulära detaljer packas mot sin omslutande rektangel — sågen
eller skärhuvudet måste ändå ha den ytan reserverad. Men utnyttjande och spill
räknas på detaljernas *verkliga* yta, så att materialet som går bort inne i ämnet
syns som det spill det är. Cirklar räknas automatiskt; för fri form anger du ytan
från CAD. Det här är en approximation, inte äkta nesting: två L-former kan i
verkligheten gripa in i varandra, vilket rektangelpackningen inte utnyttjar.

**Snittbredd.** Varje detalj växer med {sv(kerf, 1)} mm i både bredd och längd före
packningen, och skivan växer med lika mycket. Modellen innebär att varje snitt bokförs
på detaljen till vänster om eller under det — detaljen längst ut mot skivkanten
belastas alltså inte med ett snitt som inte finns. I skissen ritas detaljernas
faktiska mått, så mellanrummen du ser mellan dem *är* snitten.

**Spill.** Räknas som all skivyta som inte blir färdiga detaljer, inklusive resten av
den sista skivan och det material klingan äter upp. Skivorna sorteras så att den
fullaste ligger först — då blir resten av sista skivan en sammanhängande bit att
lägga på spilllagret.

**Algoritm.** Packningen görs med `rectpack`. Det är en heuristik, inte en exakt
lösare: den hittar snabbt en bra lösning men kan inte bevisa att den är optimal.
För normala skärlistor ligger den nära.

**Guillotine kontra MaxRects.** MaxRects packar tätare men kan skapa placeringar som
kräver att sågen stannar mitt i ett snitt. Har du en skivsåg eller balanssåg som bara
klarar genomgående snitt är Guillotine ett tryggare val.
            """
        )
else:
    st.info("Fyll i råmaterial och skärlista och tryck på **Optimera** för att beräkna skärplanen.")