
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
import streamlit.components.v1 as components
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

# Verifieringskod för Google Search Console
components.html(
    '<meta name="google-site-verification" content="kjrLBOnnBo2XB4rHDZijFXErd1Xpi9Pc47CSrHq8Q9g" />',
    height=0,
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
