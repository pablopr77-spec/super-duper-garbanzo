"""
Balloon Decoration Measurements — Excel Generator
Produces a multi-sheet workbook with average frame / shape measurements
used by professional balloon decorators, all in feet and inches.
"""

import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_NUMBER_00

# ── colour palette ──────────────────────────────────────────────────────────
PALETTE = {
    "header_bg":  "1F3864",   # dark navy
    "header_fg":  "FFFFFF",
    "sub_bg":     "2E75B6",   # medium blue
    "sub_fg":     "FFFFFF",
    "cat_arch":   "D6E4F0",
    "cat_col":    "D5F0D6",
    "cat_garl":   "FFF2CC",
    "cat_wall":   "FCE4D6",
    "cat_mosaic": "E2EFDA",
    "cat_center": "EAD1DC",
    "cat_bouq":   "D0E4F7",
    "cat_topi":   "F4CCCC",
    "cat_hoop":   "CFE2F3",
    "alt_row":    "F7F7F7",
    "white":      "FFFFFF",
    "border":     "B8B8B8",
}

def make_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def thin_border():
    s = Side(style="thin", color=PALETTE["border"])
    return Border(left=s, right=s, top=s, bottom=s)

def header_font(size=10, bold=True, color="FFFFFF"):
    return Font(name="Calibri", size=size, bold=bold, color=color)

def body_font(size=10, bold=False, color="000000"):
    return Font(name="Calibri", size=size, bold=bold, color=color)

def center_align(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left_align(wrap=False):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)

# ── helper to write a row ──────────────────────────────────────────────────
def write_row(ws, row_num, values, fill_hex, font=None, bold=False,
              align="left", border=True):
    fill = make_fill(fill_hex)
    f    = font or body_font(bold=bold)
    al   = center_align() if align == "center" else left_align(wrap=True)
    b    = thin_border() if border else None
    for col, val in enumerate(values, start=1):
        cell = ws.cell(row=row_num, column=col, value=val)
        cell.fill   = fill
        cell.font   = f
        cell.alignment = al
        if b:
            cell.border = b

# ─────────────────────────────────────────────────────────────────────────────
# DATA  -----------------------------------------------------------------------
# Each record: (category, decoration_type, size_label,
#               width_in, height_in, depth_in,
#               primary_balloon_in, secondary_balloon_in,
#               balloon_count_min, balloon_count_max,
#               frame_material, use_case, app_tags, notes)
# ─────────────────────────────────────────────────────────────────────────────

RECORDS = [
    # ── BALLOON ARCHES ──────────────────────────────────────────────────────
    ("Balloon Arch", "Half-Circle Arch", "Small",
     72, 72, 6, 11, None, 40, 55,
     "PVC / Flex tubing", "Doorways · Small entryways",
     "arch;small;doorway;indoor",
     "6 ft wide × 6 ft tall. ~1 balloon per linear foot of frame (single-row) or 6–8 per foot (packed)."),

    ("Balloon Arch", "Half-Circle Arch", "Standard",
     96, 96, 8, 11, None, 60, 80,
     "PVC / Flex tubing", "Standard party entryways",
     "arch;standard;indoor;entryway",
     "8 ft wide × 8 ft tall. Most common indoor size. Requires (5) 10 ft × 1″ PVC pipes + T & elbow fittings."),

    ("Balloon Arch", "Half-Circle Arch", "Medium",
     120, 96, 8, 11, 5, 80, 100,
     "PVC / Flex tubing", "Receptions · Grand entries",
     "arch;medium;reception;grand",
     "10 ft wide × 8 ft tall. Add 5″ accent fills for organic look."),

    ("Balloon Arch", "Half-Circle Arch", "Large",
     144, 120, 10, 11, 16, 100, 130,
     "Metal conduit / PVC", "Stage arches · Venue entrances",
     "arch;large;stage;venue",
     "12 ft wide × 10 ft tall. Mix 11″ & 16″ for fullness."),

    ("Balloon Arch", "Half-Circle Arch", "Grand",
     180, 144, 12, 11, 16, 130, 165,
     "Metal conduit", "Grand event entrances",
     "arch;grand;outdoor;event",
     "15 ft wide × 12 ft tall. Recommend metal conduit or commercial arch kit."),

    ("Balloon Arch", "Drive-Through Arch", "Standard",
     240, 120, 12, 11, 16, 160, 210,
     "Metal poles / sandbag base", "Outdoor parades · Walkways",
     "arch;drive-through;outdoor;parade",
     "20 ft wide × 10 ft tall. Spans sidewalk or small path. Needs weighted base."),

    ("Balloon Arch", "Drive-Through Arch", "Large",
     360, 144, 14, 11, 16, 240, 310,
     "Metal poles / sandbag base", "Driveways · Large outdoor events",
     "arch;drive-through;large;outdoor;driveway",
     "30 ft wide × 12 ft tall. Spans full driveway. Heavy ballast required."),

    ("Balloon Arch", "Square / Square-Top Arch", "Standard",
     96, 96, 8, 11, None, 70, 90,
     "PVC with corner fittings", "Backdrops · Photo ops",
     "arch;square;photo;backdrop",
     "8 ft wide × 8 ft tall square frame. Straight legs + horizontal top bar."),

    ("Balloon Arch", "Square / Square-Top Arch", "Large",
     120, 96, 8, 11, 5, 90, 115,
     "PVC with corner fittings", "Stage backdrops",
     "arch;square;large;stage",
     "10 ft wide × 8 ft tall. Common for photo-op backdrops with organic garland overlay."),

    # ── BALLOON COLUMNS ─────────────────────────────────────────────────────
    ("Balloon Column", "Standard Column", "Short",
     16, 60, 16, 11, None, 28, 36,
     "PVC pole / commercial kit", "Table flanking · Low ceilings",
     "column;short;indoor;table",
     "~5 ft tall, 14–16″ wide. 4 balloons per tier; tiers ≈ 12″ high with 11″ balloons inflated to 10″."),

    ("Balloon Column", "Standard Column", "Standard",
     16, 72, 16, 11, None, 34, 42,
     "PVC pole / commercial kit", "Standard venue markers",
     "column;standard;indoor;venue",
     "6 ft tall, 14–16″ wide. Most popular indoor column height."),

    ("Balloon Column", "Standard Column", "Medium",
     18, 84, 18, 11, None, 40, 50,
     "PVC pole / commercial kit", "Entrance flanking",
     "column;medium;entryway;flanking",
     "7 ft tall, 16–18″ wide. Good for flanking arches or stage sides."),

    ("Balloon Column", "Standard Column", "Tall",
     18, 96, 18, 11, None, 48, 58,
     "PVC pole / commercial kit", "High-ceiling venues",
     "column;tall;venue;highceiling",
     "8 ft tall, 16–18″ wide. 6 balloons per linear foot of column height (11″ standard)."),

    ("Balloon Column", "Standard Column", "XL",
     20, 120, 20, 11, None, 60, 72,
     "Metal conduit", "Convention halls · Outdoor events",
     "column;xl;convention;outdoor",
     "10 ft tall, 18–20″ wide. Requires metal conduit or heavy-duty pole."),

    ("Balloon Column", "Standard Column", "Giant",
     24, 144, 24, 11, 16, 72, 90,
     "Metal conduit", "Trade shows · Outdoor venues",
     "column;giant;tradeshow;outdoor",
     "12 ft tall, 20–24″ wide. Mix 11″ + 16″ for visual mass."),

    ("Balloon Column", "Commercial Column", "XL Commercial",
     30, 240, 30, 16, 36, 120, 150,
     "Steel pole / ground plate", "Outdoor festivals · Sports events",
     "column;commercial;festival;sports",
     "20 ft tall, 24–30″ wide. Steel pole with concrete or weighted ground plate."),

    # ── ORGANIC BALLOON GARLANDS ────────────────────────────────────────────
    ("Organic Garland", "Organic Balloon Garland", "Short",
     72, 24, 18, 11, 5, 36, 50,
     "Balloon strip / fishing line", "Mantle · Cake table",
     "garland;short;mantle;cake",
     "5 ft long, ~18–24″ wide cloud depth. Use 6–8 balloons per linear foot."),

    ("Organic Garland", "Organic Balloon Garland", "Small",
     96, 24, 18, 11, 5, 50, 65,
     "Balloon strip / fishing line", "Dessert tables · Small backdrops",
     "garland;small;dessert;backdrop",
     "8 ft long. Mix: 50% 11″, 40% 5″, 10% 16–18″."),

    ("Organic Garland", "Organic Balloon Garland", "Standard",
     120, 30, 20, 11, 5, 60, 80,
     "Balloon strip / fishing line", "Standard event backdrops",
     "garland;standard;event;backdrop",
     "10 ft long, ~24–30″ cloud depth. ~75–80 balloons for full professional look."),

    ("Organic Garland", "Organic Balloon Garland", "Medium",
     144, 30, 20, 11, 5, 72, 100,
     "Balloon strip / fishing line", "Venue arches · Large tables",
     "garland;medium;arch;venue",
     "12 ft long. Add 3 ft to any backdrop width to account for organic overhang."),

    ("Organic Garland", "Organic Balloon Garland", "Long",
     192, 36, 24, 11, 5, 96, 130,
     "Balloon strip / fishing line", "Staircases · Long buffet tables",
     "garland;long;staircase;buffet",
     "16 ft long. Standard commercially sold organic garland length."),

    ("Organic Garland", "Organic Balloon Garland", "XL",
     240, 36, 24, 11, 5, 120, 165,
     "Balloon strip / fishing line", "Grand event halls",
     "garland;xl;grand;hall",
     "20 ft long. Consider 2–3 installers for handling."),

    ("Organic Garland", "Organic Balloon Garland", "Grand",
     360, 48, 30, 11, 5, 180, 245,
     "Balloon strip / fishing line", "Large-scale venue installations",
     "garland;grand;installation;venue",
     "30 ft long, up to 48″ cloud height with 36″ accent balloons."),

    # ── BALLOON WALLS / BACKDROPS ───────────────────────────────────────────
    ("Balloon Wall", "Balloon Wall / Backdrop", "Small Photo",
     72, 84, 18, 11, 5, 80, 110,
     "PVC grid / accordion frame", "Small gatherings · Studio photos",
     "wall;backdrop;photo;small",
     "6 ft wide × 7 ft tall. Ideal for intimate parties and social media backdrops."),

    ("Balloon Wall", "Balloon Wall / Backdrop", "Standard Photo",
     96, 96, 20, 11, 5, 120, 160,
     "PVC grid / accordion frame", "Birthday parties · Baby showers",
     "wall;backdrop;photo;standard;birthday",
     "8 ft wide × 8 ft tall. Most common photo backdrop size."),

    ("Balloon Wall", "Balloon Wall / Backdrop", "Large Photo",
     120, 96, 20, 11, 5, 160, 210,
     "PVC grid / accordion frame", "Receptions · Corporate events",
     "wall;backdrop;large;corporate;reception",
     "10 ft wide × 8 ft tall. Mix 5″, 10″, 12″, and accent 16″ balloons."),

    ("Balloon Wall", "Balloon Wall / Backdrop", "Stage Small",
     144, 96, 20, 11, 5, 200, 260,
     "Metal pipe-and-drape / modular", "Concert stages · Corporate stages",
     "wall;stage;small;corporate",
     "12 ft wide × 8 ft tall. Pairs with column flanking on sides."),

    ("Balloon Wall", "Balloon Wall / Backdrop", "Stage Large",
     168, 120, 24, 16, 5, 260, 340,
     "Metal pipe-and-drape / modular", "Large stages · Grand venues",
     "wall;stage;large;venue",
     "14 ft wide × 10 ft tall. Use 16″ as primary for maximum visual impact."),

    ("Balloon Wall", "Balloon Wall / Backdrop", "Event Grand",
     240, 96, 24, 16, 11, 350, 450,
     "Modular truss / custom frame", "Convention halls · Trade show booths",
     "wall;grand;convention;tradeshow",
     "20 ft wide × 8 ft tall. Typically requires custom or modular metal truss frame."),

    # ── MOSAIC NUMBERS & LETTERS ────────────────────────────────────────────
    ("Mosaic Number/Letter", "Mosaic Frame – Number or Letter", "2 ft",
     14, 24, 4, 5, None, 20, 35,
     "Foam board / cardboard", "Table centerpieces · Kids' parties",
     "mosaic;number;letter;2ft;centerpiece",
     "~14″ wide × 24″ tall. Fill with 5″ mini balloons. Best for numbers 0–9."),

    ("Mosaic Number/Letter", "Mosaic Frame – Number or Letter", "3 ft",
     20, 36, 5, 5, 12, 35, 55,
     "Foam board / cardboard", "Birthday markers · Floor display",
     "mosaic;number;letter;3ft;birthday;floor",
     "~20″ wide × 36″ tall. Mix 5″ fill + 12″ accent. 20–50 balloons depending on letter shape."),

    ("Mosaic Number/Letter", "Mosaic Frame – Number or Letter", "4 ft",
     26, 48, 6, 5, 12, 55, 85,
     "PVC frame / foam board", "Sweet 16 · Quinceañera · Graduation",
     "mosaic;number;letter;4ft;sweet16;graduation",
     "~26″ wide × 48″ tall. Most popular standalone floor number size."),

    ("Mosaic Number/Letter", "Mosaic Frame – Number or Letter", "5 ft",
     32, 60, 7, 5, 12, 80, 115,
     "PVC frame / foam board", "Milestone birthdays · Grand events",
     "mosaic;number;letter;5ft;milestone;grand",
     "~32″ wide × 60″ tall. Visible across large venue."),

    ("Mosaic Number/Letter", "Mosaic Frame – Number or Letter", "6 ft",
     38, 72, 8, 5, 12, 110, 150,
     "Commercial Nikoloon-style frame", "Large venue floor displays",
     "mosaic;number;letter;6ft;venue;display",
     "~38″ wide × 72″ tall. Nikoloon-style pre-made frames use hard foam jigsaw panels."),

    ("Mosaic Number/Letter", "Pre-Made Frame (Small)", "32″ × 18″",
     18, 32, 4, 5, None, 20, 30,
     "Pre-made commercial frame", "Compact countertop or table display",
     "mosaic;premade;small;countertop",
     "Commercially available pre-made frame; fits on table or counter."),

    ("Mosaic Number/Letter", "Pre-Made Frame (Large)", "59″ × 31″",
     31, 59, 5, 5, 12, 50, 80,
     "Pre-made Nikoloon frame", "Floor display · Photo-op prop",
     "mosaic;premade;large;floor;nikoloon",
     "Nikoloon 59″ frame. Hard styrofoam panels snap together like jigsaw puzzle."),

    # ── BALLOON CENTERPIECES ─────────────────────────────────────────────────
    ("Centerpiece", "Balloon Centerpiece", "Low / Eye-Level Safe",
     8, 14, 8, 11, None, 3, 5,
     "Weighted base / balloon weight", "Banquet tables · Long tables",
     "centerpiece;low;banquet;table",
     "Max 14″ tall. Keeps sightlines clear across table. Standard banquet planning rule."),

    ("Centerpiece", "Balloon Centerpiece", "Small",
     8, 18, 8, 11, None, 3, 5,
     "Weighted base", "Restaurant · Café · Intimate setting",
     "centerpiece;small;restaurant;intimate",
     "12–18″ tall × 6–8″ wide. Fits under low ceilings and inside booths."),

    ("Centerpiece", "Balloon Centerpiece", "Standard",
     10, 24, 10, 11, None, 5, 7,
     "Weighted base / stick", "Birthday parties · Baby showers",
     "centerpiece;standard;birthday;shower",
     "18–24″ tall × 8–10″ wide. Classic cluster of 11″ balloons on weighted base."),

    ("Centerpiece", "Balloon Centerpiece", "Medium",
     12, 30, 12, 11, 16, 5, 8,
     "Balloon bouquet stick / base", "Receptions · Formal dinners",
     "centerpiece;medium;reception;formal",
     "24–30″ tall × 10–12″ wide. Pair 11″ with 16″ for dimension. Safe for 60″ round tables."),

    ("Centerpiece", "Balloon Centerpiece", "Tall",
     14, 36, 14, 11, 16, 7, 10,
     "Tall balloon stick / heavy base", "Wedding receptions · Galas",
     "centerpiece;tall;wedding;gala",
     "30–36″ tall × 10–14″ wide. Elevates above sightline. Works on 72″ round tables."),

    ("Centerpiece", "Balloon Centerpiece", "Grand",
     16, 48, 16, 16, 36, 9, 13,
     "Custom stand / heavy base", "Grand galas · Corporate events",
     "centerpiece;grand;gala;corporate",
     "36–48″ tall × 12–16″ wide. Include 36″ orbz or foil topper for statement look."),

    # ── BALLOON BOUQUETS ─────────────────────────────────────────────────────
    ("Balloon Bouquet", "Balloon Bouquet – Table", "Mini",
     10, 24, 10, 11, None, 3, 5,
     "Balloon weights / ribbon", "Gift table · Reception table",
     "bouquet;mini;table;gift",
     "18–24″ tall × 8–10″ spread. 3–5 balloons tied to weight with ribbon."),

    ("Balloon Bouquet", "Balloon Bouquet – Table", "Standard",
     12, 30, 12, 11, None, 5, 7,
     "Balloon weights / ribbon", "Party tables · Buffet markers",
     "bouquet;standard;table;buffet",
     "24–30″ tall × 10–12″ spread. Mix of 11″ + optional foil accent."),

    ("Balloon Bouquet", "Balloon Bouquet – Floor", "Small",
     14, 48, 14, 11, 16, 6, 9,
     "Heavy balloon weights", "Venue corners · Aisle markers",
     "bouquet;floor;small;aisle;corner",
     "36–48″ tall. 6–9 balloons. Mix 11″ + 16″ for visual weight."),

    ("Balloon Bouquet", "Balloon Bouquet – Floor", "Standard",
     16, 60, 16, 11, 16, 9, 12,
     "Heavy balloon weights", "Entrance flanking · Stage sides",
     "bouquet;floor;standard;entrance;stage",
     "48–60″ tall. 9–12 balloons. Standard 5-balloon mix: 11″ & 16″ + foil."),

    ("Balloon Bouquet", "Balloon Bouquet – Floor", "Large",
     18, 72, 18, 11, 16, 12, 16,
     "Heavy balloon weights", "Grand entrances · Photo op spots",
     "bouquet;floor;large;grand;photo",
     "60–72″ tall. 12–16 balloons. Statement 7-balloon arrangements for focal areas."),

    ("Balloon Bouquet", "Balloon Bouquet – Statement",  "XL",
     24, 84, 24, 16, 36, 15, 22,
     "Custom weighted base", "VIP sections · Stage focal points",
     "bouquet;xl;vip;stage;statement",
     "72–84″ tall. 15–22 balloons including 36″ large orb. Wide spread for drama."),

    # ── BALLOON TOPIARY / SCULPTURES ─────────────────────────────────────────
    ("Topiary / Sculpture", "Balloon Topiary (Sphere on Stem)", "Mini",
     10, 18, 10, 5, 11, 10, 14,
     "Dowel / slim PVC stem + base", "Table accents · Gift tables",
     "topiary;mini;table;accent",
     "~18″ tall × 10″ sphere. Use 12 balloons for balanced sphere shape."),

    ("Topiary / Sculpture", "Balloon Topiary (Sphere on Stem)", "Small",
     12, 30, 12, 11, 5, 14, 20,
     "PVC stem + weighted base", "Buffet markers · Accent pieces",
     "topiary;small;buffet;accent",
     "~30″ tall × 12″ sphere. Standard two-tier or single sphere."),

    ("Topiary / Sculpture", "Balloon Topiary (Sphere on Stem)", "Standard",
     16, 48, 16, 11, 5, 22, 30,
     "PVC stem + weighted base", "Party entrances · Venue markers",
     "topiary;standard;entrance;venue",
     "~48″ tall × 14–16″ sphere. Popular double-sphere or large single sphere."),

    ("Topiary / Sculpture", "Balloon Topiary (Sphere on Stem)", "Large",
     20, 60, 20, 11, 16, 30, 42,
     "Metal rod + heavy base", "Grand venue entrances",
     "topiary;large;grand;entrance",
     "~60″ tall × 18–20″ sphere. Mix 11″ + 16″ for fuller sphere."),

    ("Topiary / Sculpture", "Balloon Topiary (Sphere on Stem)", "XL",
     24, 72, 24, 16, 11, 45, 60,
     "Metal rod + heavy weighted base", "Outdoor festivals · Marquees",
     "topiary;xl;outdoor;festival",
     "~72″ tall × 22–24″ sphere. Requires heavy-gauge metal stem."),

    ("Topiary / Sculpture", "260Q Twisting Sculpture – Small Animal", "Small",
     8, 10, 6, None, None, 1, 2,
     "260Q twisting balloons (2″×60″)", "Entertainer hand-out · Table accent",
     "sculpture;260q;animal;small;entertainer",
     "6–10″ overall. 1–2 standard 260Q twisting balloons. Dogs, swans, simple shapes."),

    ("Topiary / Sculpture", "260Q Twisting Sculpture – Medium Animal", "Medium",
     12, 16, 10, None, None, 2, 4,
     "260Q twisting balloons (2″×60″)", "Kids' events · Interactive decor",
     "sculpture;260q;animal;medium;kids",
     "12–16″ overall. 2–4 twisting balloons. Hats, multi-segment animals."),

    ("Topiary / Sculpture", "260Q Twisting Sculpture – Large Piece", "Large",
     24, 36, 18, None, None, 4, 8,
     "260Q / 360Q twisting balloons", "Display props · Venue accent",
     "sculpture;260q;large;display;prop",
     "18–36″ overall. 4–8 twisting balloons. Complex sculptures (bears, unicorns, large hats)."),

    # ── BALLOON HOOP / RING FRAMES ───────────────────────────────────────────
    ("Hoop / Ring Frame", "Balloon Hoop – Single Ring Frame", "Small",
     24, 24, 6, 11, 5, 18, 26,
     "Metal / PVC ring frame + stand", "Photo props · Centerpiece topper",
     "hoop;ring;small;photo;prop",
     "24″ (2 ft) diameter ring. Decorate perimeter with garland cluster."),

    ("Hoop / Ring Frame", "Balloon Hoop – Single Ring Frame", "Medium",
     36, 36, 8, 11, 5, 28, 38,
     "Metal ring frame + stand", "Ceremony backdrops · Photo ops",
     "hoop;ring;medium;ceremony;photo",
     "36″ (3 ft) diameter ring. Popular for boho-style event decor."),

    ("Hoop / Ring Frame", "Balloon Hoop – Single Ring Frame", "Standard",
     48, 48, 10, 11, 5, 38, 52,
     "Metal ring frame + stand", "Backdrops · Cake table feature",
     "hoop;ring;standard;backdrop;cake",
     "48″ (4 ft) diameter ring. Standard standalone hoop backdrop."),

    ("Hoop / Ring Frame", "Balloon Hoop – Single Ring Frame", "Large",
     60, 60, 12, 11, 16, 50, 68,
     "Metal ring frame + stand", "Wedding ceremony arches",
     "hoop;ring;large;wedding;ceremony",
     "60″ (5 ft) diameter ring. Mix 11″ + 16″ for lush organic fill."),

    ("Hoop / Ring Frame", "Balloon Hoop – Single Ring Frame", "XL",
     72, 72, 14, 16, 11, 65, 88,
     "Heavy-duty metal ring + stand", "Grand venues · Stage backdrops",
     "hoop;ring;xl;grand;stage",
     "72″ (6 ft) diameter ring. Largest standard commercial hoop size."),
]

# ── COLUMN DEFINITIONS ────────────────────────────────────────────────────
COLUMNS = [
    ("ID",                  6),
    ("Category",           22),
    ("Decoration Type",    30),
    ("Size Label",         16),
    ("Width (in)",         10),
    ("Height (in)",        11),
    ("Depth (in)",         10),
    ("Width (ft)",         10),
    ("Height (ft)",        10),
    ("Depth (ft)",         10),
    ("Primary Balloon (in)", 15),
    ("Secondary Balloon (in)", 16),
    ("Balloon Count Min",  14),
    ("Balloon Count Max",  14),
    ("Frame Material",     28),
    ("Use Case",           32),
    ("App Tags",           30),
    ("Notes / App Integration Hints", 55),
]

CATEGORY_COLORS = {
    "Balloon Arch":          PALETTE["cat_arch"],
    "Balloon Column":        PALETTE["cat_col"],
    "Organic Garland":       PALETTE["cat_garl"],
    "Balloon Wall":          PALETTE["cat_wall"],
    "Mosaic Number/Letter":  PALETTE["cat_mosaic"],
    "Centerpiece":           PALETTE["cat_center"],
    "Balloon Bouquet":       PALETTE["cat_bouq"],
    "Topiary / Sculpture":   PALETTE["cat_topi"],
    "Hoop / Ring Frame":     PALETTE["cat_hoop"],
}

def inches_to_ft_str(inches):
    """Return fraction-free ft string, e.g. 72 → 6.0"""
    return round(inches / 12, 2)

def build_main_sheet(wb):
    ws = wb.active
    ws.title = "All Measurements"
    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = False

    # ── Title row ──
    ws.merge_cells("A1:R1")
    title_cell = ws["A1"]
    title_cell.value = "Balloon Decoration Frame & Shape Measurements — Professional Standards"
    title_cell.fill  = make_fill(PALETTE["header_bg"])
    title_cell.font  = header_font(size=13)
    title_cell.alignment = center_align()
    ws.row_dimensions[1].height = 26

    # ── Header row ──
    for col_idx, (col_name, col_width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=2, column=col_idx, value=col_name)
        cell.fill      = make_fill(PALETTE["sub_bg"])
        cell.font      = header_font(size=10)
        cell.alignment = center_align(wrap=True)
        cell.border    = thin_border()
        ws.column_dimensions[get_column_letter(col_idx)].width = col_width
    ws.row_dimensions[2].height = 36

    # ── Data rows ──
    for row_idx, rec in enumerate(RECORDS, start=1):
        (cat, deco_type, size_label,
         w_in, h_in, d_in,
         pri_bal, sec_bal,
         bal_min, bal_max,
         frame_mat, use_case, tags, notes) = rec

        row_num = row_idx + 2
        cat_color = CATEGORY_COLORS.get(cat, PALETTE["white"])
        # alternate inside category for readability
        fill_hex = cat_color if row_idx % 2 == 1 else PALETTE["alt_row"]

        values = [
            row_idx,
            cat,
            deco_type,
            size_label,
            w_in,
            h_in,
            d_in,
            inches_to_ft_str(w_in),
            inches_to_ft_str(h_in),
            inches_to_ft_str(d_in),
            pri_bal if pri_bal else "—",
            sec_bal if sec_bal else "—",
            bal_min,
            bal_max,
            frame_mat,
            use_case,
            tags,
            notes,
        ]

        write_row(ws, row_num, values, fill_hex)
        ws.row_dimensions[row_num].height = 36

    # ── Auto-filter on header ──
    ws.auto_filter.ref = f"A2:{get_column_letter(len(COLUMNS))}2"

    return ws


def build_summary_sheet(wb):
    """Category summary with min/max/avg heights."""
    ws = wb.create_sheet("Category Summary")
    ws.sheet_view.showGridLines = False

    header = ["Category", "# Configs", "Min Height (in)", "Max Height (in)",
              "Min Height (ft)", "Max Height (ft)", "Min Balloons", "Max Balloons",
              "Frame Materials (unique)", "Common Use Cases"]
    col_widths = [24, 10, 15, 15, 14, 14, 13, 13, 40, 50]

    ws.merge_cells("A1:J1")
    tc = ws["A1"]
    tc.value = "Balloon Decoration — Category Summary"
    tc.fill  = make_fill(PALETTE["header_bg"])
    tc.font  = header_font(size=13)
    tc.alignment = center_align()
    ws.row_dimensions[1].height = 26

    for col_idx, (h, w) in enumerate(zip(header, col_widths), start=1):
        c = ws.cell(row=2, column=col_idx, value=h)
        c.fill      = make_fill(PALETTE["sub_bg"])
        c.font      = header_font(size=10)
        c.alignment = center_align(wrap=True)
        c.border    = thin_border()
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[2].height = 36

    from collections import defaultdict
    cats = defaultdict(list)
    for rec in RECORDS:
        cats[rec[0]].append(rec)

    for row_idx, (cat, recs) in enumerate(cats.items(), start=1):
        heights   = [r[4] for r in recs]   # height_in index 4 (w,h,d = 3,4,5)
        heights   = [r[5] for r in recs]   # h_in is index 5 (cat=0, deco=1, size=2, w_in=3, h_in=4)
        # Re-unpack correctly
        h_in_list  = [r[4] for r in recs]  # width
        h_in_list  = [r[5] for r in recs]  # height — index 5 in the tuple

        # Correct unpacking — tuple order:
        # 0:cat 1:deco_type 2:size_label 3:w_in 4:h_in 5:d_in
        # 6:pri_bal 7:sec_bal 8:bal_min 9:bal_max
        # 10:frame_mat 11:use_case 12:tags 13:notes
        heights_in = [r[4] for r in recs]
        bal_mins   = [r[8] for r in recs]
        bal_maxs   = [r[9] for r in recs]
        frames     = sorted(set(r[10] for r in recs))
        uses       = sorted(set(u.strip() for r in recs for u in r[11].split("·")))

        cat_color = CATEGORY_COLORS.get(cat, PALETTE["white"])
        row_num = row_idx + 2
        values = [
            cat,
            len(recs),
            min(heights_in),
            max(heights_in),
            round(min(heights_in)/12, 2),
            round(max(heights_in)/12, 2),
            min(bal_mins),
            max(bal_maxs),
            " | ".join(frames),
            " · ".join(uses[:6]),
        ]
        write_row(ws, row_num, values, cat_color)
        ws.row_dimensions[row_num].height = 36

    ws.auto_filter.ref = f"A2:J{len(cats)+2}"


def build_by_category_sheets(wb):
    """One sheet per category for focused filtering."""
    from collections import defaultdict
    cats = defaultdict(list)
    for rec in RECORDS:
        cats[rec[0]].append(rec)

    short_names = {
        "Balloon Arch":          "Arches",
        "Balloon Column":        "Columns",
        "Organic Garland":       "Garlands",
        "Balloon Wall":          "Walls",
        "Mosaic Number/Letter":  "Mosaics",
        "Centerpiece":           "Centerpieces",
        "Balloon Bouquet":       "Bouquets",
        "Topiary / Sculpture":   "Topiaries",
        "Hoop / Ring Frame":     "Hoops",
    }

    col_names  = [c[0] for c in COLUMNS]
    col_widths = [c[1] for c in COLUMNS]

    for cat, recs in cats.items():
        sheet_name = short_names.get(cat, cat[:31])
        ws = wb.create_sheet(sheet_name)
        ws.sheet_view.showGridLines = False
        cat_color = CATEGORY_COLORS.get(cat, PALETTE["white"])

        # Title
        ws.merge_cells(f"A1:{get_column_letter(len(col_names))}1")
        tc = ws["A1"]
        tc.value = f"Balloon Decoration Measurements — {cat}"
        tc.fill  = make_fill(PALETTE["header_bg"])
        tc.font  = header_font(size=12)
        tc.alignment = center_align()
        ws.row_dimensions[1].height = 24

        # Headers
        for col_idx, (h, w) in enumerate(zip(col_names, col_widths), start=1):
            c = ws.cell(row=2, column=col_idx, value=h)
            c.fill      = make_fill(PALETTE["sub_bg"])
            c.font      = header_font(size=10)
            c.alignment = center_align(wrap=True)
            c.border    = thin_border()
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.row_dimensions[2].height = 36

        # Data
        all_ids = {r: i+1 for i, r in enumerate(RECORDS)}
        for row_idx, rec in enumerate(recs, start=1):
            row_num = row_idx + 2
            (cat2, deco_type, size_label,
             w_in, h_in, d_in,
             pri_bal, sec_bal,
             bal_min, bal_max,
             frame_mat, use_case, tags, notes) = rec
            fill_hex = cat_color if row_idx % 2 == 1 else PALETTE["alt_row"]
            values = [
                all_ids[rec],
                cat2, deco_type, size_label,
                w_in, h_in, d_in,
                inches_to_ft_str(w_in),
                inches_to_ft_str(h_in),
                inches_to_ft_str(d_in),
                pri_bal if pri_bal else "—",
                sec_bal if sec_bal else "—",
                bal_min, bal_max,
                frame_mat, use_case, tags, notes,
            ]
            write_row(ws, row_num, values, fill_hex)
            ws.row_dimensions[row_num].height = 36

        ws.freeze_panes = "A3"
        ws.auto_filter.ref = f"A2:{get_column_letter(len(col_names))}2"


def build_app_tags_sheet(wb):
    """Flat tag index — every tag with matching IDs for quick app lookup."""
    ws = wb.create_sheet("App Tag Index")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:D1")
    tc = ws["A1"]
    tc.value = "App Tag Index — quick lookup for balloon decorator app integration"
    tc.fill  = make_fill(PALETTE["header_bg"])
    tc.font  = header_font(size=12)
    tc.alignment = center_align()
    ws.row_dimensions[1].height = 24

    headers = ["Tag", "Matching IDs (comma-separated)", "Count", "Categories"]
    widths  = [20, 50, 8, 50]
    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=2, column=col_idx, value=h)
        c.fill      = make_fill(PALETTE["sub_bg"])
        c.font      = header_font(size=10)
        c.alignment = center_align(wrap=True)
        c.border    = thin_border()
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[2].height = 32

    from collections import defaultdict
    tag_map   = defaultdict(list)
    tag_cats  = defaultdict(set)
    for idx, rec in enumerate(RECORDS, start=1):
        for tag in rec[12].split(";"):
            tag = tag.strip()
            if tag:
                tag_map[tag].append(idx)
                tag_cats[tag].add(rec[0])

    for row_idx, tag in enumerate(sorted(tag_map.keys()), start=1):
        row_num = row_idx + 2
        fill_hex = PALETTE["cat_arch"] if row_idx % 2 == 1 else PALETTE["alt_row"]
        ids  = ", ".join(str(i) for i in tag_map[tag])
        cats = " | ".join(sorted(tag_cats[tag]))
        values = [tag, ids, len(tag_map[tag]), cats]
        write_row(ws, row_num, values, fill_hex)
        ws.row_dimensions[row_num].height = 22

    ws.auto_filter.ref = "A2:D2"


# ── MAIN ─────────────────────────────────────────────────────────────────────
wb = openpyxl.Workbook()

build_main_sheet(wb)
build_summary_sheet(wb)
build_by_category_sheets(wb)
build_app_tags_sheet(wb)

out_path = "/home/user/super-duper-garbanzo/balloon_decoration_measurements.xlsx"
wb.save(out_path)
print(f"Saved → {out_path}")
print(f"Total records: {len(RECORDS)}")
print(f"Sheets: {[s.title for s in wb.worksheets]}")
