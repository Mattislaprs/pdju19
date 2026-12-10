from __future__ import annotations

from io import BytesIO
from pathlib import Path
import math
from html import escape

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


LOGO = Path(__file__).with_name("logo_fca.png")

st.set_page_config(
    page_title="PDJ U19N | Rapport de match",
    page_icon=str(LOGO) if LOGO.is_file() else "⚽",
    layout="wide",
    initial_sidebar_state="expanded",
)

APP_DIR = Path(__file__).parent
DEFAULT_BOOK = APP_DIR / "PDJ_U19N_Rapport_amelioré.xlsx"
MATCH_COLUMNS = ['SEQ N°', 'ZONE PRESS', 'RECUP PRESS', 'RECEV PRESS', 'CREAT° PRESS', 'ZONE CENTRE', 'TAKE CENTRE', 'TYPE CENTRE', 'RECEP CENTRE', 'BUT CENTRE', 'ESPACE RELAT°', 'PROV PASSE RELAT°', 'PASSE APRÈS RELAT°', 'PASSE FIN RELAT°', 'BALL TOUCHE CPA DEF', 'ACTION SUBIS CPA DEF', 'BUT CONTRE CPA DEF']
PHASES = {"PRESS BH", "CENTRE", "RELATION M/A", "CPA DEF"}
GREEN = "#BD1935"
DARK_GREEN = "#A61230"
ORANGE = "#303035"
INK = "#202024"
LIGHT = "#FFFFFF"

st.markdown(
    f"""
    <style>
      .stApp {{ background: {LIGHT}; color: {INK}; }}
      [data-testid="stSidebar"] {{ background: #FFF3F5; }}
      h1, h2, h3 {{ color: {DARK_GREEN}; }}
      [data-testid="stMetric"] {{
        background: white; border: 1px solid #DED9DA; border-radius: 14px;
        border-top: 3px solid #BD1935; padding: 14px 18px; box-shadow: 0 2px 8px rgba(20,50,30,.05);
      }}
      [data-testid="stMetricLabel"] {{ color: #53494C; }}
      .note {{ color: #65756B; font-size: .9rem; }}
    </style>
    """,
    unsafe_allow_html=True,
)


def match_tables(data, filename):
    if Path(filename).suffix.lower() == ".csv":
        try:
            content = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            content = data.decode("cp1252")
        from io import StringIO
        frame = pd.read_csv(StringIO(content), sep=None, engine="python", dtype="string")
        yield Path(filename).stem, frame
    else:
        with pd.ExcelFile(BytesIO(data), engine="openpyxl") as book:
            for sheet in book.sheet_names:
                if sheet.strip().casefold() != "rapport" and ">" not in sheet:
                    yield sheet, book.parse(sheet)


@st.cache_data(show_spinner=False)
def load_workbook(data: bytes, filename: str):
    matches = {}
    warnings = []
    for sheet, frame in match_tables(data, filename):
        frame.columns = [str(c).replace("\xa0", " ").strip().upper() for c in frame.columns]
        if "PHASE" not in frame or not set(MATCH_COLUMNS[1:]).intersection(frame.columns):
            warnings.append(f"{sheet} ignoré (colonnes de codage absentes).")
            continue
        for column in frame.columns:
            frame[column] = frame[column].astype("string").str.strip().replace("", pd.NA)
        frame = frame.loc[frame["PHASE"].isin(PHASES)].copy()
        if frame.empty:
            warnings.append(f"{sheet} ne contient aucune phase reconnue.")
            continue
        names = frame["MATCH"].dropna().unique() if "MATCH" in frame else []
        if len(names) > 1:
            warnings.append(f"{sheet} ignoré (plusieurs matchs dans la même feuille).")
            continue
        generic = sheet.casefold().startswith(("feuil", "sheet"))
        name = names[0] if len(names) else (Path(filename).stem if generic else sheet)
        frame["MATCH"] = name
        matches[str(name).casefold()] = frame.reindex(columns=["MATCH", "PHASE", *MATCH_COLUMNS])
    return matches, warnings


PASS_DIRECTIONS = ["Jeu AR", "Jeu NE", "Jeu AV"]


def relation_codes(rows):
    # Certains exports permutent les trois descripteurs sur une même action.
    fields = ["PROV PASSE RELAT°", "PASSE APRÈS RELAT°", "PASSE FIN RELAT°"]
    raw = rows[fields].copy()
    directions = raw.isin(PASS_DIRECTIONS)
    outcomes = raw.isin(["Passe reussie", "Passe manquee"])
    for column, candidates in zip(fields, [raw.mask(directions | outcomes), raw.where(directions), raw.where(outcomes)]):
        ordered = [column] + [other for other in fields if other != column]
        rows[column] = candidates[ordered].bfill(axis=1).iloc[:, 0]
    return rows


def phase_rows(frame: pd.DataFrame, phase: str) -> pd.DataFrame:
    return frame[frame["PHASE"].eq(phase)].copy()


def safe_count(series: pd.Series | None, value: str) -> int:
    if series is None:
        return 0
    return int(series.eq(value).fillna(False).sum())


def add_pitch_lines(fig: go.Figure) -> None:
    line = dict(color="rgba(255,255,255,.88)", width=2)
    # Terrain horizontal : longueur 100, largeur 60 ; attaque dessinée vers la droite.
    fig.add_shape(type="rect", x0=0, y0=0, x1=100, y1=60, line=line, fillcolor="rgba(0,0,0,0)")
    fig.add_shape(type="line", x0=50, y0=0, x1=50, y1=60, line=line)
    fig.add_shape(type="circle", x0=41, y0=21, x1=59, y1=39, line=line, fillcolor="rgba(0,0,0,0)")
    fig.add_shape(type="rect", x0=84, y0=10, x1=100, y1=50, line=line, fillcolor="rgba(0,0,0,0)")
    fig.add_shape(type="rect", x0=94, y0=20, x1=100, y1=40, line=line, fillcolor="rgba(0,0,0,0)")
    fig.add_shape(type="rect", x0=0, y0=10, x1=16, y1=50, line=line, fillcolor="rgba(0,0,0,0)")
    fig.add_shape(type="rect", x0=0, y0=20, x1=6, y1=40, line=line, fillcolor="rgba(0,0,0,0)")


def pitch_figure(title: str, height: int = 720) -> go.Figure:
    fig = go.Figure()
    fig.update_layout(
        title=dict(text=title, x=0.02, font=dict(size=16, color=DARK_GREEN)),
        height=height,
        margin=dict(l=8, r=8, t=48, b=8),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="#86142E",
        showlegend=False,
        hoverlabel=dict(bgcolor="white", font_color=INK),
        xaxis=dict(range=[-2, 102], visible=False, fixedrange=True),
        yaxis=dict(range=[-2, 62], visible=False, fixedrange=True, scaleanchor="x", scaleratio=1),
    )
    return fig


def zone_color(value: int, maximum: int, palette: str) -> str:
    fraction = 0.16 if maximum <= 0 else 0.18 + 0.72 * value / maximum
    return px.colors.sample_colorscale(palette, [min(0.94, fraction)])[0]


def heatmap_pitch(
    rows: pd.DataFrame,
    zone_column: str,
    zones: list[list[str]],
    palette: str,
    denominator: int,
    title: str,
    percent_base: str,
    secondary_counts: dict[str, int] | None = None,
    secondary_label: str = "",
) -> go.Figure:
    counts = {zone: safe_count(rows.get(zone_column), zone) for row in zones for zone in row}
    top = max(counts.values(), default=0)
    x_centres = [(i + 0.5) * 100 / len(zones) for i in range(len(zones))]
    y_centres = [(i + 0.5) * 60 / len(zones[0]) for i in range(len(zones[0]))]
    text = []
    custom = []
    z_values = []
    # Les groupes sont dessinés de gauche à droite sur la longueur du terrain.
    for row in zones:
        text_row, custom_row, z_row = [], [], []
        for zone in row:
            count = counts[zone]
            pct = 0 if denominator == 0 else count / denominator * 100
            if secondary_counts is None:
                text_row.append(f"<b>{zone}</b><br>{count} • {pct:.1f}%")
                custom_row.append(f"{zone}<br>{count} actions<br>{pct:.1f}% {percent_base}")
            else:
                secondary = secondary_counts.get(zone, 0)
                rate = 0 if count == 0 else secondary / count * 100
                text_row.append(f"<b>{zone}</b><br>{count} tentés<br>{secondary} reçus • {rate:.0f}%")
                custom_row.append(f"{zone}<br>{count} tentés<br>{secondary} {secondary_label}<br>{rate:.1f}% reçus")
            z_row.append(count)
        text.append(text_row)
        custom.append(custom_row)
        z_values.append(z_row)

    fig = pitch_figure(title)
    # Plotly attend une ligne par coordonnée y : on transpose les groupes.
    fig.add_trace(
        go.Heatmap(
            x=x_centres,
            y=y_centres,
            z=[list(values) for values in zip(*z_values)],
            text=[list(values) for values in zip(*text)],
            customdata=[list(values) for values in zip(*custom)],
            colorscale=palette,
            zmin=0,
            zmax=max(1, top),
            showscale=False,
            xgap=3,
            ygap=3,
            hovertemplate="%{customdata}<extra></extra>",
            texttemplate="%{text}",
            textfont=dict(size=13, color="#153622"),
        )
    )
    add_pitch_lines(fig)
    return fig


def rate_color(rate: float) -> str:
    rate = max(0.0, min(1.0, rate))
    low = (241, 134, 153)
    high = (255, 255, 255)
    rgb = tuple(round(a + (b - a) * rate) for a, b in zip(low, high))
    return f"rgb({rgb[0]},{rgb[1]},{rgb[2]})"


def pct(n, total):
    return f"{100*n/total:.2f} %".replace(".", ",") if total else "—"


def map_frame(title, height):
    return [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="-4 -16 908 {height+24}" role="img" aria-label="{title}" style="width:100%;height:auto;background:#790D26;border-radius:12px;font-family:system-ui,sans-serif">']


def field_lines(height, area_depth, box_depth):
    return (f'<g fill="none" stroke="#CBC8CD" stroke-width="2.4" opacity=".8">'
            f'<rect width="900" height="{height}"/><path d="M180 0 V{area_depth} H720 V0 '
            f'M360 0 V{box_depth} H540 V0 M413 0 V-10 H487 V0"/></g>'
            f'<circle cx="450" cy="{area_depth * 0.6}" r="3" fill="#CBC8CD"/>')


def map_text(x, y, value, size, color, weight=500):
    return (f'<text x="{x}" y="{y}" text-anchor="middle" fill="{color}" '
            f'font-size="{size}" font-weight="{weight}">{value}</text>')


def pressing_haut(actions):
    height = 690
    parts = map_frame("Pressing dans la moitié adverse", height)
    counts = actions["ZONE PRESS"].value_counts()
    labels = []
    for row, first in enumerate([16, 13, 10]):
        for col, (x, width) in enumerate([(0, 270), (270, 360), (630, 270)]):
            zone = f"Z{first + col}"
            n = int(counts.get(zone, 0))
            y = row * 230
            middle = x + width / 2
            cy = y + 97
            radius = 30 + 42 * math.sqrt(n / max(1, counts.max())) if n else 30
            parts.append(f'<rect x="{x}" y="{y}" width="{width}" height="230" fill="none" stroke="#CC8B99" stroke-dasharray="6 7"/>')
            percent = pct(n, len(actions))
            labels.extend([f'<circle cx="{middle}" cy="{cy}" r="{radius:.2f}" fill="#AE1839" stroke="#FFB6C2" stroke-width="2"/>',
                           map_text(middle, cy+12, n, 35, "#ffffff", 750),
                           map_text(middle, y+191, percent, 23, "#FFFFFF", 600),
                           map_text(x+37, y+30, zone, 18, "#DCD9DB", 650)])
    return "".join(parts + [field_lines(height, 230, 46)] + labels + ["</svg>"])


def centre_routes(zone, x, y, types):
    # Emplacements tactiques illustratifs, dans le sens du couloir d'origine.
    targets = {"a plat": (440, 121), "dc / gb": (432, 64),
               "retrait": (408, 186), "2e": (572, 76)}
    parts = [f'<g class="routes routes-{zone}" pointer-events="none">']
    for label, count in types.items():
        key = str(label).casefold().replace("à", "a")
        target = next((point for code, point in targets.items() if code in key), None)
        if target is None:
            continue
        tx, ty = target
        low = key.startswith("sol")
        tx += -14 if low else 14
        ty += 8 if low else -8
        if zone.endswith("D"):
            tx = 900 - tx
        control_y = (y + ty) / 2 - (0 if low else 48)
        width = 2 + min(6, math.sqrt(count))
        color = "#ffffff" if low else "#ff8297"
        parts.append(f'<path d="M{x},{y} Q{(x+tx)/2},{control_y} {tx},{ty}" fill="none" stroke="{color}" stroke-width="{width:.1f}" marker-end="url(#tip-{int(low)})"/>')
    parts.append('</g>')
    return "".join(parts)


def centres_offensifs(attempts):
    counts = attempts["ZONE CENTRE"].value_counts()
    received = attempts.loc[attempts["RECEP CENTRE"].eq("Centre recu"), "ZONE CENTRE"].value_counts()
    # Coordonnées du schéma de référence, de la ligne de but vers le bas.
    shapes = [
        (4, "0,0 90,0 90,416 0,416", "#233642", "white", 45, 416),
        (2, "90,0 180,0 180,208 90,208", "#c9d3d5", "#151515", 135, 208),
        (1, "180,0 270,0 270,234 180,234", "#f5d485", "#151515", 225, 234),
        (3, "90,208 180,208 180,234 270,234 270,416 90,416", "#ac3746", "white", 180, 416),
    ]
    parts = map_frame("Centres par zone offensive", 416)
    overlays = []
    rules = []
    parts.append('<defs>')
    for idx, color in enumerate(["#ff8297", "#ffffff"]):
        parts.append(f'<marker id="tip-{idx}" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="12" markerHeight="12" markerUnits="userSpaceOnUse" orient="auto"><path d="M0 0 L10 5 L0 10 Z" fill="{color}"/></marker>')
    parts.append('</defs>')
    for side in ["G", "D"]:
        for number, polygon, color, ink, x, bottom in shapes:
            zone = f"C{number}{side}"
            n, r = int(counts.get(zone, 0)), int(received.get(zone, 0))
            rate = pct(r, n)
            transform = 'translate(900 0) scale(-1 1)' if side == "D" else ""
            x = 900 - x if side == "D" else x
            accent = {1: "#FF7990", 2: "#EEEEEE", 3: "#FFADB8", 4: "#C2BDC4"}[number]
            types = attempts.loc[attempts["ZONE CENTRE"].eq(zone), "TYPE CENTRE"].fillna("Non renseigné").value_counts()
            detail = "&#10;".join(f"{escape(str(label))} · {value}" for label, value in types.items()) or "Aucune tentative"
            rules.append(f'.hit-{zone}:hover ~ .routes-{zone}, .hit-{zone}:focus ~ .routes-{zone} {{opacity:1}}')
            overlays.append(centre_routes(zone, x, bottom-147, types))
            parts.append(f'<g class="hit-{zone}" tabindex="0"><title>{zone} · {r} reçus sur {n} tentés&#10;{detail}</title><polygon points="{polygon}" transform="{transform}" fill="{accent}" fill-opacity=".12" stroke="{accent}" stroke-width="1.5"/>')
            bar_width = 60 * r / n if n else 0
            parts.extend([map_text(x, bottom-109, f"{r}/{n}", 28, "#ffffff", 750),
                          map_text(x, bottom-89, "reçus / tentés", 12, "#d5e5e3"),
                          f'<rect x="{x-30}" y="{bottom-73}" width="60" height="4" rx="2" fill="#466165"/>',
                          f'<rect x="{x-30}" y="{bottom-73}" width="{bar_width}" height="4" rx="2" fill="{accent}"/>',
                          map_text(x, bottom-47, rate, 16, accent, 650),
                          map_text(x, bottom-13, zone, 14, "#ffffff", 650)])
            parts.append('</g>')
    parts.append('<g pointer-events="none">' + field_lines(416, 234, 53) + '</g>')
    parts.extend(overlays)
    parts.append('<style>.routes{opacity:0;pointer-events:none}' + "".join(rules) + '</style></svg>')
    return "".join(parts)


def pass_target(space, direction, x, y):
    if space == "Interligne":
        # Axe longitudinal incliné vers le centre; NE suit sa normale.
        tilt = (30 - y) / 42
        if direction == "Jeu NE":
            side = 1 if y < 30 else -1
            return x - side * 8 * tilt, y + side * 8
        length = 22 if direction == "Jeu AV" else -min(12, (x - 6) * .75)
        return x + length, y + length * tilt
    if space == "Couloir":
        dx = {"Jeu AV": 25, "Jeu NE": 0, "Jeu AR": -9}[direction]
        return x + dx, 55
    return {"Jeu AV": 88, "Jeu NE": 56, "Jeu AR": 6}[direction], y + {"Jeu AV": 6, "Jeu NE": 0, "Jeu AR": -5}[direction]


def relation_pitch(relations: pd.DataFrame, mode: str) -> go.Figure:
    fig = pitch_figure("Poste du passeur → sens de la passe", height=650)
    roles = ["DL", "DC", "MDC"]
    directions = ["Jeu AV", "Jeu NE", "Jeu AR"]
    source_points = {"DL": (13, 8), "DC": (13, 40), "MDC": (35, 24)}
    target_x = {"Jeu AV": 88, "Jeu NE": 56, "Jeu AR": 6}
    detailed = mode == "Tous les espaces détaillés"
    spaces = ["Profondeur", "Interligne", "Couloir"] if detailed else [mode]
    patterns = {"Profondeur": "solid", "Interligne": "dash", "Couloir": "dot"}
    flows = []
    for space in spaces:
        rows = relations if not detailed else relations[relations["ESPACE RELAT°"].eq(space)]
        for (role, direction), group in rows.groupby(["PROV PASSE RELAT°", "PASSE APRÈS RELAT°"]):
            if role in roles and direction in directions:
                flows.append((len(group), role, direction, space,
                              safe_count(group["PASSE FIN RELAT°"], "Passe reussie"),
                              safe_count(group["PASSE FIN RELAT°"], "Passe manquee")))
    max_volume = max((flow[0] for flow in flows), default=1)
    for total, role, direction, space, success, missed in sorted(flows):
        x0, y0 = source_points[role]
        x1, y1 = pass_target(space, direction, x0, y0)
        symbol = {"Jeu AV": "triangle-right", "Jeu NE": "diamond", "Jeu AR": "triangle-left"}[direction]
        angle = 0
        if space in ("Couloir", "Interligne"):
            symbol = "triangle-up"
            angle = math.degrees(math.atan2(x1 - x0, y1 - y0))
        rate = success / total
        width = 1.5 + 5.2 * math.sqrt(total / max_volume)
        fig.add_trace(go.Scatter(
            x=[x0, x1], y=[y0, y1], mode="lines+markers",
            line=dict(color=rate_color(rate), width=width, dash=patterns[space] if detailed else "solid"),
            marker=dict(size=[7, 12 + 5 * total / max_volume], symbol=["circle", symbol], angle=[0, angle], color=["white", rate_color(rate)], line=dict(color=rate_color(rate), width=1)),
            hovertemplate=f"{space}<br>Passeur : {role}<br>Sens : {direction.replace('Jeu ', '')}<br>Total : {total}<br>Réussies : {success}<br>Manquées : {missed}<br>Taux de réussite : {rate:.2%}<extra></extra>",
            showlegend=False,
        ))
    for role, (x, y) in source_points.items():
        fig.add_annotation(x=x, y=y + 4, text=f"<b>{role}</b>", showarrow=False, font=dict(color="white", size=12), bgcolor="rgba(57,12,23,.85)", borderpad=3)
    for direction, x in (target_x.items() if mode in ("Tous les espaces", "Profondeur") else []):
        fig.add_annotation(x=x, y=55, text=direction.replace("Jeu ", ""), showarrow=False, font=dict(color="white", size=11), bgcolor="rgba(57,12,23,.75)", borderpad=3)
    add_pitch_lines(fig)
    return fig


col1, col2 = st.columns([1, 12])

with col1:
    # Remplacez "logo_club.png" par le chemin de votre image ou une URL
    if LOGO.is_file():
        st.image(str(LOGO), width=60)

with col2:
    st.title("Rapport de match — PDJ U19N")

st.caption("Tableau de bord interactif • les couleurs et les terrains reprennent les quatre parties du rapport.")

with st.sidebar:
    st.header("Données et filtres")
    uploaded = st.file_uploader("Ajouter des fichiers de match", type=["xlsx", "csv"], accept_multiple_files=True)
    st.caption("Un onglet Excel ou un CSV par match. Un import portant le même nom de match remplace les données précédentes.")

matches = {}
sources = [(path.name, path) for path in [DEFAULT_BOOK, *sorted((APP_DIR / "matchs").glob("*"))] if path.is_file() and path.suffix.lower() in {".xlsx", ".csv"} and not path.name.startswith("~$")]
sources.extend((file.name, file) for file in uploaded)
for filename, source in sources:
    try:
        content = source.read_bytes() if isinstance(source, Path) else source.getvalue()
        imported, warnings = load_workbook(content, filename)
        matches.update(imported)
        for warning in warnings:
            st.sidebar.warning(f"{filename} · {warning}")
    except Exception as error:
        st.sidebar.error(f"{filename} · Lecture impossible ({error})")
if not matches:
    st.info("Ajoute un classeur contenant une feuille de match avec les colonnes de codage.")
    st.stop()
data = pd.concat(matches.values(), ignore_index=True)
match_names = data["MATCH"].drop_duplicates().tolist()
with st.sidebar:
    selected_matches = st.multiselect("Match(s)", match_names, default=match_names)
    st.caption(f"{len(match_names)} matchs disponibles")

filtered = data[data["MATCH"].astype(str).isin(selected_matches)].copy()
if filtered.empty:
    st.warning("Choisis au moins un match dans la barre latérale pour afficher le rapport.")
    st.stop()

press = phase_rows(filtered, "PRESS BH")
relations = relation_codes(phase_rows(filtered, "RELATION M/A"))
centres = phase_rows(filtered, "CENTRE")
cpa = phase_rows(filtered, "CPA DEF")

top = st.columns(5)
top[0].metric("Matchs sélectionnés", len(selected_matches))
top[1].metric("Pressing", len(press))
top[2].metric("Relations M/A", len(relations))
top[3].metric("Séquences centres", len(centres))
top[4].metric("CPA défensifs", len(cpa))

tab_press, tab_rel, tab_centres, tab_cpa = st.tabs(
    ["1 · Pressing", "2 · Relations M/A", "3 · Centres", "4 · CPA défensifs"]
)

with tab_press:
    left, right = st.columns([1.05, 0.95], gap="large")
    with left:
        st.subheader("Pressing haut")
        st.markdown(pressing_haut(press), unsafe_allow_html=True)
        zone_rank = press["ZONE PRESS"].value_counts().reindex([f"Z{i}" for i in range(10, 19)], fill_value=0).sort_values(ascending=False, kind="stable")
        with st.expander("Zones par nombre d’actions"):
            st.dataframe(zone_rank.rename("Actions").rename_axis("Zone").reset_index(), hide_index=True)
        st.caption("But adverse en haut · Nombre d’actions et part de toutes les séquences de pressing sélectionnées.")
    with right:
        st.subheader("Passes récupérées")
        recoveries = press.get("RECUP PRESS", pd.Series(dtype="string"))
        rec_labels = ["Récupération AV", "Récupération NE", "Récupération AR", "Perte de balle"]
        rec_values = [safe_count(recoveries, "Recup AV"), safe_count(recoveries, "Recup NE"), safe_count(recoveries, "Recup AR")]
        coded_zones = int(press.get("ZONE PRESS", pd.Series(dtype="string")).notna().sum())
        rec_values.append(max(0, coded_zones - sum(rec_values)))
        rec_df = pd.DataFrame({"Issue": rec_labels, "Actions": rec_values})
        rec_df["Part"] = rec_df["Actions"].div(max(1, len(press)))
        fig = px.bar(rec_df, x="Actions", y="Issue", orientation="h", text="Actions", color="Actions", color_continuous_scale=["#B75A6B","#AD102C"])
        fig.update_yaxes(categoryorder="total ascending")
        fig.update_xaxes(range=[0,max(1,max(rec_values))*1.22])
        fig.update_traces(textposition="outside", hovertemplate="%{y}<br>%{x} actions<extra></extra>")
        fig.update_layout(height=300, margin=dict(l=8, r=8, t=12, b=8), coloraxis_showscale=False, plot_bgcolor="white", paper_bgcolor="white", xaxis_title="Actions", yaxis_title="")
        st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
    st.markdown("### Passes reçues et création après le pressing")
    left_stats, right_stats = st.columns(2, gap="large")
    with left_stats:
        st.subheader("Passes reçues")
        recep = press.get("RECEV PRESS", pd.Series(dtype="string"))
        received_rows = [{"Direction": direction, "Passes reçues": safe_count(recep, code)} for direction, code in [("AV", "Recev AV"), ("NE", "Recev NE"), ("AR", "Recev AR")]]
        received_df = pd.DataFrame(received_rows).sort_values("Passes reçues", ascending=False, kind="stable")
        received_fig = px.bar(received_df, x="Direction", y="Passes reçues", text="Passes reçues", color="Passes reçues", color_continuous_scale=["#B75A6B","#AD102C"])
        received_fig.update_yaxes(range=[0, max(1, received_df["Passes reçues"].max()) * 1.24])
        received_fig.update_traces(cliponaxis=False, textangle=0, textposition="outside", hovertemplate="Direction %{x}<br>%{y} passes reçues<extra></extra>")
        received_fig.update_layout(height=280, margin=dict(l=8, r=8, t=10, b=8), coloraxis_showscale=False, plot_bgcolor="white", paper_bgcolor="white", yaxis_title="", xaxis_title="Direction de la passe")
        st.plotly_chart(received_fig, use_container_width=True, config={"displayModeBar": False})
    with right_stats:
        st.subheader("Créations obtenues")
        creations = press.get("CREAT° PRESS", pd.Series(dtype="string"))
        creation_df = pd.DataFrame([{"Création": label, "Actions": safe_count(creations, label)} for label in ["Danger", "Occasion"]])
        creation_fig = px.bar(creation_df, x="Actions", y="Création", orientation="h", text="Actions", color="Création", color_discrete_map={"Danger": "#303035", "Occasion": "#C74343"})
        creation_fig.update_yaxes(categoryorder="total ascending")
        creation_fig.update_xaxes(range=[0,max(1,creation_df["Actions"].max())*1.22])
        creation_fig.update_traces(textposition="outside", hovertemplate="%{y}<br>%{x} actions créées<extra></extra>")
        creation_fig.update_layout(height=280, margin=dict(l=8, r=8, t=10, b=8), showlegend=False, plot_bgcolor="white", paper_bgcolor="white", xaxis_title="Actions", yaxis_title="")
        st.plotly_chart(creation_fig, use_container_width=True, config={"displayModeBar": False})

with tab_rel:
    st.caption("Les flèches gardent le poste du passeur et le sens AV / NE / AR. Leur épaisseur indique le volume et leur couleur le taux de réussite.")
    space_values = ["Couloir", "Interligne", "Profondeur"]
    pitch_space = st.selectbox("Espace de la relation affiché sur le terrain", ["Tous les espaces"] + space_values + ["Tous les espaces détaillés"])
    relation_plot = relations if pitch_space in ("Tous les espaces", "Tous les espaces détaillés") else relations[relations["ESPACE RELAT°"].eq(pitch_space)]
    rleft, rright = st.columns([1.05, 0.75], gap="large")
    with rleft:
        st.plotly_chart(relation_pitch(relation_plot, pitch_space), use_container_width=True, config={"displayModeBar": False})
        if pitch_space == "Tous les espaces détaillés":
            st.caption("Trait plein · Profondeur　– – Interligne　··· Couloir")
        if pitch_space in ("Couloir", "Tous les espaces détaillés"):
            st.caption("La touche du haut représente les deux couloirs, le côté réel étant inconnu.")
        st.caption("Flèches schématiques : le poste receveur et les coordonnées exactes ne sont pas codés.")
    with rright:
        st.subheader("Espaces codés")
        space_summary = pd.DataFrame([{"Espace": space, "Passes": safe_count(relations.get("ESPACE RELAT°"), space)} for space in space_values])
        space_chart = px.bar(space_summary, x="Passes", y="Espace", orientation="h", text="Passes", color="Espace", color_discrete_map={"Couloir": "#BD1935", "Interligne": "#747179", "Profondeur": "#303035"})
        space_chart.update_traces(textposition="outside", hovertemplate="%{y}<br>%{x} relations<extra></extra>")
        space_chart.update_layout(height=300, margin=dict(l=8, r=8, t=8, b=8), showlegend=False, plot_bgcolor="white", paper_bgcolor="white", xaxis_title="Relations M/A", yaxis_title="")
        st.plotly_chart(space_chart, use_container_width=True, config={"displayModeBar": False})
        if pitch_space in ("Tous les espaces", "Tous les espaces détaillés"):
            st.info("Le côté gauche/droit du couloir n’est pas précisé dans le codage.")
        else:
            st.metric(f"Relations en {pitch_space.lower()}", len(relation_plot))

    st.markdown("### Passes jouées après la relation M/A")
    st.caption("Cette lecture est séparée du terrain : elle détaille le sens de la passe et si elle est réussie ou manquée.")
    pass_filter_col, role_filter_col, direction_filter_col = st.columns(3)
    after_spaces = space_values + (["Non renseigné"] if relations["ESPACE RELAT°"].isna().any() else [])
    with pass_filter_col:
        selected_spaces = st.multiselect("Espace(s) de la relation", after_spaces, default=after_spaces, key="relation_after_spaces")
    filter_relations = relations.fillna({"PROV PASSE RELAT°": "Non renseigné", "ESPACE RELAT°": "Non renseigné"})
    role_values = sorted(filter_relations["PROV PASSE RELAT°"].dropna().astype(str).unique().tolist())
    with role_filter_col:
        selected_roles = st.multiselect("Poste du passeur", role_values, default=role_values, key="relation_after_roles")
    with direction_filter_col:
        selected_directions = st.multiselect("Sens de la passe", PASS_DIRECTIONS, default=PASS_DIRECTIONS)
    rel_selection = filter_relations[
        filter_relations["ESPACE RELAT°"].isin(selected_spaces)
        & filter_relations["PROV PASSE RELAT°"].isin(selected_roles)
        & filter_relations["PASSE APRÈS RELAT°"].isin(selected_directions)
    ]
    direction_rows = []
    for direction in selected_directions:
        subset = rel_selection[rel_selection["PASSE APRÈS RELAT°"].eq(direction)]
        direction_rows.append({"Direction": direction.replace("Jeu ", ""), "Réussies": safe_count(subset.get("PASSE FIN RELAT°"), "Passe reussie"), "Manquées": safe_count(subset.get("PASSE FIN RELAT°"), "Passe manquee")})
    if not rel_selection.empty:
        direction_long = pd.DataFrame(direction_rows).melt(id_vars=["Direction"], value_vars=["Réussies", "Manquées"], var_name="Résultat", value_name="Passes")
        after_fig = px.bar(direction_long, x="Direction", y="Passes", color="Résultat", barmode="stack", color_discrete_map={"Réussies": "#BE1635", "Manquées": "#343036"}, text_auto=True)
        after_fig.update_layout(height=340, margin=dict(l=8, r=8, t=12, b=8), plot_bgcolor="white", paper_bgcolor="white", xaxis_title="Sens de la passe après M/A", yaxis_title="Passes")
        st.plotly_chart(after_fig, use_container_width=True, config={"displayModeBar": False})
        result_col = rel_selection["PASSE FIN RELAT°"]
        success_rate = safe_count(result_col, "Passe reussie") / len(rel_selection)
        st.metric("Taux de réussite de la sélection", f"{success_rate:.2%}", f"{len(rel_selection)} passes")
    else:
        st.info("Aucune passe ne correspond à ces filtres.")

with tab_centres:
    center_attempts = centres[centres.get("TAKE CENTRE", pd.Series(index=centres.index, dtype="string")).eq("Centre")].copy()
    received_col = center_attempts.get("RECEP CENTRE", pd.Series(index=center_attempts.index, dtype="string"))
    goals_col = center_attempts.get("BUT CENTRE", pd.Series(index=center_attempts.index, dtype="string"))
    center_metrics = st.columns(4)
    center_metrics[0].metric("Centres tentés", len(center_attempts))
    center_metrics[1].metric("Centres reçus", safe_count(received_col, "Centre recu"))
    center_metrics[2].metric("Buts", safe_count(goals_col, "BUT"))
    center_metrics[3].metric("Pas centré", safe_count(centres.get("TAKE CENTRE"), "Pas centre"))
    st.subheader("Centres par zone offensive")
    st.caption("Survole une zone pour afficher les trajectoires types. Blanc · au sol. Rouge · aérien ou piqué. L’épaisseur indique le nombre de centres.")
    st.markdown(centres_offensifs(center_attempts), unsafe_allow_html=True)
    st.caption("But adverse en haut · G à gauche, D à droite · Le pourcentage indique la part des centres tentés qui ont été reçus.")
    with st.container():
        st.subheader("Types de centre par couloir")
        type_col = center_attempts.get("TYPE CENTRE", pd.Series(index=center_attempts.index, dtype="string"))
        received = received_col.eq("Centre recu").fillna(False)
        sides = center_attempts["ZONE CENTRE"].astype("string").str[-1].map({"G": "Gauche", "D": "Droit"})
        type_frame = pd.DataFrame({"Type": type_col, "Reçu": received, "Couloir": sides, "But": goals_col.eq("BUT").fillna(False)})
        type_frame = type_frame.dropna(subset=["Type"])
        type_frame["Zone"] = center_attempts["ZONE CENTRE"]
        family_names = {"sol": "Sol", "aerien": "Aérien", "aérien": "Aérien", "pique": "Aérien", "piqué": "Aérien"}
        families = type_frame["Type"].str.lower().str.split().str[0].map(family_names).fillna("Autres") if len(type_frame) else pd.Series(index=type_frame.index, dtype="string")
        family = st.selectbox("Famille de centre", ["Toutes les familles", *sorted(families.unique())])
        if family != "Toutes les familles":
            type_frame = type_frame.loc[families.eq(family)]
        if type_frame.empty:
            st.info("Aucun type de centre n’est renseigné pour cette sélection.")
        else:
            summary = type_frame.groupby(["Type", "Couloir"], as_index=False).agg(Tentés=("Type", "size"), Reçus=("Reçu", "sum"), Buts=("But", "sum"))
            summary["Taux de réception"] = summary["Reçus"] / summary["Tentés"]
            chart = px.bar(summary, x="Tentés", y="Type", orientation="h", color="Couloir", barmode="group", text="Tentés", color_discrete_map={"Gauche": "#BD1935", "Droit": "#303035"}, hover_data={"Tentés": True, "Reçus": True, "Taux de réception": ":.2%", "Buts": True})
            chart.update_layout(height=480, margin=dict(l=16, r=52, t=8, b=8), plot_bgcolor="white", paper_bgcolor="white", xaxis_title="Centres tentés", yaxis_title="", legend_title="Couloir")
            chart.update_traces(textangle=0, textposition="outside", cliponaxis=False)
            chart.update_yaxes(tickangle=0, automargin=True)
            chart.update_xaxes(tickangle=0, range=[0, summary["Tentés"].max()*1.15+1])
            st.plotly_chart(chart, use_container_width=True, config={"displayModeBar": False})
            st.subheader("Types de centre à l’origine des buts")
            by_zone = type_frame.groupby(["Type", "Couloir", "Zone"], as_index=False).agg(Tentés=("Type","size"), Reçus=("Reçu","sum"), Buts=("But","sum"))
            goals_summary = by_zone.loc[by_zone["Buts"].gt(0)].copy()
            goals_summary["Type et zone"] = goals_summary["Type"] + " · " + goals_summary["Zone"]
            if goals_summary.empty:
                st.info("Aucun but n’est codé pour cette sélection.")
            else:
                goals_chart = px.bar(goals_summary, x="Buts", y="Type et zone", orientation="h", color="Couloir", barmode="group", text="Buts", color_discrete_map={"Gauche": "#BD1935", "Droit": "#303035"}, hover_data={"Tentés": True, "Reçus": True, "Buts": True})
                goals_chart.update_layout(height=340, margin=dict(l=8, r=8, t=8, b=8), plot_bgcolor="white", paper_bgcolor="white", xaxis_title="Buts", yaxis_title="", legend_title="Couloir")
                st.plotly_chart(goals_chart, use_container_width=True, config={"displayModeBar": False})

with tab_cpa:
    cpa_total = len(cpa)
    balls = cpa.get("BALL TOUCHE CPA DEF", pd.Series(index=cpa.index, dtype="string"))
    actions = cpa.get("ACTION SUBIS CPA DEF", pd.Series(index=cpa.index, dtype="string"))
    against = cpa.get("BUT CONTRE CPA DEF", pd.Series(index=cpa.index, dtype="string"))
    known_codes = ["1er ballon", "2nd ballon", "ball out"]
    coded = sum(safe_count(balls, code) for code in known_codes)
    outcomes = [
        ("1er ballon", safe_count(balls, "1er ballon")),
        ("2e ballon", safe_count(balls, "2nd ballon")),
        ("Sortant", safe_count(balls, "ball out")),
        ("Adversaires", max(0, cpa_total - coded)),
    ]
    cpa_metrics = st.columns(4)
    for col, (label, value) in zip(cpa_metrics, outcomes):
        col.metric(label, value, f"{value / cpa_total:.2%} du total" if cpa_total else "0% du total")
    st.subheader("Issues des ballons")
    outcome_df = pd.DataFrame(outcomes, columns=["Issue", "CPA"])
    chart = px.bar(outcome_df, x="CPA", y="Issue", orientation="h", text="CPA", color="Issue", color_discrete_sequence=["#C5213D", "#873449", "#303035", "#989599"])
    order = st.selectbox("Ordre des issues", ["Plus fréquentes en premier", "Ordre des catégories"])
    ordered = outcome_df.sort_values("CPA", ascending=False, kind="stable") if order.startswith("Plus") else outcome_df
    chart.update_yaxes(categoryorder="array", categoryarray=ordered["Issue"].tolist()[::-1])
    chart.update_xaxes(range=[0, max(1, outcome_df["CPA"].max()) * 1.22])
    chart.update_traces(textposition="outside", hovertemplate="%{y}<br>%{x} CPA<extra></extra>")
    chart.update_layout(height=340, margin=dict(l=8, r=8, t=12, b=8), showlegend=False, plot_bgcolor="white", paper_bgcolor="white", xaxis_title="CPA", yaxis_title="")
    st.plotly_chart(chart, use_container_width=True, config={"displayModeBar": False})
    k1, k2, k3 = st.columns(3)
    k1.metric("Tirs concédés", safe_count(actions, "Tir concede"))
    k2.metric("Buts concédés", safe_count(against, "But concede"))
    k3.metric("Combinaisons adverses", safe_count(actions, "Gestion combi adv"))

st.markdown("---")
st.caption("Source des graphiques · Onglets individuels des matchs sélectionnés.")
