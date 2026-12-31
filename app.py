import io
import os
import random
import re
import warnings
from datetime import date, datetime, timedelta

import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
import pandas as pd
import streamlit as st
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfbase.ttfonts import TTFont

warnings.filterwarnings("ignore")

st.set_page_config(page_title="Nagy Dűr – Anyakártya & Elemző Eszközök", layout="wide")


# ==============================================================================
# 1–2. MODUL: PDF SEGÉDFÜGGVÉNYEK
# ==============================================================================
def get_fonts():
    """Ékezethelyes DejaVuSans betűtípus regisztrálása (Streamlit Cloud / Linux), fallback Helvetica."""
    reg_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans.ttf",
    ]
    bold_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf",
    ]
    reg_font = "Helvetica"
    bold_font = "Helvetica-Bold"
    unicode_ok = False

    for p in reg_paths:
        if os.path.exists(p):
            try:
                if "DejaVuSans" not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont("DejaVuSans", p))
                reg_font = "DejaVuSans"
                unicode_ok = True
            except Exception:
                pass
            break

    for p in bold_paths:
        if os.path.exists(p):
            try:
                if "DejaVuSans-Bold" not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", p))
                bold_font = "DejaVuSans-Bold"
            except Exception:
                pass
            break

    return reg_font, bold_font, unicode_ok


def safe_text(text: str, unicode_ok: bool) -> str:
    if unicode_ok:
        return text
    return (
        text.replace("ő", "o").replace("Ő", "O")
        .replace("ű", "u").replace("Ű", "U")
    )


def natural_sort_key(text: str):
    """Számokat számszerűen, szöveget betűrendben rendez (pl. 4923 < 10340)."""
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", text.strip())]


def parse_sow_card(text: str):
    """Cloudfarms anyakártya oldalról kiolvassa a koca nevét, paritást, élveszületéseket és szoptatási napokat."""
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    sow_name = lines[0] if lines else ""

    in_table = False
    cycles = {}  # cyc_num -> {"farrow_date": date, "liveborn": int, "wean_dates": [date]}

    for line in lines:
        if line.startswith("# Termékenyített"):
            in_table = True
            continue
        if in_table:
            if "Átlag" in line:
                break
            m = re.match(r"^(\d+)\s+(.*)$", line)
            if not m:
                continue
            cyc = int(m.group(1))
            rest = m.group(2)

            date_matches = list(re.finditer(r"(\[\s*\]\s*)?(\d{4}-\d{2}-\d{2})", rest))
            if not date_matches:
                continue

            # Fialásos sor: legalább 2 dátum, és a 2. nem '[' várható dátum
            if len(date_matches) >= 2 and not date_matches[1].group(1):
                farrow_dt = datetime.strptime(date_matches[1].group(2), "%Y-%m-%d").date()
                after_farrow = rest[date_matches[1].end():]
                m_live = re.search(r"(\d+)", after_farrow)
                liveborn = int(m_live.group(1)) if m_live else None

                if cyc not in cycles:
                    cycles[cyc] = {"farrow_date": farrow_dt, "liveborn": liveborn, "wean_dates": []}
                else:
                    cycles[cyc]["farrow_date"] = farrow_dt
                    cycles[cyc]["liveborn"] = liveborn

                if len(date_matches) >= 3 and not date_matches[2].group(1):
                    wean_dt = datetime.strptime(date_matches[2].group(2), "%Y-%m-%d").date()
                    cycles[cyc]["wean_dates"].append(wean_dt)

            # Folytatósor (pl. dajkakoca 2. választása): 1 dátum egy már fialt ciklusban
            elif len(date_matches) == 1 and not date_matches[0].group(1):
                if cyc in cycles and cycles[cyc]["farrow_date"] is not None:
                    wean_dt = datetime.strptime(date_matches[0].group(2), "%Y-%m-%d").date()
                    if wean_dt >= cycles[cyc]["farrow_date"]:
                        cycles[cyc]["wean_dates"].append(wean_dt)

    sorted_cycs = sorted(cycles.keys())
    parity = len(sorted_cycs)
    liveborn_list = [cycles[c]["liveborn"] for c in sorted_cycs if cycles[c]["liveborn"] is not None]
    avg_liveborn = round(sum(liveborn_list) / len(liveborn_list), 1) if liveborn_list else 0.0
    last_farrow = cycles[sorted_cycs[-1]]["farrow_date"] if sorted_cycs else None
    last_wean = (
        max(cycles[sorted_cycs[-1]]["wean_dates"])
        if (sorted_cycs and cycles[sorted_cycs[-1]]["wean_dates"])
        else None
    )
    lactation_days = (last_wean - last_farrow).days if (last_farrow and last_wean) else None

    return {
        "koca_neve": sow_name,
        "paritas": parity,
        "elveszuletesek": liveborn_list,
        "atlag_elo": avg_liveborn,
        "utolso_fialas": last_farrow,
        "utolso_valasztas": last_wean,
        "szoptatasi_nap": lactation_days,
    }


def evaluate_culling(parity: int, liveborn_list: list):
    """Selejtezési logika paritás, alomszám, egyszeri dip-védelem és valódi trend alapján."""
    if parity == 0 or not liveborn_list:
        return False, ""

    avg_all = sum(liveborn_list) / len(liveborn_list)
    last_live = liveborn_list[-1]

    # 1. 8. ellés felett (9. ellésbe lépő) -> automatikus selejt, kivéve erős átlag + utolsó ellés
    if parity >= 8:
        if avg_all > 19.5 and last_live >= 17:
            return False, ""
        return True, f"Paritás: {parity} (átlag: {avg_all:.1f}, utolsó: {last_live})"

    # 2. Első ellésű: 10 alatti élveszületés
    if parity == 1:
        if last_live < 10:
            return True, f"1. ellés gyenge ({last_live} élő < 10)"
        return False, ""

    # 3. Második ellésű: 15 alatti élveszületés (egyszeri dip-védelem erős 1. ellésnél)
    if parity == 2:
        if last_live < 15:
            if liveborn_list[0] >= 18 and last_live >= 12:
                return False, ""
            return True, f"2. ellés gyenge ({last_live} élő < 15)"
        return False, ""

    # 4. 3–7. paritás:
    # Két jó ellés után egy egyszeri dip belefér (ha nem extrém alacsony)
    two_good_before = len(liveborn_list) >= 3 and liveborn_list[-2] >= 16 and liveborn_list[-3] >= 16
    if two_good_before and last_live >= 10:
        return False, ""

    prev_list = liveborn_list[:-1]
    prev_avg = sum(prev_list) / len(prev_list)

    # Erős visszaesés az utolsó ellésben
    if last_live < 12:
        if parity <= 6 and prev_avg >= 16.5 and prev_list[-1] >= 15:
            return False, ""  # Egyszeri dip-védelem
        return True, f"Alacsony utolsó alom ({last_live} élő, átlag: {avg_all:.1f})"

    # Valódi csökkenő trend (utolsó 3 ellés: mindkét lépésben >=2 esés, középső <17, utolsó <15)
    if len(liveborn_list) >= 3:
        last3 = liveborn_list[-3:]
        if (
            last3[0] - last3[1] >= 2
            and last3[1] - last3[2] >= 2
            and last3[1] < 17
            and last_live < 15
        ):
            return True, f"Csökkenő trend ({last3[0]}→{last3[1]}→{last3[2]} élő)"

    return False, ""


def create_outlined_d_overlay(
    page_width: float,
    page_height: float,
    gray: float = 0.55,
    line_width: float = 4.0,
) -> PdfReader:
    """Tintatakarékos, szürkés, keretes nagy 'D' az oldal alsó 30%-ába."""
    packet = io.BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_width, page_height))

    bottom_zone_h = page_height * 0.30
    font_name = "Helvetica-Bold"
    font_size = (bottom_zone_h * 0.82) / 0.72
    cap_height = font_size * 0.72

    char = "D"
    char_w = stringWidth(char, font_name, font_size)
    x = (page_width - char_w) / 2.0
    y = (bottom_zone_h - cap_height) / 2.0 + 12.0

    c.setStrokeColorRGB(gray, gray, gray)
    c.setLineWidth(line_width)

    text_obj = c.beginText(x, y)
    text_obj.setFont(font_name, font_size)
    text_obj.setTextRenderMode(1)  # Csak körvonal
    text_obj.textOut(char)
    c.drawText(text_obj)

    c.save()
    packet.seek(0)
    return PdfReader(packet)


def create_weaning_overlay(
    page_width: float,
    page_height: float,
    square_color: str | None,
    cull_flag: bool,
    cull_reason: str,
) -> PdfReader:
    """
    Választás nyomtatása jelölések:
    - square_color: 'red' (<=7 nap) vagy 'blue' (8-14 nap) 4x területű (2x oldalhosszú),
      sráfolt (45 fokban vonalkázott), középhalvány négyzet az alsó 10%-os S-sáv felett
    - cull_flag: kicsi 'S' betű + indoklás az alsó 10%-ban
    """
    packet = io.BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_width, page_height))
    reg_font, bold_font, unicode_ok = get_fonts()

    if square_color in ("red", "blue"):
        old_sq_size = (page_height * 0.18) * 0.85
        sq_size = old_sq_size * 2.0  # 2x oldalhossz = 4x terület
        x_sq = (page_width - sq_size) / 2.0
        y_sq = page_height * 0.11  # Az alsó 10%-os S-sáv felett indul (~92 pt)

        if square_color == "red":
            hatch_rgb = (0.88, 0.42, 0.42)
            border_rgb = (0.80, 0.28, 0.28)
        else:
            hatch_rgb = (0.42, 0.65, 0.90)
            border_rgb = (0.25, 0.48, 0.80)

        c.saveState()
        clip = c.beginPath()
        clip.rect(x_sq, y_sq, sq_size, sq_size)
        c.clipPath(clip, stroke=0, fill=0)

        c.setStrokeColorRGB(*hatch_rgb)
        c.setLineWidth(2.5)
        step = 14.0
        offset = -sq_size
        while offset <= sq_size * 2:
            c.line(x_sq + offset, y_sq, x_sq + offset + sq_size, y_sq + sq_size)
            offset += step
        c.restoreState()

        c.setStrokeColorRGB(*border_rgb)
        c.setLineWidth(3.0)
        c.rect(x_sq, y_sq, sq_size, sq_size, stroke=1, fill=0)

    if cull_flag:
        y_base = page_height * 0.045
        x_left = 40.0

        c.setFillColorRGB(0.25, 0.25, 0.25)
        c.setStrokeColorRGB(0.25, 0.25, 0.25)
        c.setFont(bold_font, 28)
        c.drawString(x_left, y_base, "S")

        reason_txt = safe_text(f"Selejtezés javasolt – {cull_reason}", unicode_ok)
        c.setFont(reg_font, 11)
        c.drawString(x_left + 30.0, y_base + 7.0, reason_txt)

    c.save()
    packet.seek(0)
    return PdfReader(packet)


@st.cache_data(show_spinner="PDF elemzése...")
def analyze_pdf(file_bytes: bytes):
    reader = PdfReader(io.BytesIO(file_bytes))
    records = []
    for idx, page in enumerate(reader.pages):
        txt = page.extract_text() or ""
        info = parse_sow_card(txt)
        info["eredeti_oldal"] = idx + 1
        info["page_idx"] = idx
        records.append(info)
    return records


def build_multheti_pdf(file_bytes: bytes, records: list, gray: float, line_width: float) -> bytes:
    reader = PdfReader(io.BytesIO(file_bytes))
    writer = PdfWriter()
    overlay_cache = {}

    for rec in records:
        added_page = writer.add_page(reader.pages[rec["page_idx"]])
        if rec["jeloles_d"]:
            w = float(added_page.mediabox.width)
            h = float(added_page.mediabox.height)
            key = (round(w, 1), round(h, 1))
            if key not in overlay_cache:
                overlay_cache[key] = create_outlined_d_overlay(w, h, gray=gray, line_width=line_width)
            added_page.merge_page(overlay_cache[key].pages[0])

    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


def build_valasztas_pdf(file_bytes: bytes, records: list) -> bytes:
    reader = PdfReader(io.BytesIO(file_bytes))
    writer = PdfWriter()

    for rec in records:
        added_page = writer.add_page(reader.pages[rec["page_idx"]])
        if rec["negyzet"] or rec["selejt"]:
            w = float(added_page.mediabox.width)
            h = float(added_page.mediabox.height)
            overlay = create_weaning_overlay(
                w, h,
                square_color=rec["negyzet"],
                cull_flag=rec["selejt"],
                cull_reason=rec["selejt_indok"],
            )
            added_page.merge_page(overlay.pages[0])

    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


# ==============================================================================
# 3. MODUL: VÁLASZTÁSI JELENTÉS (EXCEL) SEGÉDFÜGGVÉNYEK
# ==============================================================================
def process_weaning_report_data(
    df: pd.DataFrame,
    weaning_date: date,
    cap_over_33: bool = True,
    seed: int | None = None,
) -> tuple[pd.DataFrame, dict]:
    if seed is not None:
        random.seed(seed)

    sow_col = "Koca neve"
    farr_col = (
        "Last farrowing (Day)"
        if "Last farrowing (Day)" in df.columns
        else "Last farrowing"
    )

    if sow_col not in df.columns or farr_col not in df.columns:
        raise ValueError(
            f"Hiányzó oszlop(ok) a forrásfájlban! Szükséges: '{sow_col}' és '{farr_col}'."
        )

    work = df[[sow_col, farr_col]].dropna(subset=[sow_col, farr_col]).copy()
    work["orig_farrowing"] = pd.to_datetime(work[farr_col]).dt.date
    work["orig_dni"] = work["orig_farrowing"].apply(
        lambda d: (weaning_date - d).days + 1
    )

    total_rows = len(work)
    removed_count = int((work["orig_dni"] < 14).sum())
    work = work[work["orig_dni"] >= 14].copy()

    adjusted_under_30 = 0
    adjusted_over_33 = 0
    final_farrowing = []

    for _, row in work.iterrows():
        dni = row["orig_dni"]
        orig_f = row["orig_farrowing"]

        if dni < 30:
            target_dni = random.randint(30, 33)
            new_f = weaning_date - timedelta(days=target_dni - 1)
            adjusted_under_30 += 1
        elif cap_over_33 and dni > 33:
            target_dni = random.randint(30, 33)
            new_f = weaning_date - timedelta(days=target_dni - 1)
            adjusted_over_33 += 1
        else:
            new_f = orig_f

        final_farrowing.append(new_f)

    work["Dátum oprasnenia"] = final_farrowing
    work["Dátum naskladnenia"] = work["Dátum oprasnenia"].apply(
        lambda d: d - timedelta(days=7)
    )
    work["Číslo prasnice"] = work[sow_col].astype(str).str.strip()
    work["Dátum odstavu ciciakov"] = weaning_date
    work["Dni"] = work["Dátum oprasnenia"].apply(
        lambda d: (weaning_date - d).days + 1
    )

    result_df = work[
        [
            "Dátum naskladnenia",
            "Číslo prasnice",
            "Dátum oprasnenia",
            "Dátum odstavu ciciakov",
            "Dni",
        ]
    ].reset_index(drop=True)

    stats = {
        "total": total_rows,
        "removed": removed_count,
        "adjusted_under_30": adjusted_under_30,
        "adjusted_over_33": adjusted_over_33,
        "final_count": len(result_df),
        "avg_dni": round(result_df["Dni"].mean(), 2) if len(result_df) > 0 else 0,
    }
    return result_df, stats


def build_weaning_report_excel(result_df: pd.DataFrame, weaning_date: date) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    font_regular = Font(name="Calibri", size=12, bold=False)
    font_bold = Font(name="Calibri", size=12, bold=True)

    thin = Side(border_style="thin", color="000000")
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)

    align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_center = Alignment(horizontal="center")

    date_fmt = "mm-dd-yy"

    ws["A1"] = "Hlásenie o odstave ciciakov"
    ws["A3"] = "Dan-Slovakia Agrar, a.s. Nový Dvor"
    ws["A4"] = "Farma: Nagy Dűr"
    ws["A5"] = "Číslo farmy: 317049"
    ws["A7"] = "Priemerný odstav ciciakov:"

    for coord in ["A1", "A3", "A4", "A5", "A7"]:
        ws[coord].font = font_regular

    ws["D7"] = datetime(weaning_date.year, weaning_date.month, weaning_date.day)
    ws["D7"].font = font_regular
    ws["D7"].number_format = date_fmt
    ws["D7"].border = border_thin

    last_row = 9 + len(result_df)
    ws["E7"] = f"=AVERAGE(E10:E{last_row})" if len(result_df) > 0 else 0
    ws["E7"].font = font_regular
    ws["E7"].number_format = "0"

    headers = [
        "Dátum naskladnenia",
        "Číslo prasnice",
        "Dátum oprasnenia",
        "Dátum odstavu ciciakov",
        "Dni",
    ]
    ws.row_dimensions[9].height = 36.0
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=9, column=col_idx, value=text)
        cell.font = font_bold
        cell.alignment = align_header
        cell.border = border_thin

    for i, row in result_df.iterrows():
        r = 10 + i

        c_a = ws.cell(
            row=r,
            column=1,
            value=datetime(
                row["Dátum naskladnenia"].year,
                row["Dátum naskladnenia"].month,
                row["Dátum naskladnenia"].day,
            ),
        )
        c_a.font = font_regular
        c_a.number_format = date_fmt
        c_a.alignment = align_center
        c_a.border = border_thin

        c_b = ws.cell(row=r, column=2, value=str(row["Číslo prasnice"]))
        c_b.font = font_regular
        c_b.number_format = "@"
        c_b.border = border_thin

        c_c = ws.cell(
            row=r,
            column=3,
            value=datetime(
                row["Dátum oprasnenia"].year,
                row["Dátum oprasnenia"].month,
                row["Dátum oprasnenia"].day,
            ),
        )
        c_c.font = font_regular
        c_c.number_format = date_fmt
        c_c.border = border_thin

        c_d = ws.cell(
            row=r,
            column=4,
            value=datetime(
                row["Dátum odstavu ciciakov"].year,
                row["Dátum odstavu ciciakov"].month,
                row["Dátum odstavu ciciakov"].day,
            ),
        )
        c_d.font = font_regular
        c_d.number_format = date_fmt
        c_d.border = border_thin

        c_e = ws.cell(row=r, column=5, value=f"=SUM(D{r}-C{r})+1")
        c_e.font = font_regular
        c_e.number_format = "0"
        c_e.alignment = align_center
        c_e.border = border_thin

    col_widths = {
        "A": 12.375,
        "B": 9.875,
        "C": 18.25,
        "D": 15.125,
        "E": 6.625,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


# ==============================================================================
# 4. MODUL: ELLÉSELEMZŐ (FARROWING ANALYZER) SEGÉDFÜGGVÉNYEK
# ==============================================================================
def load_farrowing_data(file):
    try:
        if file.name.endswith(".csv"):
            try:
                df = pd.read_csv(file, sep=None, engine="python")
            except Exception:
                file.seek(0)
                df = pd.read_csv(file, sep=";")
        else:
            df = pd.read_excel(file)

        if len(df.columns) > 0 and str(df.columns[0]).startswith("Unnamed"):
            df = df.iloc[:, 1:]

        df.columns = [str(c).strip() for c in df.columns]

        date_col = next((c for c in df.columns if "date" in c.lower() or "dátum" in c.lower()), None)
        if date_col:
            df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
            df["Farrow_Week"] = df[date_col].dt.isocalendar().week
            days_hu = {0: "Hétfő", 1: "Kedd", 2: "Szerda", 3: "Csütörtök", 4: "Péntek", 5: "Szombat", 6: "Vasárnap"}
            df["Day_Name"] = df[date_col].dt.dayofweek.map(days_hu)
            df["Day_Num"] = df[date_col].dt.dayofweek
        else:
            week_col = next((c for c in df.columns if "week" in c.lower() or "hét" in c.lower()), None)
            if week_col:
                df["Farrow_Week"] = df[week_col]

        mapping = {
            "Sow name": ["Sow name", "Koca", "Anya", "Sow"],
            "Parity": ["Parity", "Fialás", "Ellés", "Sorszám"],
            "Breed": ["Breed", "Fajta", "Genetika"],
            "Inseminator": ["Inseminator Name", "Inszemináló", "Rakó"],
            "Semen": ["Semen batches", "Semen", "Mag", "Termékenyítőanyag", "Batch"],
            "Ins_Week": ["Group", "Insemination Week", "Rakás hete", "Inszeminálás hete"],
            "Liveborn": ["Liveborn", "Élve", "Live"],
            "Stillborn": ["Stillborn", "Halva", "Still"],
            "Totalborn": ["Totalborn", "Összesen"],
        }

        new_cols = {}
        for target, alternatives in mapping.items():
            for alt in alternatives:
                match = [c for c in df.columns if c.lower() == alt.lower()]
                if match:
                    new_cols[match[0]] = target
                    break

        df = df.rename(columns=new_cols)

        if "Ins_Week" not in df.columns and date_col:
            df["Ins_Week"] = (df[date_col] - pd.Timedelta(days=115)).dt.isocalendar().week

        return df
    except Exception:
        return None


def export_figs_to_pdf(figs):
    buf = io.BytesIO()
    with PdfPages(buf) as pdf:
        for fig in figs:
            fig.set_size_inches(11.69, 8.27)
            pdf.savefig(fig, orientation="landscape", bbox_inches="tight")
    buf.seek(0)
    return buf


def force_text_on_bars(ax, bars, is_percent=False, color="black"):
    for bar in bars:
        height = bar.get_height()
        if height > 0.05:
            label = f"{height:.1f}%" if is_percent else f"{height:.1f}"
            ax.text(
                bar.get_x() + bar.get_width() / 2.0,
                height,
                label,
                ha="center",
                va="bottom",
                color=color,
                fontweight="bold",
                fontsize=12,
            )


def force_text_with_counts(ax, x_data, y_data, counts, color, position="top"):
    for x, y, c in zip(x_data, y_data, counts):
        if pd.notnull(y) and c > 0:
            label = f"{y:.1f}\n({int(c)})"
            xytext = (0, 15) if position == "top" else (0, -35)
            va = "bottom" if position == "top" else "top"
            ax.annotate(
                label,
                (x, y),
                textcoords="offset points",
                xytext=xytext,
                ha="center",
                va=va,
                color=color,
                fontweight="bold",
                fontsize=12,
                bbox=dict(facecolor="white", alpha=0.8, edgecolor="none", pad=0.3),
            )


# ==============================================================================
# OLDALSÁV: PROGRAMVÁLASZTÓ
# ==============================================================================
st.sidebar.title("Programok")
program = st.sidebar.radio(
    "Válassz modult:",
    [
        "Múltheti inszeminálások",
        "Választás nyomtatása",
        "Választási jelentés",
        "Elléselemző",
    ],
)

# ==============================================================================
# 1. PROGRAM: MÚLTHETI INSZEMINÁLÁSOK (PDF)
# ==============================================================================
if program == "Múltheti inszeminálások":
    st.title("Anyakártya PDF – Múltheti inszeminálások")
    uploaded_file = st.file_uploader(
        "Töltsd fel a Cloudfarms anyakártya PDF-et",
        type=["pdf"],
        key="pdf_multheti",
    )

    if uploaded_file:
        pdf_bytes = uploaded_file.getvalue()
        raw_records = analyze_pdf(pdf_bytes)

        col1, col2 = st.columns(2)
        with col1:
            gray_val = st.slider(
                "D betű szürkesége (0 = fekete, 0.8 = világosszürke)",
                min_value=0.1,
                max_value=0.85,
                value=0.55,
                step=0.05,
            )
        with col2:
            line_w = st.slider(
                "D betű körvonal vastagsága (pt)",
                min_value=1.5,
                max_value=8.0,
                value=4.0,
                step=0.5,
            )

        sorted_records = []
        for r in raw_records:
            item = dict(r)
            item["csoport"] = 0 if item["paritas"] == 0 else 1
            item["jeloles_d"] = item["paritas"] in (1, 2)
            sorted_records.append(item)

        sorted_records.sort(key=lambda r: (r["csoport"], natural_sort_key(r["koca_neve"])))

        cnt_0 = sum(1 for r in sorted_records if r["paritas"] == 0)
        cnt_d = sum(1 for r in sorted_records if r["jeloles_d"])
        cnt_3p = sum(1 for r in sorted_records if r["paritas"] >= 3)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Összes kártya", len(sorted_records))
        m2.metric("0 paritás (elején)", cnt_0)
        m3.metric("1–2 paritás (D jelölt)", cnt_d)
        m4.metric("3+ paritás", cnt_3p)

        with st.expander("Új nyomtatási sorrend előnézete"):
            df_preview = pd.DataFrame([
                {
                    "Új oldal": i + 1,
                    "Koca neve": r["koca_neve"],
                    "Paritás": r["paritas"],
                    "D jelölés": "D" if r["jeloles_d"] else "",
                    "Eredeti oldal": r["eredeti_oldal"],
                }
                for i, r in enumerate(sorted_records)
            ])
            st.dataframe(df_preview, use_container_width=True, hide_index=True)

        if st.button("Kész PDF generálása", type="primary"):
            with st.spinner("PDF összeállítása és D jelölések ráhelyezése..."):
                result_pdf = build_multheti_pdf(pdf_bytes, sorted_records, gray=gray_val, line_width=line_w)

            base_name = uploaded_file.name.rsplit(".", 1)[0]
            st.success("A nyomtatásra kész PDF elkészült.")
            st.download_button(
                label="Rendezett PDF letöltése",
                data=result_pdf,
                file_name=f"{base_name}_multheti_rendezett.pdf",
                mime="application/pdf",
            )

# ==============================================================================
# 2. PROGRAM: VÁLASZTÁS NYOMTATÁSA (PDF)
# ==============================================================================
elif program == "Választás nyomtatása":
    st.title("Anyakártya PDF – Választás nyomtatása")
    uploaded_file = st.file_uploader(
        "Töltsd fel a Cloudfarms anyakártya PDF-et",
        type=["pdf"],
        key="pdf_valasztas",
    )

    if uploaded_file:
        pdf_bytes = uploaded_file.getvalue()
        raw_records = analyze_pdf(pdf_bytes)

        sorted_records = []
        for r in raw_records:
            item = dict(r)
            cull_flag, cull_reason = evaluate_culling(item["paritas"], item["elveszuletesek"])
            item["selejt"] = cull_flag
            item["selejt_indok"] = cull_reason

            days = item["szoptatasi_nap"]
            if days is not None and 0 <= days <= 7:
                item["negyzet"] = "red"
            elif days is not None and 8 <= days <= 14:
                item["negyzet"] = "blue"
            else:
                item["negyzet"] = None

            sorted_records.append(item)

        sorted_records.sort(key=lambda r: natural_sort_key(r["koca_neve"]))

        cnt_red = sum(1 for r in sorted_records if r["negyzet"] == "red")
        cnt_blue = sum(1 for r in sorted_records if r["negyzet"] == "blue")
        cnt_cull = sum(1 for r in sorted_records if r["selejt"])

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Összes kártya", len(sorted_records))
        m2.metric("Piros négyzet (≤7 nap)", cnt_red)
        m3.metric("Kék négyzet (8–14 nap)", cnt_blue)
        m4.metric("Selejtezés javasolt (S)", cnt_cull)

        with st.expander("Rendezett lista és jelölések előnézete"):
            df_preview = pd.DataFrame([
                {
                    "Új oldal": i + 1,
                    "Koca neve": r["koca_neve"],
                    "Paritás": r["paritas"],
                    "Szoptatás (nap)": r["szoptatasi_nap"] if r["szoptatasi_nap"] is not None else "-",
                    "Négyzet": "Piros" if r["negyzet"] == "red" else ("Kék" if r["negyzet"] == "blue" else ""),
                    "Selejt": "S" if r["selejt"] else "",
                    "Indoklás": r["selejt_indok"],
                }
                for i, r in enumerate(sorted_records)
            ])
            st.dataframe(df_preview, use_container_width=True, hide_index=True)

        if st.button("Kész PDF generálása", type="primary"):
            with st.spinner("PDF összeállítása és jelölések ráhelyezése..."):
                result_pdf = build_valasztas_pdf(pdf_bytes, sorted_records)

            base_name = uploaded_file.name.rsplit(".", 1)[0]
            st.success("A választási PDF elkészült.")
            st.download_button(
                label="Választási PDF letöltése",
                data=result_pdf,
                file_name=f"{base_name}_valasztas_rendezett.pdf",
                mime="application/pdf",
            )

# ==============================================================================
# 3. PROGRAM: VÁLASZTÁSI JELENTÉS (EXCEL)
# ==============================================================================
elif program == "Választási jelentés":
    st.title("Hlásenie o odstave ciciakov – Automatizáló")

    with st.sidebar:
        st.divider()
        st.header("Jelentés paraméterek")
        weaning_date = st.date_input("Választás dátuma (D7)", value=date.today())
        cap_over_33 = st.checkbox(
            "33 nap felettieket is húzza be 30–33 nap közé",
            value=True,
        )
        use_fixed_seed = st.checkbox(
            "Fix véletlenszám-generátor (reprodukálható eredmény)",
            value=False,
        )
        seed_val = 42 if use_fixed_seed else None

    uploaded_excel = st.file_uploader(
        "Töltsd fel a forrás Excel fájlt (Forrás.xlsx)",
        type=["xlsx"],
        key="xlsx_jelentes",
    )

    if uploaded_excel is not None:
        try:
            xls = pd.ExcelFile(uploaded_excel)
            sheet_name = "Data" if "Data" in xls.sheet_names else xls.sheet_names[0]
            df_source = pd.read_excel(uploaded_excel, sheet_name=sheet_name)

            result_df, stats = process_weaning_report_data(
                df_source,
                weaning_date=weaning_date,
                cap_over_33=cap_over_33,
                seed=seed_val,
            )

            c1, c2, c3, c4, c5, c6 = st.columns(6)
            c1.metric("Eredeti sorok", stats["total"])
            c2.metric("Törölve (<14 nap)", stats["removed"])
            c3.metric("Javítva (<30 nap)", stats["adjusted_under_30"])
            c4.metric("Javítva (>33 nap)", stats["adjusted_over_33"])
            c5.metric("Végleges kocaszám", stats["final_count"])
            c6.metric("Átlagos napok (E7)", stats["avg_dni"])

            st.subheader("Generált táblázat előnézete")
            st.dataframe(result_df, use_container_width=True)

            excel_bytes = build_weaning_report_excel(result_df, weaning_date)
            iso_week = weaning_date.isocalendar()[1]
            filename = f"Hlasenie o odstave ciciakov w{iso_week}.xlsx"

            st.download_button(
                label="📥 Kész Excel jelentés letöltése",
                data=excel_bytes,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

        except Exception as e:
            st.error(f"Hiba a feldolgozás során: {e}")

# ==============================================================================
# 4. PROGRAM: ELLÉSELEMZŐ (FARROWING ANALYZER)
# ==============================================================================
elif program == "Elléselemző":
    st.markdown(
        """
        <style>
            .stDownloadButton > button { background-color: #0066cc; color: white; border: none; width: 100%; font-size: 18px; font-weight: bold; padding: 10px;}
            .stDownloadButton > button:hover { background-color: #004c99; color: white; }
            [data-testid="stMetricValue"] { font-size: 28px; color: #0066cc; font-weight: bold; }
            [data-testid="stMetricLabel"] { font-size: 16px; font-weight: bold; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.title("🐖 Nagy Dűr Farrowing Analyzer")
    st.markdown("---")

    uploaded_files = st.file_uploader(
        "📂 Fájlok feltöltése (CSV / Excel)",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key="farrowing_files",
    )

    if uploaded_files:
        dfs = []
        for f in uploaded_files:
            data = load_farrowing_data(f)
            if data is not None:
                dfs.append(data)

        if dfs:
            df_all = pd.concat(dfs, ignore_index=True)

            needed = ["Parity", "Liveborn", "Farrow_Week"]
            if all(c in df_all.columns for c in needed):
                for col in ["Parity", "Liveborn", "Stillborn", "Farrow_Week", "Ins_Week"]:
                    if col in df_all.columns:
                        df_all[col] = pd.to_numeric(df_all[col], errors="coerce")

                df_clean = df_all.dropna(subset=["Parity", "Liveborn", "Farrow_Week"]).copy()
                df_clean["Parity"] = df_clean["Parity"].astype(int)
                df_clean["Is_Gilt"] = df_clean["Parity"] == 1

                if "Stillborn" in df_clean.columns:
                    df_clean["Totalborn"] = df_clean["Liveborn"] + df_clean["Stillborn"]
                else:
                    df_clean["Totalborn"] = df_clean["Liveborn"]
                    df_clean["Stillborn"] = 0

                # --- KPI SÁV ---
                sows_data = df_clean[~df_clean["Is_Gilt"]]
                gilts_data = df_clean[df_clean["Is_Gilt"]]

                overall_avg = df_clean["Liveborn"].mean()
                avg_live_sow = sows_data["Liveborn"].mean() if not sows_data.empty else 0
                avg_live_gilt = gilts_data["Liveborn"].mean() if not gilts_data.empty else 0
                sb_rate = (
                    df_clean["Stillborn"].sum() / df_clean["Totalborn"].sum() * 100
                    if df_clean["Totalborn"].sum() > 0
                    else 0
                )

                k1, k2, k3, k4, k5, k6 = st.columns(6)
                k1.metric("Total Farrowings", f"{len(df_clean)}")
                k2.metric("Total AVG Live", f"{overall_avg:.2f}")
                k3.metric("Sow AVG Live", f"{avg_live_sow:.2f}")
                k4.metric("Gilt AVG Live", f"{avg_live_gilt:.2f}")
                k5.metric("Avg Loss Rate", f"{sb_rate:.1f}%")
                k6.metric("Total Piglets", f"{int(df_clean['Liveborn'].sum())}")

                st.markdown("---")
                figs_to_export = []

                # ROW 1
                col_a, col_b = st.columns(2)

                with col_a:
                    if "Ins_Week" in df_clean.columns:
                        def calc_ins(x):
                            sows = x[~x["Is_Gilt"]]
                            gilts = x[x["Is_Gilt"]]
                            return pd.Series({
                                "L_Total": x["Liveborn"].mean(),
                                "C_Total": len(x),
                                "L_Sow": sows["Liveborn"].mean() if len(sows) > 0 else None,
                                "L_Gilt": gilts["Liveborn"].mean() if len(gilts) > 0 else None,
                                "C_Sow": len(sows),
                                "C_Gilt": len(gilts),
                            })

                        ins_stat = df_clean.groupby("Ins_Week").apply(calc_ins).reset_index().sort_values("Ins_Week")

                        fig1, ax1 = plt.subplots(figsize=(10, 6))
                        x_lbl = ins_stat["Ins_Week"].astype(int).astype(str)
                        x_pos = range(len(ins_stat))

                        ax1.plot(x_pos, ins_stat["L_Total"], "bo-", label="Overall Avg", lw=3, markersize=8)
                        ax1.plot(x_pos, ins_stat["L_Sow"], "go--", label="Sow (2+)", lw=2)
                        ax1.plot(x_pos, ins_stat["L_Gilt"], "s--", color="orange", label="Gilt (1)", lw=2)

                        min_val = ins_stat[["L_Total", "L_Sow", "L_Gilt"]].min().min()
                        max_val = ins_stat[["L_Total", "L_Sow", "L_Gilt"]].max().max()
                        ax1.set_ylim(min_val - 2.5, max_val + 3.0)

                        force_text_with_counts(ax1, x_pos, ins_stat["L_Total"], ins_stat["C_Total"], "blue", position="top")
                        force_text_with_counts(ax1, x_pos, ins_stat["L_Sow"], ins_stat["C_Sow"], "green", position="top")
                        force_text_with_counts(ax1, x_pos, ins_stat["L_Gilt"], ins_stat["C_Gilt"], "darkorange", position="bottom")

                        ax1.set_xticks(x_pos)
                        ax1.set_xticklabels([f"Wk {w}" for w in x_lbl], fontsize=11)
                        ax1.set_title("Performance by Insemination Week (Avg Live)", fontsize=14, fontweight="bold")
                        ax1.legend(loc="lower right", fontsize=11)
                        ax1.grid(True, alpha=0.3)

                        st.pyplot(fig1, use_container_width=True)
                        figs_to_export.append(fig1)

                with col_b:
                    if "Day_Num" in df_clean.columns:
                        day_stat = df_clean.groupby(["Day_Num", "Day_Name"]).size().reset_index(name="Count")
                        all_days = pd.DataFrame({
                            "Day_Num": range(7),
                            "Day_Name": ["Hétfő", "Kedd", "Szerda", "Csütörtök", "Péntek", "Szombat", "Vasárnap"],
                        })
                        day_stat = pd.merge(all_days, day_stat, on=["Day_Num", "Day_Name"], how="left").fillna(0)

                        fig2, ax2 = plt.subplots(figsize=(10, 6))
                        bars = ax2.bar(day_stat["Day_Name"], day_stat["Count"], color="purple", alpha=0.7)

                        for bar in bars:
                            height = bar.get_height()
                            if height > 0:
                                ax2.text(
                                    bar.get_x() + bar.get_width() / 2.0,
                                    height + (day_stat["Count"].max() * 0.02),
                                    f"{int(height)}",
                                    ha="center",
                                    va="bottom",
                                    fontweight="bold",
                                    fontsize=14,
                                )

                        ax2.set_ylim(0, day_stat["Count"].max() * 1.3)
                        ax2.set_title("Farrowings by Day of the Week", fontsize=14, fontweight="bold")
                        ax2.grid(axis="y", alpha=0.3)

                        st.pyplot(fig2, use_container_width=True)
                        figs_to_export.append(fig2)

                st.markdown("---")

                # ROW 2
                col_c, col_d = st.columns(2)

                with col_c:
                    categories = ["Sow (2+)", "Gilt (1)", "Overall (All)"]
                    live_vals = [
                        sows_data["Liveborn"].mean() if not sows_data.empty else 0,
                        gilts_data["Liveborn"].mean() if not gilts_data.empty else 0,
                        df_clean["Liveborn"].mean() if not df_clean.empty else 0,
                    ]
                    still_vals = [
                        sows_data["Stillborn"].mean() if not sows_data.empty else 0,
                        gilts_data["Stillborn"].mean() if not gilts_data.empty else 0,
                        df_clean["Stillborn"].mean() if not df_clean.empty else 0,
                    ]
                    total_vals = [l + s for l, s in zip(live_vals, still_vals)]
                    counts = [len(sows_data), len(gilts_data), len(df_clean)]

                    fig3, ax3 = plt.subplots(figsize=(10, 6))
                    p1 = ax3.bar(categories, live_vals, color="green", label="Live", width=0.6)
                    p2 = ax3.bar(categories, still_vals, bottom=live_vals, color="salmon", label="Still", width=0.6)

                    ax3.bar_label(p1, label_type="center", color="white", fontweight="bold", fmt="%.1f", fontsize=14)
                    for rect in p2:
                        height = rect.get_height()
                        if height > 0.1:
                            ax3.text(
                                rect.get_x() + rect.get_width() / 2.0,
                                rect.get_y() + height / 2.0,
                                f"{height:.1f}",
                                ha="center",
                                va="center",
                                color="black",
                                fontsize=12,
                            )

                    for i, total in enumerate(total_vals):
                        if total > 0:
                            ax3.text(
                                i,
                                total + 0.2,
                                f"Total: {total:.1f}\n({counts[i]})",
                                ha="center",
                                va="bottom",
                                fontweight="bold",
                                fontsize=14,
                            )

                    ax3.set_ylim(0, max(total_vals) * 1.35 if total_vals else 10)
                    ax3.set_title("Performance Breakdown (Live + Still)", fontsize=14, fontweight="bold")
                    ax3.legend(loc="upper right", fontsize=11)

                    st.pyplot(fig3, use_container_width=True)
                    figs_to_export.append(fig3)

                with col_d:
                    df_clean["P_Group"] = df_clean["Parity"].apply(lambda x: x if x < 8 else 8)
                    stat = (
                        df_clean.groupby("P_Group")
                        .agg({"Liveborn": "mean", "Stillborn": "sum", "Totalborn": "sum", "Parity": "count"})
                        .reset_index()
                    )
                    stat["Avg_SB_Count"] = stat["Stillborn"] / stat["Parity"]

                    fig4, ax4 = plt.subplots(figsize=(10, 6))
                    ax4.plot(stat["P_Group"], stat["Liveborn"], "go-", lw=3, markersize=8)
                    force_text_with_counts(ax4, stat["P_Group"], stat["Liveborn"], stat["Parity"], "green", position="top")

                    ax4.set_ylim(0, stat["Liveborn"].max() * 1.35)
                    ax4.set_xticks(stat["P_Group"])
                    ax4.set_xticklabels([f"{int(p)}\n({c})" for p, c in zip(stat["P_Group"], stat["Parity"])], fontsize=11)
                    ax4.set_title("Production Curve by Parity (Liveborn vs Loss)", fontsize=14, fontweight="bold")
                    ax4.grid(True, alpha=0.3)

                    axr = ax4.twinx()
                    bars = axr.bar(stat["P_Group"], stat["Avg_SB_Count"], color="red", alpha=0.2, width=0.4)
                    force_text_on_bars(axr, bars, is_percent=False, color="darkred")
                    axr.set_ylim(0, stat["Avg_SB_Count"].max() * 1.5 if stat["Avg_SB_Count"].max() > 0 else 1)

                    st.pyplot(fig4, use_container_width=True)
                    figs_to_export.append(fig4)

                st.markdown("---")

                # ROW 3
                col_e, col_f = st.columns(2)

                with col_e:
                    if "Breed" in df_clean.columns:
                        b_stat = (
                            df_clean.groupby("Breed")
                            .agg({"Liveborn": "mean", "Stillborn": "mean", "Parity": "count"})
                            .reset_index()
                        )
                        b_stat = b_stat[b_stat["Parity"] >= 5].sort_values("Liveborn")

                        if not b_stat.empty:
                            b_stat["Total_Avg"] = b_stat["Liveborn"] + b_stat["Stillborn"]
                            fig5, ax5 = plt.subplots(figsize=(10, 6))

                            p1 = ax5.barh(b_stat["Breed"], b_stat["Liveborn"], color="teal", label="Live")
                            p2 = ax5.barh(b_stat["Breed"], b_stat["Stillborn"], left=b_stat["Liveborn"], color="salmon", label="Still")

                            ax5.bar_label(p1, label_type="center", color="white", fontweight="bold", fmt="%.1f", fontsize=12)
                            ax5.bar_label(p2, label_type="center", color="black", fontsize=11, fmt="%.1f")

                            for i, (_, row) in enumerate(b_stat.iterrows()):
                                text = f"Σ {row['Total_Avg']:.1f} ({int(row['Parity'])})"
                                ax5.text(row["Total_Avg"] + 0.2, i, text, va="center", color="black", fontsize=12, fontweight="bold")

                            ax5.set_xlim(0, b_stat["Total_Avg"].max() * 1.35)
                            ax5.set_title("Breed Performance", fontsize=14, fontweight="bold")
                            ax5.legend(loc="lower right", fontsize=11)

                            st.pyplot(fig5, use_container_width=True)
                            figs_to_export.append(fig5)

                with col_f:
                    if "Inseminator" in df_clean.columns:
                        ins_stats = (
                            df_clean.groupby("Inseminator")
                            .agg({"Liveborn": "mean", "Parity": "count"})
                            .reset_index()
                        )
                        ins_stats = ins_stats[ins_stats["Parity"] >= 3].sort_values("Liveborn", ascending=True).tail(8)

                        if not ins_stats.empty:
                            fig6, ax6 = plt.subplots(figsize=(10, 6))
                            ax6.barh(ins_stats["Inseminator"].astype(str), ins_stats["Liveborn"], color="royalblue")
                            for i, (_, row) in enumerate(ins_stats.iterrows()):
                                ax6.text(
                                    row["Liveborn"],
                                    i,
                                    f" {row['Liveborn']:.1f} ({int(row['Parity'])})",
                                    va="center",
                                    fontweight="bold",
                                    fontsize=12,
                                )

                            ax6.set_xlim(0, ins_stats["Liveborn"].max() * 1.35)
                            ax6.set_title("Top 8 Inseminators (Avg Live)", fontsize=14, fontweight="bold")

                            st.pyplot(fig6, use_container_width=True)
                            figs_to_export.append(fig6)

                st.markdown("---")

                # ROW 4 (Mag elemzés)
                col_g, col_h = st.columns(2)

                with col_g:
                    if "Semen" in df_clean.columns:
                        sem_stats = (
                            df_clean.groupby("Semen")
                            .agg({"Liveborn": "mean", "Parity": "count"})
                            .reset_index()
                        )
                        sem_stats = sem_stats[sem_stats["Parity"] >= 3].sort_values("Liveborn", ascending=True).tail(8)

                        if not sem_stats.empty:
                            fig7, ax7 = plt.subplots(figsize=(10, 6))
                            ax7.barh(sem_stats["Semen"].astype(str), sem_stats["Liveborn"], color="royalblue")
                            for i, (_, row) in enumerate(sem_stats.iterrows()):
                                ax7.text(
                                    row["Liveborn"],
                                    i,
                                    f" {row['Liveborn']:.1f} ({int(row['Parity'])})",
                                    va="center",
                                    fontweight="bold",
                                    fontsize=12,
                                )

                            ax7.set_xlim(0, sem_stats["Liveborn"].max() * 1.35)
                            ax7.set_title("Top 8 Semen Batches (Avg Live)", fontsize=14, fontweight="bold")

                            st.pyplot(fig7, use_container_width=True)
                            figs_to_export.append(fig7)

                st.markdown("---")

                if figs_to_export:
                    pdf_buffer = export_figs_to_pdf(figs_to_export)
                    for fig in figs_to_export:
                        plt.close(fig)
                    st.download_button(
                        label="📄 Download Full PDF Report (A4 Landscape)",
                        data=pdf_buffer,
                        file_name="Farrowing_Report.pdf",
                        mime="application/pdf",
                    )
            else:
                st.error("Missing columns (Parity, Liveborn, Farrow_Week).")
