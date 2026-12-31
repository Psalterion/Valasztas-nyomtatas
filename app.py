import io
import os
import re
from datetime import datetime
import pandas as pd
import streamlit as st
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfbase.ttfonts import TTFont

st.set_page_config(page_title="Anyakártya PDF Szerkesztő", layout="wide")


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

    # 1. 4x területű (2x oldalhosszú -> ~258 pt = ~9,1 cm) sráfolt négyzet az alsó 10%-os sáv felett
    if square_color in ("red", "blue"):
        old_sq_size = (page_height * 0.18) * 0.85
        sq_size = old_sq_size * 2.0  # 2x oldalhossz = 4x terület
        x_sq = (page_width - sq_size) / 2.0
        y_sq = page_height * 0.11  # Az alsó 10%-os S-sáv felett indul (~92 pt)

        if square_color == "red":
            # Középhalvány piros vonalak és keret
            hatch_rgb = (0.88, 0.42, 0.42)
            border_rgb = (0.80, 0.28, 0.28)
        else:
            # Középhalvány kék vonalak és keret
            hatch_rgb = (0.42, 0.65, 0.90)
            border_rgb = (0.25, 0.48, 0.80)

        # Sráfolás (45 fokos átlós vonalak, négyzetre vágva)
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

        # Négyzet kerete
        c.setStrokeColorRGB(*border_rgb)
        c.setLineWidth(3.0)
        c.rect(x_sq, y_sq, sq_size, sq_size, stroke=1, fill=0)

    # 2. Kicsi 'S' + indoklás az alsó 10%-ban (a lábléc felett)
    if cull_flag:
        y_base = page_height * 0.045  # kb. 38 pt alulról, lábléc felett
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


# --- OLDALSÁV: PROGRAMVÁLASZTÓ ---
st.sidebar.title("Programok")
program = st.sidebar.radio(
    "Válassz válogatót:",
    [
        "Múltheti inszeminálások",
        "Választás nyomtatása",
    ],
)

st.title(f"Anyakártya PDF – {program}")

uploaded_file = st.file_uploader("Töltsd fel a Cloudfarms anyakártya PDF-et", type=["pdf"])

if uploaded_file:
    pdf_bytes = uploaded_file.getvalue()
    raw_records = analyze_pdf(pdf_bytes)

    # =========================================================
    # 1. PROGRAM: MÚLTHETI INSZEMINÁLÁSOK
    # =========================================================
    if program == "Múltheti inszeminálások":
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

    # =========================================================
    # 2. PROGRAM: VÁLASZTÁS NYOMTATÁSA
    # =========================================================
    elif program == "Választás nyomtatása":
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

        # Koca száma szerint növekvő sorrend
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
