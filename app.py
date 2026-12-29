import streamlit as st
import pandas as pd
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
import copy
import os
import re
from io import BytesIO

# ==========================================
# KONFIGURASI HALAMAN & PATH TEMPLATE
# ==========================================
st.set_page_config(
    page_title="Generator PPT Result Promo",
    layout="wide"
)

BASE_DIR = os.path.join(os.path.expanduser("~"), "Documents", "result_promo")

TEMPLATE_PATHS = {
    "LMI": [
        "template_promo_lmi.pptx",
        os.path.join(BASE_DIR, "template_promo_lmi.pptx")
    ],
    "LSI": [
        "template_promo_lsi.pptx",
        os.path.join(BASE_DIR, "template_promo_lsi.pptx")
    ]
}

PROMO_PREFIX = {
    "KJSM": "MKT_003A",
    "DF": "MKT_098 PROMO DF",
    "Flyer": "MKT_003B",
    "Tebus Murah": "MKT_006",
    "GWP": "MKT_097 POT GWP",
    "Crazy Deals": ("MKT_098 CRAZY DEALS", "MKT_098 POT CRAZY DEALS"),
    "MS": "MKT_009",
    "New Member": "MKT_001 NEW MEMBER",
    "Lainnya": None
}

# Jenis promo yang menggunakan template Slide 5 (LMI: 2 kupon atas-bawah, LSI: 1 kupon full)
SINGLE_TABLE_PROMOS = {"GWP", "Crazy Deals", "MS", "New Member"}

# Jumlah slot kupon pada template Slide 3
MULTI_SLOT_COUNT = 5

# ==========================================
# CUSTOM CSS
# ==========================================
st.markdown("""
<style>
    .stApp { background-color: #FFFFFF; }
    .block-container {
        padding-top: 2.5rem !important;
        padding-bottom: 3rem !important;
        max-width: 960px;
    }
    .main-title {
        text-align: center;
        color: #D62828;
        font-size: 32px;
        font-weight: 800;
        margin-bottom: 24px;
        font-family: sans-serif;
    }
    .sub-title {
        text-align: center;
        color: #5A626A;
        font-size: 15px;
        margin-top: -16px;
        margin-bottom: 36px;
        font-family: sans-serif;
    }
    .section-banner {
        background-color: #D62828;
        color: #FFFFFF;
        font-size: 14px;
        font-weight: 700;
        padding: 11px 18px;
        border-radius: 6px;
        margin-top: 20px;
        margin-bottom: 16px;
        letter-spacing: 0.4px;
        text-transform: uppercase;
        font-family: sans-serif;
    }
    .entity-card {
        background-color: #FFFFFF;
        border: 1px solid #EAECEF;
        border-left: 5px solid #D62828;
        border-radius: 10px;
        padding: 26px 26px 30px 26px;
        box-shadow: 0 3px 12px rgba(0, 0, 0, 0.04);
        margin-bottom: 14px;
    }
    .entity-badge {
        display: inline-block;
        background-color: #FDECEC;
        color: #D62828;
        font-size: 11px;
        font-weight: 700;
        padding: 4px 12px;
        border-radius: 20px;
        letter-spacing: 0.5px;
        margin-bottom: 14px;
        text-transform: uppercase;
        font-family: sans-serif;
    }
    .entity-title {
        font-size: 22px;
        font-weight: 800;
        color: #1E2329;
        margin: 0;
        font-family: sans-serif;
    }
    .entity-desc {
        font-size: 13px;
        color: #6C757D;
        margin-top: 6px;
        margin-bottom: 0;
        font-family: sans-serif;
    }
    div.stButton > button[kind="primary"] {
        background-color: #C93B43 !important;
        border: none !important;
        color: #FFFFFF !important;
        font-weight: 600 !important;
        padding: 0.65rem 1.2rem !important;
        border-radius: 6px !important;
        font-size: 15px !important;
        margin-top: 8px;
    }
    div.stButton > button[kind="primary"]:hover {
        background-color: #B02E35 !important;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# FUNGSI EKSTRAKSI NAMA FLYER & PRODUK
# ==========================================
def extract_after_flyer(cpn_name):
    cleaned = re.sub(r"^MKT_003B\s*(POT\s+)?FLYER\s+", "", str(cpn_name).strip(), flags=re.IGNORECASE)
    return cleaned.strip()

def detect_flyer_themes(cpn_list):
    if not cpn_list:
        return {}

    items = [(cpn, extract_after_flyer(cpn).split()) for cpn in sorted(set(cpn_list))]
    n = len(items)

    best_prefix_words = []
    for i in range(n):
        words_i = items[i][1]
        max_match = 0
        for j in range(n):
            if i == j:
                continue
            words_j = items[j][1]
            k = 0
            while k < len(words_i) and k < len(words_j) and words_i[k].upper() == words_j[k].upper():
                k += 1
            if k > max_match:
                max_match = k
        if max_match > 0:
            best_prefix_words.append(words_i[:max_match])
        else:
            best_prefix_words.append(words_i[:1] if words_i else ["FLYER"])

    unique_prefixes = sorted(set(" ".join(w).upper() for w in best_prefix_words), key=len)
    canonical_prefixes = []
    for p in unique_prefixes:
        if not any(p.startswith(existing + " ") for existing in canonical_prefixes):
            canonical_prefixes.append(p)

    theme_map = {}
    for cpn, words in items:
        after_str = " ".join(words).upper()
        matched_theme = None
        for p in sorted(canonical_prefixes, key=len, reverse=True):
            if after_str == p or after_str.startswith(p + " "):
                matched_theme = p
                break
        if not matched_theme:
            matched_theme = words[0].upper() if words else "FLYER"
        theme_map[cpn] = matched_theme

    return theme_map

def extract_product_name(cpn_name, promo_type):
    text = str(cpn_name).strip()

    if promo_type == "GWP":
        match = re.search(r"GWP\s+FREE\s+(.*)", text, flags=re.IGNORECASE)
        remainder = match.group(1) if match else re.sub(r"^MKT_097\s*(POT\s*)?(GWP\s*)?", "", text, flags=re.IGNORECASE)
    elif promo_type == "Crazy Deals":
        match = re.search(r"CRAZY\s+DEALS\s+(.*)", text, flags=re.IGNORECASE)
        remainder = match.group(1) if match else re.sub(r"^MKT_098\s*(POT\s*)?", "", text, flags=re.IGNORECASE)
    elif promo_type == "MS":
        match = re.search(r"PROMO\s+(.*)", text, flags=re.IGNORECASE)
        remainder = match.group(1) if match else re.sub(r"^MKT_009\s*(POT\s*)?", "", text, flags=re.IGNORECASE)
    elif promo_type == "New Member":
        match = re.search(r"NEW\s+MEMBER\s+(.*)", text, flags=re.IGNORECASE)
        remainder = match.group(1) if match else re.sub(r"^MKT_001\s*", "", text, flags=re.IGNORECASE)
    else:
        remainder = text

    words = remainder.strip().split()
    prod_words = []
    for w in words:
        if re.search(r"\d", w):
            break
        prod_words.append(w)

    return " ".join(prod_words).strip().upper()

def filter_by_promo(df, promo_type, prefix_code, entity="LMI", selected_coupons=None):
    if promo_type == "Lainnya":
        if not selected_coupons:
            return pd.Series(False, index=df.index)
        return df["CpnNm"].isin(selected_coupons)
    if promo_type == "GWP" and entity == "LSI":
        return df["CpnNm"].str.startswith("MKT_097", na=False)
    return df["CpnNm"].str.startswith(prefix_code, na=False)

@st.cache_data(show_spinner=False)
def load_excel_data(file_bytes):
    df = pd.read_excel(BytesIO(file_bytes), dtype={"StrCd": str})
    df["StrCd"] = df["StrCd"].str.strip().str.zfill(5)
    df["CpnNm"] = df["CpnNm"].astype(str).str.strip()
    clean_saledy = df["SaleDy"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    df["SaleDate_dt"] = pd.to_datetime(clean_saledy, format="%Y%m%d", errors="coerce").dt.date
    for col in ["CpnUsage", "CpnAmt", "NettSale"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df

# ==========================================
# STATE NAVIGASI, DAFTAR PROMO & HASIL PPT
# ==========================================
if "selected_entity" not in st.session_state:
    st.session_state.selected_entity = None

if "promo_items" not in st.session_state:
    st.session_state.promo_items = [0]
if "next_id" not in st.session_state:
    st.session_state.next_id = 1

if "ppt_result" not in st.session_state:
    st.session_state.ppt_result = None

def select_entity(entity_name):
    st.session_state.selected_entity = entity_name
    st.session_state.ppt_result = None

def back_to_home():
    st.session_state.selected_entity = None
    st.session_state.ppt_result = None

def add_promo_item():
    st.session_state.promo_items.append(st.session_state.next_id)
    st.session_state.next_id += 1

def remove_promo_item(item_id):
    if len(st.session_state.promo_items) > 1:
        st.session_state.promo_items.remove(item_id)

# ==========================================
# FUNGSI HELPER POWERPOINT
# ==========================================
def get_template_path(entity):
    for path in TEMPLATE_PATHS.get(entity, []):
        if os.path.exists(path):
            return path
    return None

def duplicate_slide(prs, slide_index):
    source = prs.slides[slide_index]
    blank_slide_layout = prs.slide_layouts[6]
    dest = prs.slides.add_slide(blank_slide_layout)
    for shape in source.shapes:
        el = shape.element
        newel = copy.deepcopy(el)
        dest.shapes._spTree.insert_element_before(newel, 'p:extLst')
    return dest

def delete_slide(prs, slide_index):
    rId = prs.slides._sldIdLst[slide_index].rId
    prs.part.drop_rel(rId)
    del prs.slides._sldIdLst[slide_index]

def set_cell_text_and_font(cell, text, font_name="The Jamsil 3 Regular", font_size=7, bold=None):
    if not cell.text_frame.paragraphs:
        p = cell.text_frame.add_paragraph()
    else:
        p = cell.text_frame.paragraphs[0]
        for extra_p in cell.text_frame.paragraphs[1:]:
            p_elem = extra_p._element
            p_elem.getparent().remove(p_elem)

    is_bold = bold
    if is_bold is None and p.runs:
        is_bold = p.runs[0].font.bold

    prev_color = None
    if p.runs and p.runs[0].font.color and p.runs[0].font.color.type == 1:
        prev_color = p.runs[0].font.color.rgb

    p.text = str(text)
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
        if is_bold is not None:
            run.font.bold = is_bold
        if prev_color:
            run.font.color.rgb = prev_color

def format_number(val):
    if pd.isna(val) or val == 0:
        return "-"
    return f"{int(round(val)):,}"

def populate_coupon_block(table, base_col, cpn_name, agg_df, store_rows, total_row_idx, num_rows):
    if cpn_name is not None:
        set_cell_text_and_font(table.cell(0, base_col), cpn_name, font_size=7, bold=True)
        sub_df = agg_df[agg_df["CpnNm"] == cpn_name].set_index("StrCd")

        tot_usage = 0
        tot_amt = 0
        tot_sales = 0

        for r, str_cd in store_rows.items():
            if str_cd in sub_df.index:
                usage = sub_df.loc[str_cd, "CpnUsage"]
                amt = sub_df.loc[str_cd, "CpnAmt"]
                sales = sub_df.loc[str_cd, "NettSale"]
            else:
                usage, amt, sales = 0, 0, 0

            tot_usage += usage
            tot_amt += amt
            tot_sales += sales

            set_cell_text_and_font(table.cell(r, base_col), format_number(usage), font_size=7)
            set_cell_text_and_font(table.cell(r, base_col + 1), format_number(amt), font_size=7)
            set_cell_text_and_font(table.cell(r, base_col + 2), format_number(sales), font_size=7)

        set_cell_text_and_font(table.cell(total_row_idx, base_col), format_number(tot_usage), font_size=7, bold=True)
        set_cell_text_and_font(table.cell(total_row_idx, base_col + 1), format_number(tot_amt), font_size=7, bold=True)
        set_cell_text_and_font(table.cell(total_row_idx, base_col + 2), format_number(tot_sales), font_size=7, bold=True)
    else:
        set_cell_text_and_font(table.cell(0, base_col), "-", font_size=7, bold=True)
        for r in range(2, num_rows):
            set_cell_text_and_font(table.cell(r, base_col), "-", font_size=7)
            set_cell_text_and_font(table.cell(r, base_col + 1), "-", font_size=7)
            set_cell_text_and_font(table.cell(r, base_col + 2), "-", font_size=7)

def normalize_table_font(table):
    num_rows = len(table.rows)
    num_cols = len(table.columns)
    for r in range(num_rows):
        for c in range(num_cols):
            cell = table.cell(r, c)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.name = "The Jamsil 3 Regular"
                    run.font.size = Pt(7)

def get_store_rows(table):
    total_row_idx = len(table.rows) - 1
    store_rows = {}
    for r in range(2, total_row_idx):
        str_cd = table.cell(r, 0).text.strip().zfill(5)
        store_rows[r] = str_cd
    return store_rows, total_row_idx

# ==========================================
# HALAMAN 1: PILIH ENTITAS (LMI / LSI)
# ==========================================
if st.session_state.selected_entity is None:
    st.markdown('<div class="main-title">Result Promo Generator System</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">Pilih Jenis Laporan Promo yang Akan Dibuat</div>', unsafe_allow_html=True)

    col_lmi, col_lsi = st.columns(2, gap="large")

    with col_lmi:
        st.markdown("""
        <div class="entity-card">
            <div class="entity-badge">LOTTE MART INDONESIA</div>
            <p class="entity-title">Result Promo LMI</p>
            <p class="entity-desc">Generate laporan tabel promo KJSM, DF, Flyer, Tebus Murah, GWP, Crazy Deals, MS, New Member & Lainnya</p>
        </div>
        """, unsafe_allow_html=True)
        st.button("Buat Result Promo LMI →", key="btn_lmi", type="primary", use_container_width=True, on_click=select_entity, args=("LMI",))

    with col_lsi:
        st.markdown("""
        <div class="entity-card">
            <div class="entity-badge">LOTTE SHOPPING INDONESIA</div>
            <p class="entity-title">Result Promo LSI</p>
            <p class="entity-desc">Generate laporan tabel promo KJSM, DF, Flyer, Tebus Murah, GWP, Crazy Deals, MS, New Member & Lainnya</p>
        </div>
        """, unsafe_allow_html=True)
        st.button("Buat Result Promo LSI →", key="btn_lsi", type="primary", use_container_width=True, on_click=select_entity, args=("LSI",))

# ==========================================
# HALAMAN 2: FORM GENERATOR (LMI / LSI)
# ==========================================
else:
    entity = st.session_state.selected_entity

    st.button("← Kembali ke Menu Utama", on_click=back_to_home)
    st.markdown(f'<div class="main-title">Generator PPT Result Promo {entity}</div>', unsafe_allow_html=True)

    # --- SECTION 1: UPLOAD FILE ---
    st.markdown('<div class="section-banner">1. UPLOAD FILE SOURCE EXCEL</div>', unsafe_allow_html=True)
    excel_file = st.file_uploader("Data Promo (.xlsx)", type=["xlsx", "xls"])

    df_loaded = None
    if excel_file is not None:
        try:
            df_loaded = load_excel_data(excel_file.getvalue())
        except Exception as e:
            st.error(f"Gagal membaca file Excel: {e}")

    detected_template = get_template_path(entity)
    if detected_template:
        st.caption(f"✅ Template {entity} otomatis terhubung: `{os.path.basename(detected_template)}`")
        custom_ppt = None
    else:
        st.warning(f"⚠️ File `template_promo_{entity.lower()}.pptx` tidak ditemukan. Silakan upload manual:")
        custom_ppt = st.file_uploader("Upload Template PowerPoint (.pptx)", type=["pptx"])

    # --- SECTION 2: DAFTAR PROMO & PERIODE ---
    st.markdown('<div class="section-banner">2. DAFTAR PROMO / FLYER & PERIODE</div>', unsafe_allow_html=True)
    st.caption("Pilih jenis promo beserta rentang tanggal masing-masing.")

    promo_configs = []

    for idx, item_id in enumerate(st.session_state.promo_items):
        with st.container(border=True):
            header_col1, header_col2 = st.columns([8, 1])
            with header_col1:
                st.markdown(f"**Promo / Flyer #{idx + 1}**")
            with header_col2:
                if len(st.session_state.promo_items) > 1:
                    st.button(
                        "🗑️",
                        key=f"del_{item_id}",
                        help="Hapus item ini",
                        on_click=remove_promo_item,
                        args=(item_id,)
                    )

            c1, c2, c3 = st.columns(3)
            with c1:
                p_type = st.selectbox(
                    "Jenis Promo *",
                    list(PROMO_PREFIX.keys()),
                    key=f"type_{item_id}"
                )
            with c2:
                s_date = st.date_input("Periode Dari *", key=f"start_{item_id}")
            with c3:
                e_date = st.date_input("Periode Sampai *", key=f"end_{item_id}")

            selected_themes = {}
            selected_coupons = []
            custom_label = ""
            custom_layout = "5 Kupon per Slide (Slide 3)"

            # --- OPSI KHUSUS: FLYER ---
            if p_type == "Flyer" and df_loaded is not None and s_date <= e_date:
                mask_d = (df_loaded["SaleDate_dt"] >= s_date) & (df_loaded["SaleDate_dt"] <= e_date)
                mask_p = df_loaded["CpnNm"].str.startswith(PROMO_PREFIX["Flyer"], na=False)
                flyer_cpns = df_loaded.loc[mask_d & mask_p, "CpnNm"].unique().tolist()

                if flyer_cpns:
                    detected_map = detect_flyer_themes(flyer_cpns)
                    unique_themes = sorted(set(detected_map.values()))
                    st.caption(f"🔎 Terdeteksi **{len(unique_themes)} tema Flyer** ({len(flyer_cpns)} kupon). Centang yang ingin dimasukkan:")
                    t_cols = st.columns(min(len(unique_themes), 3))
                    for t_idx, orig_theme in enumerate(unique_themes):
                        count_cpn = sum(1 for v in detected_map.values() if v == orig_theme)
                        with t_cols[t_idx % 3]:
                            is_checked = st.checkbox(
                                f"Sertakan ({count_cpn} kupon)",
                                value=True,
                                key=f"flyer_chk_{item_id}_{orig_theme}"
                            )
                            edited_name = st.text_input(
                                "Nama Pembatas Slide",
                                value=orig_theme,
                                disabled=not is_checked,
                                key=f"flyer_theme_{item_id}_{orig_theme}"
                            )
                            if is_checked:
                                selected_themes[orig_theme] = edited_name.strip() or orig_theme
                else:
                    st.caption("ℹ️ Belum ada data kupon Flyer (`MKT_003B`) pada rentang tanggal ini.")

            # --- OPSI KHUSUS: LAINNYA (PILIH KUPON MANUAL) ---
            elif p_type == "Lainnya":
                lc1, lc2 = st.columns(2)
                with lc1:
                    custom_label = st.text_input(
                        "Nama Promo / Judul Pembatas Slide *",
                        placeholder="Contoh: RAMADHAN, PAYDAY, dll.",
                        key=f"custom_label_{item_id}"
                    )
                with lc2:
                    layout_options = [
                        "5 Kupon per Slide (Slide 3)",
                        "1 Kupon per Slide (Slide 5)" if entity == "LSI" else "2 Kupon per Slide (Slide 5)"
                    ]
                    custom_layout = st.selectbox(
                        "Layout Tabel Slide",
                        layout_options,
                        key=f"custom_layout_{item_id}"
                    )

                if df_loaded is not None and s_date <= e_date:
                    mask_d = (df_loaded["SaleDate_dt"] >= s_date) & (df_loaded["SaleDate_dt"] <= e_date)
                    available_cpns = sorted(df_loaded.loc[mask_d, "CpnNm"].dropna().unique().tolist())

                    if available_cpns:
                        selected_coupons = st.multiselect(
                            f"Pilih Kupon ({len(available_cpns)} tersedia pada rentang tanggal ini) *",
                            options=available_cpns,
                            key=f"custom_cpns_{item_id}",
                            placeholder="Ketik atau pilih satu atau beberapa nama kupon..."
                        )
                    else:
                        st.caption("ℹ️ Tidak ada kupon yang ditemukan pada rentang tanggal tersebut.")
                elif df_loaded is None:
                    st.caption("ℹ️ Upload file Excel terlebih dahulu untuk menampilkan daftar kupon pada rentang tanggal ini.")

            promo_configs.append({
                "promo_type": p_type,
                "prefix_code": PROMO_PREFIX[p_type],
                "start_date": s_date,
                "end_date": e_date,
                "selected_themes": selected_themes,
                "selected_coupons": selected_coupons,
                "custom_label": custom_label.strip(),
                "custom_layout": custom_layout
            })

    st.button("➕ Tambah Jenis Promo / Flyer Lainnya", on_click=add_promo_item)
    st.write("")

    # --- TOMBOL GENERATE UTAMA ---
    if st.button("Generate File PPT", type="primary", use_container_width=True):
        ppt_source = custom_ppt if custom_ppt is not None else detected_template

        if df_loaded is None:
            st.error("Harap upload file Excel terlebih dahulu.")
            st.stop()
        if not ppt_source:
            st.error(f"File `template_promo_{entity.lower()}.pptx` tidak ditemukan.")
            st.stop()

        for i, cfg in enumerate(promo_configs):
            if cfg["start_date"] > cfg["end_date"]:
                st.error(f"Pada Promo #{i + 1} ({cfg['promo_type']}), 'Periode Dari' tidak boleh lebih besar dari 'Periode Sampai'.")
                st.stop()
            if cfg["promo_type"] == "Flyer" and not cfg["selected_themes"]:
                st.error(f"Pada Promo #{i + 1} (Flyer), centang minimal 1 tema Flyer untuk diproses.")
                st.stop()
            if cfg["promo_type"] == "Lainnya":
                if not cfg["selected_coupons"]:
                    st.error(f"Pada Promo #{i + 1} (Lainnya), pilih minimal 1 kupon untuk diproses.")
                    st.stop()

        with st.spinner(f"Sedang memproses data promo {entity} dan membuat slide PPT..."):
            try:
                df = df_loaded.copy()
                slide_jobs = []
                empty_warnings = []

                slide5_slots = 1 if entity == "LSI" else 2

                for idx, cfg in enumerate(promo_configs):
                    mask_date = (df["SaleDate_dt"] >= cfg["start_date"]) & (df["SaleDate_dt"] <= cfg["end_date"])
                    mask_promo = filter_by_promo(
                        df,
                        cfg["promo_type"],
                        cfg["prefix_code"],
                        entity=entity,
                        selected_coupons=cfg["selected_coupons"]
                    )
                    df_filtered = df[mask_date & mask_promo].copy()

                    if df_filtered.empty:
                        label_warn = cfg["custom_label"] if cfg["promo_type"] == "Lainnya" and cfg["custom_label"] else cfg["promo_type"]
                        empty_warnings.append(
                            f"Promo #{idx + 1}: **{label_warn}** "
                            f"periode {cfg['start_date'].strftime('%d %b %Y')} - {cfg['end_date'].strftime('%d %b %Y')}"
                        )
                        continue

                    agg_df = (
                        df_filtered.groupby(["CpnNm", "StrCd"], as_index=False)
                        .agg({
                            "CpnUsage": "sum",
                            "CpnAmt": "sum",
                            "NettSale": "sum"
                        })
                    )

                    periode_str = f"{cfg['start_date'].strftime('%d %b %Y')} - {cfg['end_date'].strftime('%d %b %Y')}"
                    unique_cpns = sorted(df_filtered["CpnNm"].unique().tolist())

                    if cfg["promo_type"] == "Flyer":
                        theme_map = detect_flyer_themes(unique_cpns)
                        grouped_by_theme = {}
                        for cpn in unique_cpns:
                            raw_theme = theme_map[cpn]
                            if raw_theme in cfg["selected_themes"]:
                                final_theme = cfg["selected_themes"][raw_theme].upper()
                                grouped_by_theme.setdefault(final_theme, []).append(cpn)

                        for flyer_theme, theme_cpns in grouped_by_theme.items():
                            divider_text = f"PROMO FLYER {flyer_theme} ({periode_str})"
                            table_title_text = f"{entity} RESULT PROMO FLYER {flyer_theme} ({periode_str})"

                            slide_jobs.append({
                                "type": "divider",
                                "divider_text": divider_text
                            })

                            cpn_chunks = [theme_cpns[i:i + MULTI_SLOT_COUNT] for i in range(0, len(theme_cpns), MULTI_SLOT_COUNT)]
                            for chunk in cpn_chunks:
                                slide_jobs.append({
                                    "type": "table_multi",
                                    "title_text": table_title_text,
                                    "cpn_group": chunk,
                                    "agg_df": agg_df
                                })

                    elif cfg["promo_type"] == "Lainnya":
                        label_upper = (cfg["custom_label"] or "LAINNYA").upper()
                        divider_text = f"PROMO {label_upper} ({periode_str})"
                        table_title_text = f"{entity} RESULT PROMO {label_upper} ({periode_str})"

                        slide_jobs.append({
                            "type": "divider",
                            "divider_text": divider_text
                        })

                        use_slide5 = "Slide 5" in cfg["custom_layout"]
                        if use_slide5:
                            cpn_chunks = [unique_cpns[i:i + slide5_slots] for i in range(0, len(unique_cpns), slide5_slots)]
                            for chunk in cpn_chunks:
                                slide_jobs.append({
                                    "type": "table_slide5",
                                    "promo_type_raw": "Lainnya",
                                    "promo_type_label": label_upper,
                                    "use_period_title": True,
                                    "periode_str": periode_str,
                                    "cpn_group": chunk,
                                    "agg_df": agg_df
                                })
                        else:
                            cpn_chunks = [unique_cpns[i:i + MULTI_SLOT_COUNT] for i in range(0, len(unique_cpns), MULTI_SLOT_COUNT)]
                            for chunk in cpn_chunks:
                                slide_jobs.append({
                                    "type": "table_multi",
                                    "title_text": table_title_text,
                                    "cpn_group": chunk,
                                    "agg_df": agg_df
                                })

                    elif cfg["promo_type"] in SINGLE_TABLE_PROMOS:
                        divider_text = f"PROMO {cfg['promo_type'].upper()} ({periode_str})"

                        slide_jobs.append({
                            "type": "divider",
                            "divider_text": divider_text
                        })

                        cpn_chunks = [unique_cpns[i:i + slide5_slots] for i in range(0, len(unique_cpns), slide5_slots)]
                        for chunk in cpn_chunks:
                            slide_jobs.append({
                                "type": "table_slide5",
                                "promo_type_raw": cfg["promo_type"],
                                "promo_type_label": cfg["promo_type"].upper(),
                                "use_period_title": False,
                                "periode_str": periode_str,
                                "cpn_group": chunk,
                                "agg_df": agg_df
                            })

                    else:
                        divider_text = f"PROMO {cfg['promo_type'].upper()} ({periode_str})"
                        table_title_text = f"{entity} RESULT PROMO {cfg['promo_type'].upper()} ({periode_str})"

                        slide_jobs.append({
                            "type": "divider",
                            "divider_text": divider_text
                        })

                        cpn_chunks = [unique_cpns[i:i + MULTI_SLOT_COUNT] for i in range(0, len(unique_cpns), MULTI_SLOT_COUNT)]
                        for chunk in cpn_chunks:
                            slide_jobs.append({
                                "type": "table_multi",
                                "title_text": table_title_text,
                                "cpn_group": chunk,
                                "agg_df": agg_df
                            })

                if not slide_jobs:
                    st.session_state.ppt_result = None
                    for w in empty_warnings:
                        st.warning(f"⚠️ Data tidak ditemukan untuk {w}.")
                    st.error("Tidak ada data yang cocok untuk semua promo yang dipilih. PPT tidak dibuat.")
                    st.stop()

                prs = Presentation(ppt_source)
                initial_slide_count = len(prs.slides)

                divider_tpl_idx = 1      # Slide 2
                table_multi_tpl_idx = 2  # Slide 3
                table_slide5_idx = 4     # Slide 5

                needs_slide5 = any(j["type"] == "table_slide5" for j in slide_jobs)
                if initial_slide_count <= table_multi_tpl_idx:
                    st.error("Template PPT harus memiliki minimal 3 slide.")
                    st.stop()
                if needs_slide5 and initial_slide_count <= table_slide5_idx:
                    st.error("Template PPT harus memiliki Slide 5 untuk layout tabel 1/2 kupon.")
                    st.stop()

                generated_slides = []
                for job in slide_jobs:
                    if job["type"] == "divider":
                        new_slide = duplicate_slide(prs, divider_tpl_idx)
                    elif job["type"] == "table_slide5":
                        new_slide = duplicate_slide(prs, table_slide5_idx)
                    else:
                        new_slide = duplicate_slide(prs, table_multi_tpl_idx)
                    generated_slides.append((new_slide, job))

                for del_idx in range(initial_slide_count - 1, 0, -1):
                    delete_slide(prs, del_idx)

                for slide_num, (slide, job) in enumerate(generated_slides, start=2):
                    if job["type"] == "divider":
                        for shape in slide.shapes:
                            if shape.has_text_frame and "Promo" in shape.text_frame.text:
                                p = shape.text_frame.paragraphs[0]
                                prev_color = RGBColor(255, 255, 255)
                                if p.runs and p.runs[0].font.color and p.runs[0].font.color.type == 1:
                                    prev_color = p.runs[0].font.color.rgb

                                p.text = job["divider_text"]
                                for run in p.runs:
                                    run.font.name = "The Jamsil 3 Regular"
                                    run.font.size = Pt(20)
                                    run.font.bold = True
                                    run.font.color.rgb = prev_color

                    elif job["type"] == "table_multi":
                        title_text = job["title_text"]
                        cpn_group = job["cpn_group"]
                        agg_df = job["agg_df"]

                        for shape in slide.shapes:
                            if shape.has_text_frame and "RESULT PROMO" in shape.text_frame.text:
                                p = shape.text_frame.paragraphs[0]
                                p.text = title_text
                                for run in p.runs:
                                    run.font.name = "The Jamsil 3 Regular"
                                    run.font.size = Pt(15)
                                    run.font.bold = True

                        table_shape = next((s for s in slide.shapes if s.has_table), None)
                        if not table_shape:
                            st.error(f"Tabel tidak ditemukan pada slide ke-{slide_num}.")
                            st.stop()

                        table = table_shape.table
                        normalize_table_font(table)
                        store_rows, total_row_idx = get_store_rows(table)
                        num_rows = len(table.rows)
                        num_cols = len(table.columns)

                        for slot_idx in range(MULTI_SLOT_COUNT):
                            base_col = 2 + (slot_idx * 3)
                            if base_col + 2 >= num_cols:
                                break
                            cpn_name = cpn_group[slot_idx] if slot_idx < len(cpn_group) else None
                            populate_coupon_block(table, base_col, cpn_name, agg_df, store_rows, total_row_idx, num_rows)

                    elif job["type"] == "table_slide5":
                        raw_ptype = job["promo_type_raw"]
                        promo_label = job["promo_type_label"]
                        use_period_title = job.get("use_period_title", False)
                        periode_str = job.get("periode_str", "")
                        cpn_group = job["cpn_group"]
                        agg_df = job["agg_df"]

                        title_shapes = sorted(
                            [s for s in slide.shapes if s.has_text_frame and "RESULT PROMO" in s.text_frame.text],
                            key=lambda s: s.top
                        )
                        table_shapes = sorted(
                            [s for s in slide.shapes if s.has_table],
                            key=lambda s: s.top
                        )

                        expected_tables = len(table_shapes)
                        if expected_tables == 0:
                            st.error(f"Tabel tidak ditemukan pada slide ke-{slide_num} (template Slide 5).")
                            st.stop()

                        for slot_idx in range(expected_tables):
                            cpn_name = cpn_group[slot_idx] if slot_idx < len(cpn_group) else None

                            if slot_idx < len(title_shapes):
                                if use_period_title:
                                    slot_title = f"{entity} RESULT PROMO {promo_label} ({periode_str})"
                                elif cpn_name is not None:
                                    prod_name = extract_product_name(cpn_name, raw_ptype)
                                    slot_title = f"{entity} RESULT PROMO {promo_label} {prod_name}".strip()
                                else:
                                    slot_title = f"{entity} RESULT PROMO {promo_label}"

                                p = title_shapes[slot_idx].text_frame.paragraphs[0]
                                p.text = slot_title
                                for run in p.runs:
                                    run.font.name = "The Jamsil 3 Regular"
                                    run.font.size = Pt(15)
                                    run.font.bold = True

                            table = table_shapes[slot_idx].table
                            normalize_table_font(table)
                            store_rows, total_row_idx = get_store_rows(table)
                            num_rows = len(table.rows)

                            populate_coupon_block(table, 2, cpn_name, agg_df, store_rows, total_row_idx, num_rows)

                output_ppt = BytesIO()
                prs.save(output_ppt)

                total_content_slides = len(prs.slides) - 1
                st.session_state.ppt_result = {
                    "bytes": output_ppt.getvalue(),
                    "file_name": f"Result_Promo_{entity}.pptx",
                    "entity": entity,
                    "total_slides": total_content_slides,
                    "warnings": empty_warnings
                }

            except Exception as e:
                st.session_state.ppt_result = None
                st.error(f"Terjadi kesalahan saat memproses file: {e}")

    # --- TAMPILKAN HASIL & TOMBOL DOWNLOAD PERSISTEN ---
    if st.session_state.ppt_result and st.session_state.ppt_result["entity"] == entity:
        res = st.session_state.ppt_result
        for w in res["warnings"]:
            st.warning(f"⚠️ Data tidak ditemukan untuk {w} (dilewati).")
        st.success(f"Selesai! Total {res['total_slides']} slide (pembatas & tabel) untuk {entity} berhasil dibuat.")
        st.download_button(
            label=f"📥 Download Hasil PPT {entity}",
            data=res["bytes"],
            file_name=res["file_name"],
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True
        )
