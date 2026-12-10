import io
import os
import re
import numpy as np
import pandas as pd
import streamlit as st

STANDARD_FILE = "TH_Ranges_StandatdAttUom.xlsx"

ATM_OFFSET = {"psi": 14.7, "kpa": 101.3, "kgcm2": 1.033, "bar": 1.01325}

# Multipliers: how many [unit] equal 1 kg/cm2
SCALE_FROM_KGCM2 = {
    "kgcm2": 1.0,
    "bar": 0.980665,
    "psi": 14.2233,
    "kpa": 98.0665,
    "mpa": 0.0980665,
    "mbar": 980.665,
    "inh2o": 393.7008,
    "mmh2o": 10000.0,
}

# Multipliers: how many [unit] equal 1 bar (Differential Pressure)
SCALE_FROM_BAR = {
    "bar": 1.0,
    "mbar": 1000.0,
    "kpa": 100.0,
    "mpa": 0.1,
    "psi": 14.5038,
    "kgcm2": 1.019716,
    "inh2o": 401.463,
    "mmh2o": 10197.16,
}

# Displacement / Axial Position / Vibration Displacement -> base: mm
LENGTH_TO_MM = {
    "mm": 1.0, "millimeter": 1.0, "millimetre": 1.0, "millimeters": 1.0, "millimetres": 1.0,
    "micron": 0.001, "microns": 0.001, "micrometer": 0.001, "micrometers": 0.001, "micrometre": 0.001,
    "um": 0.001, "µm": 0.001,
    "mils": 0.0254, "mil": 0.0254, "mil_pp": 0.0254, "mils_pp": 0.0254,
}

# Vibration Velocity -> base: mm/s
VIB_VEL_TO_MMS = {
    "mm/s": 1.0, "mm/sec": 1.0, "millimetres/second": 1.0, "millimeters/second": 1.0,
    "in/s": 25.4, "in/sec": 25.4, "ips": 25.4, "inches/second": 25.4, "inch/second": 25.4,
}

# Vibration Acceleration -> base: G (1 G = 9.80665 m/s² = 9806.65 mm/s²)
VIB_ACC_TO_G = {
    "g": 1.0, "g's": 1.0, "gs": 1.0, "g-force": 1.0, "gravity": 1.0,
    "m/s2": 1 / 9.80665, "m/s^2": 1 / 9.80665, "m/s²": 1 / 9.80665,
    "m/sec2": 1 / 9.80665, "m/sec^2": 1 / 9.80665,
    "meters/second^2": 1 / 9.80665, "metres/second^2": 1 / 9.80665,
    "mm/s2": 1 / 9806.65, "mm/s^2": 1 / 9806.65, "mm/s²": 1 / 9806.65, "mm_per_s2": 1 / 9806.65,
}

TEMP_C = {"deg c", "degc", "c", "°c", "celsius"}
TEMP_F = {"deg f", "degf", "f", "°f", "fahrenheit"}
TEMP_K = {"k", "kelvin"}
TEMP_UNITS = TEMP_C | TEMP_F | TEMP_K

ABBREV_MAP = {
    "HDR": "HEADER", "PRESS": "PRESS", "TEMP": "TEMP", "LVL": "LEVEL",
    "FLTR": "FILTER", "FILT": "FILTER", "FLT": "FILTER", "INL": "INLET",
    "DISCH": "DISCHARGE", "BRG": "BEARING", "VIB": "VIBRATION", "AX": "AXIAL",
    "POS": "POSITION", "SEC": "SECONDARY", "PRI": "PRIMARY", "WND": "WINDING",
    "RUNDOWN": "RUNDOWN", "RUN": "RUN", "DOWN": "DOWN", "SLO": "LO",
    "GB": "GEAR", "GT": "GAS", "TB": "THRUST", "JB": "RADIAL", "RB": "RADIAL",
    "HSS": "GEAR", "LSS": "GEAR",
}


def clean_num(val, decimals=3):
    if val is None or pd.isna(val):
        return np.nan
    res = round(float(val), decimals)
    return int(res) if res.is_integer() else res


def normalize_tokens(text):
    cleaned = re.sub(r"\d+$", "", str(text).upper().strip())
    return {ABBREV_MAP.get(t, t) for t in re.split(r"[^A-Z0-9]+", cleaned) if t}


def is_dp_context(attr, sme_attr="", sheet="", uom_str=""):
    txt = f"{attr} {sme_attr} {sheet}".upper()
    u_up = str(uom_str).strip().upper()
    dp_uoms = {"PSID", "DLTPSI", "KPAD", "KPA(D)", "INCHES_H2O", "INH2O", "MMH2O"}
    return (
        u_up in dp_uoms
        or any(k in txt for k in ("_DP", "DP_", "FILTER DP", "FLTR_DP", "FILT_DP", "FLT_AIR", "DIFF", "SCAVENGE", "STR_DP"))
        or str(attr).upper().endswith("DP")
    )


def parse_pressure_uom(u):
    u = str(u).strip().lower()
    mapping = {
        # Gauge
        "psig": ("psi", "gauge"), "psi(g)": ("psi", "gauge"),
        "kpag": ("kpa", "gauge"), "kpa(g)": ("kpa", "gauge"), "kilopascal(g)": ("kpa", "gauge"),
        "kg/cm2(g)": ("kgcm2", "gauge"), "kgcm2(g)": ("kgcm2", "gauge"),
        "barg": ("bar", "gauge"), "bar(g)": ("bar", "gauge"),
        # Absolute
        "psia": ("psi", "abs"), "psi(a)": ("psi", "abs"),
        "pounds/square_inch_(absolute)": ("psi", "abs"), "pounds/square_inch_absolute": ("psi", "abs"),
        "kpaa": ("kpa", "abs"), "kpa(a)": ("kpa", "abs"), "kpaabs": ("kpa", "abs"),
        "kilopascal(a)": ("kpa", "abs"), "kilopascal": ("kpa", "abs"),
        "kg/cm2(a)": ("kgcm2", "abs"), "kgcm2(a)": ("kgcm2", "abs"),
        "bara": ("bar", "abs"), "bar(a)": ("bar", "abs"),
        # Differential / Neutral
        "psi": ("psi", "neutral"), "psid": ("psi", "neutral"), "dltpsi": ("psi", "neutral"),
        "pounds/square_inch": ("psi", "neutral"), "pounds_force_per_squareinch": ("psi", "neutral"),
        "kpa": ("kpa", "neutral"), "kpad": ("kpa", "neutral"), "kpa(d)": ("kpa", "neutral"),
        "megapascal": ("mpa", "neutral"), "mpa": ("mpa", "neutral"),"lbf/in²": ("psi", "neutral"),
        "kg/cm2": ("kgcm2", "neutral"), "kgcm2": ("kgcm2", "neutral"),
        "bar": ("bar", "neutral"), "mbar": ("mbar", "neutral"), "millibar": ("mbar", "neutral"),
        "inches_h2o": ("inh2o", "neutral"), "inh2o": ("inh2o", "neutral"),
        "mmh2o": ("mmh2o", "neutral"),
    }
    return mapping.get(u, (None, None))


def get_uom_dim(u):
    u = str(u).strip().lower()
    if u in LENGTH_TO_MM:
        return "disp"
    if u in VIB_VEL_TO_MMS:
        return "vel"
    if u in VIB_ACC_TO_G:
        return "acc"
    if u in TEMP_UNITS:
        return "temp"
    return "press" if parse_pressure_uom(u)[0] else u


def convert_value(attr, prop, val, src_uom, tgt_uom, sme_attr="", sheet=""):
    if pd.isna(val):
        return np.nan
    s, t = str(src_uom).strip().lower(), str(tgt_uom).strip().lower()
    if s == t:
        return clean_num(val, 3)

    # 1. Temperature
    if s in TEMP_UNITS and t in TEMP_UNITS:
        c = float(val) if s in TEMP_C else ((float(val) - 32.0) * 5.0 / 9.0 if s in TEMP_F else float(val) - 273.15)
        return clean_num(c if t in TEMP_C else (c * 9.0 / 5.0 + 32.0 if t in TEMP_F else c + 273.15), 2)

    # 2. Vibration / Displacement / Velocity / Acceleration
    if s in LENGTH_TO_MM and t in LENGTH_TO_MM:
        return clean_num(float(val) * LENGTH_TO_MM[s] / LENGTH_TO_MM[t], 3)
    if s in VIB_VEL_TO_MMS and t in VIB_VEL_TO_MMS:
        return clean_num(float(val) * VIB_VEL_TO_MMS[s] / VIB_VEL_TO_MMS[t], 3)
    if s in VIB_ACC_TO_G and t in VIB_ACC_TO_G:
        return clean_num(float(val) * VIB_ACC_TO_G[s] / VIB_ACC_TO_G[t], 3)

    # 3. Pressure & Differential Pressure
    s_fam, s_mode = parse_pressure_uom(s)
    t_fam, t_mode = parse_pressure_uom(t)
    if s_fam and t_fam:
        # Pure multiplicative scaling for DP tags or explicit DP units (PSID, DLTPSI, kPad, inH2O, mmH2O)
        if is_dp_context(attr, sme_attr, sheet, src_uom) or is_dp_context(attr, sme_attr, sheet, tgt_uom):
            res = (float(val) / SCALE_FROM_BAR[s_fam]) * SCALE_FROM_BAR[t_fam]
            return clean_num(res, 1 if t_fam in ("mbar", "kpa", "inh2o", "mmh2o") else 3)

        eff_s = "gauge" if s_mode == "neutral" else s_mode
        eff_t = "gauge" if t_mode == "neutral" else t_mode
        kg_src = float(val) / SCALE_FROM_KGCM2[s_fam]

        if eff_s == "gauge" and eff_t == "abs":
            if t_fam == "psi":
                base = round(kg_src * 14.2233) if "Threshold" in prop else round(kg_src * 14.2233, 1)
                return clean_num(base + ATM_OFFSET["psi"], 1)
            if t_fam == "kpa":
                base = round(kg_src * 98.0665) if "Threshold" in prop else round(kg_src * 98.0665, 1)
                return clean_num(base + ATM_OFFSET["kpa"], 1)
            kg_tgt = round(kg_src, 3) + ATM_OFFSET["kgcm2"]
        elif eff_s == "abs" and eff_t == "gauge":
            kg_tgt = round(kg_src, 3) - ATM_OFFSET["kgcm2"]
        else:
            kg_tgt = kg_src

        if t_fam == "kgcm2":
            return clean_num(kg_tgt, 3)
        if t_fam == "bar":
            return clean_num(kg_tgt * SCALE_FROM_KGCM2["bar"], 3)
        if t_fam == "mpa":
            return clean_num(kg_tgt * SCALE_FROM_KGCM2["mpa"], 4)
        if t_fam == "psi":
            r = round(kg_tgt * 14.2233) if eff_t == "gauge" else round(kg_tgt * 14.2233, 1)
            return clean_num(r, 0 if eff_t == "gauge" else 1)
        if t_fam == "kpa":
            r = round(kg_tgt * 98.0665) if eff_t == "gauge" else round(kg_tgt * 98.0665, 1)
            return clean_num(r, 0 if eff_t == "gauge" else 1)
        if t_fam in ("mbar", "inh2o", "mmh2o"):
            return clean_num(kg_tgt * SCALE_FROM_KGCM2[t_fam], 1)

    raise ValueError(f"Incompatible conversion: {src_uom} -> {tgt_uom}")


@st.cache_data
def load_tag_master(std_path):
    sheets = pd.read_excel(std_path, sheet_name=None)
    sme = sheets["SME"].copy()
    sme.columns = sme.columns.str.strip()
    limits = ["ThresholdLowLimit", "ThresholdHighLimit", "RangeLow", "RangeHigh"]
    for col in ["Sub System", "SheetName", "Attribute", "UOM"]:
        sme[col] = sme[col].astype(str).str.strip()

    melted = sme.melt(
        id_vars=["Sub System", "SheetName", "Attribute", "UOM"],
        value_vars=[c for c in limits if c in sme.columns],
        var_name="Property",
        value_name="Value",
    )
    melted["Value"] = pd.to_numeric(melted["Value"], errors="coerce")
    melted = melted.dropna(subset=["Value"])

    sme_lookup, sheet_meta = {}, {}
    for _, r in melted.iterrows():
        sme_lookup.setdefault((r["SheetName"], r["Sub System"], r["Attribute"], r["Property"]), []).append((r["UOM"], r["Value"]))
        sheet_meta.setdefault(r["SheetName"], set()).add((r["Sub System"], r["Attribute"]))

    tag_lookup = {}
    for tab, df in sheets.items():
        tab = tab.strip()
        if tab == "SME" or tab not in sheet_meta:
            continue
        df.columns = df.columns.str.strip()
        if "AttributeName" not in df.columns:
            continue

        pairs = list(sheet_meta[tab])
        for tag in df["AttributeName"].dropna().astype(str).str.strip().unique():
            if len(pairs) == 1:
                matched = pairs
            else:
                t_tok = normalize_tokens(tag)
                scored = []
                for sub, attr in pairs:
                    a_tok = normalize_tokens(attr)
                    ov = len(t_tok & a_tok) + (2 if "RUNDOWN" in t_tok and "RUNDOWN" in a_tok else (-2 if "RUNDOWN" in a_tok else 0))
                    scored.append((ov, sub, attr))
                mx = max(x[0] for x in scored)
                matched = [(s, a) for ov, s, a in scored if ov == mx and ov > 0]

            for sub, attr in matched:
                for prop in limits:
                    for uom, val in sme_lookup.get((tab, sub, attr, prop), []):
                        tag_lookup.setdefault((tag, prop), []).append({"uom": uom, "val": val, "sheet": tab, "sub": sub, "attr": attr})
    return tag_lookup


def process_target(std_path, target_file):
    tag_lookup = load_tag_master(std_path)
    t_sheets = pd.read_excel(target_file, sheet_name=None)

    # 1. Assets sheet: set Action = "None" (string so Excel displays None instead of blank)
    assets_df = t_sheets["Assets"].copy()
    assets_df.columns = assets_df.columns.str.strip()
    if "Action" in assets_df.columns:
        assets_df["Action"] = "None"

    # 2. Asset Attribute Mappings: filter Data Concentrator & non-blank Unit, set Action = "None"
    aam_df = t_sheets["Asset Attribute Mappings"].copy()
    aam_df.columns = aam_df.columns.str.strip()
    name_col = next(c for c in aam_df.columns if c.lower() == "name" or c.lower().startswith("attribute name"))
    asset_col = next(c for c in aam_df.columns if c.lower() == "asset" or c.lower().startswith("asset name"))
    ds_col = next((c for c in aam_df.columns if c.lower() == "read datasource"), None)
    uom_col = next((c for c in aam_df.columns if c.lower() == "unit"), None) or next((c for c in aam_df.columns if c.lower() == "engineering unit"), None)

    valid_pairs, fallback_uom, mask = set(), {}, []
    for _, r in aam_df.iterrows():
        a_val = str(r[name_col]).strip() if pd.notna(r[name_col]) else ""
        s_val = str(r[asset_col]).strip() if pd.notna(r[asset_col]) else ""
        ds_ok = (str(r[ds_col]).strip().lower() == "data concentrator") if (ds_col and pd.notna(r[ds_col])) else True
        u_val = str(r[uom_col]).strip() if (uom_col and pd.notna(r[uom_col])) else ""
        ok = bool(a_val and s_val and a_val.lower() != "nan" and ds_ok and u_val and u_val.lower() != "nan")
        mask.append(ok)
        if ok:
            valid_pairs.add((s_val, a_val))
            fallback_uom[(s_val, a_val)] = u_val
    aam_df = aam_df[mask].copy()
    if "Action" in aam_df.columns:
        aam_df["Action"] = "None"

    # 3. Attribute Property Mappings: convert & populate Value, drop null Value rows
    apm_df = t_sheets["Attribute Property Mappings"].copy()
    apm_df.columns = apm_df.columns.str.strip()
    vals = []
    for _, r in apm_df.iterrows():
        prop = str(r["Property Name"]).strip() if pd.notna(r["Property Name"]) else ""
        tag = str(r["Attribute Type Name"]).strip() if pd.notna(r["Attribute Type Name"]) else ""
        asset = str(r["Asset Name"]).strip() if pd.notna(r["Asset Name"]) else ""

        if (asset, tag) not in valid_pairs or (tag, prop) not in tag_lookup:
            vals.append(np.nan)
            continue

        row_u = str(r["Unit"]).strip() if "Unit" in apm_df.columns and pd.notna(r["Unit"]) else ""
        tgt_uom = row_u if (row_u and row_u.lower() != "nan") else fallback_uom.get((asset, tag), "")

        cands = tag_lookup[(tag, prop)]
        tgt_uom = tgt_uom or cands[0]["uom"]
        comb_tok = normalize_tokens(f"{tag} {asset}")
        tgt_dim = get_uom_dim(tgt_uom)

        best = max(cands, key=lambda c: (50 if get_uom_dim(c["uom"]) == tgt_dim else 0) + len(comb_tok & normalize_tokens(c["sub"])) * 10 + (5 if c["uom"].lower() == tgt_uom.lower() else 0))
        try:
            vals.append(convert_value(tag, prop, best["val"], best["uom"], tgt_uom, best["attr"], best["sheet"]))
        except ValueError:
            vals.append(np.nan)

    apm_df["Value"] = pd.Series(vals, index=apm_df.index).replace(r"^\s*$", np.nan, regex=True)
    apm_df = apm_df.dropna(subset=["Value"])

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        assets_df.to_excel(writer, sheet_name="Assets", index=False)
        aam_df.to_excel(writer, sheet_name="Asset Attribute Mappings", index=False)
        apm_df.to_excel(writer, sheet_name="Attribute Property Mappings", index=False)
    buf.seek(0)
    return buf, assets_df, aam_df, apm_df


st.set_page_config(page_title="Standard Property UOM Mapper", layout="wide")
st.title("Standard Property UOM Mapper")

std_source = STANDARD_FILE if os.path.exists(STANDARD_FILE) else st.file_uploader("Upload Standard Excel (TH_Ranges_StandatdAttUom.xlsx)", type=["xlsx"])
target_file = st.file_uploader("Upload Target Deployment Excel", type=["xlsx"])

if std_source and target_file:
    if st.button("Generate Populated Excel", type="primary"):
        with st.spinner("Mapping & converting UOM limits..."):
            output_buf, assets_out, aam_out, apm_out = process_target(std_source, target_file)

        st.success(f"Done! Assets: {len(assets_out)} | Asset Attribute Mappings: {len(aam_out)} | Attribute Property Mappings: {len(apm_out)}")
        st.dataframe(apm_out.head(20), use_container_width=True)
        st.download_button(
            label="Download Populated Excel",
            data=output_buf,
            file_name=f"Populated_{target_file.name}",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
