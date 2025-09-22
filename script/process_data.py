# -*- coding: utf-8 -*-
"""
ETL para Prueba Técnica
-----------------------
- Lee el XLSX con pestañas de prospectos y campañas (Loxo + Sourcewhale)
- Limpia y normaliza texto/booleans
- Garantiza integridad referencial (todo email de Events existe en Prospects)
- Calcula "recommended_next_step"
- Exporta CSVs con el mismo esquema que ya usa Power BI:
    out/Prospects.csv
    out/Campaigns.csv
    out/Events.csv
    out/Prospects_Recommended.csv
"""

import pandas as pd
import numpy as np
from pathlib import Path

# === CONFIGURACIÓN ===
SRC_XLSX = "./bd/Prueba técnica.xlsx"      # archivo fuente 
OUT_DIR = Path("out")                 # carpeta de salida para no tocar el PBIX
OUT_DIR.mkdir(exist_ok=True)

# Pestañas con bases de prospectos (mismo layout)
PROSPECT_SHEETS = ["BEAUTY", "FASHION", "MLM", "WELLNESS"]

# Pestañas de campañas (Loxo)
LOXO_SHEETS = [
    "NL FEBRUARY 2025 - loxo",
    "NC FASHION JANUARY 2025 - loxo",
]

# Pestañas de campañas (Sourcewhale)
SRCWHALE_SHEETS = [
    "NC BEAUTY MARCH 2025 srcwhale",
    "NC WELLNESS APRIL 2025 srcwhale",
    "NC MLM FEB 2025 srcwhale",
    "IP BEAUTY JUNE 2025",
]

# ---------- HELPERS / UTILIDADES ----------

def norm_cols(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza nombres de columnas: trim + minúsculas (facilita mapeo)."""
    df.columns = [c.strip().lower() for c in df.columns]
    return df

# Expresiones que consideramos "vacías" en texto (evita que lleguen (Blank) a PBI)
NULL_RE = r'^\s*(?:-|—|na|n/?a|null|none|nan)?\s*$'

def clean_text(s: pd.Series) -> pd.Series:
    """
    Limpia strings:
    - quita espacios invisibles (zero-width)
    - .strip()
    - convierte NA/N/A/-/None a NaN (usando NULL_RE)
    """
    return (
        s.astype(str)
         .str.replace('\u200b', '', regex=False)  # zero-width char
         .str.strip()
         .replace(NULL_RE, np.nan, regex=True)
    )

def clean_and_lower_email(s: pd.Series) -> pd.Series:
    """Limpia texto y lo pasa a minúsculas (clave de join por email)."""
    s = clean_text(s)
    return s.str.lower()

def classify_campaign(name: str) -> str:
    """
    Clasifica el nombre de campaña en: 'Impact Player' / 'Newsletter' / 'New Clients'.
    - Reglas basadas en substrings del nombre (IP, NL, NC, mes, etc.).
    """
    n = str(name).lower()
    if "impact player" in n or n.startswith("ip ") or " ip " in n:
        return "Impact Player"
    if "nl " in n or "newsletter" in n or "february" in n or "q" in n:
        return "Newsletter"
    if "nc " in n or "new clients" in n:
        return "New Clients"
    if any(k in n for k in ["beauty","fashion","wellness","mlm"]):
        return "New Clients"
    return "New Clients"

def to_bool(x):
    """
    Normaliza valores booleanos desde 1/0, yes/no, true/false, si/sí → True/False.
    Por defecto, NaN → False (evita nulos en PBI).
    """
    if pd.isna(x): 
        return False
    s = str(x).strip().lower()
    return s in ("1","true","yes","y","si","sí")

# ---------- 1) PROSPECTS: unión, limpieza y deduplicación ----------

prospects_list = []
for sh in PROSPECT_SHEETS:
    # Lee cada hoja de prospectos con dtype=str para no perder ceros, etc.
    df = pd.read_excel(SRC_XLSX, sheet_name=sh, dtype=str)
    df = norm_cols(df)

    # Validación mínima: que estén todas las columnas esperadas
    required = ["name","last name","email","phone","linkedin","title",
                "company","revenue","employees","industry","global stage"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"La hoja {sh} no tiene columnas: {missing}")

    # Limpieza de texto en campos clave (menos email, que tiene función propia)
    for col in ["name","last name","phone","linkedin","title",
                "company","revenue","employees","industry","global stage"]:
        df[col] = clean_text(df[col])

    # Email normalizado y filtrado (sin email no hay clave para correlacionar)
    df["email"] = clean_and_lower_email(df["email"])
    df = df[df["email"].notna()] 

    # Si industry viene vacío, usamos el nombre de la hoja como fallback
    df["industry"] = df["industry"].fillna(sh.title())
    prospects_list.append(df)

# Unimos todas las hojas de prospectos
prospects_raw = pd.concat(prospects_list, ignore_index=True)

# Reglas para priorizar el GLOBAL STAGE “más avanzado” al deduplicar por email
stage_order = {"CLIENT": 3, "APPROACHING": 2, "COLD": 1}
def stage_rank(x): 
    return stage_order.get(str(x).strip().upper(), 0)

# Dedupe: nos quedamos con el registro de mayor rango por email
prospects_raw["__rank"] = prospects_raw["global stage"].map(stage_rank)
prospects = (
    prospects_raw
      .sort_values(["email","__rank"], ascending=[True, False])
      .drop_duplicates("email", keep="first")
      .drop(columns="__rank")
)

# Rellenos controlados para evitar (Blank) en PBI
prospects["company"] = prospects["company"].fillna("Unknown company")
prospects["global stage"] = prospects["global stage"].fillna("UNKNOWN")

# ---------- 2) EVENTS: lectura Loxo + Sourcewhale, normalización y unión ----------

# 2.a) LOXO
loxo_frames = []
for sh in LOXO_SHEETS:
    df = pd.read_excel(SRC_XLSX, sheet_name=sh, dtype=str)
    df = norm_cols(df)
    # Limpieza de campos relevantes
    for col in ["campaign","email","name","phone","title","company","location","address",
                "city","state","zip","country","last stage","failed","email open","click","email replied"]:
        if col in df.columns: 
            df[col] = clean_text(df[col])
    # Renombrado al esquema común de events
    df = df.rename(columns={"campaign":"campaign_name",
                            "email open":"opened",
                            "click":"clicked",
                            "email replied":"replied"})
    df["platform"] = "loxo"   # marcamos plataforma de origen
    loxo_frames.append(df)

loxo = pd.concat(loxo_frames, ignore_index=True) if loxo_frames else pd.DataFrame()

# 2.b) SOURCEWHALE
sw_frames = []
for sh in SRCWHALE_SHEETS:
    df = pd.read_excel(SRC_XLSX, sheet_name=sh, dtype=str)
    df = norm_cols(df)
    # Limpieza de campos relevantes
    for col in ["nc campaign","emails","opens","clicks","replied","company","linkedin","phone number","job title","stage"]:
        if col in df.columns: 
            df[col] = clean_text(df[col])

    # Algunas exportaciones traen 'emails' con varios correos; tomamos el primero
    if "emails" in df.columns and "email" not in df.columns:
        df["email"] = df["emails"].astype(str).str.split(",").str[0].str.strip()

    # Renombrado al esquema común de events
    rename_map = {"nc campaign":"campaign_name","opens":"opened","clicks":"clicked",
                  "replied":"replied","job title":"title","phone number":"phone",
                  "linkedin":"linkedin","company":"company","stage":"last_stage"}
    for k,v in rename_map.items():
        if k in df.columns: 
            df = df.rename(columns={k:v})

    # Si no existe 'replied' en la exportación, lo creamos como False
    if "replied" not in df.columns:
        df["replied"] = False

    df["platform"] = "sourcewhale"   # marcamos plataforma de origen
    sw_frames.append(df)

sw = pd.concat(sw_frames, ignore_index=True) if sw_frames else pd.DataFrame()

# 2.c) Unión LOXO + SW y normalización final
events_raw = pd.concat([loxo, sw], ignore_index=True)
events_raw = norm_cols(events_raw)

# Limpieza de texto en campos clave + normalización de email
for col in ["campaign_name","platform"]:
    if col in events_raw.columns: 
        events_raw[col] = clean_text(events_raw[col])

if "email" not in events_raw.columns:
    raise ValueError("No se encontró columna 'email' en eventos combinados.")

events_raw["email"] = clean_and_lower_email(events_raw["email"])

# Eliminamos eventos inválidos (sin email o sin nombre de campaña)
events_raw = events_raw[events_raw["email"].notna()]
events_raw = events_raw[events_raw["campaign_name"].notna()]

# Booleans bien tipados
for c in ["opened","clicked","replied"]:
    if c not in events_raw.columns: 
        events_raw[c] = False
    events_raw[c] = events_raw[c].apply(to_bool)

# Tipo de campaña calculado desde el nombre + plataforma sin vacíos
events_raw["campaign_type"] = events_raw["campaign_name"].apply(classify_campaign)
events_raw["platform"] = events_raw["platform"].fillna("unknown")

# Hechos de eventos (esquema final) + dedupe para quitar ruido exacto
events = events_raw[["email","campaign_name","campaign_type","platform","opened","clicked","replied"]].copy()
events = events.drop_duplicates(subset=["email","campaign_name","platform","opened","clicked","replied"], keep="last")

# Catálogo de campañas para slicers (sin blanks) — derivado de events_raw
campaigns = (
    events_raw[["campaign_name","campaign_type","platform"]]
      .dropna(subset=["campaign_name"])
      .drop_duplicates()
      .sort_values("campaign_name")
)
campaigns["campaign_type"] = campaigns["campaign_type"].fillna("Unknown")
campaigns["platform"]      = campaigns["platform"].fillna("unknown")

# ---------- 2.1) Integridad referencial ----------
# Si un email aparece en Events pero no en Prospects, lo agregamos como "Unknown"
# Esto elimina la "fila en blanco" que genera (Blank) en slicers por claves huérfanas.
event_emails = pd.Series(events["email"].unique())
missing_emails = event_emails[~event_emails.isin(prospects["email"])]

if len(missing_emails) > 0:
    supp = pd.DataFrame({
        "name":           [np.nan]*len(missing_emails),
        "last name":      [np.nan]*len(missing_emails),
        "email":          missing_emails,
        "phone":          [np.nan]*len(missing_emails),
        "linkedin":       [np.nan]*len(missing_emails),
        "title":          [np.nan]*len(missing_emails),
        "company":        ["Unknown company"]*len(missing_emails),
        "revenue":        [np.nan]*len(missing_emails),
        "employees":      [np.nan]*len(missing_emails),
        "industry":       ["Unknown"]*len(missing_emails),
        "global stage":   ["UNKNOWN"]*len(missing_emails),
    })
    prospects = pd.concat([prospects, supp], ignore_index=True).drop_duplicates("email", keep="first")

# ---------- 3) Reglas de negocio: recommended_next_step ----------
# Agregados por email para New Clients e Impact Player
nc = events.query('campaign_type == "New Clients"').copy()
agg_nc = (nc.groupby("email")
            .agg(opened_any=("opened","max"),
                 clicked_any=("clicked","max"),
                 replied_any=("replied","max"))
            .reset_index())

ip = events.query('campaign_type == "Impact Player"').copy()
agg_ip = (ip.groupby("email")
            .agg(ip_replied_any=("replied","max"))
            .reset_index())

# Enriquecemos Prospects con señales de comportamiento de campañas
pros_enriched = (
    prospects
      .merge(agg_nc, on="email", how="left")
      .merge(agg_ip, on="email", how="left")
)

# Relleno False en flags para evitar nulos
for c in ["opened_any","clicked_any","replied_any","ip_replied_any"]:
    if c in pros_enriched.columns: 
        pros_enriched[c] = pros_enriched[c].fillna(False)

def recommend(row):
    """
    Lógica de siguiente paso:
    - Si respondió en IP (o en cualquier campaña) → Handoff a Ventas
    - Si en NC abrió + clickeó → Mover a Impact Player
    - Si en NC abrió sin clic → Follow-up NC
    - En otro caso → Mantener en NC / A/B test
    """
    if row.get("ip_replied_any", False): 
        return "Handoff a Ventas"
    if row.get("replied_any", False):   
        return "Handoff a Ventas"
    if row.get("opened_any", False) and row.get("clicked_any", False): 
        return "Mover a Impact Player"
    if row.get("opened_any", False) and not row.get("clicked_any", False): 
        return "Follow-up NC"
    return "Mantener en NC / A/B test"

pros_enriched["recommended_next_step"] = pros_enriched.apply(recommend, axis=1)

# ---------- 4) EXPORTS (mismo esquema esperado por tu PBIX) ----------

# Renombrado para Prospects.csv (mantiene tus headers actuales)
prospects_export = prospects.rename(columns={
    "name":"first_name",
    "last name":"last_name",
    "global stage":"global_stage"
})

# Orden de columnas para que el PBIX no se rompa
prospects_cols = ["first_name","last_name","email","phone","linkedin","title",
                  "company","revenue","employees","industry","global_stage"]
prospects_export = prospects_export.reindex(columns=prospects_cols)

events_cols    = ["email","campaign_name","campaign_type","platform","opened","clicked","replied"]
campaigns_cols = ["campaign_name","campaign_type","platform"]

events    = events.reindex(columns=events_cols)
campaigns = campaigns.reindex(columns=campaigns_cols)

# Escritura de CSVs (se sobreescriben, pero con el mismo esquema)
prospects_export.to_csv(OUT_DIR / "Prospects.csv", index=False)
campaigns.to_csv(OUT_DIR / "Campaigns.csv", index=False)
events.to_csv(OUT_DIR / "Events.csv", index=False)
pros_enriched.to_csv(OUT_DIR / "Prospects_Recommended.csv", index=False)

print("Listo ✅ Archivos actualizados en 'out/': Prospects.csv, Campaigns.csv, Events.csv, Prospects_Recommended.csv")
