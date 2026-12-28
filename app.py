"""
Tablero RMM MedGlobal · Brigada de Salud San Pablo, Santa Elena · Emergencia El Niño 2026
Lee los datos del formulario Kobo «RMM MedGlobal · Brigada de Salud San Pablo, Santa Elena · Emergencia El Niño 2026»
(rmm_ecuador_san_pablo_2026) y se actualiza solo. Mismo modelo del tablero de Medellín y Bello.

- Modo EN VIVO: si existen los Secrets KOBO_TOKEN y KOBO_ASSET_UID.
- Modo DEMO: si no hay credenciales, genera datos de prueba con los códigos reales de formulario.xlsx.

El formulario tiene dos tipos de registro que se unen por la variable «clave_paciente»:
  · basico   → un registro por paciente (admisión: datos sociodemográficos, triaje)
  · atencion → uno o varios registros por paciente (consulta, enfermería, POCUS, ViEpi, etc.)
"""
import base64
import hashlib
import html
import re
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
import streamlit.components.v1 as components

# ============================================================================
# CONFIGURACIÓN
# ============================================================================
st.set_page_config(page_title="RMM MedGlobal · Brigada de Salud San Pablo, Santa Elena", page_icon="🩺", layout="wide")

MINUTOS_ACTUALIZACION = 10          # cada cuántos minutos se vuelven a pedir datos a Kobo
BASE = Path(__file__).parent
XLSFORM = BASE / "formulario.xlsx"
LOGOS = BASE / "medglobal_logo.png"   # logo MedGlobal del encabezado
IDIOMA_INICIAL = "es"               # "es" = español · "en" = inglés

# VERSIÓN PÚBLICA: True = sin comentarios textuales de PQR ni detalle de casos individuales.
# Cambia a False SOLO si el tablero es privado (Streamlit → Settings → Sharing → Only specific people).
VERSION_PUBLICA = True

# Metas de la brigada (opcional). Si se dejan vacías ({}), la sección «Avance frente a metas» no se muestra.
# Ejemplo: METAS = {"personas": 600, "atenciones": 1500, "remitidos": 60, "pcd": 30, "ssr": 80}
METAS = {}

# Nombres cortos para cantón y sitio (en el formulario el cantón es un cálculo y no trae etiqueta)
ZONA = "America/Guayaquil"          # hora de Ecuador
NOMBRES_FIJOS = {
    "municipio": {"santa_elena": "Santa Elena"},
    "sede": {"albergue_san_pablo": "Albergue Comuna San Pablo", "barrios_san_pablo_29": "Barrios San Pablo · día 2",
             "barrios_san_pablo_30": "Barrios San Pablo · día 3"},
}
# Diagnósticos que se vigilan de forma especial por la emergencia de El Niño
DX_EMERGENCIA = ["viral_resp", "bact_resp", "eda", "deshidratacion", "dermatitis", "micotica", "escabiosis", "pioderma",
                 "conjuntivitis", "dengue", "leptospirosis", "malaria", "herida", "trauma", "mordedura", "estres_agudo"]

# Colores institucionales MedGlobal (azul del logo y azul oscuro del texto)
NAVY = "#1F2A5C"
NAVY_OSC = "#15143F"
TEAL = "#5470AC"
TEAL_OSC = "#3E5690"
AZUL = "#2E77AE"
AZUL_CLARO = "#A9BBE0"
GRIS = "#C9D2DB"
AMBAR = "#E3A33B"
ROJO = "#D9534F"
VERDE = "#3FA06B"

# Datos personales que NUNCA se muestran (se eliminan apenas se cargan los datos)
COLUMNAS_SENSIBLES = ["registrador_otro", "profesional_otro", "interprete_otro", "nombre_completo", "numero_documento", "numero_documento_conf", "numero_e", "numero_e_conf",
                      "ficha", "ficha_e", "telefono", "fecha_nac", "uic", "obs_clinicas", "pqr_texto",
                      "motivo_otro", "diagnostico_otro", "med_otro", "lab_otra", "ssr_otra", "enf_otro",
                      "pocus_hallazgo", "ekg_hallazgo", "pais_otro", "residencia_otro", "cargo_otro",
                      "especialidad_otra", "tipo_documento_otro", "ref_servicio_otro", "ref_ips_destino", "barrio_texto"]

ENO = [("vih", "VIH", "HIV"), ("sifilis", "Sífilis", "Syphilis"), ("hepb", "Hepatitis B", "Hepatitis B"),
       ("hepc", "Hepatitis C", "Hepatitis C"), ("dengue", "Dengue", "Dengue"), ("malaria", "Malaria", "Malaria"),
       ("tb", "Tuberculosis (baciloscopia)", "Tuberculosis (smear)")]


def secreto(nombre, defecto=None):
    try:
        return st.secrets[nombre]
    except Exception:
        return defecto


TOKEN = secreto("KOBO_TOKEN")
ASSET_UID = secreto("KOBO_ASSET_UID")
SERVIDOR = secreto("KOBO_SERVER", "https://kf.kobotoolbox.org").rstrip("/")
MODO_DEMO = not (TOKEN and ASSET_UID)


# ============================================================================
# ETIQUETAS
# ============================================================================
@st.cache_data(show_spinner=False)
def etiquetas_desde_xlsform(ruta):
    """{idioma: {variable: {codigo: etiqueta}}} leyendo el XLSForm."""
    survey = pd.read_excel(ruta, sheet_name="survey")
    choices = pd.read_excel(ruta, sheet_name="choices")
    var_a_lista = {}
    for _, r in survey.iterrows():
        tipo = str(r["type"])
        if tipo.startswith(("select_one ", "select_multiple ")):
            var_a_lista[r["name"]] = tipo.split(" ", 1)[1].strip()
    salida = {}
    for idioma, col in (("es", "label::Español (es)"), ("en", "label::English (en)")):
        col = col if col in choices else "label::Español (es)"
        por_lista = {}
        for _, r in choices.iterrows():
            por_lista.setdefault(r["list_name"], {})[str(r["name"])] = r[col]
        salida[idioma] = {v: por_lista.get(l, {}) for v, l in var_a_lista.items()}
    return salida


@st.cache_data(ttl=MINUTOS_ACTUALIZACION * 60, show_spinner=False)
def etiquetas_desde_kobo():
    """Igual, pero leyendo el formulario desplegado en Kobo (siempre al día)."""
    r = requests.get(f"{SERVIDOR}/api/v2/assets/{ASSET_UID}/", headers={"Authorization": f"Token {TOKEN}"},
                     params={"format": "json"}, timeout=60)
    r.raise_for_status()
    contenido = r.json()["content"]
    idiomas = [str(t or "") for t in contenido.get("translations", [None])]
    i_en = next((i for i, t in enumerate(idiomas) if "english" in t.lower()), 0)
    i_es = next((i for i, t in enumerate(idiomas) if "espa" in t.lower()), 0)
    var_a_lista = {q["name"]: q["select_from_list_name"]
                   for q in contenido["survey"] if "select_from_list_name" in q and "name" in q}
    salida = {}
    for idioma, i in (("es", i_es), ("en", i_en)):
        por_lista = {}
        for c in contenido.get("choices", []):
            lab = c.get("label", [c["name"]])
            por_lista.setdefault(c["list_name"], {})[c["name"]] = lab[i] if i < len(lab) and lab[i] else lab[0]
        salida[idioma] = {v: por_lista.get(l, {}) for v, l in var_a_lista.items()}
    return salida


# ============================================================================
# DATOS
# ============================================================================
@st.cache_data(ttl=MINUTOS_ACTUALIZACION * 60, show_spinner="Descargando datos de Kobo…")
def datos_desde_kobo():
    url = f"{SERVIDOR}/api/v2/assets/{ASSET_UID}/data/"
    params = {"format": "json", "limit": 1000}
    filas = []
    while url:                                   # Kobo pagina los resultados
        r = requests.get(url, headers={"Authorization": f"Token {TOKEN}"}, params=params, timeout=120)
        r.raise_for_status()
        js = r.json()
        filas.extend(js["results"])
        url, params = js.get("next"), None
    df = pd.json_normalize(filas)
    df.columns = [c.split("/")[-1] for c in df.columns]   # "b_basico/g_datos/sexo" -> "sexo"
    return df.loc[:, ~df.columns.duplicated()]


@st.cache_data(show_spinner=False)
def datos_demo(n=330, semilla=11):
    """Datos inventados con los códigos reales del formulario, solo para probar el tablero."""
    rng = np.random.default_rng(semilla)
    et = etiquetas_desde_xlsform(XLSFORM)["es"]
    dias = ["2026-12-28", "2026-12-29", "2026-12-30"]
    sede_dia = {"2026-12-28": "albergue_san_pablo", "2026-12-29": "barrios_san_pablo_29", "2026-12-30": "barrios_san_pablo_30"}
    barrios = ["Centro", "La Playita", "Nueva Esperanza", "San Pedro", "Las Brisas"]
    cods = lambda var, sin=(): [c for c in et.get(var, {}) if c not in sin]
    frec = ["fiebre", "tos", "diarrea", "erupcion_cutanea", "prurito", "herida", "dolor_cabeza", "dolor_abdominal",
            "congestion_nasal", "dolor_garganta", "renovacion_formula", "picadura"]
    motivos = cods("motivo_consulta", ("otro",))
    p_mot = np.array([6.0 if m in frec else 1.0 for m in motivos]); p_mot /= p_mot.sum()
    dx_comunes = ["viral_resp", "eda", "dermatitis", "micotica", "escabiosis", "parasitosis", "hipertension", "pioderma",
                  "herida", "conjuntivitis", "itu", "diabetes", "estres_agudo", "bact_resp", "gastritis", "anemia", "dengue",
                  "mordedura", "lumbalgia", "deshidratacion", "leptospirosis", "ansiedad", "vaginosis", "sin_patologia"]
    pesos_dx = np.linspace(3, 0.4, len(dx_comunes)); pesos_dx /= pesos_dx.sum()
    labs = ["glucometria", "hemoglobina", "embarazo", "dengue", "uroanalisis", "vih", "sifilis", "hepatitis_b", "malaria"]
    p_lab = np.array([6, 3, 2, 3, 2, 1.5, 1.5, 1, 0.8]); p_lab /= p_lab.sum()
    meds = cods("med_tipo", ("otro", "no_entrego"))
    medicos, estudiantes = ["med_1", "med_2", "med_3", "med_4"], ["est_1", "est_2", "est_3", "est_4"]
    filas = []
    for i in range(n):
        dia = rng.choice(dias, p=[0.30, 0.36, 0.34])
        sede = sede_dia[dia]
        sexo = "f" if rng.random() < 0.58 else "m"
        edad = int(np.clip(rng.gamma(1.3, 24), 0, 92))
        grupo = ("w" if edad >= 18 else "g") if sexo == "f" else ("m" if edad >= 18 else "b")
        consent = "si" if rng.random() < 0.95 else "no"
        doc = "partida_nac" if edad < 3 and rng.random() < 0.5 else rng.choice(["cedula", "doc_ven", "pasaporte", "sin_doc"], p=[0.9, 0.05, 0.02, 0.03])
        clave = f"D-{1_000_000_000 + i}" if consent == "si" and doc != "sin_doc" else f"F-2401-{dia[2:].replace('-', '')}-{i % 999 + 1}"
        prin = "albergada" if sede == "albergue_san_pablo" and rng.random() < 0.85 else \
            rng.choice(["damnificada", "desp", "acog", "migr", "refu", "otra", "ninguna"], p=[0.45, 0.10, 0.25, 0.05, 0.01, 0.09, 0.05])
        mef = sexo == "f" and 11 <= edad <= 55
        gest = "si" if mef and rng.random() < 0.08 else ("no" if mef else np.nan)
        lact = ("si" if rng.random() < 0.1 else "no") if mef and gest != "si" else np.nan
        pcd = "si" if rng.random() < (0.12 if edad >= 60 else 0.04) else "no"
        base = dict(fecha_actividad=dia, provincia="santa_elena", municipio="santa_elena", sede=sede, clave_paciente=clave,
                    barrio=np.nan if sede == "albergue_san_pablo" else rng.choice(barrios))
        filas.append({**base, "tipo_registro": "basico", "registrador": rng.choice(estudiantes), "consentimiento": consent,
                      "tipo_documento": doc, "sexo": sexo, "edad": edad, "grupo": grupo,
                      "pais_origen": "venezuela" if doc == "doc_ven" else "ecuador",
                      "residencia": "san_pablo" if rng.random() < 0.9 else "otra_comuna", "poblacion": prin, "poblacion_principal": prin,
                      "etnia": rng.choice(["mestiza", "montubia", "afro", "indigena", "blanca", "ninguna", "no_responde"],
                                          p=[0.62, 0.2, 0.06, 0.03, 0.02, 0.04, 0.03]),
                      "afiliacion": "si" if rng.random() < 0.35 else "no", "gestante": gest, "lactante": lact,
                      "prioridad_atencion": rng.choice(["alta", "media", "baja"], p=[0.05, 0.45, 0.50]),
                      "servicios_previstos": "triaje medicina", "pcd": pcd, "ind_atenciones": 1, "ind_persona": 1})
        dxs = list(rng.choice(dx_comunes, size=rng.integers(1, 3), replace=False, p=pesos_dx))
        if gest == "si":
            dxs = ["embarazo"] + dxs[:1]
        lab = " ".join(rng.choice(labs, size=rng.integers(1, 3), replace=False, p=p_lab)) if rng.random() < 0.45 else np.nan
        if gest == "si" and pd.isna(lab):
            lab = "vih sifilis"
        pocus_c = (rng.choice(["abdominal", "pulmonar", "tejidos"]) if rng.random() < 0.05 else np.nan) if gest != "si" else np.nan
        pdx = [k for k, v in (("laboratorio", lab), ("pocus", pocus_c)) if pd.notna(v)]
        med = " ".join(rng.choice(meds, size=rng.integers(1, 4), replace=False)) if rng.random() < 0.95 else "no_entrego"
        if mef:
            ssr = ["pf_asesoria"] + [x for x, p in (("pf_metodo", 0.08), ("its", 0.05)) if rng.random() < p]
            ssr = " ".join(ssr) if rng.random() < 0.85 else "no_aplica"
        else:
            ssr = "no_aplica"
        alarma = ("si" if rng.random() < 0.1 else "no") if gest == "si" else np.nan
        remit = "si" if alarma == "si" or rng.random() < 0.08 else "no"
        n_lab = 0 if pd.isna(lab) else len(lab.split())
        n_ssr = 0 if ssr == "no_aplica" else len(ssr.split())
        filas.append({**base, "tipo_registro": "atencion", "id_modo": "doc", "profesional": rng.choice(medicos),
                      "interprete": "sin_interprete", "estaciones": "medicina",
                      "motivo_consulta": " ".join(rng.choice(motivos, size=rng.integers(1, 3), replace=False, p=p_mot)),
                      "pruebas_dx": " ".join(pdx) or "no_realizo",
                      "lab_pruebas": lab, "lab_alterado": np.nan if pd.isna(lab) else ("si" if rng.random() < 0.12 else "no"),
                      "diagnostico": " ".join(dict.fromkeys(dxs)),
                      "edad_gestacional": int(rng.integers(5, 39)) if gest == "si" else np.nan,
                      "signos_alarma": alarma, "orientacion_materna": ("si" if rng.random() < 0.9 else "no") if gest == "si" else np.nan,
                      "med_tipo": med, "ssr_serv": ssr,
                      "satisfaccion": rng.choice(["muy_bueno", "bueno", "regular", "malo", "no_sabe"], p=[0.8, 0.16, 0.02, 0.005, 0.015]),
                      "pqr": "si" if rng.random() < 0.05 else "no", "remitido": remit,
                      "ref_servicio": rng.choice(["materno", "urgencias", "pediatria", "imagenes", "laboratorio", "cronicas"]) if remit == "si" else np.nan,
                      "ref_prioridad": rng.choice(["urgente", "prioritaria", "ordinaria"], p=[0.15, 0.45, 0.4]) if remit == "si" else np.nan,
                      "ref_proteccion": ("si" if rng.random() < 0.1 else "no") if remit == "si" else np.nan,
                      "n_atenciones": 1 + n_lab + (med != "no_entrego") + n_ssr})
        if filas[-1]["pqr"] == "si":
            filas[-1]["pqr_tipo"] = rng.choice(["felicitacion", "sugerencia", "queja", "peticion"], p=[0.6, 0.25, 0.1, 0.05])
        filas[-1]["ind_atenciones"] = filas[-1]["n_atenciones"]
        if gest == "si" or pd.notna(pocus_c):
            tipo = ("obst_confirmacion" if rng.random() < 0.5 else "obst_control") if gest == "si" else pocus_c
            filas.append({**base, "tipo_registro": "atencion", "estaciones": "pocus", "pocus_tipo": tipo,
                          "profesional": rng.choice(medicos), "pocus_embarazo": "si" if tipo == "obst_confirmacion" else np.nan,
                          "pocus_resultado": rng.choice(["normal", "anormal", "no_concluyente"], p=[0.8, 0.15, 0.05]),
                          "remitido": "no", "n_atenciones": 1, "ind_atenciones": 1})
        if rng.random() < 0.25:
            proc = " ".join(rng.choice(["curacion", "inyectologia", "nebulizacion", "sutura", "retiro_puntos"],
                                       size=rng.integers(1, 3), replace=False, p=[0.45, 0.25, 0.15, 0.1, 0.05]))
            filas.append({**base, "tipo_registro": "atencion", "estaciones": "enfermeria", "profesional": rng.choice(estudiantes),
                          "enf_proc": proc, "enf_ssr": "no_aplica", "remitido": "no",
                          "n_atenciones": len(proc.split()), "ind_atenciones": len(proc.split())})
        mapa = {"vih": "vih", "sifilis": "sifilis", "hepatitis_b": "hepb", "dengue": "dengue", "malaria": "malaria"}
        eno = [mapa[x] for x in str(lab).split() if x in mapa]
        if eno:
            prob = {"vih": 0.01, "sifilis": 0.03, "hepb": 0.01, "dengue": 0.12, "malaria": 0.02}
            reg = {**base, "tipo_registro": "atencion", "estaciones": "eno", "profesional": rng.choice(medicos),
                   "eno_pruebas": " ".join(eno), "n_atenciones": 0, "ind_atenciones": 0}
            for e in eno:
                reg[f"eno_res_{e}"] = "reactivo" if rng.random() < prob[e] else "no_reactivo"
            if any(reg.get(f"eno_res_{e}") == "reactivo" for e in eno):
                reg["eno_notificado"] = "si" if rng.random() < 0.9 else "no"
            filas.append(reg)
        if rng.random() < 0.15:
            filas.append({**base, "tipo_registro": "atencion", "estaciones": "educacion", "profesional": rng.choice(estudiantes),
                          "edu_temas": rng.choice(["inundaciones", "higiene", "vectores", "albergue", "salud_mental"]),
                          "remitido": "no", "n_atenciones": 1, "ind_atenciones": 1})
    return pd.DataFrame(filas)


# ============================================================================
# ESTILO (CSS)
# ============================================================================
st.markdown(f"""
<style>
  .block-container {{ padding-top: 1.2rem; padding-bottom: 2rem; max-width: 1220px; }}
  header[data-testid="stHeader"] {{ background: transparent; height: 2.2rem; }}

  .mg-header {{ background:linear-gradient(120deg,{NAVY_OSC} 0%,{NAVY} 62%,{TEAL_OSC} 100%); border-radius:10px;
               padding:20px 26px; display:flex; align-items:center; gap:24px; flex-wrap:wrap; margin-bottom:14px;
               box-shadow:0 4px 14px rgba(6,50,79,.18); }}
  .mg-logo {{ background:#fff; border-radius:10px; padding:8px 14px; display:flex; align-items:center; }}
  .mg-logo img {{ height:56px; }}
  .mg-htext {{ flex:1; min-width:260px; color:#fff; }}
  .mg-htext .k {{ color:#B9C8EA; font-size:0.78rem; font-weight:700; letter-spacing:.14em; text-transform:uppercase; }}
  .mg-htext h1 {{ color:#fff; font-size:1.75rem; margin:2px 0 0 0; padding:0; line-height:1.2; font-weight:700; }}
  .mg-htext p {{ color:#D3E2EE; margin:5px 0 0 0; font-size:0.9rem; }}
  .mg-badges {{ display:flex; flex-direction:column; gap:6px; }}
  .mg-badge {{ background:rgba(255,255,255,.14); border:1px solid rgba(255,255,255,.28); color:#fff; font-size:0.74rem;
               padding:3px 10px; border-radius:20px; text-align:center; }}

  .mg-sec {{ background:{NAVY}; color:#fff; font-weight:700; letter-spacing:.05em; font-size:0.93rem;
            padding:9px 16px; margin:30px 0 14px 0; border-radius:6px; text-transform:uppercase; }}
  .mg-sec.teal {{ background:{TEAL}; }}
  .mg-sec.mini {{ font-size:0.82rem; padding:6px 14px; margin-top:18px; }}
  .mg-sub {{ color:{NAVY}; font-weight:700; font-size:0.8rem; letter-spacing:.05em; text-transform:uppercase; margin:10px 0 8px 0; }}

  .mg-kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(122px,1fr)); gap:10px; margin:6px 0 12px 0; }}
  .mg-kpi {{ background:#F6F9FC; border:1px solid #E0E7EF; border-radius:10px; padding:13px 8px; text-align:center; }}
  .mg-kpi .v {{ font-size:1.7rem; font-weight:700; color:{NAVY}; line-height:1.1; }}
  .mg-kpi .l {{ font-size:0.77rem; color:#566273; margin-top:4px; }}
  .mg-kpi.first {{ background:{NAVY}; border-color:{NAVY}; }}
  .mg-kpi.first .v, .mg-kpi.first .l {{ color:#fff; }}
  .mg-kpis.teal .v {{ color:{TEAL_OSC}; }}
  .mg-kpis.teal .mg-kpi.first {{ background:{TEAL}; border-color:{TEAL}; }}
  .mg-kpis.teal .mg-kpi.first .v {{ color:#fff; }}

  .mg-bar {{ display:grid; grid-template-columns:minmax(0,1.4fr) minmax(50px,1fr) 44px; align-items:center;
            gap:10px; font-size:0.85rem; color:#1F2430; margin:3px 0; }}
  .mg-bar .lb {{ white-space:nowrap; overflow:hidden; text-overflow:ellipsis; min-width:0; }}
  .mg-bars {{ padding-right:6px; }}
  .mg-bar .t {{ background:#EDF1F5; border-radius:6px; height:12px; overflow:hidden; }}
  .mg-bar .f {{ background:{NAVY}; height:12px; border-radius:6px; }}
  .mg-bar .n {{ text-align:right; font-weight:700; color:{NAVY}; }}
  .mg-bars.teal .f {{ background:{TEAL}; }}
  .mg-bars.teal .n {{ color:{TEAL_OSC}; }}

  .mg-goal {{ background:#fff; border:1px solid #E0E7EF; border-radius:10px; padding:12px 16px; margin:8px 0; }}
  .mg-goal .h {{ display:flex; justify-content:space-between; font-size:0.86rem; color:#1F2430; }}
  .mg-goal .h b {{ color:{NAVY}; }}
  .mg-goal .t {{ background:#EDF1F5; border-radius:8px; height:14px; overflow:hidden; margin-top:7px; }}
  .mg-goal .f {{ height:14px; border-radius:8px; background:linear-gradient(90deg,{TEAL} 0%,{NAVY} 100%); }}
  .mg-goal .s {{ font-size:0.74rem; color:#6A7584; margin-top:4px; }}

  .mg-note {{ font-size:0.8rem; color:#566273; font-style:italic; margin-top:6px; }}
  .mg-alert {{ background:#FFF7E3; border-left:5px solid {AMBAR}; padding:14px 18px; margin:14px 0;
              font-size:0.88rem; color:#2A2A2A; border-radius:4px; }}
  .mg-alert b.t {{ color:#8A6100; }}
  .mg-info {{ background:#EEF3F9; border-left:5px solid {NAVY}; padding:12px 18px; margin:12px 0; font-size:0.88rem;
             color:#2A2A2A; border-radius:4px; }}
  .mg-teal {{ background:#E9F6F7; border-left:5px solid {TEAL}; padding:12px 18px; margin:12px 0; font-size:0.86rem;
             color:#1F3F44; border-radius:4px; }}
  .mg-banner {{ background:#F1F6FA; border:1px solid #DCE6EF; color:{NAVY}; border-radius:10px; padding:11px 16px;
               margin:0 0 6px 0; font-size:0.88rem; }}
  .mg-chip {{ display:inline-block; background:#fff; color:{NAVY}; border:1px solid #BFD3E4; font-size:0.74rem;
             font-weight:700; padding:2px 9px; margin:6px 6px 0 0; border-radius:20px; }}

  table.mg {{ width:100%; border-collapse:collapse; font-size:0.85rem; color:#1F2430; }}
  table.mg th {{ background:{NAVY}; color:#fff; text-align:left; padding:7px 10px; font-weight:600; }}
  table.mg td {{ padding:7px 10px; border-bottom:1px solid #E4E8ED; }}
  table.mg tr:nth-child(even) td {{ background:#F6F9FC; }}
  table.mg tr.tot td {{ font-weight:700; border-top:2px solid {NAVY}; }}
  table.mg.teal th {{ background:{TEAL}; }}
  .pill {{ display:inline-block; color:#fff; font-size:0.72rem; font-weight:700; padding:2px 9px; border-radius:20px; }}
  .pill.rojo {{ background:{ROJO}; }} .pill.ambar {{ background:{AMBAR}; }} .pill.azul {{ background:{AZUL}; }}
  .pill.teal {{ background:{TEAL}; }} .pill.verde {{ background:{VERDE}; }}

  .mg-footer {{ background:{NAVY_OSC}; color:#C9D8E6; font-size:0.78rem; padding:12px 20px; margin-top:30px;
               display:flex; justify-content:space-between; flex-wrap:wrap; gap:8px; border-radius:8px; }}

  @media print {{
    @page {{ size: A4; margin: 10mm; }}
    * {{ -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }}
    section[data-testid="stSidebar"], header[data-testid="stHeader"], [data-testid="stToolbar"],
    [data-testid="stStatusWidget"], [data-testid="stDecoration"], [data-testid="collapsedControl"],
    [data-testid="stSidebarCollapsedControl"], .stAlert, iframe {{ display: none !important; }}
    html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main,
    [data-testid="stMainBlockContainer"], .block-container {{
      overflow: visible !important; height: auto !important; position: static !important; }}
    .block-container {{ max-width: 100% !important; padding: 0 !important; }}
    .mg-sec {{ break-after: avoid; page-break-after: avoid; }}
    .mg-kpis, .mg-bar, .mg-goal, table.mg tr, .mg-alert, .mg-info, .mg-teal, .js-plotly-plot {{
      break-inside: avoid; page-break-inside: avoid; }}
    [data-testid="stHorizontalBlock"] {{ break-inside: avoid; page-break-inside: avoid; }}
  }}
</style>
""", unsafe_allow_html=True)


# ============================================================================
# COMPONENTES
# ============================================================================
def esc(x):
    return html.escape(str(x))


def seccion(titulo, color=""):
    st.markdown(f"<div class='mg-sec {color}'>■ {esc(titulo)}</div>", unsafe_allow_html=True)


def subseccion(titulo, color=""):
    st.markdown(f"<div class='mg-sec mini {color}'>▸ {esc(titulo)}</div>", unsafe_allow_html=True)


def subtitulo(t):
    st.markdown(f"<div class='mg-sub'>{esc(t)}</div>", unsafe_allow_html=True)


def kpis(items, clase="", primero=0):
    cel = "".join(f"<div class='mg-kpi{' first' if i < int(primero) else ''}'><div class='v'>{esc(v)}</div>"
                  f"<div class='l'>{esc(l)}</div></div>" for i, (v, l) in enumerate(items))
    st.markdown(f"<div class='mg-kpis {clase}'>{cel}</div>", unsafe_allow_html=True)


def barras_html(d, clase="", vacio="—"):
    """d: DataFrame con columnas categoria, n (ya ordenado)."""
    if d is None or d.empty or d["n"].sum() == 0:
        st.markdown(f"<div class='mg-note'>{esc(vacio)}</div>", unsafe_allow_html=True)
        return
    mx = max(d["n"].max(), 1)
    filas = "".join(
        f"<div class='mg-bar'><div class='lb' title='{esc(c)}'>{esc(c)}</div><div class='t'>"
        f"<div class='f' style='width:{100 * n / mx:.1f}%'></div></div><div class='n'>{int(n)}</div></div>"
        for c, n in zip(d["categoria"], d["n"]))
    st.markdown(f"<div class='mg-bars {clase}'>{filas}</div>", unsafe_allow_html=True)


def meta(titulo, valor, objetivo, detalle=""):
    if not objetivo:
        return
    p = min(valor / objetivo, 1)
    st.markdown(f"<div class='mg-goal'><div class='h'><span>{esc(titulo)}</span>"
                f"<span><b>{valor:,}</b> / {objetivo:,} · <b>{valor / objetivo:.1%}</b></span></div>"
                f"<div class='t'><div class='f' style='width:{100 * p:.1f}%'></div></div>"
                f"<div class='s'>{esc(detalle)}</div></div>".replace(",", "."), unsafe_allow_html=True)


def nota(texto, clase="mg-note"):
    st.markdown(f"<div class='{clase}'>{texto}</div>", unsafe_allow_html=True)


def tabla(cabecera, filas, total=None, crudo=(), clase=""):
    th = "".join(f"<th>{esc(c)}</th>" for c in cabecera)

    def celda(i, c):
        return f"<td>{c if i in crudo else esc(c)}</td>"
    tr = "".join("<tr>" + "".join(celda(i, c) for i, c in enumerate(f)) + "</tr>" for f in filas)
    if total:
        tr += "<tr class='tot'>" + "".join(f"<td>{esc(c)}</td>" for c in total) + "</tr>"
    st.markdown(f"<table class='mg {clase}'><tr>{th}</tr>{tr}</table>", unsafe_allow_html=True)


def pill(texto, color):
    return f"<span class='pill {color}'>{esc(texto)}</span>"


def dona(etiquetas, valores, colores):
    total = sum(valores) or 1
    leyenda = [f"{e} ({v}) — {v / total:.0%}" for e, v in zip(etiquetas, valores)]
    fig = go.Figure(go.Pie(labels=leyenda, values=valores, hole=0.64, sort=False, direction="clockwise",
                           marker=dict(colors=colores[:len(valores)], line=dict(color="#fff", width=2)),
                           textinfo="none", hovertemplate="%{label}<extra></extra>"))
    fig.update_layout(height=220, margin=dict(l=0, r=0, t=6, b=6), showlegend=False, paper_bgcolor="rgba(0,0,0,0)",
                      annotations=[dict(text=f"<b>{int(sum(valores))}</b>", x=0.5, y=0.5, showarrow=False,
                                        font=dict(size=22, color=NAVY))])
    izq, der = st.columns([1, 1.15], vertical_alignment="center")
    with izq:
        st.session_state["_n_dona"] = st.session_state.get("_n_dona", 0) + 1
        st.plotly_chart(fig, width="stretch", config={"displayModeBar": False}, key=f"dona_{st.session_state['_n_dona']}")
    with der:
        items = "".join(
            f"<div style='display:flex;align-items:center;gap:8px;margin:5px 0;font-size:0.85rem;color:#1F2430'>"
            f"<span style='width:12px;height:12px;flex:none;background:{c};border-radius:3px'></span>{esc(l)}</div>"
            for l, c in zip(leyenda, colores))
        st.markdown(items, unsafe_allow_html=True)


def tendencia(serie_x, series, colores, alto=250):
    """Barras agrupadas por día (personas y atenciones)."""
    fig = go.Figure()
    for (nombre, y), c in zip(series, colores):
        fig.add_bar(x=serie_x, y=y, name=nombre, marker_color=c, text=y, textposition="outside")
    fig.update_layout(height=alto, margin=dict(l=0, r=0, t=20, b=0), barmode="group", paper_bgcolor="rgba(0,0,0,0)",
                      plot_bgcolor="rgba(0,0,0,0)", legend=dict(orientation="h", y=1.15, x=0),
                      yaxis=dict(showgrid=True, gridcolor="#EDF1F5"), font=dict(size=12, color="#1F2430"))
    st.session_state["_n_dona"] = st.session_state.get("_n_dona", 0) + 1
    st.plotly_chart(fig, width="stretch", config={"displayModeBar": False}, key=f"tend_{st.session_state['_n_dona']}")


def pct(a, b, dec=0):
    return f"{a / b:.{dec}%}" if b else "—"


def miles(x):
    return f"{int(x):,}".replace(",", ".")


# ============================================================================
# BARRA LATERAL
# ============================================================================
with st.sidebar:
    idioma = st.radio("Idioma / Language", ["es", "en"], horizontal=True, index=["es", "en"].index(IDIOMA_INICIAL),
                      format_func=lambda x: "Español" if x == "es" else "English")
L = (lambda es, en: es) if idioma == "es" else (lambda es, en: en)

with st.sidebar:
    if st.button(L("🔄 Actualizar ahora", "🔄 Refresh now")):
        st.cache_data.clear()
        st.rerun()
    st.caption(L(f"La página se actualiza sola cada {MINUTOS_ACTUALIZACION} min.",
                 f"The page refreshes automatically every {MINUTOS_ACTUALIZACION} min.") + "  \n" +
               L("Última actualización: ", "Last update: ") +
               f"{datetime.now(ZoneInfo(ZONA)):%d/%m/%Y %H:%M} " + L("(hora Ecuador)", "(Ecuador time)"))

st.session_state["ultimo_refresco"] = time.time()
st.session_state["_n_dona"] = 0


@st.fragment(run_every=60)
def _vigilante_refresco():
    if time.time() - st.session_state.get("ultimo_refresco", time.time()) >= MINUTOS_ACTUALIZACION * 60:
        st.cache_data.clear()
        st.rerun()


_vigilante_refresco()

with st.sidebar:
    st.divider()
    _boton = f"""
      <button onclick="window.parent.print()" style="width:100%;padding:9px 12px;border:none;border-radius:8px;
        background:{NAVY};color:#fff;font:600 14px 'Source Sans Pro',sans-serif;cursor:pointer;">
        📄 {L('Descargar PDF', 'Download PDF')}</button>"""
    if hasattr(st, "iframe"):
        st.iframe(_boton, height=48)
    else:
        components.html(_boton, height=48)
    st.caption(L("Se abre la ventana de impresión: elige **Guardar como PDF** como destino.",
                 "The print dialog will open: choose **Save as PDF** as the destination."))

# ============================================================================
# CARGA Y PREPARACIÓN
# ============================================================================
try:
    if MODO_DEMO:
        df = datos_demo()
        ET = etiquetas_desde_xlsform(XLSFORM)[idioma]
    else:
        df = datos_desde_kobo()
        ET = etiquetas_desde_kobo()[idioma]
except requests.HTTPError as e:
    st.error(L(f"Kobo respondió con un error ({e.response.status_code}). Revisa el token, el UID del formulario y el servidor.",
               f"Kobo returned an error ({e.response.status_code}). Check the token, form UID and server."))
    st.stop()
except requests.RequestException:
    st.error(L("No se pudo conectar con Kobo. Revisa la conexión a internet o el servidor y pulsa «Actualizar ahora».",
               "Could not connect to Kobo. Check the internet connection or server and press “Refresh now”."))
    st.stop()

COLS = ["registrador", "profesional", "interprete", "fecha_actividad", "municipio", "sede", "tipo_registro", "clave_paciente", "sexo", "edad", "grupo", "pcd",
        "poblacion", "poblacion_principal", "etnia", "pais_origen", "afiliacion", "gestante", "lactante",
        "prioridad_atencion", "tipo_documento", "estaciones", "especialidad", "motivo_consulta", "diagnostico",
        "pruebas_dx", "lab_pruebas", "lab_alterado", "rad_tipo", "rad_resultado", "ekg_resultado", "med_tipo", "ssr_serv", "enf_proc", "enf_ssr", "pocus_tipo",
        "pocus_embarazo", "pocus_resultado", "edad_gestacional", "signos_alarma", "orientacion_materna", "satisfaccion",
        "pqr", "pqr_tipo", "remitido", "ref_servicio", "ref_prioridad", "ref_proteccion", "eno_pruebas", "eno_notificado",
        "ind_atenciones", "odo_proc", "psi_atencion", "fis_atencion", "nut_clasificacion", "vac_n", "edu_temas",
        "barrio", "canton"] + \
       [f"eno_res_{c}" for c, _, _ in ENO]
for c in COLS:
    if c not in df:
        df[c] = np.nan
SIN_ENVIOS = df.empty
# En el formulario de Ecuador el «municipio» es el cantón
df["municipio"] = df["municipio"].fillna(df["canton"])
df["barrio"] = df["barrio"].fillna("").astype(str).str.strip().str.title().replace("", np.nan)
df["fecha_actividad"] = pd.to_datetime(df["fecha_actividad"], errors="coerce")
for c in ("edad", "edad_gestacional", "ind_atenciones", "vac_n"):
    df[c] = pd.to_numeric(df[c], errors="coerce")
# La clave del paciente puede contener el número de documento: se reemplaza por un código cifrado
df["clave_paciente"] = df["clave_paciente"].fillna("").astype(str).map(
    lambda x: hashlib.sha256(x.encode()).hexdigest()[:12] if x else "")
df = df.drop(columns=[c for c in COLUMNAS_SENSIBLES if c in df], errors="ignore")


ALIAS = {"poblacion_principal": "poblacion"}   # variables calculadas que usan la lista de otra


def etq(var, codigo):
    if codigo in NOMBRES_FIJOS.get(var, {}):
        return NOMBRES_FIJOS[var][codigo]
    t = str(ET.get(ALIAS.get(var, var), {}).get(codigo, codigo))
    m = re.match(r"^(?:Medicamentos recetados|Prescribed medications?)\s*\((.*)\)\s*$", t, re.I)
    return m.group(1)[:1].upper() + m.group(1)[1:] if m else t


def conteo(d, var, multiple=False, orden=None, top=None, incluir_cero=False, excluir=()):
    if var not in d or d.empty:
        return pd.DataFrame(columns=["categoria", "n"])
    s = d[var].dropna().astype(str)
    s = s[s.str.strip() != ""]
    if multiple:
        s = s.str.split().explode()
    s = s[~s.isin(excluir)]
    vc = s.value_counts()
    if orden is not None:
        cods = [c for c in orden if (incluir_cero or c in vc.index) and c not in excluir]
        vc = vc.reindex(cods).fillna(0)
    out = pd.DataFrame({"categoria": [etq(var, c) for c in vc.index], "n": vc.values.astype(int)})
    return out.head(top) if top else out


def tiene(d, var, codigo):
    if var not in d:
        return pd.Series(False, index=d.index)
    return d[var].fillna("").astype(str).str.split().map(lambda x: codigo in x)


def n_items(d, var, excluir=()):
    """Número de opciones marcadas por fila (sin contar 'no se realizó' y similares)."""
    return d[var].fillna("").astype(str).str.split().map(lambda x: len([i for i in x if i not in excluir]))


# ============================================================================
# FILTROS
# ============================================================================
with st.sidebar:
    st.header(L("Filtros", "Filters"))
    munis = sorted(df["municipio"].dropna().unique(), key=lambda c: etq("municipio", c))
    sel_mun = st.multiselect(L("Cantón", "Canton"), munis, default=munis, format_func=lambda c: etq("municipio", c))
    sedes = sorted(df.loc[df["municipio"].isin(sel_mun), "sede"].dropna().unique())
    sel_sede = st.multiselect(L("Sitio de la brigada", "Brigade site"), sedes, default=sedes, format_func=lambda c: etq("sede", c))
    dias = sorted(df["fecha_actividad"].dropna().dt.date.unique())
    sel_dias = st.multiselect(L("Día de la brigada", "Brigade day"), dias, default=dias, format_func=lambda d: f"{d:%d/%m/%Y}")

f = df[(df["municipio"].isin(sel_mun) | df["municipio"].isna()) & (df["sede"].isin(sel_sede) | df["sede"].isna())
       & (df["fecha_actividad"].dt.date.isin(sel_dias) | df["fecha_actividad"].isna())].copy()

# --- Pacientes (registro básico) y atenciones (registros clínicos), unidos por la clave del paciente
P = f[f["tipo_registro"] == "basico"].sort_values("fecha_actividad").drop_duplicates("clave_paciente")
A = f[f["tipo_registro"] == "atencion"].copy()
demo_cols = ["clave_paciente", "sexo", "edad", "grupo", "pcd", "gestante", "lactante", "poblacion_principal"]
A = A.drop(columns=[c for c in demo_cols if c != "clave_paciente"], errors="ignore").merge(
    P[demo_cols], on="clave_paciente", how="left")
N = len(P)

# ============================================================================
# CONTROL DE CALIDAD (barra lateral; no sale en el PDF)
# ============================================================================
with st.sidebar:
    with st.expander(L("🔎 Control de calidad de datos", "🔎 Data quality checks")):
        claves_p = set(P["clave_paciente"])
        claves_a = set(A["clave_paciente"])
        a_sin_b = int((~A["clave_paciente"].isin(claves_p)).sum())
        p_sin_a = int((~P["clave_paciente"].isin(claves_a)).sum())
        dup = int(f[f["tipo_registro"] == "basico"].duplicated("clave_paciente").sum())
        eno_sin_notif = int(((A[[f"eno_res_{c}" for c, _, _ in ENO]] == "reactivo").any(axis=1)
                             & (A["eno_notificado"] != "si")).sum())
        lineas = [
            L(f"**{a_sin_b}** registros clínicos sin registro básico (¿documento o ficha mal digitados?).",
              f"**{a_sin_b}** clinical records without a basic registration (ID or ticket typed wrong?)."),
            L(f"**{p_sin_a}** pacientes registrados sin ninguna atención clínica.",
              f"**{p_sin_a}** registered patients without any clinical record."),
            L(f"**{dup}** registros básicos duplicados del mismo paciente.",
              f"**{dup}** duplicate basic registrations for the same patient."),
            L(f"**{eno_sin_notif}** resultados reactivos de ViEpi sin notificación confirmada.",
              f"**{eno_sin_notif}** reactive ViEpi results without confirmed notification."),
        ]
        st.markdown("\n".join(f"- {x}" for x in lineas))
        st.caption(L("Se corrigen en Kobo (Datos → editar el envío); el tablero se ajusta solo.",
                     "Fix them in Kobo (Data → edit submission); the dashboard updates itself."))

# ============================================================================
# ENCABEZADO
# ============================================================================
logo_html = ""
if LOGOS.exists():
    b64 = base64.b64encode(LOGOS.read_bytes()).decode()
    logo_html = f"<div class='mg-logo'><img src='data:image/png;base64,{b64}' alt='MedGlobal'></div>"
MESES = {"es": ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"],
         "en": ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]}


def fecha_corta(d):
    m = MESES[idioma][d.month - 1]
    return f"{d.day} {m}" if idioma == "es" else f"{m} {d.day}"


fechas = f["fecha_actividad"].dropna()
rango, n_dias = "", fechas.dt.date.nunique()
if not fechas.empty:
    a, b = fechas.min(), fechas.max()
    rango = f"{fecha_corta(a)}, {a.year}" if a.date() == b.date() else f"{fecha_corta(a)}–{fecha_corta(b)}, {b.year}"
lugares = "Comuna San Pablo, " + (", ".join(etq("municipio", m) for m in sorted(f["municipio"].dropna().unique())) or "Santa Elena")
st.markdown(f"""
<div class='mg-header'>
  {logo_html}
  <div class='mg-htext'>
    <div class='k'>{L('MedGlobal · Misiones Médicas de Resiliencia (RMM)', 'MedGlobal · Resiliency Medical Missions (RMM)')}</div>
    <h1>{L('Brigada de Salud · San Pablo, Santa Elena', 'Health Brigade · San Pablo, Santa Elena')}</h1>
    <p>{L('Respuesta a la emergencia por El Niño · Tablero en tiempo real', 'El Niño emergency response · Real-time dashboard')}
       {("· " + esc(lugares) + " · " + esc(rango)) if rango else ""}</p>
  </div>
  <div class='mg-badges'>
    <span class='mg-badge'>{L('Datos en vivo · Kobo', 'Live data · Kobo')}</span>
    <span class='mg-badge'>{L('Versión pública' if VERSION_PUBLICA else 'Confidencial · Uso interno', 'Public version' if VERSION_PUBLICA else 'Confidential · Internal use')}</span>
  </div>
</div>""", unsafe_allow_html=True)

if MODO_DEMO:
    st.warning(L("**Modo demo:** datos inventados. Conecta Kobo para ver datos reales.",
                 "**Demo mode:** simulated data. Connect Kobo to see real data."))
if SIN_ENVIOS:
    st.success(L("✅ La conexión con Kobo funciona.", "✅ The connection to Kobo works."))
    st.info(L("El formulario todavía no tiene envíos. Apenas lleguen los primeros registros aparecerán aquí "
              "(pulsa «🔄 Actualizar ahora» en la barra izquierda).",
              "The form has no submissions yet. The first records will appear here as soon as they arrive "
              "(press “🔄 Refresh now” in the left sidebar)."))
    st.stop()
if N == 0:
    if f.empty:
        st.warning(L(f"Kobo tiene {len(df)} envío(s), pero ninguno coincide con los filtros seleccionados (cantón, sitio, día). "
                     "Revisa los filtros de la barra izquierda.",
                     f"Kobo has {len(df)} submission(s), but none match the selected filters (canton, site, day)."))
    else:
        st.warning(L(f"Hay {len(f)} registro(s) de atención, pero ningún **registro básico** del paciente. El tablero cuenta pacientes "
                     "a partir del registro básico: haz primero el registro básico y luego la atención con el mismo documento o ficha.",
                     f"There are {len(f)} clinical record(s) but no **basic registration**. Patients are counted from the basic "
                     "registration: complete it first, then the clinical record with the same ID or ticket."))
    st.stop()

primer_dia = f.groupby("sede")["fecha_actividad"].min()
chips = "".join(f"<span class='mg-chip'>{esc(etq('sede', s))} · {fecha_corta(d)}</span>" for s, d in primer_dia.items() if pd.notna(d))
st.markdown(f"<div class='mg-banner'><b>{L('REPORTE CONSOLIDADO', 'CONSOLIDATED REPORT')}</b> — {n_dias} "
            f"{L('día(s) de brigada', 'brigade day(s)')} · {miles(N)} {L('pacientes', 'patients')} · "
            f"{f['sede'].nunique()} {L('sitio(s)', 'site(s)')}<br>{chips}</div>", unsafe_allow_html=True)

# ============================================================================
# CÁLCULOS
# ============================================================================
mujeres = int((P["sexo"] == "f").sum()); hombres = int((P["sexo"] == "m").sum())
menores18 = int((P["edad"] < 18).sum()); menores5 = int((P["edad"] < 5).sum())
adultos = int(P["edad"].between(18, 59).sum()); mayores60 = int((P["edad"] >= 60).sum())
con_disc = int((P["pcd"] == "si").sum())
migrantes = int(P["poblacion"].fillna("").str.split().map(lambda x: bool({"migr", "refu"} & set(x))).sum())
desplazados = int(tiene(P, "poblacion", "desp").sum())
albergados = int(tiene(P, "poblacion", "albergada").sum())
damnificados = int(tiene(P, "poblacion", "damnificada").sum())
etnicos = int(P["etnia"].isin(["indigena", "afro", "montubia"]).sum())

consulta = A[tiene(A, "estaciones", "medicina")]
n_consultas = len(consulta)

# --- Atenciones por tipo (cada opción marcada = 1 atención, igual que en el formulario)
NO = ("no_realizo", "no_entrego", "no_aplica")
TIPOS = [
    ("triaje", L("Valoración clínica inicial (triaje)", "Initial clinical assessment (triage)"), pd.Series([1] * N)),
    ("medicina", L("Consulta de medicina general", "General medicine consultation"), tiene(A, "estaciones", "medicina").astype(int)),
    ("lab", L("Pruebas de laboratorio", "Laboratory tests"), n_items(A, "lab_pruebas", NO)),
    ("med", L("Entrega de medicamentos", "Medication dispensing"), (A["med_tipo"].notna() & ~tiene(A, "med_tipo", "no_entrego")).astype(int)),
    ("ssr", L("Salud sexual y reproductiva (consulta)", "Sexual & reproductive health (consultation)"), n_items(A, "ssr_serv", NO)),
    ("enf", L("Enfermería y procedimientos", "Nursing and procedures"), n_items(A, "enf_proc") + n_items(A, "enf_ssr", NO)),
    ("pocus", L("Ecografía en el punto de atención (POCUS)", "Point-of-care ultrasound (POCUS)"), A["pocus_tipo"].notna().astype(int)),
    ("edu", L("Educación y consejería", "Health education"), tiene(A, "estaciones", "educacion").astype(int)),
]
atenciones_df = pd.DataFrame({"categoria": [t for _, t, _ in TIPOS], "n": [int(np.sum(v)) for _, _, v in TIPOS]})
atenciones_df = atenciones_df[atenciones_df["n"] > 0].sort_values("n", ascending=False)
total_atenciones = int(atenciones_df["n"].sum())
# Atenciones por paciente
A["_aten"] = sum(np.asarray(v) for k, _, v in TIPOS if k != "triaje")
por_paciente = (A.groupby("clave_paciente")["_aten"].sum().reindex(P["clave_paciente"]).fillna(0) + 1).astype(int)
# Promedio por paciente: solo pacientes con registro básico (los registros clínicos sin registro básico se ven en
# «Control de calidad»; sí suman al total de atenciones porque son servicios prestados)
prom_atenciones = float(por_paciente.mean()) if N else 0

remitidos_p = A.loc[A["remitido"] == "si", "clave_paciente"].nunique()
remisiones = int((A["remitido"] == "si").sum())
ruta_prot = int((A["ref_proteccion"] == "si").sum())

dx = conteo(A, "diagnostico", multiple=True)
dx_esp = dx[dx["categoria"] != etq("diagnostico", "otro")]
mot = conteo(A, "motivo_consulta", multiple=True)
mot_esp = mot[mot["categoria"] != etq("motivo_consulta", "otro")]
total_dx = int(dx["n"].sum()) if not dx.empty else 0

con_med = int((consulta["med_tipo"].notna() & ~tiene(consulta, "med_tipo", "no_entrego")).sum())
con_lab = int((n_items(consulta, "lab_pruebas", NO) > 0).sum())
n_pruebas = int(n_items(consulta, "lab_pruebas", NO).sum())
lab_alt = int((consulta["lab_alterado"] == "si").sum())
ekg_n = int((consulta["ekg_resultado"].notna() & ~consulta["ekg_resultado"].isin(NO)).sum())
ekg_anormal = int((consulta["ekg_resultado"] == "anormal").sum())
pocus_reg = A[A["pocus_tipo"].notna()]
rad_n = int(n_items(consulta, "rad_tipo").sum())
con_pdx = int((n_items(consulta, "pruebas_dx", NO) > 0).sum())

cal = A["satisfaccion"]
cal_resp = int(cal.notna().sum())
muy_bueno, bueno = int((cal == "muy_bueno").sum()), int((cal == "bueno").sum())
negativos = int(cal.isin(["regular", "malo"]).sum())
pqr_n = int((A["pqr"] == "si").sum())

# --- SSR
mef = P[(P["sexo"] == "f") & P["edad"].between(11, 55)]
gestantes = int((P["gestante"] == "si").sum())
lactantes = int((P["lactante"] == "si").sum())
# Servicios de SSR = consulta + enfermería + tamizajes de laboratorio (VIH, sífilis, hepatitis B, embarazo)
LAB_SSR = {"vih": "lab_vih", "sifilis": "lab_sifilis", "hepatitis_b": "lab_hepb", "embarazo": "lab_embarazo"}
lab_ssr = A["lab_pruebas"].fillna("").astype(str).str.split().map(lambda x: " ".join(LAB_SSR[i] for i in x if i in LAB_SSR))
ssr_todo = pd.concat([A["ssr_serv"], A["enf_ssr"], lab_ssr]).dropna().astype(str).str.split().explode()
ssr_todo = ssr_todo[~ssr_todo.isin(NO) & (ssr_todo != "")]
con_ssr = A.loc[(n_items(A, "ssr_serv", NO) + n_items(A, "enf_ssr", NO) + lab_ssr.str.split().map(len)) > 0, "clave_paciente"]
mujeres_ssr = int(P[(P["sexo"] == "f") & P["clave_paciente"].isin(con_ssr)].shape[0])
mef_ssr = int(mef["clave_paciente"].isin(con_ssr).sum())
pf = A.loc[tiene(A, "ssr_serv", "pf_asesoria") | tiene(A, "enf_ssr", "pf_asesoria"), "clave_paciente"].nunique()
mef_pf = int(mef["clave_paciente"].isin(
    A.loc[tiene(A, "ssr_serv", "pf_asesoria") | tiene(A, "enf_ssr", "pf_asesoria"), "clave_paciente"]).sum())
metodo = int((tiene(A, "ssr_serv", "pf_metodo") | tiene(A, "enf_ssr", "pf_metodo")).sum())
semanas = A.loc[A["edad_gestacional"].notna()].drop_duplicates("clave_paciente")["edad_gestacional"]
tri1, tri2, tri3 = int((semanas < 14).sum()), int(semanas.between(14, 27).sum()), int((semanas >= 28).sum())
alarma = int((A["signos_alarma"] == "si").sum())
orient = int((A["orientacion_materna"] == "si").sum())
emb_pocus = int((A["pocus_embarazo"] == "si").sum())
pruebas_emb = int((tiene(A, "lab_pruebas", "embarazo") | tiene(A, "ssr_serv", "prueba_embarazo")
                   | tiene(A, "enf_ssr", "prueba_embarazo")).sum())

# --- ViEpi (vigilancia epidemiológica del MSP)
eno_tab = []
for c, es, en in ENO:
    col = A[f"eno_res_{c}"]
    hechas, reac, pend = int(col.notna().sum()), int((col == "reactivo").sum()), int((col == "pendiente").sum())
    if hechas:
        eno_tab.append([L(es, en), hechas, reac, pct(reac, hechas, 1), pend])
reactivos_reg = A[(A[[f"eno_res_{c}" for c, _, _ in ENO]] == "reactivo").any(axis=1)]
notificados = int((reactivos_reg["eno_notificado"] == "si").sum())


def n_dx(codigos, d=A):
    m = pd.Series(False, index=d.index)
    for c in codigos:
        m |= tiene(d, "diagnostico", c)
    return int(m.sum())


def lista(dfc, k=3):
    return ", ".join(f"{c.lower()} ({n})" for c, n in dfc.head(k).values)


def por_grupo(claves):
    """Desagregación por sexo y edad (mujeres, niñas, hombres, niños) de un conjunto de pacientes."""
    g = P[P["clave_paciente"].isin(claves)]["grupo"].value_counts()
    v = [int(g.get(k, 0)) for k in ("w", "g", "m", "b")]
    return v + [sum(v)]


# ============================================================================
# 1. PERFIL DE LA POBLACIÓN
# ============================================================================
seccion(L("Perfil de la población atendida", "Patient population profile"))
kpis([(miles(N), L("Pacientes atendidos", "Patients seen")), (miles(total_atenciones), L("Atenciones en salud", "Health services")),
      (f"{prom_atenciones:.1f}", L("Atenciones por paciente", "Services per patient")), (pct(mujeres, N), L("Mujeres", "Women")),
      (pct(menores18, N), L("Menores de 18", "Under 18")), (pct(mayores60, N), L("60 años o más", "Aged 60+")),
      (pct(con_disc, N), L("Con discapacidad", "With disability"))], primero=2)
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Distribución por sexo", "Distribution by sex"))
    g = conteo(P, "sexo", orden=list(ET.get("sexo", {}).keys()))
    dona(g["categoria"].tolist(), g["n"].tolist(), [TEAL, NAVY, GRIS])
with c2:
    subtitulo(L("Distribución por grupo de edad", "Distribution by age group"))
    dona([L("<5 años", "<5 yrs"), L("5–17 años", "5–17 yrs"), L("18–59 años", "18–59 yrs"), L("≥60 años", "≥60 yrs")],
         [menores5, menores18 - menores5, adultos, mayores60], [AZUL_CLARO, TEAL, NAVY, AMBAR])
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Categoría poblacional (principal)", "Population category (main)"))
    barras_html(conteo(P, "poblacion_principal", orden=list(ET.get("poblacion", {}).keys())))
    nota(L(f"Alojadas en el albergue: {albergados} · damnificadas (vivienda afectada): {damnificados} · desplazadas: {desplazados} · "
           f"refugiadas o migrantes: {migrantes}. Una persona puede tener varias categorías; en el reporte se usa la principal.",
           f"At the shelter: {albergados} · affected (home damaged): {damnificados} · displaced: {desplazados} · "
           f"refugees or migrants: {migrantes}. A person may have several categories; the report uses the main one."))
with c2:
    subtitulo(L("Pertenencia étnica", "Ethnicity"))
    barras_html(conteo(P, "etnia", orden=list(ET.get("etnia", {}).keys())), clase="teal")
    subtitulo(L("Prioridad de atención (triaje)", "Care priority (triage)"))
    barras_html(conteo(P, "prioridad_atencion", orden=["alta", "media", "baja"]).assign(
        categoria=lambda d: d["categoria"].str.split(" – ").str[0]))
    afil = int((P["afiliacion"] == "si").sum())
    nota(L(f"Con seguro de salud (IESS, Seguro Campesino, ISSFA, ISSPOL o privado): {afil} ({pct(afil, N)}). País de origen distinto a Ecuador: "
           f"{int((P['pais_origen'].notna() & (P['pais_origen'] != 'ecuador')).sum())}.",
           f"With health insurance (IESS, Seguro Campesino, ISSFA, ISSPOL or private): {afil} ({pct(afil, N)}). Country of origin other than Ecuador: "
           f"{int((P['pais_origen'].notna() & (P['pais_origen'] != 'ecuador')).sum())}."))

# ============================================================================
# 2. AVANCE FRENTE A METAS (solo si se definen METAS)
# ============================================================================
if METAS:
    seccion(L("Avance frente a las metas del proyecto", "Progress against project targets"))
    c1, c2 = st.columns(2, gap="large")
    with c1:
        meta(L("Personas atendidas", "People reached"), N, METAS.get("personas", 0), L("Personas únicas", "Unique people"))
        meta(L("Atenciones en salud", "Health services delivered"), total_atenciones, METAS.get("atenciones", 0),
             L("Cada servicio cuenta como una atención", "Each service counts as one"))
        meta(L("Personas remitidas", "People referred"), remitidos_p, METAS.get("remitidos", 0), L("Personas únicas remitidas", "Unique people referred"))
    with c2:
        meta(L("Personas con discapacidad", "People with disabilities"), con_disc, METAS.get("pcd", 0),
             L("Grupo de Washington (≥18) y funcionalidad (<18)", "Washington Group (≥18) and functioning (<18)"))
        meta(L("Mujeres con algún servicio de SSR", "Women with any SRH service"), mujeres_ssr, METAS.get("ssr", 0),
             L("Salud sexual y reproductiva", "Sexual & reproductive health"))
        nota(L("Metas de la brigada. El avance se calcula con los filtros aplicados.",
               "Brigade targets. Progress reflects the filters applied."))

# ============================================================================
# 3. RESUMEN EJECUTIVO
# ============================================================================
seccion(L("Resumen ejecutivo", "Executive summary"))
hallazgos = [
    L(f"<b>{miles(N)} pacientes atendidos</b> en {n_dias} día(s) de brigada. <b>{pct(mujeres, N)} mujeres</b>, "
      f"{pct(menores18, N)} menores de 18 años y {pct(mayores60, N)} de 60 años o más. Promedio <b>{N / n_dias:.0f} pacientes por día</b>.",
      f"<b>{miles(N)} patients seen</b> across {n_dias} brigade day(s). <b>{pct(mujeres, N)} women</b>, "
      f"{pct(menores18, N)} under 18 and {pct(mayores60, N)} aged 60+. Average <b>{N / n_dias:.0f} patients per day</b>."),
    L(f"<b>{miles(total_atenciones)} atenciones en salud</b> (promedio <b>{prom_atenciones:.1f} por paciente</b>): {esc(lista(atenciones_df, 4))}.",
      f"<b>{miles(total_atenciones)} health services</b> (average <b>{prom_atenciones:.1f} per patient</b>): {esc(lista(atenciones_df, 4))}."),
    L(f"Población afectada por la emergencia: <b>{albergados} personas alojadas en el albergue</b>, {damnificados} damnificadas, "
      f"{desplazados} desplazadas, {migrantes} refugiadas o migrantes, {etnicos} indígenas, afroecuatorianas o montubias y "
      f"<b>{con_disc} con discapacidad ({pct(con_disc, N)})</b>.",
      f"Population affected by the emergency: <b>{albergados} people staying at the shelter</b>, {damnificados} with damaged homes, "
      f"{desplazados} displaced, {migrantes} refugees or migrants, {etnicos} Indigenous, Afro-Ecuadorian or Montubio and "
      f"<b>{con_disc} with disabilities ({pct(con_disc, N)})</b>."),
]
emerg = n_dx(DX_EMERGENCIA) if "diagnostico" in A else 0
if n_consultas:
    hallazgos.append(L(f"<b>{pct(emerg, n_consultas)} de las consultas</b> ({emerg}) tuvieron algún diagnóstico asociado a la emergencia "
                       "(infecciones respiratorias, diarreas, enfermedades de la piel, conjuntivitis, dengue, leptospirosis, heridas o estrés agudo).",
                       f"<b>{pct(emerg, n_consultas)} of consultations</b> ({emerg}) had an emergency-related diagnosis "
                       "(respiratory infections, diarrhea, skin diseases, conjunctivitis, dengue, leptospirosis, wounds or acute stress)."))
if not mot_esp.empty:
    hallazgos.append(L(f"Principales motivos de consulta: <b>{esc(lista(mot_esp, 5))}</b>.",
                       f"Top chief complaints: <b>{esc(lista(mot_esp, 5))}</b>."))
if n_consultas:
    hallazgos.append(L(f"<b>{pct(con_med, n_consultas)} de las consultas entregaron medicamentos</b> y <b>{pct(con_lab, n_consultas)} "
                       f"incluyeron pruebas de laboratorio</b> ({n_pruebas} pruebas; {lab_alt} con algún resultado alterado).",
                       f"<b>{pct(con_med, n_consultas)} of consultations dispensed medications</b> and <b>{pct(con_lab, n_consultas)} "
                       f"included lab tests</b> ({n_pruebas} tests; {lab_alt} with an abnormal result)."))
hallazgos.append(L(f"<b>Salud sexual y reproductiva:</b> {mef_ssr} de {len(mef)} mujeres en edad fértil ({pct(mef_ssr, len(mef))}) "
                   f"recibieron algún servicio; {gestantes} gestantes y {lactantes} lactantes atendidas.",
                   f"<b>Sexual & reproductive health:</b> {mef_ssr} of {len(mef)} women of reproductive age ({pct(mef_ssr, len(mef))}) "
                   f"received a service; {gestantes} pregnant and {lactantes} breastfeeding women seen."))
hallazgos.append(L(f"<b>{remitidos_p} pacientes remitidos ({pct(remitidos_p, N)})</b> fuera de la brigada; {ruta_prot} con activación de la ruta de protección.",
                   f"<b>{remitidos_p} patients referred ({pct(remitidos_p, N)})</b> outside the brigade; {ruta_prot} with protection pathway activated."))
if eno_tab:
    hallazgos.append(L(f"Vigilancia en salud pública: <b>{len(reactivos_reg)} pacientes con resultado reactivo</b> en eventos de notificación "
                       f"obligatoria; {notificados} notificados al ViEpi.",
                       f"Public health surveillance: <b>{len(reactivos_reg)} patients with a reactive result</b> for notifiable diseases; "
                       f"{notificados} reported to ViEpi."))
hallazgos.append(L(f"<b>{pct(muy_bueno + bueno, cal_resp)} calificó la atención como buena o muy buena</b>. "
                   f"Calificaciones negativas: {negativos}. Peticiones, quejas, reclamos, sugerencias o felicitaciones: {pqr_n}.",
                   f"<b>{pct(muy_bueno + bueno, cal_resp)} rated care as good or very good</b>. "
                   f"Negative ratings: {negativos}. Requests, complaints, suggestions or compliments: {pqr_n}."))
tabla(["#", L("Hallazgo clave (generado automáticamente desde Kobo)", "Key finding (auto-generated from Kobo)")],
      [[i + 1, h] for i, h in enumerate(hallazgos)], crudo=(1,))

# ============================================================================
# 4. ATENCIONES EN SALUD
# ============================================================================
seccion(L("Atenciones en salud", "Health services"))
kpis([(miles(total_atenciones), L("Total de atenciones", "Total services")),
      (f"{prom_atenciones:.1f}", L("Atenciones por paciente", "Services per patient")),
      (int((por_paciente >= 3).sum()), L("Pacientes con 3 o más", "Patients with 3+")),
      (int(por_paciente.max()) if N else 0, L("Máximo en un paciente", "Max for one patient"))], primero=1)
c1, c2 = st.columns([1.3, 1], gap="large")
with c1:
    subtitulo(L("Atenciones por tipo de servicio", "Services by type"))
    barras_html(atenciones_df)
with c2:
    subtitulo(L("Pacientes según número de atenciones", "Patients by number of services"))
    dist = por_paciente.clip(upper=7).value_counts().sort_index()
    barras_html(pd.DataFrame({"categoria": [(f"{k}+" if k == 7 else f"{k}") + " " + L("atenciones" if k > 1 else "atención", "services" if k > 1 else "service")
                                            for k in dist.index], "n": dist.values}), clase="teal")
    nota(L("Cada servicio cuenta como una atención: triaje, consulta, cada prueba de laboratorio, entrega de "
           "medicamentos, cada servicio de SSR, procedimientos de enfermería, POCUS, etc. Las pruebas del ViEpi no se cuentan dos veces.",
           "Each service counts as one: triage, consultation, each lab test, medication dispensing, each SRH service, nursing "
           "procedures, POCUS, etc. ViEpi tests are not counted twice."))
if n_dias > 1:
    subtitulo(L("Pacientes y atenciones por día", "Patients and services per day"))
    dias_x = sorted(P["fecha_actividad"].dt.date.unique())
    pac_d = P.groupby(P["fecha_actividad"].dt.date).size().reindex(dias_x).fillna(0).astype(int)
    A["_dia"] = A["fecha_actividad"].dt.date
    at_d = (A.groupby("_dia")["_aten"].sum().reindex(dias_x).fillna(0) + pac_d).astype(int)
    tendencia([fecha_corta(pd.Timestamp(d)) for d in dias_x],
              [(L("Pacientes", "Patients"), pac_d.tolist()), (L("Atenciones", "Services"), at_d.tolist())], [TEAL, NAVY])

# ============================================================================
# 5. ATENCIÓN CLÍNICA
# ============================================================================
seccion(L("Atención clínica", "Clinical care"))
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Top 10 — Motivos de consulta", "Top 10 — Chief complaints"))
    barras_html(mot.head(10))
with c2:
    subtitulo(L("Top 10 — Diagnósticos clínicos", "Top 10 — Clinical diagnoses"))
    barras_html(dx.head(10), clase="teal")
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Diagnósticos asociados a la emergencia por El Niño", "El Niño emergency-related diagnoses"))
    de = conteo(A, "diagnostico", multiple=True, orden=DX_EMERGENCIA)
    barras_html(de[de["n"] > 0].sort_values("n", ascending=False),
                vacio=L("Sin diagnósticos asociados a la emergencia.", "No emergency-related diagnoses."))
with c2:
    if total_dx:
        resp = n_dx(["viral_resp", "bact_resp"])
        gi = n_dx(["parasitosis", "gastritis", "hpylori", "eda"])
        ncd = n_dx(["hipertension", "diabetes", "dislipidemia", "epoc", "erc"])
        vect = n_dx(["dengue", "malaria", "leptospirosis"])
        piel = n_dx(["dermatitis", "micotica", "escabiosis", "pioderma", "celulitis"])
        mental = n_dx(["depresion", "ansiedad", "tept", "consumo_spa", "estres_agudo"])
        nota(L(f"<b class='t'>⚠ RESUMEN EPIDEMIOLÓGICO (automático)</b><br>Diagnósticos más frecuentes: <b>{esc(lista(dx_esp, 3))}</b>.<br>"
               f"Respiratorio: <b>{resp} ({pct(resp, n_consultas)})</b> · Gastrointestinal: <b>{gi} ({pct(gi, n_consultas)})</b> · "
               f"Piel: <b>{piel} ({pct(piel, n_consultas)})</b> · Crónicas no transmisibles: <b>{ncd} ({pct(ncd, n_consultas)})</b> · "
               f"Dengue, malaria y leptospirosis: <b>{vect}</b> · Salud mental (incluye estrés agudo): <b>{mental}</b>.<br><i>Interpretación: equipo clínico.</i>",
               f"<b class='t'>⚠ EPIDEMIOLOGICAL SUMMARY (automatic)</b><br>Most frequent diagnoses: <b>{esc(lista(dx_esp, 3))}</b>.<br>"
               f"Respiratory: <b>{resp} ({pct(resp, n_consultas)})</b> · Gastrointestinal: <b>{gi} ({pct(gi, n_consultas)})</b> · "
               f"Skin: <b>{piel} ({pct(piel, n_consultas)})</b> · Non-communicable: <b>{ncd} ({pct(ncd, n_consultas)})</b> · "
               f"Dengue, malaria and leptospirosis: <b>{vect}</b> · Mental health (incl. acute stress): <b>{mental}</b>.<br><i>Interpretation: clinical team.</i>"), "mg-alert")

# ============================================================================
# 6. MEDICAMENTOS Y AYUDAS DIAGNÓSTICAS
# ============================================================================
seccion(L("Medicamentos y pruebas diagnósticas", "Medications and diagnostic tests"))
kpis([(pct(con_med, n_consultas), L("Consultas con medicamentos", "Consultations with medications")),
      (pct(con_pdx, n_consultas), L("% consultas con pruebas diagnósticas", "% with diagnostic tests")),
      (n_pruebas, L("Pruebas de laboratorio", "Lab tests")), (lab_alt, L("Con resultado alterado", "With abnormal result")),
      (len(pocus_reg), L("Ecografías POCUS", "POCUS scans"))])
c1, c2 = st.columns(2, gap="large")
with c1:
    subtitulo(L("Medicamentos entregados (n.º de consultas)", "Medications dispensed (no. of consultations)"))
    barras_html(conteo(A, "med_tipo", multiple=True, excluir=("no_entrego",)).sort_values("n", ascending=False).head(12))
with c2:
    subtitulo(L("Pruebas de laboratorio realizadas", "Lab tests performed"))
    barras_html(conteo(A, "lab_pruebas", multiple=True, excluir=NO).sort_values("n", ascending=False), clase="teal")
    subtitulo(L("POCUS por tipo de estudio", "POCUS by type of study"))
    barras_html(conteo(A, "pocus_tipo", multiple=True).sort_values("n", ascending=False))
    if rad_n:
        subtitulo(L("Radiología e imágenes", "Radiology and imaging"))
        barras_html(conteo(A, "rad_tipo", multiple=True).sort_values("n", ascending=False), clase="teal")
    nota(L(f"Pruebas con resultado alterado: {lab_alt}. POCUS con hallazgo anormal: {int((A['pocus_resultado'] == 'anormal').sum())}.",
           f"Tests with abnormal results: {lab_alt}. POCUS with abnormal findings: {int((A['pocus_resultado'] == 'anormal').sum())}."))

# ============================================================================
# 7. SALUD SEXUAL Y REPRODUCTIVA
# ============================================================================
seccion(L("Salud sexual y reproductiva", "Sexual and reproductive health"), "teal")
nota(L("Seguimiento a los servicios de salud sexual y reproductiva del Paquete de Servicios Iniciales Mínimos (PSIM): planificación "
       "familiar, tamizajes, salud materna y atención a mujeres en edad fértil (11 a 55 años), gestantes y lactantes.",
       "Monitoring of sexual and reproductive health services from the Minimum Initial Service Package (MISP): family planning, "
       "screening, maternal health and care for women of reproductive age (11–55), pregnant and breastfeeding women."), "mg-teal")
kpis([(len(mef), L("Mujeres en edad fértil", "Women of reproductive age")), (pct(mef_ssr, len(mef)), L("Con algún servicio de SSR", "With any SRH service")),
      (pct(mef_pf, len(mef)), L("Con asesoría en planificación", "With family planning counseling")), (metodo, L("Métodos anticonceptivos", "Contraceptive methods")),
      (gestantes, L("Gestantes", "Pregnant women")), (lactantes, L("Lactantes", "Breastfeeding women"))], clase="teal", primero=1)
c1, c2 = st.columns([1.1, 1], gap="large")
with c1:
    subtitulo(L("Servicios de salud sexual y reproductiva", "Sexual & reproductive health services"))
    et_ssr = {**ET.get("enf_ssr", {}), **ET.get("ssr_serv", {}),
              "lab_vih": L("Tamizaje de VIH", "HIV screening"), "lab_sifilis": L("Tamizaje de sífilis", "Syphilis screening"),
              "lab_hepb": L("Tamizaje de hepatitis B", "Hepatitis B screening"), "lab_embarazo": L("Prueba de embarazo", "Pregnancy test")}
    vc = ssr_todo.value_counts()
    barras_html(pd.DataFrame({"categoria": [et_ssr.get(c, c) for c in vc.index], "n": vc.values}), clase="teal")
    nota(L("Incluye los servicios registrados en la consulta médica, por enfermería y los tamizajes de laboratorio "
           "(VIH, sífilis, hepatitis B y embarazo).",
           "Includes services recorded in medical consultations, by nursing, and lab screening (HIV, syphilis, hepatitis B, pregnancy)."))
with c2:
    subtitulo(L("Indicadores de salud materna", "Maternal health indicators"))
    tabla([L("Indicador", "Indicator"), L("Valor", "Value"), L("Estado", "Status")], [
        [L("Gestantes atendidas", "Pregnant women seen"), gestantes, pill(L("Activo", "Active"), "teal")],
        [L("3.er trimestre (≥28 semanas)", "3rd trimester (≥28 weeks)"), tri3, pill(L("Prioridad", "Priority"), "rojo")],
        [L("2.º trimestre (14–27 semanas)", "2nd trimester (14–27 weeks)"), tri2, pill(L("Monitorear", "Monitor"), "ambar")],
        [L("1.er trimestre (<14 semanas)", "1st trimester (<14 weeks)"), tri1, pill(L("Prenatal temprano", "Early antenatal"), "azul")],
        [L("Con signos de alarma obstétrica", "With obstetric warning signs"), alarma, pill(L("Remitir", "Refer"), "rojo") if alarma else "—"],
        [L("Orientación en salud materna", "Maternal health counseling"), f"{orient}/{gestantes}",
         pill(L("Completo", "Complete"), "verde") if gestantes and orient >= gestantes else pill(L("Parcial", "Partial"), "ambar")],
        [L("Embarazos confirmados por POCUS", "Pregnancies confirmed by POCUS"), emb_pocus, "—"],
        [L("Pruebas de embarazo", "Pregnancy tests"), pruebas_emb, "—"],
    ], crudo=(2,), clase="teal")
if gestantes:
    nota(L(f"<b>⚠ ACCIÓN PRIORITARIA</b><br>{tri3} gestante(s) en 3.er trimestre y {alarma} con signos de alarma obstétrica: verificar "
           f"que la remisión se haya hecho efectiva. {max(gestantes - orient, 0)} gestante(s) sin orientación en salud materna registrada.",
           f"<b>⚠ PRIORITY ACTION</b><br>{tri3} pregnant woman/women in 3rd trimester and {alarma} with obstetric warning signs: verify "
           f"that referral was completed. {max(gestantes - orient, 0)} pregnant woman/women without recorded maternal health counseling."),
         "mg-teal")

# ============================================================================
# 8. VIGILANCIA EN SALUD PÚBLICA
# ============================================================================
seccion(L("Vigilancia en salud pública (ViEpi – MSP)", "Public health surveillance (ViEpi – MSP)"))
if eno_tab:
    c1, c2 = st.columns([1.3, 1], gap="large")
    with c1:
        subtitulo(L("Pruebas para eventos de notificación obligatoria", "Tests for notifiable diseases"))
        tabla([L("Evento", "Disease"), L("Pruebas", "Tests"), L("Reactivas", "Reactive"), L("Positividad", "Positivity"),
               L("Pendientes", "Pending")], eno_tab,
              total=["TOTAL", sum(r[1] for r in eno_tab), sum(r[2] for r in eno_tab),
                     pct(sum(r[2] for r in eno_tab), sum(r[1] for r in eno_tab), 1), sum(r[4] for r in eno_tab)])
    with c2:
        kpis([(len(reactivos_reg), L("Pacientes con resultado reactivo", "Patients with reactive result")),
              (f"{notificados}/{len(reactivos_reg)}", L("Notificados al ViEpi", "Reported to ViEpi"))], primero=1)
        vect = n_dx(["dengue", "malaria", "leptospirosis", "tuberculosis"])
        nota(L(f"Diagnósticos clínicos de eventos de interés (dengue, malaria, leptospirosis, sospecha de tuberculosis): <b>{vect}</b>.",
               f"Clinical diagnoses of priority events (dengue, malaria, leptospirosis, suspected TB): <b>{vect}</b>."), "mg-info")
else:
    nota(L("Aún no hay registros de pruebas para eventos de notificación obligatoria.", "No notifiable-disease test records yet."))

# ============================================================================
# 9. REMISIONES
# ============================================================================
seccion(L("Remisiones fuera de la brigada", "Referrals outside the brigade"))
kpis([(remitidos_p, L("Pacientes remitidos", "Patients referred")), (pct(remitidos_p, N), L("% de pacientes", "% of patients")),
      (int((A["ref_prioridad"] == "urgente").sum()), L("Remisiones urgentes", "Urgent referrals")),
      (ruta_prot, L("Con ruta de protección", "With protection pathway"))], primero=1)
c1, c2 = st.columns([1.2, 1], gap="large")
with c1:
    subtitulo(L("Servicio de destino", "Destination service"))
    barras_html(conteo(A, "ref_servicio").sort_values("n", ascending=False))
with c2:
    subtitulo(L("Prioridad de la remisión", "Referral priority"))
    r = conteo(A, "ref_prioridad", orden=["urgente", "prioritaria", "ordinaria"], incluir_cero=True)
    dona(r["categoria"].tolist(), r["n"].tolist(), [ROJO, AMBAR, TEAL])

# ============================================================================
# 10. SATISFACCIÓN Y PQR
# ============================================================================
seccion(L("Satisfacción y retroalimentación de los pacientes", "Patient satisfaction and feedback"))
c1, c2 = st.columns(2, gap="large")
q = conteo(A, "satisfaccion", orden=list(ET.get("satisfaccion", {}).keys()), incluir_cero=True)
with c1:
    subtitulo(L("¿Cómo califica la atención recibida?", "How do you rate the care received?"))
    qn = q[q["n"] > 0]
    dona(qn["categoria"].tolist(), qn["n"].tolist(), [NAVY, TEAL, AMBAR, ROJO, GRIS])
    nota(L(f"Basado en {cal_resp} respuestas. La pregunta la hace el médico al final de la consulta.",
           f"Based on {cal_resp} responses. Asked by the physician at the end of the consultation."))
with c2:
    subtitulo(L("Peticiones, quejas, reclamos, sugerencias y felicitaciones", "Requests, complaints, suggestions and compliments"))
    barras_html(conteo(A, "pqr_tipo", orden=list(ET.get("pqr_tipo", {}).keys())), clase="teal",
                vacio=L("Sin comentarios registrados.", "No feedback recorded."))
    nota(L(f"{pqr_n} pacientes dejaron un comentario. El texto se gestiona en el sistema de PQR de MedGlobal"
           + ("" if not VERSION_PUBLICA else " y no se muestra en la versión pública") + ".",
           f"{pqr_n} patients left feedback. The text is handled through MedGlobal's feedback system"
           + ("" if not VERSION_PUBLICA else " and is not shown in the public version") + "."))

# ============================================================================
# 11. DESAGREGACIÓN POR SEXO Y EDAD
# ============================================================================
seccion(L("Desagregación por sexo y edad", "Disaggregation by sex and age"))
todos = P["clave_paciente"]
filas = [
    [L("Personas atendidas", "People reached")] + por_grupo(todos),
    [L("Personas con discapacidad", "People with disabilities")] + por_grupo(P.loc[P["pcd"] == "si", "clave_paciente"]),
    [L("Personas remitidas", "People referred")] + por_grupo(A.loc[A["remitido"] == "si", "clave_paciente"]),
    [L("Personas con algún servicio de SSR", "People with any SRH service")] + por_grupo(con_ssr),
]
tabla([L("Indicador", "Indicator"), L("Mujeres ≥18", "Women ≥18"), L("Niñas <18", "Girls <18"), L("Hombres ≥18", "Men ≥18"),
       L("Niños <18", "Boys <18"), "Total"], filas)
nota(L("Personas únicas según el registro básico de cada paciente. Las atenciones se reportan como total, sin desagregación.",
       "Unique people from each patient's basic registration. Services are reported as a total, without disaggregation."))

subseccion(L("Personas atendidas por categoría poblacional", "People reached by population category"))
cat_rows = []
for c in ET.get("poblacion", {}):
    claves = P.loc[P["poblacion_principal"] == c, "clave_paciente"]
    v = por_grupo(claves)
    if v[-1]:
        cat_rows.append([etq("poblacion", c)] + v)
tabla([L("Categoría", "Category"), L("Mujeres ≥18", "Women ≥18"), L("Niñas <18", "Girls <18"), L("Hombres ≥18", "Men ≥18"),
       L("Niños <18", "Boys <18"), "Total"], cat_rows, total=["TOTAL"] + por_grupo(todos))

# ============================================================================
# 12. PACIENTES POR SEDE
# ============================================================================
seccion(L("Pacientes atendidos por sitio", "Patients seen by site"))
por_sede = P.groupby("sede").agg(n=("sede", "size"), ini=("fecha_actividad", "min"), fin=("fecha_actividad", "max"))
mx = max(por_sede["n"].max(), 1) if not por_sede.empty else 1
filas = ""
for s, r in por_sede.iterrows():
    fechas_s = fecha_corta(r.ini) if r.ini.date() == r.fin.date() else f"{fecha_corta(r.ini)}–{fecha_corta(r.fin)}"
    filas += (f"<div class='mg-bar' style='grid-template-columns:minmax(0,1.2fr) 100px minmax(60px,2fr) 100px'>"
              f"<div class='lb'><b>{esc(etq('sede', s))}</b></div><div style='color:#566273'>{fechas_s}</div>"
              f"<div class='t'><div class='f' style='width:{100 * r.n / mx:.1f}%'></div></div>"
              f"<div class='n'>{int(r.n)} · {pct(r.n, N, 1)}</div></div>")
st.markdown(f"<div class='mg-bars'>{filas}</div>", unsafe_allow_html=True)
if P["barrio"].notna().any():
    subtitulo(L("Pacientes por barrio (días 2 y 3)", "Patients by neighborhood (days 2 and 3)"))
    vb = P["barrio"].dropna().value_counts()
    barras_html(pd.DataFrame({"categoria": vb.index, "n": vb.values}), clase="teal")
    nota(L("Barrio escrito por el equipo en el formulario; nombres parecidos pueden aparecer por separado.",
           "Neighborhood typed by the team in the form; similar names may appear separately."))

# ============================================================================
# 13. EQUIPO DE LA BRIGADA (sin nombres: los nombres son solo para control interno en Kobo)
# ============================================================================
seccion(L("Equipo de la brigada", "Brigade team"))
Ap = A[A["profesional"].notna() & (A["profesional"] != "")]
n_prof = Ap["profesional"].nunique()
dias_prof = Ap.groupby("profesional")["fecha_actividad"].apply(lambda x: x.dt.date.nunique()).sum()
pac_prof = Ap.groupby("profesional")["clave_paciente"].nunique().sum()
kpis([(n_prof, L("Profesionales que atendieron", "Providers who saw patients")),
      (f"{pac_prof / dias_prof:.0f}" if dias_prof else "—", L("Pacientes por profesional al día", "Patients per provider per day")),
      (int(P["registrador"].nunique()), L("Personas en admisión", "Admission staff"))], primero=1)
nota(L("Equipo: 4 médicos generales y 4 estudiantes de medicina. Promedios sin identificar a ninguna persona; el detalle "
       "por profesional es de control interno y se consulta en la base de Kobo.",
       "Team: 4 general practitioners and 4 medical students. Averages without identifying anyone; detail by provider is "
       "for internal control and is available in the Kobo dataset."))

# ============================================================================
# 14. TABLA RESUMEN
# ============================================================================
seccion(L("Tabla resumen de indicadores clave", "Key indicators summary table"))
ind = [
    (L("Pacientes atendidos", "Patients seen"), N, "—", miles(N)),
    (L("Total de atenciones en salud", "Total health services"), total_atenciones, "—", miles(total_atenciones)),
    (L("Atenciones por paciente (promedio)", "Services per patient (average)"), int(por_paciente.sum()), N, f"{prom_atenciones:.1f}"),
    (L("% mujeres", "% women"), mujeres, N, pct(mujeres, N)),
    (L("% menores de 18 años", "% under 18"), menores18, N, pct(menores18, N)),
    (L("% personas mayores (≥60)", "% older adults (≥60)"), mayores60, N, pct(mayores60, N)),
    (L("% con discapacidad", "% with disability"), con_disc, N, pct(con_disc, N)),
    (L("% consultas con medicamentos", "% consultations with medications"), con_med, n_consultas, pct(con_med, n_consultas)),
    (L("% consultas con pruebas diagnósticas", "% consultations with diagnostic tests"), con_pdx, n_consultas, pct(con_pdx, n_consultas)),
    (L("% consultas con pruebas de laboratorio", "% consultations with lab tests"), con_lab, n_consultas, pct(con_lab, n_consultas)),
    (L("% mujeres en edad fértil con servicio de SSR", "% women of reproductive age with SRH service"), mef_ssr, len(mef), pct(mef_ssr, len(mef))),
    (L("% pacientes remitidos", "% patients referred"), remitidos_p, N, pct(remitidos_p, N)),
    (L("Reactivos notificados al ViEpi", "Reactive results reported to ViEpi"), notificados, len(reactivos_reg), pct(notificados, len(reactivos_reg))),
    (L("Satisfacción — buena o muy buena", "Satisfaction — good or very good"), muy_bueno + bueno, cal_resp, pct(muy_bueno + bueno, cal_resp)),
    (L("% pacientes alojados en el albergue", "% patients staying at the shelter"), albergados, N, pct(albergados, N)),
    (L("% consultas con diagnóstico asociado a la emergencia", "% consultations with emergency-related diagnosis"), emerg, n_consultas, pct(emerg, n_consultas)),
]
tabla([L("Indicador", "Indicator"), L("Valor", "Value"), L("Denominador", "Denominator"), L("Resultado", "Result")],
      [[a, miles(b), c if isinstance(c, str) else miles(c), d] for a, b, c, d in ind])

st.markdown(f"""<div class='mg-footer'>
  <span>MedGlobal · RMM Brigada de Salud San Pablo, Santa Elena · Emergencia El Niño · {esc(rango)} · {miles(N)} {L('pacientes', 'patients')}</span>
  <span>{L('Generado automáticamente desde Kobo', 'Auto-generated from Kobo data')} ·
        {L('Versión pública — sin datos personales', 'Public version — no personal data') if VERSION_PUBLICA else L('Uso interno · Confidencial', 'Internal use · Confidential')}</span>
</div>""", unsafe_allow_html=True)
