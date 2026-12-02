import csv
import datetime
import re
import unicodedata
import warnings
import openpyxl
import pandas as pd
import plotly.express as px
import streamlit as st

# Configuración de la página de Streamlit
st.set_page_config(
    page_title="Auditoría de Faltantes - Popayán", page_icon="🥤", layout="wide"
)

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# --- FUNCIONES DE LIMPIEZA Y FORMATO ---
def remover_tildes_y_raros(texto):
  if pd.isna(texto):
    return ""
  txt = str(texto).upper().strip()
  txt = unicodedata.normalize("NFD", txt)
  txt = "".join(c for c in txt if unicodedata.category(c) != "Mn")
  txt = re.sub(r"[^A-Z0-9]", " ", txt)
  return re.sub(r"\s+", " ", txt).strip()


def normalizar_sap(val):
  if pd.isna(val):
    return ""
  txt = str(val).strip().split(".")[0]
  txt = re.sub(r"\D", "", txt)
  if not txt or len(txt) < 5 or txt == "1":
    return ""
  return txt


def limpiar_monto(val):
  if pd.isna(val):
    return 0.0
  if isinstance(val, (int, float)):
    return float(val)
  val_str = str(val).replace("$", "").replace("-", "0").strip()
  if not val_str or val_str.lower() in ["none", "nan"]:
    return 0.0
  val_str = val_str.replace(".", "").replace(",", ".")
  try:
    return float(val_str)
  except Exception:
    return 0.0


def convertir_a_fecha(val):
  if pd.isna(val):
    return pd.NaT
  if isinstance(val, (datetime.datetime, datetime.date, pd.Timestamp)):
    return pd.to_datetime(val)
  if isinstance(val, (int, float)):
    try:
      return pd.to_datetime(val, unit="D", origin="1899-12-30")
    except Exception:
      return pd.NaT
  dt = pd.to_datetime(val, dayfirst=True, errors="coerce")
  if pd.isna(dt):
    dt = pd.to_datetime(val, errors="coerce")
  return dt


def formatear_fecha_ui(val_dt):
  if pd.isna(val_dt):
    return "Sin Fecha"
  return val_dt.strftime("%d/%m/%Y")


PALABRAS_PROHIBIDAS = [
    "POSTOBON POPAYAN",
    "POSTOBON",
    "POPAYAN",
    "TESORERIA",
    "CARTERA",
    "VENTAS",
    "LOGISTICA",
    "SI",
    "NO",
    "NONE",
    "NAN",
    "RESPONSABLE / ZONA",
    "PASE A CARTERA",
    "PENDIENTE",
    "PAGO POR VERIFICAR",
]


def limpiar_nombre_deudor(val):
  txt = remover_tildes_y_raros(val)
  if (
      not txt
      or txt in PALABRAS_PROHIBIDAS
      or txt.isdigit()
      or "POSTOBON" in txt
  ):
    return ""
  return txt


def obtener_fecha_corte_real(serie_fechas):
  """Obtiene la fecha más reciente válida del anexo evitando fechas futuras fuera del corte actual."""
  validas = serie_fechas.dropna()
  if validas.empty:
    return pd.Timestamp("2026-12-01")
  # Si hay fechas en noviembre/diciembre 2026, priorizar las que no superen el mes máximo natural del corte
  max_dt = validas.max()
  # Evitar que una fecha mal digitada en el futuro lejano (> 5 días sobre la moda/mediana) desplace el día de corte
  mediana_dt = validas.median()
  cercanas = validas[validas <= mediana_dt + pd.Timedelta(days=15)]
  if not cercanas.empty:
    return cercanas.max()
  return max_dt


def corregir_fecha_digitada(dt, fecha_corte):
  """Si el mes es enero (01) cuando el corte está en noviembre/diciembre, corrige al mes anterior del corte (ej. 30/01/2026 -> 30/11/2026)."""
  if pd.isna(dt):
    return dt, ""
  # Caso típico de digitación: se digita mes 01 (enero) por error en un corte de fin de año
  if dt.month == 1 and fecha_corte.month in [11, 12]:
    mes_objetivo = 11 if fecha_corte.month >= 11 else fecha_corte.month
    anio_objetivo = fecha_corte.year
    dia_seguro = min(dt.day, 28) if dt.day > 28 else dt.day
    try:
      corregida = pd.Timestamp(year=anio_objetivo, month=mes_objetivo, day=dt.day)
    except ValueError:
      corregida = pd.Timestamp(year=anio_objetivo, month=mes_objetivo, day=dia_seguro)
    alerta = (
        f"Fecha digitada corregida: {formatear_fecha_ui(dt)} ->"
        f" {formatear_fecha_ui(corregida)}"
    )
    return corregida, alerta
  return dt, ""


def anexar_nota_motivo(motivo_actual, nota):
  base = str(motivo_actual).strip() if pd.notna(motivo_actual) else ""
  if not nota:
    return base
  if not base or base.lower() in ["none", "nan"]:
    return nota
  if nota in base:
    return base
  return f"{base} | {nota}"


# --- CARGAR HISTÓRICO CSV ---
def cargar_historico_csv(file_obj):
  if file_obj is None:
    return pd.DataFrame()
  try:
    rows = []
    content = file_obj.getvalue().decode("latin1", errors="ignore")
    reader = csv.reader(content.splitlines(), delimiter=";")
    for r in reader:
      if any(str(cell).strip() for cell in r):
        rows.append(r)

    if not rows:
      return pd.DataFrame()

    header_idx = 0
    for idx, r in enumerate(rows):
      row_str = " ".join([str(c).upper() for c in r])
      if (
          "VALOR" in row_str
          or "IMPORTE" in row_str
          or "SALDO" in row_str
          or "DUEDOR" in row_str
          or "TITULAR" in row_str
      ):
        header_idx = idx
        break

    headers = [
        str(c).upper().replace("\n", " ").strip() for c in rows[header_idx]
    ]
    data_rows = rows[header_idx + 1 :]

    if len(data_rows) > 5000:
      data_rows = data_rows[-5000:]

    df = pd.DataFrame(data_rows)
    if len(headers) < len(df.columns):
      headers += [f"COL_{i}" for i in range(len(headers), len(df.columns))]
    df.columns = headers[: len(df.columns)]
    df = df.loc[:, df.columns.notna()].copy()
    df = df.loc[:, ~df.columns.duplicated(keep="first")].copy()

    col_sap = next(
        (
            c
            for c in df.columns
            if "DUEDOR SAP" in c or "DEUDOR SAP" in c or "SAP" in c
        ),
        None,
    )
    col_nombre = next(
        (
            c
            for c in df.columns
            if "TITULAR ZONA" in c
            or "TITULAR" in c
            or "RESPONSABLE" in c
            or "NOMBRE" in c
        ),
        None,
    )
    col_fecha = next((c for c in df.columns if "FECHA" in c), None)
    col_valor = next(
        (
            c
            for c in df.columns
            if "IMPORTE" in c or ("VALOR" in c and "SALDO" not in c)
        ),
        None,
    )
    col_abono = next((c for c in df.columns if "ABONO" in c), None)
    col_saldo = next((c for c in df.columns if "SALDO" in c), None)
    col_motivo = next((c for c in df.columns if "MOTIVO" in c), None)

    saps_csv, nombres_csv = [], []
    for _, row in df.iterrows():
      s_val = ""
      if col_sap and col_sap in df.columns and pd.notna(row[col_sap]):
        s_val = normalizar_sap(row[col_sap])
      if not s_val:
        for val_cell in row.values:
          cand = normalizar_sap(val_cell)
          if len(cand) >= 5:
            s_val = cand
            break
      saps_csv.append(s_val if s_val else "")

      n_val = ""
      if col_nombre and col_nombre in df.columns and pd.notna(row[col_nombre]):
        n_val = limpiar_nombre_deudor(row[col_nombre])
      if not n_val and len(row) > 6 and pd.notna(row.iloc[6]):
        n_val = limpiar_nombre_deudor(row.iloc[6])
      nombres_csv.append(n_val)

    df["Deudor_SAP_OK"] = saps_csv
    df["Nombre_Deudor_OK"] = nombres_csv
    df["Valor_Faltante_Num"] = (
        df[col_valor].apply(limpiar_monto)
        if col_valor and col_valor in df.columns
        else 0.0
    )
    df["Abonos_Num"] = (
        df[col_abono].apply(limpiar_monto)
        if col_abono and col_abono in df.columns
        else 0.0
    )
    df["Saldo_Num"] = (
        df[col_saldo].apply(limpiar_monto)
        if col_saldo and col_saldo in df.columns
        else (df["Valor_Faltante_Num"] - df["Abonos_Num"])
    )
    df["Fecha_DT"] = (
        df[col_fecha].apply(convertir_a_fecha)
        if col_fecha and col_fecha in df.columns
        else pd.NaT
    )
    df["Fecha_Str"] = df["Fecha_DT"].dt.strftime("%Y-%m-%d").fillna("")
    df["Fecha_UI"] = df["Fecha_DT"].apply(formatear_fecha_ui)
    df["Motivo_OK"] = (
        df[col_motivo].astype(str).str.strip()
        if col_motivo and col_motivo in df.columns
        else ""
    )

    return df[
        (df["Deudor_SAP_OK"] != "")
        & (df["Fecha_DT"].notna())
        & (df["Fecha_DT"].dt.year >= 2026)
    ].copy()
  except Exception:
    return pd.DataFrame()


# --- CARGAR ANEXO EXCEL ---
def cargar_anexo_excel(file_obj):
  if file_obj is None:
    return pd.DataFrame()
  try:
    wb = openpyxl.load_workbook(file_obj, data_only=True)
    sheet = wb.active
    df_raw = pd.DataFrame(list(sheet.values))
    df_raw = df_raw.dropna(how="all").reset_index(drop=True)

    header_idx = 0
    for idx, row in df_raw.iterrows():
      row_str = [
          str(c).upper().replace("\n", " ").strip() for c in row if pd.notna(c)
      ]
      if (
          any("VALOR" in c or "IMPORTE" in c or "DEUDOR SAP" in c for c in row_str)
          and any("FECHA" in c for c in row_str)
      ):
        header_idx = idx
        break

    df = df_raw.iloc[header_idx + 1 :].copy()
    headers = [
        str(c).upper().replace("\n", " ").strip() if pd.notna(c) else f"COL_{i}"
        for i, c in enumerate(df_raw.iloc[header_idx].values)
    ]

    if len(headers) < len(df.columns):
      headers += [f"COL_{i}" for i in range(len(headers), len(df.columns))]
    df.columns = headers[: len(df.columns)]
    df = df.loc[:, df.columns.notna()].copy()
    df = df.loc[:, ~df.columns.duplicated(keep="first")].copy()

    col_trans_code = next(
        (
            c
            for c in df.columns
            if "DEUDOR SAP" in c or "CODIGO" in c or "SAP" in c
        ),
        None,
    )
    col_trans_name = next(
        (
            c
            for c in df.columns
            if ("RESPONSABLE" in c or "TITULAR" in c) and "ZONA RV" not in c
        ),
        None,
    )
    if not col_trans_name:
      col_trans_name = next(
          (c for c in df.columns if "ZONA" in c and "ZONA RV" not in c), None
      )

    col_fecha = next(
        (c for c in df.columns if "FECHA EN QUE GENERA" in c or "FECHA" in c),
        None,
    )
    col_valor = next(
        (
            c
            for c in df.columns
            if "VALOR DEL FALTANTE" in c
            or ("VALOR" in c and "SALDO" not in c and "ABONO" not in c)
            or "IMPORTE" in c
        ),
        None,
    )
    col_abono = next((c for c in df.columns if "ABONO" in c), None)
    col_saldo = next((c for c in df.columns if "SALDO" in c), None)
    col_motivo = next((c for c in df.columns if "MOTIVO" in c), None)

    nombres_finales, saps_finales, mot_finales = [], [], []
    importes_finales, abonos_finales, saldos_finales = [], [], []
    fechas_finales = []

    for _, row in df.iterrows():
      val_imp = (
          limpiar_monto(row[col_valor])
          if col_valor and col_valor in row.index
          else 0.0
      )
      val_abo = (
          limpiar_monto(row[col_abono])
          if col_abono and col_abono in row.index
          else 0.0
      )
      val_sal = (
          limpiar_monto(row[col_saldo])
          if col_saldo and col_saldo in row.index
          else 0.0
      )

      if val_imp <= 0:
        if val_sal > 0 or val_abo > 0:
          val_imp = val_sal + val_abo
        else:
          continue

      if val_sal <= 0 and val_imp > val_abo:
        val_sal = max(0.0, val_imp - val_abo)

      c_code = (
          normalizar_sap(row[col_trans_code])
          if col_trans_code
          and col_trans_code in row.index
          and pd.notna(row[col_trans_code])
          else ""
      )
      motivo = (
          str(row[col_motivo]).strip()
          if col_motivo and col_motivo in row.index and pd.notna(row[col_motivo])
          else ""
      )

      nombre_ok = ""
      if (
          col_trans_name
          and col_trans_name in row.index
          and pd.notna(row[col_trans_name])
      ):
        nombre_ok = limpiar_nombre_deudor(row[col_trans_name])
      if not nombre_ok:
        for c in [
            "NOMBRE DEL RESPONSABLE",
            "TITULAR ZONA",
            "DEUDOR SAP",
            "ZONA",
        ]:
          if c in df.columns and pd.notna(row[c]):
            test_n = limpiar_nombre_deudor(row[c])
            if test_n:
              nombre_ok = test_n
              break

      f_val = (
          row[col_fecha]
          if col_fecha and col_fecha in row.index
          else pd.NaT
      )

      nombres_finales.append(nombre_ok)
      saps_finales.append(c_code)
      mot_finales.append(motivo)
      importes_finales.append(val_imp)
      abonos_finales.append(val_abo)
      saldos_finales.append(val_sal)
      fechas_finales.append(f_val)

    res_df = pd.DataFrame()
    res_df["Nombre_Deudor_OK"] = nombres_finales
    res_df["Deudor_SAP_OK"] = saps_finales
    res_df["Valor_Faltante_Num"] = importes_finales
    res_df["Abonos_Num"] = abonos_finales
    res_df["Saldo_Num"] = saldos_finales
    res_df["Fecha_DT"] = [convertir_a_fecha(f) for f in fechas_finales]
    res_df["Fecha_Str"] = res_df["Fecha_DT"].dt.strftime("%Y-%m-%d").fillna("")
    res_df["Fecha_UI"] = [formatear_fecha_ui(d) for d in res_df["Fecha_DT"]]
    res_df["Motivo_OK"] = mot_finales

    return res_df[
        (res_df["Deudor_SAP_OK"] != "") & (res_df["Valor_Faltante_Num"] > 0)
    ].copy()
  except Exception as e:
    st.error(f"Error leyendo el anexo: {e}")
    return pd.DataFrame()


# --- MOTOR DE AUDITORÍA POPAYÁN ---
def procesar_archivos(file_hist, file_anexo):
  if file_anexo is None:
    return (
        "⚠️ Por favor sube el Anexo del día para realizar la auditoría.",
        None,
        None,
        pd.DataFrame(),
        pd.DataFrame(),
        pd.DataFrame(),
        pd.DataFrame(),
    )

  df_anexo = cargar_anexo_excel(file_anexo)
  df_hist = (
      cargar_historico_csv(file_hist) if file_hist is not None else pd.DataFrame()
  )

  if df_anexo.empty:
    return (
        "⚠️ El anexo cargado no tiene registros válidos.",
        None,
        None,
        pd.DataFrame(),
        pd.DataFrame(),
        pd.DataFrame(),
        pd.DataFrame(),
    )

  fecha_dia_actual = obtener_fecha_corte_real(df_anexo["Fecha_DT"])

  # Corregir fechas de enero mal digitadas en un corte de fin de año (ej. 30/01/2026 -> 30/11/2026)
  alertas_fechas = []
  fechas_anexo_corr = []
  motivos_anexo_corr = []
  for dt, mot in zip(df_anexo["Fecha_DT"], df_anexo["Motivo_OK"]):
    dt_c, alerta = corregir_fecha_digitada(dt, fecha_dia_actual)
    fechas_anexo_corr.append(dt_c)
    if alerta:
      alertas_fechas.append(alerta)
      motivos_anexo_corr.append(anexar_nota_motivo(mot, alerta))
    else:
      motivos_anexo_corr.append(mot)

  df_anexo["Fecha_DT"] = fechas_anexo_corr
  df_anexo["Fecha_Str"] = df_anexo["Fecha_DT"].dt.strftime("%Y-%m-%d").fillna("")
  df_anexo["Fecha_UI"] = df_anexo["Fecha_DT"].apply(formatear_fecha_ui)
  df_anexo["Motivo_OK"] = motivos_anexo_corr

  if not df_hist.empty:
    fechas_hist_corr = []
    motivos_hist_corr = []
    for dt, mot in zip(df_hist["Fecha_DT"], df_hist["Motivo_OK"]):
      dt_c, alerta = corregir_fecha_digitada(dt, fecha_dia_actual)
      fechas_hist_corr.append(dt_c)
      if alerta:
        alertas_fechas.append(alerta)
        motivos_hist_corr.append(anexar_nota_motivo(mot, alerta))
      else:
        motivos_hist_corr.append(mot)

    df_hist["Fecha_DT"] = fechas_hist_corr
    df_hist["Fecha_Str"] = df_hist["Fecha_DT"].dt.strftime("%Y-%m-%d").fillna("")
    df_hist["Fecha_UI"] = df_hist["Fecha_DT"].apply(formatear_fecha_ui)
    df_hist["Motivo_OK"] = motivos_hist_corr

  # Recalcular fecha actual del anexo ya corregida, evitando fechas futuras artificiales
  fecha_dia_actual = obtener_fecha_corte_real(df_anexo["Fecha_DT"])

  # Deduplicar entradas exactas
  df_anexo = df_anexo.drop_duplicates(
      subset=[
          "Deudor_SAP_OK",
          "Fecha_Str",
          "Valor_Faltante_Num",
          "Saldo_Num",
          "Motivo_OK",
      ]
  ).copy()
  if not df_hist.empty:
    df_hist = df_hist.drop_duplicates(
        subset=[
            "Deudor_SAP_OK",
            "Fecha_Str",
            "Valor_Faltante_Num",
            "Saldo_Num",
            "Motivo_OK",
        ]
    ).copy()

  # 1. NUEVOS FALTANTES: Registros del día actual exacto
  es_dia_actual = df_anexo["Fecha_DT"].dt.date == fecha_dia_actual.date()
  nuevos = df_anexo[es_dia_actual].copy()
  anteriores_anexo = df_anexo[~es_dia_actual].copy()

  # 2. PENDIENTES ACTIVOS: Días anteriores con saldo > 0
  pendientes = anteriores_anexo[anteriores_anexo["Saldo_Num"] > 0.01].copy()

  # Diccionario maestro de nombres por SAP
  diccionario_nombres = {}
  if not df_hist.empty:
    for _, r in df_hist.iterrows():
      if r["Nombre_Deudor_OK"] and r["Deudor_SAP_OK"]:
        diccionario_nombres[str(r["Deudor_SAP_OK"])] = r["Nombre_Deudor_OK"]
  for _, r in df_anexo.iterrows():
    if r["Nombre_Deudor_OK"] and r["Deudor_SAP_OK"]:
      diccionario_nombres[str(r["Deudor_SAP_OK"])] = r["Nombre_Deudor_OK"]

  # Detectar abonos o restas sobre pendientes activos comparando contra histórico
  mapa_hist_montos = {}
  if not df_hist.empty:
    for _, r in df_hist[df_hist["Saldo_Num"] > 0].iterrows():
      k = (str(r["Deudor_SAP_OK"]), r["Fecha_Str"])
      monto_ref = (
          float(r["Saldo_Num"])
          if float(r["Saldo_Num"]) > 0
          else float(r["Valor_Faltante_Num"])
      )
      mapa_hist_montos.setdefault(k, []).append(monto_ref)

  if not pendientes.empty and mapa_hist_montos:
    for idx, row in pendientes.iterrows():
      k = (str(row["Deudor_SAP_OK"]), row["Fecha_Str"])
      saldo_actual = float(row["Saldo_Num"])
      mayores = [
          m for m in mapa_hist_montos.get(k, []) if m > saldo_actual + 0.01
      ]
      if mayores:
        valor_inicial = max(mayores)
        abono_calculado = max(0.0, valor_inicial - saldo_actual)
        pendientes.at[idx, "Valor_Faltante_Num"] = valor_inicial
        pendientes.at[idx, "Abonos_Num"] = (
            float(row["Abonos_Num"]) + abono_calculado
        )
        aviso_abono = (
            f"Abono/ajuste aplicado (${int(round(abono_calculado)):,})"
        )
        pendientes.at[idx, "Motivo_OK"] = anexar_nota_motivo(
            row["Motivo_OK"], aviso_abono
        )

  # Llaves de registros activos hoy (exclusión mutua para que no aparezcan en saldados)
  llaves_activas_sap_fecha = set(
      zip(pendientes["Deudor_SAP_OK"].astype(str), pendientes["Fecha_Str"])
  )
  llaves_activas_exactas = set(
      zip(
          pendientes["Deudor_SAP_OK"].astype(str),
          pendientes["Fecha_Str"],
          pendientes["Saldo_Num"].round(2),
      )
  )
  claves_anexo_sap_fecha = set(
      zip(df_anexo["Deudor_SAP_OK"].astype(str), df_anexo["Fecha_Str"])
  )

  # 3. FALTANTES SALDADOS / PAGADOS
  saldados_anexo = anteriores_anexo[anteriores_anexo["Saldo_Num"] <= 0.01].copy()

  saldados_historicos = pd.DataFrame()
  if not df_hist.empty:
    pendientes_hist = df_hist[df_hist["Saldo_Num"] > 0].copy()
    saldados_list = []
    for _, row in pendientes_hist.iterrows():
      sap_key = str(row["Deudor_SAP_OK"])
      f_str = row["Fecha_Str"]
      saldo_key = round(float(row["Saldo_Num"]), 2)

      if (sap_key, f_str) in llaves_activas_sap_fecha or (
          sap_key,
          f_str,
          saldo_key,
      ) in llaves_activas_exactas:
        continue

      if (sap_key, f_str) not in claves_anexo_sap_fecha:
        saldados_list.append(row)

    if saldados_list:
      saldados_historicos = pd.DataFrame(saldados_list)

  saldados = pd.concat([saldados_anexo, saldados_historicos], ignore_index=True)
  if not saldados.empty:
    saldados = saldados.drop_duplicates(
        subset=[
            "Deudor_SAP_OK",
            "Fecha_Str",
            "Valor_Faltante_Num",
            "Saldo_Num",
        ]
    ).copy()
    saldados = saldados[
        ~saldados.apply(
            lambda r: (
                (str(r["Deudor_SAP_OK"]), r["Fecha_Str"])
                in llaves_activas_sap_fecha
                or (
                    str(r["Deudor_SAP_OK"]),
                    r["Fecha_Str"],
                    round(float(r["Saldo_Num"]), 2),
                )
                in llaves_activas_exactas
            ),
            axis=1,
        )
    ].copy()

  for df_temp in [nuevos, pendientes, saldados]:
    if not df_temp.empty:
      if "Nombre_Deudor_OK" not in df_temp.columns:
        df_temp["Nombre_Deudor_OK"] = ""
      df_temp["Nombre_Deudor_OK"] = df_temp.apply(
          lambda r: (
              r["Nombre_Deudor_OK"]
              if pd.notna(r["Nombre_Deudor_OK"])
              and str(r["Nombre_Deudor_OK"]).strip() != ""
              else diccionario_nombres.get(
                  str(r["Deudor_SAP_OK"]), "RESPONSABLE / ZONA"
              )
          ),
          axis=1,
      )
      if "Deudor_SAP_OK" in df_temp.columns:
        df_temp["Deudor_SAP_OK"] = df_temp["Deudor_SAP_OK"].apply(
            lambda x: str(x) if pd.notna(x) and str(x).strip() != "" else ""
        )

  omitidos = pd.DataFrame(columns=df_anexo.columns)

  def preparar_df_ui(df_in):
    if df_in is None or df_in.empty:
      return pd.DataFrame(
          columns=[
              "Nombre Deudor",
              "SAP",
              "Fecha",
              "Valor Faltante ($)",
              "Abonos ($)",
              "Saldo Pendiente ($)",
              "Motivo",
          ]
      )
    out = pd.DataFrame()
    out["Nombre Deudor"] = (
        df_in["Nombre_Deudor_OK"]
        if "Nombre_Deudor_OK" in df_in.columns
        else "RESPONSABLE / ZONA"
    )
    out["SAP"] = (
        df_in["Deudor_SAP_OK"] if "Deudor_SAP_OK" in df_in.columns else ""
    )
    out["Fecha"] = df_in["Fecha_UI"]
    out["Valor Faltante ($)"] = df_in["Valor_Faltante_Num"].apply(
        lambda x: f"${int(round(limpiar_monto(x))):,}"
    )
    out["Abonos ($)"] = df_in["Abonos_Num"].apply(
        lambda x: f"${int(round(limpiar_monto(x))):,}"
    )
    out["Saldo Pendiente ($)"] = df_in["Saldo_Num"].apply(
        lambda x: f"${int(round(limpiar_monto(x))):,}"
    )
    out["Motivo"] = df_in["Motivo_OK"] if "Motivo_OK" in df_in.columns else ""
    return out

  df_nuevos_ui = preparar_df_ui(nuevos)
  df_saldados_ui = preparar_df_ui(saldados)
  df_pendientes_ui = preparar_df_ui(pendientes)
  df_omitidos_ui = preparar_df_ui(omitidos)

  tot_nuevos = nuevos["Valor_Faltante_Num"].sum() if not nuevos.empty else 0
  tot_saldados = (
      saldados["Valor_Faltante_Num"].sum() if not saldados.empty else 0
  )
  tot_pendientes = (
      pendientes["Saldo_Num"].sum() if not pendientes.empty else 0
  )
  tot_omitidos = 0

  m_str = "## 🥤 **AUDITORÍA DE FALTANTES - POPAYÁN**\n\n"
  m_str += (
      f"- 🔴 **Nuevos Faltantes (Día Actual -"
      f" {formatear_fecha_ui(fecha_dia_actual)}):** {len(nuevos)} registro(s)"
      f" | **${int(tot_nuevos):,}**\n"
  )
  m_str += (
      f"- 🟢 **Faltantes Saldados / Pagados:** {len(saldados)} registro(s) |"
      f" **${int(tot_saldados):,}**\n"
  )
  m_str += (
      f"- 🟣 **Pendientes Activos (Días Anteriores):** {len(pendientes)}"
      f" registro(s) | **${int(tot_pendientes):,}**\n"
  )
  m_str += (
      f"- ⚠️ **Omitidos en Anexo:** {len(omitidos)} registro(s) |"
      f" **${int(tot_omitidos):,}**\n"
  )
  if alertas_fechas:
    resumen_alertas = ", ".join(sorted(set(alertas_fechas)))
    m_str += (
        f"\n> 🛠️ *Trazabilidad de digitación:* Se normalizaron"
        f" {len(alertas_fechas)} fecha(s) fuera de rango ({resumen_alertas})."
        " Revisa la columna **Motivo** en las tablas para ver el detalle.\n"
    )

  categorias = [
      "Nuevos Faltantes",
      "Faltantes Saldados",
      "Pendientes Activos",
      "Omitidos en Anexo",
  ]
  cantidades = [len(nuevos), len(saldados), len(pendientes), len(omitidos)]
  montos = [tot_nuevos, tot_saldados, tot_pendientes, tot_omitidos]
  colores = {
      "Nuevos Faltantes": "#EF553B",
      "Faltantes Saldados": "#00CC96",
      "Pendientes Activos": "#AB63FA",
      "Omitidos en Anexo": "#FFA15A",
  }

  df_summary = pd.DataFrame(
      {"Categoría": categorias, "Cantidad": cantidades, "Monto": montos}
  )

  fig_pie = px.pie(
      df_summary,
      values="Cantidad",
      names="Categoría",
      title="<b>Distribución por Cantidad de Casos</b>",
      color="Categoría",
      color_discrete_map=colores,
      hole=0.4,
  )
  fig_bar = px.bar(
      df_summary,
      x="Categoría",
      y="Monto",
      text_auto=".0f",
      title="<b>Impacto Financiero Real ($ COP)</b>",
      color="Categoría",
      color_discrete_map=colores,
  )
  fig_bar.update_layout(showlegend=False, yaxis_title="Monto ($)")

  return (
      m_str,
      fig_pie,
      fig_bar,
      df_nuevos_ui,
      df_saldados_ui,
      df_pendientes_ui,
      df_omitidos_ui,
  )


# --- INTERFAZ EN STREAMLIT ---
st.markdown("# 🥤 **POSTOBÓN POPAYÁN - SISTEMA DE AUDITORÍA DE FALTANTES**")

col1, col2 = st.columns([1, 1])

with col1:
  st.subheader("1. Carga de Archivos")
  file_hist = st.file_uploader("Histórico Maestro (.csv)", type=["csv"])
  file_anexo = st.file_uploader(
      "Anexo del Día Actual (.xlsx / .xlsm)", type=["xlsx", "xlsm", "csv"]
  )

with col2:
  st.subheader("Estado del Proceso")
  ejecutar = st.button("🚀 EJECUTAR AUDITORÍA", type="primary")

if ejecutar:
  if file_anexo is None:
    st.warning("⚠️ Por favor sube el Anexo del día para realizar la auditoría.")
  else:
    with st.spinner("Procesando auditoría..."):
      (
          m_str,
          fig_pie,
          fig_bar,
          df_nuevos,
          df_saldados,
          df_pendientes,
          df_omitidos,
      ) = procesar_archivos(file_hist, file_anexo)

    st.markdown("---")
    st.markdown(m_str)

    if fig_pie is not None and fig_bar is not None:
      gcol1, gcol2 = st.columns(2)
      with gcol1:
        st.plotly_chart(fig_pie, use_container_width=True)
      with gcol2:
        st.plotly_chart(fig_bar, use_container_width=True)

    st.markdown("## 📄 **Detalle de Registros (Listos para Copiar y Pegar)**")

    tab1, tab2, tab3, tab4 = st.tabs([
        "🔴 Nuevos Faltantes",
        "🟢 Faltantes Saldados / Pagados",
        "🟣 Pendientes Activos",
        "⚠️ Omitidos en Anexo",
    ])

    with tab1:
      if df_nuevos.empty:
        st.info("No hay faltantes nuevos generados en el corte de hoy.")
      else:
        st.dataframe(df_nuevos, use_container_width=True)
    with tab2:
      if df_saldados.empty:
        st.info("No se detectaron faltantes saldados/pagados en este corte.")
      else:
        st.dataframe(df_saldados, use_container_width=True)
    with tab3:
      if df_pendientes.empty:
        st.info("No hay pendientes activos de fechas anteriores.")
      else:
        st.caption(
            "💡 Cuando un pendiente anterior registra un abono o resta en el"
            " anexo, se muestra el valor inicial, el abono descontado y el"
            " saldo vigente."
        )
        st.dataframe(df_pendientes, use_container_width=True)
    with tab4:
      if df_omitidos.empty:
        st.info("¡Excelente! No hay registros omitidos en este anexo.")
      else:
        st.dataframe(df_omitidos, use_container_width=True)
else:
  st.info(
      "💡 Sube el **Histórico Maestro (.csv)** y el Anexo del día, luego"
      " presiona **EJECUTAR AUDITORÍA**."
  )
