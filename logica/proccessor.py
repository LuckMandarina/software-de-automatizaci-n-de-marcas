import pandas as pd
import re
from datetime import datetime, timedelta

TOLERANCIA = 10  # minutos


# ─────────────────────────────────────────────
#  NORMALIZACIÓN DE HORAS (12h y 24h mixto)
# ─────────────────────────────────────────────

def normalizar_hora(valor):
    """
    Convierte cualquier formato de hora a un objeto datetime.time.

    Acepta:
      - Formato 24h: "13:00", "13:00:00"
      - Formato 12h: "1:00 PM", "1:00 AM", "1 PM"
      - datetime.time ya parseado por pandas
      - datetime / Timestamp (extrae solo la hora)

    Retorna datetime.time o None si no se puede parsear.
    """
    # pd.isna() puede lanzar TypeError con algunos objetos, usamos try/except
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass

    # Ya es un objeto time (pandas puede leerlo así desde Excel)
    if isinstance(valor, datetime):
        # Excel almacena horas >23:59 como duración acumulada.
        # Pandas las convierte a datetime(1900, 1, X, hh, mm).
        # Calculamos la hora real haciendo módulo 24 sobre las horas totales.
        if valor.year == 1900:
            dias_extra = (valor.date() - valor.date().replace(day=1)).days
            horas_total = dias_extra * 24 + valor.hour
            hora_real = horas_total % 24
            return valor.replace(hour=hora_real, day=1).time()
        return valor.time()
    if hasattr(valor, "hour"):          # datetime.time
        return valor if isinstance(valor, type(datetime.min.time())) else valor.time()

    texto = str(valor).strip().upper()

    # Quitar segundos si vienen (:SS al final antes de AM/PM o al final)
    texto = re.sub(r'(\d{1,2}:\d{2}):\d{2}(\s*[AP]M)?', r'\1\2', texto)

    formatos_12h = ["%I:%M %p", "%I %p", "%I:%M%p"]
    formatos_24h = ["%H:%M", "%H:%M:%S"]

    for fmt in formatos_12h + formatos_24h:
        try:
            return datetime.strptime(texto, fmt).time()
        except ValueError:
            continue

    return None  # No se pudo parsear


# ─────────────────────────────────────────────
#  CONSTRUCCIÓN DE DATETIME CON SOPORTE NOCTURNO
# ─────────────────────────────────────────────

def construir_datetime(fecha_base, hora):
    """
    Combina una fecha con un objeto time.
    Si la fecha_base ya es un Timestamp/datetime, lo usa directamente.
    """
    if fecha_base is None or hora is None:
        return None
    if isinstance(fecha_base, str):
        fecha_base = pd.to_datetime(fecha_base, dayfirst=True)
    try:
        if pd.isna(fecha_base):
            return None
    except (TypeError, ValueError):
        pass
    fecha = fecha_base.date() if hasattr(fecha_base, 'date') else fecha_base
    return datetime.combine(fecha, hora)


def resolver_turno_nocturno(dt_entrada, dt_salida):
    """
    Si la salida es MENOR que la entrada, asumimos que la salida
    fue al día siguiente (turno nocturno que cruza medianoche).

    Ejemplo: entrada 13:00 del lunes → salida 01:00 → se ajusta a 01:00 del martes.
    """
    if dt_entrada is None or dt_salida is None:
        return dt_entrada, dt_salida

    if dt_salida < dt_entrada:
        dt_salida += timedelta(days=1)

    return dt_entrada, dt_salida


# ─────────────────────────────────────────────
#  ANÁLISIS DE CADA FILA
# ─────────────────────────────────────────────

def analizar_fila(row, tolerancia):
    """
    Recibe una fila ya procesada con columnas datetime y devuelve
    un string con el estado: "OK" o lista de errores separados por " | ".
    """
    errores = []

    entrada      = row.get("_entrada_dt")
    salida       = row.get("_salida_dt")
    entrada_esp  = row.get("_entrada_esp_dt")
    salida_esp   = row.get("_salida_esp_dt")

    # pd.isna cubre None, float nan y NaT (que 'is None' NO detecta)
    entrada_vacia  = entrada     is None or pd.isna(entrada)
    salida_vacia   = salida      is None or pd.isna(salida)
    ent_esp_ok     = entrada_esp is not None and not pd.isna(entrada_esp)
    sal_esp_ok     = salida_esp  is not None and not pd.isna(salida_esp)

    if entrada_vacia:
        errores.append("Falta entrada")

    if salida_vacia:
        errores.append("Falta salida")

    # Tardía en entrada
    if not entrada_vacia and ent_esp_ok:
        diff_entrada = (entrada - entrada_esp).total_seconds() / 60
        if diff_entrada > tolerancia:
            errores.append(f"Tardía entrada {int(diff_entrada)} min")

    # Salida anticipada
    if not salida_vacia and sal_esp_ok:
        diff_salida = (salida_esp - salida).total_seconds() / 60
        if diff_salida > tolerancia:
            errores.append(f"Salida anticipada {int(diff_salida)} min")

    return "OK" if not errores else " | ".join(errores)


# ─────────────────────────────────────────────
#  FUNCIÓN PRINCIPAL
# ─────────────────────────────────────────────

def procesar_excel(ruta, tolerancia=TOLERANCIA):
    """
    Lee el Excel, normaliza horas en formato mixto (12h/24h),
    resuelve turnos nocturnos y calcula el estado de cada marca.

    Columnas esperadas en el Excel:
      empleado, fecha_entrada, entrada, fecha_salida, salida,
      fecha_entrada_esperada, entrada_esperada,
      fecha_salida_esperada, salida_esperada

    Si no hay columnas de fecha separadas para esperados,
    se reutiliza fecha_entrada.
    """
    df = pd.read_excel(ruta)
    df.columns = df.columns.str.strip().str.lower().str.replace(" ", "_")

    # ── Parsear fechas ──────────────────────────────────────────────
    for col_fecha in ["fecha_entrada", "fecha_salida",
                      "fecha_entrada_esperada", "fecha_salida_esperada"]:
        if col_fecha in df.columns:
            df[col_fecha] = pd.to_datetime(df[col_fecha], dayfirst=True, errors="coerce")

    # Si el Excel tiene una sola columna "fecha", la usamos para todo
    if "fecha" in df.columns and "fecha_entrada" not in df.columns:
        df["fecha_entrada"] = pd.to_datetime(df["fecha"], dayfirst=True, errors="coerce")
        df["fecha_salida"] = df["fecha_entrada"]

    # Fechas esperadas: si no vienen explícitas, usar la de entrada
    if "fecha_entrada_esperada" not in df.columns:
        df["fecha_entrada_esperada"] = df["fecha_entrada"]
    if "fecha_salida_esperada" not in df.columns:
        df["fecha_salida_esperada"] = df.get("fecha_salida", df["fecha_entrada"])

    # ── Normalizar horas (12h / 24h / time object) ──────────────────
    for col in ["entrada", "salida", "entrada_esperada", "salida_esperada"]:
        if col in df.columns:
            df[f"_hora_{col}"] = df[col].apply(normalizar_hora)

    # ── Construir datetimes completos ───────────────────────────────
    def build(row, col_hora, col_fecha):
        hora  = row.get(f"_hora_{col_hora}")
        fecha = row.get(col_fecha)
        return construir_datetime(fecha, hora)

    df["_entrada_dt"]     = df.apply(lambda r: build(r, "entrada",           "fecha_entrada"),           axis=1)
    df["_salida_dt"]      = df.apply(lambda r: build(r, "salida",            "fecha_salida"),            axis=1)
    df["_entrada_esp_dt"] = df.apply(lambda r: build(r, "entrada_esperada",  "fecha_entrada_esperada"),  axis=1)
    df["_salida_esp_dt"]  = df.apply(lambda r: build(r, "salida_esperada",   "fecha_salida_esperada"),   axis=1)

    # ── Resolver turnos nocturnos ───────────────────────────────────
    # Real
    nocturno_real = df.apply(
        lambda r: resolver_turno_nocturno(r["_entrada_dt"], r["_salida_dt"]), axis=1
    )
    df["_entrada_dt"] = nocturno_real.apply(lambda x: x[0])
    df["_salida_dt"]  = nocturno_real.apply(lambda x: x[1])

    # Esperado
    nocturno_esp = df.apply(
        lambda r: resolver_turno_nocturno(r["_entrada_esp_dt"], r["_salida_esp_dt"]), axis=1
    )
    df["_entrada_esp_dt"] = nocturno_esp.apply(lambda x: x[0])
    df["_salida_esp_dt"]  = nocturno_esp.apply(lambda x: x[1])

    # ── Calcular estado ─────────────────────────────────────────────
    df["estado"] = df.apply(lambda r: analizar_fila(r, tolerancia), axis=1)

    # ── Limpiar columnas internas antes de devolver ─────────────────
    cols_internas = [c for c in df.columns if c.startswith("_")]
    df_resultado = df.drop(columns=cols_internas)

    # ── Ajuste 4: Limpiar fechas 1900 en columnas de hora originales ───────────
    # Excel almacena horas >23:59 como duración acumulada, pandas las
    # convierte a datetime(1900, 1, X). Reemplazamos con la hora real (hh:mm).
    for col in ["entrada", "salida", "entrada_esperada", "salida_esperada"]:
        if col in df_resultado.columns:
            def limpiar_1900(val):
                if isinstance(val, datetime) and val.year == 1900:
                    dias = (val.date() - val.date().replace(day=1)).days
                    hora_real = (dias * 24 + val.hour) % 24
                    return val.replace(hour=hora_real, day=1).time()
                return val
            df_resultado[col] = df_resultado[col].apply(limpiar_1900)

    return df_resultado


# ─────────────────────────────────────────────
#  EJEMPLO DE USO
# ─────────────────────────────────────────────

if __name__ == "__main__":
    resultado = procesar_excel("asistencia.xlsx")
    print(resultado[["empleado", "entrada", "salida", "estado"]])