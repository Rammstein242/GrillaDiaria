# ==============================================================================
# 1. IMPORTS Y CONFIGURACIÓN INICIAL
# ==============================================================================
from collections import defaultdict
import datetime
import io
import json
from pathlib import Path
import random
import re
import sys
import unicodedata
import warnings
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import tempfile

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

st.set_page_config(page_title="Grilla Diaria Operadores", layout="wide")
st.title("Grilla Diaria — Operadores, Horarios y Centros")
resumen_cabecera_placeholder = st.empty()


# ==============================================================================
# 2. RUTAS Y PERSISTENCIA DE ACUMULADO MENSUAL (TEC)
# ==============================================================================
def _obtener_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = _obtener_base_dir()
RUTA_CRONOGRAMA = str(BASE_DIR / "cronograma.xlsx")
RUTA_CENTROS = str(BASE_DIR / "CENTROS POR ID FUNCIONARIO.xlsx")
RUTA_PREFERENCIAS_DESCANSOS = str(BASE_DIR / "descansos_preferencia.xlsx")
RUTA_ACUMULADO_TEC = BASE_DIR / "acumulado_tec_mensual.json"

# ==============================================================================
# CONTROL DE USOS Y ACTIVACIÓN POR CÓDIGO (KEYGEN EXTERNO)
# ==============================================================================
import hashlib
import hmac
import os
import platform
import uuid

LIMITE_USOS_POR_CICLO = 10
CLAVE_MAESTRA_LICENCIA = b"GrillaDiaria_Operaciones_2026_SecretKey#984"
RUTA_ESTADO_LICENCIA = Path(
    os.environ.get("LOCALAPPDATA") or str(Path.home())
) / ".grilla_diaria_sys" / "licencia_estado.dat"


def _obtener_id_equipo() -> str:
    raw = f"{platform.node()}|{uuid.getnode()}|{platform.machine()}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:12].upper()


def _firmar_estado_licencia(data: dict) -> str:
    payload = (
        f"{data.get('machine_id','')}|{int(data.get('usos_ciclo', 0))}|"
        f"{int(data.get('ciclo', 1))}|{int(data.get('total_historico', 0))}"
    )
    return hmac.new(CLAVE_MAESTRA_LICENCIA, payload.encode("utf-8"), hashlib.sha256).hexdigest()


def _calcular_codigo_activacion(machine_id: str, ciclo: int) -> str:
    msg = f"ACTIVATE|{machine_id.strip().upper()}|CICLO:{int(ciclo)}"
    digest = hmac.new(CLAVE_MAESTRA_LICENCIA, msg.encode("utf-8"), hashlib.sha256).hexdigest().upper()
    # Formato legible: XXXX-XXXX-XXXX-XXXX
    return f"{digest[0:4]}-{digest[4:8]}-{digest[8:12]}-{digest[12:16]}"


def _cargar_estado_licencia() -> dict:
    machine_id = _obtener_id_equipo()
    default_state = {
        "machine_id": machine_id,
        "usos_ciclo": 0,
        "ciclo": 1,
        "total_historico": 0,
    }
    if not RUTA_ESTADO_LICENCIA.exists():
        return default_state
    try:
        raw = json.loads(RUTA_ESTADO_LICENCIA.read_text(encoding="utf-8"))
        sig_guardada = raw.get("sig", "")
        if not hmac.compare_digest(sig_guardada, _firmar_estado_licencia(raw)):
            # Si fue alterado manualmente, fuerza bloqueo inmediato
            return {
                "machine_id": machine_id,
                "usos_ciclo": LIMITE_USOS_POR_CICLO,
                "ciclo": int(raw.get("ciclo", 1)),
                "total_historico": int(raw.get("total_historico", LIMITE_USOS_POR_CICLO)),
            }
        if raw.get("machine_id") != machine_id:
            return default_state
        return {
            "machine_id": machine_id,
            "usos_ciclo": int(raw.get("usos_ciclo", 0)),
            "ciclo": int(raw.get("ciclo", 1)),
            "total_historico": int(raw.get("total_historico", 0)),
        }
    except Exception:
        return {
            "machine_id": machine_id,
            "usos_ciclo": LIMITE_USOS_POR_CICLO,
            "ciclo": 1,
            "total_historico": LIMITE_USOS_POR_CICLO,
        }


def _guardar_estado_licencia(state: dict) -> None:
    try:
        RUTA_ESTADO_LICENCIA.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "machine_id": state["machine_id"],
            "usos_ciclo": int(state["usos_ciclo"]),
            "ciclo": int(state["ciclo"]),
            "total_historico": int(state["total_historico"]),
        }
        payload["sig"] = _firmar_estado_licencia(payload)
        RUTA_ESTADO_LICENCIA.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    except Exception:
        pass


def verificar_control_de_usos():
    estado = _cargar_estado_licencia()

    # Contabilizar 1 uso real por apertura/sesión del ejecutable (no en cada rerun de widget)
    if not st.session_state.get("_uso_sesion_contabilizado", False):
        if estado["usos_ciclo"] < LIMITE_USOS_POR_CICLO:
            estado["usos_ciclo"] += 1
            estado["total_historico"] += 1
            _guardar_estado_licencia(estado)
        st.session_state["_uso_sesion_contabilizado"] = True

    if estado["usos_ciclo"] >= LIMITE_USOS_POR_CICLO:
        st.warning(
            f"Se alcanzó el límite de **{LIMITE_USOS_POR_CICLO} usos** para el ciclo actual "
            f"(Ciclo #{estado['ciclo']}). Ingresá un código de activación para habilitar {LIMITE_USOS_POR_CICLO} usos más."
        )
        col_l1, col_l2 = st.columns(2)
        with col_l1:
            st.text_input("ID de Equipo (pasar al generador)", value=estado["machine_id"], disabled=True)
        with col_l2:
            st.text_input("Ciclo a renovar", value=str(estado["ciclo"]), disabled=True)

        codigo_ingresado = st.text_input(
            "Código de activación (formato XXXX-XXXX-XXXX-XXXX)",
            placeholder="Ej: A1B2-C3D4-E5F6-7890",
            key="input_codigo_activacion_licencia",
        ).strip().upper()

        if st.button("🔓 Validar y habilitar 10 usos más", type="primary", key="btn_validar_licencia"):
            esperado = _calcular_codigo_activacion(estado["machine_id"], estado["ciclo"])
            if hmac.compare_digest(codigo_ingresado, esperado):
                estado["usos_ciclo"] = 0
                estado["ciclo"] += 1
                _guardar_estado_licencia(estado)
                st.session_state["_uso_sesion_contabilizado"] = False
                st.success(f"Código válido. Se habilitaron {LIMITE_USOS_POR_CICLO} usos nuevos (Ciclo #{estado['ciclo']}).")
                st.rerun()
            else:
                st.error("Código incorrecto para este ID de Equipo y Ciclo.")
        st.stop()

    return estado


_ESTADO_LICENCIA_ACTUAL = verificar_control_de_usos()


CLAVES_ESTADO_DIA = [
    "bajas_dia_fecha",
    "bloques_2h_fecha",
    "seeds_descanso_fecha",
    "horas_extras_fecha",
    "cambios_turno_fecha",
    "prioritario_tl_fecha",
    "contingencias_centros_fecha",
    "asignaciones_cap_fecha",
    "reglas_supervision_fecha",
    "tareas_tec_especificas_fecha",
    "descansos_tl_bo_fecha",
    "txt_supervisores_excel",
]


def _serializar_json_seguro(obj):
    if isinstance(obj, dict):
        return {str(k): _serializar_json_seguro(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [_serializar_json_seguro(x) for x in obj]
    if isinstance(obj, (datetime.datetime, datetime.date)):
        return obj.isoformat()
    if isinstance(obj, Path):
        return str(obj)
    return obj


def _escribir_json_atomico(ruta: Path, data: dict) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    raw = json.dumps(data, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(dir=str(ruta.parent), suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(raw)
        os.replace(tmp_name, str(ruta))
    except Exception:
        try:
            if os.path.exists(tmp_name):
                os.remove(tmp_name)
        except Exception:
            pass
        raise


def _cargar_historial_tec():
    if not RUTA_ACUMULADO_TEC.exists():
        return {}
    try:
        with open(RUTA_ACUMULADO_TEC, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _guardar_historial_tec(data):
    try:
        _escribir_json_atomico(RUTA_ACUMULADO_TEC, data)
    except Exception:
        pass


def _extraer_mapa_tec_dia(entrada_dia) -> dict:
    if not isinstance(entrada_dia, dict):
        return {}
    if isinstance(entrada_dia.get("horas_tec"), dict):
        return {
            str(k): int(v or 0)
            for k, v in entrada_dia["horas_tec"].items()
        }
    return {
        str(k): int(v or 0)
        for k, v in entrada_dia.items()
        if k not in {"bajas", "extras", "estado_dia", "actualizado_en", "cerrado_limpiamente"}
    }


def obtener_acumulado_mes_hasta_fecha(fecha_sel, historial_tec=None):
    hist = historial_tec if historial_tec is not None else _cargar_historial_tec()
    clave_mes = fecha_sel.strftime("%Y-%m")
    dias_mes = hist.get(clave_mes, {})
    acum_mes = defaultdict(int)

    for fecha_str, entrada_dia in dias_mes.items():
        try:
            f_item = datetime.date.fromisoformat(fecha_str)
        except ValueError:
            continue
        if f_item.year == fecha_sel.year and f_item.month == fecha_sel.month and f_item < fecha_sel:
            mapa_ops = _extraer_mapa_tec_dia(entrada_dia)
            for nom_op, cant_h in mapa_ops.items():
                acum_mes[nom_op] += int(cant_h or 0)

    return acum_mes


def _capturar_estado_fecha(fecha_str: str) -> dict:
    estado_fecha = {}
    for clave in CLAVES_ESTADO_DIA:
        if clave == "txt_supervisores_excel":
            if clave in st.session_state:
                estado_fecha[clave] = _serializar_json_seguro(st.session_state[clave])
        else:
            mapa = st.session_state.get(clave)
            if isinstance(mapa, dict) and fecha_str in mapa:
                estado_fecha[clave] = _serializar_json_seguro(mapa[fecha_str])
    return estado_fecha


def guardar_estado_dia_unificado(fecha_sel, activos=None, marcado_limpio: bool = False) -> None:
    fecha_str = fecha_sel.isoformat()
    clave_mes = fecha_sel.strftime("%Y-%m")

    try:
        hist = _cargar_historial_tec()
        mes_dict = hist.setdefault(clave_mes, {})
        actual = mes_dict.get(fecha_str)

        if isinstance(actual, dict):
            mapa_tec = _extraer_mapa_tec_dia(actual)
            registro_dia = dict(actual)
        else:
            mapa_tec = {}
            registro_dia = {}

        if activos is not None:
            mapa_tec = {}
            for op in activos or []:
                if op.get("es_autoprocesos") or op.get("es_capacitacion_manual"):
                    continue
                horas_tec_real = sum(
                    1 for inf in (op.get("por_hora") or {}).values()
                    if isinstance(inf, dict) and inf.get("tipo") == "tec"
                )
                mapa_tec[op["nombre"]] = int(horas_tec_real)

        estado_capturado = _capturar_estado_fecha(fecha_str)
        registro_dia["horas_tec"] = mapa_tec
        registro_dia["bajas"] = estado_capturado.get("bajas_dia_fecha", [])
        registro_dia["extras"] = estado_capturado.get("horas_extras_fecha", [])
        registro_dia["estado_dia"] = estado_capturado
        registro_dia["actualizado_en"] = datetime.datetime.now().isoformat(timespec="seconds")
        registro_dia["cerrado_limpiamente"] = bool(marcado_limpio)

        mes_dict[fecha_str] = registro_dia
        _escribir_json_atomico(RUTA_ACUMULADO_TEC, hist)
    except Exception:
        pass


def registrar_horas_tec_dia(fecha_sel, activos):
    guardar_estado_dia_unificado(fecha_sel, activos=activos, marcado_limpio=True)
    return obtener_acumulado_mes_hasta_fecha(fecha_sel)


def buscar_respaldo_en_json_unificado(fecha_sel):
    fecha_str = fecha_sel.isoformat()
    clave_mes = fecha_sel.strftime("%Y-%m")
    hist = _cargar_historial_tec()
    entrada = hist.get(clave_mes, {}).get(fecha_str)
    if not isinstance(entrada, dict):
        return None
    estado_dia = entrada.get("estado_dia")
    if not isinstance(estado_dia, dict):
        return None
    tiene_datos = any(
        bool(estado_dia.get(k))
        for k in [
            "bajas_dia_fecha",
            "horas_extras_fecha",
            "cambios_turno_fecha",
            "contingencias_centros_fecha",
            "asignaciones_cap_fecha",
            "reglas_supervision_fecha",
            "tareas_tec_especificas_fecha",
            "descansos_tl_bo_fecha",
        ]
    ) or bool(estado_dia.get("txt_supervisores_excel"))
    if not tiene_datos:
        return None
    return {
        "fecha": fecha_str,
        "actualizado_en": entrada.get("actualizado_en", ""),
        "cerrado_limpiamente": bool(entrada.get("cerrado_limpiamente", False)),
        "estado_dia": estado_dia,
    }


def restaurar_estado_fecha_desde_json(fecha_sel, respaldo: dict) -> None:
    fecha_str = fecha_sel.isoformat()
    estado_dia = (respaldo or {}).get("estado_dia") or {}
    for clave, valor in estado_dia.items():
        if clave not in CLAVES_ESTADO_DIA:
            continue
        if clave == "txt_supervisores_excel":
            st.session_state["_json_sup_restaurado"] = valor
        elif clave == "contingencias_centros_fecha" and isinstance(valor, dict):
            mapa = st.session_state.setdefault(clave, {})
            mapa[fecha_str] = {int(k): v for k, v in valor.items()}
        else:
            mapa = st.session_state.setdefault(clave, {})
            mapa[fecha_str] = valor


def _inyectar_aviso_cierre_accidental() -> None:
    st.iframe(
        """
        <script>
        (function() {
            const handler = function(e) {
                e.preventDefault();
                e.returnValue = '';
                return '';
            };
            window.parent.removeEventListener('beforeunload', window.parent.__grillaBeforeUnload);
            window.parent.__grillaBeforeUnload = handler;
            window.parent.addEventListener('beforeunload', handler);
        })();
        </script>
        """,
        height=1,
    )


# ==============================================================================
# 3. CONSTANTES Y REGLAS DE NEGOCIO
# ==============================================================================
CENTROS_FALLBACK = {
    "PRIORITARIO": ["PRIORITARIO"],
    "23-02 hs LV": [
        "P001C-23-02 hs LV", "P002C-23-02 hs LV", "P003C-23-02 hs LV",
        "P004C-23-02 hs LV", "P005C-23-02 hs LV", "123C-23-02 hs LV", "124C-23-02 hs LV",
    ],
    "02-06 hs LV": [
        "P006C-23-02 hs LV", "P007C-23-02 hs LV", "P008C-23-02 hs LV",
        "P009C-23-02 hs LV", "125C-23-02 hs LV", "126C-23-02 hs LV",
    ],
    "06-08 hs LV": [
        "P010C-06-08 hs LV", "P011C-06-08 hs LV", "P012C-06-08 hs LV",
        "P013C-06-08 hs LV", "P014C-06-08 hs LV", 'P014 "A" C-06-08 hs LV',
        'P014 "B" C-06-08 hs LV', "127C-06-08 hs LV", "128C-06-08 hs LV",
    ],
    "08-11 hs LV": [f"P{i:03d}C-08-11 hs LV" for i in range(30, 42)],
    "11-14 hs LV": [f"P{i} C-11-14 hs LV" for i in range(107, 121)],
    "14-17 hs LV": [f"P{i:03d}C-14-17 hs LV" for i in range(42, 60)] + [
        "P121C-14-17 hs LV", "P122C-14-17 hs LV",
    ],
    "17-23 hs LV": [f"P{i:03d}C-17-23 hs LV" for i in range(60, 70)] + [
        "P105C-17-23 hs LV", "P106C-17-23 hs LV",
    ],
    "23-02 hs SD": [f"P{i:03d}C-23-02 hs SD" for i in range(15, 20)],
    "02-06 hs SD": [f"P{i:03d}C-23-02 hs SD" for i in range(20, 25)],
    "06-08 hs SD": [f"P{i:03d}C-06-08 hs SD" for i in range(25, 30)],
    "08-14 hs SD": [f"P{i:03d}C-08-14 hs SD" for i in range(70, 80)],
    "14-17 hs SD": [f"P{i:03d}C-14-17 hs SD" for i in range(80, 95)],
    "17-23 hs SD": [f"P{i:03d}C-17-23 hs SD" for i in range(95, 105)],
}

TRAMOS_VISUALES = [
    ("8 a 11", [8, 9, 10]),
    ("11 a 14", [11, 12, 13]),
    ("14 a 17", [14, 15, 16]),
    ("17 a 20", [17, 18, 19]),
    ("20 a 23", [20, 21, 22]),
]
TRAMOS_FILTRO_VISUAL = [t[0] for t in TRAMOS_VISUALES]

COLORES_BLOQUES = {
    "8 a 11": {"hex": "FFF2CC", "hdr": "BF8F00", "suave": "FFF9E6"},
    "11 a 14": {"hex": "DDEBF7", "hdr": "2F5597", "suave": "EEF5FC"},
    "14 a 17": {"hex": "E2EFDA", "hdr": "548235", "suave": "F0F7EC"},
    "17 a 20": {"hex": "FCE4D6", "hdr": "C65911", "suave": "FDF0E8"},
    "20 a 23": {"hex": "EDEDFA", "hdr": "5B4B8A", "suave": "F5F5FC"},
}

MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}

CODIGOS_NO_DISPONIBLES = {"F", "V", "LIC", "REC", "INH", "B O", "BO", "ENF", "SUSP", None, ""}
HORAS_TRAMO_TL_1 = [8, 9, 10, 11, 12, 13, 14]
HORAS_TRAMO_TL_2 = [15, 16, 17, 18, 19, 20, 21, 22]
ROLES_TL = ["Referente", "Operativo", "Calidad"]
CENTRO_PRIORITARIO = "PRIORITARIO"

MAX_DESCANSO_HORAS_DIA = 1
BLOQUE_TEC_HORAS = 3
MAX_TEC_HORAS_DIA = 3
MIN_TEC_POR_HORA = 1
IDEAL_TEC_POR_HORA = 3
HORAS_NOCHE_MIN_TEC_1 = {20, 21, 22, 23, 0, 1, 2, 3, 4, 5}

OPERADORES_AUTOPROCESOS_BASE = {"FLORENCIA PEREZ"}
OPERADORES_H_COMO_OPERADOR = {"RIOS MILTON", "RÍOS MILTON", "MILTON RIOS", "MILTON RÍOS"}
OPERADORES_SIEMPRE_H_OPERADOR = {"GABRIEL MENDIETA", "MENDIETA GABRIEL"}
TLS_EXCLUSIVOS_DOBLE_FILA = {
    "EMANUEL SANTILLAN",
    "EMANUEL SANTILLÁN",
    "SANTILLAN EMANUEL",
    "SANTILLÁN EMANUEL",
}

TAREA_TEC_DEFAULT = "Técnicos / tareas"
TAREAS_TECNICAS_ESPECIFICAS = [
    "T + Falta 220",
    "T + Falta Supervisión E4",
    "T + Sin Com Celular GPS",
    "T + No Está en Zona",
    "T + Salió Zona Exclu",
    "T + Ha Salido/Regresó",
    "T + TX Alejado",
    "T 231* + Autop",
    "Administrativa",
]

# ==============================================================================
# 4. FUNCIONES AUXILIARES DE NORMALIZACIÓN, HORARIOS Y FORMATO
# ==============================================================================
ALIAS_PREFERENCIAS_DESCANSOS = {
    "JUAN CARLOS AGUERO": "JUAN AGUERO",
    "ANGEL REYES": "ANGEL GABRIEL REYES",
    "FRANCO GOMEZ SALINAS": "FRANCO GOMEZ",
}

MAPA_SEDES_REFERENCIA = {
    "T": "TESLA",
    "TESLA": "TESLA",
    "H": "HIT",
    "HIT": "HIT",
    "C": "CASERITOS",
    "CASERITOS": "CASERITOS",
}


def resolver_sede_dia(code_str, horario_base_str="", grupo_str=""):
    for candidato in (code_str, horario_base_str, grupo_str):
        if candidato is None:
            continue
        limpio = str(candidato).strip().upper()
        if limpio in MAPA_SEDES_REFERENCIA:
            return MAPA_SEDES_REFERENCIA[limpio]
        tokens = set(re.split(r"[^A-Z0-9]+", limpio))
        if "TESLA" in tokens or "T" in tokens:
            return "TESLA"
        if "HIT" in tokens or "H" in tokens:
            return "HIT"
        if "CASERITOS" in tokens or "C" in tokens:
            return "CASERITOS"
    return "-"


def _normalizar_nombre_mayus(nombre_str):
    if not nombre_str:
        return ""
    sin_parentesis = re.sub(r"\([^)]*\)", "", str(nombre_str))
    sin_tildes = "".join(
        c for c in unicodedata.normalize("NFKD", sin_parentesis)
        if not unicodedata.combining(c)
    )
    return " ".join(sin_tildes.upper().split())

def limpiar_nombre_tl(nombre_str):
    if not nombre_str:
        return ""
    sin_parentesis = re.sub(r"\([^)]*\)", "", str(nombre_str))
    return " ".join(sin_parentesis.split()).strip()


def _limpiar_nombre_operador(texto):
    s = str(texto or "").strip()
    s = re.sub(r"\s*-\s*CAPACITACI[ÓO]N\b.*$", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*\(CAP\)\s*$", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\b\d{1,2}(?::\d{2})?\s*a\s*\d{1,2}(?::\d{2})?\s*hs?\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s{2,}", " ", s).strip(" -")
    return s


def _es_codigo_h(code_str):
    return str(code_str or "").strip().upper() == "H"


def es_operador_autoprocesos(nombre_str):
    return _normalizar_nombre_mayus(nombre_str) in OPERADORES_AUTOPROCESOS_BASE


def es_operador_con_codigo_h(nombre_str, code_str):
    if not _es_codigo_h(code_str):
        return False
    nom = _normalizar_nombre_mayus(nombre_str)
    if nom in OPERADORES_H_COMO_OPERADOR:
        return True
    tokens = set(nom.replace("Í", "I").split())
    return {"RIOS", "MILTON"}.issubset(tokens)


def _es_gabriel_mendieta_h(nombre_str, code_str):
    nom = _normalizar_nombre_mayus(nombre_str)
    if nom in OPERADORES_SIEMPRE_H_OPERADOR:
        return True
    tokens = set(nom.replace("Í", "I").split())
    return {"GABRIEL", "MENDIETA"}.issubset(tokens) and (
        _es_codigo_h(code_str) or not code_str or code_str not in CODIGOS_NO_DISPONIBLES
    )


def _es_emanuel_santillan_tl(nombre_str):
    nom = _normalizar_nombre_mayus(nombre_str)
    if nom in TLS_EXCLUSIVOS_DOBLE_FILA:
        return True
    tokens = set(nom.replace("Í", "I").split())
    return {"EMANUEL", "SANTILLAN"}.issubset(tokens) or {"EMANUEL", "SANTILLÁN"}.issubset(tokens)


def es_bo_codigo(texto):
    if texto is None:
        return False
    s = str(texto).strip().upper()
    if not s:
        return False
    limpio = re.sub(r"[^A-Z0-9]+", " ", s).strip()
    return (
        limpio in {"BO", "B O", "BACK OFFICE", "BACKOFFICE"}
        or limpio.startswith("BO ")
        or limpio.startswith("B O ")
        or limpio.startswith("BACK OFFICE ")
    )


def es_detalle_tl(detalle_str):
    if not detalle_str:
        return False
    limpio = re.sub(r"[^A-ZÁÉÍÓÚÜÑ0-9]+", " ", str(detalle_str).strip().upper()).strip()
    return (
        limpio in {"TEAM LEADER", "TEAM LEADERS", "TL", "LIDER", "LIDER OPERATIVO", "REFERENTE"}
        or "TEAM LEADER" in limpio
    )


def es_detalle_jefe(detalle_str):
    if not detalle_str:
        return False
    limpio = re.sub(r"[^A-ZÁÉÍÓÚÜÑ0-9]+", " ", str(detalle_str).strip().upper()).strip()
    return limpio in {"JEFE OPERACIONES", "JEFE DE OPERACIONES", "JEFE", "JEFATURA"} or "JEFE" in limpio


def es_detalle_supervisor(detalle_str):
    if not detalle_str:
        return False
    limpio = re.sub(r"[^A-ZÁÉÍÓÚÜÑ0-9]+", " ", str(detalle_str).strip().upper()).strip()
    return limpio in {"SUPERVISOR", "SUPERVISORES", "SUP"} or "SUPERVISOR" in limpio


def es_detalle_capacitacion(detalle_str):
    if not detalle_str:
        return False
    limpio = re.sub(r"[^A-ZÁÉÍÓÚÜÑ0-9]+", " ", str(detalle_str).strip().upper()).strip()
    return limpio in {"CAPACITACION", "CAPACITACIÓN", "CAP"} or "CAPACITAC" in limpio


def _es_codigo_cap(code_str):
    if not code_str:
        return False
    limpio = re.sub(r"[^A-ZÁÉÍÓÚÜÑ0-9]+", " ", str(code_str).strip().upper()).strip()
    return limpio in {"CAP", "CAPACITACION", "CAPACITACIÓN"}


def parse_rango_horas(texto):
    if not texto:
        return None
    nums = [int(n) for n in re.findall(r"\b(\d{1,2})\b", str(texto))]
    if len(nums) >= 2:
        return nums[0] % 24, nums[1] % 24
    return None


def _extraer_horario_capacitacion(nombre_str, horario_base_str, code_str):
    rango_celda = parse_rango_horas(code_str)
    if rango_celda:
        return rango_celda, f"{rango_celda[0]:02d} a {rango_celda[1]:02d}"

    rango_base = parse_rango_horas(horario_base_str)
    if rango_base:
        return rango_base, f"{rango_base[0]:02d} a {rango_base[1]:02d}"

    return (11, 20), "11 a 20"


def _resolver_horario_y_rango_dia(code_str, horario_base_str, fallback_rango=None, fallback_texto="-"):
    if isinstance(code_str, (datetime.datetime, datetime.time)):
        c_limpio = f"{code_str.hour:02d}:{code_str.minute:02d}"
    else:
        c_limpio = str(code_str).strip() if code_str is not None else ""

    c_upper = c_limpio.upper()
    base_limpio = str(horario_base_str).strip() if horario_base_str is not None else ""
    es_h = _es_codigo_h(c_limpio)
    rango_dia = parse_rango_horas(c_limpio)
    rango_base = parse_rango_horas(base_limpio)

    if es_h:
        rango_usado = rango_base or rango_dia or fallback_rango
        horario_txt = base_limpio or (c_limpio if rango_dia else fallback_texto)
        return rango_usado, horario_txt

    if rango_dia:
        return rango_dia, f"{rango_dia[0]:02d} a {rango_dia[1]:02d}"

    codigos_estado_dia = {
        "F", "FRANCO", "FAV", "F/INH", "FINH",
        "V", "VAC", "VACACIONES",
        "LE", "LIC", "LICENCIA",
        "AUS", "MUD", "REC", "INH",
        "ENF", "ENFERMEDAD",
        "SUSP", "SUSPENSION", "SUSPENSIÓN",
        "HO", "N",
    }
    if es_bo_codigo(c_upper) or c_upper in codigos_estado_dia:
        return None, c_upper

    if not c_limpio:
        return None, ""

    codigos_sede_dia = {"T", "C"}
    if c_upper in codigos_sede_dia:
        rango_resuelto = rango_base or fallback_rango
        horario_resuelto = base_limpio or (
            f"{rango_resuelto[0]:02d} a {rango_resuelto[1]:02d}" if rango_resuelto else c_limpio
        )
        return rango_resuelto, horario_resuelto

    return rango_base or fallback_rango, c_limpio


def parse_rangos_extras(texto):
    if not texto:
        return []
    t_upper = str(texto).upper()
    if "HE" not in t_upper and "EXTRA" not in t_upper:
        return []
    rangos = []
    for match in re.finditer(r"(\d{1,2})\s*(?:A|-|AL|a)\s*(\d{1,2})", str(texto)):
        h_ini = int(match.group(1)) % 24
        h_fin = int(match.group(2)) % 24
        rangos.append((h_ini, h_fin))
    return rangos


def duracion_turno(ini_h, fin_h):
    if ini_h is None or fin_h is None:
        return 8
    return (fin_h - ini_h) % 24 or 24


def hora_mitad_turno(ini_h, fin_h):
    if ini_h is None or fin_h is None:
        return None
    dur = duracion_turno(ini_h, fin_h)
    return (ini_h + dur // 2) % 24


def horas_de_turno(ini_h, fin_h):
    if ini_h is None or fin_h is None:
        return []
    dur = duracion_turno(ini_h, fin_h)
    return [(ini_h + i) % 24 for i in range(dur)]


def formato_franja_hora(h):
    h_int = int(h)
    return f"{h_int:02d}:00 a {(h_int + 1) % 24:02d}:00"


def formato_col_hora(h):
    h_int = int(h)
    return f"{h_int:02d} a {(h_int + 1) % 24:02d} hs"


def formatear_rango_cobertura(horas_turno):
    if not horas_turno:
        return "-"
    horas_ord = []
    for h in horas_turno:
        h_mod = int(h) % 24
        if h_mod not in horas_ord:
            horas_ord.append(h_mod)

    tramos = []
    ini = horas_ord[0]
    prev = horas_ord[0]
    for h in horas_ord[1:]:
        if h == (prev + 1) % 24:
            prev = h
        else:
            tramos.append(f"{ini:02d}:00 a {(prev + 1) % 24:02d}:00 hs")
            ini = h
            prev = h
    tramos.append(f"{ini:02d}:00 a {(prev + 1) % 24:02d}:00 hs")
    return " / ".join(tramos)


def distancia_circular_horas(h1, h2):
    diff = abs(h1 - h2)
    return min(diff, 24 - diff)


def _filtrar_horas_antes_de_corte(horas_lista, h_corte, ini_h=None, fin_h=None):
    if h_corte is None:
        return list(horas_lista or [])
    corte = int(h_corte) % 24
    horas_int = [int(h) % 24 for h in (horas_lista or [])]

    # Turno nocturno que cruza medianoche (ej. 23 a 08)
    if ini_h is not None and fin_h is not None and (int(ini_h) % 24) > (int(fin_h) % 24):
        ini_m = int(ini_h) % 24
        if corte >= ini_m:
            return [h for h in horas_int if ini_m <= h < corte]
        else:
            return [h for h in horas_int if h >= ini_m or h < corte]

    return [h for h in horas_int if h < corte]


def _agrupar_horas_en_bloques(horas_lista):
    # Agrupa horas consecutivas en tuplas, ej. [9, 15, 16] -> [(9,), (15, 16)].
    if not horas_lista:
        return []
    ordenadas = sorted({int(h) % 24 for h in horas_lista})
    bloques = []
    actual = [ordenadas[0]]
    for h in ordenadas[1:]:
        if h == (actual[-1] + 1) % 24:
            actual.append(h)
        else:
            bloques.append(tuple(actual))
            actual = [h]
    bloques.append(tuple(actual))
    return bloques


def _formato_bloque_horas(bloque_tupla):
    ini = bloque_tupla[0]
    fin = (bloque_tupla[-1] + 1) % 24
    return f"{ini:02d} a {fin:02d} hs"


# ==============================================================================
# 5. CARGA DE CENTROS Y CRONOGRAMA DESDE EXCEL
# ==============================================================================
def clave_centros_en_hora(h, tipo_dia):
    if tipo_dia == "SD":
        if h in [23, 0, 1]:
            return "23-02 hs SD"
        if h in [2, 3, 4, 5]:
            return "02-06 hs SD"
        if h in [6, 7]:
            return "06-08 hs SD"
        if h in [8, 9, 10, 11, 12, 13]:
            return "08-14 hs SD"
        if h in [14, 15, 16]:
            return "14-17 hs SD"
        if h in [17, 18, 19, 20, 21, 22]:
            return "17-23 hs SD"
    else:
        if h in [23, 0, 1]:
            return "23-02 hs LV"
        if h in [2, 3, 4, 5]:
            return "02-06 hs LV"
        if h in [6, 7]:
            return "06-08 hs LV"
        if h in [8, 9, 10]:
            return "08-11 hs LV"
        if h in [11, 12, 13]:
            return "11-14 hs LV"
        if h in [14, 15, 16]:
            return "14-17 hs LV"
        if h in [17, 18, 19, 20, 21, 22]:
            return "17-23 hs LV"
    return ""


def clave_centros_noche(h, tipo_dia):
    sufijo = "SD" if tipo_dia == "SD" else "LV"
    if h in [2, 3, 4, 5]:
        return f"02-06 hs {sufijo}"
    return f"23-02 hs {sufijo}"


def obtener_todos_los_centros(centros_por_franja):
    todos = []
    if CENTRO_PRIORITARIO not in todos:
        todos.append(CENTRO_PRIORITARIO)
    for lista_c in centros_por_franja.values():
        for c in lista_c:
            if c not in todos:
                todos.append(c)
    return todos


def obtener_centros_contingencia_manual(h, contingencias_hora):
    if not contingencias_hora:
        return None
    if h in contingencias_hora and contingencias_hora[h]:
        return list(contingencias_hora[h])
    h_str = str(h)
    if h_str in contingencias_hora and contingencias_hora[h_str]:
        return list(contingencias_hora[h_str])
    return None


def _extraer_clave_franja_centro(c_str):
    if not c_str:
        return ""
    s = str(c_str).strip()
    if s.upper() == CENTRO_PRIORITARIO:
        return CENTRO_PRIORITARIO
    if s.endswith("LV") or s.endswith("SD"):
        part = s.split("C-")[-1] if "C-" in s else s.split("C ")[-1]
        return part.strip()
    return ""


@st.cache_data
def cargar_centros_y_dotaciones(ruta_centros):
    grupos_franja = {}
    grupos_dotacion = defaultdict(lambda: defaultdict(list))

    try:
        wb = openpyxl.load_workbook(ruta_centros, data_only=True)
        ws = wb["Hoja1"]
        dotacion_actual = None

        for r in range(2, ws.max_row + 1):
            val_dot = ws.cell(r, 2).value
            val_centro = ws.cell(r, 3).value

            if val_dot is not None and str(val_dot).strip() != "":
                dot_str = str(val_dot).strip()
                if dot_str.upper() != CENTRO_PRIORITARIO:
                    try:
                        dotacion_actual = int(float(dot_str))
                    except ValueError:
                        pass

            if not val_centro:
                continue

            c_str = _normalizar_nombre_centro_especial(val_centro)
            if not c_str or c_str.upper() in {CENTRO_PRIORITARIO, "AUTOPROCESOS"}:
                continue

            key = _extraer_clave_franja_centro(c_str)
            if not key:
                continue

            lista_f = grupos_franja.setdefault(key, [])
            if c_str not in lista_f:
                lista_f.append(c_str)

            if dotacion_actual is not None:
                lista_d = grupos_dotacion[key][dotacion_actual]
                if c_str not in lista_d:
                    lista_d.append(c_str)

        if grupos_franja:
            return grupos_franja, {k: dict(v) for k, v in grupos_dotacion.items()}
    except Exception:
        pass

    fallback_dot = {
        k: {len([c for c in lst if c != CENTRO_PRIORITARIO]): list(lst)}
        for k, lst in CENTROS_FALLBACK.items()
    }
    return CENTROS_FALLBACK, fallback_dot


def _unificar_etiqueta_turno_col_a(etiqueta_raw):
    s = " ".join(str(etiqueta_raw or "").replace("\n", " ").split()).strip()
    if not s:
        return ""
    s_unif = re.sub(
        r"\b(?:lunes\s+a\s+viernes|s[aá]bados?\s+y\s+domingos?|l\s*-?\s*v|s\s*-?\s*d|lv|sd)\b",
        "",
        s,
        flags=re.IGNORECASE,
    )
    s_unif = re.sub(r"\s{2,}", " ", s_unif).strip(" -/")
    return s_unif or s


@st.cache_data
def cargar_bloques_col_a_b(ruta_centros, _dot_fallback=None):
    # Lee Columna A (grupo/franja unificada LV+SD) y Columna B (personal requerido) con sus centros.
    bloques_por_col_a = defaultdict(lambda: defaultdict(list))
    try:
        wb = openpyxl.load_workbook(ruta_centros, data_only=True)
        ws = wb["Hoja1"]

        # Resolver celdas combinadas en Columna A y Columna B
        merged_a = {}
        merged_b = {}
        for rng in ws.merged_cells.ranges:
            val_tl = ws.cell(rng.min_row, rng.min_col).value
            if val_tl is not None and str(val_tl).strip() != "":
                for r_m in range(rng.min_row, rng.max_row + 1):
                    for c_m in range(rng.min_col, rng.max_col + 1):
                        if c_m == 1:
                            merged_a[r_m] = str(val_tl).strip()
                        elif c_m == 2:
                            merged_b[r_m] = val_tl

        col_a_actual = ""
        dot_actual = None

        for r in range(2, ws.max_row + 1):
            raw_a = ws.cell(r, 1).value
            if raw_a is None or str(raw_a).strip() == "":
                raw_a = merged_a.get(r)
            if raw_a is not None and str(raw_a).strip() != "":
                col_a_actual = _unificar_etiqueta_turno_col_a(raw_a)

            raw_b = ws.cell(r, 2).value
            if raw_b is None or str(raw_b).strip() == "":
                raw_b = merged_b.get(r)
            if raw_b is not None and str(raw_b).strip() != "":
                b_str = str(raw_b).strip()
                if b_str.upper() != CENTRO_PRIORITARIO:
                    try:
                        dot_actual = int(float(b_str))
                    except ValueError:
                        pass

            raw_c = ws.cell(r, 3).value
            if not raw_c or not col_a_actual or dot_actual is None:
                continue

            c_str = _normalizar_nombre_centro_especial(raw_c)
            if not c_str or c_str.upper() in {CENTRO_PRIORITARIO, "AUTOPROCESOS"}:
                continue

            # Reubicar 'Mañana / Tarde': 12 personas -> Mañana, 15 personas -> Tarde
            destino_a = col_a_actual
            if "MAÑANA" in col_a_actual.upper() and "TARDE" in col_a_actual.upper():
                if int(dot_actual) == 12:
                    destino_a = "Mañana"
                elif int(dot_actual) == 15:
                    destino_a = "Tarde"

            lista_c = bloques_por_col_a[destino_a][dot_actual]
            if c_str not in lista_c:
                lista_c.append(c_str)

        if bloques_por_col_a:
            orden_turnos = {"Mañana": 0, "Tarde": 1, "Noche": 2}
            ordenados = dict(
                sorted(
                    ((k, dict(v)) for k, v in bloques_por_col_a.items()),
                    key=lambda kv: (orden_turnos.get(kv[0], 99), kv[0]),
                )
            )
            return ordenados
    except Exception:
        pass

    # Fallback basado en franjas/dotaciones conocidas unificando LV y SD
    fallback_col_a = defaultdict(lambda: defaultdict(list))
    for k_franja, dot_map in (_dot_fallback or {}).items():
        etiqueta_a = _unificar_etiqueta_turno_col_a(k_franja)
        for dot_val, lst_c in dot_map.items():
            destino_a = etiqueta_a
            if "MAÑANA" in etiqueta_a.upper() and "TARDE" in etiqueta_a.upper():
                if int(dot_val) == 12:
                    destino_a = "Mañana"
                elif int(dot_val) == 15:
                    destino_a = "Tarde"
            filtrados = [c for c in lst_c if c != CENTRO_PRIORITARIO]
            for c_item in filtrados:
                if c_item not in fallback_col_a[destino_a][int(dot_val)]:
                    fallback_col_a[destino_a][int(dot_val)].append(c_item)
    orden_turnos = {"Mañana": 0, "Tarde": 1, "Noche": 2}
    return dict(
        sorted(
            ((k, dict(v)) for k, v in fallback_col_a.items()),
            key=lambda kv: (orden_turnos.get(kv[0], 99), kv[0]),
        )
    )


@st.cache_data
def cargar_centros(ruta_centros):
    grupos_franja, _ = cargar_centros_y_dotaciones(ruta_centros)
    return grupos_franja


@st.cache_data
def _normalizar_nombre_centro_especial(c_str):
    s = str(c_str or "").strip()
    if not s:
        return ""
    s_up = s.upper()
    if s_up in {"NUEVOS", "CENTRO NUEVOS"}:
        return "Nuevos"
    if s_up in {"AUTOPROCESOS", "CENTRO AUTOPROCESOS"}:
        return "Autoprocesos"
    return s


def cargar_lista_centros_por_id(ruta_centros):
    centros = []
    vistos = set()
    try:
        wb = openpyxl.load_workbook(ruta_centros, data_only=True)
        ws = wb["Hoja1"]
        for r in range(2, ws.max_row + 1):
            val = ws.cell(r, 3).value
            if val is not None:
                c_str = _normalizar_nombre_centro_especial(val)
                if c_str and c_str not in vistos:
                    vistos.add(c_str)
                    centros.append(c_str)
    except Exception:
        pass

    if not centros:
        for lista_c in CENTROS_FALLBACK.values():
            for c_raw in lista_c:
                c_str = _normalizar_nombre_centro_especial(c_raw)
                if c_str and c_str not in vistos:
                    vistos.add(c_str)
                    centros.append(c_str)

    if CENTRO_PRIORITARIO not in vistos:
        centros.insert(0, CENTRO_PRIORITARIO)
        vistos.add(CENTRO_PRIORITARIO)

    if "Nuevos" not in vistos:
        centros.append("Nuevos")
        vistos.add("Nuevos")

    if "Autoprocesos" not in vistos:
        centros.append("Autoprocesos")
        vistos.add("Autoprocesos")

    return centros


@st.cache_data
def cargar_cronograma(ruta):
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb["Grilla"]

    fechas = {}
    for c in range(7, ws.max_column + 1):
        val = ws.cell(4, c).value
        if isinstance(val, datetime.datetime):
            fechas[val.date()] = c
        elif isinstance(val, datetime.date):
            fechas[val] = c

    operadores = []
    team_leaders_base = []
    jefes_base = []
    supervisores_base = []
    capacitacion_base = []

    en_bloque_tl = False
    en_bloque_jefe = False
    en_bloque_sup = False
    en_bloque_cap = False

    palabras_excluidas = {
        "OPERADOR", "SUPERVISOR", "SUPERVISORES",
        "JEFE OPERACIONES", "JEFE DE OPERACIONES",
        "TEAM LEADER", "TEAM LEADERS",
        "CAPACITACION", "CAPACITACIÓN",
        "DETALLE", "NOMBRE", "HORARIO", "TOTAL",
        "CANTIDAD DE PERSONAL",
    }

    for r in range(5, ws.max_row + 1):
        detalle = ws.cell(r, 4).value
        nombre = ws.cell(r, 5).value
        horario_base = ws.cell(r, 6).value
        det_str = str(detalle).strip() if detalle is not None else ""
        nom_str = str(nombre).strip() if nombre is not None else ""
        det_upper = det_str.upper()

        if es_detalle_jefe(det_str):
            en_bloque_jefe = True
            en_bloque_sup = False
            en_bloque_tl = False
            en_bloque_cap = False
        elif es_detalle_supervisor(det_str):
            en_bloque_sup = True
            en_bloque_jefe = False
            en_bloque_tl = False
            en_bloque_cap = False
        elif es_detalle_tl(det_str):
            en_bloque_tl = True
            en_bloque_jefe = False
            en_bloque_sup = False
            en_bloque_cap = False
        elif es_detalle_capacitacion(det_str):
            en_bloque_cap = True
            en_bloque_jefe = False
            en_bloque_sup = False
            en_bloque_tl = False
        elif "OPERADOR" in det_upper or es_bo_codigo(det_str):
            en_bloque_jefe = False
            en_bloque_sup = False
            en_bloque_tl = False
            en_bloque_cap = False

        if not nom_str or nom_str.upper() in palabras_excluidas:
            continue

        registro_base = {
            "fila": r,
            "detalle": det_str,
            "nombre": limpiar_nombre_tl(nom_str) or nom_str,
            "nombre_raw": nom_str,
            "horario_base": str(horario_base).strip() if horario_base else "",
        }

        if es_detalle_capacitacion(det_str) or en_bloque_cap:
            capacitacion_base.append({
                "fila": r,
                "detalle": det_str or "Capacitación",
                "nombre": registro_base["nombre"],
                "horario_base": registro_base["horario_base"],
            })
        elif _es_emanuel_santillan_tl(nom_str):
            registro_base["detalle"] = det_str or "Team Leaders"
            team_leaders_base.append(registro_base)
        elif es_detalle_jefe(det_str) or en_bloque_jefe:
            registro_base["detalle"] = det_str or "Jefe Operaciones"
            jefes_base.append(registro_base)
        elif es_detalle_supervisor(det_str) or en_bloque_sup:
            registro_base["detalle"] = det_str or "Supervisores"
            supervisores_base.append(registro_base)
        elif es_detalle_tl(det_str) or en_bloque_tl:
            registro_base["detalle"] = det_str or "Team Leaders"
            team_leaders_base.append(registro_base)
        else:
            operadores.append({
                "fila": r,
                "detalle": det_str,
                "nombre": nom_str,
                "horario_base": str(horario_base).strip() if horario_base else "",
            })

    return ws, fechas, operadores, team_leaders_base, jefes_base, supervisores_base, capacitacion_base


def _parsear_hora_preferencia(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    if hasattr(valor, "hour"):
        return int(valor.hour) % 24
    texto = str(valor).strip()
    if not texto or texto == "-":
        return None
    if ":" in texto:
        try:
            return int(texto.split(":")[0]) % 24
        except ValueError:
            return None
    try:
        return int(float(texto)) % 24
    except ValueError:
        return None

@st.cache_data
def cargar_preferencias_descansos_excel(ruta_excel, nombre_hoja="Hoja1"):
    preferencias = {}
    try:
        wb = openpyxl.load_workbook(ruta_excel, data_only=True)
        ws = wb[nombre_hoja] if nombre_hoja in wb.sheetnames else wb.worksheets[0]

        headers = {}
        for col in range(1, ws.max_column + 1):
            val = str(ws.cell(1, col).value or "").strip().lower()
            if "descanso 1" in val or val == "descanso1":
                headers["d1"] = col
            elif "descanso 2" in val or val == "descanso2":
                headers["d2"] = col
            elif any(k in val for k in ("operador", "nombre", "oper")):
                headers.setdefault("nombre", col)

        if "nombre" not in headers or ("d1" not in headers and "d2" not in headers):
            return preferencias

        for r in range(2, ws.max_row + 1):
            nom_raw = ws.cell(r, headers["nombre"]).value
            clave = _normalizar_nombre_mayus(nom_raw)
            if not clave:
                continue
            clave = ALIAS_PREFERENCIAS_DESCANSOS.get(clave, clave)
            h1 = (
                _parsear_hora_preferencia(ws.cell(r, headers["d1"]).value)
                if "d1" in headers
                else None
            )
            h2 = (
                _parsear_hora_preferencia(ws.cell(r, headers["d2"]).value)
                if "d2" in headers
                else None
            )
            if h1 is not None or h2 is not None:
                preferencias[clave] = (h1, h2)
    except Exception:
        pass
    return preferencias

# ==============================================================================
# 6. CONSTRUCCIÓN DE PERSONAL DEL DÍA (CONDUCCIÓN, TL, CAPACITACIÓN)
# ==============================================================================
def construir_personal_conduccion_dia(
    registros_base, rol_etiqueta, ws, col_fecha, bajas_hoy, baja_hora_desde_op=None
):
    baja_hora_desde_op = baja_hora_desde_op or {}
    activos_rol = []
    for reg in registros_base:
        nombre = reg["nombre"]
        if not nombre or nombre in bajas_hoy:
            continue

        val_dia = ws.cell(reg["fila"], col_fecha).value if col_fecha else None
        code_str = str(val_dia).strip() if val_dia is not None else ""

        if code_str in CODIGOS_NO_DISPONIBLES or es_bo_codigo(code_str):
            continue
        if es_operador_con_codigo_h(nombre, code_str) or _es_gabriel_mendieta_h(nombre, code_str):
            continue

        rango_usado, horario_txt = _resolver_horario_y_rango_dia(
            code_str, reg["horario_base"], fallback_rango=(8, 20), fallback_texto="-"
        )
        ini_r, fin_r = rango_usado if rango_usado else (8, 20)
        horas_turno = horas_de_turno(ini_r, fin_r)

        if nombre in baja_hora_desde_op:
            horas_turno = _filtrar_horas_antes_de_corte(
                horas_turno, baja_hora_desde_op[nombre], ini_r, fin_r
            )
            if not horas_turno:
                continue

        activos_rol.append({
            "rol": rol_etiqueta,
            "nombre": nombre,
            "horario": horario_txt,
            "horas_turno": horas_turno,
        })
    return activos_rol


def construir_tl_activos_dia(
    team_leaders_base, ws, col_fecha, operadores_baja_hoy, baja_hora_desde_op=None
):
    baja_hora_desde_op = baja_hora_desde_op or {}
    agrupados = {}

    for tl in team_leaders_base:
        nombre = tl["nombre"]
        if not nombre or nombre in operadores_baja_hoy:
            continue

        val_dia = ws.cell(tl["fila"], col_fecha).value if col_fecha else None
        code_str = str(val_dia).strip() if val_dia is not None else ""

        if _es_gabriel_mendieta_h(nombre, code_str) or es_operador_con_codigo_h(nombre, code_str):
            continue

        if code_str in CODIGOS_NO_DISPONIBLES or es_bo_codigo(code_str):
            continue

        rango_usado, horario_txt = _resolver_horario_y_rango_dia(
            code_str, tl["horario_base"], fallback_rango=(8, 23), fallback_texto="08 a 23"
        )
        ini_r, fin_r = rango_usado if rango_usado else (8, 23)
        horas_tl = horas_de_turno(ini_r, fin_r)

        if nombre in baja_hora_desde_op:
            horas_tl = _filtrar_horas_antes_de_corte(
                horas_tl, baja_hora_desde_op[nombre], ini_r, fin_r
            )
            if not horas_tl:
                continue

        if nombre not in agrupados:
            agrupados[nombre] = {
                "nombre": nombre,
                "horarios": [horario_txt],
                "horas_set": set(horas_tl),
            }
        else:
            if horario_txt not in agrupados[nombre]["horarios"]:
                agrupados[nombre]["horarios"].append(horario_txt)
            agrupados[nombre]["horas_set"].update(horas_tl)

    tl_activos = []
    for item in agrupados.values():
        tl_activos.append({
            "nombre": item["nombre"],
            "horario": " / ".join(item["horarios"]),
            "horarios": item["horarios"],
            "horas_turno": sorted(item["horas_set"]),
            "horas_descanso": set(),
        })
    return tl_activos


def construir_capacitacion_dia(
    capacitacion_base, ws, col_fecha, operadores_baja_hoy, baja_hora_desde_op=None
):
    baja_hora_desde_op = baja_hora_desde_op or {}
    personal_capacitacion_hoy = []
    vistos = set()

    for cap in capacitacion_base:
        nombre_cap = cap["nombre"]
        if not nombre_cap or nombre_cap in operadores_baja_hoy or nombre_cap in vistos:
            continue

        val_cap = ws.cell(cap["fila"], col_fecha).value if col_fecha else None
        code_cap = str(val_cap).strip() if val_cap is not None else ""

        tiene_rango_cap = parse_rango_horas(code_cap) is not None
        if (code_cap in CODIGOS_NO_DISPONIBLES or not code_cap) and not _es_codigo_cap(code_cap) and not tiene_rango_cap:
            continue

        if _es_codigo_cap(code_cap) or tiene_rango_cap:
            (ini_c, fin_c), hor_c_txt = _extraer_horario_capacitacion(
                nombre_cap, cap["horario_base"], code_cap
            )
            horas_c = horas_de_turno(ini_c, fin_c)
            if nombre_cap in baja_hora_desde_op:
                horas_c = _filtrar_horas_antes_de_corte(
                    horas_c, baja_hora_desde_op[nombre_cap], ini_c, fin_c
                )
                if not horas_c:
                    continue

            personal_capacitacion_hoy.append({
                "nombre": nombre_cap,
                "horario": hor_c_txt,
                "codigo_dia": code_cap,
                "ini_h": ini_c,
                "fin_h": fin_c,
                "horas_turno": horas_c,
            })
            vistos.add(nombre_cap)

    return personal_capacitacion_hoy

# ==============================================================================
# 7. ASIGNACIÓN DE TEAM LEADERS Y PRIORITARIOS
# ==============================================================================
def _florencia_habilitada_prioritario_hoy(activos):
    for op in activos:
        if es_operador_autoprocesos(op["nombre"]) and op.get("es_autoprocesos"):
            return True
    return False


def _operador_autoprocesos_en_hora(h, activos):
    for op in activos:
        if (
            es_operador_autoprocesos(op["nombre"])
            and op.get("es_autoprocesos")
            and h in op.get("horas_turno", [])
            and op.get("descanso_hora") != h
        ):
            return op["nombre"]
    return ""


def _tl_ingreso_a_las_14(tl):
    horas = tl.get("horas_turno") or []
    if not horas:
        return False
    if 14 in horas:
        idx_14 = horas.index(14)
        if idx_14 == 0 or horas[idx_14 - 1] != 13:
            return True
    horarios_txt = " ".join(str(x) for x in (tl.get("horarios") or [tl.get("horario", "")]))
    return bool(re.search(r"\b(?:14|2)\s*(?:a|-|al)\b", horarios_txt.lower())) and 14 in horas


def _repartir_op_y_calidad(restantes, conteo_rol, empieza_op, rol_previo_hora=None):
    n = len(restantes)
    if n == 0:
        return [], []

    prev_map = rol_previo_hora or {}

    ordenados = sorted(
        restantes,
        key=lambda nombre_tl: (
            0 if prev_map.get(nombre_tl) == "Operativo" else (1 if prev_map.get(nombre_tl) is None else 2),
            conteo_rol[nombre_tl]["Operativo"] - conteo_rol[nombre_tl]["Calidad"],
            conteo_rol[nombre_tl]["total"],
            nombre_tl,
        ),
    )

    if n == 1:
        return [ordenados[0]], []

    if n == 2:
        if prev_map.get(ordenados[0]) == "Operativo" and prev_map.get(ordenados[1]) != "Operativo":
            return [ordenados[0]], [ordenados[1]]
        if prev_map.get(ordenados[1]) == "Operativo" and prev_map.get(ordenados[0]) != "Operativo":
            return [ordenados[1]], [ordenados[0]]
        if prev_map.get(ordenados[0]) == "Calidad" and prev_map.get(ordenados[1]) != "Calidad":
            return [ordenados[1]], [ordenados[0]]
        if prev_map.get(ordenados[1]) == "Calidad" and prev_map.get(ordenados[0]) != "Calidad":
            return [ordenados[0]], [ordenados[1]]
        if empieza_op:
            return [ordenados[0]], [ordenados[1]]
        return [ordenados[1]], [ordenados[0]]

    cant_op = (n + 1) // 2 if empieza_op else n // 2
    cant_op = max(1, min(n - 1, cant_op))
    return ordenados[:cant_op], ordenados[cant_op:]


def _candidatos_prioritario_en_hora(h, por_hora_rol, activos_operadores, ref_titular_hora=None):
    referentes_h = set(por_hora_rol.get(h, {}).get("Referente", []))
    if ref_titular_hora:
        referentes_h.add(ref_titular_hora)

    candidatos = [
        n for n in (por_hora_rol.get(h, {}).get("Operativo", []) + por_hora_rol.get(h, {}).get("Calidad", []))
        if n not in referentes_h
    ]

    activos_lista = activos_operadores or []
    auto_op_h = _operador_autoprocesos_en_hora(h, activos_lista)
    if auto_op_h and auto_op_h not in referentes_h and auto_op_h not in candidatos:
        op_obj = next((o for o in activos_lista if o.get("nombre") == auto_op_h), None)
        tiene_h = bool(op_obj and h in op_obj.get("horas_turno", set()))
        habilitada_prio = _florencia_habilitada_prioritario_hoy(activos_lista) if es_operador_autoprocesos(auto_op_h) else True

        if tiene_h and habilitada_prio:
            candidatos.append(auto_op_h)

    return candidatos


def _longitud_bloque_consecutivo_candidato(persona, h_inicio, candidatas_por_hora, max_bloque=3):
    cont = 0
    for offset in range(max_bloque):
        h_check = (h_inicio + offset) % 24
        if persona in candidatas_por_hora.get(h_check, []):
            cont += 1
        else:
            break
    return cont


def calcular_asignacion_tl(
    tl_activos,
    fecha_sel,
    referente_fijo_1=None,
    referente_fijo_2=None,
    seed_offset=0,
    prioritario_overrides=None,
    activos_operadores=None,
):
    por_hora_rol = {
        h: {rol: [] for rol in ROLES_TL}
        for h in range(24)
    }
    prioritario_por_hora = {h: "" for h in range(24)}

    if not tl_activos:
        return por_hora_rol, [], prioritario_por_hora

    rng = random.Random(int(fecha_sel.strftime("%Y%m%d")) + seed_offset * 97)
    orden_base = list(tl_activos)
    rng.shuffle(orden_base)
    tl_por_nombre = {tl["nombre"]: tl for tl in orden_base}

    conteo_rol = {
        tl["nombre"]: {"Referente": 0, "Operativo": 0, "Calidad": 0, "PRIORITARIO": 0, "total": 0}
        for tl in tl_activos
    }
    conteo_prio_circulo = defaultdict(int)

    disp_tramo1 = [
        tl["nombre"] for tl in orden_base
        if any(h in tl["horas_turno"] for h in HORAS_TRAMO_TL_1)
    ]
    ref_tramo1 = None
    if referente_fijo_1 and referente_fijo_1 in disp_tramo1:
        ref_tramo1 = referente_fijo_1
    elif disp_tramo1:
        ref_tramo1 = max(
            disp_tramo1,
            key=lambda n: (
                sum(1 for h in HORAS_TRAMO_TL_1 if h in tl_por_nombre[n]["horas_turno"]),
                rng.random(),
            ),
        )

    disp_tramo2 = [
        tl["nombre"] for tl in orden_base
        if any(h in tl["horas_turno"] for h in HORAS_TRAMO_TL_2)
    ]
    ref_tramo2 = None
    if referente_fijo_2 and referente_fijo_2 in disp_tramo2:
        ref_tramo2 = referente_fijo_2
    else:
        candidatos_14 = [
            n for n in disp_tramo2
            if _tl_ingreso_a_las_14(tl_por_nombre[n])
        ]
        if candidatos_14:
            ref_tramo2 = max(
                candidatos_14,
                key=lambda n: (
                    sum(1 for h in HORAS_TRAMO_TL_2 if h in tl_por_nombre[n]["horas_turno"]),
                    rng.random(),
                ),
            )
        elif disp_tramo2:
            no_ref1 = [n for n in disp_tramo2 if n != ref_tramo1]
            pool_t2 = no_ref1 if no_ref1 else disp_tramo2
            ref_tramo2 = max(
                pool_t2,
                key=lambda n: (
                    sum(1 for h in HORAS_TRAMO_TL_2 if h in tl_por_nombre[n]["horas_turno"]),
                    rng.random(),
                ),
            )

    rol_previo_tl = {}
    ref_titular_por_hora = {}

    for h in range(24):
        disp_h = [tl["nombre"] for tl in orden_base if h in tl["horas_turno"]]
        if not disp_h:
            rol_previo_tl = {}
            ref_titular_por_hora[h] = None
            continue

        if h in HORAS_TRAMO_TL_1:
            ref_fijo_hora = ref_tramo1
            horas_ref_tramo = HORAS_TRAMO_TL_1
        elif h in HORAS_TRAMO_TL_2:
            ref_fijo_hora = ref_tramo2
            horas_ref_tramo = HORAS_TRAMO_TL_2
        else:
            ref_fijo_hora = None
            horas_ref_tramo = []

        ref_titular_por_hora[h] = ref_fijo_hora

        if ref_fijo_hora and ref_fijo_hora in disp_h:
            ref_asignado = ref_fijo_hora
        elif horas_ref_tramo:
            ref_asignado = max(
                disp_h,
                key=lambda n: (
                    1 if n == ref_fijo_hora else 0,
                    sum(1 for hr in horas_ref_tramo if hr in tl_por_nombre[n]["horas_turno"]),
                    -conteo_rol[n]["Referente"],
                    n,
                ),
            )
        else:
            ref_asignado = None

        if ref_asignado:
            por_hora_rol[h]["Referente"].append(ref_asignado)
            conteo_rol[ref_asignado]["Referente"] += 1
            conteo_rol[ref_asignado]["total"] += 1

        restantes_h = [
            n for n in disp_h
            if n != ref_asignado and n != ref_fijo_hora
        ]

        if restantes_h:
            empieza_op_h = True if len(restantes_h) == 1 else ((fecha_sel.toordinal() + seed_offset) % 2 == 0)
            g_op, g_cal = _repartir_op_y_calidad(
                restantes_h, conteo_rol, empieza_op_h, rol_previo_hora=rol_previo_tl
            )
            for nombre_tl in g_op:
                por_hora_rol[h]["Operativo"].append(nombre_tl)
                conteo_rol[nombre_tl]["Operativo"] += 1
                conteo_rol[nombre_tl]["total"] += 1
            for nombre_tl in g_cal:
                por_hora_rol[h]["Calidad"].append(nombre_tl)
                conteo_rol[nombre_tl]["Calidad"] += 1
                conteo_rol[nombre_tl]["total"] += 1

        nuevo_rol_previo = {}
        for r_nom in ROLES_TL:
            for n_tl in por_hora_rol[h][r_nom]:
                nuevo_rol_previo[n_tl] = r_nom
        rol_previo_tl = nuevo_rol_previo

    candidatas_por_hora = {
        h: _candidatos_prioritario_en_hora(h, por_hora_rol, activos_operadores, ref_titular_por_hora.get(h))
        for h in range(24)
    }

    horas_restantes_bloque = 0
    titular_bloque_actual = None
    ultimo_titular_prio = None

    for h in range(24):
        candidatos_h = candidatas_por_hora.get(h, [])
        override_h = (prioritario_overrides or {}).get(h)

        if override_h == "__NINGUNO__":
            prioritario_por_hora[h] = ""
            horas_restantes_bloque = 0
            titular_bloque_actual = None
            continue

        if override_h and override_h in candidatos_h:
            prioritario_por_hora[h] = override_h
            conteo_prio_circulo[override_h] += 1
            if override_h in conteo_rol:
                conteo_rol[override_h]["PRIORITARIO"] += 1
            titular_bloque_actual = override_h
            ultimo_titular_prio = override_h
            horas_restantes_bloque = max(0, horas_restantes_bloque - 1)
            continue

        if not candidatos_h:
            horas_restantes_bloque = 0
            titular_bloque_actual = None
            continue

        if horas_restantes_bloque > 0 and titular_bloque_actual in candidatos_h:
            prioritario_por_hora[h] = titular_bloque_actual
            conteo_prio_circulo[titular_bloque_actual] += 1
            if titular_bloque_actual in conteo_rol:
                conteo_rol[titular_bloque_actual]["PRIORITARIO"] += 1
            ultimo_titular_prio = titular_bloque_actual
            horas_restantes_bloque -= 1
            continue

        candidatos_rotados = (
            [n for n in candidatos_h if n != ultimo_titular_prio]
            if len(candidatos_h) > 1 and ultimo_titular_prio
            else candidatos_h
        )

        con_bloque_3 = [
            n for n in candidatos_rotados
            if _longitud_bloque_consecutivo_candidato(n, h, candidatas_por_hora, 3) >= 3
        ]
        con_bloque_2 = [
            n for n in candidatos_rotados
            if _longitud_bloque_consecutivo_candidato(n, h, candidatas_por_hora, 2) >= 2
        ]

        if con_bloque_3:
            pool_elegible = con_bloque_3
            dur_elegida = 3
        elif con_bloque_2:
            pool_elegible = con_bloque_2
            dur_elegida = 2
        else:
            pool_elegible = candidatos_rotados
            dur_elegida = 1

        elegido_prio = min(
            pool_elegible,
            key=lambda n: (
                conteo_prio_circulo[n],
                0 if n == ultimo_titular_prio else 1,
                n,
            ),
        )

        prioritario_por_hora[h] = elegido_prio
        conteo_prio_circulo[elegido_prio] += 1
        if elegido_prio in conteo_rol:
            conteo_rol[elegido_prio]["PRIORITARIO"] += 1
        titular_bloque_actual = elegido_prio
        ultimo_titular_prio = elegido_prio
        horas_restantes_bloque = max(0, dur_elegida - 1)

    resumen_tl = []
    for tl in tl_activos:
        n = tl["nombre"]
        horas_ref_8_15 = [
            f"{h:02d}-{(h+1)%24:02d}h"
            for h in HORAS_TRAMO_TL_1
            if n in por_hora_rol[h]["Referente"]
        ]
        horas_ref_15_23 = [
            f"{h:02d}-{(h+1)%24:02d}h"
            for h in HORAS_TRAMO_TL_2
            if n in por_hora_rol[h]["Referente"]
        ]
        horas_prio = [
            f"{h:02d}-{(h+1)%24:02d}h"
            for h in range(24)
            if prioritario_por_hora.get(h) == n
        ]
        resumen_tl.append({
            "Team Leader": n,
            "Horario": tl["horario"],
            "Referente (8-15 hs)": ", ".join(horas_ref_8_15) if horas_ref_8_15 else "-",
            "Referente (15-23 hs)": ", ".join(horas_ref_15_23) if horas_ref_15_23 else "-",
            "PRIORITARIO (hs)": ", ".join(horas_prio) if horas_prio else "-",
            "Hs Referente": conteo_rol[n]["Referente"],
            "Hs Operativo": conteo_rol[n]["Operativo"],
            "Hs Calidad": conteo_rol[n]["Calidad"],
            "Hs PRIORITARIO": conteo_rol[n]["PRIORITARIO"],
            "Total Hs": conteo_rol[n]["total"],
        })

    return por_hora_rol, resumen_tl, prioritario_por_hora


def aplicar_descansos_manuales_tl_bo(
    descansos_manuales,
    tl_activos,
    operadores_bo,
    por_hora_rol_tl,
    prioritario_por_hora,
):
    descansos_por_hora_global = defaultdict(list)
    tl_por_nombre = {tl["nombre"]: tl for tl in tl_activos}
    bo_por_nombre = {bo["nombre"]: bo for bo in operadores_bo}

    for tl in tl_activos:
        tl["horas_descanso"] = set()
    for bo in operadores_bo:
        bo["horas_descanso"] = set()

    for h in range(24):
        por_hora_rol_tl[h].setdefault("Administrativa_Cobertura", [])

    for item in descansos_manuales or []:
        rol_tipo = item.get("tipo")
        quien_descansa = item.get("descansa")
        hora = int(item.get("hora")) % 24
        quien_cubre = item.get("cubre")

        if rol_tipo == "TL" and quien_descansa in tl_por_nombre:
            tl_por_nombre[quien_descansa]["horas_descanso"].add(hora)
            if quien_descansa not in descansos_por_hora_global[hora]:
                descansos_por_hora_global[hora].append(quien_descansa)

            rol_anterior = None
            for rol_n in ROLES_TL:
                if quien_descansa in por_hora_rol_tl.get(hora, {}).get(rol_n, []):
                    rol_anterior = rol_n
                    por_hora_rol_tl[hora][rol_n] = [
                        x for x in por_hora_rol_tl[hora][rol_n] if x != quien_descansa
                    ]

            if prioritario_por_hora.get(hora) == quien_descansa:
                prioritario_por_hora[hora] = ""

            if quien_cubre and quien_cubre != "Automático" and quien_cubre != quien_descansa:
                if quien_cubre in tl_por_nombre:
                    tl_por_nombre[quien_cubre]["horas_descanso"].discard(hora)
                    if quien_cubre in descansos_por_hora_global[hora]:
                        descansos_por_hora_global[hora].remove(quien_cubre)
                    for rol_n in ROLES_TL:
                        por_hora_rol_tl[hora][rol_n] = [
                            x for x in por_hora_rol_tl[hora][rol_n] if x != quien_cubre
                        ]
                    rol_destino = rol_anterior if rol_anterior in ROLES_TL else "Operativo"
                    if quien_cubre not in por_hora_rol_tl[hora][rol_destino]:
                        por_hora_rol_tl[hora][rol_destino].append(quien_cubre)

        elif rol_tipo == "BO" and quien_descansa in bo_por_nombre:
            bo_por_nombre[quien_descansa]["horas_descanso"].add(hora)
            if quien_descansa not in descansos_por_hora_global[hora]:
                descansos_por_hora_global[hora].append(quien_descansa)

            if quien_cubre and quien_cubre != "Automático" and quien_cubre != quien_descansa:
                if quien_cubre in bo_por_nombre:
                    bo_por_nombre[quien_cubre]["horas_descanso"].discard(hora)
                    if quien_cubre in descansos_por_hora_global[hora]:
                        descansos_por_hora_global[hora].remove(quien_cubre)
                    bo_cubre = bo_por_nombre[quien_cubre]
                    horas_bo = bo_cubre.setdefault("horas_bo", set())
                    horas_bo.add(hora)

    return descansos_por_hora_global


# ==============================================================================
# 8. LÓGICA DE CENTROS, DESCANSOS Y TÉCNICOS PARA OPERADORES
# ==============================================================================
def _rng_centros_hora(h, seed_base=None):
    base = int(seed_base) if seed_base is not None else 20261202
    return random.Random(base * 100 + int(h))


def obtener_centros_efectivos_hora(
    h,
    cantidad_disp,
    tipo_dia,
    centros_por_franja,
    contingencias_hora=None,
    centros_por_dotacion=None,
    min_tec_requerido=1,
    seed_centros=None,
):
    centros_man = obtener_centros_contingencia_manual(h, contingencias_hora)
    if centros_man is not None:
        return [c for c in centros_man if c != CENTRO_PRIORITARIO], True, "Selección Supervisor"

    clave_normal = clave_centros_en_hora(h, tipo_dia)
    min_tec_eff = max(MIN_TEC_POR_HORA, int(min_tec_requerido or 0)) if cantidad_disp >= 2 else 0
    cupo_max_centros = max(0, cantidad_disp - min_tec_eff) if cantidad_disp >= 2 else cantidad_disp
    dot_map_all = centros_por_dotacion or {}
    rng = _rng_centros_hora(h, seed_centros)

    def _filtrar_centros(lista):
        return [c for c in (lista or []) if c != CENTRO_PRIORITARIO]

    opciones_actuales = dict(dot_map_all.get(clave_normal, {}))
    centros_regla_actual = _filtrar_centros(centros_por_franja.get(clave_normal, []))

    # 1. Buscar dentro de la regla vigente (clave_normal) según dotación disponible
    if opciones_actuales and cupo_max_centros > 0:
        niveles_validos = [
            n for n, lst in sorted(opciones_actuales.items())
            if n <= cupo_max_centros and _filtrar_centros(lst)
        ]
        if niveles_validos:
            nivel_elegido = niveles_validos[-1]
            elegidos = _filtrar_centros(opciones_actuales[nivel_elegido])
            if len(elegidos) > cupo_max_centros:
                elegidos = rng.sample(elegidos, cupo_max_centros)
            return elegidos, False, f"{clave_normal} (dot. {nivel_elegido})"

    # 2. Si la regla vigente entra completa sin recortar, usarla normal
    if centros_regla_actual and cupo_max_centros >= len(centros_regla_actual):
        return centros_regla_actual, False, f"{clave_normal} (dot. {len(centros_regla_actual)})"

  # 3. Contingencia por faltante: usar grupo completo de menor dotación (ej. dot. 10),
    # dejando 2 en Técnicos cuando hay >= 12 disponibles
    cupo_contingencia = (cantidad_disp - 2) if cantidad_disp >= 12 else cupo_max_centros
    if cupo_contingencia > 0 and dot_map_all:
        candidatos_por_nivel = defaultdict(list)
        for k_franja, map_dot in dot_map_all.items():
            for nivel, lst in (map_dot or {}).items():
                filtrados = _filtrar_centros(lst)
                if filtrados and nivel <= cupo_contingencia:
                    candidatos_por_nivel[nivel].append((k_franja, filtrados))

        if candidatos_por_nivel:
            nivel_elegido = max(candidatos_por_nivel.keys())
            opciones_nivel = sorted(
                candidatos_por_nivel[nivel_elegido],
                key=lambda item: item[0],
            )
            # Preferir coherencia horaria si existe: tarde/noche -> 17-23, mañana -> 08-14
            if h >= 17:
                preferidos = [x for x in opciones_nivel if "17-23" in x[0] or "23-02" in x[0]]
            elif h < 14:
                preferidos = [x for x in opciones_nivel if "08-14" in x[0] or "08-11" in x[0]]
            else:
                preferidos = [x for x in opciones_nivel if "14-17" in x[0] or "11-14" in x[0]]

            pool_grupo = preferidos if preferidos else opciones_nivel
            rng_estable = random.Random(int(seed_centros or 20261202))
            k_franja_elegida, elegidos = rng_estable.choice(pool_grupo)
            if len(elegidos) > cupo_contingencia:
                elegidos = rng.sample(elegidos, cupo_contingencia)
            return elegidos, True, f"Contingencia {k_franja_elegida} (dot. {nivel_elegido})"

    clave_noche = clave_centros_noche(h, tipo_dia)
    centros_noche = _filtrar_centros(
        centros_por_franja.get(clave_noche)
        or centros_por_franja.get("23-02 hs SD" if tipo_dia == "SD" else "23-02 hs LV", [])
    )
    if cupo_contingencia > 0 and len(centros_noche) > cupo_contingencia:
        centros_noche = rng.sample(centros_noche, cupo_contingencia)
    return centros_noche, True, clave_noche

def _obtener_tarea_tec_asignada(nombre_op, h, tareas_tec_mapa=None):
    if isinstance(tareas_tec_mapa, dict):
        h_int = int(h) % 24
        if (nombre_op, h_int) in tareas_tec_mapa and tareas_tec_mapa[(nombre_op, h_int)]:
            return tareas_tec_mapa[(nombre_op, h_int)]
        if nombre_op in tareas_tec_mapa and tareas_tec_mapa[nombre_op]:
            return tareas_tec_mapa[nombre_op]
    return TAREA_TEC_DEFAULT


def aplicar_tareas_tecnicas_a_activos(activos, tareas_tec_mapa=None):
    for op in activos or []:
        nombre_op = op.get("nombre", "")
        por_hora = op.get("por_hora", {})
        if not isinstance(por_hora, dict):
            continue
        for h, info in por_hora.items():
            if isinstance(info, dict) and info.get("tipo") == "tec":
                h_int = int(h) % 24
                tarea_txt = _obtener_tarea_tec_asignada(nombre_op, h_int, tareas_tec_mapa)
                marca_he = " [HE]" if h_int in op.get("horas_extra", set()) else ""
                info["tarea_tec"] = tarea_txt
                info["texto"] = f"{tarea_txt}{marca_he} ({formato_franja_hora(h_int)})"


def _holgura_tec_hora(
    h, activos, tipo_dia, centros_por_franja, contingencias_hora=None, centros_por_dotacion=None, seed_centros=None
):
    trabajando = sum(
        1
        for o in activos
        if not o.get("es_autoprocesos") and not o.get("es_capacitacion_manual")
        and h in o["horas_turno"] and o["descanso_hora"] != h
    )
    min_tec_req = MIN_TEC_POR_HORA if trabajando >= 2 else 0
    c_list, _, _ = obtener_centros_efectivos_hora(
        h,
        trabajando,
        tipo_dia,
        centros_por_franja,
        contingencias_hora,
        centros_por_dotacion=centros_por_dotacion,
        min_tec_requerido=min_tec_req,
        seed_centros=seed_centros,
    )
    return trabajando - len(c_list)


OPERADORES_12HS_SD_DESCANSO_FIJO = {
    "GABRIEL MENDIETA",
    "MARTIN DIPPOLITO",
    "DAVID SEJAS",
    "MILTON RIOS",
}

def _total_horas_jornada_op(op):
    horas_base = op.get("horas_turno_base") or []
    horas_extra = op.get("horas_extra") or set()
    return len(horas_base) + len(horas_extra)


def _es_jornada_12hs_sd(op, tipo_dia):
    if tipo_dia != "SD":
        return False
    nom = _normalizar_nombre_mayus(op.get("nombre", ""))
    es_turno_base_12 = (
        nom in OPERADORES_12HS_SD_DESCANSO_FIJO
        and op.get("ini_h") == 8
        and op.get("fin_h") == 20
    )
    tiene_base_y_he_12 = (
        bool(op.get("horas_turno_base"))
        and bool(op.get("horas_extra"))
        and _total_horas_jornada_op(op) >= 12
    )
    return es_turno_base_12 or tiene_base_y_he_12

def _es_operador_12hs_sd_fijo(op, tipo_dia):
    if tipo_dia != "SD":
        return False
    nom = _normalizar_nombre_mayus(op.get("nombre", ""))
    return nom in OPERADORES_12HS_SD_DESCANSO_FIJO and op.get("ini_h") == 8 and op.get("fin_h") == 20


def _horas_permitidas_descanso_op(op, horas_lista, tipo_dia=None):
    if _es_operador_12hs_sd_fijo(op, tipo_dia):
        fijas = [h for h in (14, 15) if h in horas_lista]
        return fijas if fijas else [14, 15]
    return list(horas_lista)


def _ventanas_preferidas_descanso(op, horas_candidatas, tipo_dia=None):
    if _es_operador_12hs_sd_fijo(op, tipo_dia):
        fijas = _horas_permitidas_descanso_op(op, horas_candidatas, tipo_dia=tipo_dia)
        # Priorizar las 15 hs primero siempre que el personal lo permita; si no, 14 hs
        ventanas_12hs = []
        if 15 in fijas:
            ventanas_12hs.append([15])
        if 14 in fijas:
            ventanas_12hs.append([14])
        return ventanas_12hs if ventanas_12hs else [fijas]

    ini_h = op.get("ini_h")
    mitad = op.get("mitad_h")
    candidatas_efectivas = _horas_permitidas_descanso_op(op, horas_candidatas, tipo_dia=tipo_dia)

    preferidas_ingreso = []
    if ini_h == 8:
        preferidas_ingreso = [h for h in (14, 15, 16) if h in candidatas_efectivas]
    elif ini_h == 11:
        preferidas_ingreso = [h for h in (16, 17) if h in candidatas_efectivas]
    elif ini_h == 14:
        preferidas_ingreso = [h for h in (18, 19) if h in candidatas_efectivas]

    ventana_pm1 = [h for h in candidatas_efectivas if distancia_circular_horas(h, mitad) <= 1]
    ventana_pm2 = [h for h in candidatas_efectivas if distancia_circular_horas(h, mitad) <= 2]

    ventanas = []
    for v in (preferidas_ingreso, ventana_pm1, ventana_pm2, candidatas_efectivas, horas_candidatas):
        if v and v not in ventanas:
            ventanas.append(v)
    return ventanas


def calcular_descansos_base(
    activos,
    tipo_dia,
    centros_por_franja,
    seed_offset=0,
    contingencias_hora=None,
    centros_por_dotacion=None,
    seed_centros=None,
    preferencias_descanso=None,
):
    for op in activos:
        op["descanso_hora"] = None
        op["descanso_h"] = 0

    ops_regulares = [
        o for o in activos
        if not o.get("es_autoprocesos") and not o.get("es_capacitacion_manual")
    ]
    rng = random.Random(20261127 + seed_offset)
    conteo_desc_hora = defaultdict(int)

    def _candidatas_op(persona):
        h_turno = persona.get("horas_turno_orig") or persona.get("horas_turno_base") or persona["horas_turno"]
        if not h_turno:
            return []
        base_cands = h_turno[1:-1] if len(h_turno) >= 4 else list(h_turno)
        return _horas_permitidas_descanso_op(persona, base_cands, tipo_dia=tipo_dia)

    def _max_descansos_seguros_hora(hora_eval, excluir_op=None):
        ops_en_hora = [o for o in ops_regulares if hora_eval in o["horas_turno"]]
        if not ops_en_hora:
            return 0
        c_full, _, _ = obtener_centros_efectivos_hora(
            hora_eval,
            len(ops_en_hora),
            tipo_dia,
            centros_por_franja,
            contingencias_hora,
            centros_por_dotacion=centros_por_dotacion,
            min_tec_requerido=MIN_TEC_POR_HORA,
            seed_centros=seed_centros,
        )
        dot_min = len(c_full) + MIN_TEC_POR_HORA
        base_max = max(0, len(ops_en_hora) - dot_min)
        if excluir_op is not None and hora_eval in excluir_op["horas_turno"]:
            return max(0, base_max - 1)
        return base_max

    def _hora_tiene_cupo_real(persona, hora_cand, ignorar_desc_actual=False):
        trab = sum(
            1
            for o in ops_regulares
            if hora_cand in o["horas_turno"]
            and o["descanso_hora"] != hora_cand
            and not (ignorar_desc_actual and o is persona and persona.get("descanso_hora") == hora_cand)
            and o is not persona
        )
        min_tec = MIN_TEC_POR_HORA if trab >= 2 else 0
        c_list, _, _ = obtener_centros_efectivos_hora(
            hora_cand,
            trab,
            tipo_dia,
            centros_por_franja,
            contingencias_hora,
            centros_por_dotacion=centros_por_dotacion,
            min_tec_requerido=min_tec,
            seed_centros=seed_centros,
        )
        return trab >= len(c_list) + MIN_TEC_POR_HORA

    pref_mapa = preferencias_descanso or {}

    def _tiene_pref_en_turno(persona):
        if _es_operador_12hs_sd_fijo(persona, tipo_dia):
            return False
        d1, d2 = pref_mapa.get(_normalizar_nombre_mayus(persona["nombre"]), (None, None))
        h_turno = persona.get("horas_turno_orig") or persona.get("horas_turno_base") or persona["horas_turno"]
        return (d1 is not None and d1 in h_turno) or (d2 is not None and d2 in h_turno)

    ops_ordenados = sorted(
        ops_regulares,
        key=lambda x: (
            0 if _es_operador_12hs_sd_fijo(x, tipo_dia) else 1,
            0 if _tiene_pref_en_turno(x) else 1,
            -len(x.get("horas_turno_orig") or x.get("horas_turno_base") or x["horas_turno"]),
            x["mitad_h"] if x["mitad_h"] is not None else 99,
            x["nombre"],
        ),
    )

    def _puede_tomar_descanso_preferido(persona, hora_cand):
        if hora_cand is None:
            return False
        horas_turno = persona.get("horas_turno_orig") or persona.get("horas_turno_base") or persona["horas_turno"]
        if hora_cand not in horas_turno:
            return False
        cands_validos = _candidatas_op(persona)
        if cands_validos and hora_cand not in cands_validos:
            return False

        trab_sin_op = sum(
            1
            for o in ops_regulares
            if hora_cand in o["horas_turno"]
            and o["descanso_hora"] != hora_cand
            and o is not persona
        )
        min_tec_req = MIN_TEC_POR_HORA if trab_sin_op >= 2 else 0
        c_list, _, _ = obtener_centros_efectivos_hora(
            hora_cand,
            trab_sin_op,
            tipo_dia,
            centros_por_franja,
            contingencias_hora,
            centros_por_dotacion=centros_por_dotacion,
            min_tec_requerido=min_tec_req,
            seed_centros=seed_centros,
        )
        return trab_sin_op >= len(c_list) + min_tec_req

    # 1. Asignación inicial: las preferencias del Excel (Descanso 1 / Descanso 2) SIEMPRE
    # se respetan mientras haya cupo operativo de centros + técnicos.
    # Cuando el operador NO tiene preferencia (o ninguna entra en su turno), se reparte equilibrado.
    for op in ops_ordenados:
        horas_turno = op.get("horas_turno_orig") or op.get("horas_turno_base") or op["horas_turno"]
        if not horas_turno or op["mitad_h"] is None:
            continue

        horas_candidatas = _candidatas_op(op)
        mitad = op["mitad_h"]
        es_fijo_sd = _es_operador_12hs_sd_fijo(op, tipo_dia)
        ventanas_a_probar = _ventanas_preferidas_descanso(op, horas_candidatas, tipo_dia=tipo_dia)

        d1, d2 = pref_mapa.get(_normalizar_nombre_mayus(op["nombre"]), (None, None))
        elegida = None
        if not es_fijo_sd:
            for cand_pref in (d1, d2):
                if _puede_tomar_descanso_preferido(op, cand_pref):
                    elegida = cand_pref
                    break

        if elegida is None:
            for ventana in ventanas_a_probar:
                validas_tec = []
                validas_centros = []
                for h in ventana:
                    trab_sin_op = sum(
                        1
                        for o in ops_regulares
                        if h in o["horas_turno"] and o["descanso_hora"] != h and o is not op
                    )
                    min_tec_req = MIN_TEC_POR_HORA if trab_sin_op >= 2 else 0
                    c_list, _, _ = obtener_centros_efectivos_hora(
                        h,
                        trab_sin_op,
                        tipo_dia,
                        centros_por_franja,
                        contingencias_hora,
                        centros_por_dotacion=centros_por_dotacion,
                        min_tec_requerido=min_tec_req,
                        seed_centros=seed_centros,
                    )
                    n_centros = len(c_list)
                    if trab_sin_op >= n_centros + MIN_TEC_POR_HORA:
                        validas_tec.append(h)
                    elif trab_sin_op >= n_centros:
                        validas_centros.append(h)

                pool = validas_tec if validas_tec else validas_centros
                if pool:
                    if es_fijo_sd:
                        elegida = pool[0]
                    else:
                        min_cnt_pool = min(conteo_desc_hora[h] for h in pool)
                        sin_saturar = [h for h in pool if conteo_desc_hora[h] <= min_cnt_pool + 1]
                        pool_eff = sin_saturar if sin_saturar else pool
                        elegida = min(
                            pool_eff,
                            key=lambda h: (
                                conteo_desc_hora[h],
                                distancia_circular_horas(h, mitad),
                                rng.random(),
                            ),
                        )
                    break
        if elegida is None:
            pool_fallback = _horas_permitidas_descanso_op(op, horas_candidatas, tipo_dia=tipo_dia) or horas_candidatas
            elegida = min(
                pool_fallback,
                key=lambda h: (
                    conteo_desc_hora[h],
                    distancia_circular_horas(h, mitad),
                    rng.random(),
                ),
            )

        op["descanso_hora"] = elegida
        op["descanso_h"] = MAX_DESCANSO_HORAS_DIA
        conteo_desc_hora[elegida] += 1

    # 2. Balanceo respetando preferencias:
    # - A quienes tienen preferencia asignada (Descanso 1 o Descanso 2) NUNCA se los saca de su
    #   preferencia por un tema de balanceo visual (solo si superara el cupo físico de dotación,
    #   intentando primero su Descanso 2).
    # - A quienes NO tienen preferencia (o no tenían preferencia en su turno) sí se los reubica
    #   a horas menos cargadas para equilibrar la grilla.
    def _tiene_cobertura_minima_centros(persona, hora_cand):
        trab_sin_op = sum(
            1
            for o in ops_regulares
            if hora_cand in o["horas_turno"]
            and o["descanso_hora"] != hora_cand
            and o is not persona
        )
        c_list, _, _ = obtener_centros_efectivos_hora(
            hora_cand,
            trab_sin_op,
            tipo_dia,
            centros_por_franja,
            contingencias_hora,
            centros_por_dotacion=centros_por_dotacion,
            min_tec_requerido=MIN_TEC_POR_HORA if trab_sin_op >= 2 else 0,
            seed_centros=seed_centros,
        )
        return trab_sin_op >= len(c_list)

    for modo_estricto in (True, False):
        for _ in range(8):
            movio_algo = False
            for op in reversed(ops_ordenados):
                h_actual = op.get("descanso_hora")
                if h_actual is None:
                    continue
                if _es_operador_12hs_sd_fijo(op, tipo_dia):
                    continue

                d1_op, d2_op = pref_mapa.get(_normalizar_nombre_mayus(op["nombre"]), (None, None))
                tiene_pref_asignada = h_actual in (d1_op, d2_op)
                max_seguro_actual = _max_descansos_seguros_hora(h_actual)
                excede_cupo = conteo_desc_hora[h_actual] > max_seguro_actual

                # Si está en su hora de preferencia, NO moverlo salvo que realmente exceda el cupo de dotación
                if tiene_pref_asignada and not excede_cupo:
                    continue

                pico_excesivo = conteo_desc_hora[h_actual] >= 4
                if not modo_estricto and not (excede_cupo or pico_excesivo):
                    continue

                cands = _candidatas_op(op)
                # Si tenía preferencia y excedió cupo físico, primero probar únicamente su otra preferencia
                if tiene_pref_asignada and excede_cupo:
                    otra_pref = [h for h in (d1_op, d2_op) if h is not None and h != h_actual and h in cands]
                    cands_eval = otra_pref if otra_pref else cands
                else:
                    cands_eval = cands

                if modo_estricto:
                    alternativas = [
                        h for h in cands_eval
                        if h != h_actual
                        and conteo_desc_hora[h] < conteo_desc_hora[h_actual]
                        and (
                            excede_cupo
                            or (conteo_desc_hora[h_actual] - conteo_desc_hora[h]) >= 2
                        )
                        and conteo_desc_hora[h] < _max_descansos_seguros_hora(h)
                        and _hora_tiene_cupo_real(op, h)
                    ]
                else:
                    alternativas = [
                        h for h in cands_eval
                        if h != h_actual
                        and conteo_desc_hora[h] <= conteo_desc_hora[h_actual] - 2
                        and _tiene_cobertura_minima_centros(op, h)
                    ]

                if not alternativas:
                    continue

                mitad = op["mitad_h"] if op.get("mitad_h") is not None else h_actual
                nueva_h = min(
                    alternativas,
                    key=lambda h: (
                        0 if h in (d1_op, d2_op) else 1,
                        conteo_desc_hora[h],
                        abs(h - h_actual),
                        distancia_circular_horas(h, mitad),
                    ),
                )
                op["descanso_hora"] = nueva_h
                conteo_desc_hora[h_actual] = max(0, conteo_desc_hora[h_actual] - 1)
                conteo_desc_hora[nueva_h] += 1
                movio_algo = True

            if not movio_algo:
                break

    for op in activos:
        if op.get("es_autoprocesos"):
            horas_auto = op.get("horas_turno_base") or op["horas_turno"]
            if horas_auto and op["mitad_h"] is not None:
                elegida_auto = min(horas_auto, key=lambda h: distancia_circular_horas(h, op["mitad_h"]))
                op["descanso_hora"] = elegida_auto
                op["descanso_h"] = MAX_DESCANSO_HORAS_DIA


def asignar_franja_tecnicos_por_operador(
    activos,
    tipo_dia,
    centros_por_franja,
    contingencias_hora=None,
    centros_por_dotacion=None,
    seed_centros=None,
    duracion_bloque=BLOQUE_TEC_HORAS,
):
    carga_tramo = {label: 0 for label, _ in TRAMOS_VISUALES}

    for op in sorted(activos, key=lambda x: x["nombre"]):
        if op.get("es_autoprocesos") or op.get("es_capacitacion_manual"):
            op["franja_tecnicos"] = None
            continue

        candidatos = []
        for tramo_label, horas_t in TRAMOS_VISUALES:
            horas_disp_t = [
                h for h in horas_t if h in op["horas_turno"] and op["descanso_hora"] != h
            ]
            if not horas_disp_t:
                continue
            holguras = [
                _holgura_tec_hora(
                    h,
                    activos,
                    tipo_dia,
                    centros_por_franja,
                    contingencias_hora,
                    centros_por_dotacion=centros_por_dotacion,
                    seed_centros=seed_centros,
                )
                for h in horas_disp_t
            ]
            min_holgura = min(holguras)
            puede_2h = 1 if (len(horas_disp_t) >= duracion_bloque and min_holgura >= 1) else 0
            candidatos.append((
                -puede_2h,
                -min_holgura,
                carga_tramo[tramo_label],
                -len(horas_disp_t),
                tramo_label,
            ))

        if candidatos:
            candidatos.sort()
            elegido = candidatos[0][4]
            op["franja_tecnicos"] = elegido
            carga_tramo[elegido] += 1
        else:
            op["franja_tecnicos"] = None

SUBBLOQUES_2H_OPERACION = [
    [8, 9],
    [10, 11],
    [12, 13],
    [14, 15],
    [16, 17],
    [18, 19],
    [20, 21],
    [22],
]


def _es_bloque_consecutivo(horas_lista, duracion_req=BLOQUE_TEC_HORAS):
    if len(horas_lista) < duracion_req:
        return False
    for i in range(1, len(horas_lista)):
        if horas_lista[i] != (horas_lista[i - 1] + 1) % 24:
            return False
    return True


def _buscar_bloques_tecnico(op, objetivo_por_hora, horas_ocupadas_tec, duracion_bloque=BLOQUE_TEC_HORAS):
    if op.get("es_autoprocesos") or op.get("es_capacitacion_manual"):
        return []

    horas_turno = op.get("horas_turno") or []
    descanso_h = op.get("descanso_hora")
    horas_extra = op.get("horas_extra", set())

    horas_validas = [
        h for h in horas_turno
        if h != descanso_h and h not in horas_extra
    ]
    if len(horas_validas) < duracion_bloque:
        return []

    bloques = []
    for idx in range(len(horas_validas) - duracion_bloque + 1):
        bloque = horas_validas[idx : idx + duracion_bloque]
        if not _es_bloque_consecutivo(bloque, duracion_bloque):
            continue
        if any(objetivo_por_hora.get(hr, 0) <= 0 or len(horas_ocupadas_tec[hr]) >= objetivo_por_hora[hr] for hr in bloque):
            continue
        holgura_bloque = sum(objetivo_por_hora[hr] - len(horas_ocupadas_tec[hr]) for hr in bloque)
        bloques.append((-holgura_bloque, bloque[0], bloque))

    bloques.sort()
    return [item[2] for item in bloques]


def recalcular_grilla_completa(
    activos,
    tipo_dia,
    centros_por_franja,
    reglas_supervision,
    contingencias_hora=None,
    prioritario_por_hora=None,
    por_hora_rol_tl=None,
    tareas_tec_mapa=None,
    acumulado_mensual_tec=None,
    centros_por_dotacion=None,
    seed_centros=None,
    duracion_bloque=BLOQUE_TEC_HORAS,
):
    acum_mes = acumulado_mensual_tec or {}
    asignacion_manual_hora = {}
    max_tec_dia_eff = 2 if duracion_bloque == 2 else MAX_TEC_HORAS_DIA
    asignar_franja_tecnicos_por_operador(
        activos,
        tipo_dia,
        centros_por_franja,
        contingencias_hora,
        centros_por_dotacion=centros_por_dotacion,
        seed_centros=seed_centros,
        duracion_bloque=duracion_bloque,
    )

    tramos_por_hora = {}
    for tramo_label, horas_t in TRAMOS_VISUALES:
        for ht in horas_t:
            tramos_por_hora[ht] = tramo_label

    for op in activos:
        op["centro_h"] = 0
        op["tec_h"] = 0
        op["extra_h"] = 0
        op["por_hora"] = {}

    objetivo_tec_por_hora = {}
    disp_reg_hora_cache = {}
    florencia_en_autoprocesos = _florencia_habilitada_prioritario_hoy(activos)

    for h in range(24):
        disp_total = [op for op in activos if h in op["horas_turno"] and op["descanso_hora"] != h]
        disp = [
            op for op in disp_total
            if not op.get("es_autoprocesos")
            and not op.get("es_capacitacion_manual")
            and h not in op.get("horas_extra", set())
        ]
        disp_reg_hora_cache[h] = disp

        if not disp:
            objetivo_tec_por_hora[h] = 0
            continue

        min_tec_requerido = MIN_TEC_POR_HORA if len(disp) >= 2 else 0
        c_list, _, _ = obtener_centros_efectivos_hora(
            h,
            len(disp),
            tipo_dia,
            centros_por_franja,
            contingencias_hora,
            centros_por_dotacion=centros_por_dotacion,
            min_tec_requerido=min_tec_requerido,
            seed_centros=seed_centros,
        )

        elegibles_tec = [o for o in disp if h not in o.get("horas_extra", set())]
        if not elegibles_tec and min_tec_requerido > 0:
            elegibles_tec = disp

        es_hora_noche_o_ajustada = (h in HORAS_NOCHE_MIN_TEC_1) or (len(disp) < len(c_list))
        max_tec_permitido = MIN_TEC_POR_HORA if es_hora_noche_o_ajustada else IDEAL_TEC_POR_HORA

        if h == 13:
            max_tec_permitido = min(max_tec_permitido, IDEAL_TEC_POR_HORA)

        if 14 <= h <= 17 and len(disp) > len(c_list):
            excedente_centros = len(disp) - len(c_list)
            max_tec_permitido = min(max_tec_permitido, max(MIN_TEC_POR_HORA, excedente_centros))

        max_posible_tec_sin_descubrir = max(0, len(disp) - len(c_list))
        tope_tec_dotacion_alta = 2 if len(disp) >= 12 else max_tec_permitido
        max_tec_efectivo = min(max_tec_permitido, tope_tec_dotacion_alta)
        obj_h = min(
            len(elegibles_tec),
            max(
                min_tec_requerido,
                min(
                    max_tec_efectivo,
                    max_posible_tec_sin_descubrir if max_posible_tec_sin_descubrir >= min_tec_requerido else len(disp) - 1,
                ),
            ),
        )
        if len(disp) >= 2 and obj_h < 1 and len(elegibles_tec) >= 1:
            obj_h = 1

        objetivo_tec_por_hora[h] = obj_h

    horas_ocupadas_tec = {h: set() for h in range(24)}
    tec_asignado_op = defaultdict(int)
    tec_total_op = defaultdict(int)

    ops_regulares = sorted(
        [o for o in activos if not o.get("es_autoprocesos") and not o.get("es_capacitacion_manual")],
        key=lambda x: (acum_mes.get(x["nombre"], 0), x["nombre"]),
    )

    # Prioridad en Sábado y Domingo (SD): si el personal lo permite, asignar en el tramo
    # 16 a 20 hs (16, 17, 18 y 19) a los 4 operadores de 12 hs (OPERADORES_12HS_SD_DESCANSO_FIJO),
    # dándole prioridad absoluta a Milton Rios y luego al resto por acumulado mensual.
    if tipo_dia == "SD":
        ops_12hs_sd = [
            op for op in ops_regulares
            if _es_jornada_12hs_sd(op, tipo_dia)
        ]
        ops_12hs_sd.sort(
            key=lambda x: (
                0 if "MILTON" in _normalizar_nombre_mayus(x.get("nombre", "")).split() and "RIOS" in _normalizar_nombre_mayus(x.get("nombre", "")).split() else 1,
                acum_mes.get(x["nombre"], 0),
                x["nombre"],
            )
        )
        for op in ops_12hs_sd:
            for hr_16_20 in (16, 17, 18, 19):
                if op["nombre"] in horas_ocupadas_tec[hr_16_20]:
                    continue
                if hr_16_20 not in op.get("horas_turno", []) or op.get("descanso_hora") == hr_16_20:
                    continue
                if objetivo_tec_por_hora.get(hr_16_20, 0) <= len(horas_ocupadas_tec[hr_16_20]):
                    continue

                disp_h = disp_reg_hora_cache.get(hr_16_20, [])
                min_tec_h = MIN_TEC_POR_HORA if len(disp_h) >= 2 else 0
                c_list_h, es_cont_h, _ = obtener_centros_efectivos_hora(
                    hr_16_20,
                    len(disp_h),
                    tipo_dia,
                    centros_por_franja,
                    contingencias_hora,
                    centros_por_dotacion=centros_por_dotacion,
                    min_tec_requerido=min_tec_h,
                    seed_centros=seed_centros,
                )
                # Solo asignar a Técnicos si no hay contingencia y quedan suficientes operadores para los centros
                if es_cont_h:
                    continue
                if (len(disp_h) - len(horas_ocupadas_tec[hr_16_20]) - 1) < len(c_list_h):
                    continue

                horas_ocupadas_tec[hr_16_20].add(op["nombre"])
                tec_asignado_op[op["nombre"]] += 1

    for op in ops_regulares:
        if tec_asignado_op[op["nombre"]] + duracion_bloque > max_tec_dia_eff:
            continue
        bloques_2h = _buscar_bloques_tecnico(
            op, objetivo_tec_por_hora, horas_ocupadas_tec, duracion_bloque=duracion_bloque
        )
        if not bloques_2h:
            continue

        tramo_pref = op.get("franja_tecnicos")
        mejor_par = min(
            bloques_2h,
            key=lambda par: (
                0 if all(tramos_por_hora.get(hr) == tramo_pref for hr in par) else 1,
                sum(len(horas_ocupadas_tec[hr]) for hr in par),
                par[0],
            ),
        )
        for hr in mejor_par:
            horas_ocupadas_tec[hr].add(op["nombre"])
            tec_asignado_op[op["nombre"]] += 1

    for h in range(24):
        obj_h = objetivo_tec_por_hora.get(h, 0)
        if len(horas_ocupadas_tec[h]) >= obj_h:
            continue
        disp = disp_reg_hora_cache.get(h, [])
        tramo_actual = tramos_por_hora.get(h)
        candidatos_sueltos = sorted(
            [
                o for o in disp
                if o["nombre"] not in horas_ocupadas_tec[h]
                and h not in o.get("horas_extra", set())
                and tec_asignado_op[o["nombre"]] < max_tec_dia_eff
            ],
            key=lambda x: (
                acum_mes.get(x["nombre"], 0) + tec_asignado_op[x["nombre"]],
                0 if x.get("franja_tecnicos") == tramo_actual else 1,
                tec_asignado_op[x["nombre"]],
                x["nombre"],
            ),
        )
        for cand in candidatos_sueltos:
            if len(horas_ocupadas_tec[h]) >= obj_h:
                break
            horas_ocupadas_tec[h].add(cand["nombre"])
            tec_asignado_op[cand["nombre"]] += 1

    for h_tec, ops_tec in horas_ocupadas_tec.items():
        for nom_tec in ops_tec:
            tec_total_op[nom_tec] += 1

    alertas_contingencia = []

    for h in range(24):
        disp_total = [op for op in activos if h in op["horas_turno"] and op["descanso_hora"] != h]
        disp = disp_reg_hora_cache.get(h, [])
        if not disp_total:
            continue

        min_tec_requerido = MIN_TEC_POR_HORA if len(disp) >= 2 else 0
        c_list, es_contingencia, clave_usada = obtener_centros_efectivos_hora(
            h,
            len(disp),
            tipo_dia,
            centros_por_franja,
            contingencias_hora,
            centros_por_dotacion=centros_por_dotacion,
            min_tec_requerido=min_tec_requerido,
            seed_centros=seed_centros,
        )

        disp_extra_primero = sorted(
            disp,
            key=lambda x: (0 if h in x.get("horas_extra", set()) else 1, x["nombre"]),
        )

        en_tec_esta_hora = set(horas_ocupadas_tec.get(h, set()))
        candidatos_centro = [o for o in disp_extra_primero if o["nombre"] not in en_tec_esta_hora]

        # Identificar el bloque fijo (de 2h o 3h según opción activa) al que pertenece 'h'
        if duracion_bloque == 2:
            horas_bloque_op = next((hs_b for hs_b in SUBBLOQUES_2H_OPERACION if h in hs_b), [h])
        else:
            horas_bloque_op = next((hs_t for _, hs_t in TRAMOS_VISUALES if h in hs_t), [h])
        es_inicio_bloque_op = (h == horas_bloque_op[0])

        prev_h = (h - 1) % 24
        prev_map = {}
        for op in candidatos_centro:
            prev_c = op["por_hora"].get(prev_h, {}).get("centro")
            if prev_c in c_list:
                prev_map[op["nombre"]] = prev_c

        def _disponible_todo_bloque_op(persona):
            return all(
                hb in persona.get("horas_turno", [])
                and persona.get("descanso_hora") != hb
                and persona["nombre"] not in horas_ocupadas_tec.get(hb, set())
                for hb in horas_bloque_op
            )

        # Priorizar continuidad dentro del mismo bloque (2h o 3h), disponibilidad completa y rotación entre bloques
        candidatos_centro.sort(
            key=lambda x: (
                0 if h in x.get("horas_extra", set()) else 1,
                0 if (not es_inicio_bloque_op and x["nombre"] in prev_map) else 1,
                0 if (es_inicio_bloque_op and x["nombre"] not in prev_map) else 1,
                0 if _disponible_todo_bloque_op(x) else 1,
                0 if (es_inicio_bloque_op and x["por_hora"].get(prev_h, {}).get("tipo") == "tec") else 1,
                x["centro_h"] - x["tec_h"],
                x["centro_h"],
                x["nombre"],
            )
        )
        used_centers = set()
        assigned_this_hour = {}
        apoyo_this_hour = {}

        # Mantener puesto fijo durante el bloque activo; al iniciar nuevo bloque de 2h rotar si está activo
        for op in candidatos_centro:
            if duracion_bloque == 2 and es_inicio_bloque_op:
                continue
            pc = prev_map.get(op["nombre"])
            if pc and pc not in used_centers and len(assigned_this_hour) < len(c_list):
                assigned_this_hour[op["nombre"]] = pc
                used_centers.add(pc)

        remaining_centers = [c for c in c_list if c not in used_centers]
        idx_c = 0
        for op in candidatos_centro:
            if op["nombre"] not in assigned_this_hour and idx_c < len(remaining_centers):
                assigned_this_hour[op["nombre"]] = remaining_centers[idx_c]
                idx_c += 1

        cap_nombres_hora = {o["nombre"] for o in disp_total if o.get("es_capacitacion_manual")}
        if idx_c < len(remaining_centers) and len(disp) > 1:
            for op_name in list(en_tec_esta_hora):
                if op_name in cap_nombres_hora:
                    continue
                if idx_c >= len(remaining_centers) or len(en_tec_esta_hora) <= min_tec_requerido:
                    break
                assigned_this_hour[op_name] = remaining_centers[idx_c]
                en_tec_esta_hora.remove(op_name)
                idx_c += 1

        descansando_esta_hora = {op["nombre"] for op in activos if op.get("descanso_hora") == h}
        en_tec_esta_hora -= descansando_esta_hora
        for nom_desc in descansando_esta_hora:
            assigned_this_hour.pop(nom_desc, None)
            apoyo_this_hour.pop(nom_desc, None)

        centros_ya_tomados = set()
        for nombre_op, c_asig in list(assigned_this_hour.items()):
            if c_asig in centros_ya_tomados:
                libres = [c for c in c_list if c not in centros_ya_tomados]
                if libres:
                    assigned_this_hour[nombre_op] = libres[0]
                    centros_ya_tomados.add(libres[0])
                else:
                    assigned_this_hour.pop(nombre_op, None)
            else:
                centros_ya_tomados.add(c_asig)

        referentes_h = set((por_hora_rol_tl or {}).get(h, {}).get("Referente", []))

        autoprocesos_cap_this_hour = set()
        for op_cap in disp_total:
            if op_cap.get("es_capacitacion_manual"):
                c_cap = op_cap.get("centros_cap_hora", {}).get(h)
                if c_cap:
                    en_tec_esta_hora.discard(op_cap["nombre"])
                    assigned_this_hour.pop(op_cap["nombre"], None)
                    apoyo_this_hour.pop(op_cap["nombre"], None)

                    c_cap_norm = _normalizar_nombre_centro_especial(c_cap)
                    c_cap_upper = c_cap_norm.upper()
                    if c_cap_upper in {"TECNICOS", "TÉCNICOS", "TECNICOS / TAREAS", "TÉCNICOS / TAREAS"}:
                        en_tec_esta_hora.add(op_cap["nombre"])
                        asignacion_manual_hora[(h, op_cap["nombre"])] = TAREA_TEC_DEFAULT
                    elif c_cap_upper == "AUTOPROCESOS":
                        autoprocesos_cap_this_hour.add(op_cap["nombre"])
                        asignacion_manual_hora[(h, op_cap["nombre"])] = "Autoprocesos"
                    else:
                        centro_ocupado = any(
                            v == c_cap_norm and k != op_cap["nombre"]
                            for k, v in assigned_this_hour.items()
                        )
                        if centro_ocupado and c_cap_norm != CENTRO_PRIORITARIO:
                            apoyo_this_hour[op_cap["nombre"]] = c_cap_norm
                        else:
                            assigned_this_hour[op_cap["nombre"]] = c_cap_norm
                        asignacion_manual_hora[(h, op_cap["nombre"])] = c_cap_norm

        idx_alerta_hora = None
        if es_contingencia:
            idx_alerta_hora = len(alertas_contingencia)
            if clave_usada == "Selección Supervisor":
                alertas_contingencia.append(
                    f"{formato_col_hora(h)}: contingencia manual ({len(c_list)} centros elegidos: {', '.join(c_list)}; {len(disp)} disp.) -> {{CANT_TEC}} en Técnicos."
                )
            else:
                alertas_contingencia.append(
                    f"{formato_col_hora(h)}: faltante de dotación ({len(disp)} disp.) -> usando centros noche ({clave_usada}) y {{CANT_TEC}} en Técnicos."
                )

        for regla in reglas_supervision:
            if regla.get("hora") != h:
                continue
            tipo_regla = regla.get("tipo")
            op_a = regla.get("operador")
            if tipo_regla == "asignar_centro":
                centro_deseado = _normalizar_nombre_centro_especial(regla.get("centro"))
                op_a_obj = next((o for o in disp_total if o["nombre"] == op_a), None)
                if op_a_obj and centro_deseado:
                    if centro_deseado == CENTRO_PRIORITARIO:
                        if es_operador_autoprocesos(op_a) and not florencia_en_autoprocesos:
                            continue
                        if op_a in referentes_h and not es_operador_autoprocesos(op_a):
                            continue
                        for k_op, v_centro in list(assigned_this_hour.items()):
                            if v_centro == centro_deseado and k_op != op_a:
                                assigned_this_hour.pop(k_op, None)

                    en_tec_esta_hora.discard(op_a)
                    assigned_this_hour.pop(op_a, None)
                    apoyo_this_hour.pop(op_a, None)
                    autoprocesos_cap_this_hour.discard(op_a)

                    if centro_deseado.upper() == "AUTOPROCESOS":
                        autoprocesos_cap_this_hour.add(op_a)
                        asignacion_manual_hora[(h, op_a)] = "Autoprocesos"
                        continue

                    centro_ocupado = any(
                        v == centro_deseado and k != op_a
                        for k, v in assigned_this_hour.items()
                    )
                    if centro_ocupado and centro_deseado != CENTRO_PRIORITARIO:
                        apoyo_this_hour[op_a] = centro_deseado
                    else:
                        assigned_this_hour[op_a] = centro_deseado
                    asignacion_manual_hora[(h, op_a)] = centro_deseado
            elif tipo_regla == "intercambiar_centro":
                op_b = regla.get("companero")
                op_a_disp = any(o["nombre"] == op_a for o in disp_total)
                op_b_disp = any(o["nombre"] == op_b for o in disp_total)
                if op_a_disp and op_b_disp:
                    c_a = assigned_this_hour.get(op_a)
                    c_b = assigned_this_hour.get(op_b)
                    if c_a == CENTRO_PRIORITARIO and op_b in referentes_h:
                        continue
                    if c_b == CENTRO_PRIORITARIO and op_a in referentes_h:
                        continue
                    if c_a == CENTRO_PRIORITARIO and es_operador_autoprocesos(op_b) and not florencia_en_autoprocesos:
                        continue
                    if c_b == CENTRO_PRIORITARIO and es_operador_autoprocesos(op_a) and not florencia_en_autoprocesos:
                        continue
                    if c_a and c_b:
                        assigned_this_hour[op_a] = c_b
                        assigned_this_hour[op_b] = c_a
                        asignacion_manual_hora[(h, op_a)] = c_b
                        asignacion_manual_hora[(h, op_b)] = c_a
                    elif c_a and not c_b:
                        assigned_this_hour.pop(op_a, None)
                        assigned_this_hour[op_b] = c_a
                        asignacion_manual_hora[(h, op_b)] = c_a
                    elif c_b and not c_a:
                        assigned_this_hour.pop(op_b, None)
                        assigned_this_hour[op_a] = c_b
                        asignacion_manual_hora[(h, op_a)] = c_b
            elif tipo_regla == "asignar_tecnico":
                op_a_obj = next((o for o in disp_total if o["nombre"] == op_a), None)
                if op_a_obj:
                    assigned_this_hour.pop(op_a, None)
                    apoyo_this_hour.pop(op_a, None)
                    en_tec_esta_hora.add(op_a)
                    asignacion_manual_hora[(h, op_a)] = TAREA_TEC_DEFAULT

        for op in activos:
            es_extra = h in op.get("horas_extra", set())
            if h not in op["horas_turno"]:
                op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),"tipo": "fuera", "texto": "-"}
            elif op["descanso_hora"] == h:
                op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                    "tipo": "descanso",
                    "texto": f"Descanso ({formato_franja_hora(h)})",
                }
            elif op["nombre"] in apoyo_this_hour:
                c_name = apoyo_this_hour[op["nombre"]]
                etiqueta_apoyo = f"Apoyo {c_name}"
                op["centro_h"] += 1
                if es_extra:
                    op["extra_h"] += 1
                marca_man = " [Manual]" if (h, op["nombre"]) in asignacion_manual_hora else ""
                marca_he = " [HE]" if es_extra else ""
                op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                    "tipo": "apoyo_centro",
                    "centro": c_name,
                    "etiqueta": etiqueta_apoyo,
                    "es_cap": bool(op.get("es_capacitacion_manual")),
                    "texto": f"{etiqueta_apoyo}{marca_he}{marca_man} ({formato_franja_hora(h)})",
                }
            elif op["nombre"] in assigned_this_hour:
                c_name = assigned_this_hour[op["nombre"]]
                op["centro_h"] += 1
                if es_extra:
                    op["extra_h"] += 1
                marca_man = " [Manual]" if (h, op["nombre"]) in asignacion_manual_hora else ""
                marca_he = " [HE]" if es_extra else ""
                op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                    "tipo": "centro",
                    "centro": c_name,
                    "texto": f"{c_name}{marca_he}{marca_man} ({formato_franja_hora(h)})",
                }
            elif op["nombre"] in en_tec_esta_hora:
                tarea_txt = _obtener_tarea_tec_asignada(op["nombre"], h, tareas_tec_mapa)
                op["tec_h"] += 1
                if es_extra:
                    op["extra_h"] += 1
                marca_he = " [HE]" if es_extra else ""
                op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                    "tipo": "tec",
                    "tarea_tec": tarea_txt,
                    "texto": f"{tarea_txt}{marca_he} ({formato_franja_hora(h)})",
                }
            elif op.get("es_autoprocesos") or op["nombre"] in autoprocesos_cap_this_hour:
                if es_extra:
                    op["extra_h"] += 1
                marca_cap = " (CAP)" if op.get("es_capacitacion_manual") else ""
                marca_man = " [Manual]" if (h, op["nombre"]) in asignacion_manual_hora else ""
                marca_he = " [HE]" if es_extra else ""
                op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                    "tipo": "autoprocesos",
                    "es_cap": bool(op.get("es_capacitacion_manual")),
                    "texto": f"Autoprocesos{marca_cap}{marca_he}{marca_man} ({formato_franja_hora(h)})",
                }
            elif es_extra:
                op["extra_h"] += 1
                centros_ocupados_he = set(assigned_this_hour.values())
                centro_libre_he = (
                    next((c for c in c_list if c not in centros_ocupados_he), None)
                    if (es_contingencia or len(disp) < len(c_list))
                    else None
                )
                if centro_libre_he:
                    op["centro_h"] += 1
                    assigned_this_hour[op["nombre"]] = centro_libre_he
                    op["por_hora"][h] = {
                        "es_contingencia": bool(es_contingencia),
                        "tipo": "centro",
                        "centro": centro_libre_he,
                        "texto": f"{centro_libre_he} [HE] ({formato_franja_hora(h)})",
                    }
                else:
                    op["por_hora"][h] = {
                        "es_contingencia": bool(es_contingencia),
                        "tipo": "extras",
                        "centro": "Extras",
                        "texto": f"Extras [HE] ({formato_franja_hora(h)})",
                    }
            else:
                if es_extra:
                    op["extra_h"] += 1
                marca_he = " [HE]" if es_extra else ""
                centros_ocupados_h = set(assigned_this_hour.values())
                centro_libre = next((c for c in c_list if c not in centros_ocupados_h), None)

                if centro_libre:
                    op["centro_h"] += 1
                    assigned_this_hour[op["nombre"]] = centro_libre
                    op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                        "tipo": "centro",
                        "centro": centro_libre,
                        "texto": f"{centro_libre}{marca_he} ({formato_franja_hora(h)})",
                    }
                elif (
                    not op.get("es_autoprocesos")
                    and not op.get("es_capacitacion_manual")
                    and tec_total_op[op["nombre"]] >= max_tec_dia_eff
                ):
                    candidatos_rotar = [
                        otro for otro in activos
                        if otro["nombre"] != op["nombre"]
                        and not otro.get("es_autoprocesos")
                        and not otro.get("es_capacitacion_manual")
                        and h in otro["horas_turno"]
                        and otro["descanso_hora"] != h
                        and h not in otro.get("horas_extra", set())
                        and (h, otro["nombre"]) not in asignacion_manual_hora
                        and otro["por_hora"].get(h, {}).get("tipo") == "centro"
                        and tec_total_op[otro["nombre"]] < tec_total_op[op["nombre"]]
                    ]
                    if candidatos_rotar:
                        reemplazo = min(
                            candidatos_rotar,
                            key=lambda x: (
                                0 if tec_total_op[x["nombre"]] == 0 else 1,
                                acum_mes.get(x["nombre"], 0) + tec_total_op[x["nombre"]],
                                tec_total_op[x["nombre"]],
                                x["centro_h"],
                                x["nombre"],
                            ),
                        )
                        info_reemplazo = reemplazo["por_hora"][h]
                        centro_cedido = info_reemplazo["centro"]
                        reemplazo["centro_h"] = max(0, reemplazo["centro_h"] - 1)
                        reemplazo["tec_h"] += 1
                        tec_total_op[reemplazo["nombre"]] += 1
                        tarea_reemplazo = _obtener_tarea_tec_asignada(reemplazo["nombre"], h, tareas_tec_mapa)
                        reemplazo["por_hora"][h] = {
                            "tipo": "tec",
                            "tarea_tec": tarea_reemplazo,
                            "texto": f"{tarea_reemplazo} ({formato_franja_hora(h)})",
                        }

                        op["centro_h"] += 1
                        assigned_this_hour[op["nombre"]] = centro_cedido
                        op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                            "tipo": "centro",
                            "centro": centro_cedido,
                            "texto": f"{centro_cedido}{marca_he} ({formato_franja_hora(h)})",
                        }
                    else:
                        tarea_op = _obtener_tarea_tec_asignada(op["nombre"], h, tareas_tec_mapa)
                        op["tec_h"] += 1
                        tec_total_op[op["nombre"]] += 1
                        op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                            "tipo": "tec",
                            "tarea_tec": tarea_op,
                            "texto": f"{tarea_op}{marca_he} ({formato_franja_hora(h)})",
                        }
                else:
                    tarea_op = _obtener_tarea_tec_asignada(op["nombre"], h, tareas_tec_mapa)
                    op["tec_h"] += 1
                    tec_total_op[op["nombre"]] += 1
                    op["por_hora"][h] = {
                    "es_contingencia": bool(es_contingencia),
                        "tipo": "tec",
                        "tarea_tec": tarea_op,
                        "texto": f"{tarea_op}{marca_he} ({formato_franja_hora(h)})",
                    }

        if es_contingencia and idx_alerta_hora is not None and idx_alerta_hora < len(alertas_contingencia):
            cant_tec_real = sum(
                1
                for op in activos
                if isinstance((op.get("por_hora") or {}).get(h), dict)
                and op["por_hora"][h].get("tipo") == "tec"
            )
            alertas_contingencia[idx_alerta_hora] = alertas_contingencia[idx_alerta_hora].replace(
                "{CANT_TEC}", str(cant_tec_real)
            )

    # Compactación de bloques sueltos de Técnicos en bloques consecutivos de 2h
    def _total_tec_real(persona):
        return sum(1 for inf in persona.get("por_hora", {}).values() if inf.get("tipo") == "tec")

    for op in activos:
        if op.get("es_autoprocesos") or op.get("es_capacitacion_manual"):
            continue

        nombre_op = op["nombre"]
        for _ in range(8):
            horas_tec_op = sorted([
                h for h, info in op.get("por_hora", {}).items()
                if info.get("tipo") == "tec"
            ])
            if len(horas_tec_op) < 2:
                break

            horas_tec_set = set(horas_tec_op)
            sueltas = [
                h for h in horas_tec_op
                if ((h - 1) % 24) not in horas_tec_set and ((h + 1) % 24) not in horas_tec_set
            ]
            if not sueltas:
                break

            movido = False
            for h_orig in sueltas:
                if op.get("por_hora", {}).get(h_orig, {}).get("tipo") != "tec":
                    continue

                candidatas_dest = []
                for h_base in horas_tec_op:
                    for h_dest in ((h_base - 1) % 24, (h_base + 1) % 24):
                        if h_dest == h_orig or h_dest not in op["horas_turno"]:
                            continue
                        if op["descanso_hora"] == h_dest or (h_dest, nombre_op) in asignacion_manual_hora:
                            continue
                        info_dest = op.get("por_hora", {}).get(h_dest, {})
                        if info_dest.get("tipo") != "centro" or not info_dest.get("centro"):
                            continue

                        largo_bloque = 1
                        visitados = {h_dest, h_orig}
                        k = (h_dest - 1) % 24
                        while k in horas_tec_set and k not in visitados:
                            visitados.add(k)
                            largo_bloque += 1
                            k = (k - 1) % 24
                        k = (h_dest + 1) % 24
                        while k in horas_tec_set and k not in visitados:
                            visitados.add(k)
                            largo_bloque += 1
                            k = (k + 1) % 24

                        if duracion_bloque == 2:
                            prio = 0 if largo_bloque == 2 else 9
                        else:
                            prio = 0 if largo_bloque == 3 else (1 if largo_bloque == 2 else 9)
                        # Priorizar destino adyacente con menor carga horaria para evitar cortes innecesarios
                        candidatas_dest.append((
                            prio,
                            distancia_circular_horas(h_dest, h_orig),
                            acum_mes.get(nombre_op, 0) + _total_tec_real(op),
                            h_dest,
                            info_dest["centro"],
                        ))

                candidatas_dest.sort()

                for _, _, _, h_dest, centro_dest in candidatas_dest:
                    comps_dest = [
                        otro for otro in activos
                        if otro["nombre"] != nombre_op
                        and not otro.get("es_autoprocesos")
                        and not otro.get("es_capacitacion_manual")
                        and h_dest in otro["horas_turno"]
                        and otro["descanso_hora"] != h_dest
                        and (h_dest, otro["nombre"]) not in asignacion_manual_hora
                        and otro.get("por_hora", {}).get(h_dest, {}).get("tipo") == "tec"
                    ]
                    if not comps_dest:
                        continue

                    comp = min(
                        comps_dest,
                        key=lambda x: (
                            0 if (((h_dest - 1) % 24) not in x.get("por_hora", {}) or x["por_hora"][(h_dest - 1) % 24].get("tipo") != "tec")
                            and (((h_dest + 1) % 24) not in x.get("por_hora", {}) or x["por_hora"][(h_dest + 1) % 24].get("tipo") != "tec") else 1,
                            -_total_tec_real(x),
                            x["nombre"],
                        ),
                    )

                    ocupados_orig = {
                        otro.get("por_hora", {}).get(h_orig, {}).get("centro")
                        for otro in activos
                        if otro["nombre"] != nombre_op
                        and otro.get("por_hora", {}).get(h_orig, {}).get("tipo") == "centro"
                    }
                    disp_orig_reg = [
                        x for x in activos
                        if not x.get("es_autoprocesos") and not x.get("es_capacitacion_manual")
                        and h_orig in x["horas_turno"] and x["descanso_hora"] != h_orig
                    ]
                    min_tec_orig = MIN_TEC_POR_HORA if len(disp_orig_reg) >= 2 else 0
                    c_list_orig, _, _ = obtener_centros_efectivos_hora(
                        h_orig,
                        len(disp_orig_reg),
                        tipo_dia,
                        centros_por_franja,
                        contingencias_hora,
                        centros_por_dotacion=centros_por_dotacion,
                        min_tec_requerido=min_tec_orig,
                        seed_centros=seed_centros,
                    )
                    centro_libre_orig = next((c for c in c_list_orig if c not in ocupados_orig), None)

                    comp_orig = None
                    centro_orig_cedido = None
                    if not centro_libre_orig:
                        candidatos_orig = [
                            otro for otro in activos
                            if otro["nombre"] != nombre_op
                            and otro["nombre"] != comp["nombre"]
                            and not otro.get("es_autoprocesos")
                            and not otro.get("es_capacitacion_manual")
                            and h_orig in otro["horas_turno"]
                            and otro["descanso_hora"] != h_orig
                            and (h_orig, otro["nombre"]) not in asignacion_manual_hora
                            and otro.get("por_hora", {}).get(h_orig, {}).get("tipo") == "centro"
                            and otro.get("por_hora", {}).get(h_orig, {}).get("centro")
                        ]
                        if candidatos_orig:
                            comp_orig = min(
                                candidatos_orig,
                                key=lambda x: (
                                    0 if _total_tec_real(x) == 0 else 1,
                                    _total_tec_real(x),
                                    0 if (((h_orig - 1) % 24) in x.get("por_hora", {}) and x["por_hora"][(h_orig - 1) % 24].get("tipo") == "tec")
                                    or (((h_orig + 1) % 24) in x.get("por_hora", {}) and x["por_hora"][(h_orig + 1) % 24].get("tipo") == "tec") else 1,
                                    x["nombre"],
                                ),
                            )
                            centro_orig_cedido = comp_orig["por_hora"][h_orig]["centro"]

                    if centro_libre_orig or comp_orig:
                        op["tec_h"] = max(0, op["tec_h"] - 1)
                        op["centro_h"] += 1
                        marca_orig = " [HE]" if h_orig in op.get("horas_extra", set()) else ""

                        if centro_libre_orig:
                            op["por_hora"][h_orig] = {
                                "tipo": "centro",
                                "centro": centro_libre_orig,
                                "texto": f"{centro_libre_orig}{marca_orig} ({formato_franja_hora(h_orig)})",
                            }
                        else:
                            op["por_hora"][h_orig] = {
                                "tipo": "centro",
                                "centro": centro_orig_cedido,
                                "texto": f"{centro_orig_cedido}{marca_orig} ({formato_franja_hora(h_orig)})",
                            }
                            comp_orig["centro_h"] = max(0, comp_orig["centro_h"] - 1)
                            comp_orig["tec_h"] += 1
                            tarea_comp_orig = _obtener_tarea_tec_asignada(comp_orig["nombre"], h_orig, tareas_tec_mapa)
                            comp_orig["por_hora"][h_orig] = {
                                "tipo": "tec",
                                "tarea_tec": tarea_comp_orig,
                                "texto": f"{tarea_comp_orig} ({formato_franja_hora(h_orig)})",
                            }

                        op["centro_h"] = max(0, op["centro_h"] - 1)
                        op["tec_h"] += 1
                        tarea_op_dest = _obtener_tarea_tec_asignada(nombre_op, h_dest, tareas_tec_mapa)
                        op["por_hora"][h_dest] = {
                            "tipo": "tec",
                            "tarea_tec": tarea_op_dest,
                            "texto": f"{tarea_op_dest} ({formato_franja_hora(h_dest)})",
                        }

                        comp["tec_h"] = max(0, comp["tec_h"] - 1)
                        comp["centro_h"] += 1
                        marca_dest = " [HE]" if h_dest in comp.get("horas_extra", set()) else ""
                        comp["por_hora"][h_dest] = {
                            "tipo": "centro",
                            "centro": centro_dest,
                            "texto": f"{centro_dest}{marca_dest} ({formato_franja_hora(h_dest)})",
                        }

                        movido = True
                        break

                if movido:
                    break

            if not movido:
                break

    # Segunda pasada de suavizado (Min-Max mensual) y continuidad de centros para Técnicos
    for h_bal in range(24):
        ops_tec_h = [
            o for o in activos
            if not o.get("es_autoprocesos")
            and not o.get("es_capacitacion_manual")
            and o.get("por_hora", {}).get(h_bal, {}).get("tipo") == "tec"
            and (h_bal, o["nombre"]) not in asignacion_manual_hora
        ]
        ops_centro_h = [
            o for o in activos
            if not o.get("es_autoprocesos")
            and not o.get("es_capacitacion_manual")
            and o.get("por_hora", {}).get(h_bal, {}).get("tipo") == "centro"
            and o.get("por_hora", {}).get(h_bal, {}).get("centro")
            and (h_bal, o["nombre"]) not in asignacion_manual_hora
            and h_bal not in o.get("horas_extra", set())
        ]
        if not ops_tec_h or not ops_centro_h:
            continue

        prev_h_bal = (h_bal - 1) % 24
        next_h_bal = (h_bal + 1) % 24

        def _es_suelta_tec(persona, hr_eval):
            p_prev = persona.get("por_hora", {}).get(prev_h_bal, {}).get("tipo") == "tec"
            p_next = persona.get("por_hora", {}).get(next_h_bal, {}).get("tipo") == "tec"
            return not (p_prev or p_next)

        def _queda_contiguo_tec(persona):
            p_prev = persona.get("por_hora", {}).get(prev_h_bal, {}).get("tipo") == "tec"
            p_next = persona.get("por_hora", {}).get(next_h_bal, {}).get("tipo") == "tec"
            return p_prev or p_next

        ops_tec_h.sort(
            key=lambda x: (
                0 if _es_suelta_tec(x, h_bal) else 1,
                -(acum_mes.get(x["nombre"], 0) + _total_tec_real(x)),
                x["nombre"],
            )
        )
        ops_centro_h.sort(
            key=lambda x: (
                0 if _queda_contiguo_tec(x) else 1,
                acum_mes.get(x["nombre"], 0) + _total_tec_real(x),
                _total_tec_real(x),
                x["nombre"],
            )
        )

        for op_sob in ops_tec_h:
            carga_sob = acum_mes.get(op_sob["nombre"], 0) + _total_tec_real(op_sob)
            candidato_liv = next(
                (
                    c_op for c_op in ops_centro_h
                    if c_op["nombre"] != op_sob["nombre"]
                    and c_op.get("por_hora", {}).get(h_bal, {}).get("tipo") == "centro"
                    and _total_tec_real(c_op) < max_tec_dia_eff
                    and (
                        (acum_mes.get(c_op["nombre"], 0) + _total_tec_real(c_op) + 2 <= carga_sob)
                        or (_es_suelta_tec(op_sob, h_bal) and _queda_contiguo_tec(c_op)
                            and acum_mes.get(c_op["nombre"], 0) + _total_tec_real(c_op) <= carga_sob)
                    )
                ),
                None,
            )
            if not candidato_liv:
                continue

            centro_swap = candidato_liv["por_hora"][h_bal]["centro"]
            marca_he_sob = " [HE]" if h_bal in op_sob.get("horas_extra", set()) else ""
            op_sob["tec_h"] = max(0, op_sob["tec_h"] - 1)
            op_sob["centro_h"] += 1
            op_sob["por_hora"][h_bal] = {
                "es_contingencia": op_sob["por_hora"][h_bal].get("es_contingencia", False),
                "tipo": "centro",
                "centro": centro_swap,
                "texto": f"{centro_swap}{marca_he_sob} ({formato_franja_hora(h_bal)})",
            }

            tarea_liv = _obtener_tarea_tec_asignada(candidato_liv["nombre"], h_bal, tareas_tec_mapa)
            candidato_liv["centro_h"] = max(0, candidato_liv["centro_h"] - 1)
            candidato_liv["tec_h"] += 1
            candidato_liv["por_hora"][h_bal] = {
                "es_contingencia": candidato_liv["por_hora"][h_bal].get("es_contingencia", False),
                "tipo": "tec",
                "tarea_tec": tarea_liv,
                "texto": f"{tarea_liv} ({formato_franja_hora(h_bal)})",
            }

    aplicar_tareas_tecnicas_a_activos(activos, tareas_tec_mapa)
    return alertas_contingencia


# ==============================================================================
# 9. EXPORTACIÓN A EXCEL (.XLSX)
# ==============================================================================
def _construir_filas_compactas_por_hora(horas_a_considerar, obtener_lista_hora):
    horas_lista = list(horas_a_considerar)
    if not horas_lista:
        return []

    listas_por_hora = {h: list(obtener_lista_hora(h)) for h in horas_lista}
    total_horas_bloque = len(horas_lista)

    conteo_en_bloque = defaultdict(int)
    for h in horas_lista:
        for op_nombre in dict.fromkeys(listas_por_hora[h]):
            conteo_en_bloque[op_nombre] += 1

    prioridad_op = {
        op_nombre: (-cant, idx)
        for idx, (op_nombre, cant) in enumerate(
            sorted(conteo_en_bloque.items(), key=lambda kv: (-kv[1], kv[0]))
        )
    }

    filas = []
    for h in horas_lista:
        lista_h = sorted(
            listas_por_hora[h],
            key=lambda nombre: prioridad_op.get(nombre, (0, 9999)),
        )
        asignados_en_h = set()

        for fila_dict in filas:
            prev_op = fila_dict.get((h - 1) % 24)
            if prev_op and prev_op in lista_h and prev_op not in asignados_en_h:
                fila_dict[h] = prev_op
                asignados_en_h.add(prev_op)

        for op_nombre in lista_h:
            if op_nombre in asignados_en_h:
                continue
            colocado = False
            for fila_dict in filas:
                if h not in fila_dict:
                    es_bloque_completo = conteo_en_bloque.get(op_nombre, 0) == total_horas_bloque
                    if not es_bloque_completo and len(fila_dict) >= total_horas_bloque:
                        continue
                    fila_dict[h] = op_nombre
                    asignados_en_h.add(op_nombre)
                    colocado = True
                    break
            if not colocado:
                filas.append({h: op_nombre})
                asignados_en_h.add(op_nombre)

    return filas

def operador_en_centro_hora(nombre_c, h, activos):
    if not nombre_c:
        return ""
    for op in activos or []:
        if op.get("descanso_hora") == h:
            continue
        por_hora = op.get("por_hora") or {}
        info = por_hora.get(h)
        if not isinstance(info, dict):
            info = por_hora.get(str(h)) or {}
        if info.get("tipo") == "centro" and info.get("centro") == nombre_c:
            return op.get("nombre", "")
    return ""

def _formatear_centro_excel(nombre_centro: str) -> str:
    s = str(nombre_centro or "").strip()
    if not s or s.upper() == CENTRO_PRIORITARIO:
        return s
    if s.upper() in {"NUEVOS", "CENTRO NUEVOS"}:
        return "Nuevos"
    if s.upper() in {"AUTOPROCESOS", "CENTRO AUTOPROCESOS"}:
        return "Autoprocesos"

    m_p = re.match(r'^P0*(\d+)\s*(?:"([A-Za-z])")?\s*(?:C\b|-)', s, flags=re.IGNORECASE)
    if m_p:
        num = m_p.group(1).lstrip("0") or "0"
        letra = f" {m_p.group(2).upper()}" if m_p.group(2) else ""
        return f"CENTRO {num}{letra}"

    m_c = re.match(r"^CENTRO\s+0*(\d+)(?:\s+([A-Za-z]))?$", s, flags=re.IGNORECASE)
    if m_c:
        num = m_c.group(1).lstrip("0") or "0"
        letra = f" {m_c.group(2).upper()}" if m_c.group(2) else ""
        return f"CENTRO {num}{letra}"

    m_any = re.search(r"\b0*(\d+)\b", s)
    if m_any:
        num = m_any.group(1).lstrip("0") or "0"
        return f"CENTRO {num}"

    return s


def exportar_excel_franjas(
    activos,
    operadores_bo,
    por_hora_rol_tl,
    fecha_sel,
    tipo_dia,
    centros_por_franja,
    tramos_activos,
    supervisores_texto="A definir",
    contingencias_hora=None,
    prioritario_por_hora=None,
    descansos_tl_bo_hora=None,
    tareas_tec_mapa=None,
    centros_por_dotacion=None,
    seed_centros=None,
    novedades_dia=None,
):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Grilla Hora a Hora"

    fill_faltante = PatternFill("solid", fgColor="FFFF00")  # Amarillo alerta para centro sin cubrir
    fill_contingencia_suave = PatternFill("solid", fgColor="FFF9C4")  # Amarillo claro solo para horas de contingencia
    fill_contingencia_fuerte = PatternFill("solid", fgColor="FFC000")  # Amarillo fuerte para centro activo sin operador en contingencia
    font_contingencia_fuerte = Font(name="Calibri", size=10, bold=True, color="000000")
    fill_sup_lbl = PatternFill("solid", fgColor="2F5597")
    fill_sup_val = PatternFill("solid", fgColor="D9E1F2")
    fill_prio = PatternFill("solid", fgColor="FCE4D6")
    fill_tec = PatternFill("solid", fgColor="FCE4D6")
    fill_admin = PatternFill("solid", fgColor="FFFF00")
    fill_auto = PatternFill("solid", fgColor="FFC000")
    fill_tl_ref = PatternFill("solid", fgColor="FFFF00")
    fill_tl_rol = PatternFill("solid", fgColor="F4B084")
    fill_descanso = PatternFill("solid", fgColor="FFF2CC")
    fill_cap_manual = PatternFill("solid", fgColor="D9E1F2")
    fill_apoyo = PatternFill("solid", fgColor="E2EFDA")
    fill_extras = PatternFill("solid", fgColor="99F6E4")
    fill_zebra = PatternFill("solid", fgColor="F9FAFC")

    font_bold_white = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold_dark = Font(name="Calibri", size=10, bold=True, color="000000")
    font_normal = Font(name="Calibri", size=10, color="000000")

    thin = Side(border_style="thin", color="BFBFBF")
    borde_celda = Border(left=thin, right=thin, top=thin, bottom=thin)

    tramos_a_exportar = tramos_activos if tramos_activos else TRAMOS_FILTRO_VISUAL
    tramos_dict = dict(TRAMOS_VISUALES)
    florencia_en_autoprocesos = _florencia_habilitada_prioritario_hoy(activos)

    col_cursor = 1
    bloques = []

    for idx_t, tramo_label in enumerate(tramos_a_exportar):
        horas_t = tramos_dict.get(tramo_label, [])
        col_centro = col_cursor
        cols_h = [(h, col_cursor + 1 + i) for i, h in enumerate(horas_t)]
        paleta_b = COLORES_BLOQUES.get(
            tramo_label,
            {"hex": "FFFF00" if idx_t % 2 == 0 else "BDD7EE", "hdr": "1F4E78", "suave": "F9FAFC"},
        )
        fill_c = PatternFill("solid", fgColor=paleta_b["hex"])
        fill_hdr_b = PatternFill("solid", fgColor=paleta_b["hdr"])
        fill_suave_b = PatternFill("solid", fgColor=paleta_b["suave"])
        bloques.append((tramo_label, col_centro, cols_h, fill_c, fill_suave_b))

        # Fila 1: Fecha generada (DD/MM/AAAA) arriba de "Supervisores" al principio de cada franja
        fecha_bloque_txt = (
            fecha_sel.strftime("%d/%m/%Y")
            if isinstance(fecha_sel, (datetime.date, datetime.datetime))
            else str(fecha_sel)
        )
        c_fecha = ws.cell(1, col_centro, fecha_bloque_txt)
        c_fecha.font = font_bold_dark
        c_fecha.fill = fill_sup_val
        c_fecha.alignment = Alignment(horizontal="center", vertical="center")
        c_fecha.border = borde_celda

        # Fila 2: "Supervisores" en columna de centros y nombres combinados y centrados en las columnas horarias del bloque
        c_sup_lbl = ws.cell(2, col_centro, "Supervisores")
        c_sup_lbl.font = font_bold_white
        c_sup_lbl.fill = fill_sup_lbl
        c_sup_lbl.alignment = Alignment(horizontal="center", vertical="center")
        c_sup_lbl.border = borde_celda

        for idx_ch, (_, ch) in enumerate(cols_h):
            val_s = supervisores_texto if idx_ch == 0 else ""
            c_s = ws.cell(2, ch, val_s)
            c_s.font = font_bold_dark
            c_s.fill = fill_sup_val
            c_s.alignment = Alignment(horizontal="center", vertical="center")
            c_s.border = borde_celda

        if len(cols_h) > 1:
            ws.merge_cells(
                start_row=2,
                start_column=cols_h[0][1],
                end_row=2,
                end_column=cols_h[-1][1],
            )

        # Fila 3: Encabezados de Centros y franjas horarias
        c_hc = ws.cell(3, col_centro, f"Centros ({tramo_label})")
        c_hc.font = font_bold_white
        c_hc.fill = fill_hdr_b
        c_hc.alignment = Alignment(horizontal="center", vertical="center")
        c_hc.border = borde_celda

        for h, ch in cols_h:
            c_hh = ws.cell(3, ch, formato_col_hora(h))
            c_hh.font = font_bold_white
            c_hh.fill = fill_hdr_b
            c_hh.alignment = Alignment(horizontal="center", vertical="center")
            c_hh.border = borde_celda

        col_cursor += 1 + len(cols_h)

    total_cols = col_cursor - 1

    filas_por_bloque = []
    for tramo_label, col_centro, cols_h, fill_c, fill_suave_b in bloques:
        horas_b = [h for h, _ in cols_h]
        items_bloque = []

        centros_en_bloque = []
        centros_activos_por_hora = {}
        contingencia_por_hora = {}

        for h in horas_b:
            disp_h = [
                op for op in activos
                if not op.get("es_autoprocesos") and not op.get("es_capacitacion_manual")
                and h in op["horas_turno"] and op["descanso_hora"] != h
            ]
            min_tec_h = MIN_TEC_POR_HORA if len(disp_h) >= 2 else 0
            c_h, es_cont_h, _ = obtener_centros_efectivos_hora(
                h,
                len(disp_h),
                tipo_dia,
                centros_por_franja,
                contingencias_hora,
                centros_por_dotacion=centros_por_dotacion,
                min_tec_requerido=min_tec_h,
                seed_centros=seed_centros,
            )
            contingencia_por_hora[h] = bool(es_cont_h)
            centros_activos_por_hora[h] = set(c_h)
            for c_nom in c_h:
                if c_nom not in centros_en_bloque:
                    centros_en_bloque.append(c_nom)

            for op in activos:
                info_h = op.get("por_hora", {}).get(h, {})
                if info_h.get("tipo") == "centro":
                    c_asig = info_h.get("centro")
                    if (
                        c_asig
                        and c_asig != CENTRO_PRIORITARIO
                        and c_asig != "COBERTURA"
                        and str(c_asig).strip().upper() != "AUTOPROCESOS"
                        and c_asig not in centros_en_bloque
                    ):
                        centros_en_bloque.append(c_asig)

        for nombre_c in centros_en_bloque:
            vals_h = {h: operador_en_centro_hora(nombre_c, h, activos) for h in horas_b}
            if any(vals_h.values()):
                clave_c = _extraer_clave_franja_centro(nombre_c)
                horas_req = set()
                horas_cont = set()

                for h in horas_b:
                    if vals_h.get(h):
                        continue

                    en_activos = nombre_c in centros_activos_por_hora.get(h, set())
                    mismo_grupo_cubierto_en_h = bool(clave_c) and any(
                        _extraer_clave_franja_centro(otro_c) == clave_c
                        and bool(operador_en_centro_hora(otro_c, h, activos))
                        for otro_c in centros_en_bloque
                    )
                    hay_otro_grupo_cubierto = bool(clave_c) and any(
                        _extraer_clave_franja_centro(otro_c)
                        and _extraer_clave_franja_centro(otro_c) != clave_c
                        and bool(operador_en_centro_hora(otro_c, h, activos))
                        for otro_c in centros_en_bloque
                    )
                    es_cont_h = contingencia_por_hora.get(h, False)

                    # Si el centro pertenece al grupo/franja activo en esa hora o está en centros_activos_por_hora,
                    # es un centro que debería estar cubierto (amarillo fuerte / alerta sin asignar),
                    # aunque haya contingencia en la hora.
                    if en_activos or mismo_grupo_cubierto_en_h:
                        horas_req.add(h)
                    elif es_cont_h or hay_otro_grupo_cubierto:
                        horas_cont.add(h)

                items_bloque.append({
                    "tipo": "centro",
                    "etiqueta": nombre_c,
                    "fill_etiqueta": fill_c,
                    "vals": vals_h,
                    "horas_requeridas": horas_req,
                    "horas_contingencia": horas_cont,
                })

        apoyos_en_bloque = []
        for h in horas_b:
            for op in activos:
                info_h = op.get("por_hora", {}).get(h, {})
                if info_h.get("tipo") == "apoyo_centro":
                    lbl_apoyo = info_h.get("etiqueta") or f"Apoyo {info_h.get('centro', '')}".strip()
                    if lbl_apoyo and lbl_apoyo not in apoyos_en_bloque:
                        apoyos_en_bloque.append(lbl_apoyo)

        for lbl_apoyo in apoyos_en_bloque:
            vals_apoyo = {}
            for h in horas_b:
                etiquetas_h = []
                for op in activos:
                    info_h = op.get("por_hora", {}).get(h, {})
                    if info_h.get("tipo") == "apoyo_centro":
                        lbl_op = info_h.get("etiqueta") or f"Apoyo {info_h.get('centro', '')}".strip()
                        if lbl_op == lbl_apoyo:
                            nom_limpio = _limpiar_nombre_operador(op["nombre"])
                            es_cap_op = bool(
                                info_h.get("es_cap")
                                or (op.get("es_capacitacion_manual") and h in op.get("centros_cap_hora", {}))
                            )
                            etiquetas_h.append(f"{nom_limpio} (CAP)" if es_cap_op else nom_limpio)
                vals_apoyo[h] = " / ".join(etiquetas_h)

            if any(vals_apoyo.values()):
                items_bloque.append({
                    "tipo": "apoyo_centro",
                    "etiqueta": lbl_apoyo,
                    "fill_etiqueta": fill_c,
                    "vals": vals_apoyo,
                })

        tec_h = defaultdict(list)
        tarea_tec_por_op_hora = {}
        for h in horas_b:
            for op in activos:
                info_tec = op.get("por_hora", {}).get(h, {})
                if info_tec.get("tipo") == "tec":
                    nom_tec_lbl = (
                        f"{_limpiar_nombre_operador(op['nombre'])} (CAP)"
                        if op.get("es_capacitacion_manual")
                        else op["nombre"]
                    )
                    if nom_tec_lbl not in tec_h[h]:
                        tec_h[h].append(nom_tec_lbl)
                        tarea_tec_por_op_hora[(nom_tec_lbl, h)] = (
                            info_tec.get("tarea_tec")
                            or _obtener_tarea_tec_asignada(op["nombre"], h, tareas_tec_mapa)
                        )

        for f_map in _construir_filas_compactas_por_hora(horas_b, lambda hr: tec_h.get(hr, [])):
            vals_tec_fila = {}
            etiquetas_tec_fila = {}
            for h in horas_b:
                nom_en_fila = f_map.get(h, "")
                vals_tec_fila[h] = nom_en_fila
                if nom_en_fila:
                    etiquetas_tec_fila[h] = tarea_tec_por_op_hora.get(
                        (nom_en_fila, h), TAREA_TEC_DEFAULT
                    )
                else:
                    etiquetas_tec_fila[h] = TAREA_TEC_DEFAULT

            items_bloque.append({
                "tipo": "tec",
                "etiqueta": TAREA_TEC_DEFAULT,
                "etiquetas_por_hora": etiquetas_tec_fila,
                "fill_etiqueta": fill_tec,
                "vals": vals_tec_fila,
            })

        auto_h = defaultdict(list)
        for h in horas_b:
            for op in activos:
                info_op_h = op["por_hora"].get(h, {})
                es_auto_celda = (
                    info_op_h.get("tipo") == "autoprocesos"
                    or (
                        info_op_h.get("tipo") in {"centro", "apoyo_centro"}
                        and str(info_op_h.get("centro", "")).strip().upper() == "AUTOPROCESOS"
                    )
                )
                if es_auto_celda:
                    nom_auto_lbl = (
                        f"{_limpiar_nombre_operador(op['nombre'])} (CAP)"
                        if op.get("es_capacitacion_manual")
                        else op["nombre"]
                    )
                    if nom_auto_lbl not in auto_h[h]:
                        auto_h[h].append(nom_auto_lbl)
        for f_map in _construir_filas_compactas_por_hora(horas_b, lambda hr: auto_h.get(hr, [])):
            items_bloque.append({
                "tipo": "autoprocesos",
                "etiqueta": "Autoprocesos",
                "fill_etiqueta": fill_auto,
                "vals": {h: f_map.get(h, "") for h in horas_b},
            })

        adm_h = defaultdict(list)
        for h in horas_b:
            for op_bo in operadores_bo:
                if op_bo.get("es_autoprocesos"):
                    continue
                if h in op_bo.get("horas_descanso", set()):
                    continue
                horas_bo = op_bo.get("horas_bo")
                if horas_bo is None or len(horas_bo) == 0 or h in horas_bo:
                    if op_bo["nombre"] not in adm_h[h]:
                        adm_h[h].append(op_bo["nombre"])
            for nombre_c_adm in (por_hora_rol_tl or {}).get(h, {}).get("Administrativa_Cobertura", []):
                if nombre_c_adm not in adm_h[h]:
                    adm_h[h].append(nombre_c_adm)
        for f_map in _construir_filas_compactas_por_hora(horas_b, lambda hr: adm_h.get(hr, [])):
            items_bloque.append({
                "tipo": "admin",
                "etiqueta": "Administrativa",
                "fill_etiqueta": fill_admin,
                "vals": {h: f_map.get(h, "") for h in horas_b},
            })

        if por_hora_rol_tl:
            hay_algun_tl_en_bloque = any(
                por_hora_rol_tl.get(h, {}).get(r)
                for h in horas_b
                for r in ROLES_TL
            )
            if hay_algun_tl_en_bloque:
                filas_ref = _construir_filas_compactas_por_hora(
                    horas_b, lambda hr: por_hora_rol_tl.get(hr, {}).get("Referente", [])
                )
                if not filas_ref:
                    filas_ref = [{h: "" for h in horas_b}]
                for f_map in filas_ref:
                    items_bloque.append({
                        "tipo": "tl_referente",
                        "etiqueta": "Referente",
                        "fill_etiqueta": fill_tl_ref,
                        "vals": {h: f_map.get(h, "") for h in horas_b},
                    })

                for rol_tl, fill_rol in [
                    ("Operativo", fill_tl_rol),
                    ("Calidad", fill_tl_rol),
                ]:
                    filas_rol = _construir_filas_compactas_por_hora(
                        horas_b, lambda hr, r=rol_tl: por_hora_rol_tl.get(hr, {}).get(r, [])
                    )
                    for f_map in filas_rol:
                        items_bloque.append({
                            "tipo": f"tl_{rol_tl.lower()}",
                            "etiqueta": rol_tl,
                            "fill_etiqueta": fill_rol,
                            "vals": {h: f_map.get(h, "") for h in horas_b},
                        })

        vals_prio = {}
        for h in horas_b:
            referentes_h = set((por_hora_rol_tl or {}).get(h, {}).get("Referente", []))
            op_manual_prio = operador_en_centro_hora(CENTRO_PRIORITARIO, h, activos)
            if op_manual_prio and (
                (op_manual_prio not in referentes_h)
                or (es_operador_autoprocesos(op_manual_prio) and florencia_en_autoprocesos)
            ):
                if not (es_operador_autoprocesos(op_manual_prio) and not florencia_en_autoprocesos):
                    vals_prio[h] = op_manual_prio
                else:
                    vals_prio[h] = ""
            else:
                tl_prio_h = (prioritario_por_hora or {}).get(h, "")
                vals_prio[h] = tl_prio_h if tl_prio_h and tl_prio_h not in referentes_h else ""
        if any(vals_prio.values()):
            items_bloque.append({
                "tipo": "prioritario",
                "etiqueta": "Prioritarios",
                "fill_etiqueta": fill_prio,
                "vals": vals_prio,
            })

        extras_h = defaultdict(list)
        for h in horas_b:
            for op in activos:
                info_he = op.get("por_hora", {}).get(h, {})
                if info_he.get("tipo") == "extras":
                    nom_he_lbl = _limpiar_nombre_operador(op["nombre"])
                    if nom_he_lbl not in extras_h[h]:
                        extras_h[h].append(nom_he_lbl)

        for f_map in _construir_filas_compactas_por_hora(horas_b, lambda hr: extras_h.get(hr, [])):
            items_bloque.append({
                "tipo": "extras",
                "etiqueta": "Extras",
                "fill_etiqueta": fill_extras,
                "vals": {h: f_map.get(h, "") for h in horas_b},
            })

        desc_h = defaultdict(list)
        for op in activos:
            if op["descanso_hora"] in horas_b and op["nombre"] not in desc_h[op["descanso_hora"]]:
                desc_h[op["descanso_hora"]].append(op["nombre"])
        for h in horas_b:
            for nombre_d in (descansos_tl_bo_hora or {}).get(h, []):
                if nombre_d not in desc_h[h]:
                    desc_h[h].append(nombre_d)

        max_d_bloque = max((len(lista) for lista in desc_h.values()), default=0)
        for r_idx in range(max_d_bloque):
            items_bloque.append({
                "tipo": "descanso",
                "etiqueta": "Descanso",
                "fill_etiqueta": fill_descanso,
                "vals": {
                    h: (desc_h[h][r_idx] if r_idx < len(desc_h[h]) else "")
                    for h in horas_b
                },
            })

        filas_por_bloque.append((col_centro, cols_h, items_bloque, fill_suave_b))

    horas_extras_por_op_hora = defaultdict(set)
    for op in activos or []:
        nom_norm = _normalizar_nombre_mayus(_limpiar_nombre_operador(op.get("nombre", "")))
        for h_he in op.get("horas_extra", set()) or set():
            horas_extras_por_op_hora[nom_norm].add(int(h_he) % 24)
    for he_it in (novedades_dia or {}).get("horas_extras", []) or []:
        nom_norm = _normalizar_nombre_mayus(_limpiar_nombre_operador(he_it.get("operador", "")))
        for h_he in he_it.get("horas", []) or []:
            horas_extras_por_op_hora[nom_norm].add(int(h_he) % 24)

    def _tiene_extras_en_hora(texto_celda: str, hora_eval: int) -> bool:
        if not texto_celda:
            return False
        h_mod = int(hora_eval) % 24
        for parte in str(texto_celda).split("/"):
            limpio = _normalizar_nombre_mayus(_limpiar_nombre_operador(parte))
            if limpio and h_mod in horas_extras_por_op_hora.get(limpio, set()):
                return True
        return False

    max_filas_totales = max((len(items) for _, _, items, _ in filas_por_bloque), default=1)
    fila_actual = 4

    for idx_r in range(max_filas_totales):
        row_fill = fill_zebra if idx_r % 2 == 1 else PatternFill(fill_type=None)

        for col_centro, cols_h, items_bloque, fill_suave_b in filas_por_bloque:
            if idx_r < len(items_bloque):
                item = items_bloque[idx_r]
                tipo_item = item["tipo"]

                if tipo_item == "tec":
                    etiquetas_h = item.get("etiquetas_por_hora") or {}
                    tareas_no_vacias = [
                        etiquetas_h.get(h, TAREA_TEC_DEFAULT)
                        for h, _ in cols_h
                        if item["vals"].get(h)
                    ]
                    if tareas_no_vacias and len(set(tareas_no_vacias)) == 1:
                        etiqueta_lbl = tareas_no_vacias[0]
                    elif tareas_no_vacias:
                        etiqueta_lbl = " / ".join(dict.fromkeys(tareas_no_vacias))
                    else:
                        etiqueta_lbl = TAREA_TEC_DEFAULT
                elif tipo_item == "centro":
                    etiqueta_lbl = _formatear_centro_excel(item["etiqueta"])
                else:
                    etiqueta_lbl = item["etiqueta"]

                c_lbl = ws.cell(fila_actual, col_centro, etiqueta_lbl)
                c_lbl.font = font_bold_dark
                c_lbl.fill = item["fill_etiqueta"]
                c_lbl.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                )
                c_lbl.border = borde_celda

                for h, ch in cols_h:
                    texto_val = item["vals"].get(h, "")

                    es_celda_cap = False
                    if tipo_item in {"centro", "prioritario"} and texto_val:
                        for op in activos:
                            nombre_op_limpio = _limpiar_nombre_operador(op["nombre"])
                            texto_limpio = _limpiar_nombre_operador(texto_val)
                            if (
                                (op["nombre"] == texto_val or nombre_op_limpio == texto_limpio)
                                and op.get("es_capacitacion_manual")
                                and h in op.get("centros_cap_hora", {})
                            ):
                                es_celda_cap = True
                                texto_val = nombre_op_limpio
                                break

                    if es_celda_cap:
                        base_nom = _limpiar_nombre_operador(texto_val)
                        texto_val = f"{base_nom} (CAP)"

                    c_val = ws.cell(fila_actual, ch, texto_val)
                    c_val.border = borde_celda
                    c_val.alignment = Alignment(horizontal="left", vertical="center")

                    es_celda_extras = (
                        tipo_item != "descanso"
                        and bool(texto_val)
                        and _tiene_extras_en_hora(texto_val, h)
                    )

                    if es_celda_extras:
                        c_val.font = font_bold_dark
                        c_val.fill = fill_extras
                    elif es_celda_cap:
                        c_val.font = font_bold_dark
                        c_val.fill = fill_cap_manual
                    elif tipo_item == "apoyo_centro":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        if texto_val:
                            c_val.fill = fill_apoyo
                        elif row_fill.fill_type:
                            c_val.fill = row_fill
                    elif tipo_item == "centro":
                        c_val.font = font_normal
                        if texto_val:
                            c_val.fill = fill_suave_b
                        elif h in item.get("horas_requeridas", set()):
                            c_val.fill = fill_contingencia_fuerte if contingencia_por_hora.get(h) else fill_faltante
                        elif h in item.get("horas_contingencia", set()):
                            c_val.fill = fill_contingencia_suave
                        elif row_fill.fill_type:
                            c_val.fill = row_fill
                    elif tipo_item == "prioritario":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        c_val.fill = fill_prio
                    elif tipo_item == "tec":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        c_val.fill = fill_tec
                    elif tipo_item == "autoprocesos":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        if texto_val:
                            c_val.fill = fill_auto
                        elif row_fill.fill_type:
                            c_val.fill = row_fill
                    elif tipo_item == "admin":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        c_val.fill = fill_admin
                    elif tipo_item == "tl_referente":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        if texto_val:
                            c_val.fill = fill_tl_ref
                        elif row_fill.fill_type:
                            c_val.fill = row_fill
                    elif tipo_item in {"tl_operativo", "tl_calidad"}:
                        c_val.font = font_bold_dark if texto_val else font_normal
                        if texto_val:
                            c_val.fill = fill_tl_rol
                        elif row_fill.fill_type:
                            c_val.fill = row_fill
                    elif tipo_item == "extras":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        if texto_val:
                            c_val.fill = fill_extras
                        elif row_fill.fill_type:
                            c_val.fill = row_fill
                    elif tipo_item == "descanso":
                        c_val.font = font_bold_dark if texto_val else font_normal
                        c_val.fill = fill_descanso
            else:
                c_lbl = ws.cell(fila_actual, col_centro, "")
                c_lbl.border = borde_celda
                if row_fill.fill_type:
                    c_lbl.fill = row_fill
                for _, ch in cols_h:
                    c_val = ws.cell(fila_actual, ch, "")
                    c_val.border = borde_celda
                    if row_fill.fill_type:
                        c_val.fill = row_fill

        fila_actual += 1

    # Fila dinámica de control de cobertura por hora (fórmulas Excel reales)
    from openpyxl.formatting.rule import CellIsRule, FormulaRule

    fila_total_cubiertos = fila_actual

    todas_cols_h_bloques = []
    for _, col_centro_b, cols_h_b, _, _ in bloques:
        c_lbl_b = ws.cell(fila_total_cubiertos, col_centro_b, "Total Hora")
        c_lbl_b.font = Font(bold=True, size=9, color="1F4E78")
        c_lbl_b.fill = PatternFill("solid", fgColor="D9E1F2")
        c_lbl_b.alignment = Alignment(horizontal="center", vertical="center")
        c_lbl_b.border = borde_celda

        for h_b, ch in cols_h_b:
            todas_cols_h_bloques.append((h_b, ch))
            col_let = get_column_letter(ch)
            c_f = ws.cell(
                fila_total_cubiertos,
                ch,
                f'=COUNTA({col_let}4:{col_let}{fila_total_cubiertos - 1})',
            )
            c_f.font = Font(bold=True, size=10, color="1F4E78")
            c_f.fill = PatternFill("solid", fgColor="D9E1F2")
            c_f.alignment = Alignment(horizontal="center", vertical="center")
            c_f.border = borde_celda

        if cols_h_b:
            primera_col_h = get_column_letter(cols_h_b[0][1])
            ultima_col_h = get_column_letter(cols_h_b[-1][1])
            rango_totales = f"{primera_col_h}{fila_total_cubiertos}:{ultima_col_h}{fila_total_cubiertos}"
            ws.conditional_formatting.add(
                rango_totales,
                CellIsRule(
                    operator="lessThan",
                    formula=["4"],
                    stopIfTrue=True,
                    fill=PatternFill("solid", fgColor="F8CBAD"),
                    font=Font(bold=True, color="9C0006"),
                ),
            )

    ws.freeze_panes = "B4"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    for col_idx in range(1, total_cols + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 13
        for r_idx in range(1, fila_total_cubiertos + 1):
            val = ws.cell(r_idx, col_idx).value
            if val and not str(val).startswith("="):
                max_len = max(max_len, len(str(val)) + 3)
        ws.column_dimensions[col_letter].width = min(max_len, 34)

    # Segunda pestaña: Resumen / Tablero por Operador con fórmulas dinámicas
    ws_res = wb.create_sheet(title="Resumen Operadores")
    headers_res = [
        "Operador",
        "Horario",
        "Horas Centro",
        "Horas Técnicos",
        "Horas Extra",
        "Total Horas Trabajadas",
        "Descanso",
        "Estado / Observación",
    ]
    fill_hdr_res = PatternFill("solid", fgColor="1F4E78")
    font_hdr_res = Font(bold=True, color="FFFFFF", size=10)

    for c_i, h_txt in enumerate(headers_res, start=1):
        cell_h = ws_res.cell(1, c_i, h_txt)
        cell_h.fill = fill_hdr_res
        cell_h.font = font_hdr_res
        cell_h.alignment = Alignment(horizontal="center", vertical="center")
        cell_h.border = borde_celda

    ops_ordenados_res = sorted(activos, key=lambda x: x.get("nombre", ""))
    for idx_r, op in enumerate(ops_ordenados_res, start=2):
        fill_zebra = PatternFill("solid", fgColor="F9FAFC" if idx_r % 2 == 0 else "FFFFFF")
        desc_h = op.get("descanso_hora")
        desc_txt = formato_franja_hora(desc_h) if desc_h is not None else "-"
        obs_txt = "Autoprocesos" if op.get("es_autoprocesos") else (
            "Capacitación" if op.get("es_capacitacion_manual") else "Operativo"
        )
        valores_fila = [
            op.get("nombre", ""),
            op.get("horario", ""),
            int(op.get("centro_h", 0)),
            int(op.get("tec_h", 0)),
            int(op.get("extra_h", 0)),
            f"=SUM(C{idx_r}:E{idx_r})",
            desc_txt,
            obs_txt,
        ]
        for c_i, val_c in enumerate(valores_fila, start=1):
            c_obj = ws_res.cell(idx_r, c_i, val_c)
            c_obj.fill = fill_zebra
            c_obj.border = borde_celda
            c_obj.alignment = Alignment(
                horizontal="left" if c_i in (1, 2, 8) else "center",
                vertical="center",
            )

    fila_tot_res = len(ops_ordenados_res) + 2
    if ops_ordenados_res:
        ws_res.cell(fila_tot_res, 1, "TOTAL GENERAL").font = Font(bold=True)
        for col_sum_idx, col_sum_let in [(3, "C"), (4, "D"), (5, "E"), (6, "F")]:
            c_sum = ws_res.cell(fila_tot_res, col_sum_idx, f"=SUM({col_sum_let}2:{col_sum_let}{fila_tot_res - 1})")
            c_sum.font = Font(bold=True)
            c_sum.alignment = Alignment(horizontal="center", vertical="center")
            c_sum.border = borde_celda
            c_sum.fill = PatternFill("solid", fgColor="D9E1F2")

        # Alerta condicional si algún operador supera 2 horas de Técnicos en el día
        ws_res.conditional_formatting.add(
            f"D2:D{fila_tot_res - 1}",
            CellIsRule(
                operator="greaterThan",
                formula=["2"],
                stopIfTrue=True,
                fill=PatternFill("solid", fgColor="FFF2CC"),
                font=Font(bold=True, color="9C6500"),
            ),
        )

    ws_res.freeze_panes = "B2"
    for c_i in range(1, len(headers_res) + 1):
        col_let = get_column_letter(c_i)
        max_w = len(headers_res[c_i - 1]) + 4
        for r_i in range(2, fila_tot_res):
            v_cell = ws_res.cell(r_i, c_i).value
            if v_cell and not str(v_cell).startswith("="):
                max_w = max(max_w, len(str(v_cell)) + 3)
        ws_res.column_dimensions[col_let].width = min(max_w, 36)

    # Tercera pestaña: Novedades del Día (Bajas, Cambios de Guardia, Horas Extras, Contingencias, TL)
    ws_nov = wb.create_sheet(title="Novedades del Día")
    headers_nov = ["Categoría", "Operador / Franja", "Detalle / Cobertura", "Observación"]
    for c_i, h_txt in enumerate(headers_nov, start=1):
        c_h = ws_nov.cell(1, c_i, h_txt)
        c_h.fill = fill_hdr_res
        c_h.font = font_hdr_res
        c_h.alignment = Alignment(horizontal="center", vertical="center")
        c_h.border = borde_celda

    nov_data = novedades_dia or {}
    filas_nov = []
    for b_it in nov_data.get("bajas", []):
        h_d = b_it.get("hora_desde")
        alc = f"Desde {int(h_d):02d}:00 hs" if h_d is not None else "Todo el día"
        filas_nov.append(("Baja", b_it.get("operador", "-"), b_it.get("motivo", "-"), alc))

    for ch_it in nov_data.get("cambios_turno", []):
        if ch_it.get("es_devolucion_de"):
            filas_nov.append((
                "Devolución Guardia",
                ch_it.get("op_a", "-"),
                f"Cumple {ch_it.get('horario_a', '')}",
                f"Devuelve guardia a {ch_it.get('es_devolucion_de')}",
            ))
        elif ch_it.get("modo") == "intercambiar":
            filas_nov.append((
                "Intercambio Turno",
                f"{ch_it.get('op_a', '')} <-> {ch_it.get('op_b', '')}",
                f"{ch_it.get('horario_b', '')} / {ch_it.get('horario_a', '')}",
                "Mismo día",
            ))
        else:
            tipo_lbl = "Cambio de Guardia" if str(ch_it.get("horario_b", "")).strip().upper() == "F" else "Cubrir Mismo Día"
            det_c = f"{ch_it.get('op_a', '')} -> {ch_it.get('horario_a', '')}"
            if ch_it.get("op_b"):
                det_c += f" | {ch_it.get('op_b', '')} -> {ch_it.get('horario_b', '')}"
            filas_nov.append((tipo_lbl, ch_it.get("op_a", "-"), det_c, "Registrado en grilla"))

    for he_it in nov_data.get("horas_extras", []):
        hs_str = ", ".join(f"{int(h):02d}-{(int(h)+1)%24:02d}h" for h in he_it.get("horas", []))
        filas_nov.append(("Horas Extras", he_it.get("operador", "-"), hs_str or "-", "Cobertura centros"))

    for r_it in nov_data.get("ajustes_manuales", []):
        t_r = r_it.get("tipo", "")
        if t_r == "cambiar_descanso":
            comp_t = f" <-> {r_it.get('companero')}" if r_it.get("companero") not in (None, "Sin intercambio") else ""
            filas_nov.append(("Ajuste Descanso", f"{r_it.get('operador', '')}{comp_t}", formato_franja_hora(r_it.get("nueva_hora", 0)), "Manual"))
        elif t_r == "asignar_centro":
            filas_nov.append(("Asignación Centro (sacar Técnicos/Extras)", r_it.get("operador", "-"), r_it.get("centro", "-"), formato_franja_hora(r_it.get("hora", 0))))
        elif t_r == "asignar_tecnico":
            filas_nov.append(("Asignación Técnicos (sacar Centro/Extras)", r_it.get("operador", "-"), "Técnicos", formato_franja_hora(r_it.get("hora", 0))))
        elif t_r == "intercambiar_centro":
            filas_nov.append(("Cambio Centro", f"{r_it.get('operador', '')} <-> {r_it.get('companero', '')}", "Intercambio puesto", formato_franja_hora(r_it.get("hora", 0))))

    for h_k in sorted((contingencias_hora or {}).keys()):
        c_list_k = contingencias_hora[h_k]
        filas_nov.append(("Contingencia Manual", formato_col_hora(int(h_k)), ", ".join(c_list_k), f"{len(c_list_k)} centros activos"))

    for tl_it in nov_data.get("resumen_tl", []):
        filas_nov.append((
            "Team Leader",
            tl_it.get("Team Leader", "-"),
            f"Ref: {tl_it.get('Referente', '-')} | Op: {tl_it.get('Operativo', '-')} | Cal: {tl_it.get('Calidad', '-')}",
            f"Prioritario: {tl_it.get('PRIORITARIO', '-')}",
        ))

    if not filas_nov:
        filas_nov.append(("Sin novedades", "-", "Operación estándar sin bajas ni cambios manuales registrados.", "-"))

    for idx_n, row_n in enumerate(filas_nov, start=2):
        fill_z = PatternFill("solid", fgColor="F9FAFC" if idx_n % 2 == 0 else "FFFFFF")
        for c_i, val_n in enumerate(row_n, start=1):
            c_n = ws_nov.cell(idx_n, c_i, val_n)
            c_n.fill = fill_z
            c_n.border = borde_celda
            c_n.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws_nov.freeze_panes = "A2"
    for c_i in range(1, len(headers_nov) + 1):
        col_let = get_column_letter(c_i)
        max_w = len(headers_nov[c_i - 1]) + 4
        for r_i in range(2, len(filas_nov) + 2):
            v_cell = ws_nov.cell(r_i, c_i).value
            if v_cell:
                max_w = max(max_w, min(len(str(v_cell)) + 3, 55))
        ws_nov.column_dimensions[col_let].width = max_w

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ==============================================================================
# 10. ESTILOS CSS DE LA INTERFAZ (DARK / LIGHT THEME)
# ==============================================================================
def _obtener_tema_activo() -> str:
    try:
        t = getattr(getattr(st, "context", None), "theme", None)
        tipo = getattr(t, "type", None)
        if tipo in ("dark", "light"):
            return tipo
    except Exception:
        pass
    return "auto"


def _aplicar_estilos_sidebar():
    tema = _obtener_tema_activo()
    forzar_dark = (tema == "dark")

    vars_light = """
        --sb-text: #1e293b;
        --sb-input-bg: #ffffff;
        --sb-input-text: #1e293b;
        --sb-input-border: #cbd5e1;
        --sb-btn-bg: #ffffff;
        --sb-btn-text: #1e293b;
        --sb-btn-border: #cbd5e1;

        --sb-cfg-bg: #f4f6f9;   --sb-cfg-bd: #cbd5e1;
        --sb-tl-bg: #eef6ff;    --sb-tl-bd: #bfd8ff;
        --sb-bajas-bg: #fff2f2; --sb-bajas-bd: #f5c2c2;
        --sb-he-bg: #effaf3;    --sb-he-bd: #b7e4c7;
        --sb-cont-bg: #fff9eb;  --sb-cont-bd: #f6dc99;
        --sb-dop-bg: #edfafd;   --sb-dop-bd: #b5e3f0;
        --sb-dtl-bg: #f5f2ff;   --sb-dtl-bd: #d3c7fa;
        --sb-sup-bg: #fff5ed;   --sb-sup-bd: #f7cfa8;
        --sb-cap-bg: #eefaf8;   --sb-cap-bd: #b4e2da;

        --hdr-bg-start: #f8fafc;
        --hdr-bg-end: #eef2f6;
        --hdr-border: #cbd5e1;
        --hdr-shadow: rgba(15, 23, 42, 0.06);
        --hdr-title: #0f172a;
        --hdr-card-bg: rgba(255, 255, 255, 0.85);
        --hdr-card-bd: #e2e8f0;
        --hdr-label: #475569;
        --hdr-value: #0f172a;
    """

    vars_dark = """
        --sb-text: #f1f5f9;
        --sb-input-bg: #0f172a;
        --sb-input-text: #f1f5f9;
        --sb-input-border: #475569;
        --sb-btn-bg: #262730;
        --sb-btn-text: #f1f5f9;
        --sb-btn-border: #475569;

        --sb-cfg-bg: #1e242d;   --sb-cfg-bd: #3b4758;
        --sb-tl-bg: #182638;    --sb-tl-bd: #2f4f75;
        --sb-bajas-bg: #2e1b20; --sb-bajas-bd: #6b3540;
        --sb-he-bg: #172b22;    --sb-he-bd: #2d5c46;
        --sb-cont-bg: #2e2515;  --sb-cont-bd: #6e5627;
        --sb-dop-bg: #152930;   --sb-dop-bd: #285766;
        --sb-dtl-bg: #231d36;   --sb-dtl-bd: #4c3d78;
        --sb-sup-bg: #2f2016;   --sb-sup-bd: #6e4529;
        --sb-cap-bg: #152b29;   --sb-cap-bd: #285c57;

        --hdr-bg-start: #161b26;
        --hdr-bg-end: #1e2636;
        --hdr-border: #334155;
        --hdr-shadow: rgba(0, 0, 0, 0.45);
        --hdr-title: #f8fafc;
        --hdr-card-bg: rgba(15, 23, 42, 0.65);
        --hdr-card-bd: #2d3a4f;
        --hdr-label: #94a3b8;
        --hdr-value: #f1f5f9;
    """

    vars_base = vars_dark if forzar_dark else vars_light
    media_dark_block = "" if (forzar_dark or tema == "light") else f"""
    @media (prefers-color-scheme: dark) {{
        :root {{
            {vars_dark}
        }}
    }}
    """

    css_header_vars = f"""
    :root {{
        {vars_base}
    }}

    {media_dark_block}
    """

    css = css_header_vars + """

    /* ==========================================================
       ANCHO LEGIBLE Y SCROLL FLUIDO DEL SIDEBAR
       ========================================================== */
    section[data-testid="stSidebar"] {
        min-width: 390px !important;
        max-width: 430px !important;
        width: 410px !important;
    }

    section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {
        height: 100vh !important;
        max-height: 100vh !important;
        overflow-y: auto !important;
        overflow-x: hidden !important;
        padding: 1rem 0.85rem 3.5rem 0.85rem !important;
        scrollbar-width: thin;
    }

    /* Evitar corte horizontal en textos de items cargados (bajas, HE, cambios) */
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stText"],
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] pre {
        white-space: normal !important;
        word-break: break-word !important;
        line-height: 1.35 !important;
        font-family: inherit !important;
        font-size: 0.86rem !important;
    }

    /* Compactar padding interno de tarjetas y expanders para ganar espacio */
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] {
        border-radius: 10px;
        padding: 6px 10px !important;
        margin-bottom: 8px !important;
        color: var(--sb-text) !important;
    }

    section[data-testid="stSidebar"] [data-testid="stExpander"] details summary {
        padding: 0.45rem 0.5rem !important;
    }

    section[data-testid="stSidebar"] [data-testid="stExpanderDetails"] {
        padding: 0.4rem 0.35rem 0.6rem 0.35rem !important;
    }

    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] h1,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] h2,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] h3,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] label,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] .stMarkdown p,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] .stCaption,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stWidgetLabel"] p,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stCheckbox"] span,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stRadio"] label p,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stText"],
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stText"] *,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] pre,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] pre *,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] code,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] code * {
        color: var(--sb-text) !important;
        opacity: 1 !important;
        background-color: transparent !important;
        font-weight: 500 !important;
    }

    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] input,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-baseweb="select"] > div:first-child,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-baseweb="input"] > div {
        background-color: var(--sb-input-bg) !important;
        color: var(--sb-input-text) !important;
        border-color: var(--sb-input-border) !important;
    }

    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] button {
        background-color: var(--sb-btn-bg) !important;
        color: var(--sb-btn-text) !important;
        border: 1px solid var(--sb-btn-border) !important;
    }

    section[data-testid="stSidebar"] [data-testid="stTooltipHoverTarget"] svg,
    [data-testid="stSidebar"] [data-testid="stTooltipHoverTarget"] svg {
        stroke: var(--sb-text) !important;
        color: var(--sb-text) !important;
    }

    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stExpander"] summary,
    section[data-testid="stSidebar"] [class*="st-key-sb_card_"] [data-testid="stExpander"] summary p {
        color: var(--sb-text) !important;
        font-weight: 600 !important;
    }

    .st-key-sb_card_config { background-color: var(--sb-cfg-bg) !important; border: 1.5px solid var(--sb-cfg-bd) !important; }
    .st-key-sb_card_tl { background-color: var(--sb-tl-bg) !important; border: 1.5px solid var(--sb-tl-bd) !important; }
    .st-key-sb_card_bajas { background-color: var(--sb-bajas-bg) !important; border: 1.5px solid var(--sb-bajas-bd) !important; }
    .st-key-sb_card_he { background-color: var(--sb-he-bg) !important; border: 1.5px solid var(--sb-he-bd) !important; }
    .st-key-sb_card_contingencia { background-color: var(--sb-cont-bg) !important; border: 1.5px solid var(--sb-cont-bd) !important; }
    .st-key-sb_card_descansos_op { background-color: var(--sb-dop-bg) !important; border: 1.5px solid var(--sb-dop-bd) !important; }
    .st-key-sb_card_descansos_tl_bo { background-color: var(--sb-dtl-bg) !important; border: 1.5px solid var(--sb-dtl-bd) !important; }
    .st-key-sb_card_supervision { background-color: var(--sb-sup-bg) !important; border: 1.5px solid var(--sb-sup-bd) !important; }
    .st-key-sb_card_capacitacion { background-color: var(--sb-cap-bg) !important; border: 1.5px solid var(--sb-cap-bd) !important; }
    .st-key-sb_card_cambios_turno { background-color: var(--sb-tl-bg) !important; border: 1.5px solid var(--sb-tl-bd) !important; }

    /* Píldora limpia para stMultiSelect */
    [data-testid="stMultiSelect"] [data-baseweb="tag"] {
        background-color: #c84648 !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 6px !important;
        padding: 2px 8px !important;
        margin: 2px 4px 2px 0 !important;
        display: inline-flex !important;
        align-items: center !important;
        gap: 6px !important;
    }

    [data-testid="stMultiSelect"] [data-baseweb="tag"] span,
    [data-testid="stMultiSelect"] [data-baseweb="tag"] [role="button"],
    [data-testid="stMultiSelect"] [data-baseweb="tag"] svg,
    [data-testid="stMultiSelect"] [data-baseweb="tag"] svg * {
        background: transparent !important;
        color: #ffffff !important;
        fill: #ffffff !important;
        stroke: #ffffff !important;
        border: none !important;
    }

    /* ==========================================================
       ESTILOS DEL ENCABEZADO EJECUTIVO Y TÍTULO (DARK / LIGHT)
       ========================================================== */
    [data-testid="stHeading"] h1 {
        color: var(--hdr-title) !important;
        letter-spacing: -0.01em;
    }

    .st-key-hdr_resumen_ejecutivo {
        background: linear-gradient(135deg, var(--hdr-bg-start) 0%, var(--hdr-bg-end) 100%) !important;
        border: 1.5px solid var(--hdr-border) !important;
        border-radius: 12px !important;
        padding: 12px 16px !important;
        box-shadow: 0 4px 14px var(--hdr-shadow) !important;
    }

    .st-key-hdr_resumen_ejecutivo [data-testid="stMetric"] {
        background-color: var(--hdr-card-bg) !important;
        border: 1px solid var(--hdr-card-bd) !important;
        border-radius: 10px !important;
        padding: 10px 12px !important;
    }

    .st-key-hdr_resumen_ejecutivo [data-testid="stMetricLabel"],
    .st-key-hdr_resumen_ejecutivo [data-testid="stMetricLabel"] p {
        color: var(--hdr-label) !important;
        font-weight: 600 !important;
    }

    .st-key-hdr_resumen_ejecutivo [data-testid="stMetricValue"],
    .st-key-hdr_resumen_ejecutivo [data-testid="stMetricValue"] div {
        color: var(--hdr-value) !important;
        font-weight: 700 !important;
    }

    .st-key-hdr_resumen_ejecutivo [data-testid="stMetricDelta"] {
        font-weight: 600 !important;
    }
    """
    st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)

# ==============================================================================
# 11. INICIALIZACIÓN DE DATOS Y BARRA LATERAL (SIDEBAR)
# ==============================================================================
centros_por_franja, centros_por_dotacion = cargar_centros_y_dotaciones(RUTA_CENTROS)
centros_por_id_lista = cargar_lista_centros_por_id(RUTA_CENTROS)

try:
    ws, fechas, operadores, team_leaders_base, jefes_base, supervisores_base, capacitacion_base = cargar_cronograma(RUTA_CRONOGRAMA)
except Exception as e:
    st.error(f"No se pudo leer '{RUTA_CRONOGRAMA}': {e}")
    st.stop()

fecha_hoy = datetime.date.today()
fecha_min = min(fechas.keys())
fecha_max = max(fechas.keys())
fecha_inicial = min(max(fecha_hoy, fecha_min), fecha_max)

_aplicar_estilos_sidebar()

# --- Tarjeta Sidebar: Configuración general ---
with st.sidebar.container(border=True, key="sb_card_config"):
    fecha_sel = st.date_input(
        "Fecha del cronograma",
        value=fecha_inicial,
        min_value=fecha_min,
        max_value=fecha_max,
    )

    tipo_dia = "SD" if fecha_sel.weekday() >= 5 else "LV"
    col_fecha = fechas.get(fecha_sel)
    with st.expander("Opciones de visualización y sorteo", expanded=False):

        fecha_key_actual = fecha_sel.isoformat()
        if st.session_state.get("_ultima_fecha_cargada_json") != fecha_key_actual:
            st.session_state["_ultima_fecha_cargada_json"] = fecha_key_actual
            respaldo_dia = buscar_respaldo_en_json_unificado(fecha_sel)
            if respaldo_dia:
                restaurar_estado_fecha_desde_json(fecha_sel, respaldo_dia)
                if not respaldo_dia.get("cerrado_limpiamente"):
                    st.session_state["_aviso_cierre_previo_fecha"] = respaldo_dia.get("actualizado_en") or "reciente"

        if "_json_sup_restaurado" in st.session_state:
            st.session_state["txt_supervisores_excel"] = st.session_state.pop("_json_sup_restaurado")

        aviso_prev = st.session_state.pop("_aviso_cierre_previo_fecha", None)
        if aviso_prev:
            st.info(
                f"Se recuperaron automáticamente las bajas, extras y ajustes del **{fecha_sel.strftime('%d/%m/%Y')}** "
                f"desde `acumulado_tec_mensual.json` (último guardado: {aviso_prev})."
            )

        bajas_por_fecha = st.session_state.setdefault("bajas_dia_fecha", {})
        bajas_hoy = bajas_por_fecha.setdefault(str(fecha_sel), [])
        bajas_dia_completo_prev = {b["operador"] for b in bajas_hoy if b.get("hora_desde") is None}
        baja_hora_desde_prev = {}
        for b in bajas_hoy:
            if b.get("hora_desde") is not None and b.get("operador"):
                h_prev = baja_hora_desde_prev.get(b["operador"])
                h_act = int(b["hora_desde"]) % 24
                baja_hora_desde_prev[b["operador"]] = h_act if h_prev is None else min(h_prev, h_act)

        jefes_activos_hoy = construir_personal_conduccion_dia(
            jefes_base, "Jefe Operaciones", ws, col_fecha, bajas_dia_completo_prev, baja_hora_desde_prev
        )
        supervisores_activos_hoy = construir_personal_conduccion_dia(
            supervisores_base, "Supervisores", ws, col_fecha, bajas_dia_completo_prev, baja_hora_desde_prev
        )

        nombres_supervisores_hoy = [
            p["nombre"] for p in supervisores_activos_hoy if p.get("nombre")
        ]
        supervisores_auto_hoy = " / ".join(nombres_supervisores_hoy) if nombres_supervisores_hoy else "A definir"

        if st.session_state.get("ultima_fecha_sup") != str(fecha_sel):
            st.session_state["ultima_fecha_sup"] = str(fecha_sel)
            st.session_state["txt_supervisores_excel"] = supervisores_auto_hoy

        supervisores_txt = st.text_input(
            "Supervisores (para Excel)",
            key="txt_supervisores_excel",
        )

        tramos_seleccionados = st.multiselect(
            "Filtro visual de franjas",
            options=TRAMOS_FILTRO_VISUAL,
            default=TRAMOS_FILTRO_VISUAL,
        )

        solo_activos_en_tramos = st.checkbox("Ocultar '-' en tramos seleccionados", value=False)

        bloques_2h_por_fecha = st.session_state.setdefault("bloques_2h_fecha", {})
        usar_bloques_2h_hoy = st.checkbox(
            "Bloques Lores de 2 horas (Centros / Técnicos)",
            value=bloques_2h_por_fecha.get(str(fecha_sel), False),
            key=f"chk_bloques_2h_{fecha_sel}",
            help="Asigna y rota a los operadores en bloques consecutivos de 2 horas para centros y técnicos en esta fecha.",
        )
        bloques_2h_por_fecha[str(fecha_sel)] = usar_bloques_2h_hoy
        duracion_bloque_hoy = 2 if usar_bloques_2h_hoy else BLOQUE_TEC_HORAS
        usos_restantes = max(0, LIMITE_USOS_POR_CICLO - _ESTADO_LICENCIA_ACTUAL["usos_ciclo"])
        st.caption(
            f"Licencia Ciclo #{_ESTADO_LICENCIA_ACTUAL['ciclo']} | "
            f"Usos: {_ESTADO_LICENCIA_ACTUAL['usos_ciclo']}/{LIMITE_USOS_POR_CICLO} (quedan {usos_restantes})"
        )

        seeds_descanso = st.session_state.setdefault("seeds_descanso_fecha", {})
        if st.button("🎲 Re-sortear descansos / TL", key="btn_resortear_descansos"):
            seeds_descanso[str(fecha_sel)] = seeds_descanso.get(str(fecha_sel), 0) + 1
            st.rerun()
        seed_offset_hoy = seeds_descanso.get(str(fecha_sel), 0)

# --- 2da Tarjeta Sidebar (Placeholder): Cambios manuales unificados ---
slot_sb_card_cambios_unificados = st.sidebar.empty()

# --- 4ta Tarjeta Sidebar: Horas Extras ---
with st.sidebar.container(border=True, key="sb_card_he"):
    extras_por_fecha = st.session_state.setdefault("horas_extras_fecha", {})
    extras_hoy = extras_por_fecha.setdefault(str(fecha_sel), [])
    with st.expander(
        f"Horas Extras ({len(extras_hoy)})" if extras_hoy else "Horas Extras (Cobertura Centros)",
        expanded=bool(extras_hoy),
    ):

        nombres_unicos_ops_he = sorted({op["nombre"] for op in operadores if not _es_emanuel_santillan_tl(op["nombre"])})
        if nombres_unicos_ops_he:
            op_he_nombre = st.selectbox(
                "Operador con horas extras",
                options=nombres_unicos_ops_he,
                key="sb_op_he",
            )
            franja_he_sel = st.selectbox(
                "Franja de horas extras",
                options=[t[0] for t in TRAMOS_VISUALES] + ["Personalizado"],
                index=4,
                key="sb_franja_he",
            )
            if franja_he_sel == "Personalizado":
                h_ini_he = st.number_input("Hora inicio HE", min_value=0, max_value=23, value=20, key="num_h_ini_he")
                h_fin_he = st.number_input("Hora fin HE", min_value=0, max_value=23, value=23, key="num_h_fin_he")
                horas_he_lista = horas_de_turno(int(h_ini_he), int(h_fin_he))
            else:
                horas_he_lista = dict(TRAMOS_VISUALES)[franja_he_sel]

            if st.button("➕ Agregar horas extras", key="btn_add_he"):
                extras_hoy.append({
                    "operador": op_he_nombre,
                    "horas": horas_he_lista,
                })

            if extras_hoy:
                st.caption(f"Horas extras activas hoy: **{len(extras_hoy)}**")
                for idx_he, he_item in enumerate(list(extras_hoy)):
                    hs_fmt = ", ".join(f"{h:02d}-{(h+1)%24:02d}h" for h in he_item["horas"])
                    c_he1, c_he2 = st.columns([5, 1])
                    c_he1.text(f"• {he_item['operador']} ({hs_fmt})")
                    if c_he2.button("✕", key=f"del_he_{fecha_sel}_{idx_he}", help="Quitar esta HE"):
                        extras_hoy.pop(idx_he)
                        st.rerun()


    def _aplicar_cambios_turno_fecha(
        activos_por_clave,
        operadores_bo_por_clave,
        cambios_hoy,
        baja_hora_desde_op=None,
        bajas_dia_completo=None,
    ):
        baja_hora_desde_op = baja_hora_desde_op or {}
        bajas_dia_completo = bajas_dia_completo or set()

        def _set_horario_operador(nombre_op, nuevo_horario_txt, horas_extra_set=None):
            clave = _normalizar_nombre_mayus(nombre_op)
            if not clave or nombre_op in bajas_dia_completo:
                return

            txt_limpio = str(nuevo_horario_txt or "").strip()
            if not txt_limpio:
                return

            if txt_limpio.upper() in (CODIGOS_NO_DISPONIBLES - {None, ""}):
                activos_por_clave.pop(clave, None)
                operadores_bo_por_clave.pop(clave, None)
                return

            if es_bo_codigo(txt_limpio):
                rango_bo = parse_rango_horas(txt_limpio)
                horas_bo = set(horas_de_turno(*rango_bo)) if rango_bo else set()
                activos_por_clave.pop(clave, None)
                operadores_bo_por_clave[clave] = {
                    "nombre": nombre_op,
                    "horario": txt_limpio,
                    "horas_bo": horas_bo,
                    "horas_descanso": set(),
                    "es_autoprocesos": False,
                }
                return

            rango = parse_rango_horas(txt_limpio)
            if not rango:
                return

            ini_h, fin_h = rango
            horas_base = horas_de_turno(ini_h, fin_h)
            mitad_h = hora_mitad_turno(ini_h, fin_h)
            h_he = set(horas_extra_set or set())
            horas_tot = list(horas_base) + [h for h in sorted(h_he) if h not in horas_base]

            h_corte = baja_hora_desde_op.get(nombre_op)
            horario_fmt = txt_limpio
            if h_corte is not None:
                horas_base = _filtrar_horas_antes_de_corte(horas_base, h_corte, ini_h, fin_h)
                horas_tot = _filtrar_horas_antes_de_corte(horas_tot, h_corte, ini_h, fin_h)
                h_he = set(_filtrar_horas_antes_de_corte(sorted(h_he), h_corte))
                if not horas_tot:
                    activos_por_clave.pop(clave, None)
                    return
                horario_fmt = f"{horario_fmt} (Baja {h_corte:02d}:00)"

            if h_he:
                horario_fmt = f"{horario_fmt} + HE"

            operadores_bo_por_clave.pop(clave, None)
            sede_chg = resolver_sede_dia(txt_limpio, "")
            activos_por_clave[clave] = {
                "nombre": nombre_op,
                "horario": horario_fmt,
                "sede": sede_chg,
                "ini_h": ini_h,
                "fin_h": fin_h,
                "mitad_h": mitad_h,
                "horas_turno_orig": list(horas_base),
                "horas_turno_base": horas_base,
                "horas_extra": h_he,
                "horas_turno": horas_tot,
                "es_autoprocesos": False,
                "centro_h": 0,
                "tec_h": 0,
                "extra_h": 0,
                "descanso_h": 0,
                "descanso_hora": None,
                "franja_tecnicos": None,
                "por_hora": {},
            }

        for chg in cambios_hoy or []:
            op_a = chg.get("op_a")
            op_b = chg.get("op_b")
            modo = chg.get("modo", "intercambiar")

            if modo == "intercambiar" and op_a and op_b:
                ca = _normalizar_nombre_mayus(op_a)
                cb = _normalizar_nombre_mayus(op_b)
                obj_a = activos_por_clave.get(ca)
                obj_b = activos_por_clave.get(cb)

                hor_a = chg.get("horario_a") or (obj_a["horario"].replace(" + HE", "") if obj_a else "")
                hor_b = chg.get("horario_b") or (obj_b["horario"].replace(" + HE", "") if obj_b else "")
                he_a = obj_a.get("horas_extra", set()) if obj_a else set()
                he_b = obj_b.get("horas_extra", set()) if obj_b else set()

                if hor_b:
                    _set_horario_operador(op_a, hor_b, he_a)
                if hor_a:
                    _set_horario_operador(op_b, hor_a, he_b)

            elif modo == "asignar_individual":
                if op_a and chg.get("horario_a"):
                    he_a = activos_por_clave.get(_normalizar_nombre_mayus(op_a), {}).get("horas_extra", set())
                    _set_horario_operador(op_a, chg["horario_a"], he_a)
                if op_b and chg.get("horario_b"):
                    he_b = activos_por_clave.get(_normalizar_nombre_mayus(op_b), {}).get("horas_extra", set())
                    _set_horario_operador(op_b, chg["horario_b"], he_b)

# --- Tarjeta Sidebar: Cambios de turno entre compañeros ---
with st.sidebar.container(border=True, key="sb_card_cambios_turno"):
    cambios_turno_por_fecha = st.session_state.setdefault("cambios_turno_fecha", {})
    cambios_turno_hoy = cambios_turno_por_fecha.setdefault(str(fecha_sel), [])
    with st.expander(
        f"Cambios de turno ({len(cambios_turno_hoy)})" if cambios_turno_hoy else "Cambios de turno entre compañeros",
        expanded=bool(cambios_turno_hoy),
    ):

        nombres_ops_cambio = sorted({
            op["nombre"] for op in operadores
            if op.get("nombre") and not _es_emanuel_santillan_tl(op["nombre"])
        })
        horarios_comunes_turno = [
            "08 a 17", "11 a 20", "14 a 23", "08 a 20", "11 a 23", "23 a 08"
        ]

        def _formatear_horario_fijo(h_txt, rango_tupla=None):
            if rango_tupla:
                return f"{rango_tupla[0]:02d} a {rango_tupla[1]:02d}"
            s = str(h_txt or "").strip()
            if not s:
                return "08 a 17"
            if s.upper() in (CODIGOS_NO_DISPONIBLES - {None, ""}):
                return s.upper()
            r_p = parse_rango_horas(s)
            if r_p:
                return f"{r_p[0]:02d} a {r_p[1]:02d}"
            return s

        def _horario_fijo_cronograma(nom_p):
            for r_op in operadores:
                if r_op["nombre"] == nom_p:
                    r_base = parse_rango_horas(r_op.get("horario_base", ""))
                    return _formatear_horario_fijo(r_op.get("horario_base", ""), r_base)
            return "08 a 17"

        def _horario_base_fecha(nom_p, fecha_ref, considerar_cambios_previos=False):
            col_f = fechas.get(fecha_ref) if isinstance(fechas, dict) else None
            horario_actual = _horario_fijo_cronograma(nom_p)

            for r_op in operadores:
                if r_op["nombre"] == nom_p:
                    v_d = ws.cell(r_op["fila"], col_f).value if col_f else None
                    c_d = str(v_d).strip() if v_d is not None else ""
                    r_u, h_txt = _resolver_horario_y_rango_dia(
                        c_d, r_op["horario_base"], fallback_rango=None, fallback_texto=c_d or r_op["horario_base"]
                    )
                    horario_actual = _formatear_horario_fijo(h_txt or r_op["horario_base"], r_u)
                    break

            if considerar_cambios_previos:
                clave_p = _normalizar_nombre_mayus(nom_p)
                for chg_prev in cambios_turno_por_fecha.get(str(fecha_ref), []):
                    modo_p = chg_prev.get("modo", "intercambiar")
                    op_a_p = chg_prev.get("op_a")
                    op_b_p = chg_prev.get("op_b")
                    if modo_p == "intercambiar":
                        if op_a_p and _normalizar_nombre_mayus(op_a_p) == clave_p and chg_prev.get("horario_b"):
                            horario_actual = _formatear_horario_fijo(chg_prev["horario_b"])
                        elif op_b_p and _normalizar_nombre_mayus(op_b_p) == clave_p and chg_prev.get("horario_a"):
                            horario_actual = _formatear_horario_fijo(chg_prev["horario_a"])
                    else:
                        if op_a_p and _normalizar_nombre_mayus(op_a_p) == clave_p and chg_prev.get("horario_a"):
                            horario_actual = _formatear_horario_fijo(chg_prev["horario_a"])
                        if op_b_p and _normalizar_nombre_mayus(op_b_p) == clave_p and chg_prev.get("horario_b"):
                            horario_actual = _formatear_horario_fijo(chg_prev["horario_b"])

            return horario_actual

        def _franja_que_cubre_hoy(nom_reemplazado, fecha_ref):
            return _horario_base_fecha(nom_reemplazado, fecha_ref, considerar_cambios_previos=True)

        def _selector_o_texto_horario(label_txt, valor_defecto, key_base, extra_opciones=None):
            opciones_base = list(horarios_comunes_turno)
            for op_ex in (extra_opciones or []):
                if op_ex and op_ex not in opciones_base:
                    opciones_base.append(op_ex)
            if valor_defecto and valor_defecto not in opciones_base:
                opciones_base.insert(0, valor_defecto)

            sel_key = f"{key_base}_sel"
            custom_key = f"{key_base}_custom"
            prev_def_key = f"{key_base}_last_def"

            if st.session_state.get(prev_def_key) != valor_defecto:
                st.session_state[prev_def_key] = valor_defecto
                if valor_defecto in opciones_base:
                    st.session_state[sel_key] = valor_defecto
                else:
                    st.session_state[sel_key] = "Otro horario..."
                    st.session_state[custom_key] = valor_defecto

            opciones_ui = opciones_base + ["Otro horario..."]
            idx_def = opciones_ui.index(valor_defecto) if valor_defecto in opciones_ui else 0
            if sel_key not in st.session_state or st.session_state[sel_key] not in opciones_ui:
                st.session_state[sel_key] = opciones_ui[idx_def]

            elegido_ui = st.selectbox(
                label_txt,
                options=opciones_ui,
                key=sel_key,
            )
            if elegido_ui == "Otro horario...":
                return st.text_input(
                    f"{label_txt} (especificar)",
                    value=st.session_state.get(custom_key, valor_defecto),
                    key=custom_key,
                ).strip()
            return elegido_ui.strip()

        def _es_bo_vigente_fecha(nom_p, fecha_ref):
            hor_vig = _horario_base_fecha(nom_p, fecha_ref, considerar_cambios_previos=True)
            return es_bo_codigo(hor_vig)

        def _sede_operador_fecha(nom_p, fecha_ref):
            col_f = fechas.get(fecha_ref) if isinstance(fechas, dict) else None
            for r_op in operadores:
                if r_op["nombre"] == nom_p:
                    v_d = ws.cell(r_op["fila"], col_f).value if col_f else None
                    c_d = str(v_d).strip().upper() if v_d is not None else ""
                    base_u = str(r_op.get("horario_base") or "").strip().upper()
                    tokens_d = set(re.split(r"[^A-Z0-9]+", c_d))
                    tokens_b = set(re.split(r"[^A-Z0-9]+", base_u))
                    if "T" in tokens_d or "TESLA" in c_d or "T" in tokens_b:
                        return "Sede TESLA (T)"
                    if "H" in tokens_d or "HIT" in c_d or "H" in tokens_b:
                        return "Sede HIT (H)"
                    break
            return ""

        def _estado_operador_fecha(nom_p, fecha_ref):
            hor_vig = _horario_base_fecha(nom_p, fecha_ref, considerar_cambios_previos=True)
            cod_up = str(hor_vig or "").strip().upper()
            sede_txt = _sede_operador_fecha(nom_p, fecha_ref)
            sufijo_sede = f" — {sede_txt}" if sede_txt else ""

            if cod_up in {"F", "FRANCO"}:
                return f"Franco (F){sufijo_sede}", hor_vig
            if cod_up == "FAV":
                return f"Franco Antes Vacaciones (FAV){sufijo_sede}", hor_vig
            if cod_up in {"F/INH", "FINH"}:
                return f"Franco / Inhabilitado (F/INH){sufijo_sede}", hor_vig
            if cod_up in {"V", "VAC", "VACACIONES"}:
                return f"Vacaciones ({cod_up}){sufijo_sede}", hor_vig
            if cod_up == "LE":
                return f"Licencia Especial (LE){sufijo_sede}", hor_vig
            if cod_up == "AUS":
                return f"Ausente (AUS){sufijo_sede}", hor_vig
            if cod_up == "MUD":
                return f"Mudanza (MUD){sufijo_sede}", hor_vig
            if cod_up == "REC":
                return f"Reconocimiento (REC){sufijo_sede}", hor_vig
            if cod_up == "INH":
                return f"Inhabilitado (INH){sufijo_sede}", hor_vig
            if cod_up in {"SUSP", "SUSPENSION", "SUSPENSIÓN", "LIC", "LICENCIA", "ENF", "ENFERMEDAD"}:
                return f"No trabaja ({cod_up}){sufijo_sede}", hor_vig
            if cod_up == "HO":
                return f"Home Office (HO){sufijo_sede}", hor_vig
            if cod_up == "N":
                return f"Turno Noche (N){sufijo_sede}", hor_vig
            if es_bo_codigo(cod_up):
                return f"Trabaja Back Office ({hor_vig}){sufijo_sede}", hor_vig
            if parse_rango_horas(hor_vig):
                return f"Trabaja ({hor_vig}){sufijo_sede}", hor_vig
            if cod_up:
                return f"Estado: {hor_vig}{sufijo_sede}", hor_vig
            return f"Sin dato en cronograma{sufijo_sede}", hor_vig

        def _descanso_entre_turnos_horas(hor_dia_1, hor_dia_2):
            r1 = parse_rango_horas(hor_dia_1)
            r2 = parse_rango_horas(hor_dia_2)
            if not r1 or not r2:
                return None
            ini1, fin1 = r1
            ini2, fin2 = r2
            dur1 = (fin1 - ini1) % 24 or 24
            fin1_abs = ini1 + dur1
            ini2_abs = 24 + ini2
            return ini2_abs - fin1_abs

        def _validar_cambio_guardia(nom_op, fecha_obj, nuevo_horario):
            alertas = []
            r_nuevo = parse_rango_horas(nuevo_horario)
            if not r_nuevo:
                return alertas

            f_ayer = fecha_obj - datetime.timedelta(days=1)
            if f_ayer >= fecha_min:
                hor_ayer = _horario_base_fecha(nom_op, f_ayer, considerar_cambios_previos=True)
                desc_prev = _descanso_entre_turnos_horas(hor_ayer, nuevo_horario)
                if desc_prev is not None and desc_prev < 12:
                    alertas.append(
                        f"⚠️ {nom_op}: solo tendría **{desc_prev} hs** de descanso desde el turno del {f_ayer.strftime('%d/%m')} ({hor_ayer}) al nuevo turno ({nuevo_horario}) [mínimo 12 hs]."
                    )

            f_manana = fecha_obj + datetime.timedelta(days=1)
            if f_manana <= fecha_max:
                hor_manana = _horario_base_fecha(nom_op, f_manana, considerar_cambios_previos=True)
                desc_next = _descanso_entre_turnos_horas(nuevo_horario, hor_manana)
                if desc_next is not None and desc_next < 12:
                    alertas.append(
                        f"⚠️ {nom_op}: solo tendría **{desc_next} hs** de descanso entre ({nuevo_horario}) y su turno del {f_manana.strftime('%d/%m')} ({hor_manana}) [mínimo 12 hs]."
                    )

            horas_nuevas = duracion_turno(*r_nuevo)
            if horas_nuevas > 12:
                alertas.append(
                    f"⚠️ {nom_op}: la jornada asignada ({nuevo_horario}) suma **{horas_nuevas} hs** en el día (supera el tope de 12 hs)."
                )

            # Validación cruzada con Bajas y Horas Extras en la fecha evaluada
            bajas_f = bajas_por_fecha.get(str(fecha_obj), [])
            for b_chk in bajas_f:
                if b_chk.get("operador") == nom_op:
                    h_d_chk = b_chk.get("hora_desde")
                    txt_b = "todo el día" if h_d_chk is None else f"desde las {int(h_d_chk):02d}:00 hs"
                    alertas.append(
                        f"⚠️ {nom_op}: tiene registrada una **Baja ({b_chk.get('motivo', 'Baja')})** {txt_b} el {fecha_obj.strftime('%d/%m')}."
                    )

            extras_f = extras_por_fecha.get(str(fecha_obj), [])
            horas_nuevo_set = set(horas_de_turno(*r_nuevo))
            for he_chk in extras_f:
                if he_chk.get("operador") == nom_op:
                    solapadas = sorted(horas_nuevo_set.intersection(int(x) % 24 for x in he_chk.get("horas", [])))
                    if solapadas:
                        hs_sol_txt = ", ".join(f"{h:02d}-{(h+1)%24:02d}h" for h in solapadas)
                        alertas.append(
                            f"⚠️ {nom_op}: el nuevo turno se superpone con **Horas Extras** cargadas ({hs_sol_txt})."
                        )

            return alertas

        def _registrar_auditoria_cambio(fecha_obj, tipo_accion, op_a, op_b, hor_a, hor_b, detalle=""):
            try:
                ruta_log = _obtener_base_dir() / "auditoria_cambios_guardia.csv"
                existe = ruta_log.exists()
                import csv
                with open(ruta_log, "a", newline="", encoding="utf-8-sig") as f_csv:
                    writer = csv.writer(f_csv, delimiter=";")
                    if not existe:
                        writer.writerow([
                            "timestamp", "fecha_grilla", "tipo_cambio",
                            "operador_a", "turno_a", "operador_b", "turno_b", "detalle"
                        ])
                    writer.writerow([
                        datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        str(fecha_obj),
                        tipo_accion,
                        op_a,
                        hor_a,
                        op_b,
                        hor_b,
                        detalle,
                    ])
            except Exception:
                pass

        def _candidatos_aptos_reemplazo(fecha_obj, horario_a_cubrir, excluir_op, es_bo_req):
            aptos = []
            for nom_cand in nombres_ops_cambio:
                if nom_cand == excluir_op:
                    continue
                if _es_bo_vigente_fecha(nom_cand, fecha_obj) != es_bo_req:
                    continue
                hor_cand = _horario_base_fecha(nom_cand, fecha_obj, considerar_cambios_previos=True)
                if str(hor_cand or "").strip().upper() not in {"F", "FRANCO"}:
                    continue
                if _validar_cambio_guardia(nom_cand, fecha_obj, horario_a_cubrir):
                    continue
                aptos.append(nom_cand)
            acum_cache = obtener_acumulado_mes_hasta_fecha(fecha_obj)
            return sorted(aptos, key=lambda n: (acum_cache.get(n, 0), n))

        if len(nombres_ops_cambio) >= 2:
            modo_cambio_ui = st.radio(
                "Tipo de cambio",
                options=[
                    "Cubrir mismo día (compañeros distintos turnos)",
                    "Cambio de guardia (devuelve distinto día)",
                ],
                key="rb_modo_cambio_turno",
            )

            if modo_cambio_ui == "Cubrir mismo día (compañeros distintos turnos)":
                op_a_chg = st.selectbox(
                    "Operador que cubre / interviene hoy (Operador A)",
                    options=nombres_ops_cambio,
                    key="sb_chg_mismo_dia_a",
                )
                op_a_es_bo = _es_bo_vigente_fecha(op_a_chg, fecha_sel)
                cands_b = [
                    n for n in nombres_ops_cambio
                    if n != op_a_chg and (_es_bo_vigente_fecha(n, fecha_sel) == op_a_es_bo)
                ]
                if not cands_b:
                    st.warning(
                        "Los operadores de Back Office solo cambian entre sí y no hay otro compañero disponible hoy."
                    )
                    cands_b = [n for n in nombres_ops_cambio if n != op_a_chg]

                op_b_chg = st.selectbox(
                    "Compañero con distinto turno hoy (Compañero B)",
                    options=cands_b,
                    key="sb_chg_mismo_dia_b",
                )

                hor_fijo_a = _horario_fijo_cronograma(op_a_chg)
                hor_fijo_b = _horario_fijo_cronograma(op_b_chg)
                hor_vig_a = _horario_base_fecha(op_a_chg, fecha_sel, considerar_cambios_previos=True)
                hor_vig_b = _horario_base_fecha(op_b_chg, fecha_sel, considerar_cambios_previos=True)
                estado_a_hoy, _ = _estado_operador_fecha(op_a_chg, fecha_sel)
                estado_b_hoy, _ = _estado_operador_fecha(op_b_chg, fecha_sel)

                st.caption(
                    f"Cronograma fijo — {op_a_chg}: **{hor_fijo_a}** | {op_b_chg}: **{hor_fijo_b}**"
                )
                st.info(
                    f"**Estado hoy ({fecha_sel.strftime('%d/%m/%Y')}):**\n\n"
                    f"• **{op_a_chg}** (Operador A): **{estado_a_hoy}**\n\n"
                    f"• **{op_b_chg}** (Compañero B): **{estado_b_hoy}**"
                )

                # Por defecto, al cubrir entre compañeros distintos turnos, se autocompleta con el turno del otro compañero
                hor_def_a = hor_vig_b if hor_vig_b != hor_vig_a else hor_fijo_b
                hor_def_b = hor_vig_a if hor_vig_a != hor_vig_b else hor_fijo_a

                hor_a_chg = _selector_o_texto_horario(
                    f"Franja/horario que cumplirá {op_a_chg} hoy",
                    valor_defecto=hor_def_a,
                    key_base="chg_md_hor_a",
                    extra_opciones=[hor_fijo_a, hor_fijo_b, hor_vig_a, hor_vig_b],
                )
                hor_b_chg = _selector_o_texto_horario(
                    f"Franja/horario que cumplirá {op_b_chg} hoy",
                    valor_defecto=hor_def_b,
                    key_base="chg_md_hor_b",
                    extra_opciones=[hor_fijo_a, hor_fijo_b, hor_vig_a, hor_vig_b],
                )

                alertas_md = (
                    _validar_cambio_guardia(op_a_chg, fecha_sel, hor_a_chg)
                    + _validar_cambio_guardia(op_b_chg, fecha_sel, hor_b_chg)
                )
                for al_txt in alertas_md:
                    st.warning(al_txt)

                if st.button("Guardar cambio mismo día", key="btn_guardar_cambio_turno"):
                    cambios_turno_hoy.append({
                        "modo": "asignar_individual",
                        "op_a": op_a_chg,
                        "op_b": op_b_chg,
                        "horario_a": hor_a_chg,
                        "horario_b": hor_b_chg,
                    })
                    _registrar_auditoria_cambio(
                        fecha_sel,
                        "Cubrir mismo día",
                        op_a_chg,
                        op_b_chg,
                        hor_a_chg,
                        hor_b_chg,
                        detalle="Validado en sidebar",
                    )
                    st.rerun()

            else:
                op_cubre_hoy = st.selectbox(
                    "Operador que cubre guardia hoy",
                    options=nombres_ops_cambio,
                    key="sb_chg_guardia_cubre",
                )
                op_cubre_es_bo = _es_bo_vigente_fecha(op_cubre_hoy, fecha_sel)
                cands_reemplazado = [
                    n for n in nombres_ops_cambio
                    if n != op_cubre_hoy and (_es_bo_vigente_fecha(n, fecha_sel) == op_cubre_es_bo)
                ]
                if not cands_reemplazado:
                    st.warning(
                        "Los operadores de Back Office solo cambian entre sí y no hay otro compañero disponible hoy."
                    )
                    cands_reemplazado = [n for n in nombres_ops_cambio if n != op_cubre_hoy]

                op_reemplazado = st.selectbox(
                    "Compañero reemplazado hoy / que devuelve otro día",
                    options=cands_reemplazado,
                    key="sb_chg_guardia_reemplazado",
                )

                hor_fijo_cubre = _horario_fijo_cronograma(op_cubre_hoy)
                hor_fijo_reemp = _horario_fijo_cronograma(op_reemplazado)
                estado_cubre_hoy, _ = _estado_operador_fecha(op_cubre_hoy, fecha_sel)
                estado_reemp_hoy, hor_vig_reemp = _estado_operador_fecha(op_reemplazado, fecha_sel)
                franja_auto_hoy = (
                    hor_vig_reemp if parse_rango_horas(hor_vig_reemp) else hor_fijo_reemp
                )

                st.caption(
                    f"Cronograma fijo — {op_cubre_hoy}: **{hor_fijo_cubre}** | {op_reemplazado}: **{hor_fijo_reemp}**"
                )
                st.info(
                    f"**Estado hoy ({fecha_sel.strftime('%d/%m/%Y')}):**\n\n"
                    f"• **{op_cubre_hoy}** (cubre): **{estado_cubre_hoy}**\n\n"
                    f"• **{op_reemplazado}** (reemplazado): **{estado_reemp_hoy}**\n\n"
                    f"• Franja a cubrir detectada: **{franja_auto_hoy}**"
                )

                hor_cubre_hoy_nuevo = _selector_o_texto_horario(
                    f"Franja que toma {op_cubre_hoy} hoy",
                    valor_defecto=franja_auto_hoy,
                    key_base="chg_guardia_hor_hoy",
                    extra_opciones=[hor_fijo_cubre, hor_fijo_reemp, franja_auto_hoy],
                )
                hor_reemplazado_hoy = "F"

                fecha_dev_sel = st.date_input(
                    "Fecha de devolución (distinto día)",
                    value=min(fecha_sel + datetime.timedelta(days=1), fecha_max),
                    min_value=fecha_min,
                    max_value=fecha_max,
                    key="date_chg_guardia_devolucion",
                )

                franja_auto_dev = _franja_que_cubre_hoy(op_reemplazado, fecha_dev_sel)
                hor_dev_asignado = _selector_o_texto_horario(
                    f"Franja/código que cumple {op_reemplazado} al devolver el {fecha_dev_sel.strftime('%d/%m/%Y')}",
                    valor_defecto=franja_auto_dev,
                    key_base="chg_guardia_hor_dev",
                    extra_opciones=[hor_fijo_reemp, hor_fijo_cubre, franja_auto_dev],
                )

                aptos_hoy = _candidatos_aptos_reemplazo(
                    fecha_sel, franja_auto_hoy, op_reemplazado, _es_bo_vigente_fecha(op_reemplazado, fecha_sel)
                )
                if aptos_hoy:
                    st.caption(
                        f"✅ Candidatos de franco aptos hoy (≥12h descanso, ordenados por menor TEC): "
                        f"{', '.join(aptos_hoy[:6])}"
                    )

                alertas_gd = _validar_cambio_guardia(op_cubre_hoy, fecha_sel, hor_cubre_hoy_nuevo)
                if hor_dev_asignado:
                    alertas_gd += _validar_cambio_guardia(op_reemplazado, fecha_dev_sel, hor_dev_asignado)
                for al_txt in alertas_gd:
                    st.warning(al_txt)

                if st.button("Guardar cambio de guardia", key="btn_guardar_cambio_turno"):
                    cambios_turno_hoy.append({
                        "modo": "asignar_individual",
                        "op_a": op_cubre_hoy,
                        "op_b": op_reemplazado,
                        "horario_a": hor_cubre_hoy_nuevo,
                        "horario_b": hor_reemplazado_hoy,
                    })
                    _registrar_auditoria_cambio(
                        fecha_sel,
                        "Cambio de guardia",
                        op_cubre_hoy,
                        op_reemplazado,
                        hor_cubre_hoy_nuevo,
                        hor_reemplazado_hoy,
                        detalle=f"Devolución el {fecha_dev_sel}: {hor_dev_asignado}",
                    )
                    if hor_dev_asignado:
                        lista_dev = cambios_turno_por_fecha.setdefault(str(fecha_dev_sel), [])
                        lista_dev.append({
                            "modo": "asignar_individual",
                            "op_a": op_reemplazado,
                            "op_b": "",
                            "horario_a": hor_dev_asignado,
                            "horario_b": "",
                            "es_devolucion_de": op_cubre_hoy,
                        })
                    st.rerun()

            if cambios_turno_hoy:
                st.caption(f"Cambios de turno activos hoy: **{len(cambios_turno_hoy)}**")
                for idx_ch, item_ch in enumerate(list(cambios_turno_hoy)):
                    if item_ch.get("modo") == "intercambiar":
                        txt_ch = (
                            f"• {item_ch['op_a']} ({item_ch.get('horario_a','')}) <-> "
                            f"{item_ch['op_b']} ({item_ch.get('horario_b','')})"
                        )
                    else:
                        partes_p = []
                        if item_ch.get("horario_a"):
                            partes_p.append(f"{item_ch['op_a']} -> {item_ch['horario_a']}")
                        if item_ch.get("horario_b"):
                            partes_p.append(f"{item_ch['op_b']} -> {item_ch['horario_b']}")
                        txt_ch = ("• " + " | ".join(partes_p)) if partes_p else "• Cambio registrado"
                    c_ch1, c_ch2 = st.columns([5, 1])
                    c_ch1.text(txt_ch)
                    if c_ch2.button("✕", key=f"del_chg_{fecha_sel}_{idx_ch}", help="Quitar este cambio"):
                        cambios_turno_hoy.pop(idx_ch)
                        st.rerun()


# --- 5ta Tarjeta Sidebar: Bajas del día ---
with st.sidebar.container(border=True, key="sb_card_bajas"):
    with st.expander(
        f"Bajas del día ({len(bajas_hoy)})" if bajas_hoy else "Bajas del día (Enfermedad / Suspensión)",
        expanded=bool(bajas_hoy),
    ):

        nombres_tl_prev = sorted({tl["nombre"] for tl in team_leaders_base if tl["nombre"]})
        todos_nombres_cronograma = sorted({
            *[op["nombre"] for op in operadores],
            *nombres_tl_prev,
            *[j["nombre"] for j in jefes_base if j["nombre"]],
            *[s["nombre"] for s in supervisores_base if s["nombre"]],
            *[c["nombre"] for c in capacitacion_base if c["nombre"]],
        })
        if todos_nombres_cronograma:
            op_baja_nombre = st.selectbox(
                "Operador / TL / Sup. a dar de baja",
                options=todos_nombres_cronograma,
                key="sb_op_baja",
            )
            motivo_baja = st.selectbox(
                "Motivo de baja",
                options=["Enfermedad", "Suspensión", "Licencia / Baja"],
                key="sb_motivo_baja",
            )
            modo_baja_sel = st.radio(
                "Alcance de la baja",
                options=["Todo el día", "A partir de una hora"],
                horizontal=True,
                key="rb_modo_baja",
            )
            hora_corte_baja = None
            if modo_baja_sel == "A partir de una hora":
                hora_corte_baja = int(
                    st.selectbox(
                        "Se retira a partir de las",
                        options=list(range(0, 24)),
                        index=12,
                        format_func=lambda h: f"{h:02d}:00 hs",
                        key="sb_hora_corte_baja",
                    )
                )

            if st.button("⛔ Dar de baja hoy", key="btn_add_baja"):
                bajas_hoy[:] = [b for b in bajas_hoy if b["operador"] != op_baja_nombre]
                bajas_hoy.append({
                    "operador": op_baja_nombre,
                    "motivo": motivo_baja,
                    "hora_desde": hora_corte_baja,
                })

            if bajas_hoy:
                st.caption(f"Bajas activas hoy: **{len(bajas_hoy)}**")
                for idx_b, b_item in enumerate(list(bajas_hoy)):
                    h_d = b_item.get("hora_desde")
                    txt_alcance = f"desde {int(h_d):02d}:00 hs" if h_d is not None else "todo el día"
                    c_bj1, c_bj2 = st.columns([5, 1])
                    c_bj1.text(f"• {b_item['operador']} ({b_item['motivo']} — {txt_alcance})")
                    if c_bj2.button("✕", key=f"del_baja_{fecha_sel}_{idx_b}", help="Quitar esta baja"):
                        bajas_hoy.pop(idx_b)
                        st.rerun()

# --- Tarjeta Sidebar: Team Leaders ---
with st.sidebar.container(border=True, key="sb_card_tl"):
    prio_tl_por_fecha = st.session_state.setdefault("prioritario_tl_fecha", {})
    prio_tl_hoy = prio_tl_por_fecha.setdefault(str(fecha_sel), {})
    with st.expander(
        "Team Leaders (Referente 8-15 y 15-23 hs)",
        expanded=bool(prio_tl_hoy),
    ):

        nombres_tl_base = sorted({tl["nombre"] for tl in team_leaders_base if tl["nombre"]})
        ref_fijo_1_sel = st.selectbox(
            "Referente 8 a 15 hs (fijo aleatorio si es 'Auto')",
            options=["Auto"] + nombres_tl_base,
            key="sb_ref_tl_1",
        )
        ref_fijo_2_sel = st.selectbox(
            "Referente 15 a 23 hs (fijo automático si es 'Auto')",
            options=["Auto"] + nombres_tl_base,
            key="sb_ref_tl_2",
        )
        ref_fijo_1_val = None if ref_fijo_1_sel == "Auto" else ref_fijo_1_sel
        ref_fijo_2_val = None if ref_fijo_2_sel == "Auto" else ref_fijo_2_sel

        prio_tl_por_fecha = st.session_state.setdefault("prioritario_tl_fecha", {})
        prio_tl_hoy = prio_tl_por_fecha.setdefault(str(fecha_sel), {})

        modo_prio_tl = st.radio(
            "PRIORITARIO (bloques 2-3 hs / rotación)",
            options=["Automático (bloques 2-3 hs Op/Cal + Autoprocesos)", "Forzar en hora"],
            key="rb_modo_prio_tl",
        )
        if modo_prio_tl == "Forzar en hora" and nombres_tl_base:
            hora_prio_tl = st.selectbox(
                "Hora PRIORITARIO",
                options=list(range(24)),
                format_func=formato_franja_hora,
                key="sb_hora_prio_tl",
            )
            tl_prio_sel = st.selectbox(
                "Asignado para PRIORITARIO",
                options=["Sin asignar", "Florencia Perez"] + nombres_tl_base,
                key="sb_tl_prio",
            )
            if st.button("Guardar PRIORITARIO", key="btn_guardar_prio_tl"):
                prio_tl_hoy[int(hora_prio_tl)] = "__NINGUNO__" if tl_prio_sel == "Sin asignar" else tl_prio_sel
            if prio_tl_hoy:
                if st.button("Limpiar overrides PRIORITARIO", key="btn_limpiar_prio_tl"):
                    prio_tl_hoy.clear()

# --- Tarjeta Sidebar: Contingencia de Centros ---
with st.sidebar.container(border=True, key="sb_card_contingencia"):
    with st.expander("Contingencia: Centros por franja", expanded=bool(st.session_state.get("contingencias_centros_fecha", {}).get(str(fecha_sel)))):

        contingencias_por_fecha = st.session_state.setdefault("contingencias_centros_fecha", {})
        raw_cont_hoy = contingencias_por_fecha.get(str(fecha_sel), {})
        contingencias_hoy = {int(k): v for k, v in raw_cont_hoy.items()}
        contingencias_por_fecha[str(fecha_sel)] = contingencias_hoy
        bloques_col_a_b = cargar_bloques_col_a_b(RUTA_CENTROS, centros_por_dotacion)

        if bloques_col_a_b:
            modo_cont = st.radio(
                "Aplicar contingencia a",
                options=["Franja horaria", "Hora puntual"],
                horizontal=True,
                key="rb_modo_contingencia",
            )
            if modo_cont == "Franja horaria":
                franja_cont_sel = st.selectbox(
                    "Franja de contingencia",
                    options=TRAMOS_FILTRO_VISUAL,
                    key="sb_franja_contingencia",
                )
                horas_cont_aplicar = dict(TRAMOS_VISUALES)[franja_cont_sel]
            else:
                hora_cont_sel = st.selectbox(
                    "Hora de contingencia",
                    options=list(range(24)),
                    format_func=formato_franja_hora,
                    key="sb_hora_contingencia",
                )
                horas_cont_aplicar = [int(hora_cont_sel)]

            col_a_opciones = list(bloques_col_a_b.keys())
            col_a_sel = st.selectbox(
                "Columna A (Turno unificado LV / SD)",
                options=col_a_opciones,
                key="sb_cont_col_a",
            )

            dotaciones_col_b = sorted(bloques_col_a_b.get(col_a_sel, {}).keys())
            personal_b_sel = st.selectbox(
                "Personal requerido (Columna B)",
                options=dotaciones_col_b,
                format_func=lambda n: f"{n} personas",
                key=f"sb_cont_col_b_{col_a_sel}",
            )

            centros_cont_resueltos = list(bloques_col_a_b.get(col_a_sel, {}).get(personal_b_sel, []))
            st.caption(
                f"Centros asignados ({len(centros_cont_resueltos)}): "
                f"{', '.join(centros_cont_resueltos) if centros_cont_resueltos else 'Sin centros'}"
            )

            col_c1, col_c2 = st.columns(2)
            with col_c1:
                if st.button("Guardar contingencia", key="btn_guardar_contingencia"):
                    if centros_cont_resueltos:
                        for h_c in horas_cont_aplicar:
                            contingencias_hoy[int(h_c)] = list(centros_cont_resueltos)
            with col_c2:
                if st.button("Quitar franja/hora", key="btn_quitar_contingencia"):
                    for h_c in horas_cont_aplicar:
                        contingencias_hoy.pop(int(h_c), None)

            if contingencias_hoy:
                st.caption(f"Horas con contingencia manual: **{len(contingencias_hoy)}**")
                for h_k in sorted(contingencias_hoy.keys()):
                    st.text(f"• {formato_col_hora(h_k)}: {', '.join(contingencias_hoy[h_k])}")


# ==============================================================================
# 12. ARMADO DE DOTACIÓN ACTIVA DEL DÍA
# ==============================================================================
bajas_dia_completo = set()
baja_hora_desde_op = {}

for b_item in bajas_hoy:
    nom_b = b_item.get("operador")
    if not nom_b:
        continue
    h_desde = b_item.get("hora_desde")
    if h_desde is None:
        bajas_dia_completo.add(nom_b)
    else:
        h_int = int(h_desde) % 24
        if nom_b not in baja_hora_desde_op:
            baja_hora_desde_op[nom_b] = h_int
        else:
            baja_hora_desde_op[nom_b] = min(baja_hora_desde_op[nom_b], h_int)

operadores_baja_hoy = set(bajas_dia_completo)

extras_map_op = defaultdict(set)
for he_item in extras_hoy:
    for h_val in he_item.get("horas", []):
        extras_map_op[he_item["operador"]].add(int(h_val) % 24)

tl_activos = construir_tl_activos_dia(
    team_leaders_base, ws, col_fecha, operadores_baja_hoy, baja_hora_desde_op
)
personal_capacitacion_hoy = construir_capacitacion_dia(
    capacitacion_base, ws, col_fecha, operadores_baja_hoy, baja_hora_desde_op
)

operadores_a_evaluar = [
    op for op in operadores
    if not _es_emanuel_santillan_tl(op["nombre"])
]
nombres_ya_en_ops = {_normalizar_nombre_mayus(o["nombre"]) for o in operadores_a_evaluar}

for reg_extra in supervisores_base + team_leaders_base:
    if _es_emanuel_santillan_tl(reg_extra["nombre"]):
        continue
    val_dia_ex = ws.cell(reg_extra["fila"], col_fecha).value if col_fecha else None
    code_ex = str(val_dia_ex).strip() if val_dia_ex is not None else ""
    es_gm_h = _es_gabriel_mendieta_h(reg_extra["nombre"], code_ex)
    if es_operador_con_codigo_h(reg_extra["nombre"], code_ex) or es_gm_h:
        clave_ex = _normalizar_nombre_mayus(reg_extra["nombre"])
        if clave_ex not in nombres_ya_en_ops:
            operadores_a_evaluar.append({
                "fila": reg_extra["fila"],
                "detalle": "OPERADOR",
                "nombre": reg_extra["nombre"],
                "horario_base": reg_extra["horario_base"],
            })
            nombres_ya_en_ops.add(clave_ex)

activos_por_clave = {}
operadores_bo_por_clave = {}
codigos_bo_detectados = []

for op in operadores_a_evaluar:
    clave_op = _normalizar_nombre_mayus(op["nombre"])
    if not clave_op or op["nombre"] in operadores_baja_hoy or _es_emanuel_santillan_tl(op["nombre"]):
        continue

    h_corte_op = baja_hora_desde_op.get(op["nombre"])

    val_dia = ws.cell(op["fila"], col_fecha).value if col_fecha else None
    code_str = str(val_dia).strip() if val_dia is not None else ""

    es_bo_hoy = es_bo_codigo(code_str)
    es_gm_siempre_h = _normalizar_nombre_mayus(op["nombre"]) in OPERADORES_SIEMPRE_H_OPERADOR or (
        {"GABRIEL", "MENDIETA"}.issubset(set(clave_op.replace("Í", "I").split()))
    )
    es_h_hoy = _es_codigo_h(code_str) or (
        es_gm_siempre_h and code_str not in CODIGOS_NO_DISPONIBLES and not es_bo_hoy
    )

    es_auto_hoy = (
        es_operador_autoprocesos(op["nombre"])
        and not es_bo_hoy
        and code_str not in CODIGOS_NO_DISPONIBLES
    )

    rangos_he_celda = parse_rangos_extras(code_str)
    horas_he_celda = set()
    for r_ini, r_fin in rangos_he_celda:
        horas_he_celda.update(horas_de_turno(r_ini, r_fin))

    horas_he_op = set(horas_he_celda) | set(extras_map_op.get(op["nombre"], set()))

    if es_auto_hoy:
        rango_usado, horario_efectivo = _resolver_horario_y_rango_dia(
            code_str, op["horario_base"], fallback_rango=(8, 17), fallback_texto="Autoprocesos"
        )
        ini_h, fin_h = rango_usado
        horas_base = horas_de_turno(ini_h, fin_h)
        horas_base_orig = list(horas_base)
        mitad_h = hora_mitad_turno(ini_h, fin_h)

        horas_totales = list(horas_base)
        for h_extra in sorted(horas_he_op):
            if h_extra not in horas_totales:
                horas_totales.append(h_extra)

        if h_corte_op is not None:
            horas_base = _filtrar_horas_antes_de_corte(horas_base, h_corte_op, ini_h, fin_h)
            horas_totales = _filtrar_horas_antes_de_corte(horas_totales, h_corte_op, ini_h, fin_h)
            horas_he_op = set(_filtrar_horas_antes_de_corte(sorted(horas_he_op), h_corte_op))
            if not horas_totales:
                continue
            horario_efectivo = f"{horario_efectivo} (Baja {h_corte_op:02d}:00)"

        if horas_he_op:
            horario_efectivo = f"{horario_efectivo} + HE"

        operadores_bo_por_clave[clave_op] = {
            "nombre": op["nombre"],
            "horario": horario_efectivo,
            "horas_bo": set(horas_totales),
            "horas_descanso": set(),
            "es_autoprocesos": True,
        }
        codigos_bo_detectados.append(
            f"{op['nombre']} (Autoprocesos — {code_str or op['horario_base'] or 'Día por medio'})"
        )

        activos_por_clave[clave_op] = {
            "nombre": op["nombre"],
            "horario": f"{horario_efectivo} [Autoprocesos]",
            "sede": resolver_sede_dia(code_str, op.get("horario_base"), op.get("detalle")),
            "ini_h": ini_h,
            "fin_h": fin_h,
            "mitad_h": mitad_h,
            "horas_turno_orig": horas_base_orig,
            "horas_turno_base": horas_base,
            "horas_extra": horas_he_op,
            "horas_turno": horas_totales,
            "es_autoprocesos": True,
            "centro_h": 0,
            "tec_h": 0,
            "extra_h": 0,
            "descanso_h": 0,
            "descanso_hora": None,
            "franja_tecnicos": None,
            "por_hora": {},
        }
        continue

    if es_bo_hoy and not horas_he_op:
        if clave_op not in activos_por_clave and clave_op not in operadores_bo_por_clave:
            rango_bo = parse_rango_horas(code_str) or parse_rango_horas(op["horario_base"])
            horas_bo_set = set(horas_de_turno(*rango_bo)) if rango_bo else set()
            if h_corte_op is not None and horas_bo_set:
                horas_bo_set = set(_filtrar_horas_antes_de_corte(sorted(horas_bo_set), h_corte_op))
                if not horas_bo_set:
                    continue
            operadores_bo_por_clave[clave_op] = {
                "nombre": op["nombre"],
                "horario": op["horario_base"] or code_str or "B O",
                "horas_bo": horas_bo_set,
                "horas_descanso": set(),
                "es_autoprocesos": False,
            }
            codigos_bo_detectados.append(f"{op['nombre']} ({code_str})")
        continue

    sin_turno_regular = (code_str in CODIGOS_NO_DISPONIBLES) and not es_h_hoy
    if sin_turno_regular and not horas_he_op:
        continue

    if sin_turno_regular:
        ini_h, fin_h = None, None
        horas_base = []
        mitad_h = None
        horario_efectivo = f"HE ({', '.join(f'{h:02d}-{(h+1)%24:02d}h' for h in sorted(horas_he_op))})"
    else:
        rango_usado, horario_efectivo = _resolver_horario_y_rango_dia(
            code_str, op["horario_base"], fallback_rango=None, fallback_texto=""
        )
        ini_h, fin_h = rango_usado if rango_usado else (None, None)

        horas_base = horas_de_turno(ini_h, fin_h)
        mitad_h = hora_mitad_turno(ini_h, fin_h)

    horas_base_orig = list(horas_base)
    horas_totales = list(horas_base)
    for h_extra in sorted(horas_he_op):
        if h_extra not in horas_totales:
            horas_totales.append(h_extra)

    if h_corte_op is not None:
        horas_base = _filtrar_horas_antes_de_corte(horas_base, h_corte_op, ini_h, fin_h)
        horas_totales = _filtrar_horas_antes_de_corte(horas_totales, h_corte_op, ini_h, fin_h)
        horas_he_op = set(_filtrar_horas_antes_de_corte(sorted(horas_he_op), h_corte_op))
        if not horas_totales:
            continue
        base_txt = (
            horario_efectivo
            or (f"{ini_h:02d} a {fin_h:02d}" if (ini_h is not None and fin_h is not None) else "Turno")
        )
        horario_efectivo = f"{base_txt} (Baja {h_corte_op:02d}:00)"

    if horas_he_op:
        horario_efectivo = f"{horario_efectivo} + HE"

    prev_op = activos_por_clave.get(clave_op)
    if prev_op is None or (len(horas_totales) > len(prev_op["horas_turno"])):
        activos_por_clave[clave_op] = {
            "nombre": op["nombre"],
            "horario": horario_efectivo,
            "sede": resolver_sede_dia(code_str, op.get("horario_base"), op.get("detalle")),
            "ini_h": ini_h,
            "fin_h": fin_h,
            "mitad_h": mitad_h,
            "horas_turno_orig": horas_base_orig,
            "horas_turno_base": horas_base,
            "horas_extra": horas_he_op,
            "horas_turno": horas_totales,
            "es_autoprocesos": False,
            "centro_h": 0,
            "tec_h": 0,
            "extra_h": 0,
            "descanso_h": 0,
            "descanso_hora": None,
            "franja_tecnicos": None,
            "por_hora": {},
        }
        operadores_bo_por_clave.pop(clave_op, None)

_aplicar_cambios_turno_fecha(
    activos_por_clave,
    operadores_bo_por_clave,
    cambios_turno_hoy,
    baja_hora_desde_op=baja_hora_desde_op,
    bajas_dia_completo=bajas_dia_completo,
)
activos = list(activos_por_clave.values())
operadores_bo = list(operadores_bo_por_clave.values())

asig_cap_por_fecha = st.session_state.setdefault("asignaciones_cap_fecha", {})
asig_cap_hoy = asig_cap_por_fecha.setdefault(str(fecha_sel), [])
cap_disponibles_map = {c["nombre"]: c for c in personal_capacitacion_hoy}

cap_agrupado_hoy = {}
for item_cap in asig_cap_hoy:
    nom_c = item_cap.get("operador")
    if nom_c not in cap_disponibles_map:
        continue
    info_c = cap_disponibles_map[nom_c]
    h_c = int(item_cap["hora"]) % 24
    if h_c not in info_c["horas_turno"]:
        continue
    entry = cap_agrupado_hoy.setdefault(nom_c, {
        "nombre": nom_c,
        "horario": f"{info_c['horario']} [CAP]",
        "ini_h": info_c["ini_h"],
        "fin_h": info_c["fin_h"],
        "mitad_h": None,
        "horas_turno_base": [],
        "horas_extra": set(),
        "horas_turno": [],
        "es_autoprocesos": False,
        "es_capacitacion_manual": True,
        "centros_cap_hora": {},
        "centro_h": 0,
        "tec_h": 0,
        "extra_h": 0,
        "descanso_h": 0,
        "descanso_hora": None,
        "franja_tecnicos": None,
        "por_hora": {},
    })
    if h_c not in entry["horas_turno"]:
        entry["horas_turno"].append(h_c)
    entry["centros_cap_hora"][h_c] = item_cap["centro"]

for entry_cap in cap_agrupado_hoy.values():
    entry_cap["horas_turno"].sort()
    activos.append(entry_cap)

seed_centros_hoy = int(fecha_sel.strftime('%Y%m%d')) + seed_offset_hoy
preferencias_descanso_hoy = cargar_preferencias_descansos_excel(RUTA_PREFERENCIAS_DESCANSOS)
calcular_descansos_base(
    activos,
    tipo_dia,
    centros_por_franja,
    seed_offset=seed_offset_hoy,
    contingencias_hora=contingencias_hoy,
    centros_por_dotacion=centros_por_dotacion,
    seed_centros=seed_centros_hoy,
    preferencias_descanso=preferencias_descanso_hoy,
)

# Si el descanso asignado cae en o después de la hora de baja, anularlo
for op_d in activos:
    h_corte_d = baja_hora_desde_op.get(op_d["nombre"])
    if h_corte_d is not None and op_d.get("descanso_hora") is not None:
        horas_validas_d = set(op_d.get("horas_turno") or [])
        if int(op_d["descanso_hora"]) not in horas_validas_d:
            op_d["descanso_hora"] = None
            op_d["descanso_h"] = 0

activos_por_nombre = {op["nombre"]: op for op in activos}
florencia_en_autoprocesos = _florencia_habilitada_prioritario_hoy(activos)

# ==============================================================================
# 13. CONTROLES MANUALES EN SIDEBAR (DESPLEGABLE UNIFICADO, TL/BO, CAPACITACIÓN)
# ==============================================================================
reglas_por_fecha = st.session_state.setdefault("reglas_supervision_fecha", {})
reglas_actuales = reglas_por_fecha.setdefault(str(fecha_sel), [])

tareas_tec_por_fecha = st.session_state.setdefault("tareas_tec_especificas_fecha", {})
tareas_tec_hoy = tareas_tec_por_fecha.setdefault(str(fecha_sel), {})

por_hora_rol_tl, resumen_tl, prioritario_por_hora = calcular_asignacion_tl(
    tl_activos,
    fecha_sel,
    referente_fijo_1=ref_fijo_1_val,
    referente_fijo_2=ref_fijo_2_val,
    seed_offset=seed_offset_hoy,
    prioritario_overrides=prio_tl_hoy,
    activos_operadores=activos,
)

with slot_sb_card_cambios_unificados.container(border=True, key="sb_card_supervision"):
    with st.expander(
        f"1. Cambios manuales ({len(reglas_actuales)})" if reglas_actuales else "1. Cambios manuales (Descansos / Centros / Técnicos)",
        expanded=bool(reglas_actuales),
    ):

        nombres_activos = [op["nombre"] for op in activos]
        if nombres_activos:
            accion_unificada = st.selectbox(
                "Acción a realizar",
                options=[
                    "Cambiar horario de descanso",
                    "Asignar a Centro (sacar de Técnicos / Extras)",
                    "Asignar a Técnicos (sacar de Centro / Extras)",
                    "Cambiar de centro con compañero",
                ],
                key="sb_accion_unificada",
            )

            if accion_unificada == "Sacar de Extras (pasar a Centro o Técnicos)":
                ops_con_he_hoy = [
                    op["nombre"] for op in activos
                    if op.get("horas_extra")
                ]
                opciones_op_unif = ops_con_he_hoy if ops_con_he_hoy else nombres_activos
            else:
                opciones_op_unif = nombres_activos

            op_sel_nombre = st.selectbox(
                "Operador principal",
                options=opciones_op_unif,
                key="sb_op_unificado",
            )
            op_sel = activos_por_nombre[op_sel_nombre]

            if accion_unificada == "Cambiar horario de descanso":
                horas_disp_op = op_sel["horas_turno_base"] or op_sel["horas_turno"] or list(range(24))
                hora_actual = (
                    op_sel["descanso_hora"]
                    if op_sel["descanso_hora"] in horas_disp_op
                    else horas_disp_op[0]
                )
                nueva_hora_descanso = st.selectbox(
                    "Nueva hora de descanso",
                    options=horas_disp_op,
                    index=horas_disp_op.index(hora_actual),
                    format_func=formato_franja_hora,
                    key="sb_nueva_hora_descanso",
                )

                companeros_mismo_turno = [
                    op["nombre"]
                    for op in activos
                    if op["nombre"] != op_sel_nombre
                    and op["horario"] == op_sel["horario"]
                    and op["ini_h"] == op_sel["ini_h"]
                    and op["fin_h"] == op_sel["fin_h"]
                ]

                intercambiar_con = st.selectbox(
                    "Intercambiar descanso con compañero (mismo turno)",
                    options=["Sin intercambio"] + companeros_mismo_turno,
                    key="sb_intercambio_comp",
                )

                if st.button("Aplicar cambio de descanso", key="btn_aplicar_descanso"):
                    reglas_actuales[:] = [
                        r for r in reglas_actuales
                        if not (r.get("tipo") == "cambiar_descanso" and r.get("operador") == op_sel_nombre)
                    ]
                    reglas_actuales.append({
                        "tipo": "cambiar_descanso",
                        "operador": op_sel_nombre,
                        "nueva_hora": int(nueva_hora_descanso),
                        "companero": intercambiar_con,
                    })
                    st.session_state.pop("ajuste_descanso", None)

            else:
                horas_validas_sup = [
                    h for h in op_sel["horas_turno"] if h != op_sel["descanso_hora"]
                ] or (op_sel["horas_turno"] or list(range(24)))

                hora_sup = st.selectbox(
                    "Hora del ajuste",
                    options=horas_validas_sup,
                    format_func=formato_franja_hora,
                    key="sb_hora_sup",
                )

                if accion_unificada.startswith("Asignar a Centro"):
                    if es_operador_autoprocesos(op_sel_nombre) and florencia_en_autoprocesos:
                        opciones_centro_sup = centros_por_id_lista
                    else:
                        opciones_centro_sup = [c for c in centros_por_id_lista if c != CENTRO_PRIORITARIO]

                    if opciones_centro_sup:
                        centro_sup = st.selectbox(
                            "Centro a asignar",
                            options=opciones_centro_sup,
                            key="sb_centro_sup",
                        )
                        if st.button("Agregar asignación a Centro", key="btn_add_asig_centro"):
                            reglas_actuales.append({
                                "tipo": "asignar_centro",
                                "operador": op_sel_nombre,
                                "hora": hora_sup,
                                "centro": centro_sup,
                            })
                    else:
                        st.info("No hay centros disponibles en Centro por ID.")

                elif accion_unificada.startswith("Asignar a Técnicos"):
                    tarea_sup_sel = st.selectbox(
                        "Tarea técnica a asignar",
                        options=[TAREA_TEC_DEFAULT] + TAREAS_TECNICAS_ESPECIFICAS,
                        key="sb_tarea_tec_sup",
                    )
                    if st.button("Agregar asignación a Técnicos", key="btn_add_asig_tec"):
                        reglas_actuales.append({
                            "tipo": "asignar_tecnico",
                            "operador": op_sel_nombre,
                            "hora": hora_sup,
                        })
                        if tarea_sup_sel and tarea_sup_sel != TAREA_TEC_DEFAULT:
                            tareas_tec_hoy[(op_sel_nombre, int(hora_sup))] = tarea_sup_sel

                elif accion_unificada == "Sacar de Extras (pasar a Centro o Técnicos)":
                    horas_he_op_sel = sorted(
                        h for h in (op_sel.get("horas_extra") or set())
                        if h in op_sel["horas_turno"] and h != op_sel["descanso_hora"]
                    )
                    if not horas_he_op_sel:
                        st.info("Este operador no tiene Horas Extras cargadas hoy.")
                    else:
                        hora_sacar_he = st.selectbox(
                            "Hora de Extras a reasignar",
                            options=horas_he_op_sel,
                            format_func=formato_franja_hora,
                            key="sb_hora_sacar_he",
                        )
                        destino_sacar_he = st.radio(
                            "Nuevo destino en esa hora",
                            options=["Centro", "Técnicos"],
                            horizontal=True,
                            key="rb_destino_sacar_he",
                        )
                        if destino_sacar_he == "Centro":
                            if es_operador_autoprocesos(op_sel_nombre) and florencia_en_autoprocesos:
                                opciones_centro_he = centros_por_id_lista
                            else:
                                opciones_centro_he = [c for c in centros_por_id_lista if c != CENTRO_PRIORITARIO]

                            centro_dest_he = st.selectbox(
                                "Centro a cubrir",
                                options=opciones_centro_he,
                                key="sb_centro_dest_he",
                            )
                            if st.button("Sacar de Extras -> Centro", key="btn_sacar_he_centro"):
                                reglas_actuales[:] = [
                                    r for r in reglas_actuales
                                    if not (
                                        r.get("operador") == op_sel_nombre
                                        and int(r.get("hora", -1)) == int(hora_sacar_he)
                                        and r.get("tipo") in {"asignar_centro", "asignar_tecnico"}
                                    )
                                ]
                                reglas_actuales.append({
                                    "tipo": "asignar_centro",
                                    "operador": op_sel_nombre,
                                    "hora": int(hora_sacar_he),
                                    "centro": centro_dest_he,
                                })
                                st.rerun()
                        else:
                            tarea_dest_he = st.selectbox(
                                "Tarea técnica a asignar",
                                options=[TAREA_TEC_DEFAULT] + TAREAS_TECNICAS_ESPECIFICAS,
                                key="sb_tarea_dest_he",
                            )
                            if st.button("Sacar de Extras -> Técnicos", key="btn_sacar_he_tec"):
                                reglas_actuales[:] = [
                                    r for r in reglas_actuales
                                    if not (
                                        r.get("operador") == op_sel_nombre
                                        and int(r.get("hora", -1)) == int(hora_sacar_he)
                                        and r.get("tipo") in {"asignar_centro", "asignar_tecnico"}
                                    )
                                ]
                                reglas_actuales.append({
                                    "tipo": "asignar_tecnico",
                                    "operador": op_sel_nombre,
                                    "hora": int(hora_sacar_he),
                                })
                                if tarea_dest_he and tarea_dest_he != TAREA_TEC_DEFAULT:
                                    tareas_tec_hoy[(op_sel_nombre, int(hora_sacar_he))] = tarea_dest_he
                                st.rerun()

                else:
                    companeros_hora_sup = [
                        o["nombre"]
                        for o in activos
                        if o["nombre"] != op_sel_nombre
                        and hora_sup in o["horas_turno"]
                        and o["descanso_hora"] != hora_sup
                    ]
                    if companeros_hora_sup:
                        comp_sup = st.selectbox(
                            "Compañero disponible en esa hora",
                            options=companeros_hora_sup,
                            key="sb_comp_sup",
                        )
                        if st.button("Aplicar cambio de centro", key="btn_add_cambio_centro"):
                            reglas_actuales.append({
                                "tipo": "intercambiar_centro",
                                "operador": op_sel_nombre,
                                "hora": hora_sup,
                                "companero": comp_sup,
                            })
                    else:
                        st.info("No hay compañeros activos disponibles en esa hora.")

            ajuste_desc_activo = st.session_state.get("ajuste_descanso")
            if ajuste_desc_activo and ajuste_desc_activo.get("fecha") == str(fecha_sel):
                if not any(
                    r.get("tipo") == "cambiar_descanso"
                    and r.get("operador") == ajuste_desc_activo.get("operador")
                    for r in reglas_actuales
                ):
                    reglas_actuales.append({
                        "tipo": "cambiar_descanso",
                        "operador": ajuste_desc_activo.get("operador"),
                        "nueva_hora": int(ajuste_desc_activo.get("nueva_hora")),
                        "companero": ajuste_desc_activo.get("companero", "Sin intercambio"),
                    })
                st.session_state.pop("ajuste_descanso", None)

            if reglas_actuales:
                st.caption(f"Ajustes activos hoy: **{len(reglas_actuales)}**")

                for idx_r, r_item in enumerate(list(reglas_actuales)):
                    if r_item["tipo"] == "cambiar_descanso":
                        txt_comp = (
                            f" <-> {r_item['companero']}"
                            if r_item.get("companero") not in (None, "Sin intercambio")
                            else ""
                        )
                        desc_r = (
                            f"• Descanso: {r_item['operador']}{txt_comp} "
                            f"({formato_franja_hora(r_item['nueva_hora'])})"
                        )
                    elif r_item["tipo"] == "asignar_centro":
                        desc_r = f"• {r_item['operador']} -> {r_item['centro']} ({formato_franja_hora(r_item['hora'])})"
                    elif r_item["tipo"] == "asignar_tecnico":
                        desc_r = f"• {r_item['operador']} -> Técnicos ({formato_franja_hora(r_item['hora'])})"
                    else:
                        desc_r = f"• Cambio {r_item['operador']} <-> {r_item['companero']} ({formato_franja_hora(r_item['hora'])})"
                    c_rg1, c_rg2 = st.columns([5, 1])
                    c_rg1.text(desc_r)
                    if c_rg2.button("✕", key=f"del_regla_{fecha_sel}_{idx_r}", help="Quitar este ajuste"):
                        reglas_actuales.pop(idx_r)
                        st.rerun()

            col_b1, col_b2 = st.columns(2)
            with col_b1:
                if st.button("Deshacer último", key="btn_undo_sup"):
                    if reglas_actuales:
                        reglas_actuales.pop()
            with col_b2:
                if st.button("Limpiar todo", key="btn_reset_todo"):
                    st.session_state.pop("ajuste_descanso", None)
                    reglas_por_fecha[str(fecha_sel)] = []
                    extras_por_fecha[str(fecha_sel)] = []
                    bajas_por_fecha[str(fecha_sel)] = []
                    contingencias_por_fecha[str(fecha_sel)] = {}
                    st.session_state.setdefault("descansos_tl_bo_fecha", {})[str(fecha_sel)] = []
                    asig_cap_por_fecha[str(fecha_sel)] = []
                    cambios_turno_por_fecha[str(fecha_sel)] = []
                    tareas_tec_por_fecha[str(fecha_sel)] = {}
                    prio_tl_hoy.clear()

    for r_desc in reglas_actuales:
        if r_desc.get("tipo") != "cambiar_descanso":
            continue
        op_a = activos_por_nombre.get(r_desc.get("operador"))
        h_nueva = r_desc.get("nueva_hora")
        comp_nombre = r_desc.get("companero")
        if op_a and h_nueva in op_a["horas_turno"]:
            if comp_nombre and comp_nombre != "Sin intercambio" and comp_nombre in activos_por_nombre:
                op_b = activos_por_nombre[comp_nombre]
                if (
                    op_b["horario"] == op_a["horario"]
                    and op_b["ini_h"] == op_a["ini_h"]
                    and op_b["fin_h"] == op_a["fin_h"]
                ):
                    h_antigua_a = op_a["descanso_hora"]
                    h_antigua_b = op_b["descanso_hora"]
                    op_a["descanso_hora"] = h_nueva
                    op_a["descanso_h"] = MAX_DESCANSO_HORAS_DIA
                    if h_antigua_a is not None and h_antigua_a in op_b["horas_turno"]:
                        op_b["descanso_hora"] = h_antigua_a
                        op_b["descanso_h"] = MAX_DESCANSO_HORAS_DIA
                    elif h_antigua_b is not None and h_antigua_b in op_b["horas_turno"]:
                        op_b["descanso_hora"] = h_antigua_b
                        op_b["descanso_h"] = MAX_DESCANSO_HORAS_DIA
            else:
                op_a["descanso_hora"] = h_nueva
                op_a["descanso_h"] = MAX_DESCANSO_HORAS_DIA

with st.sidebar.container(border=True, key="sb_card_descansos_tl_bo"):
    with st.expander("Descansos manuales TL / Back Office", expanded=bool(st.session_state.get("descansos_tl_bo_fecha", {}).get(str(fecha_sel)))):

        descansos_tl_bo_por_fecha = st.session_state.setdefault("descansos_tl_bo_fecha", {})
        descansos_tl_bo_hoy = descansos_tl_bo_por_fecha.setdefault(str(fecha_sel), [])

        tl_por_nombre_ui = {tl["nombre"]: tl for tl in tl_activos}
        bo_activos_ui = list(operadores_bo)
        bo_por_nombre_ui = {bo["nombre"]: bo for bo in bo_activos_ui}

        lista_tl_nombres = [tl["nombre"] for tl in tl_activos]
        lista_bo_nombres = [bo["nombre"] for bo in bo_activos_ui]

        tipo_desc_rol = st.radio(
            "Rol a asignar descanso",
            options=["Team Leader", "Back Office"],
            horizontal=True,
            key="rb_tipo_desc_tl_bo",
        )

        if tipo_desc_rol == "Team Leader":
            if lista_tl_nombres:
                op_desc_sel = st.selectbox(
                    "Team Leader que toma descanso",
                    options=lista_tl_nombres,
                    key="sb_tl_descansa",
                )
                tl_obj_sel = tl_por_nombre_ui[op_desc_sel]
                horas_tl_disp = tl_obj_sel.get("horas_turno") or list(range(24))
                hora_desc_sel = st.selectbox(
                    "Hora de descanso",
                    options=horas_tl_disp,
                    format_func=formato_franja_hora,
                    key=f"sb_hora_tl_descansa_{op_desc_sel}",
                )
                candidatos_cubre = ["Automático"] + [n for n in lista_tl_nombres if n != op_desc_sel]
                cubre_sel = st.selectbox(
                    "Quien cubre el puesto (Lista TL)",
                    options=candidatos_cubre,
                    key=f"sb_tl_cubre_{op_desc_sel}",
                )
                if st.button("Agregar descanso TL", key="btn_add_desc_tl"):
                    descansos_tl_bo_hoy.append({
                        "tipo": "TL",
                        "descansa": op_desc_sel,
                        "hora": int(hora_desc_sel),
                        "cubre": cubre_sel,
                    })
            else:
                st.info("No hay Team Leaders activos en esta fecha.")
        else:
            if lista_bo_nombres:
                op_desc_sel = st.selectbox(
                    "Back Office que toma descanso",
                    options=lista_bo_nombres,
                    key="sb_bo_descansa",
                )
                bo_obj_sel = bo_por_nombre_ui[op_desc_sel]
                horas_bo_set = bo_obj_sel.get("horas_bo") or set()
                horas_bo_disp = sorted(horas_bo_set) if horas_bo_set else list(range(24))
                hora_desc_sel = st.selectbox(
                    "Hora de descanso",
                    options=horas_bo_disp,
                    format_func=formato_franja_hora,
                    key=f"sb_hora_bo_descansa_{op_desc_sel}",
                )
                candidatos_cubre_bo = ["Automático"] + [
                    n for n in lista_bo_nombres if n != op_desc_sel
                ]
                cubre_sel = st.selectbox(
                    "Quien cubre el puesto (Lista Back Office)",
                    options=candidatos_cubre_bo,
                    key=f"sb_bo_cubre_{op_desc_sel}",
                )
                if st.button("Agregar descanso Back Office", key="btn_add_desc_bo"):
                    descansos_tl_bo_hoy.append({
                        "tipo": "BO",
                        "descansa": op_desc_sel,
                        "hora": int(hora_desc_sel),
                        "cubre": cubre_sel,
                    })
            else:
                st.info("No hay personal de Back Office activo en esta fecha.")

        if descansos_tl_bo_hoy:
            st.caption(f"Descansos manuales TL/BO hoy: **{len(descansos_tl_bo_hoy)}**")
            for d_item in descansos_tl_bo_hoy:
                st.text(
                    f"• [{d_item['tipo']}] {d_item['descansa']} ({formato_col_hora(d_item['hora'])}) -> Cubre: {d_item['cubre']}"
                )
            if st.button("Quitar último descanso TL/BO", key="btn_undo_desc_tl_bo"):
                descansos_tl_bo_hoy.pop()

descansos_tl_bo_hora = aplicar_descansos_manuales_tl_bo(
    descansos_tl_bo_hoy,
    tl_activos,
    operadores_bo,
    por_hora_rol_tl,
    prioritario_por_hora,
)

with st.sidebar.container(border=True, key="sb_card_capacitacion"):
    with st.expander("2. Capacitación -> Asignar puesto / centro", expanded=bool(st.session_state.get("asignaciones_cap_fecha", {}).get(str(fecha_sel)))):

        if personal_capacitacion_hoy:
            opciones_cap_ui = {
                f"{p['nombre']} ({p['horario']})": p
                for p in personal_capacitacion_hoy
            }
            cap_label_sel = st.selectbox(
                "Operador en Capacitación (CAP / Horario)",
                options=list(opciones_cap_ui.keys()),
                key="sb_cap_operador",
            )
            cap_obj_sel = opciones_cap_ui[cap_label_sel]
            horas_cap_disp = cap_obj_sel["horas_turno"] or list(range(24))

            horas_cap_sel = st.multiselect(
                "Horas a cubrir",
                options=horas_cap_disp,
                default=[horas_cap_disp[0]] if horas_cap_disp else [],
                format_func=formato_franja_hora,
                key=f"ms_cap_horas_{cap_obj_sel['nombre']}",
            )

            opciones_destino_cap = (
                ["Técnicos / tareas", "Autoprocesos", "Nuevos"]
                + [c for c in centros_por_id_lista if c.upper() not in {"NUEVOS", "AUTOPROCESOS"}]
            )

            destino_cap_sel = st.selectbox(
                "Centro / Tarea / Autoprocesos",
                options=opciones_destino_cap,
                key="sb_cap_centro",
            )

            if st.button("Asignar Capacitación", key="btn_add_cap_centro"):
                if horas_cap_sel and destino_cap_sel:
                    for h_c in horas_cap_sel:
                        asig_cap_hoy[:] = [
                            x for x in asig_cap_hoy
                            if not (x["operador"] == cap_obj_sel["nombre"] and int(x["hora"]) == int(h_c))
                        ]
                        asig_cap_hoy.append({
                            "operador": cap_obj_sel["nombre"],
                            "hora": int(h_c),
                            "centro": destino_cap_sel,
                        })
                    st.rerun()

            if asig_cap_hoy:
                st.caption(f"Asignaciones Capacitación hoy: **{len(asig_cap_hoy)}**")
                for idx_c, item_c in enumerate(list(asig_cap_hoy)):
                    c_cap1, c_cap2 = st.columns([5, 1])
                    c_cap1.text(
                        f"• {item_c['operador']} -> {item_c['centro']} ({formato_franja_hora(item_c['hora'])})"
                    )
                    if c_cap2.button("✕", key=f"del_cap_{fecha_sel}_{idx_c}", help="Quitar esta asignación"):
                        asig_cap_hoy.pop(idx_c)
                        st.rerun()
        else:
            st.info("No hay personal de Capacitación trabajando hoy (los que tienen F están de franco).")


# ==============================================================================
# 14. CÁLCULO PRINCIPAL Y PANEL DE TAREAS ESPECÍFICAS EN TEC
# ==============================================================================
def _aplicar_baja_sin_alterar_grilla(
    activos_act,
    baja_hora_desde_mapa,
    bajas_dia_set,
    tipo_dia_val,
    centros_franja_val,
    reglas_sup_val,
    cont_hoy_val,
    prio_hora_val,
    rol_tl_val,
    tareas_tec_val,
    acum_mes_val,
    centros_dot_val,
    seed_c_val,
    operadores_eval_base,
    ws_ref,
    col_f_ref,
    extras_map_ref,
    cap_agrupado_ref,
    seed_off_ref,
    prefs_desc_ref,
    duracion_bloque_val=BLOQUE_TEC_HORAS,
):
    # Si no hay bajas por hora, ejecutar el cálculo estándar directamente
    if not baja_hora_desde_mapa:
        return recalcular_grilla_completa(
            activos_act,
            tipo_dia_val,
            centros_franja_val,
            reglas_sup_val,
            cont_hoy_val,
            prio_hora_val,
            rol_tl_val,
            tareas_tec_mapa=tareas_tec_val,
            acumulado_mensual_tec=acum_mes_val,
            centros_por_dotacion=centros_dot_val,
            seed_centros=seed_c_val,
            duracion_bloque=duracion_bloque_val,
        )

    # 1. Calcular grilla base SIN recortar las horas de quienes tienen baja parcial
    #    para conservar intactas las horas de Técnicos y Centros ya asignadas en el día.
    activos_base_map = {}
    for op_b in operadores_eval_base:
        cl_b = _normalizar_nombre_mayus(op_b["nombre"])
        if not cl_b or op_b["nombre"] in bajas_dia_set or _es_emanuel_santillan_tl(op_b["nombre"]):
            continue
        val_d = ws_ref.cell(op_b["fila"], col_f_ref).value if col_f_ref else None
        c_str = str(val_d).strip() if val_d is not None else ""
        es_bo_b = es_bo_codigo(c_str)
        es_gm_b = _normalizar_nombre_mayus(op_b["nombre"]) in OPERADORES_SIEMPRE_H_OPERADOR or (
            {"GABRIEL", "MENDIETA"}.issubset(set(cl_b.replace("Í", "I").split()))
        )
        es_h_b = _es_codigo_h(c_str) or (
            es_gm_b and c_str not in CODIGOS_NO_DISPONIBLES and not es_bo_b
        )
        es_auto_b = (
            es_operador_autoprocesos(op_b["nombre"])
            and not es_bo_b
            and c_str not in CODIGOS_NO_DISPONIBLES
        )
        r_he = parse_rangos_extras(c_str)
        h_he_celda = set()
        for r_i, r_f in r_he:
            h_he_celda.update(horas_de_turno(r_i, r_f))
        h_he_total = set(h_he_celda) | set(extras_map_ref.get(op_b["nombre"], set()))

        if es_auto_b:
            r_u, h_ef = _resolver_horario_y_rango_dia(
                c_str, op_b["horario_base"], fallback_rango=(8, 17), fallback_texto="Autoprocesos"
            )
            i_h, f_h = r_u
            hs_b = horas_de_turno(i_h, f_h)
            m_h = hora_mitad_turno(i_h, f_h)
            hs_t = list(hs_b) + [hx for hx in sorted(h_he_total) if hx not in hs_b]
            activos_base_map[cl_b] = {
                "nombre": op_b["nombre"],
                "horario": f"{h_ef} [Autoprocesos]",
                "ini_h": i_h,
                "fin_h": f_h,
                "mitad_h": m_h,
                "horas_turno_orig": list(hs_b),
                "horas_turno_base": hs_b,
                "horas_extra": h_he_total,
                "horas_turno": hs_t,
                "es_autoprocesos": True,
                "centro_h": 0,
                "tec_h": 0,
                "extra_h": 0,
                "descanso_h": 0,
                "descanso_hora": None,
                "franja_tecnicos": None,
                "por_hora": {},
            }
            continue

        if es_bo_b and not h_he_total:
            continue

        sin_reg = (c_str in CODIGOS_NO_DISPONIBLES) and not es_h_b
        if sin_reg and not h_he_total:
            continue

        if sin_reg:
            i_h, f_h, hs_b, m_h, h_ef = None, None, [], None, "HE"
        else:
            r_u, h_ef = _resolver_horario_y_rango_dia(
                c_str, op_b["horario_base"], fallback_rango=None, fallback_texto=""
            )
            i_h, f_h = r_u if r_u else (None, None)
            hs_b = horas_de_turno(i_h, f_h)
            m_h = hora_mitad_turno(i_h, f_h)

        hs_t = list(hs_b) + [hx for hx in sorted(h_he_total) if hx not in hs_b]
        prev_b = activos_base_map.get(cl_b)
        if prev_b is None or len(hs_t) > len(prev_b["horas_turno"]):
            activos_base_map[cl_b] = {
                "nombre": op_b["nombre"],
                "horario": h_ef,
                "ini_h": i_h,
                "fin_h": f_h,
                "mitad_h": m_h,
                "horas_turno_orig": list(hs_b),
                "horas_turno_base": hs_b,
                "horas_extra": h_he_total,
                "horas_turno": hs_t,
                "es_autoprocesos": False,
                "centro_h": 0,
                "tec_h": 0,
                "extra_h": 0,
                "descanso_h": 0,
                "descanso_hora": None,
                "franja_tecnicos": None,
                "por_hora": {},
            }

    _aplicar_cambios_turno_fecha(
        activos_base_map,
        {},
        st.session_state.get('cambios_turno_fecha', {}).get(str(fecha_sel), []),
        baja_hora_desde_op={},
        bajas_dia_completo=bajas_dia_set,
    )
    activos_base_lista = list(activos_base_map.values())
    for ec in cap_agrupado_ref.values():
        activos_base_lista.append({
            **ec,
            "horas_turno": list(ec["horas_turno"]),
            "centros_cap_hora": dict(ec.get("centros_cap_hora", {})),
            "por_hora": {},
        })

    calcular_descansos_base(
        activos_base_lista,
        tipo_dia_val,
        centros_franja_val,
        seed_offset=seed_off_ref,
        contingencias_hora=cont_hoy_val,
        centros_por_dotacion=centros_dot_val,
        seed_centros=seed_c_val,
        preferencias_descanso=prefs_desc_ref,
    )

    # Sincronizar descanso base con activos actuales
    act_por_nom_local = {o["nombre"]: o for o in activos_act}
    for ob in activos_base_lista:
        oa = act_por_nom_local.get(ob["nombre"])
        if oa:
            h_corte_local = baja_hora_desde_mapa.get(oa["nombre"])
            d_base = ob.get("descanso_hora")
            if d_base is not None and (h_corte_local is None or int(d_base) in set(oa["horas_turno"])):
                oa["descanso_hora"] = d_base
                oa["descanso_h"] = MAX_DESCANSO_HORAS_DIA
            elif h_corte_local is not None:
                oa["descanso_hora"] = None
                oa["descanso_h"] = 0

    recalcular_grilla_completa(
        activos_base_lista,
        tipo_dia_val,
        centros_franja_val,
        reglas_sup_val,
        cont_hoy_val,
        prio_hora_val,
        rol_tl_val,
        tareas_tec_mapa=tareas_tec_val,
        acumulado_mensual_tec=acum_mes_val,
        centros_por_dotacion=centros_dot_val,
        seed_centros=seed_c_val,
        duracion_bloque=duracion_bloque_val,
    )

    base_por_nom = {o["nombre"]: o for o in activos_base_lista}

    # 2. Copiar asignaciones exactas de la grilla base respetando la hora de corte de baja:
    #    - Los demás operadores conservan sus centros y sus horas de Técnicos sin moverse.
    #    - El operador con baja parcial conserva sus centros y horas de Técnicos previas a su retiro,
    #      y desde su hora de corte queda fuera ("fuera" / "-").
    for oa in activos_act:
        ob = base_por_nom.get(oa["nombre"])
        if not ob:
            continue
        oa["franja_tecnicos"] = ob.get("franja_tecnicos")
        oa["por_hora"] = {}
        horas_validas_oa = set(oa.get("horas_turno") or [])

        for h_iter in range(24):
            info_b = dict((ob.get("por_hora") or {}).get(h_iter, {"tipo": "fuera", "texto": "-"}))
            if h_iter not in horas_validas_oa:
                oa["por_hora"][h_iter] = {
                    "es_contingencia": bool(info_b.get("es_contingencia")),
                    "tipo": "fuera",
                    "texto": "-",
                }
            elif oa.get("descanso_hora") == h_iter:
                oa["por_hora"][h_iter] = {
                    "es_contingencia": bool(info_b.get("es_contingencia")),
                    "tipo": "descanso",
                    "texto": f"Descanso ({formato_franja_hora(h_iter)})",
                }
            else:
                oa["por_hora"][h_iter] = info_b

        oa["centro_h"] = sum(
            1 for inf in oa["por_hora"].values()
            if isinstance(inf, dict) and inf.get("tipo") in {"centro", "apoyo_centro"}
        )
        oa["tec_h"] = sum(
            1 for inf in oa["por_hora"].values()
            if isinstance(inf, dict) and inf.get("tipo") == "tec"
        )
        oa["extra_h"] = sum(
            1 for h_k, inf in oa["por_hora"].items()
            if isinstance(inf, dict)
            and inf.get("tipo") in {"centro", "apoyo_centro", "tec", "autoprocesos", "extras"}
            and int(h_k) in oa.get("horas_extra", set())
        )
        oa["descanso_h"] = 1 if oa.get("descanso_hora") is not None else 0

    # Recalcular alertas de contingencia con la dotación efectiva tras la baja parcial
    alertas_actualizadas = []
    for h_al in range(24):
        disp_al = [
            o for o in activos_act
            if not o.get("es_autoprocesos") and not o.get("es_capacitacion_manual")
            and h_al in o.get("horas_turno", []) and o.get("descanso_hora") != h_al
        ]
        if not disp_al:
            continue
        min_t_al = MIN_TEC_POR_HORA if len(disp_al) >= 2 else 0
        c_al, es_c_al, clave_al = obtener_centros_efectivos_hora(
            h_al,
            len(disp_al),
            tipo_dia_val,
            centros_franja_val,
            cont_hoy_val,
            centros_por_dotacion=centros_dot_val,
            min_tec_requerido=min_t_al,
            seed_centros=seed_c_val,
        )
        if es_c_al:
            cant_tec_al = sum(
                1 for o in activos_act
                if isinstance((o.get("por_hora") or {}).get(h_al), dict)
                and o["por_hora"][h_al].get("tipo") == "tec"
            )
            if clave_al == "Selección Supervisor":
                alertas_actualizadas.append(
                    f"{formato_col_hora(h_al)}: contingencia manual ({len(c_al)} centros elegidos: {', '.join(c_al)}; {len(disp_al)} disp.) -> {cant_tec_al} en Técnicos."
                )
            else:
                alertas_actualizadas.append(
                    f"{formato_col_hora(h_al)}: faltante de dotación ({len(disp_al)} disp.) -> usando centros noche ({clave_al}) y {cant_tec_al} en Técnicos."
                )

    aplicar_tareas_tecnicas_a_activos(activos_act, tareas_tec_val)
    return alertas_actualizadas


acumulado_mes_hoy = obtener_acumulado_mes_hasta_fecha(fecha_sel)
alertas_contingencia = _aplicar_baja_sin_alterar_grilla(
    activos,
    baja_hora_desde_op,
    bajas_dia_completo,
    tipo_dia,
    centros_por_franja,
    reglas_actuales,
    contingencias_hoy,
    prioritario_por_hora,
    por_hora_rol_tl,
    tareas_tec_hoy,
    acumulado_mes_hoy,
    centros_por_dotacion,
    seed_centros_hoy,
    operadores_a_evaluar,
    ws,
    col_fecha,
    extras_map_op,
    cap_agrupado_hoy,
    seed_offset_hoy,
    preferencias_descanso_hoy,
    duracion_bloque_val=duracion_bloque_hoy,
)

guardar_estado_dia_unificado(fecha_sel, activos=activos, marcado_limpio=False)
_inyectar_aviso_cierre_accidental()

horas_franja_8_23 = set(range(8, 23))

bloques_tec_hoy = []
for op in activos:
    horas_tec_op = [
        int(h_s)
        for h_s, info_s in (op.get("por_hora") or {}).items()
        if isinstance(info_s, dict)
        and info_s.get("tipo") == "tec"
        and int(h_s) in horas_franja_8_23
    ]
    for bloque_h in _agrupar_horas_en_bloques(horas_tec_op):
        tareas_en_bloque = [
            _obtener_tarea_tec_asignada(op["nombre"], h_b, tareas_tec_hoy)
            for h_b in bloque_h
        ]
        tarea_comun = (
            tareas_en_bloque[0]
            if tareas_en_bloque and len(set(tareas_en_bloque)) == 1
            else TAREA_TEC_DEFAULT
        )
        bloques_tec_hoy.append({
            "Operador": op["nombre"],
            "Bloque": _formato_bloque_horas(bloque_h),
            "_horas_bloque": bloque_h,
            "_h_inicio": bloque_h[0],
            "Tarea": tarea_comun,
        })

bloques_tec_hoy.sort(key=lambda r: (r["_h_inicio"], r["Operador"], r["Bloque"]))

with st.expander(
    "Asignación manual de tareas específicas en TEC",
    expanded=False,
):
    st.caption(f"Bloques técnicos disponibles hoy: **{len(bloques_tec_hoy)}**")
    if not bloques_tec_hoy:
        st.info("No hay personal asignado a 'tec' en la grilla actual para este día.")
    else:
        opciones_tareas_ui = [TAREA_TEC_DEFAULT] + TAREAS_TECNICAS_ESPECIFICAS
        bloques_unicos = []
        vistos_lbl = set()
        for b_item in sorted(bloques_tec_hoy, key=lambda x: (x["_h_inicio"], len(x["_horas_bloque"]))):
            lbl_b = b_item["Bloque"]
            if lbl_b not in vistos_lbl:
                vistos_lbl.add(lbl_b)
                bloques_unicos.append(lbl_b)

        c_rap1, c_rap2, c_rap3 = st.columns([2, 3, 2])
        with c_rap1:
            bloque_tec_rapido = st.selectbox(
                "Bloque horario TEC",
                options=bloques_unicos,
                key=f"sb_tec_bloque_rapido_{fecha_sel}",
            )
        with c_rap2:
            tarea_tec_rapida = st.selectbox(
                "Tarea específica a aplicar",
                options=opciones_tareas_ui,
                key=f"sb_tec_tarea_rapida_{fecha_sel}",
            )
        with c_rap3:
            st.write("")
            st.write("")
            if st.button("Aplicar al bloque", key=f"btn_tec_aplicar_bloque_{fecha_sel}"):
                for b_item in bloques_tec_hoy:
                    if b_item["Bloque"] == bloque_tec_rapido:
                        for h_b in b_item["_horas_bloque"]:
                            tareas_tec_hoy[(b_item["Operador"], int(h_b))] = tarea_tec_rapida
                st.rerun()

        df_tec_editor = pd.DataFrame(bloques_tec_hoy)
        editado_tec = st.data_editor(
            df_tec_editor[["Operador", "Bloque", "Tarea"]],
            width="stretch",
            hide_index=True,
            disabled=["Operador", "Bloque"],
            column_config={
                "Operador": st.column_config.TextColumn("Operador"),
                "Bloque": st.column_config.TextColumn("Bloque"),
                "Tarea": st.column_config.SelectboxColumn(
                    "Tarea específica",
                    options=opciones_tareas_ui,
                    required=True,
                ),
            },
            key=f"editor_tareas_tec_{fecha_sel}",
        )

        nuevo_mapa_tec = {}
        for idx_t, fila_t in editado_tec.iterrows():
            nom_t = fila_t["Operador"]
            horas_b = df_tec_editor.loc[idx_t, "_horas_bloque"]
            tarea_t = fila_t["Tarea"] if fila_t["Tarea"] in opciones_tareas_ui else TAREA_TEC_DEFAULT
            for h_b in horas_b:
                nuevo_mapa_tec[(nom_t, int(h_b))] = tarea_t

        if nuevo_mapa_tec != tareas_tec_hoy:
            tareas_tec_por_fecha[str(fecha_sel)] = nuevo_mapa_tec
            tareas_tec_hoy = nuevo_mapa_tec
            alertas_contingencia = _aplicar_baja_sin_alterar_grilla(
                activos,
                baja_hora_desde_op,
                bajas_dia_completo,
                tipo_dia,
                centros_por_franja,
                reglas_actuales,
                contingencias_hoy,
                prioritario_por_hora,
                por_hora_rol_tl,
                tareas_tec_hoy,
                acumulado_mes_hoy,
                centros_por_dotacion,
                seed_centros_hoy,
                operadores_a_evaluar,
                ws,
                col_fecha,
                extras_map_op,
                cap_agrupado_hoy,
                seed_offset_hoy,
                preferencias_descanso_hoy,
                duracion_bloque_val=duracion_bloque_hoy,
            )

        resumen_tareas = (
            pd.Series(list(tareas_tec_hoy.values()))
            .value_counts()
            .reset_index()
        )
        resumen_tareas.columns = ["Tarea", "Cantidad (op-hora)"]
        st.caption("Resumen de tareas técnicas asignadas hoy:")
        st.dataframe(resumen_tareas, width="stretch", hide_index=True)


# ==============================================================================
# 15. PREPARACIÓN DE TABLA PRINCIPAL Y PANELES INFORMATIVOS
# ==============================================================================
for op in activos:
    post_desc = "-"
    if op["descanso_hora"] is not None and op["descanso_hora"] in op["horas_turno"]:
        idx_d = op["horas_turno"].index(op["descanso_hora"])
        for h_post in op["horas_turno"][idx_d + 1 :]:
            info_post = op["por_hora"].get(h_post, {})
            if info_post.get("tipo") == "centro":
                post_desc = f"{info_post['centro']} ({formato_franja_hora(h_post)})"
                break
            elif info_post.get("tipo") == "apoyo_centro":
                post_desc = f"{info_post.get('etiqueta', 'Apoyo')} ({formato_franja_hora(h_post)})"
                break
        if post_desc == "-":
            post_desc = "Sin centro posterior / Fin de turno"
    op["centro_post_descanso"] = post_desc
    op["hora_descanso_texto"] = (
        formato_franja_hora(op["descanso_hora"]) if op["descanso_hora"] is not None else "-"
    )

    resumen_tramos = {}
    for tramo_label, horas_t in TRAMOS_VISUALES:
        partes = []
        for ht in horas_t:
            info = op["por_hora"].get(ht, {"tipo": "fuera"})
            marca_he = " [HE]" if ht in op.get("horas_extra", set()) else ""
            if info["tipo"] == "centro":
                partes.append(f"{info['centro']}{marca_he} ({ht:02d}-{ht + 1:02d}h)")
            elif info["tipo"] == "apoyo_centro":
                partes.append(f"{info.get('etiqueta', 'Apoyo ' + info.get('centro', ''))}{marca_he} ({ht:02d}-{ht + 1:02d}h)")
            elif info["tipo"] == "descanso":
                partes.append(f"Descanso ({ht:02d}:00-{ht + 1:02d}:00)")
            elif info["tipo"] == "tec":
                tarea_ht = info.get("tarea_tec") or _obtener_tarea_tec_asignada(op["nombre"], ht, tareas_tec_hoy)
                partes.append(f"{tarea_ht}{marca_he} ({ht:02d}-{ht + 1:02d}h)")
            elif info["tipo"] == "autoprocesos":
                partes.append(f"Autoprocesos{marca_he} ({ht:02d}-{ht + 1:02d}h)")
            elif info["tipo"] == "extras":
                partes.append(f"Extras [HE] ({ht:02d}-{ht + 1:02d}h)")
        resumen_tramos[tramo_label] = " | ".join(partes) if partes else "-"
    op["resumen_tramos"] = resumen_tramos

cols_tramos_visibles = [t for t in TRAMOS_FILTRO_VISUAL if t in tramos_seleccionados]

horas_activas_8_23 = set(range(8, 23))  # 08 a 09 hs ... hasta 22 a 23 hs

filas_tabla = []
for op in activos:
    tiene_turno_8_23 = any(
        int(h_t) in horas_activas_8_23 for h_t in (op.get("horas_turno") or [])
    )
    tiene_actividad_8_23 = any(
        int(h_k) in horas_activas_8_23
        and isinstance(inf, dict)
        and inf.get("tipo") in {"centro", "apoyo_centro", "tec", "autoprocesos", "descanso", "extras"}
        for h_k, inf in (op.get("por_hora") or {}).items()
    )
    if not tiene_turno_8_23 and not tiene_actividad_8_23:
        continue

    if solo_activos_en_tramos and cols_tramos_visibles:
        if all(op["resumen_tramos"].get(c, "-") == "-" for c in cols_tramos_visibles):
            continue

    horas_tec_hoy_op = sum(
        1
        for h_k, inf in (op.get("por_hora") or {}).items()
        if isinstance(inf, dict) and inf.get("tipo") == "tec" and int(h_k) in horas_activas_8_23
    )
    horas_tec_mes_op = acumulado_mes_hoy.get(op["nombre"], 0) + horas_tec_hoy_op
    fila = {
        "Operador": op["nombre"],
        "Horario": op["horario"],
        "Sede": op.get("sede", "-"),
        "Hora Descanso": op["hora_descanso_texto"],
        "Hs Centro": op["centro_h"],
        "Hs Extra": op["extra_h"],
        "Hs Descanso": op["descanso_h"],
        "Hs Técnicos": horas_tec_hoy_op,
        "Hs Técnicos Mes": horas_tec_mes_op,
        "Franja Técnicos": op.get("franja_tecnicos") or "-",
        "Centro Post-Descanso": op["centro_post_descanso"],
    }
    for c in cols_tramos_visibles:
        fila[c] = op["resumen_tramos"].get(c, "-")
    filas_tabla.append(fila)

df_resultado = pd.DataFrame(filas_tabla)

# Dotación hora a hora (franja 8 a 23 hs)
filas_dotacion_hora = []
for h in range(8, 23):
    disp_reg_h = [
        op for op in activos
        if not op.get("es_autoprocesos") and not op.get("es_capacitacion_manual")
        and h in op["horas_turno"] and op["descanso_hora"] != h
    ]
    cant_disp_h = len(disp_reg_h)
    min_tec_h = MIN_TEC_POR_HORA if cant_disp_h >= 2 else 0
    c_list_h, es_cont_h, regla_aplicada_h = obtener_centros_efectivos_hora(
        h,
        cant_disp_h,
        tipo_dia,
        centros_por_franja,
        contingencias_hoy,
        centros_por_dotacion=centros_por_dotacion,
        min_tec_requerido=min_tec_h,
        seed_centros=seed_centros_hoy,
    )
    en_tec_h = sum(
        1 for op in activos
        if isinstance((op.get("por_hora") or {}).get(h), dict)
        and op["por_hora"][h].get("tipo") == "tec"
    )
    en_centro_h = sum(
        1 for op in activos
        if isinstance((op.get("por_hora") or {}).get(h), dict)
        and op["por_hora"][h].get("tipo") in {"centro", "apoyo_centro"}
    )
    filas_dotacion_hora.append({
        "Franja": formato_col_hora(h),
        "Op. Disponibles": cant_disp_h,
        "Centros Activos": len(c_list_h),
        "En Centros": en_centro_h,
        "En Técnicos": en_tec_h,
        "Regla / Dotación (Col. B)": regla_aplicada_h or "-",
        "Modo": "Contingencia / Noche" if es_cont_h else "Normal / Dotación Col. B",
    })

with st.expander(
    "📋 Dotación y centros aplicados hora a hora (según Columna B)",
    expanded=False,
):
    st.dataframe(pd.DataFrame(filas_dotacion_hora), width="stretch", hide_index=True)

# Control mensual de Hs Técnicos
with st.expander(
    f"📊 Control mensual de Hs Técnicos ({MESES_ES[fecha_sel.month]} {fecha_sel.year} — 01 al {fecha_sel.strftime('%d/%m')})",
    expanded=False,
):
    hist_mes_actual = _cargar_historial_tec().get(fecha_sel.strftime("%Y-%m"), {})
    dias_guardados_mes = sorted(
        d_str for d_str in hist_mes_actual.keys()
        if d_str <= fecha_sel.isoformat()
    )

    horas_activas_8_23 = set(range(8, 23))

    filas_balance_mes = []
    for op in activos:
        if op.get("es_autoprocesos") or op.get("es_capacitacion_manual"):
            continue

        hoy_tec = sum(
            1
            for h_k, inf in (op.get("por_hora") or {}).items()
            if isinstance(inf, dict)
            and inf.get("tipo") == "tec"
            and int(h_k) in horas_activas_8_23
        )

        tiene_turno_8_23 = any(
            int(h_t) in horas_activas_8_23 for h_t in (op.get("horas_turno") or [])
        )
        if not tiene_turno_8_23 and hoy_tec == 0:
            continue

        nom = op["nombre"]
        prev_mes = acumulado_mes_hoy.get(nom, 0)
        total_mes = prev_mes + hoy_tec
        filas_balance_mes.append({
            "Operador": nom,
            "Horario": op["horario"],
            "Acum. Días Anteriores": prev_mes,
            "Hoy (8-23 hs)": hoy_tec,
            "Total Mes": total_mes,
        })

    if not filas_balance_mes:
        st.info("No hay operadores activos para mostrar el balance mensual.")
    else:
        df_balance = pd.DataFrame(filas_balance_mes)
        promedio_mes = df_balance["Total Mes"].mean()
        df_balance["Dif. vs Promedio"] = (df_balance["Total Mes"] - promedio_mes).round(1)
        df_balance = df_balance.sort_values(
            by=["Total Mes", "Hoy (8-23 hs)", "Operador"],
            ascending=[True, True, True],
        )

        m1, m2, m3 = st.columns(3)
        m1.metric("Días registrados en el mes", len(dias_guardados_mes))
        m2.metric("Total Hs Técnicos del mes", int(df_balance["Total Mes"].sum()))
        m3.metric("Promedio por operador", f"{promedio_mes:.1f} hs")

        st.dataframe(df_balance, width="stretch", hide_index=True)
        st.caption(
            "Ordenado de menor a mayor 'Total Mes'. Valores negativos en 'Dif. vs Promedio' "
            "indican operadores con menos horas acumuladas que conviene priorizar en los próximos días."
        )

if alertas_contingencia:
    with st.expander(f"⚠️ Contingencia aplicada ({len(alertas_contingencia)} horas)"):
        for msg_c in alertas_contingencia:
            st.warning(msg_c)

    st.iframe(
        """
        <script>
        (function() {
            const doc = window.parent.document;
            const expanders = doc.querySelectorAll('[data-testid="stExpander"]');
            expanders.forEach(exp => {
                const summary = exp.querySelector('summary');
                if (!summary) return;
                const txt = summary.innerText || '';
                if (txt.includes('Contingencia aplicada')) {
                    exp.style.backgroundColor = '#FFF3CD';
                    exp.style.border = '2px solid #F59E0B';
                    exp.style.borderRadius = '10px';
                    exp.style.boxShadow = '0 3px 12px rgba(245, 158, 11, 0.28)';
                    exp.style.overflow = 'hidden';

                    summary.style.backgroundColor = '#FDE68A';
                    summary.style.color = '#78350F';
                    summary.style.fontWeight = '700';
                    summary.style.borderRadius = '8px';
                } else if (txt.includes('Personal en Capacitación disponible hoy')) {
                    exp.style.backgroundColor = '';
                    exp.style.border = '';
                    exp.style.borderRadius = '';
                    exp.style.boxShadow = '';
                    exp.style.overflow = '';

                    summary.style.backgroundColor = '';
                    summary.style.color = '';
                    summary.style.fontWeight = '';
                    summary.style.borderRadius = '';
                }
            });

            // Ocultar el iframe auxiliar para que no sume espacio vertical
            const iframes = doc.querySelectorAll('iframe');
            iframes.forEach(ifr => {
                if (ifr.contentWindow === window) {
                    ifr.style.display = 'none';
                    ifr.style.height = '0px';
                    if (ifr.parentElement) {
                        ifr.parentElement.style.display = 'none';
                        ifr.parentElement.style.height = '0px';
                        ifr.parentElement.style.margin = '0px';
                    }
                    const container = ifr.closest('[data-testid="stElementContainer"], .element-container');
                    if (container) {
                        container.style.display = 'none';
                        container.style.height = '0px';
                        container.style.margin = '0px';
                    }
                }
            });
        })();
        </script>
        """,
        height=1,
    )

conduccion_hoy = jefes_activos_hoy + supervisores_activos_hoy
if conduccion_hoy:
    with st.expander("Jefe Operaciones y Supervisores del día (no toman centros de operadores)"):
        st.dataframe(
            pd.DataFrame([
                {
                    "Rol": p["rol"],
                    "Nombre": p["nombre"],
                    "Horario": p["horario"],
                    "Cobertura (hs)": formatear_rango_cobertura(p["horas_turno"]),
                }
                for p in conduccion_hoy
            ]),
            width="stretch",
            hide_index=True,
        )

with st.expander("Detalle de Back Office / Autoprocesos detectados en cronograma"):
    if operadores_bo:
        for item_bo in codigos_bo_detectados:
            st.markdown(f"- {item_bo}")
    else:
        st.caption(
            f"Columna fecha encontrada: `{col_fecha}` | Total filas leídas en cronograma: {len(operadores)}. "
            "No hay operadores con código B O / Autoprocesos en esta fecha."
        )

if resumen_tl:
    with st.expander("Team Leaders (Referente / Operativo / Calidad / PRIORITARIO — Tramos 8-15 y 15-23 hs)"):
        st.dataframe(pd.DataFrame(resumen_tl), width="stretch", hide_index=True)

# Detectar cambios de turno / cambios de guardia activos en la fecha seleccionada (incluyendo devoluciones)
filas_cambios_guardia = []
for idx_ch, item_ch in enumerate(cambios_turno_hoy or [], start=1):
    modo_ch = item_ch.get("modo", "intercambiar")
    op_a_ch = item_ch.get("op_a") or ""
    op_b_ch = item_ch.get("op_b") or ""
    hor_a_ch = item_ch.get("horario_a") or ""
    hor_b_ch = item_ch.get("horario_b") or ""
    es_dev_de = item_ch.get("es_devolucion_de")

    if es_dev_de:
        filas_cambios_guardia.append({
            "#": idx_ch,
            "Tipo": "Devolución de guardia",
            "Operador": op_a_ch,
            "Compañero vinculado": es_dev_de,
            "Detalle / Turno aplicado": f"{op_a_ch} cumple {hor_a_ch} (devuelve guardia a {es_dev_de})",
        })
    elif modo_ch == "intercambiar":
        filas_cambios_guardia.append({
            "#": idx_ch,
            "Tipo": "Intercambio de turno",
            "Operador": op_a_ch,
            "Compañero vinculado": op_b_ch,
            "Detalle / Turno aplicado": f"{op_a_ch} ({hor_b_ch}) <-> {op_b_ch} ({hor_a_ch})",
        })
    else:
        if hor_b_ch.strip().upper() == "F":
            tipo_lbl = "Cambio de guardia"
            detalle_txt = f"{op_a_ch} cubre {hor_a_ch} | {op_b_ch} queda de franco (F)"
        else:
            tipo_lbl = "Cubrir mismo día"
            partes_det = []
            if op_a_ch and hor_a_ch:
                partes_det.append(f"{op_a_ch} -> {hor_a_ch}")
            if op_b_ch and hor_b_ch:
                partes_det.append(f"{op_b_ch} -> {hor_b_ch}")
            detalle_txt = " | ".join(partes_det) if partes_det else "-"

        filas_cambios_guardia.append({
            "#": idx_ch,
            "Tipo": tipo_lbl,
            "Operador": op_a_ch,
            "Compañero vinculado": op_b_ch or "-",
            "Detalle / Turno aplicado": detalle_txt,
        })

if filas_cambios_guardia:
    with st.expander(
        f"🔄 Cambios de guardia / turno registrados ({len(filas_cambios_guardia)})",
        expanded=True,
    ):
        st.dataframe(
            pd.DataFrame(filas_cambios_guardia),
            width="stretch",
            hide_index=True,
        )


# ==============================================================================
# 16. DESCARGA EXCEL, GUARDADO MENSUAL Y TABLA VISUAL DE GRILLA
# ==============================================================================
supervisores_excel_val = supervisores_txt.strip()
if not supervisores_excel_val and supervisores_activos_hoy:
    supervisores_excel_val = " / ".join(s["nombre"] for s in supervisores_activos_hoy)

col_exp1, col_exp2 = st.columns([2, 2])
with col_exp1:
    excel_bytes_directo = exportar_excel_franjas(
        activos,
        operadores_bo,
        por_hora_rol_tl,
        fecha_sel,
        tipo_dia,
        centros_por_franja,
        cols_tramos_visibles,
        supervisores_excel_val or "A definir",
        contingencias_hoy,
        prioritario_por_hora,
        descansos_tl_bo_hora,
        tareas_tec_mapa=tareas_tec_hoy,
        centros_por_dotacion=centros_por_dotacion,
        seed_centros=seed_centros_hoy,
        novedades_dia={
            "bajas": bajas_hoy,
            "cambios_turno": cambios_turno_hoy,
            "horas_extras": extras_hoy,
            "ajustes_manuales": reglas_actuales,
            "resumen_tl": resumen_tl,
        },
    )
    st.download_button(
        label="📥 Descargar Grilla en Excel (.xlsx)",
        data=excel_bytes_directo,
        file_name=f"Grilla_Diaria_{fecha_sel.strftime('%Y-%m-%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"btn_dl_excel_{fecha_sel}",
    )
with col_exp2:
    if st.button("💾 Guardar horas TEC del día en acumulado mensual", key=f"btn_guardar_acum_tec_{fecha_sel}"):
        acumulado_mes_hoy = registrar_horas_tec_dia(fecha_sel, activos)
        st.success(f"Acumulado mensual actualizado hasta {fecha_sel.strftime('%d/%m/%Y')}.")


# Poblar cabecera ejecutiva con semáforo rápido
dias_sem_es = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
nombre_dia_sem = dias_sem_es[fecha_sel.weekday()]
ops_8_23_activos = [
    op for op in activos
    if any(int(h_t) in horas_activas_8_23 for h_t in (op.get("horas_turno") or []))
]
total_he_horas = sum(len(op.get("horas_extra") or []) for op in activos)
horas_deficit_cobertura = [
    r["Franja"] for r in filas_dotacion_hora if r["En Centros"] < r["Centros Activos"]
]

with resumen_cabecera_placeholder.container(border=True, key="hdr_resumen_ejecutivo"):
    c_kpi1, c_kpi2, c_kpi3, c_kpi4, c_kpi5 = st.columns(5)
    c_kpi1.metric(
        f"{nombre_dia_sem} ({tipo_dia})",
        fecha_sel.strftime("%d/%m/%Y"),
        f"Sup: {supervisores_excel_val or 'A definir'}",
    )
    c_kpi2.metric(
        "Operadores 8-23 hs",
        f"{len(ops_8_23_activos)} activos",
        f"{len(bajas_hoy)} bajas hoy" if bajas_hoy else "Sin bajas",
        delta_color="inverse" if bajas_hoy else "off",
    )
    c_kpi3.metric(
        "Horas Extras",
        f"{total_he_horas} hs",
        f"{len(extras_hoy)} asignaciones" if extras_hoy else "Sin HE",
    )
    c_kpi4.metric(
        "Contingencia",
        f"{len(alertas_contingencia)} hs",
        "Manual / Dotación" if alertas_contingencia else "Operación normal",
        delta_color="inverse" if alertas_contingencia else "normal",
    )
    c_kpi5.metric(
        "Estado Cobertura",
        "Completa" if not horas_deficit_cobertura else f"{len(horas_deficit_cobertura)} hs alerta",
        "Todos los centros cubiertos" if not horas_deficit_cobertura else f"Revisar: {', '.join(horas_deficit_cobertura[:3])}",
        delta_color="normal" if not horas_deficit_cobertura else "inverse",
    )

# Calcular promedio mensual TEC para resaltado visual en tabla
_vals_tec_mes = [
    float(r["Hs Técnicos Mes"])
    for r in filas_tabla
    if not activos_por_nombre.get(r["Operador"], {}).get("es_autoprocesos")
    and not activos_por_nombre.get(r["Operador"], {}).get("es_capacitacion_manual")
]
_prom_tec_mes_tabla = (sum(_vals_tec_mes) / len(_vals_tec_mes)) if _vals_tec_mes else 0.0


def _estilo_grilla_bloques(df_tabla):
    estilos = pd.DataFrame("", index=df_tabla.index, columns=df_tabla.columns)
    ops_cap_por_tramo = {}
    for op in activos:
        if op.get("es_capacitacion_manual"):
            tramos_op = set()
            for h_c in op.get("centros_cap_hora", {}).keys():
                for tramo_lbl, hs_t in TRAMOS_VISUALES:
                    if h_c in hs_t:
                        tramos_op.add(tramo_lbl)
            ops_cap_por_tramo[op["nombre"]] = tramos_op

    horas_contingencia_set = set()
    centros_sin_op_cont_por_hora = {}
    for h_eval in range(24):
        disp_eval = [
            op for op in activos
            if not op.get("es_autoprocesos") and not op.get("es_capacitacion_manual")
            and h_eval in op["horas_turno"] and op["descanso_hora"] != h_eval
        ]
        c_eval, es_cont_eval, _ = obtener_centros_efectivos_hora(
            h_eval,
            len(disp_eval),
            tipo_dia,
            centros_por_franja,
            contingencias_hoy,
            centros_por_dotacion=centros_por_dotacion,
            min_tec_requerido=(MIN_TEC_POR_HORA if len(disp_eval) >= 2 else 0),
            seed_centros=seed_centros_hoy,
        )
        if es_cont_eval:
            horas_contingencia_set.add(h_eval)
            ocupados_h = {
                op.get("por_hora", {}).get(h_eval, {}).get("centro")
                for op in activos
                if op.get("descanso_hora") != h_eval
                and op.get("por_hora", {}).get(h_eval, {}).get("tipo") == "centro"
            }
            vacios_h = [c_name for c_name in c_eval if c_name not in ocupados_h]
            if vacios_h:
                centros_sin_op_cont_por_hora[h_eval] = vacios_h

    for idx_fila, fila_row in df_tabla.iterrows():
        nom_op = fila_row.get("Operador", "")
        op_obj = activos_por_nombre.get(nom_op, {})
        tramos_marcados = ops_cap_por_tramo.get(nom_op, set())
        for col_name in cols_tramos_visibles:
            val_celda = str(fila_row.get(col_name, "-"))
            paleta_b = COLORES_BLOQUES.get(col_name)
            horas_tramo = dict(TRAMOS_VISUALES).get(col_name, [])
            horas_cont_tramo = [h_t for h_t in horas_tramo if h_t in horas_contingencia_set]
            tiene_centro_sin_op_cont = any(
                h_t in centros_sin_op_cont_por_hora for h_t in horas_tramo
            )
            op_trabaja_en_cont = any(
                isinstance((op_obj.get("por_hora") or {}).get(h_t), dict)
                and (op_obj["por_hora"][h_t].get("es_contingencia") or h_t in horas_contingencia_set)
                and op_obj["por_hora"][h_t].get("tipo") in {"centro", "apoyo_centro", "tec", "autoprocesos", "descanso"}
                for h_t in horas_cont_tramo
            )
            horas_extra_op = {int(h_e) % 24 for h_e in (op_obj.get("horas_extra") or set())}
            op_tiene_extras_en_tramo = any(
                (h_t % 24) in horas_extra_op
                and isinstance((op_obj.get("por_hora") or {}).get(h_t), dict)
                and op_obj["por_hora"][h_t].get("tipo") != "descanso"
                for h_t in horas_tramo
            )

            if op_tiene_extras_en_tramo and val_celda != "-":
                estilos.loc[idx_fila, col_name] = (
                    "background-color: #99F6E4; color: #000000; font-weight: bold; border-left: 2px solid #0D9488;"
                )
            elif col_name in tramos_marcados and val_celda != "-":
                estilos.loc[idx_fila, col_name] = (
                    "background-color: #B4C6E7; color: #000000; font-weight: bold; border-left: 2px solid #2F5597;"
                )
            elif tiene_centro_sin_op_cont and idx_fila == 0:
                estilos.loc[idx_fila, col_name] = (
                    "background-color: #FFC000; color: #000000; font-weight: bold; border: 2px solid #B45309;"
                )
            elif op_trabaja_en_cont or (horas_cont_tramo and val_celda != "-"):
                estilos.loc[idx_fila, col_name] = (
                    "background-color: #FFF9C4; color: #000000; font-weight: 600;"
                )
            elif paleta_b:
                bg_color = f"#{paleta_b['hex']}" if val_celda != "-" else f"#{paleta_b['suave']}"
                txt_color = "#000000" if val_celda != "-" else "#7F7F7F"
                estilos.loc[idx_fila, col_name] = (
                    f"background-color: {bg_color}; color: {txt_color};"
                )

        # Resaltado sutil en columnas de métricas clave
        if "Hs Extra" in df_tabla.columns and int(fila_row.get("Hs Extra", 0) or 0) > 0:
            estilos.loc[idx_fila, "Hs Extra"] = (
                "background-color: #D1FAE5; color: #065F46; font-weight: 700;"
            )
        if "Hs Técnicos" in df_tabla.columns and int(fila_row.get("Hs Técnicos", 0) or 0) >= 3:
            estilos.loc[idx_fila, "Hs Técnicos"] = (
                "background-color: #FEF3C7; color: #92400E; font-weight: 700;"
            )
        if (
            "Hs Técnicos Mes" in df_tabla.columns
            and not op_obj.get("es_autoprocesos")
            and not op_obj.get("es_capacitacion_manual")
        ):
            val_mes_op = float(fila_row.get("Hs Técnicos Mes", 0) or 0)
            if _prom_tec_mes_tabla > 0 and val_mes_op >= _prom_tec_mes_tabla + 4:
                estilos.loc[idx_fila, "Hs Técnicos Mes"] = (
                    "background-color: #FEE2E2; color: #991B1B; font-weight: 600;"
                )
            elif _prom_tec_mes_tabla > 0 and val_mes_op <= max(0.0, _prom_tec_mes_tabla - 4):
                estilos.loc[idx_fila, "Hs Técnicos Mes"] = (
                    "background-color: #E0F2FE; color: #075985; font-weight: 600;"
                )
        if "Operador" in df_tabla.columns and nom_op in baja_hora_desde_op:
            estilos.loc[idx_fila, "Operador"] = (
                "background-color: #FFE4E6; color: #9F1239; font-weight: 700;"
            )
    return estilos


# Leyenda visual compacta encima de la grilla principal
st.markdown(
    """
    <div style="display:flex; flex-wrap:wrap; gap:8px; align-items:center; margin:6px 0 10px 0; font-size:0.82rem;">
        <span style="font-weight:700;">Referencias:</span>
        <span style="background:#FFF9C4; color:#000; padding:2px 8px; border-radius:6px; border:1px solid #EAB308;">Hora en contingencia</span>
        <span style="background:#FFC000; color:#000; font-weight:700; padding:2px 8px; border-radius:6px; border:1px solid #B45309;">Centro activo sin operador</span>
        <span style="background:#B4C6E7; color:#000; font-weight:700; padding:2px 8px; border-radius:6px; border:1px solid #2F5597;">Capacitación asignada</span>
        <span style="background:#D1FAE5; color:#065F46; font-weight:700; padding:2px 8px; border-radius:6px; border:1px solid #6EE7B7;">Con Horas Extras</span>
        <span style="background:#FFE4E6; color:#9F1239; font-weight:700; padding:2px 8px; border-radius:6px; border:1px solid #FDA4AF;">Baja parcial</span>
        <span style="background:#E0F2FE; color:#075985; padding:2px 8px; border-radius:6px; border:1px solid #7DD3FC;">TEC mes bajo promedio</span>
        <span style="background:#FEE2E2; color:#991B1B; padding:2px 8px; border-radius:6px; border:1px solid #FCA5A5;">TEC mes sobre promedio</span>
    </div>
    """,
    unsafe_allow_html=True,
)

if not df_resultado.empty:
    st.dataframe(
        df_resultado.style.apply(_estilo_grilla_bloques, axis=None),
        width="stretch",
        hide_index=True,
    )
else:
    st.dataframe(df_resultado, width="stretch", hide_index=True)
