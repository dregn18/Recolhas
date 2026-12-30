"""
Pipeline de ingestão, limpeza, alinhamento temporal e cálculo de FC/HRV
para recolhas de campo (trabalhadores de linhas de muito alta tensão).

Suporta os formatos reais encontrados em Recolhas/:
- Registo_Tarefas_*.xlsx (formato atual por folhas P0XX / IDXX)
- Registo_YYYYMMDD_*_idXX.xlsx (formato legado por trabalhador)
- Registo_Tarefas_Poste_67_*.xlsx (formato piloto 2026_06_09)
- manifesto_*.xlsx (folha 'ficheiro_mestre')
- Questionários_Terreno_*.xlsx (folhas BORG, ROF, THERMAL, SLEEP_COFFEE)
- Polar H10 CSVs offline (comment='#', index,timestamp_utc,elapsed_ms,rr_ms,hr_bpm)
- Polar H10 CSVs live stream legados (timestamp,hr,rr_ms,contact)
"""

from __future__ import annotations

import io
import re
import shutil
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd

TIMEZONE = "Europe/Lisbon"
MIN_RR_COUNT_FOR_HRV = 10

TECHNICAL_LABELS = {
    "início_recolhas",
    "inicio_recolhas",
    "fim_recolhas",
    "sem_visibilidade",
    "sem_visiblidade",
    "recording_start",
    "recording_stop",
}

_DATE_FOLDER_RE = re.compile(r"^\d{4}_\d{2}_\d{2}$")
_HEX8_RE = re.compile(r"\b([0-9A-Fa-f]{8})\b|([0-9A-Fa-f]{8})(?=[_.\-]|$)")
_ID_FILE_RE = re.compile(r"(?:^|[_\-\s])(ID\s*\d+|P\s*\d+)(?:[_\-\s.]|$)", re.IGNORECASE)
_ID_PREFIX_RE = re.compile(r"^(ID|P)\s*0*(\d+)\b", re.IGNORECASE)
_DIGITS_RE = re.compile(r"\d+")
_BAND_RE = re.compile(r"Banda\s*:\s*([0-9A-Fa-f]{8})", re.IGNORECASE)


# ---------------------------------------------------------------------------
# Normalização de identificadores e texto
# ---------------------------------------------------------------------------

def normalize_participant_id(raw: Any) -> str | None:
    """Converte identificadores como 'P014', 'ID 25', 'ID9', 'id04', '1 (Banda: ...)' em 'ID14', 'ID25', 'ID09', etc."""
    if raw is None or (isinstance(raw, float) and np.isnan(raw)):
        return None
    text = str(raw).strip()
    if not text or text.lower() == "nan":
        return None
    # Remove conteúdo entre parênteses (ex.: '1 (Banda: E5F7BE28)') antes de procurar dígitos
    text_clean = re.sub(r"\([^)]*\)", "", text).strip()
    m = _DIGITS_RE.search(text_clean)
    if not m:
        return None
    num = int(m.group(0))
    return f"ID{num:02d}"


def normalize_sensor_id(raw: Any) -> str | None:
    """Normaliza o ID hexadecimal do sensor Polar H10 (ex.: 'E2AC6321')."""
    if raw is None or (isinstance(raw, float) and np.isnan(raw)):
        return None
    text = str(raw).strip().upper()
    if not text or text == "NAN":
        return None
    m = _HEX8_RE.search(text)
    if m:
        return (m.group(1) or m.group(2)).upper()
    return text


def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def normalize_label_for_match(label: Any) -> str:
    """Normalização usada apenas no cruzamento fallback BORG <-> Registo_Tarefas."""
    if label is None or (isinstance(label, float) and np.isnan(label)):
        return ""
    s = str(label).strip().lower()
    if not s or s == "nan":
        return ""
    s = _strip_accents(s)
    s = re.sub(r"[\s\-]+", "_", s)
    s = re.sub(r"_+", "_", s).strip("_")
    # Correções de desvios reais observados nos questionários
    aliases = {
        "descolamento_vao": "deslocamento_vao",
        "subida_poste": "inicio_subida_poste",
        "preparar_trabalho": "preparacao_trabalho",
        "pre_montagem": "pre_montagem",
    }
    return aliases.get(s, s)


def is_separadores_fase(fase: Any) -> bool:
    """Identifica fases relacionadas com colocação de separadores (inclui variações sem espaço/acento)."""
    if fase is None or (isinstance(fase, float) and np.isnan(fase)):
        return False
    norm = _strip_accents(str(fase)).lower().replace("_", "").replace(" ", "")
    return "colocacaoseparadores" in norm


def is_technical_label(label: Any) -> bool:
    if label is None or (isinstance(label, float) and np.isnan(label)):
        return True
    s = str(label).strip().lower()
    if not s or s == "nan":
        return True
    return s in TECHNICAL_LABELS


def _parse_date_value(val: Any, fallback_date: date | None = None) -> date | None:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return fallback_date
    if isinstance(val, pd.Timestamp):
        return val.date()
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    text = str(val).strip()
    if not text or text.lower() == "nan":
        return fallback_date
    try:
        dt = pd.to_datetime(text, dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.date()
    except Exception:
        pass
    return fallback_date


def _parse_time_value(val: Any) -> time | None:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return None
    if isinstance(val, time):
        return val
    if isinstance(val, (datetime, pd.Timestamp)):
        return val.time()
    if isinstance(val, pd.Timedelta):
        total_s = int(val.total_seconds()) % 86400
        return time(total_s // 3600, (total_s % 3600) // 60, total_s % 60)
    text = str(val).strip()
    if not text or text.lower() == "nan":
        return None
    # Formatos comuns: HH:MM:SS, HH:MM, HH:MM:SS.fff
    for fmt in ("%H:%M:%S", "%H:%M", "%H:%M:%S.%f", "%Hh%M", "%Hh%M:%S"):
        try:
            return datetime.strptime(text, fmt).time()
        except ValueError:
            continue
    # Fallback pandas
    try:
        dt = pd.to_datetime(text, errors="coerce")
        if pd.notna(dt):
            return dt.time()
    except Exception:
        pass
    return None


def _series_to_utc_ns(s: pd.Series) -> np.ndarray:
    """Converte Series datetime (UTC ou aware) explicitamente para int64 em nanosegundos UTC (compatível com pandas 2.x e 3.x)."""
    utc = s.dt.tz_convert("UTC") if getattr(s.dt, "tz", None) is not None else s.dt.tz_localize("UTC")
    if hasattr(utc.dt, "as_unit"):
        utc = utc.dt.as_unit("ns")
    return utc.astype("int64").to_numpy()


def _timestamp_to_utc_ns(ts: pd.Timestamp) -> int:
    """Converte pd.Timestamp aware explicitamente para int64 nanosegundos UTC."""
    u = ts.tz_convert("UTC") if ts.tzinfo is not None else ts.tz_localize("UTC")
    if hasattr(u, "as_unit"):
        u = u.as_unit("ns")
    return int(u.value)


def _combine_to_lisbon(dates: list[date | None], times: list[time | None]) -> pd.Series:
    """Combina listas de data + hora locais e localiza em Europe/Lisbon."""
    naive = []
    for d, t in zip(dates, times):
        if d is None or t is None:
            naive.append(pd.NaT)
        else:
            naive.append(pd.Timestamp(datetime.combine(d, t)))
    s = pd.Series(pd.to_datetime(naive), dtype="datetime64[ns]")
    if s.isna().all():
        return pd.Series([pd.NaT] * len(s), dtype=f"datetime64[ns, {TIMEZONE}]")
    try:
        return s.dt.tz_localize(TIMEZONE, ambiguous="infer", nonexistent="shift_forward")
    except Exception:
        return s.dt.tz_localize(TIMEZONE, ambiguous=False, nonexistent="shift_forward")


def _extract_folder_date(folder_name: str) -> date | None:
    try:
        return datetime.strptime(folder_name, "%Y_%m_%d").date()
    except ValueError:
        return None


def _extract_sensor_from_filename(filename: str) -> str | None:
    stem = Path(filename).stem
    for part in reversed(re.split(r"[_\-\s]+", stem)):
        if re.fullmatch(r"[0-9A-Fa-f]{8}", part):
            return part.upper()
    m = re.search(r"([0-9A-Fa-f]{8})", stem)
    if m and not stem.startswith(m.group(1)):
        return m.group(1).upper()
    return None


def _extract_pid_from_filename(filename: str) -> str | None:
    stem = Path(filename).stem
    m = _ID_PREFIX_RE.search(stem)
    if m:
        return f"ID{int(m.group(2)):02d}"
    m2 = _ID_FILE_RE.search(stem)
    if m2:
        return normalize_participant_id(m2.group(1))
    return None


def _safe_sheet_names(xlsx_path: Path) -> list[str]:
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Filtro de artefactos RR & cálculo de HRV
# ---------------------------------------------------------------------------

def filter_rr_values(
    rr_ms: np.ndarray,
    enabled: bool = True,
    min_rr: float = 300.0,
    max_rr: float = 2000.0,
    max_jump_pct: float = 0.20,
) -> tuple[np.ndarray, np.ndarray, int, int]:
    """
    Aplica filtro de qualidade/artefactos sobre um segmento CONTÍGUO de intervalos RR (ms).

    Retorna:
        (rr_valid, diffs_valid, n_valid, n_total)
    onde `diffs_valid` são as diferenças sucessivas rr[i] - rr[i-1] APENAS entre
    batimentos adjacentes ambos válidos (evitando saltos artificiais sobre artefactos).
    """
    arr = np.asarray(rr_ms, dtype=np.float64)
    arr = arr[np.isfinite(arr)]
    n_total = int(arr.size)
    if n_total == 0:
        empty = np.empty(0, dtype=np.float64)
        return empty, empty, 0, 0

    if not enabled:
        diffs = np.diff(arr) if n_total >= 2 else np.empty(0, dtype=np.float64)
        return arr, diffs, n_total, n_total

    valid = (arr >= min_rr) & (arr <= max_rr)

    if max_jump_pct is not None and max_jump_pct > 0 and n_total >= 2:
        # Calcula salto relativo em relação ao batimento imediatamente anterior válido no range
        prev_in_range = valid[:-1]
        cur_in_range = valid[1:]
        both = prev_in_range & cur_in_range
        rel_jump = np.zeros(n_total - 1, dtype=np.float64)
        rel_jump[both] = np.abs(arr[1:][both] - arr[:-1][both]) / arr[:-1][both]
        # Marca como inválido apenas se exceder o salto máximo
        jump_bad = np.zeros(n_total, dtype=bool)
        jump_bad[1:] = both & (rel_jump > max_jump_pct)
        valid &= ~jump_bad

    n_valid = int(np.count_nonzero(valid))
    rr_valid = arr[valid]

    if n_total >= 2:
        adj_both_valid = valid[:-1] & valid[1:]
        diffs_valid = np.diff(arr)[adj_both_valid]
    else:
        diffs_valid = np.empty(0, dtype=np.float64)

    return rr_valid, diffs_valid, n_valid, n_total


def compute_hrv_from_segments(
    rr_segments: list[np.ndarray],
    enabled: bool = True,
    min_rr: float = 300.0,
    max_rr: float = 2000.0,
    max_jump_pct: float = 0.20,
    min_count: int = MIN_RR_COUNT_FOR_HRV,
) -> dict[str, float]:
    """Calcula RMSSD, SDNN e % RR válidos sobre uma lista de segmentos contíguos."""
    all_rr: list[np.ndarray] = []
    all_diffs: list[np.ndarray] = []
    total_raw = 0
    total_valid = 0

    for seg in rr_segments:
        if seg is None or len(seg) == 0:
            continue
        rr_v, diffs_v, n_v, n_t = filter_rr_values(
            seg, enabled=enabled, min_rr=min_rr, max_rr=max_rr, max_jump_pct=max_jump_pct
        )
        total_raw += n_t
        total_valid += n_v
        if rr_v.size > 0:
            all_rr.append(rr_v)
        if diffs_v.size > 0:
            all_diffs.append(diffs_v)

    pct_valid = (100.0 * total_valid / total_raw) if total_raw > 0 else np.nan

    if total_valid < min_count or not all_rr:
        return {
            "RMSSD_ms": np.nan,
            "SDNN_ms": np.nan,
            "N_RR_Total": float(total_raw),
            "N_RR_Valid": float(total_valid),
            "Pct_RR_Valid": float(pct_valid) if np.isfinite(pct_valid) else np.nan,
        }

    rr_cat = np.concatenate(all_rr)
    sdnn = float(np.std(rr_cat, ddof=1)) if rr_cat.size >= 2 else np.nan

    if all_diffs:
        diffs_cat = np.concatenate(all_diffs)
        rmssd = float(np.sqrt(np.mean(diffs_cat ** 2))) if diffs_cat.size >= 2 else np.nan
    else:
        rmssd = np.nan

    return {
        "RMSSD_ms": rmssd,
        "SDNN_ms": sdnn,
        "N_RR_Total": float(total_raw),
        "N_RR_Valid": float(total_valid),
        "Pct_RR_Valid": float(pct_valid) if np.isfinite(pct_valid) else np.nan,
    }


# ---------------------------------------------------------------------------
# Estruturas de armazenamento do dataset
# ---------------------------------------------------------------------------

@dataclass
class PolarSession:
    recolha: str
    device_id: str | None
    polar_session_raw: str | None
    polar_pid_norm: str | None
    filename_pid_norm: str | None
    source_files: list[str]
    format_type: str  # "offline_h10" | "live_hr"
    has_timestamps: bool
    warnings: list[str] = field(default_factory=list)
    meta: dict[str, Any] = field(default_factory=dict)
    # Arrays ordenados por timestamp (ns UTC)
    hr_ts_ns: np.ndarray = field(default_factory=lambda: np.empty(0, dtype=np.int64))
    hr_bpm: np.ndarray = field(default_factory=lambda: np.empty(0, dtype=np.float32))
    rr_ts_ns: np.ndarray = field(default_factory=lambda: np.empty(0, dtype=np.int64))
    rr_ms: np.ndarray = field(default_factory=lambda: np.empty(0, dtype=np.float32))
    start_local: pd.Timestamp | None = None
    end_local: pd.Timestamp | None = None

    def get_hr_dataframe(self) -> pd.DataFrame:
        if self.hr_ts_ns.size == 0:
            return pd.DataFrame(columns=["timestamp_local", "hr_bpm"])
        ts = pd.to_datetime(self.hr_ts_ns, unit="ns", utc=True).tz_convert(TIMEZONE)
        return pd.DataFrame({"timestamp_local": ts, "hr_bpm": self.hr_bpm.astype(float)})

    def get_rr_dataframe(self) -> pd.DataFrame:
        if self.rr_ts_ns.size == 0:
            return pd.DataFrame(columns=["timestamp_local", "rr_ms"])
        ts = pd.to_datetime(self.rr_ts_ns, unit="ns", utc=True).tz_convert(TIMEZONE)
        return pd.DataFrame({"timestamp_local": ts, "rr_ms": self.rr_ms.astype(float)})


@dataclass
class RecolhaDataset:
    root_path: Path
    recolhas_found: list[str]
    intervals_df: pd.DataFrame
    events_df: pd.DataFrame
    quality_sessions_df: pd.DataFrame
    alerts_df: pd.DataFrame
    polar_sessions: dict[tuple[str, str], PolarSession]
    polar_unmatched_meta: list[dict[str, Any]]
    borg_df: pd.DataFrame
    rof_df: pd.DataFrame
    thermal_df: pd.DataFrame
    sleep_coffee_df: pd.DataFrame
    manifesto_df: pd.DataFrame
    has_separadores: bool
    load_seconds: float = 0.0


# ---------------------------------------------------------------------------
# Leitura de Manifestos
# ---------------------------------------------------------------------------

def load_manifesto(folder: Path) -> tuple[pd.DataFrame, dict[str, dict[str, Any]], dict[str, str], list[dict[str, Any]]]:
    recolha = folder.name
    files = sorted([p for p in folder.glob("manifesto_*.xlsx") if not p.name.startswith("~")])
    if not files:
        return pd.DataFrame(), {}, {}, []

    path = files[0]
    alerts: list[dict[str, Any]] = []
    try:
        sheets = _safe_sheet_names(path)
        sheet_name = "ficheiro_mestre" if "ficheiro_mestre" in sheets else sheets[0]
        df = pd.read_excel(path, sheet_name=sheet_name)
    except Exception as exc:
        alerts.append({
            "Severidade": "Aviso",
            "Recolha": recolha,
            "Participant_ID": "-",
            "Tipo": "MANIFESTO_ERRO",
            "Descrição": f"Falha ao ler {path.name}: {exc}",
        })
        return pd.DataFrame(), {}, {}, alerts

    df = df.dropna(how="all").copy()
    df.columns = [str(c).strip() for c in df.columns]
    df["Recolha"] = recolha

    by_pid: dict[str, dict[str, Any]] = {}
    by_sensor: dict[str, str] = {}

    for _, row in df.iterrows():
        pid_norm = normalize_participant_id(row.get("worker_id"))
        sensor = normalize_sensor_id(row.get("sensor_id"))
        site = row.get("site")
        site_str = "" if pd.isna(site) else str(site).strip()
        # Limpa ".0" de floats inteiros
        if re.fullmatch(r"\d+\.0", site_str):
            site_str = site_str[:-2]
        site_type = "" if pd.isna(row.get("site_type")) else str(row.get("site_type")).strip()
        sess_id = "" if pd.isna(row.get("session_id")) else str(row.get("session_id")).strip()
        issues = "" if pd.isna(row.get("known_issues")) else str(row.get("known_issues")).strip()

        if pid_norm:
            by_pid[pid_norm] = {
                "sensor_id": sensor,
                "site": site_str,
                "site_type": site_type,
                "session_id": sess_id,
                "known_issues": issues,
            }
        if sensor and pid_norm:
            by_sensor[sensor] = pid_norm
        if issues:
            alerts.append({
                "Severidade": "Info",
                "Recolha": recolha,
                "Participant_ID": pid_norm or "-",
                "Tipo": "NOTA_MANIFESTO",
                "Descrição": issues,
            })

    return df, by_pid, by_sensor, alerts


# ---------------------------------------------------------------------------
# Leitura de Registos de Tarefas (Formatos A, B e C)
# ---------------------------------------------------------------------------

def _normalize_task_df_schema(records: list[dict[str, Any]]) -> pd.DataFrame:
    cols = [
        "Recolha", "Data_Str", "Formato_Registo", "Participant_ID", "Participant_ID_Raw",
        "Session_ID", "Poste", "Tipo_Poste", "Sensor_Polar_ID", "Event_ID",
        "Timestamp_Local", "Event_Code", "Fase_Atividade", "Activity_Code",
        "Activity_Label", "Posicao", "Altura_m",
    ]
    if not records:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(records)
    for c in cols:
        if c not in df.columns:
            df[c] = None
    return df[cols]


def _parse_format_a_sheet(df: pd.DataFrame, recolha: str, folder_date: date | None, manifesto_by_pid: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    df = df.dropna(how="all").copy()
    if df.empty:
        return []
    df.columns = [str(c).strip() for c in df.columns]
    if "Horário" not in df.columns and "Hora" not in df.columns:
        return []

    hora_col = "Horário" if "Horário" in df.columns else "Hora"
    dates = [_parse_date_value(v, folder_date) for v in df["Data"]] if "Data" in df.columns else [folder_date] * len(df)
    times = [_parse_time_value(v) for v in df[hora_col]]
    ts_local = _combine_to_lisbon(dates, times)

    records: list[dict[str, Any]] = []
    for idx, (_, row) in enumerate(df.iterrows()):
        ts = ts_local.iloc[idx]
        if pd.isna(ts):
            continue
        pid_raw = row.get("Participant_ID")
        pid_norm = normalize_participant_id(pid_raw)
        if not pid_norm:
            continue
        man = manifesto_by_pid.get(pid_norm, {})
        sensor = normalize_sensor_id(row.get("Sensor_Polar_ID")) or man.get("sensor_id")
        poste_val = row.get("Poste")
        poste_str = man.get("site", "") if (poste_val is None or pd.isna(poste_val)) else str(poste_val).strip()
        if re.fullmatch(r"\d+\.0", poste_str):
            poste_str = poste_str[:-2]
        tipo_poste = row.get("Tipo_Poste")
        tipo_str = man.get("site_type", "") if (tipo_poste is None or pd.isna(tipo_poste)) else str(tipo_poste).strip()

        def _clean_str(val: Any) -> str:
            if val is None or (isinstance(val, float) and np.isnan(val)):
                return ""
            s = str(val).strip()
            return "" if s.lower() == "nan" else s

        altura_col = next((c for c in ("Altura(m)", "Altura_m", "altura_m", "altura_metros") if c in df.columns), None)
        altura_val = pd.to_numeric(row.get(altura_col), errors="coerce") if altura_col else np.nan
        pos_col = next((c for c in ("Posicao", "Posição", "local/posição") if c in df.columns), None)

        d_val = dates[idx]
        records.append({
            "Recolha": recolha,
            "Data_Str": d_val.strftime("%Y-%m-%d") if d_val else recolha.replace("_", "-"),
            "Formato_Registo": "A_Atual",
            "Participant_ID": pid_norm,
            "Participant_ID_Raw": _clean_str(pid_raw),
            "Session_ID": _clean_str(row.get("Session_ID")) or man.get("session_id") or recolha,
            "Poste": poste_str,
            "Tipo_Poste": tipo_str,
            "Sensor_Polar_ID": sensor,
            "Event_ID": _clean_str(row.get("Event_ID")),
            "Timestamp_Local": ts,
            "Event_Code": _clean_str(row.get("Event_Code")),
            "Fase_Atividade": _clean_str(row.get("Fase_Atividade")),
            "Activity_Code": _clean_str(row.get("Activity_Code")),
            "Activity_Label": _clean_str(row.get("Activity_Label")),
            "Posicao": _clean_str(row.get(pos_col)) if pos_col else "",
            "Altura_m": float(altura_val) if pd.notna(altura_val) else np.nan,
        })
    return records


def _parse_format_b_file(
    xlsx_path: Path,
    recolha: str,
    folder_date: date | None,
    manifesto_by_pid: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    # Extrai ID SEMPRE do nome do ficheiro (evita bug real: 2026_07_08 ..._id08.xlsx tem folha chamada 'id05')
    pid_norm = _extract_pid_from_filename(xlsx_path.name)
    sheets = _safe_sheet_names(xlsx_path)
    data_sheet = next((s for s in sheets if s.strip().lower() != "especificacao"), None)
    if not data_sheet:
        return []
    df = pd.read_excel(xlsx_path, sheet_name=data_sheet).dropna(how="all")
    if df.empty:
        return []
    df.columns = [str(c).strip() for c in df.columns]
    cols_lower = {c.lower(): c for c in df.columns}
    hora_col = cols_lower.get("hora") or cols_lower.get("horário")
    if not hora_col:
        return []

    if not pid_norm:
        pid_norm = normalize_participant_id(data_sheet)
    if not pid_norm:
        return []

    man = manifesto_by_pid.get(pid_norm, {})
    dates = [folder_date] * len(df)
    times = [_parse_time_value(v) for v in df[hora_col]]
    ts_local = _combine_to_lisbon(dates, times)

    sess_col = cols_lower.get("session_id")
    fase_col = cols_lower.get("fase_atividade")
    label_col = cols_lower.get("label_evento") or cols_lower.get("activity_label")
    pos_col = next((c for c in df.columns if "posi" in c.lower() or "local" in c.lower()), None)
    altura_col = next((c for c in df.columns if "altura" in c.lower()), None)

    def _clean(val: Any) -> str:
        if val is None or (isinstance(val, float) and np.isnan(val)):
            return ""
        s = str(val).strip()
        return "" if s.lower() == "nan" else s

    records: list[dict[str, Any]] = []
    for idx, (_, row) in enumerate(df.iterrows()):
        ts = ts_local.iloc[idx]
        if pd.isna(ts):
            continue
        label = _clean(row.get(label_col)) if label_col else ""
        altura_val = pd.to_numeric(row.get(altura_col), errors="coerce") if altura_col else np.nan
        records.append({
            "Recolha": recolha,
            "Data_Str": folder_date.strftime("%Y-%m-%d") if folder_date else recolha.replace("_", "-"),
            "Formato_Registo": "B_Legado",
            "Participant_ID": pid_norm,
            "Participant_ID_Raw": pid_norm,
            "Session_ID": _clean(row.get(sess_col)) if sess_col else (man.get("session_id") or recolha),
            "Poste": man.get("site", ""),
            "Tipo_Poste": man.get("site_type", ""),
            "Sensor_Polar_ID": man.get("sensor_id"),
            "Event_ID": f"L{idx + 1}",
            "Timestamp_Local": ts,
            "Event_Code": "ACTIVITY_CHANGE",
            "Fase_Atividade": _clean(row.get(fase_col)) if fase_col else "",
            "Activity_Code": "",
            "Activity_Label": label,
            "Posicao": _clean(row.get(pos_col)) if pos_col else "",
            "Altura_m": float(altura_val) if pd.notna(altura_val) else np.nan,
        })
    return records


def _parse_format_c_pilot(xlsx_path: Path, recolha: str, folder_date: date | None) -> list[dict[str, Any]]:
    """Lê o formato piloto 2026_06_09 (cabeçalho chave-valor 'REGISTO DE TAREFAS' + 'Hora | Tarefa')."""
    sheets = _safe_sheet_names(xlsx_path)
    records: list[dict[str, Any]] = []

    for s in sheets:
        if s.strip().lower() == "especificacao":
            continue
        raw = pd.read_excel(xlsx_path, sheet_name=s, header=None)
        if raw.empty or raw.shape[1] < 2:
            continue

        row_date = folder_date
        pid_raw = s
        sensor: str | None = None
        poste = ""
        header_idx = None

        for i in range(min(15, len(raw))):
            k = "" if pd.isna(raw.iat[i, 0]) else str(raw.iat[i, 0]).strip().lower()
            v = raw.iat[i, 1]
            if k == "data":
                row_date = _parse_date_value(v, folder_date)
            elif k == "id":
                pid_raw = "" if pd.isna(v) else str(v).strip()
                bm = _BAND_RE.search(pid_raw)
                if bm:
                    sensor = bm.group(1).upper()
            elif "poste" in k:
                poste = "" if pd.isna(v) else str(v).strip()
                if re.fullmatch(r"\d+\.0", poste):
                    poste = poste[:-2]
            elif k == "hora":
                header_idx = i
                break

        if header_idx is None:
            continue

        pid_norm = normalize_participant_id(pid_raw) or normalize_participant_id(s)
        if not pid_norm:
            continue

        sub = raw.iloc[header_idx + 1:, :2].copy()
        sub.columns = ["Hora", "Tarefa"]
        sub = sub.dropna(how="all")
        times = [_parse_time_value(v) for v in sub["Hora"]]
        dates = [row_date] * len(sub)
        ts_local = _combine_to_lisbon(dates, times)

        for idx, (_, row) in enumerate(sub.iterrows()):
            ts = ts_local.iloc[idx]
            if pd.isna(ts):
                continue
            label = "" if pd.isna(row["Tarefa"]) else str(row["Tarefa"]).strip()
            if not label:
                continue
            records.append({
                "Recolha": recolha,
                "Data_Str": row_date.strftime("%Y-%m-%d") if row_date else recolha.replace("_", "-"),
                "Formato_Registo": "C_Piloto",
                "Participant_ID": pid_norm,
                "Participant_ID_Raw": pid_raw,
                "Session_ID": f"{recolha}_piloto",
                "Poste": poste,
                "Tipo_Poste": "",
                "Sensor_Polar_ID": sensor,
                "Event_ID": f"P{idx + 1}",
                "Timestamp_Local": ts,
                "Event_Code": "ACTIVITY_CHANGE",
                "Fase_Atividade": "PILOTO",
                "Activity_Code": "",
                "Activity_Label": label,
                "Posicao": "",
                "Altura_m": np.nan,
            })
    return records


def load_tasks_for_folder(
    folder: Path,
    manifesto_by_pid: dict[str, dict[str, Any]],
) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    recolha = folder.name
    folder_date = _extract_folder_date(recolha)
    alerts: list[dict[str, Any]] = []
    all_records: list[dict[str, Any]] = []

    xlsx_files = sorted([
        p for p in folder.glob("*.xlsx")
        if not p.name.startswith("~")
        and p.name.lower().startswith("registo")
        and "anemometro" not in p.name.lower()
        and "wbgt" not in p.name.lower()
    ])

    for path in xlsx_files:
        try:
            if path.name.lower().startswith("registo_tarefas"):
                sheets = _safe_sheet_names(path)
                # Deteta formato piloto (2026_06_09) verificando primeira célula da primeira folha
                sample = pd.read_excel(path, sheet_name=sheets[0], nrows=4)
                first_col_name = str(sample.columns[0]).strip().upper()
                if "REGISTO DE TAREFAS" in first_col_name:
                    all_records.extend(_parse_format_c_pilot(path, recolha, folder_date))
                else:
                    for s in sheets:
                        if s.strip().lower() == "especificacao":
                            continue
                        df = pd.read_excel(path, sheet_name=s)
                        all_records.extend(_parse_format_a_sheet(df, recolha, folder_date, manifesto_by_pid))
            else:
                all_records.extend(_parse_format_b_file(path, recolha, folder_date, manifesto_by_pid))
        except Exception as exc:
            alerts.append({
                "Severidade": "Erro",
                "Recolha": recolha,
                "Participant_ID": "-",
                "Tipo": "REGISTO_ERRO",
                "Descrição": f"Erro ao processar {path.name}: {exc}",
            })

    return _normalize_task_df_schema(all_records), alerts


# ---------------------------------------------------------------------------
# Leitura de ficheiros Polar H10 (Offline H10 e Live Stream legado)
# ---------------------------------------------------------------------------

def _parse_polar_header_and_format(csv_path: Path) -> tuple[dict[str, str], list[str], str | None]:
    meta: dict[str, str] = {}
    warnings: list[str] = []
    header_line: str | None = None
    with open(csv_path, "r", encoding="utf-8", errors="replace") as fh:
        for line in fh:
            clean = line.replace("\x00", "").strip()
            if not clean:
                continue
            if clean.startswith("#"):
                body = clean[1:].strip()
                if body.upper().startswith("WARNING"):
                    warnings.append(body)
                elif ":" in body:
                    k, v = body.split(":", 1)
                    meta[k.strip()] = v.strip()
            else:
                header_line = clean
                break
    return meta, warnings, header_line


def load_polar_for_folder(
    folder: Path,
) -> tuple[dict[tuple[str, str], PolarSession], list[dict[str, Any]], list[dict[str, Any]]]:
    """
    Lê todos os CSVs Polar de HR/RR de uma pasta (ignora _acc.csv e _ecg.csv).
    Devolve:
      - polar_sessions: dict[(recolha, device_id)] -> PolarSession
      - unmatched_meta: lista de metadados de CSVs sem device_id ou sem timestamp
      - alerts: alertas detetados na leitura
    """
    recolha = folder.name
    csv_files = sorted([
        p for p in folder.rglob("*.csv")
        if not (p.name.lower().endswith("_acc.csv") or p.name.lower().endswith("_ecg.csv"))
    ])

    grouped: dict[str, list[dict[str, Any]]] = {}
    unmatched_meta: list[dict[str, Any]] = []
    alerts: list[dict[str, Any]] = []

    for csv_path in csv_files:
        try:
            meta, warnings, header_line = _parse_polar_header_and_format(csv_path)
            if not header_line:
                continue
            cols_hdr = [c.strip().lower() for c in header_line.split(",")]
            dev_id = normalize_sensor_id(meta.get("Device")) or _extract_sensor_from_filename(csv_path.name)
            polar_sess_raw = meta.get("Session")
            polar_pid = normalize_participant_id(polar_sess_raw) if polar_sess_raw else None
            fn_pid = _extract_pid_from_filename(csv_path.name)

            # Formato 1: Offline H10 (index,timestamp_utc,elapsed_ms,rr_ms,hr_bpm)
            if "timestamp_utc" in cols_hdr and "hr_bpm" in cols_hdr:
                fmt = "offline_h10"
                df = pd.read_csv(
                    csv_path,
                    comment="#",
                    usecols=lambda c: c.strip().lower() in {"timestamp_utc", "rr_ms", "hr_bpm"},
                    low_memory=False,
                )
                df.columns = [c.strip().lower() for c in df.columns]
                if df.empty or df["timestamp_utc"].isna().all():
                    msg = f"{csv_path.relative_to(folder)}: sem timestamps UTC"
                    if warnings:
                        msg += f" ({'; '.join(warnings)})"
                    alerts.append({
                        "Severidade": "Erro",
                        "Recolha": recolha,
                        "Participant_ID": polar_pid or fn_pid or "-",
                        "Tipo": "POLAR_SEM_TIMESTAMP",
                        "Descrição": msg,
                    })
                    unmatched_meta.append({
                        "Recolha": recolha,
                        "File": str(csv_path.relative_to(folder)),
                        "Device": dev_id,
                        "Session": polar_sess_raw,
                        "Warnings": "; ".join(warnings),
                        "Rows": len(df),
                    })
                    continue

                ts = pd.to_datetime(df["timestamp_utc"], utc=True, errors="coerce")
                hr = pd.to_numeric(df["hr_bpm"], errors="coerce")
                rr = pd.to_numeric(df["rr_ms"], errors="coerce")
                valid_ts = ts.notna()
                ts_ns = _series_to_utc_ns(ts[valid_ts])
                hr_arr = hr[valid_ts].to_numpy(dtype=np.float32)
                rr_arr = rr[valid_ts].to_numpy(dtype=np.float32)
                rr_valid_mask = np.isfinite(rr_arr) & (rr_arr > 0)
                rr_ts_ns = ts_ns[rr_valid_mask]
                rr_vals = rr_arr[rr_valid_mask]

            # Formato 2: Live stream legado (timestamp,hr,rr_ms,contact)
            elif "timestamp" in cols_hdr and "hr" in cols_hdr:
                fmt = "live_hr"
                df = pd.read_csv(
                    csv_path,
                    comment="#",
                    usecols=lambda c: c.strip().lower() in {"timestamp", "hr", "rr_ms", "contact"},
                    low_memory=False,
                )
                df.columns = [c.strip().lower() for c in df.columns]
                if df.empty:
                    continue
                ts_num = pd.to_numeric(df["timestamp"], errors="coerce")
                valid_ts = ts_num.notna()
                ts_ns = (ts_num[valid_ts].to_numpy(dtype=np.int64)) * 1_000_000
                hr_arr = pd.to_numeric(df.loc[valid_ts, "hr"], errors="coerce").to_numpy(dtype=np.float32)

                # Expande valores rr_ms separados por '|' preservando o timestamp da linha
                if "rr_ms" in df.columns:
                    rr_col = df.loc[valid_ts, "rr_ms"]
                    rr_ts_list: list[int] = []
                    rr_val_list: list[float] = []
                    for t_val, cell in zip(ts_ns, rr_col):
                        if pd.isna(cell):
                            continue
                        s_cell = str(cell).strip()
                        if not s_cell:
                            continue
                        for tok in s_cell.split("|"):
                            tok = tok.strip()
                            if not tok:
                                continue
                            try:
                                rr_ts_list.append(int(t_val))
                                rr_val_list.append(float(tok))
                            except ValueError:
                                continue
                    rr_ts_ns = np.asarray(rr_ts_list, dtype=np.int64)
                    rr_vals = np.asarray(rr_val_list, dtype=np.float32)
                else:
                    rr_ts_ns = np.empty(0, dtype=np.int64)
                    rr_vals = np.empty(0, dtype=np.float32)
            else:
                alerts.append({
                    "Severidade": "Aviso",
                    "Recolha": recolha,
                    "Participant_ID": polar_pid or fn_pid or "-",
                    "Tipo": "POLAR_FORMATO_DESCONHECIDO",
                    "Descrição": f"{csv_path.name}: cabeçalho não reconhecido ({header_line[:60]})",
                })
                continue

            if not dev_id:
                alerts.append({
                    "Severidade": "Aviso",
                    "Recolha": recolha,
                    "Participant_ID": polar_pid or fn_pid or "-",
                    "Tipo": "POLAR_SEM_DEVICE",
                    "Descrição": f"{csv_path.name}: não foi possível determinar o ID do sensor.",
                })
                continue

            grouped.setdefault(dev_id, []).append({
                "file": str(csv_path.relative_to(folder)),
                "fmt": fmt,
                "polar_sess_raw": polar_sess_raw,
                "polar_pid": polar_pid,
                "fn_pid": fn_pid,
                "warnings": warnings,
                "meta": meta,
                "hr_ts_ns": ts_ns,
                "hr_bpm": hr_arr,
                "rr_ts_ns": rr_ts_ns,
                "rr_ms": rr_vals,
            })

        except Exception as exc:
            alerts.append({
                "Severidade": "Erro",
                "Recolha": recolha,
                "Participant_ID": "-",
                "Tipo": "POLAR_ERRO_LEITURA",
                "Descrição": f"Erro ao ler {csv_path.name}: {exc}",
            })

    polar_sessions: dict[tuple[str, str], PolarSession] = {}
    for dev_id, parts in grouped.items():
        hr_ts = np.concatenate([p["hr_ts_ns"] for p in parts]) if parts else np.empty(0, dtype=np.int64)
        hr_val = np.concatenate([p["hr_bpm"] for p in parts]) if parts else np.empty(0, dtype=np.float32)
        if hr_ts.size > 0:
            order = np.argsort(hr_ts, kind="mergesort")
            hr_ts = hr_ts[order]
            hr_val = hr_val[order]

        rr_ts_parts = [p["rr_ts_ns"] for p in parts if p["rr_ts_ns"].size > 0]
        rr_val_parts = [p["rr_ms"] for p in parts if p["rr_ms"].size > 0]
        if rr_ts_parts:
            rr_ts = np.concatenate(rr_ts_parts)
            rr_val = np.concatenate(rr_val_parts)
            order_rr = np.argsort(rr_ts, kind="mergesort")
            rr_ts = rr_ts[order_rr]
            rr_val = rr_val[order_rr]
        else:
            rr_ts = np.empty(0, dtype=np.int64)
            rr_val = np.empty(0, dtype=np.float32)

        first_p = parts[0]
        polar_pid = next((p["polar_pid"] for p in parts if p["polar_pid"]), None)
        fn_pid = next((p["fn_pid"] for p in parts if p["fn_pid"]), None)
        sess_raw = next((p["polar_sess_raw"] for p in parts if p["polar_sess_raw"]), None)
        all_warnings = [w for p in parts for w in p["warnings"]]

        start_local = pd.Timestamp(hr_ts[0], unit="ns", tz="UTC").tz_convert(TIMEZONE) if hr_ts.size > 0 else None
        end_local = pd.Timestamp(hr_ts[-1], unit="ns", tz="UTC").tz_convert(TIMEZONE) if hr_ts.size > 0 else None

        polar_sessions[(recolha, dev_id)] = PolarSession(
            recolha=recolha,
            device_id=dev_id,
            polar_session_raw=sess_raw,
            polar_pid_norm=polar_pid,
            filename_pid_norm=fn_pid,
            source_files=[p["file"] for p in parts],
            format_type=first_p["fmt"],
            has_timestamps=hr_ts.size > 0,
            warnings=all_warnings,
            meta=first_p["meta"],
            hr_ts_ns=hr_ts,
            hr_bpm=hr_val,
            rr_ts_ns=rr_ts,
            rr_ms=rr_val,
            start_local=start_local,
            end_local=end_local,
        )

    return polar_sessions, unmatched_meta, alerts


# ---------------------------------------------------------------------------
# Leitura de Questionários de Terreno
# ---------------------------------------------------------------------------

def load_questionnaires_for_folder(folder: Path) -> dict[str, pd.DataFrame]:
    recolha = folder.name
    folder_date = _extract_folder_date(recolha)
    files = sorted([p for p in folder.glob("Question*Terreno*.xlsx") if not p.name.startswith("~")])
    out = {k: pd.DataFrame() for k in ("BORG", "ROF", "THERMAL", "SLEEP_COFFEE")}
    if not files:
        return out

    path = files[0]
    try:
        sheets = _safe_sheet_names(path)
    except Exception:
        return out

    for key in ("BORG", "ROF", "THERMAL", "SLEEP_COFFEE"):
        if key not in sheets:
            continue
        try:
            df = pd.read_excel(path, sheet_name=key).dropna(how="all").copy()
            if df.empty:
                continue
            df.columns = [str(c).strip() for c in df.columns]
            df["Recolha"] = recolha
            if "Participant_ID" in df.columns:
                df["Participant_ID_Raw"] = df["Participant_ID"].astype(str).str.strip()
                df["Participant_ID"] = df["Participant_ID"].apply(normalize_participant_id)
            else:
                df["Participant_ID"] = None

            dates = [_parse_date_value(v, folder_date) for v in df["Data"]] if "Data" in df.columns else [folder_date] * len(df)
            times = [_parse_time_value(v) for v in df["Horário"]] if "Horário" in df.columns else [None] * len(df)
            df["Timestamp_Local"] = _combine_to_lisbon(dates, times)
            if "Horário" in df.columns:
                df["Horário"] = [t.strftime("%H:%M:%S") if t is not None else "" for t in times]

            if key == "BORG":
                score_col = next((c for c in df.columns if "pontua" in c.lower() or "borg" in c.lower()), None)
                label_col = next((c for c in df.columns if "label" in c.lower()), None)
                df["Borg_Score"] = pd.to_numeric(df[score_col], errors="coerce") if score_col else np.nan
                df["Atividade_Label"] = df[label_col].astype(str).str.strip() if label_col else ""
                df["Atividade_Label_Norm"] = df["Atividade_Label"].apply(normalize_label_for_match)
                if "Event_ID" in df.columns:
                    df["Event_ID"] = df["Event_ID"].apply(lambda v: "" if pd.isna(v) else str(v).strip())
                else:
                    df["Event_ID"] = ""
            elif key == "ROF":
                rof_col = next((c for c in df.columns if "rof" in c.lower() or "fadiga" in c.lower()), None)
                df["ROF_Score"] = pd.to_numeric(df[rof_col], errors="coerce") if rof_col else np.nan
            elif key == "SLEEP_COFFEE":
                for col in df.columns:
                    if any(w in col.lower() for w in ("café", "cafe", "hora", "sono")):
                        if col != "Horário":
                            df[col] = pd.to_numeric(df[col], errors="coerce")

            out[key] = df
        except Exception:
            continue

    return out


# ---------------------------------------------------------------------------
# Construção do Dataset completo + Alinhamento Temporal
# ---------------------------------------------------------------------------

def build_dataset(root_path: str | Path) -> RecolhaDataset:
    t0 = datetime.now()
    root = Path(root_path)
    date_folders = sorted([p for p in root.iterdir() if p.is_dir() and _DATE_FOLDER_RE.match(p.name)])
    recolhas_found = [p.name for p in date_folders]

    all_events: list[pd.DataFrame] = []
    all_manifestos: list[pd.DataFrame] = []
    all_alerts: list[dict[str, Any]] = []
    all_polar: dict[tuple[str, str], PolarSession] = {}
    all_unmatched_meta: list[dict[str, Any]] = []
    manifesto_notes_by_key: dict[tuple[str, str], str] = {}
    q_lists: dict[str, list[pd.DataFrame]] = {k: [] for k in ("BORG", "ROF", "THERMAL", "SLEEP_COFFEE")}
    q_recolhas: set[str] = set()

    for folder in date_folders:
        recolha = folder.name
        man_df, man_by_pid, _man_by_sensor, man_alerts = load_manifesto(folder)
        if not man_df.empty:
            all_manifestos.append(man_df)
        for pid, info in man_by_pid.items():
            if info.get("known_issues"):
                manifesto_notes_by_key[(recolha, pid)] = info["known_issues"]
        all_alerts.extend(man_alerts)

        tasks_df, task_alerts = load_tasks_for_folder(folder, man_by_pid)
        all_alerts.extend(task_alerts)
        if not tasks_df.empty:
            all_events.append(tasks_df)

        polar_dict, unmatched_meta, polar_alerts = load_polar_for_folder(folder)
        all_polar.update(polar_dict)
        all_unmatched_meta.extend(unmatched_meta)
        all_alerts.extend(polar_alerts)

        if tasks_df.empty and (polar_dict or unmatched_meta):
            all_alerts.append({
                "Severidade": "Aviso",
                "Recolha": recolha,
                "Participant_ID": "-",
                "Tipo": "SEM_REGISTO_TAREFAS",
                "Descrição": f"Existem {len(polar_dict)} sessão(ões) Polar com dados, mas nenhum ficheiro de Registo de Tarefas nesta pasta.",
            })

        qs = load_questionnaires_for_folder(folder)
        if any(not df.empty for df in qs.values()):
            q_recolhas.add(recolha)
        for k, df in qs.items():
            if not df.empty:
                q_lists[k].append(df)

    events_df = pd.concat(all_events, ignore_index=True) if all_events else _normalize_task_df_schema([])
    manifesto_df = pd.concat(all_manifestos, ignore_index=True) if all_manifestos else pd.DataFrame()
    borg_df = pd.concat(q_lists["BORG"], ignore_index=True) if q_lists["BORG"] else pd.DataFrame()
    rof_df = pd.concat(q_lists["ROF"], ignore_index=True) if q_lists["ROF"] else pd.DataFrame()
    thermal_df = pd.concat(q_lists["THERMAL"], ignore_index=True) if q_lists["THERMAL"] else pd.DataFrame()
    sleep_df = pd.concat(q_lists["SLEEP_COFFEE"], ignore_index=True) if q_lists["SLEEP_COFFEE"] else pd.DataFrame()

    # Alinhamento temporal: constrói intervalos entre eventos consecutivos do mesmo (Recolha, Participant_ID, Session_ID)
    interval_rows: list[dict[str, Any]] = []
    quality_rows: list[dict[str, Any]] = []

    if not events_df.empty:
        events_sorted = events_df.sort_values(
            ["Recolha", "Participant_ID", "Session_ID", "Timestamp_Local"],
            kind="mergesort",
        ).reset_index(drop=True)

        # Primeiro, auditoria por (Recolha, Participant_ID)
        for (recolha, pid), grp_p in events_sorted.groupby(["Recolha", "Participant_ID"], sort=True):
            sensors = [s for s in grp_p["Sensor_Polar_ID"].dropna().unique().tolist() if s]
            sensor_id = sensors[0] if sensors else None
            postes = sorted({str(x).strip() for x in grp_p["Poste"].dropna().tolist() if str(x).strip()})
            tipos_poste = sorted({str(x).strip() for x in grp_p["Tipo_Poste"].dropna().tolist() if str(x).strip()})
            fases = sorted({str(x).strip() for x in grp_p["Fase_Atividade"].dropna().tolist() if str(x).strip()})
            task_start = grp_p["Timestamp_Local"].min()
            task_end = grp_p["Timestamp_Local"].max()
            task_dur_s = (task_end - task_start).total_seconds() if pd.notna(task_start) and pd.notna(task_end) else 0.0
            n_events = len(grp_p)
            fmt_reg = grp_p["Formato_Registo"].iloc[0]

            # Match por (Recolha, Sensor_Polar_ID == Device)
            ps: PolarSession | None = all_polar.get((recolha, sensor_id)) if sensor_id else None
            polar_has_unmatched_ts_err = any(
                u["Recolha"] == recolha for u in all_unmatched_meta
            )

            id_validation = "N/A"
            match_status = "SEM_POLAR"
            coverage_pct = 0.0
            n_hr_total = 0
            n_rr_total = 0
            polar_id_shown = "-"
            polar_files = "-"
            polar_start_str = "-"
            polar_end_str = "-"
            pct_rr_valid_session = np.nan

            if ps is None:
                if polar_has_unmatched_ts_err:
                    match_status = "POLAR_SEM_TIMESTAMP"
                else:
                    match_status = "SEM_POLAR"
                    all_alerts.append({
                        "Severidade": "Erro",
                        "Recolha": recolha,
                        "Participant_ID": pid,
                        "Tipo": "SEM_POLAR",
                        "Descrição": f"Registo de tarefas encontrado (sensor {sensor_id or 'N/D'}), mas nenhum ficheiro Polar correspondente.",
                    })
            else:
                n_hr_total = int(ps.hr_ts_ns.size)
                n_rr_total = int(ps.rr_ts_ns.size)
                polar_files = ", ".join(ps.source_files)
                polar_start_str = ps.start_local.strftime("%H:%M:%S") if ps.start_local is not None else "-"
                polar_end_str = ps.end_local.strftime("%H:%M:%S") if ps.end_local is not None else "-"

                # Validação P014 <-> ID14 usando # Session: ou prefixo do ficheiro quando # Session: for genérico (ex.: 'sessao')
                if ps.polar_pid_norm:
                    polar_id_shown = ps.polar_pid_norm
                    if ps.polar_pid_norm == pid:
                        id_validation = "Validado (Session)"
                    else:
                        id_validation = f"DIVERGENTE ({ps.polar_pid_norm})"
                elif ps.filename_pid_norm:
                    polar_id_shown = f"{ps.filename_pid_norm} (ficheiro)"
                    if ps.filename_pid_norm == pid:
                        id_validation = "Validado (Ficheiro)"
                    else:
                        id_validation = f"DIVERGENTE ({ps.filename_pid_norm})"
                else:
                    polar_id_shown = ps.polar_session_raw or "N/D"
                    id_validation = "Sem ID no cabeçalho"

                # Cobertura temporal baseada na sobreposição entre intervalo do registo e gravação Polar
                if task_dur_s > 0 and ps.start_local is not None and ps.end_local is not None:
                    ov_start = max(task_start, ps.start_local)
                    ov_end = min(task_end, ps.end_local)
                    ov_s = max(0.0, (ov_end - ov_start).total_seconds())
                    coverage_pct = min(100.0, 100.0 * ov_s / task_dur_s)

                # % RR válidos com filtro padrão
                if ps.rr_ms.size > 0:
                    _, _, n_v, n_t = filter_rr_values(ps.rr_ms, enabled=True)
                    pct_rr_valid_session = 100.0 * n_v / n_t if n_t > 0 else np.nan

                if "DIVERGENTE" in id_validation:
                    match_status = "ID_DIVERGENTE"
                    all_alerts.append({
                        "Severidade": "Erro",
                        "Recolha": recolha,
                        "Participant_ID": pid,
                        "Tipo": "ID_DIVERGENTE",
                        "Descrição": f"Sensor {sensor_id} coincide, mas ID Polar ({polar_id_shown}) diverge do registo ({pid}).",
                    })
                elif coverage_pct < 80.0:
                    match_status = "COBERTURA_PARCIAL"
                    all_alerts.append({
                        "Severidade": "Aviso",
                        "Recolha": recolha,
                        "Participant_ID": pid,
                        "Tipo": "COBERTURA_PARCIAL",
                        "Descrição": (
                            f"Cobertura de apenas {coverage_pct:.1f}% "
                            f"(Tarefas: {task_start.strftime('%H:%M')}-{task_end.strftime('%H:%M')} vs "
                            f"Polar: {polar_start_str[:5]}-{polar_end_str[:5]})."
                        ),
                    })
                else:
                    match_status = "OK"

            quality_rows.append({
                "Recolha": recolha,
                "Participant_ID": pid,
                "Poste": ", ".join(postes) or "-",
                "Tipo_Poste": ", ".join(tipos_poste) or "-",
                "Sensor_Polar_ID": sensor_id or "-",
                "ID_Polar": polar_id_shown,
                "Validacao_ID": id_validation,
                "Estado_Match": match_status,
                "Cobertura_%": round(coverage_pct, 1),
                "Amostras_HR": n_hr_total,
                "Amostras_RR": n_rr_total,
                "RR_Validos_%": round(pct_rr_valid_session, 1) if np.isfinite(pct_rr_valid_session) else np.nan,
                "N_Eventos": n_events,
                "Tarefas_Inicio": task_start.strftime("%H:%M:%S") if pd.notna(task_start) else "-",
                "Tarefas_Fim": task_end.strftime("%H:%M:%S") if pd.notna(task_end) else "-",
                "Polar_Inicio": polar_start_str,
                "Polar_Fim": polar_end_str,
                "Formato_Registo": fmt_reg,
                "Tem_Questionarios": "Sim" if recolha in q_recolhas else "Não",
                "Fases": ", ".join(fases) or "-",
                "Ficheiros_Polar": polar_files,
                "Notas_Manifesto": manifesto_notes_by_key.get((recolha, pid), ""),
            })

        # Construção dos intervalos de tarefas por (Recolha, Participant_ID, Session_ID)
        for (recolha, pid, sess_id), grp in events_sorted.groupby(["Recolha", "Participant_ID", "Session_ID"], sort=True):
            grp = grp.reset_index(drop=True)
            sensor_id = next((s for s in grp["Sensor_Polar_ID"].dropna().tolist() if s), None)
            ps = all_polar.get((recolha, sensor_id)) if sensor_id else None
            has_hr = ps is not None and ps.hr_ts_ns.size > 0
            has_rr = ps is not None and ps.rr_ts_ns.size > 0
            hr_ts_arr = ps.hr_ts_ns if has_hr else None
            rr_ts_arr = ps.rr_ts_ns if has_rr else None
            hr_val_arr = ps.hr_bpm if has_hr else None

            n = len(grp)
            for i in range(n - 1):
                row = grp.iloc[i]
                label = str(row["Activity_Label"]).strip() if pd.notna(row["Activity_Label"]) else ""
                if not label or label.lower() == "nan":
                    continue
                t_start = row["Timestamp_Local"]
                t_end = grp.iloc[i + 1]["Timestamp_Local"]
                if pd.isna(t_start) or pd.isna(t_end):
                    continue
                dur_s = (t_end - t_start).total_seconds()
                if dur_s <= 0:
                    continue

                t0_ns = _timestamp_to_utc_ns(t_start)
                t1_ns = _timestamp_to_utc_ns(t_end)

                hr_i0 = hr_i1 = 0
                rr_i0 = rr_i1 = 0
                hr_mean = hr_median = hr_std = hr_min = hr_max = np.nan
                n_hr = 0

                if has_hr and hr_ts_arr is not None and hr_val_arr is not None:
                    hr_i0 = int(np.searchsorted(hr_ts_arr, t0_ns, side="left"))
                    hr_i1 = int(np.searchsorted(hr_ts_arr, t1_ns, side="left"))
                    if hr_i1 > hr_i0:
                        seg_hr = hr_val_arr[hr_i0:hr_i1]
                        seg_hr = seg_hr[np.isfinite(seg_hr) & (seg_hr >= 30) & (seg_hr <= 220)]
                        n_hr = int(seg_hr.size)
                        if n_hr > 0:
                            hr_mean = float(np.mean(seg_hr))
                            hr_median = float(np.median(seg_hr))
                            hr_std = float(np.std(seg_hr, ddof=1)) if n_hr >= 2 else 0.0
                            hr_min = float(np.min(seg_hr))
                            hr_max = float(np.max(seg_hr))

                if has_rr and rr_ts_arr is not None:
                    rr_i0 = int(np.searchsorted(rr_ts_arr, t0_ns, side="left"))
                    rr_i1 = int(np.searchsorted(rr_ts_arr, t1_ns, side="left"))

                interval_rows.append({
                    "Recolha": recolha,
                    "Data_Str": row["Data_Str"],
                    "Participant_ID": pid,
                    "Session_ID": sess_id,
                    "Poste": row["Poste"],
                    "Tipo_Poste": row["Tipo_Poste"],
                    "Sensor_Polar_ID": sensor_id or "",
                    "Event_ID": row["Event_ID"],
                    "Event_Code": row["Event_Code"],
                    "Fase_Atividade": row["Fase_Atividade"] or "(Sem fase)",
                    "Activity_Code": row["Activity_Code"],
                    "Activity_Label": label,
                    "Activity_Label_Norm": normalize_label_for_match(label),
                    "Is_Technical": is_technical_label(label),
                    "Is_Separadores": is_separadores_fase(row["Fase_Atividade"]),
                    "Posicao": row["Posicao"],
                    "Altura_m": row["Altura_m"],
                    "Start_Time": t_start,
                    "End_Time": t_end,
                    "Duration_s": float(dur_s),
                    "Periodo": "Manhã (<13h)" if t_start.hour < 13 else "Tarde (≥13h)",
                    "Polar_Key": f"{recolha}|{sensor_id}" if (ps is not None and sensor_id) else "",
                    "HR_i0": hr_i0,
                    "HR_i1": hr_i1,
                    "RR_i0": rr_i0,
                    "RR_i1": rr_i1,
                    "N_HR": n_hr,
                    "HR_Mean": hr_mean,
                    "HR_Median": hr_median,
                    "HR_Std": hr_std,
                    "HR_Min": hr_min,
                    "HR_Max": hr_max,
                })

    intervals_df = pd.DataFrame(interval_rows)
    quality_sessions_df = pd.DataFrame(quality_rows)
    alerts_df = pd.DataFrame(all_alerts, columns=["Severidade", "Recolha", "Participant_ID", "Tipo", "Descrição"])
    if not alerts_df.empty:
        sev_order = {"Erro": 0, "Aviso": 1, "Info": 2}
        alerts_df["_ord"] = alerts_df["Severidade"].map(sev_order).fillna(9)
        alerts_df = alerts_df.sort_values(["_ord", "Recolha", "Participant_ID"]).drop(columns="_ord").reset_index(drop=True)

    has_separadores = bool(intervals_df["Is_Separadores"].any()) if not intervals_df.empty else False
    elapsed = (datetime.now() - t0).total_seconds()

    return RecolhaDataset(
        root_path=root,
        recolhas_found=recolhas_found,
        intervals_df=intervals_df,
        events_df=events_df,
        quality_sessions_df=quality_sessions_df,
        alerts_df=alerts_df,
        polar_sessions=all_polar,
        polar_unmatched_meta=all_unmatched_meta,
        borg_df=borg_df,
        rof_df=rof_df,
        thermal_df=thermal_df,
        sleep_coffee_df=sleep_df,
        manifesto_df=manifesto_df,
        has_separadores=has_separadores,
        load_seconds=elapsed,
    )


# ---------------------------------------------------------------------------
# Métricas dinâmicas (dependem do filtro de artefactos RR escolhido na UI)
# ---------------------------------------------------------------------------

def enrich_intervals_with_hrv(
    intervals_df: pd.DataFrame,
    polar_sessions: dict[tuple[str, str], PolarSession],
    rr_filter_enabled: bool = True,
    min_rr: float = 300.0,
    max_rr: float = 2000.0,
    max_jump_pct: float = 0.20,
) -> pd.DataFrame:
    """Adiciona RMSSD_ms, SDNN_ms e Pct_RR_Valid a cada linha de intervalo."""
    if intervals_df.empty:
        df = intervals_df.copy()
        for c in ("RMSSD_ms", "SDNN_ms", "N_RR_Total", "N_RR_Valid", "Pct_RR_Valid"):
            df[c] = np.nan
        return df

    df = intervals_df.copy()
    rmssd_arr = np.full(len(df), np.nan)
    sdnn_arr = np.full(len(df), np.nan)
    n_tot_arr = np.zeros(len(df))
    n_val_arr = np.zeros(len(df))
    pct_arr = np.full(len(df), np.nan)

    for pos, row in enumerate(df.itertuples(index=False)):
        key = row.Polar_Key
        if not key or row.RR_i1 <= row.RR_i0:
            continue
        rec, dev = key.split("|", 1)
        ps = polar_sessions.get((rec, dev))
        if ps is None:
            continue
        seg = ps.rr_ms[row.RR_i0:row.RR_i1]
        metrics = compute_hrv_from_segments(
            [seg],
            enabled=rr_filter_enabled,
            min_rr=min_rr,
            max_rr=max_rr,
            max_jump_pct=max_jump_pct,
        )
        rmssd_arr[pos] = metrics["RMSSD_ms"]
        sdnn_arr[pos] = metrics["SDNN_ms"]
        n_tot_arr[pos] = metrics["N_RR_Total"]
        n_val_arr[pos] = metrics["N_RR_Valid"]
        pct_arr[pos] = metrics["Pct_RR_Valid"]

    df["RMSSD_ms"] = rmssd_arr
    df["SDNN_ms"] = sdnn_arr
    df["N_RR_Total"] = n_tot_arr
    df["N_RR_Valid"] = n_val_arr
    df["Pct_RR_Valid"] = pct_arr
    return df


def compute_task_summary(
    intervals_df: pd.DataFrame,
    polar_sessions: dict[tuple[str, str], PolarSession],
    group_cols: list[str],
    rr_filter_enabled: bool = True,
    min_rr: float = 300.0,
    max_rr: float = 2000.0,
    max_jump_pct: float = 0.20,
) -> pd.DataFrame:
    """Agrupa estatísticas exatas de FC e HRV (diferenças sucessivas apenas dentro de cada ocorrência contígua)."""
    if intervals_df.empty:
        return pd.DataFrame()

    rows: list[dict[str, Any]] = []
    for keys, grp in intervals_df.groupby(group_cols, dropna=False, sort=True):
        if not isinstance(keys, tuple):
            keys = (keys,)
        hr_segments: list[np.ndarray] = []
        rr_segments: list[np.ndarray] = []

        for r in grp.itertuples(index=False):
            if not r.Polar_Key:
                continue
            rec, dev = r.Polar_Key.split("|", 1)
            ps = polar_sessions.get((rec, dev))
            if ps is None:
                continue
            if r.HR_i1 > r.HR_i0:
                seg_h = ps.hr_bpm[r.HR_i0:r.HR_i1]
                seg_h = seg_h[np.isfinite(seg_h) & (seg_h >= 30) & (seg_h <= 220)]
                if seg_h.size > 0:
                    hr_segments.append(seg_h)
            if r.RR_i1 > r.RR_i0:
                rr_segments.append(ps.rr_ms[r.RR_i0:r.RR_i1])

        if hr_segments:
            hr_all = np.concatenate(hr_segments).astype(np.float64)
            n_hr = int(hr_all.size)
            hr_mean = float(np.mean(hr_all))
            hr_median = float(np.median(hr_all))
            hr_std = float(np.std(hr_all, ddof=1)) if n_hr >= 2 else 0.0
            hr_min = float(np.min(hr_all))
            hr_max = float(np.max(hr_all))
        else:
            n_hr = 0
            hr_mean = hr_median = hr_std = hr_min = hr_max = np.nan

        hrv = compute_hrv_from_segments(
            rr_segments,
            enabled=rr_filter_enabled,
            min_rr=min_rr,
            max_rr=max_rr,
            max_jump_pct=max_jump_pct,
        )

        rec_out: dict[str, Any] = {col: val for col, val in zip(group_cols, keys)}
        rec_out.update({
            "N_Ocorrencias": int(len(grp)),
            "N_Trabalhadores": int(grp["Participant_ID"].nunique()),
            "Duracao_Total_min": float(grp["Duration_s"].sum() / 60.0),
            "Duracao_Media_min": float(grp["Duration_s"].mean() / 60.0),
            "Amostras_HR": n_hr,
            "FC_Media_bpm": hr_mean,
            "FC_Mediana_bpm": hr_median,
            "FC_DP_bpm": hr_std,
            "FC_Min_bpm": hr_min,
            "FC_Max_bpm": hr_max,
            "RMSSD_ms": hrv["RMSSD_ms"],
            "SDNN_ms": hrv["SDNN_ms"],
            "N_RR_Valid": int(hrv["N_RR_Valid"]),
            "RR_Validos_%": hrv["Pct_RR_Valid"],
        })
        rows.append(rec_out)

    out = pd.DataFrame(rows)
    if not out.empty and "FC_Media_bpm" in out.columns:
        out = out.sort_values("FC_Media_bpm", ascending=False, na_position="last").reset_index(drop=True)
    return out


# ---------------------------------------------------------------------------
# Cruzamento BORG <-> Fisiologia
# ---------------------------------------------------------------------------

def link_borg_to_physiology(
    borg_df: pd.DataFrame,
    intervals_df: pd.DataFrame,
    polar_sessions: dict[tuple[str, str], PolarSession],
    rr_filter_enabled: bool = True,
    min_rr: float = 300.0,
    max_rr: float = 2000.0,
    max_jump_pct: float = 0.20,
) -> pd.DataFrame:
    """
    Liga registos BORG CR10 às métricas fisiológicas:
      1) Match exato por (Recolha, Participant_ID, Event_ID)
      2) Fallback por (Recolha, Participant_ID, Atividade_Label normalizada) usando média do dia
    """
    if borg_df.empty:
        return pd.DataFrame()

    b = borg_df.copy()
    if intervals_df.empty:
        b["Tipo_Match"] = "Sem Match"
        for c in ("FC_Media_bpm", "FC_Max_bpm", "RMSSD_ms", "SDNN_ms", "Duracao_min", "Fase_Atividade"):
            b[c] = np.nan
        return b

    # Índice 1: por (Recolha, Participant_ID, Event_ID)
    int_enriched = enrich_intervals_with_hrv(
        intervals_df, polar_sessions, rr_filter_enabled, min_rr, max_rr, max_jump_pct
    )
    exact_map: dict[tuple[str, str, str], dict[str, Any]] = {}
    for r in int_enriched.itertuples(index=False):
        eid = str(r.Event_ID).strip() if pd.notna(r.Event_ID) else ""
        if eid:
            exact_map[(r.Recolha, r.Participant_ID, eid)] = {
                "FC_Media_bpm": r.HR_Mean,
                "FC_Max_bpm": r.HR_Max,
                "RMSSD_ms": r.RMSSD_ms,
                "SDNN_ms": r.SDNN_ms,
                "Duracao_min": r.Duration_s / 60.0,
                "Fase_Atividade": r.Fase_Atividade,
                "Poste": r.Poste,
            }

    # Índice 2: fallback por (Recolha, Participant_ID, Activity_Label_Norm)
    daily_summary = compute_task_summary(
        intervals_df,
        polar_sessions,
        group_cols=["Recolha", "Participant_ID", "Activity_Label_Norm"],
        rr_filter_enabled=rr_filter_enabled,
        min_rr=min_rr,
        max_rr=max_rr,
        max_jump_pct=max_jump_pct,
    )
    fallback_map: dict[tuple[str, str, str], dict[str, Any]] = {}
    fase_by_key = (
        intervals_df.groupby(["Recolha", "Participant_ID", "Activity_Label_Norm"])["Fase_Atividade"]
        .first()
        .to_dict()
    )
    poste_by_key = (
        intervals_df.groupby(["Recolha", "Participant_ID", "Activity_Label_Norm"])["Poste"]
        .first()
        .to_dict()
    )
    for r in daily_summary.itertuples(index=False):
        k = (r.Recolha, r.Participant_ID, r.Activity_Label_Norm)
        fallback_map[k] = {
            "FC_Media_bpm": r.FC_Media_bpm,
            "FC_Max_bpm": r.FC_Max_bpm,
            "RMSSD_ms": r.RMSSD_ms,
            "SDNN_ms": r.SDNN_ms,
            "Duracao_min": r.Duracao_Total_min,
            "Fase_Atividade": fase_by_key.get(k, ""),
            "Poste": poste_by_key.get(k, ""),
        }

    match_types: list[str] = []
    fc_mean, fc_max, rmssd_l, sdnn_l, dur_l, fase_l, poste_l = [], [], [], [], [], [], []

    for r in b.itertuples(index=False):
        rec = r.Recolha
        pid = r.Participant_ID
        eid = str(getattr(r, "Event_ID", "") or "").strip()
        lbl_norm = str(getattr(r, "Atividade_Label_Norm", "") or "").strip()

        hit = None
        mtype = "Sem Match"
        if pid and eid and (rec, pid, eid) in exact_map:
            hit = exact_map[(rec, pid, eid)]
            mtype = "Event_ID"
        elif pid and lbl_norm and (rec, pid, lbl_norm) in fallback_map:
            hit = fallback_map[(rec, pid, lbl_norm)]
            mtype = "Atividade/Dia"

        match_types.append(mtype)
        if hit:
            fc_mean.append(hit["FC_Media_bpm"])
            fc_max.append(hit["FC_Max_bpm"])
            rmssd_l.append(hit["RMSSD_ms"])
            sdnn_l.append(hit["SDNN_ms"])
            dur_l.append(hit["Duracao_min"])
            fase_l.append(hit["Fase_Atividade"])
            poste_l.append(hit["Poste"])
        else:
            fc_mean.append(np.nan)
            fc_max.append(np.nan)
            rmssd_l.append(np.nan)
            sdnn_l.append(np.nan)
            dur_l.append(np.nan)
            fase_l.append("")
            poste_l.append("")

    b["Tipo_Match"] = match_types
    b["FC_Media_bpm"] = fc_mean
    b["FC_Max_bpm"] = fc_max
    b["RMSSD_ms"] = rmssd_l
    b["SDNN_ms"] = sdnn_l
    b["Duracao_min"] = dur_l
    b["Fase_Atividade"] = fase_l
    b["Poste"] = poste_l
    return b


def compute_rolling_rmssd(
    rr_df: pd.DataFrame,
    window_s: int = 60,
    step_s: int = 15,
    rr_filter_enabled: bool = True,
    min_rr: float = 300.0,
    max_rr: float = 2000.0,
    max_jump_pct: float = 0.20,
) -> pd.DataFrame:
    """Calcula RMSSD móvel ao longo do turno para o sub-gráfico da Timeline."""
    if rr_df.empty:
        return pd.DataFrame(columns=["timestamp_local", "rmssd_ms"])

    ts_ns = _series_to_utc_ns(rr_df["timestamp_local"])
    rr_vals = rr_df["rr_ms"].to_numpy(dtype=np.float64)
    if ts_ns.size < MIN_RR_COUNT_FOR_HRV:
        return pd.DataFrame(columns=["timestamp_local", "rmssd_ms"])

    win_ns = int(window_s * 1e9)
    step_ns = int(step_s * 1e9)
    centers = np.arange(ts_ns[0] + win_ns // 2, ts_ns[-1], step_ns, dtype=np.int64)
    out_ts: list[int] = []
    out_rmssd: list[float] = []

    half = win_ns // 2
    for c in centers:
        i0 = int(np.searchsorted(ts_ns, c - half, side="left"))
        i1 = int(np.searchsorted(ts_ns, c + half, side="right"))
        if i1 - i0 < MIN_RR_COUNT_FOR_HRV:
            continue
        seg = rr_vals[i0:i1]
        _, diffs_v, n_v, _ = filter_rr_values(
            seg, enabled=rr_filter_enabled, min_rr=min_rr, max_rr=max_rr, max_jump_pct=max_jump_pct
        )
        if n_v >= MIN_RR_COUNT_FOR_HRV and diffs_v.size >= 2:
            out_ts.append(int(c))
            out_rmssd.append(float(np.sqrt(np.mean(diffs_v ** 2))))

    if not out_ts:
        return pd.DataFrame(columns=["timestamp_local", "rmssd_ms"])

    return pd.DataFrame({
        "timestamp_local": pd.to_datetime(out_ts, unit="ns", utc=True).tz_convert(TIMEZONE),
        "rmssd_ms": out_rmssd,
    })


# ---------------------------------------------------------------------------
# Suporte para upload via ficheiros .zip (Streamlit Cloud / modo remoto)
# ---------------------------------------------------------------------------

def has_local_recolhas(root_path: str | Path) -> bool:
    """Verifica se existem subpastas YYYY_MM_DD no diretorio especificado."""
    root = Path(root_path)
    if not root.exists() or not root.is_dir():
        return False
    return any(p.is_dir() and _DATE_FOLDER_RE.match(p.name) for p in root.iterdir())


def _is_relevant_zip_member(filename: str) -> bool:
    name_low = Path(filename).name.lower()
    if not name_low or name_low.startswith("~") or name_low.startswith("._"):
        return False
    if name_low.endswith(".xlsx"):
        if "wbgt" in name_low or "anemometro" in name_low:
            return False
        return True
    if name_low.endswith(".csv"):
        if name_low.endswith("_acc.csv") or name_low.endswith("_ecg.csv"):
            return False
        return True
    return False


def build_dataset_from_zips(zip_blobs: list[tuple[str, bytes]]) -> RecolhaDataset:
    """
    Extrai um ou mais ficheiros .zip para um diretorio temporario, encontra todas
    as subpastas YYYY_MM_DD em qualquer profundidade e executa build_dataset().

    Ignora ficheiros desnecessarios (videos, fotos, PDFs, WBGT, Anemometro,
    _acc.csv, _ecg.csv) e protege contra Zip Slip.
    """
    with tempfile.TemporaryDirectory(prefix="recolhas_zip_") as tmp_dir:
        tmp_root = Path(tmp_dir).resolve()
        merged_root = tmp_root / "_merged"
        merged_root.mkdir(parents=True, exist_ok=True)

        for zip_idx, (_zip_name, raw_bytes) in enumerate(zip_blobs):
            extract_dir = (tmp_root / f"_z{zip_idx}").resolve()
            extract_dir.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    # Ignora __MACOSX e ficheiros irrelevantes
                    norm_parts = [p for p in info.filename.replace("\\", "/").split("/") if p]
                    if not norm_parts or "__MACOSX" in norm_parts:
                        continue
                    if not _is_relevant_zip_member(norm_parts[-1]):
                        continue
                    # Localiza o segmento YYYY_MM_DD mais profundo/exato no caminho do ZIP
                    date_idx = next(
                        (i for i, part in enumerate(norm_parts) if _DATE_FOLDER_RE.match(part)),
                        None,
                    )
                    if date_idx is None:
                        continue
                    rel_parts = norm_parts[date_idx:]
                    # Bloqueia path traversal (Zip Slip)
                    if any(p in (".", "..") for p in rel_parts):
                        continue
                    dest = (merged_root / Path(*rel_parts)).resolve()
                    try:
                        dest.relative_to(merged_root)
                    except ValueError:
                        continue
                    dest.parent.mkdir(parents=True, exist_ok=True)
                    with zf.open(info, "r") as src, open(dest, "wb") as dst:
                        shutil.copyfileobj(src, dst)

        return build_dataset(merged_root)
