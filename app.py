"""
SISTEMA INTEGRATO: RENDICONTAZIONE AUO (OF/2024) + GESTIONE PERSONALE CON UPLOAD EXCEL E SEDI
Include:
- Correzione Bug Interfaccia: Il selettore Sedi non sparisce più se si interagisce con la checkbox "Trasversale".
- Modulo completo per la MODIFICA dei dipendenti esistenti.
- Inserimento MANUALE degli importi per Impegno Docenti e Indennità Allievi.
- Pulsante di stampa PDF dell'allocazione mensile in evidenza.
- Aggiunta campo 'Nome' all'anagrafica dipendenti.
- Inserimento Tranche Multiple per Acconti e calcolo automatico totale.
- Allocazione Mensile separata tra Ore Aula e Ore Stage (vincoli Tutor max 100%, Coord max 60% sulla somma).
- Ottimizzazione PuLP e Aggiornamento automatico dello "Speso Effettivo".
"""

import calendar
import datetime as dt
import hmac
import io
import json
import math
import os
import re
import shutil
import sqlite3
import tempfile
import threading
import time
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from pydantic import BaseModel, Field, ValidationError, model_validator


NATIONAL_HOLIDAYS_FIXED = {(1, 1): "Capodanno", (1, 6): "Epifania", (4, 25): "Festa della Liberazione", (5, 1): "Festa del Lavoro", (6, 2): "Festa della Repubblica", (8, 9): "Festa Patronale", (8, 15): "Ferragosto", (10, 4): "San Francesco d'Assisi", (11, 1): "Tutti i Santi", (12, 8): "Immacolata Concezione", (12, 25): "Natale", (12, 26): "Santo Stefano"}
DAYS_NAME_IT = ["Lunedì", "Martedì", "Mercoledì", "Giovedì", "Venerdì", "Sabato", "Domenica"]


def calcola_pasqua(anno: int) -> dt.date:
    """Calcola la data della Pasqua gregoriana (algoritmo di Meeus/Jones/Butcher)."""
    a = anno % 19
    b = anno // 100
    c = anno % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mese = (h + l - 7 * m + 114) // 31
    giorno = ((h + l - 7 * m + 114) % 31) + 1
    return dt.date(anno, mese, giorno)


def get_festivita_anno(anno: int) -> Dict[dt.date, str]:
    """Restituisce tutte le festività dell'anno (nazionali fisse, Festa Patronale 09/08, Pasqua e Pasquetta)."""
    feste: Dict[dt.date, str] = {}
    for (m, g), nome in NATIONAL_HOLIDAYS_FIXED.items():
        feste[dt.date(anno, m, g)] = nome
    pasqua = calcola_pasqua(anno)
    pasquetta = pasqua + dt.timedelta(days=1)
    feste[pasqua] = "Pasqua"
    feste[pasquetta] = "Lunedì dell'Angelo (Pasquetta)"
    return dict(sorted(feste.items()))


def is_festivita_nazionale(d: dt.date) -> tuple:
    """Verifica se una data è festività nazionale (incluse Pasqua e Pasquetta)."""
    feste = get_festivita_anno(d.year)
    if d in feste:
        return True, feste[d]
    return False, ""


def trova_ponti_anno(anno: int) -> List[Dict[str, Any]]:
    """
    Individua i potenziali ponti (singolo giorno lavorativo isolato tra due giorni non lavorativi,
    con almeno una festività nazionale adiacente, inclusi i ponti a cavallo d'anno).
    """
    feste_all: Dict[dt.date, str] = {}
    for y in (anno - 1, anno, anno + 1):
        feste_all.update(get_festivita_anno(y))

    def _non_lav(day_dt: dt.date) -> bool:
        return day_dt.weekday() >= 5 or day_dt in feste_all

    ponti: List[Dict[str, Any]] = []
    curr = dt.date(anno, 1, 1)
    fine = dt.date(anno, 12, 31)
    while curr <= fine:
        if not _non_lav(curr):
            prev_d = curr - dt.timedelta(days=1)
            next_d = curr + dt.timedelta(days=1)
            if _non_lav(prev_d) and _non_lav(next_d) and (prev_d in feste_all or next_d in feste_all):
                cause = []
                if prev_d in feste_all:
                    cause.append(f"{feste_all[prev_d]} ({prev_d.strftime('%d/%m')})")
                if next_d in feste_all:
                    cause.append(f"{feste_all[next_d]} ({next_d.strftime('%d/%m')})")
                s_off = prev_d
                while _non_lav(s_off - dt.timedelta(days=1)):
                    s_off -= dt.timedelta(days=1)
                e_off = next_d
                while _non_lav(e_off + dt.timedelta(days=1)):
                    e_off += dt.timedelta(days=1)
                tot_gg = (e_off - s_off).days + 1
                ponti.append({
                    "data": curr,
                    "giorno_sett": DAYS_NAME_IT[curr.weekday()],
                    "festivita_collegata": " + ".join(cause),
                    "riposo_continuo": f"{s_off.strftime('%d/%m')}–{e_off.strftime('%d/%m')} ({tot_gg} gg)",
                    "descrizione_suggerita": f"Ponte {' / '.join(c.split(' (')[0] for c in cause)}",
                })
        curr += dt.timedelta(days=1)
    return ponti

LISTA_CAUSALI_LEGGE = [
    "Lavorato Ordinario",
    "Smart Working (Lavoro Agile)",
    "Ferie",
    "Malattia",
    "Permesso Retribuito (ROL / Ex Fest.)",
    "Permesso L. 104",
    "Maternità / Paternità (Obbligatorio)",
    "Congedo Parentale (Facoltativo)",
    "Infortunio sul Lavoro",
    "Malattia Professionale",
    "Congedo Matrimoniale",
    "Donazione Sangue / Midollo",
    "Permesso Sindacale",
    "Permesso Studio",
    "Aspettativa Non Retribuita",
    "Assenza Ingiustificata",
    "Festività",
    "Riposo (Weekend)",
    "Chiusura Aziendale"
]

MAPPA_MATRICOLE = {
    "FRANCESCA NICOLAMARINO": 10, "NICOLAMARINO FRANCESCA": 10,
    "SILVIA MARCONE": 27,         "MARCONE SILVIA": 27,
    "ANTONIO MAZZILLI": 3,         "MAZZILLI ANTONIO": 3,
    "PAOLA BOVE": 734,             "BOVE PAOLA": 734,
    "TIZIANA ANGIULLI": 7,         "ANGIULLI TIZIANA": 7,
    "MARIANGELA BOMBINI": 8,       "BOMBINI MARIANGELA": 8,
    "VINCENZO COSMAI": 5,          "COSMAI VINCENZO": 5,
    "MICHELE DILEO": 583,          "DILEO MICHELE": 583,
    "MARIA FERRANTE": 2,           "FERRANTE MARIA": 2,
    "ALESSANDRA IRULLO": 794,      "IRULLO ALESSANDRA": 794,
    "CATERINA ZITO": 12,           "ZITO CATERINA": 12,
    "ROSSELLA ZITOLI": 31,         "ZITOLI ROSSELLA": 31
}
# --- GESTIONE DIPENDENZE DINAMICHE ---
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    import pulp
    PULP_AVAILABLE = True
except ImportError:
    PULP_AVAILABLE = False

BASE_DIR = Path(__file__).resolve().parent
DB_FILE = Path(os.environ.get("GESTIONE_CORSI_DB_PATH", str(BASE_DIR / "rendicontazione_v2.db"))).expanduser().resolve()
SQLITE_JOURNAL_MODE = os.environ.get(
    "GESTIONE_CORSI_SQLITE_JOURNAL",
    "WAL" if os.environ.get("GESTIONE_CORSI_SERVER_MODE") == "1" else "DELETE",
).upper()
if SQLITE_JOURNAL_MODE not in {"DELETE", "TRUNCATE", "PERSIST", "MEMORY", "WAL", "OFF"}:
    SQLITE_JOURNAL_MODE = "DELETE"
DEFAULT_ORARIO_SETTIMANALE = {"Lun": 8.0, "Mar": 8.0, "Mer": 8.0, "Gio": 6.0, "Ven": 6.0, "Sab": 0.0, "Dom": 0.0}
DEFAULT_SOGLIA_BUONO_PASTO = 8.0


_DB_INIT_LOCK = threading.Lock()
_INITIALIZED_DB_PATHS: set[str] = set()


class _AutoCloseSQLiteConnection(sqlite3.Connection):
    """Connessione SQLite che committa/annulla la transazione e chiude subito il file all'uscita dal blocco with."""

    def __exit__(self, exc_type, exc_val, exc_tb):
        try:
            return super().__exit__(exc_type, exc_val, exc_tb)
        finally:
            self.close()


def get_db_conn(db_path: Path = DB_FILE) -> sqlite3.Connection:
    """Restituisce una connessione SQLite configurata con timeout sicuro e chiusura automatica."""
    db_path = Path(db_path)
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path, timeout=30.0, factory=_AutoCloseSQLiteConnection)
    conn.execute("PRAGMA busy_timeout=30000")
    return conn


def get_pulp_solver(time_limit: Optional[int] = None):
    """Restituisce il solver CBC di sistema (Linux/Docker/ARM64) se presente, altrimenti quello incluso in PuLP."""
    kwargs: Dict[str, Any] = {"msg": 0}
    if time_limit is not None:
        kwargs["timeLimit"] = time_limit
    cbc_sys = shutil.which("cbc")
    if cbc_sys:
        return pulp.COIN_CMD(path=cbc_sys, **kwargs)
    return pulp.PULP_CBC_CMD(**kwargs)


def esporta_backup_sqlite(db_path: Path = DB_FILE) -> bytes:
    """Esporta uno snapshot coerente del database SQLite (sicuro anche in modalità WAL e multiutente)."""
    db_path = Path(db_path)
    tmp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".db")
    tmp_path = Path(tmp_file.name)
    tmp_file.close()
    try:
        src_conn = sqlite3.connect(db_path, timeout=30.0)
        dst_conn = sqlite3.connect(tmp_path, timeout=30.0)
        try:
            src_conn.backup(dst_conn)
        finally:
            dst_conn.close()
            src_conn.close()
        return tmp_path.read_bytes()
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def ripristina_backup_sqlite(db_path: Path, raw_bytes: bytes) -> None:
    """Valida e ripristina in sicurezza un file di backup SQLite sostituendo in modo atomico il DB corrente."""
    if len(raw_bytes) < 100 or not raw_bytes.startswith(b"SQLite format 3\x00"):
        raise ValueError("Il file caricato non è un database SQLite valido.")

    db_path = Path(db_path).resolve()
    db_path.parent.mkdir(parents=True, exist_ok=True)

    tmp_file = tempfile.NamedTemporaryFile(dir=db_path.parent, delete=False, suffix=".restore.db")
    tmp_path = Path(tmp_file.name)
    tmp_file.close()

    try:
        tmp_path.write_bytes(raw_bytes)
        check_conn = sqlite3.connect(tmp_path, timeout=30.0)
        try:
            res = check_conn.execute("PRAGMA integrity_check").fetchone()
            if not res or str(res[0]).lower() != "ok":
                raise ValueError(f"Controllo integrità SQLite fallito: {res}")
            tables = {row[0] for row in check_conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
            if not ({"progetti", "dipendenti"} & tables):
                raise ValueError("Il database caricato non contiene le tabelle del gestionale.")
        finally:
            check_conn.close()

        with _DB_INIT_LOCK:
            if db_path.exists():
                backup_dir = db_path.parent / "backups"
                backup_dir.mkdir(parents=True, exist_ok=True)
                pre_path = backup_dir / f"pre_restore_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
                pre_path.write_bytes(esporta_backup_sqlite(db_path))

            for suffix in ("-wal", "-shm"):
                sidecar = Path(f"{db_path}{suffix}")
                if sidecar.exists():
                    sidecar.unlink()

            os.replace(tmp_path, db_path)
            _INITIALIZED_DB_PATHS.discard(str(db_path))
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def parse_orario_settimanale(orario_str: Any) -> Dict[str, float]:
    """Decodifica orario_settimanale_json con fallback sicuro sui valori di default."""
    try:
        data = json.loads(orario_str) if orario_str else {}
        if not isinstance(data, dict):
            data = {}
    except Exception:
        data = {}
    return {g: float(data.get(g, DEFAULT_ORARIO_SETTIMANALE[g])) for g in DEFAULT_ORARIO_SETTIMANALE}


def clean_cell_str(val: Any) -> str:
    """Pulisce valori NaN/None da celle data_editor prima del salvataggio."""
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() == "none" else s


def strip_html_for_excel(val: Any) -> Any:
    """Converte eventuali celle HTML della matrice web in testo pulito multilinea per Excel."""
    if not isinstance(val, str):
        return val
    if "<" not in val:
        return val
    txt = re.sub(r"<br\s*/?>", "\n", val, flags=re.IGNORECASE)
    txt = re.sub(r"<[^>]+>", "", txt)
    return txt.strip()

# =====================================================================
# COSTANTI E FUNZIONI HELPER PER PERSONALE E DATE
# =====================================================================

SEDI_DISPONIBILI = ["Modugno", "Taranto", "Bisceglie", "Andria", "Corato"]

MESI_ANNO = [
    "Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno",
    "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre",
]

LIVELLI_CCNL = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII"]

RUOLI_DISPONIBILI = [
    "ACCCREDITAMENTO SEDE | B28 |", "ACCOMPAGNAMENTO ALLA COSTITUZIONE DI IMPRESA | B27 |",
    "ACCOMPAGNAMENTO E AFFIANCAMENTO CONSULENZIALE | B27 |", "ACCOMPAGNAMENTO | B27 |",
    "ADDETTO ALLE PULIZIE | B28 | I - II", "ADEMP. GIURIDICI X AUT. INCARICO ESTERNO PERS. SCUOLA | B42 |",
    "ALTERNANZA | B24 | V - VI", "ANALISI | B11 | VI", "Archiviazione Documenti | B28 | II - III",
    "ASSISTENTE STAGE | B24 |", "ASSISTENZA ALLA COST. D'IMPRESA | B25 |",
    "ASSISTENZA ALLA VALUTAZIONE DEI RISCHI E REDAZIONE D.V.R. | B28 |",
    "ATTIVITA' DI RIALLINIAMENTO DIDATTICO | B22 |", "ATTIVITA' DI STAGE - RAPPORTI CON LE AZIENDE | B24 | V - VI",
    "ATTIVITA' DI SUPPORTO ALL'UTENZA SVANTAZIATA | B23 | V", "AUTENTICA POLIZZE FID. | B20 |",
    "CODOCENTE | B21 |", "COLLABORATORE AMMINISTRATIVO | B42 | II - III- IV",
    "COLLOQUI E SELEZIONE INIZIALE | B14 | VI", "COMITATO TECNICO SCIENTIFICO | B42 |",
    "CONDUCENTE PULMINO TRASPORTO ALLIEVI | B24 |", "CONSULENZA TECNICA PER ACCREDITAMENTO SEDE | B27 |",
    "CONTABILITA' GENERALE | C1 | VI", "COORDINAMENTO | B42 | VI - VII",
    "COORDINAMENTO DIDATTICO | B22 | VI", "COORDINAMENTO SANITARIO | B22 |",
    "Coordinatore Convegno | B31 | VI", "COPROGETTAZIONE | B12 | VI",
    "DIREZIONE | B41 | VII", "Docente | B21 |", "Docenza in Recupero Crediti | B21 |",
    "ELABORAZIONE MODELLO DI ATTESTAZIONE DEGLI APPRENDIMENTI | B27 | VI",
    "ELABORAZIONE TESTI E DISPENSE E MATERIALE FAD | B15 |", "EQUIPE SOCIO -PSICO-PEDAGOGICA | B23 |",
    "EROGAZIONE DEL SERVIZIO | B22 | V - VI", "FORMAZIONE ALLA LEGALITA' | B23 |",
    "FORMAZIONE FORMATORI | B16 | VI - VII", "Gestione della contabilità analitica | B27 | V - VI",
    "IGIENIZZAZIONE E DISINFEZIONE LOCALI | B28 |", "INDAGINE PRELIMINARE DI MERCATO | B11 | V - VI",
    "INTERMEDIAZIONE DOMANDA/OFFERTA LAVORO | B27 |", "MANUTENZIONE LABORATORIO INFORMATICO | B28 | II",
    "MANUTENZIONE RETI E ATTREZZATURE INFORMATICHE | B28 |", "MONITORAGGIO E VALUTAZIONE | B27 | VI",
    "MONITORAGGIO FINANZIARIO | B43 | V - VI - VII", "OPERATORE GIURIDICO - Sportello della Legalità | B23 |",
    "ORGANIZZAZIONE E CERTIFICAZIONE DELLE COMPETENZE STAGES | B24 | VI",
    "ORGANIZZAZIONE E GESTIONE ALTERNANZA | B24 | V - VI", "ORGANIZZAZIONE E GESTIONE STAGE | B24 | V - VI",
    "ORGANIZZAZIONE E GESTIONE TIROCINI FORMATIVI | B24 | V - VI",
    "Organizzazione e predisposizione modulistica Stage | B24 | V - VI",
    "Orientamento | B21 | VI", "ORIENTAMENTO EXTRA-CORSUALE | B21 | V - VI",
    "ORIENTAMENTO GENITORI FIGLI | B23 | V - VI", "ORIENTAMENTO PRECORSUALE | B21 | V - VI",
    "ORIENTAMENTO-BILANCIO DELLE COMPETENZE | B14 |", "PERSONALE NON DOCENTE | B42 | II - III- IV - V",
    "PIANIFICAZIONE ATTIVITA' DIDATTICA | B22 | V - VI", "PROGETTAZIONE ATTIVITA' DI STAGE/TIROCINI | B27 | VI",
    "PROGETTAZIONE DELLA CERTIFICAZIONE DELLE COMPETENZE | B27 | VI",
    "Progettazione Esecutiva | B12 | VI", "PROGETTAZIONE PIANI DI RECUPERO | B12 | V - VI",
    "Progetto di promozione e pubblicità dell'intervento | B11 | V - VI",
    "PROGETTO DI SELEZIONE | B12 | V - VI", "PROMOZIONE | B13 | V - VI",
    "PUBBLICITA' ISTITUZIONALE | C3 |", "PULIZIE STRAORDINARIE | B28 |",
    "RAPPORTI CON LE IMPRESE PATNERS | B24 |", "RECLUTAMENTO ALLIEVI | B13 |",
    "RECUPERO DIDATTICO ALLIEVI | B23 | V - VI", "RENDICONTAZIONE | B42 | V - VI",
    "RESPONSABILE AMMINISTRATIVA | B42 | V - VI", "responsabile Controllo atti amministrativi contabili | B27 | VI - VII",
    "RESPONSABILE RETI INFORMATICHE | B27 |", "RESPONSABILE SISTEMA QUALITA' | B27 | VI - VII",
    "Segreteria Tecnica Organizzativa | B42 | IV - V", "Selezione | B14 | VI",
    "SUPPORTO PSICO-SOCIALE | B21 |", "TECNICO DI LABORATORIO | B21 |",
    "Tutor | B21 | V", "TUTOR DI STAGE | B21 | V", "TUTOR DIDATTICO STAGE | B21 | V",
    "TUTORAGGIO EXTRACORSUALE | B21 |", "VALUTAZIONE | B27 | VI",
    "VALUTAZIONE DEGLI APPRENDIMENTI | B21 | VI", "VERIFICA E CONTROLLO DOCUMENTAZIONE MIR WEB | B27 | V - VI", "VERIFICA E CONTROLLO DOCUMENTAZIONE | B27 | V - VI",
]

def is_aula(r):
    rl = str(r).lower()
    if "non docente" in rl: return False
    return any(k in rl for k in ["tutor", "docent", "docenz", "formatore"])

def is_coor(r):
    rl = str(r).lower()
    return any(k in rl for k in ["coord"])

def is_stage(r):
    rl = str(r).lower()
    return any(k in rl for k in ["stage", "tirocin", "alternanz"])

def is_compatibile(is_trasv, sedi_dip_str, sede_prj):
    if is_trasv == 1 or str(sede_prj).strip() in ["Trasversale / Tutte", "Tutte (Trasversale)"]:
        return True
    sedi_dip = [s.strip().lower() for s in (sedi_dip_str or "").split(",") if s.strip()]
    if not sedi_dip:
        return False
    return any(s in str(sede_prj).lower() for s in sedi_dip)

def to_date_obj(val: Any) -> Optional[date]:
    if not val:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try: return datetime.strptime(s, fmt).date()
        except ValueError: pass
    try: return datetime.fromisoformat(s).date()
    except Exception: return None

def parse_ore_importate(val: Any) -> Optional[float]:
    try:
        ore = float(str(val).replace(",", "."))
    except (TypeError, ValueError):
        return None
    return ore if math.isfinite(ore) and ore >= 0 else None

def format_date_it(val: Any) -> str:
    d = to_date_obj(val)
    return d.strftime("%d-%m-%Y") if d else "N/D"

def format_num_eu(val: Any, decimals: int = 2) -> str:
    """Formatta un numero in formato europeo: punto per le migliaia, virgola per i decimali."""
    if pd.isna(val) or val is None:
        return f"0,{('0' * decimals)}" if decimals > 0 else "0"
    try:
        s = f"{float(val):,.{decimals}f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")
    except (ValueError, TypeError):
        return f"0,{('0' * decimals)}" if decimals > 0 else "0"


def format_euro(val: Any) -> str:
    """Formatta un importo in euro in formato europeo (es. € 1.234,56)."""
    return f"€ {format_num_eu(val, 2)}"


def parse_euro_eu(val: Any, default: float = 0.0) -> float:
    """Converte un importo europeo/numerico (es. '€ 1.234,56', '1234,50', '1234.50') in float."""
    if val is None or pd.isna(val):
        return default
    if isinstance(val, (int, float)):
        f_val = float(val)
        return f_val if math.isfinite(f_val) else default
    s = str(val).strip().replace("€", "").replace("EUR", "").replace("\u20ac", "").replace(" ", "")
    if not s:
        return default
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (
            len(parts) == 2
            and len(parts[1]) == 3
            and parts[0].lstrip("-").isdigit()
            and parts[0].lstrip("-") != "0"
            and parts[1].isdigit()
        ):
            s = "".join(parts)
    try:
        num = float(s)
        return num if math.isfinite(num) else default
    except ValueError:
        return default

# =====================================================================
# 2. MODELLI DI DOMINIO E COSTI REALI PUNTUALI (AUO)
# =====================================================================

class DettaglioCostiReali(BaseModel):
    ore_presenza_legalita: float = Field(default=0.0, ge=0.0)
    spesa_fatturata_legalita: float = Field(default=0.0, ge=0.0)
    ore_presenza_psicologico: float = Field(default=0.0, ge=0.0)
    spesa_fatturata_psicologico: float = Field(default=0.0, ge=0.0)
    ore_presenza_laboratori: float = Field(default=0.0, ge=0.0)
    spesa_fatturata_laboratori: float = Field(default=0.0, ge=0.0)
    presenze_allievi_viaggi: int = Field(default=0, ge=0)
    spesa_fatturata_viaggi: float = Field(default=0.0, ge=0.0)
    presenze_allievi_eventi: int = Field(default=0, ge=0)
    spesa_fatturata_eventi: float = Field(default=0.0, ge=0.0)
    altre_spese_quietanzate: float = Field(default=0.0, ge=0.0)

class AccontoModel(BaseModel):
    data_operazione: str = Field(default_factory=lambda: date.today().strftime("%d-%m-%Y"))
    tipo: str = "Acconto / Anticipazione"
    importo: float = Field(..., ge=0.0)
    note: str = Field(default="")

class RegolamentoAvvisoAUO(BaseModel):
    estremi_avviso: str = Field(default="Avviso OF/2024 (D.D. 260/2024)")
    estremi_auo: str = Field(default="Atto Unilaterale d'Obbligo (D.D. 119/2026)")
    finanziamento_massimo_auo: float = Field(default=630402.50, gt=0)
    data_fine_auo_predefinita: str = Field(default="31-10-2029")
    
    # Campi personalizzabili docenti e allievi
    costo_medio_docente: float = Field(default=0.0, ge=0.0)
    indennita_oraria_allievo: float = Field(default=0.0, ge=0.0)
    
    ore_formazione_aula: float = Field(default=2600.0, ge=0)
    ore_stage_aziendale: float = Field(default=600.0, ge=0)
    ore_sportello_orientamento: float = Field(default=330.0, ge=0)
    ore_laboratori_totali: float = Field(default=360.0, ge=0)
    ore_legalita_totali: float = Field(default=330.0, ge=0)
    ore_psicologico_totali: float = Field(default=330.0, ge=0)
    allievi_previsti_auo: int = Field(default=18, gt=0)
    allievi_minimi_auo: int = Field(default=12, gt=0)
    ucs_docenti_aula_ora: float = Field(default=164.53, ge=0)
    ucs_allievi_ora: float = Field(default=0.90, ge=0)
    ucs_sportello_orientamento_forfait: float = Field(default=12000.0, ge=0)
    costi_reali_previsti: bool = Field(default=True)
    abilita_sportello_legalita: bool = Field(default=True)
    abilita_supporto_psicologico: bool = Field(default=True)
    abilita_laboratori: bool = Field(default=True)
    abilita_viaggi: bool = Field(default=True)
    abilita_eventi: bool = Field(default=True)
    massimale_costi_reali_totale: float = Field(default=88800.0, ge=0)
    tariffa_oraria_max_esperti: float = Field(default=50.0, ge=0)
    tariffa_max_viaggi_allievo: float = Field(default=600.0, ge=0)
    tariffa_max_eventi_allievo: float = Field(default=300.0, ge=0)

    @model_validator(mode="before")
    @classmethod
    def allinea_dati_regolamento(cls, data: Any) -> Any:
        if isinstance(data, dict):
            val_doc = data.get("ucs_docenti_aula_ora")
            if val_doc is None or abs(float(val_doc) - 146.50) < 0.01: data["ucs_docenti_aula_ora"] = 164.53
            if "data_fine_auo_predefinita" not in data: data["data_fine_auo_predefinita"] = "31-10-2029"
            else: data["data_fine_auo_predefinita"] = format_date_it(data["data_fine_auo_predefinita"])
            if "costo_medio_docente" not in data: data["costo_medio_docente"] = 0.0
            if "indennita_oraria_allievo" not in data: data["indennita_oraria_allievo"] = 0.0
        return data

class ProgettoFormativo(BaseModel):
    codice_progetto: str = Field(..., min_length=2)
    titolo_progetto: str = Field(..., min_length=3)
    sede_operativa: str = Field(default="Sede Centrale")
    codice_pratica: str = Field(default="")
    codice_cup: str = Field(default="")
    conto_corrente: Optional[str] = Field(default="")
    data_inizio: Optional[str] = Field(default="01-09-2024")
    data_fine_aula: Optional[str] = Field(default="30-06-2029")
    data_fine_auo: str = Field(default="31-10-2029")
    regolamento: RegolamentoAvvisoAUO = Field(default_factory=RegolamentoAvvisoAUO)
    ore_aula_svolte: float = Field(default=0.0, ge=0)
    monte_ore_presenza_aula_allievi: float = Field(default=0.0, ge=0)
    ore_stage_svolte: float = Field(default=0.0, ge=0)
    monte_ore_presenza_stage_allievi: float = Field(default=0.0, ge=0)
    ore_orientamento_svolte: float = Field(default=0.0, ge=0)
    allievi_iscritti_effettivi: int = Field(default=18, ge=0)
    allievi_validi_sopra_soglia: int = Field(default=18, ge=0)
    costi_reali: DettaglioCostiReali = Field(default_factory=DettaglioCostiReali)
    
    # Campi finanziari manuali
    speso_totale: Optional[float] = Field(default=0.0, ge=0.0)
    acconti_incassati_manuale: Optional[float] = Field(default=0.0, ge=0.0)
    impegno_docenti_manuale: Optional[float] = Field(default=0.0, ge=0.0)
    impegno_allievi_manuale: Optional[float] = Field(default=0.0, ge=0.0)
    
    acconti: List[AccontoModel] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def migra_dati_precedenti(cls, data: Any) -> Any:
        if isinstance(data, dict):
            if "data_inizio" not in data or not data["data_inizio"]: data["data_inizio"] = "01-09-2024"
            else: data["data_inizio"] = format_date_it(data["data_inizio"])
            if "data_fine_auo" not in data: data["data_fine_auo"] = "31-10-2029"
            else: data["data_fine_auo"] = format_date_it(data["data_fine_auo"])
            if "data_fine_aula" not in data: data["data_fine_aula"] = "30-06-2029"
            else: data["data_fine_aula"] = format_date_it(data["data_fine_aula"])
            if "conto_corrente" not in data or data["conto_corrente"] is None: data["conto_corrente"] = ""
            if "costi_reali" not in data or not isinstance(data.get("costi_reali"), (dict, DettaglioCostiReali)): data["costi_reali"] = {}
            if "impegno_docenti_manuale" not in data: data["impegno_docenti_manuale"] = 0.0
            if "impegno_allievi_manuale" not in data: data["impegno_allievi_manuale"] = 0.0
            if "acconti" not in data: data["acconti"] = []
        return data


# =====================================================================
# 3. MOTORE DI CALCOLO SCHEMA AUO E GESTIONE DATABASE
# =====================================================================

class SingolaVoceRendiconto(BaseModel):
    voce: str
    regime: str
    budget_massimo_auo: float
    parametro_svolto_presenza: str
    maturato_ammissibile: float
    spesa_effettiva: float
    decurtazione_applicata: float
    importo_riconosciuto: float
    note_conformita: str

class RisultatoSchemaAUO(BaseModel):
    quota_aula_docenti: float
    quota_aula_allievi: float
    quota_stage_allievi: float
    quota_sportello_orientamento: float
    subtotale_ucs: float
    subtotale_costi_reali_riconosciuti: float
    totale_tagli_costi_reali: float
    voci_analitiche: List[SingolaVoceRendiconto]
    totale_maturato_lordo: float
    massimo_rendicontabile: float
    speso_effettivo: float
    economia_di_progetto: float
    acconti_incassati: float
    saldo_vs_speso: float
    saldo_vs_acconti: float
    alert_clawback: bool
    importo_clawback: float

class MotoreRendicontazioneAUO:
    @staticmethod
    def elabora(p: ProgettoFormativo) -> RisultatoSchemaAUO:
        reg = p.regolamento
        cr = p.costi_reali

        ore_aula_eff = min(p.ore_aula_svolte, reg.ore_formazione_aula)
        ore_stage_eff = min(p.ore_stage_svolte, reg.ore_stage_aziendale)
        ore_orient_eff = min(p.ore_orientamento_svolte, reg.ore_sportello_orientamento)
        allievi_attivi = p.allievi_validi_sopra_soglia
        voci: List[SingolaVoceRendiconto] = []

        # 1. Docenza Aula
        budget_docenti = round(reg.ore_formazione_aula * reg.ucs_docenti_aula_ora, 2)
        docenza_riconosciuta = round(ore_aula_eff * reg.ucs_docenti_aula_ora, 2)
        voci.append(SingolaVoceRendiconto(
            voce="1. Formazione d'Aula (Docenza)", regime=f"UCS {format_num_eu(reg.ucs_docenti_aula_ora)} €/h",
            budget_massimo_auo=budget_docenti, parametro_svolto_presenza=f"{format_num_eu(ore_aula_eff, 1)} / {format_num_eu(reg.ore_formazione_aula, 0)} ore",
            maturato_ammissibile=docenza_riconosciuta, spesa_effettiva=docenza_riconosciuta,
            decurtazione_applicata=round(budget_docenti - docenza_riconosciuta, 2), importo_riconosciuto=docenza_riconosciuta, note_conformita="Costo docente indipendente dal numero allievi"
        ))

        # 2. Allievi Aula
        budget_allievi_aula = round(reg.ore_formazione_aula * reg.allievi_previsti_auo * reg.ucs_allievi_ora, 2)
        cap_presenze_aula = round(ore_aula_eff * allievi_attivi, 2)
        presenze_aula_valide = min(p.monte_ore_presenza_aula_allievi, cap_presenze_aula)
        allievi_aula_riconosciuto = round(presenze_aula_valide * reg.ucs_allievi_ora, 2)
        voci.append(SingolaVoceRendiconto(
            voce="2. Formazione d'Aula (Quota Allievi)", regime=f"UCS {format_num_eu(reg.ucs_allievi_ora)} €/h",
            budget_massimo_auo=budget_allievi_aula, parametro_svolto_presenza=f"{format_num_eu(presenze_aula_valide, 0)} ore presenza",
            maturato_ammissibile=allievi_aula_riconosciuto, spesa_effettiva=allievi_aula_riconosciuto,
            decurtazione_applicata=round(budget_allievi_aula - allievi_aula_riconosciuto, 2), importo_riconosciuto=allievi_aula_riconosciuto, note_conformita="0,90 € x ore presenza effettive aula"
        ))

        # 3. Allievi Stage (Solo costo allievi)
        budget_stage_allievi = round(reg.ore_stage_aziendale * reg.allievi_previsti_auo * reg.ucs_allievi_ora, 2)
        cap_presenze_stage = round(ore_stage_eff * allievi_attivi, 2)
        presenze_stage_valide = min(p.monte_ore_presenza_stage_allievi, cap_presenze_stage)
        stage_allievi_riconosciuto = round(presenze_stage_valide * reg.ucs_allievi_ora, 2)
        voci.append(SingolaVoceRendiconto(
            voce="3. Stage Aziendale (Solo Costo Allievi)", regime=f"UCS {format_num_eu(reg.ucs_allievi_ora)} €/h",
            budget_massimo_auo=budget_stage_allievi, parametro_svolto_presenza=f"{format_num_eu(presenze_stage_valide, 0)} ore presenza",
            maturato_ammissibile=stage_allievi_riconosciuto, spesa_effettiva=stage_allievi_riconosciuto,
            decurtazione_applicata=round(budget_stage_allievi - stage_allievi_riconosciuto, 2), importo_riconosciuto=stage_allievi_riconosciuto, note_conformita="0,90 € x ore presenza (nessun tutoraggio orario da AUO)"
        ))

        # 4. Orientamento
        budget_orientamento = reg.ucs_sportello_orientamento_forfait
        orient_ric = round(budget_orientamento * ((ore_orient_eff / reg.ore_sportello_orientamento) if reg.ore_sportello_orientamento > 0 else 0.0), 2)
        voci.append(SingolaVoceRendiconto(
            voce="4. Sportello Orientamento", regime="UCS Forfait", budget_massimo_auo=budget_orientamento,
            parametro_svolto_presenza=f"{format_num_eu(ore_orient_eff, 1)} / {format_num_eu(reg.ore_sportello_orientamento, 0)} ore",
            maturato_ammissibile=orient_ric, spesa_effettiva=orient_ric, decurtazione_applicata=round(budget_orientamento - orient_ric, 2),
            importo_riconosciuto=orient_ric, note_conformita="Proporzionato a ore servizio erogate"
        ))

        subtotale_ucs = round(docenza_riconosciuta + allievi_aula_riconosciuto + stage_allievi_riconosciuto + orient_ric, 2)

        # 5. Costi Reali
        subtot_reali_ric = 0.0
        tot_tagli_reali = 0.0

        if reg.costi_reali_previsti:
            if reg.abilita_sportello_legalita:
                b_leg = round(reg.ore_legalita_totali * reg.tariffa_oraria_max_esperti, 2)
                t_leg = round(min(cr.ore_presenza_legalita, reg.ore_legalita_totali) * reg.tariffa_oraria_max_esperti, 2)
                r_leg = round(min(cr.spesa_fatturata_legalita, t_leg), 2)
                subtot_reali_ric += r_leg
                tot_tagli_reali += round(max(0.0, cr.spesa_fatturata_legalita - r_leg), 2)
                voci.append(SingolaVoceRendiconto(voce="5. Sportello Legalità", regime="Costi Reali", budget_massimo_auo=b_leg, parametro_svolto_presenza=f"{cr.ore_presenza_legalita} h allievo", maturato_ammissibile=t_leg, spesa_effettiva=cr.spesa_fatturata_legalita, decurtazione_applicata=round(max(0.0, cr.spesa_fatturata_legalita - r_leg), 2), importo_riconosciuto=r_leg, note_conformita="Tetto 50 €/h su presenza allievo"))

            if reg.abilita_supporto_psicologico:
                b_psi = round(reg.ore_psicologico_totali * reg.tariffa_oraria_max_esperti, 2)
                t_psi = round(min(cr.ore_presenza_psicologico, reg.ore_psicologico_totali) * reg.tariffa_oraria_max_esperti, 2)
                r_psi = round(min(cr.spesa_fatturata_psicologico, t_psi), 2)
                subtot_reali_ric += r_psi
                tot_tagli_reali += round(max(0.0, cr.spesa_fatturata_psicologico - r_psi), 2)
                voci.append(SingolaVoceRendiconto(voce="6. Supporto Psicologico", regime="Costi Reali", budget_massimo_auo=b_psi, parametro_svolto_presenza=f"{cr.ore_presenza_psicologico} h allievo", maturato_ammissibile=t_psi, spesa_effettiva=cr.spesa_fatturata_psicologico, decurtazione_applicata=round(max(0.0, cr.spesa_fatturata_psicologico - r_psi), 2), importo_riconosciuto=r_psi, note_conformita="Tetto 50 €/h su presenza allievo"))

            if reg.abilita_laboratori:
                b_lab = round(reg.ore_laboratori_totali * reg.tariffa_oraria_max_esperti, 2)
                t_lab = round(min(cr.ore_presenza_laboratori, reg.ore_laboratori_totali) * reg.tariffa_oraria_max_esperti, 2)
                r_lab = round(min(cr.spesa_fatturata_laboratori, t_lab), 2)
                subtot_reali_ric += r_lab
                tot_tagli_reali += round(max(0.0, cr.spesa_fatturata_laboratori - r_lab), 2)
                voci.append(SingolaVoceRendiconto(voce="7. Laboratori Tematici", regime="Costi Reali", budget_massimo_auo=b_lab, parametro_svolto_presenza=f"{cr.ore_presenza_laboratori} h classe", maturato_ammissibile=t_lab, spesa_effettiva=cr.spesa_fatturata_laboratori, decurtazione_applicata=round(max(0.0, cr.spesa_fatturata_laboratori - r_lab), 2), importo_riconosciuto=r_lab, note_conformita="Tetto 50 €/h su presenza classe"))

            if reg.abilita_viaggi:
                b_viag = round(reg.allievi_previsti_auo * 3 * reg.tariffa_max_viaggi_allievo, 2)
                t_viag = round(min(cr.presenze_allievi_viaggi, reg.allievi_previsti_auo * 3) * reg.tariffa_max_viaggi_allievo, 2)
                r_viag = round(min(cr.spesa_fatturata_viaggi, t_viag), 2)
                subtot_reali_ric += r_viag
                tot_tagli_reali += round(max(0.0, cr.spesa_fatturata_viaggi - r_viag), 2)
                voci.append(SingolaVoceRendiconto(voce="8. Viaggi d'Istruzione", regime="Costi Reali", budget_massimo_auo=b_viag, parametro_svolto_presenza=f"{cr.presenze_allievi_viaggi} quote", maturato_ammissibile=t_viag, spesa_effettiva=cr.spesa_fatturata_viaggi, decurtazione_applicata=round(max(0.0, cr.spesa_fatturata_viaggi - r_viag), 2), importo_riconosciuto=r_viag, note_conformita="Art. 39"))

            if reg.abilita_eventi:
                b_ev = round(reg.allievi_previsti_auo * reg.tariffa_max_eventi_allievo, 2)
                t_ev = round(min(cr.presenze_allievi_eventi, reg.allievi_previsti_auo) * reg.tariffa_max_eventi_allievo, 2)
                r_ev = round(min(cr.spesa_fatturata_eventi, t_ev), 2)
                subtot_reali_ric += r_ev
                tot_tagli_reali += round(max(0.0, cr.spesa_fatturata_eventi - r_ev), 2)
                voci.append(SingolaVoceRendiconto(voce="9. Eventi Culturali", regime="Costi Reali", budget_massimo_auo=b_ev, parametro_svolto_presenza=f"{cr.presenze_allievi_eventi} allievi", maturato_ammissibile=t_ev, spesa_effettiva=cr.spesa_fatturata_eventi, decurtazione_applicata=round(max(0.0, cr.spesa_fatturata_eventi - r_ev), 2), importo_riconosciuto=r_ev, note_conformita="Art. 39"))

            if cr.altre_spese_quietanzate > 0:
                subtot_reali_ric += round(cr.altre_spese_quietanzate, 2)
                voci.append(SingolaVoceRendiconto(voce="10. Altre Spese Ammissibili", regime="Costi Reali", budget_massimo_auo=0.0, parametro_svolto_presenza="-", maturato_ammissibile=cr.altre_spese_quietanzate, spesa_effettiva=cr.altre_spese_quietanzate, decurtazione_applicata=0.0, importo_riconosciuto=cr.altre_spese_quietanzate, note_conformita="A piè di lista"))

        subtot_reali_riconosciuti = round(min(subtot_reali_ric, reg.massimale_costi_reali_totale), 2)
        taglio_massimale = round(max(0.0, subtot_reali_ric - subtot_reali_riconosciuti), 2)
        tot_tagli_reali = round(tot_tagli_reali + taglio_massimale, 2)

        if taglio_massimale > 0:
            voci_reali = [
                (voce, int(round(voce.importo_riconosciuto * 100)))
                for voce in voci
                if voce.regime == "Costi Reali" and voce.importo_riconosciuto > 0
            ]
            totale_centesimi = sum(importo for _, importo in voci_reali)
            massimale_centesimi = int(round(subtot_reali_riconosciuti * 100))
            importi_ripartiti = []
            resti = []
            for _, importo in voci_reali:
                quota, resto = divmod(importo * massimale_centesimi, totale_centesimi)
                importi_ripartiti.append(quota)
                resti.append(resto)

            centesimi_residui = massimale_centesimi - sum(importi_ripartiti)
            indici_per_resto = sorted(range(len(resti)), key=lambda i: resti[i], reverse=True)
            for i in indici_per_resto[:centesimi_residui]:
                importi_ripartiti[i] += 1

            for (voce, importo_precedente), importo_ripartito in zip(voci_reali, importi_ripartiti):
                importo_riconosciuto = importo_ripartito / 100
                taglio_voce = importo_precedente / 100 - importo_riconosciuto
                voce.importo_riconosciuto = importo_riconosciuto
                voce.decurtazione_applicata = round(voce.decurtazione_applicata + taglio_voce, 2)

        totale_maturato_lordo = round(subtotale_ucs + subtot_reali_riconosciuti, 2)
        massimo_rendicontabile = round(min(totale_maturato_lordo, reg.finanziamento_massimo_auo), 2)
        economia = round(reg.finanziamento_massimo_auo - massimo_rendicontabile, 2)

        speso_eff = round(float(p.speso_totale or 0.0), 2)
        incassati = round(float(p.acconti_incassati_manuale or 0.0), 2)
        
        # --- NUOVA LOGICA: Sommo gli impegni manuali ---
        totale_impegni = round(float(p.impegno_docenti_manuale or 0.0) + float(p.impegno_allievi_manuale or 0.0), 2)

        return RisultatoSchemaAUO(
            quota_aula_docenti=docenza_riconosciuta, quota_aula_allievi=allievi_aula_riconosciuto,
            quota_stage_allievi=stage_allievi_riconosciuto, quota_sportello_orientamento=orient_ric,
            subtotale_ucs=subtotale_ucs, subtotale_costi_reali_riconosciuti=subtot_reali_riconosciuti,
            totale_tagli_costi_reali=tot_tagli_reali, voci_analitiche=voci, totale_maturato_lordo=totale_maturato_lordo,
            massimo_rendicontabile=massimo_rendicontabile, speso_effettivo=speso_eff, economia_di_progetto=economia,
            acconti_incassati=incassati, 
            # --- Decurto dal saldo sia lo speso effettivo che i nuovi impegni ---
            saldo_vs_speso=round(massimo_rendicontabile - speso_eff - totale_impegni, 2),
            saldo_vs_acconti=round(massimo_rendicontabile - incassati, 2),
            alert_clawback=incassati > massimo_rendicontabile, importo_clawback=round(max(0.0, incassati - massimo_rendicontabile), 2)
        )


# =====================================================================
# GESTIONE REPOSITORY SQLITE E AGGIORNAMENTO SCHEMA
# =====================================================================

class ProgettoRepository:
    def __init__(self, db_path: Path = DB_FILE, force_init: bool = False) -> None:
        self.db_path = Path(db_path)
        self._init_db(force=force_init)

    def _init_db(self, force: bool = False) -> None:
        resolved_key = str(self.db_path.resolve())
        if not force and resolved_key in _INITIALIZED_DB_PATHS:
            return
        with _DB_INIT_LOCK:
            if not force and resolved_key in _INITIALIZED_DB_PATHS:
                return
            seed_env = os.environ.get("GESTIONE_CORSI_SEED_DB", "").strip()
            if seed_env and not self.db_path.exists():
                seed_path = Path(seed_env).expanduser().resolve()
                if seed_path.is_file():
                    self.db_path.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(seed_path, self.db_path)
            with get_db_conn(self.db_path) as conn:
                conn.execute(f"PRAGMA journal_mode={SQLITE_JOURNAL_MODE}")
                conn.execute("PRAGMA busy_timeout=30000")
                # Tabelle AUO esistenti
                conn.execute("CREATE TABLE IF NOT EXISTS progetti (codice_progetto TEXT PRIMARY KEY, payload_json TEXT NOT NULL)")
                conn.execute("CREATE TABLE IF NOT EXISTS app_meta (chiave TEXT PRIMARY KEY, valore TEXT NOT NULL)")
                
                # Tabella Dipendenti Unificata (Aggiunto orario_settimanale_json)
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS dipendenti (
                        id TEXT PRIMARY KEY, nome TEXT DEFAULT '', cognome TEXT, ruolo TEXT, costo_orario REAL,
                        ore_residue REAL, is_trasversale INTEGER DEFAULT 0, sedi TEXT,
                        tipologia_contratto TEXT DEFAULT 'Assunto', livello TEXT DEFAULT 'VI',
                        orario_settimanale_json TEXT DEFAULT '{"Lun": 8.0, "Mar": 8.0, "Mer": 8.0, "Gio": 6.0, "Ven": 6.0, "Sab": 0.0, "Dom": 0.0}'
                    )
                """)
                
                # Consuntivi per Ottimizzazione PuLP
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS consuntivi_mensili (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, data_registrazione TEXT,
                        mese_riferimento TEXT, dipendente_id TEXT, progetto_id TEXT,
                        ore REAL, costo_orario REAL, importo_totale REAL
                    )
                """)

                # NUOVO: Tabella Presenze Giornaliere (Ex file JSON mensili) - Solo dipendenti Assunti
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS presenze_giornaliere (
                        dipendente_id TEXT, anno INTEGER, mese INTEGER, giorno INTEGER,
                        causale TEXT, ore_lavorate REAL, note TEXT,
                        PRIMARY KEY (dipendente_id, anno, mese, giorno)
                    )
                """)

                # NUOVO: Tabella Riepilogo Mensile Co.co.co (senza presenze giornaliere)
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS presenze_riepilogo_cococo (
                        dipendente_id TEXT, anno INTEGER, mese INTEGER,
                        ore_lavorate REAL DEFAULT 0.0, note TEXT DEFAULT '',
                        PRIMARY KEY (dipendente_id, anno, mese)
                    )
                """)

                # NUOVO: Tabella Chiusure e Festività Ente
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS chiusure_ente (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        start_date TEXT, end_date TEXT, descrizione TEXT, tipo TEXT
                    )
                """)

                # NUOVO: Tabella Ore Didattica Mensili (Aula e Stage erogati per commessa)
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS ore_didattica_mensili (
                        progetto_id TEXT, anno INTEGER, mese INTEGER,
                        ore_aula REAL DEFAULT 0.0, ore_stage REAL DEFAULT 0.0, note TEXT DEFAULT '',
                        PRIMARY KEY (progetto_id, anno, mese)
                    )
                """)
                
                # Allineamento colonne per database esistenti
                cursor = conn.cursor()
                cursor.execute("PRAGMA table_info(dipendenti)")
                cols_dip = [col[1] for col in cursor.fetchall()]
                if "nome" not in cols_dip:
                    cursor.execute("ALTER TABLE dipendenti ADD COLUMN nome TEXT DEFAULT ''")
                if "orario_settimanale_json" not in cols_dip:
                    cursor.execute("ALTER TABLE dipendenti ADD COLUMN orario_settimanale_json TEXT DEFAULT '{\"Lun\": 8.0, \"Mar\": 8.0, \"Mer\": 8.0, \"Gio\": 6.0, \"Ven\": 6.0, \"Sab\": 0.0, \"Dom\": 0.0}'")

                # Pulizia automatica Co.co.co: sposta eventuali presenze giornaliere in presenze_riepilogo_cococo
                cursor.execute("""
                    SELECT p.dipendente_id, p.anno, p.mese, SUM(p.ore_lavorate)
                    FROM presenze_giornaliere p
                    JOIN dipendenti d ON p.dipendente_id = d.id
                    WHERE d.tipologia_contratto = 'Co.co.co'
                    GROUP BY p.dipendente_id, p.anno, p.mese
                """)
                for dip_id, anno, mese, tot_ore in cursor.fetchall():
                    cursor.execute("""
                        INSERT OR IGNORE INTO presenze_riepilogo_cococo (dipendente_id, anno, mese, ore_lavorate, note)
                        VALUES (?, ?, ?, ?, 'Migrato da presenze precedenti')
                    """, (dip_id, anno, mese, float(tot_ore or 0.0)))
                    cursor.execute("DELETE FROM presenze_giornaliere WHERE dipendente_id=? AND anno=? AND mese=?", (dip_id, anno, mese))
                
                conn.commit()
            _INITIALIZED_DB_PATHS.add(resolved_key)

    def demo_gia_inizializzata(self) -> bool:
        with get_db_conn(self.db_path) as conn:
            cur = conn.execute("SELECT valore FROM app_meta WHERE chiave = 'demo_init'")
            return cur.fetchone() is not None

    def segna_demo_inizializzata(self) -> None:
        with get_db_conn(self.db_path) as conn:
            conn.execute("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('demo_init', '1')")
            conn.commit()

    def salva(self, progetto: ProgettoFormativo, vecchio_codice: Optional[str] = None, conn: Optional[sqlite3.Connection] = None) -> None:
        if conn is not None:
            if vecchio_codice and vecchio_codice != progetto.codice_progetto:
                conn.execute("DELETE FROM progetti WHERE codice_progetto = ?", (vecchio_codice,))
            conn.execute(
                "INSERT INTO progetti (codice_progetto, payload_json) VALUES (?, ?) ON CONFLICT(codice_progetto) DO UPDATE SET payload_json = excluded.payload_json",
                (progetto.codice_progetto, progetto.model_dump_json())
            )
        else:
            with get_db_conn(self.db_path) as conn_local:
                if vecchio_codice and vecchio_codice != progetto.codice_progetto:
                    conn_local.execute("DELETE FROM progetti WHERE codice_progetto = ?", (vecchio_codice,))
                conn_local.execute(
                    "INSERT INTO progetti (codice_progetto, payload_json) VALUES (?, ?) ON CONFLICT(codice_progetto) DO UPDATE SET payload_json = excluded.payload_json",
                    (progetto.codice_progetto, progetto.model_dump_json())
                )
                conn_local.commit()

    def carica_tutti(self) -> List[ProgettoFormativo]:
        with get_db_conn(self.db_path) as conn:
            cur = conn.execute("SELECT payload_json FROM progetti ORDER BY codice_progetto")
            risultati = []
            for row in cur.fetchall():
                try: risultati.append(ProgettoFormativo(**json.loads(row[0])))
                except ValidationError: continue
            return risultati

    def elimina(self, codice_progetto: str) -> None:
        with get_db_conn(self.db_path) as conn:
            conn.execute("DELETE FROM progetti WHERE codice_progetto = ?", (codice_progetto,))
            conn.commit()


# =====================================================================
# ESPORTATORE RENDICONTO EXCEL E CSV
# =====================================================================

def format_excel_table(ws, header_fill_color="1F4E78", is_zebra=False):
    """
    Applica una formattazione professionale stile tabella a un foglio Excel:
    - Bordi sottili eleganti su tutte le celle
    - Intestazione con sfondo corporativo e testo in grassetto
    - Allineamento intelligente (testo a sinistra, numeri a destra, date al centro)
    - Adattamento automatico della larghezza colonne
    - Griglia visibile garantita
    """
    if not OPENPYXL_AVAILABLE:
        return
    thin_side = Side(style='thin', color='B0B0B0')
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_fill = PatternFill(start_color=header_fill_color, end_color=header_fill_color, fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    
    ws.views.sheetView[0].showGridLines = True
    max_row = ws.max_row
    max_col = ws.max_column
    
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border_cell
            if r == 1:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.font = Font(name="Calibri", size=10)
                if is_zebra and (r % 2 == 0):
                    cell.fill = zebra_fill
                if isinstance(cell.value, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    has_nl = isinstance(cell.value, str) and ("\n" in cell.value)
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=has_nl)

    ws.row_dimensions[1].height = 25
    for c in range(1, max_col + 1):
        col_let = get_column_letter(c)
        max_len = 0
        for r in range(1, max_row + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                longest_line = max((len(part) for part in str(v).splitlines()), default=0)
                max_len = max(max_len, longest_line)
        ws.column_dimensions[col_let].width = min(max(max_len + 3, 10), 48)


def genera_matrice_presenze_excel(repo_db_path, sel_year, sel_month, soglia_buono_pasto=DEFAULT_SOGLIA_BUONO_PASTO, solo_salvati=False):
    """
    Genera la matrice mensile presenze del personale come tabella Excel professionale con bordi,
    intestazioni dei giorni con giorno della settimana, evidenziazione weekend ed elaborazione
    precisa di ferie, malattie, permessi e buoni pasto.
    """
    num_days = calendar.monthrange(sel_year, sel_month)[1]
    with get_db_conn(repo_db_path) as conn:
        dip_df = pd.read_sql("SELECT id, nome, cognome, ruolo, costo_orario, livello, tipologia_contratto, orario_settimanale_json FROM dipendenti ORDER BY cognome ASC, nome ASC", conn)
        salvati_tutti_df = pd.read_sql("SELECT * FROM presenze_giornaliere WHERE anno=? AND mese=?", conn, params=(sel_year, sel_month))
        salvati_cococo_df = pd.read_sql("SELECT * FROM presenze_riepilogo_cococo WHERE anno=? AND mese=?", conn, params=(sel_year, sel_month))
        chiusure_df = pd.read_sql("SELECT * FROM chiusure_ente", conn)

    dip_assunti = dip_df[dip_df['tipologia_contratto'] == 'Assunto']
    dip_cococo = dip_df[dip_df['tipologia_contratto'] == 'Co.co.co']

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Presenze Assunti {sel_month:02d}-{sel_year}"
    ws.views.sheetView[0].showGridLines = True

    thin_side = Side(style='thin', color='B0B0B0')
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    header_fill_main = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid") # Dark Navy
    header_font_main = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    
    header_fill_summary = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    summary_cell_fill = PatternFill(start_color="FFF9E6", end_color="FFF9E6", fill_type="solid")
    
    weekend_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    weekend_font = Font(name="Calibri", size=10, color="7F7F7F")
    
    not_saved_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    not_saved_font = Font(name="Calibri", size=10, italic=True, color="C00000")

    headers = ["Dipendente", "Stato Cartellino"]
    weekend_col_indices = []
    
    for day in range(1, num_days + 1):
        d_date = dt.date(sel_year, sel_month, day)
        day_name = DAYS_NAME_IT[d_date.weekday()][:3]
        headers.append(f"{day:02d}-{day_name}")
        if d_date.weekday() >= 5:
            weekend_col_indices.append(len(headers))

    summary_headers = [
        "Tot. Ore Lav.", "Buoni Pasto", "GG Ferie", "Ore Ferie",
        "GG Malattia", "Ore Malattia", "Ore L. 104", "Ore Permessi / ROL"
    ]
    headers.extend(summary_headers)
    ws.append(headers)

    for _, dip in dip_assunti.iterrows():
        dip_id = dip['id']
        nome_raw = f"{dip.get('nome', '')} {dip.get('cognome', '')}".strip()
        
        orario_str = dip.get('orario_settimanale_json', '')
        try: orario = json.loads(orario_str) if orario_str else {}
        except: orario = {}
        default_h = [orario.get('Lun', 8.0), orario.get('Mar', 8.0), orario.get('Mer', 8.0),
                     orario.get('Gio', 6.0), orario.get('Ven', 6.0), orario.get('Sab', 0.0), orario.get('Dom', 0.0)]
        
        dip_salvati = salvati_tutti_df[salvati_tutti_df['dipendente_id'] == dip_id]
        has_saved = not dip_salvati.empty
        
        if solo_salvati and not has_saved:
            continue
            
        stato_str = "✅ Salvato" if has_saved else "⚠️ Non compilato"
        row_vals = [nome_raw, stato_str]
        
        tot_ore_lav = 0.0
        tot_buoni_pasto = 0
        tot_gg_ferie = 0
        tot_ore_ferie = 0.0
        tot_gg_mal = 0
        tot_ore_mal = 0.0
        tot_ore_104 = 0.0
        tot_ore_rol = 0.0

        for day in range(1, num_days + 1):
            d_date = dt.date(sel_year, sel_month, day)
            day_idx = d_date.weekday()
            contract_h = float(default_h[day_idx])
            is_weekend = day_idx >= 5
            is_nat_hol, _ = is_festivita_nazionale(d_date)
            
            is_comp_hol = False
            for _, ch in chiusure_df.iterrows():
                if dt.date.fromisoformat(ch['start_date']) <= d_date <= dt.date.fromisoformat(ch['end_date']):
                    is_comp_hol = True
                    break

            if not has_saved:
                if is_weekend: val_giorno = "\\"
                elif is_nat_hol: val_giorno = "FS"
                elif is_comp_hol: val_giorno = "CH"
                else: val_giorno = ""
            else:
                day_saved = dip_salvati[dip_salvati['giorno'] == day]
                if not day_saved.empty:
                    causale_db = day_saved['causale'].values[0]
                    def_st = causale_db if causale_db in LISTA_CAUSALI_LEGGE else "Lavorato Ordinario"
                    def_hr = float(day_saved['ore_lavorate'].values[0])
                else:
                    if is_weekend: def_st, def_hr = "Riposo (Weekend)", 0.0
                    elif is_nat_hol: def_st, def_hr = "Festività", 0.0
                    elif is_comp_hol: def_st, def_hr = "Chiusura Aziendale", 0.0
                    elif contract_h > 0: def_st, def_hr = "Lavorato Ordinario", contract_h
                    else: def_st, def_hr = "Riposo (Weekend)", 0.0

                tot_ore_lav += def_hr
                
                # Regola Buoni Pasto: 1 buono pasto solo quando le ore effettivamente lavorate raggiungono la soglia (default 8.0h)
                if def_hr >= soglia_buono_pasto:
                    tot_buoni_pasto += 1

                ore_assenza = max(0.0, contract_h - def_hr)
                if def_st == "Ferie":
                    if def_hr == 0: tot_gg_ferie += 1
                    tot_ore_ferie += ore_assenza
                elif def_st == "Malattia":
                    if def_hr == 0: tot_gg_mal += 1
                    tot_ore_mal += ore_assenza
                elif "104" in def_st:
                    tot_ore_104 += ore_assenza
                elif "Permesso" in def_st or "ROL" in def_st:
                    tot_ore_rol += ore_assenza

                if def_st in ["Lavorato Ordinario", "Smart Working (Lavoro Agile)"]:
                    if def_hr > 0:
                        val_giorno = int(def_hr) if def_hr.is_integer() else def_hr
                    else:
                        val_giorno = "\\" if is_weekend else ""
                elif def_hr == 0:
                    if "Riposo" in def_st: val_giorno = "\\"
                    elif def_st == "Ferie": val_giorno = "F"
                    elif def_st == "Malattia": val_giorno = "M"
                    elif "104" in def_st: val_giorno = "104"
                    elif "Maternità" in def_st: val_giorno = "MAT"
                    elif "Matrimoniale" in def_st: val_giorno = "MATR"
                    elif "Infortunio" in def_st: val_giorno = "INF"
                    elif "Festività" in def_st: val_giorno = "FS"
                    elif "Chiusura" in def_st: val_giorno = "CH"
                    elif "Permesso" in def_st or "ROL" in def_st: val_giorno = "ROL"
                    else: val_giorno = def_st[:4].upper()
                else:
                    sigla = "104" if "104" in def_st else ("ROL" if "ROL" in def_st or "Permesso" in def_st else def_st[:3])
                    val_giorno = f"{int(def_hr) if def_hr.is_integer() else def_hr}h ({sigla})"

            row_vals.append(val_giorno)

        if has_saved:
            row_vals.extend([
                int(tot_ore_lav) if tot_ore_lav.is_integer() else tot_ore_lav,
                tot_buoni_pasto,
                tot_gg_ferie,
                int(tot_ore_ferie) if tot_ore_ferie.is_integer() else tot_ore_ferie,
                tot_gg_mal,
                int(tot_ore_mal) if tot_ore_mal.is_integer() else tot_ore_mal,
                int(tot_ore_104) if tot_ore_104.is_integer() else tot_ore_104,
                int(tot_ore_rol) if tot_ore_rol.is_integer() else tot_ore_rol
            ])
        else:
            row_vals.extend([0, 0, 0, 0, 0, 0, 0, 0])

        ws.append(row_vals)

    max_row = ws.max_row
    max_col = ws.max_column
    start_summary_col = 3 + num_days

    for r in range(1, max_row + 1):
        is_row_saved = (ws.cell(row=r, column=2).value == "✅ Salvato") if r > 1 else True
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border_cell
            
            if r == 1:
                cell.font = header_font_main
                if c >= start_summary_col:
                    cell.fill = header_fill_summary
                else:
                    cell.fill = header_fill_main
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.font = Font(name="Calibri", size=10)
                if c == 1:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    if not is_row_saved:
                        cell.fill = not_saved_fill
                        cell.font = not_saved_font
                elif c == 2:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if not is_row_saved:
                        cell.fill = not_saved_fill
                        cell.font = not_saved_font
                elif c < start_summary_col:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if c in weekend_col_indices:
                        cell.fill = weekend_fill
                        cell.font = weekend_font
                    elif not is_row_saved:
                        cell.fill = not_saved_fill
                else:
                    cell.fill = summary_cell_fill
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.font = Font(name="Calibri", size=10, bold=True)

    ws.column_dimensions["A"].width = max(len(str(ws.cell(row=r, column=1).value or '')) for r in range(1, max_row+1)) + 4
    ws.column_dimensions["B"].width = 16
    for c in range(3, start_summary_col):
        col_let = get_column_letter(c)
        ws.column_dimensions[col_let].width = 8
    for c in range(start_summary_col, max_col + 1):
        col_let = get_column_letter(c)
        ws.column_dimensions[col_let].width = 14
    ws.row_dimensions[1].height = 26

    # FOGLIO 2: RIEPILOGO MENSILE CO.CO.CO (Niente presenze giornaliere, solo riepilogativo)
    if not dip_cococo.empty:
        ws_co = wb.create_sheet(title="Riepilogo Co.co.co")
        ws_co.views.sheetView[0].showGridLines = True
        
        headers_co = [
            "Collaboratore", "Contratto", "Livello CCNL", "Mansione / Ruolo",
            "Ore Svolte nel Mese", "Tariffa Oraria (€/h)", "Totale Compenso (€)",
            "Stato Riepilogo", "Note / Attività Svolte"
        ]
        ws_co.append(headers_co)
        
        for _, dip in dip_cococo.iterrows():
            c_id = dip['id']
            nome_co = f"{dip.get('cognome', '')} {dip.get('nome', '')}".strip()
            costo_h = float(dip.get('costo_orario', 0.0))
            
            row_saved = salvati_cococo_df[salvati_cococo_df['dipendente_id'] == c_id]
            has_saved_co = not row_saved.empty
            
            if solo_salvati and not has_saved_co:
                continue
                
            ore_co = float(row_saved['ore_lavorate'].values[0]) if has_saved_co else 0.0
            note_co = str(row_saved['note'].values[0]) if has_saved_co and pd.notna(row_saved['note'].values[0]) else ""
            tot_euro = ore_co * costo_h
            stato_co = "✅ Registrato" if has_saved_co else "⚠️ Non compilato"
            
            ws_co.append([
                nome_co,
                "Co.co.co",
                str(dip.get('livello', 'VI')),
                str(dip.get('ruolo', '')),
                ore_co if not ore_co.is_integer() else int(ore_co),
                costo_h,
                tot_euro,
                stato_co,
                note_co
            ])
            
        max_r_co = ws_co.max_row
        max_c_co = ws_co.max_column
        for r in range(1, max_r_co + 1):
            is_saved_co = (ws_co.cell(row=r, column=8).value == "✅ Registrato") if r > 1 else True
            for c in range(1, max_c_co + 1):
                cell = ws_co.cell(row=r, column=c)
                cell.border = border_cell
                if r == 1:
                    cell.fill = header_fill_main
                    cell.font = header_font_main
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.font = Font(name="Calibri", size=10)
                    if c == 1:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                        if not is_saved_co:
                            cell.fill = not_saved_fill
                            cell.font = not_saved_font
                    elif c in [2, 3, 8]:
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                        if not is_saved_co and c == 8:
                            cell.fill = not_saved_fill
                            cell.font = not_saved_font
                    elif c == 5:
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                        cell.number_format = '#,##0.0' if isinstance(cell.value, float) else '#,##0'
                    elif c == 6:
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                        cell.number_format = '€ #,##0.00'
                    elif c == 7:
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                        cell.number_format = '€ #,##0.00'
                        cell.font = Font(name="Calibri", size=10, bold=True)
                        cell.fill = summary_cell_fill
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                        
        ws_co.row_dimensions[1].height = 26
        for c in range(1, max_c_co + 1):
            col_letter = get_column_letter(c)
            max_len = max(len(str(ws_co.cell(row=r, column=c).value or '')) for r in range(1, max_r_co + 1))
            ws_co.column_dimensions[col_letter].width = max(max_len + 4, 12)

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def genera_tracciato_bpe_excel(repo_db_path, sel_year, sel_month, soglia_buono_pasto=DEFAULT_SOGLIA_BUONO_PASTO, solo_salvati=False, mese_in_uso=None, anno_in_uso=None):
    """
    Genera il file conforme per la ricarica dei Buoni Pasto Elettronici (BPE) formattato come tabella con bordi.
    Rispetta esattamente le 11 intestazioni del tracciato ufficiale (foglio 'tracciato_BPE'),
    festività nazionali, chiusure ente e soglia oraria rigorosa (default 8.0h).
    """
    if mese_in_uso is None:
        mese_in_uso = dt.date.today().month
    if anno_in_uso is None:
        anno_in_uso = dt.date.today().year

    num_days = calendar.monthrange(sel_year, sel_month)[1]
    with get_db_conn(repo_db_path) as conn:
        dip_df = pd.read_sql("SELECT id, nome, cognome, orario_settimanale_json FROM dipendenti WHERE tipologia_contratto = 'Assunto' ORDER BY cognome ASC, nome ASC", conn)
        salvati_tutti_df = pd.read_sql("SELECT * FROM presenze_giornaliere WHERE anno=? AND mese=?", conn, params=(sel_year, sel_month))
        chiusure_df = pd.read_sql("SELECT * FROM chiusure_ente", conn)

    bpe_rows = []
    for _, dip in dip_df.iterrows():
        dip_id = dip['id']
        nome_raw = f"{dip.get('nome', '')} {dip.get('cognome', '')}".strip()
        nome_norm = " ".join(nome_raw.upper().split())

        matricola_ufficiale = MAPPA_MATRICOLE.get(nome_norm, 0)
        if matricola_ufficiale == 0:
            cifre = "".join([c for c in str(dip_id) if c.isdigit()])
            matricola_ufficiale = int(cifre) if cifre else 0

        orario = parse_orario_settimanale(dip.get('orario_settimanale_json', ''))
        default_h = [orario['Lun'], orario['Mar'], orario['Mer'], orario['Gio'], orario['Ven'], orario['Sab'], orario['Dom']]

        dip_salvati = salvati_tutti_df[salvati_tutti_df['dipendente_id'] == dip_id]
        has_saved = not dip_salvati.empty

        if solo_salvati and not has_saved:
            continue

        if not has_saved:
            tot_buoni = 0
        else:
            tot_buoni = 0
            for day in range(1, num_days + 1):
                d_date = dt.date(sel_year, sel_month, day)
                day_idx = d_date.weekday()
                contract_h = float(default_h[day_idx])
                is_weekend = day_idx >= 5
                is_nat_hol, _ = is_festivita_nazionale(d_date)

                is_comp_hol = False
                for _, ch in chiusure_df.iterrows():
                    if dt.date.fromisoformat(ch['start_date']) <= d_date <= dt.date.fromisoformat(ch['end_date']):
                        is_comp_hol = True
                        break

                day_saved = dip_salvati[dip_salvati['giorno'] == day]
                if not day_saved.empty:
                    def_hr = float(day_saved['ore_lavorate'].values[0])
                elif is_weekend or is_nat_hol or is_comp_hol:
                    def_hr = 0.0
                else:
                    def_hr = contract_h

                if def_hr >= soglia_buono_pasto:
                    tot_buoni += 1

        bpe_rows.append({
            "Cod_Cliente_BPE": "A00014616",
            "Nome Cliente": "En.A.P. Puglia",
            "Matricola DIP": int(matricola_ufficiale),
            "Nome Dipendente": nome_norm,
            "N_Buoni": int(tot_buoni),
            "Valore": 600,
            "Giorno Ricarica": 2,
            "Mese Ricarica": int(mese_in_uso),
            "Anno ricarica": int(anno_in_uso),
            "Riferimento Cliente": "Antonio Mazzilli",
            "Mail Referente Cliente": "a.mazzilli@enappuglia.net"
        })

    df_bpe_out = pd.DataFrame(bpe_rows)
    output_bpe = io.BytesIO()
    with pd.ExcelWriter(output_bpe, engine='openpyxl') as writer:
        df_bpe_out.to_excel(writer, index=False, sheet_name='tracciato_BPE')
        ws_bpe = writer.sheets['tracciato_BPE']
        format_excel_table(ws_bpe, header_fill_color="1F4E78", is_zebra=True)

    return output_bpe.getvalue()


class EsportatoreRendiconto:
    @staticmethod
    def genera_excel(progetto: ProgettoFormativo, risultato: RisultatoSchemaAUO) -> bytes:
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df_voci = pd.DataFrame([
                {
                    "Voce di Costo": v.voce,
                    "Regime": v.regime,
                    "Budget Massimo AUO (€)": v.budget_massimo_auo,
                    "Parametro / Svolto": v.parametro_svolto_presenza,
                    "Spesa Effettiva (€)": v.spesa_effettiva,
                    "Decurtazione (€)": v.decurtazione_applicata,
                    "Importo Riconosciuto (€)": v.importo_riconosciuto,
                    "Note di Conformità": v.note_conformita
                }
                for v in risultato.voci_analitiche
            ])
            df_voci.to_excel(writer, sheet_name="Rendiconto", index=False)
            ws_rend = writer.sheets["Rendiconto"]
            format_excel_table(ws_rend, header_fill_color="1F4E78")
            
            for r in range(2, ws_rend.max_row + 1):
                for col_idx in [3, 5, 6, 7]:
                    c_cell = ws_rend.cell(row=r, column=col_idx)
                    if isinstance(c_cell.value, (int, float)):
                        c_cell.number_format = '€ #,##0.00'

            d_sint = [
                {"Indicatore": "Codice Pratica / CUP", "Valore": progetto.codice_progetto},
                {"Indicatore": "Titolo / Profilo", "Valore": progetto.titolo_progetto},
                {"Indicatore": "Sede Operativa", "Valore": progetto.sede_operativa},
                {"Indicatore": "Numero Conto Corrente / IBAN", "Valore": getattr(progetto, "conto_corrente", "") or "N/D"},
                {"Indicatore": "Data Inizio / Avvio Progetto", "Valore": format_date_it(progetto.data_inizio)},
                {"Indicatore": "Data Fine Aula", "Valore": format_date_it(progetto.data_fine_aula)},
                {"Indicatore": "Data Fine AUO (Art. 14)", "Valore": format_date_it(progetto.data_fine_auo)},
                {"Indicatore": "Finanziamento Concesso da AUO (€)", "Valore": format_euro(progetto.regolamento.finanziamento_massimo_auo)},
                {"Indicatore": "MASSIMO RENDICONTABILE AMMISSIBILE (€)", "Valore": format_euro(risultato.massimo_rendicontabile)},
                {"Indicatore": "Speso Effettivo di Progetto (€)", "Valore": format_euro(risultato.speso_effettivo)},
                {"Indicatore": "Saldo Spendibile Residuo (€)", "Valore": format_euro(risultato.saldo_vs_speso)},
            ]
            pd.DataFrame(d_sint).to_excel(writer, sheet_name="Sintesi", index=False)
            ws_sint = writer.sheets["Sintesi"]
            format_excel_table(ws_sint, header_fill_color="2F5597")

        return output.getvalue()

    @staticmethod
    def genera_csv(progetto: ProgettoFormativo, risultato: RisultatoSchemaAUO) -> str:
        df_voci = pd.DataFrame([
            {
                "Voce": v.voce,
                "Regime": v.regime,
                "Budget_AUO": v.budget_massimo_auo,
                "Parametro_Presenza": v.parametro_svolto_presenza,
                "Spesa_Fatturata": v.spesa_effettiva,
                "Decurtazione": v.decurtazione_applicata,
                "Importo_Riconosciuto": v.importo_riconosciuto,
                "Note": v.note_conformita,
            }
            for v in risultato.voci_analitiche
        ])
        return df_voci.to_csv(index=False, sep=";", decimal=",")


# =====================================================================
# INIZIALIZZAZIONE DATI DEMO E APPLICAZIONE PRINCIPALE
# =====================================================================

def inizializza_demo(repo: ProgettoRepository):
    if repo.demo_gia_inizializzata():
        return

    with get_db_conn(repo.db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM dipendenti")
        if cursor.fetchone()[0] == 0:
            default_dip = [
                ("DIP_01", "Mario", "Rossi", "DIREZIONE | B41 | VII", 42.00, 450.0, 1, "Tutte (Trasversale)", "Assunto", "VII"),
                ("DIP_02", "Luigi", "Bianchi", "COPROGETTAZIONE | B12 | VI", 40.00, 480.0, 1, "Tutte (Trasversale)", "Co.co.co", "VI"),
                ("DIP_03", "Giulia", "Ferrari", "COLLABORATORE AMMINISTRATIVO | B42 | II - III- IV", 35.00, 550.0, 1, "Tutte (Trasversale)", "Assunto", "IV"),
                ("DIP_04", "Antonio", "Esposito", "COORDINAMENTO | B42 | VI - VII, Tutor | B21 | V", 34.00, 600.0, 0, "Corato, Andria", "Assunto", "VI"),
                ("DIP_07", "Elena", "Greco", "Tutor | B21 | V", 26.00, 750.0, 0, "Taranto", "Assunto", "V"),
                ("DIP_11", "Luca", "De Luca", "Docente | B21 |", 20.00, 900.0, 0, "Taranto", "Co.co.co", "V"),
            ]
            cursor.executemany("INSERT INTO dipendenti (id, nome, cognome, ruolo, costo_orario, ore_residue, is_trasversale, sedi, tipologia_contratto, livello) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", default_dip)
            conn.commit()

    if not repo.carica_tutti():
        demo_setup = [
            ("934233C4", "Operatore della ristorazione - Cucina", "Via C. Pavese, 60 - Corato (BA)", "B54D26005390009"),
            ("4CB55936", "Operatore del benessere - Estetica", "Via C. Fracanzano - Bisceglie (BAT)", "B14D26004570009"),
            ("BAEB9BD9", "Operatore meccanico - Macchine utensili", "Via D'Alò Alfieri - Taranto (TA)", "B54D26005400009"),
        ]
        for prat, tit, sed, cup in demo_setup:
            p = ProgettoFormativo(
                codice_progetto=f"{prat} ({cup})", titolo_progetto=tit, sede_operativa=sed,
                codice_pratica=prat, codice_cup=cup, speso_totale=165000.0,
                ore_aula_svolte=850.0, monte_ore_presenza_aula_allievi=14500.0,
                ore_stage_svolte=200.0, monte_ore_presenza_stage_allievi=3400.0
            )
            repo.salva(p)
            
    repo.segna_demo_inizializzata()


def genera_pdf_mensile(chiave_mese: str, df_stampa_long: pd.DataFrame, df_quad_m: pd.DataFrame) -> bytes:
    """Genera un report PDF A4 orizzontale scaricabile da qualsiasi browser (senza dipendere da popup/iframe)."""
    from fpdf import FPDF

    def clean_txt(val: Any) -> str:
        txt = str(val if val is not None else "").replace("€", "EUR").replace("\u20ac", "EUR")
        return txt.encode("latin-1", "replace").decode("latin-1")

    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    pdf.set_font("Arial", style="B", size=14)
    pdf.cell(0, 9, clean_txt(f"Report Allocazione Mensile - {chiave_mese}"), ln=True, align="C")
    pdf.ln(2)

    def draw_table(title: str, df_tbl: pd.DataFrame, cols: List[str], widths: List[int], aligns: List[str]) -> None:
        pdf.set_font("Arial", style="B", size=11)
        pdf.cell(0, 7, clean_txt(title), ln=True)
        pdf.set_font("Arial", style="B", size=7)
        pdf.set_fill_color(31, 78, 120)
        pdf.set_text_color(255, 255, 255)
        for c_name, w, al in zip(cols, widths, aligns):
            pdf.cell(w, 6, clean_txt(c_name)[:max(3, w // 2)], border=1, align=al, fill=True)
        pdf.ln()

        pdf.set_font("Arial", size=7)
        pdf.set_text_color(0, 0, 0)
        for _, row in df_tbl.iterrows():
            vals = [clean_txt(row.get(c, "")) for c in cols]
            max_lines = 1
            for val, w in zip(vals, widths):
                str_w = pdf.get_string_width(val)
                lines_cnt = int(str_w / max(4, w - 2)) + 1
                if lines_cnt > max_lines:
                    max_lines = lines_cnt
            row_h = max(5, max_lines * 4)
            if pdf.get_y() + row_h > 192:
                pdf.add_page()
                pdf.set_font("Arial", style="B", size=7)
                pdf.set_fill_color(31, 78, 120)
                pdf.set_text_color(255, 255, 255)
                for c_name, w, al in zip(cols, widths, aligns):
                    pdf.cell(w, 6, clean_txt(c_name)[:max(3, w // 2)], border=1, align=al, fill=True)
                pdf.ln()
                pdf.set_font("Arial", size=7)
                pdf.set_text_color(0, 0, 0)

            y0 = pdf.get_y()
            for val, w, al in zip(vals, widths, aligns):
                x0 = pdf.get_x()
                pdf.cell(w, row_h, "", border=1)
                pdf.set_xy(x0, y0 + (1 if max_lines > 1 else 0.5))
                pdf.multi_cell(w, 4, val, border=0, align=al)
                pdf.set_xy(x0 + w, y0)
            pdf.set_y(y0 + row_h)
        pdf.ln(4)

    if not df_stampa_long.empty:
        draw_table(
            "1. Dettaglio Operativo per Dipendente e Commessa",
            df_stampa_long,
            ["Dipendente", "PRJ", "Commessa", "Contratto", "Livello", "N° C/C", "Mansione", "Ore", "Importo"],
            [35, 24, 52, 18, 13, 30, 62, 18, 25],
            ["L", "C", "L", "C", "C", "C", "L", "R", "R"],
        )

    if not df_quad_m.empty:
        df_q_pdf = df_quad_m.copy()
        for c_eu in ["Fabbisogno Mese (€)", "Totale Imputato nel Mese (€)", "Scoperto a Carico Ente (€)"]:
            if c_eu in df_q_pdf.columns:
                df_q_pdf[c_eu] = df_q_pdf[c_eu].apply(lambda v: format_euro(v) if isinstance(v, (int, float)) else v)
        draw_table(
            "2. Quadratura Dipendenti nel Mese",
            df_q_pdf,
            ["Dipendente", "Tipologia", "Ore Lavorate Mese", "Ore Spalmabili nel Mese", "Costo Orario", "Fabbisogno Mese (€)", "Totale Imputato nel Mese (€)", "Scoperto a Carico Ente (€)"],
            [45, 22, 28, 32, 25, 40, 42, 43],
            ["L", "C", "R", "R", "R", "R", "R", "R"],
        )

    tmp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
    tmp_path = tmp_pdf.name
    tmp_pdf.close()
    try:
        pdf.output(tmp_path)
        return Path(tmp_path).read_bytes()
    finally:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)


def _get_configured_users() -> Dict[str, str]:
    """Legge gli eventuali utenti multipli da GESTIONE_CORSI_USERS (es. 'mario:pwd1,anna:pwd2' o JSON) o secrets [users]."""
    users: Dict[str, str] = {}
    raw_env = os.environ.get("GESTIONE_CORSI_USERS", "").strip()
    if raw_env:
        if raw_env.startswith("{"):
            try:
                parsed = json.loads(raw_env)
                if isinstance(parsed, dict):
                    for k, v in parsed.items():
                        if str(k).strip() and str(v).strip():
                            users[str(k).strip()] = str(v).strip()
            except Exception:
                pass
        else:
            for item in raw_env.split(","):
                if ":" in item:
                    u, p = item.split(":", 1)
                    if u.strip() and p.strip():
                        users[u.strip()] = p.strip()
    try:
        secret_users = st.secrets.get("users", None)
        if isinstance(secret_users, dict):
            for k, v in secret_users.items():
                if str(k).strip() and str(v).strip():
                    users[str(k).strip()] = str(v).strip()
    except Exception:
        pass
    return users


def _get_configured_password() -> str:
    """Legge la password opzionale da variabile d'ambiente o Streamlit secrets."""
    env_pw = os.environ.get("GESTIONE_CORSI_PASSWORD", "").strip()
    if env_pw:
        return env_pw
    try:
        secret_pw = st.secrets.get("APP_PASSWORD", "")
        return str(secret_pw).strip() if secret_pw else ""
    except Exception:
        return ""


def _auth_abilitata() -> bool:
    """Verifica se è attiva una protezione con password (singola o multi-utente)."""
    return bool(_get_configured_password() or _get_configured_users())


def _verifica_accesso() -> bool:
    """Mostra il login se è configurata una password di accesso (es. uso web/rete/cloud)."""
    configured_pw = _get_configured_password()
    configured_users = _get_configured_users()
    if not configured_pw and not configured_users:
        return True
    if st.session_state.get("auth_ok"):
        return True

    now_ts = time.time()
    lock_until = float(st.session_state.get("auth_lock_until", 0.0) or 0.0)

    _, col_login, _ = st.columns([1, 1.4, 1])
    with col_login:
        st.title("🔒 Accesso Gestionale OF/2024")
        st.caption("Accesso Web centralizzato — inserisci le credenziali configurate per questa istanza.")
        if lock_until > now_ts:
            wait_sec = int(math.ceil(lock_until - now_ts))
            st.error(f"Troppi tentativi errati. Riprova tra {wait_sec} secondi.")
            return False

        with st.form("login_form", clear_on_submit=False):
            user_input = st.text_input("Utente").strip() if configured_users else ""
            pwd_input = st.text_input("Password", type="password")
            submitted = st.form_submit_button("Accedi", type="primary", use_container_width=True)

        if submitted:
            ok = False
            logged_user = "Utente"
            if configured_users:
                expected = configured_users.get(user_input)
                if expected is not None and hmac.compare_digest(pwd_input, expected):
                    ok = True
                    logged_user = user_input
            if not ok and configured_pw and (not configured_users or not user_input):
                if hmac.compare_digest(pwd_input, configured_pw):
                    ok = True
                    logged_user = user_input or "Amministratore"

            if ok:
                st.session_state["auth_ok"] = True
                st.session_state["auth_user"] = logged_user
                st.session_state["auth_fail_count"] = 0
                st.session_state["auth_lock_until"] = 0.0
                st.rerun()
            else:
                fails = int(st.session_state.get("auth_fail_count", 0)) + 1
                st.session_state["auth_fail_count"] = fails
                if fails >= 5:
                    st.session_state["auth_lock_until"] = time.time() + 15.0
                    st.session_state["auth_fail_count"] = 0
                st.error("Credenziali non corrette.")
    return False


def main():
    st.set_page_config(page_title="Gestione Integrata OF/2024", layout="wide")

    if not _verifica_accesso():
        st.stop()

    if "key_grid_dip" not in st.session_state:
        st.session_state["key_grid_dip"] = 0

    repo = ProgettoRepository()
    inizializza_demo(repo)

    is_server_mode = os.environ.get("GESTIONE_CORSI_SERVER_MODE") == "1"
    if _auth_abilitata():
        auth_user = st.session_state.get("auth_user", "Utente")
        st.sidebar.caption(f"👤 Connesso come: **{auth_user}**")
        if st.sidebar.button("🚪 Esci (Logout)", use_container_width=True):
            st.session_state["auth_ok"] = False
            st.session_state.pop("auth_user", None)
            st.rerun()
        st.sidebar.markdown("---")
    elif is_server_mode:
        st.sidebar.warning("⚠️ **Accesso senza password**: imposta `GESTIONE_CORSI_PASSWORD` per proteggere l'istanza web.")
        st.sidebar.markdown("---")

    # Iniezione CSS per stampa PDF
    st.markdown("""
        <style>
        #sezione-stampa-mensile, #sezione-stampa-previsionale { display: none; }
        @media print {
            @page { size: landscape !important; margin: 6mm 8mm !important; }
            body { visibility: hidden !important; margin: 0 !important; padding: 0 !important; }
            #sezione-stampa-mensile, #sezione-stampa-mensile *, #sezione-stampa-previsionale, #sezione-stampa-previsionale * { visibility: visible !important; }
            #sezione-stampa-mensile, #sezione-stampa-previsionale {
                position: absolute !important; top: 0 !important; left: 0 !important;
                width: 100% !important; margin: 0 !important; padding: 0 !important;
                display: block !important; background: #ffffff !important;
            }
        }
        </style>
    """, unsafe_allow_html=True)

    # ---------------------------------------------------------
    # SIDEBAR INTEGRATA
    # ---------------------------------------------------------
    st.sidebar.header("⚙️ Parametri & Orizzonte Temporale")
    anno_simulazione = st.sidebar.selectbox("Esercizio Contabile:", [2026, 2027, 2028, 2029, 2030], index=0)
    ore_annue_base = st.sidebar.number_input(f"Monte Ore Contrattuale Annuo {anno_simulazione} (h):", min_value=500.0, max_value=2000.0, value=1590.0, step=10.0)

    st.sidebar.markdown("---")
    st.sidebar.subheader("📊 % Max Personale per Scadenza")
    usa_schema_auto = st.sidebar.checkbox("Attiva Calcolo Dinamico per Fasce", value=True)
    perc_2m = st.sidebar.slider("1. Chiusura Immediata (< 2 mesi)", 10, 100, 80, 5, "%d%%", disabled=not usa_schema_auto)
    perc_6m = st.sidebar.slider("2. Breve Termine (2 - 6 mesi)", 10, 100, 65, 5, "%d%%", disabled=not usa_schema_auto)
    perc_12m = st.sidebar.slider("3. Medio Termine (6 - 12 mesi)", 10, 100, 50, 5, "%d%%", disabled=not usa_schema_auto)
    perc_24m = st.sidebar.slider("4. Pluriennale Medio (1 - 2 anni)", 10, 100, 35, 5, "%d%%", disabled=not usa_schema_auto)
    perc_oltre = st.sidebar.slider("5. Lungo Termine (> 2 anni)", 10, 100, 20, 5, "%d%%", disabled=not usa_schema_auto)

    st.sidebar.markdown("---")
    st.sidebar.subheader("💾 Salvataggio & Backup Sicuro")
    if os.path.exists(repo.db_path):
        try:
            bytes_data = esporta_backup_sqlite(repo.db_path)
            st.sidebar.download_button(
                label="📥 Scarica Backup Database (.db)",
                data=bytes_data,
                file_name=f"Backup_Gestionale_{datetime.now().strftime('%Y%m%d_%H%M')}.db",
                mime="application/octet-stream",
                use_container_width=True
            )
        except Exception as exc:
            st.sidebar.warning(f"Backup non disponibile al momento: {exc}")

    uploaded_db = st.sidebar.file_uploader("📤 Ripristina da Backup:", type=["db"])
    if uploaded_db is not None:
        if st.sidebar.button("⚠️ Conferma Ripristino DB", type="primary", use_container_width=True):
            try:
                ripristina_backup_sqlite(repo.db_path, bytes(uploaded_db.getbuffer()))
                ProgettoRepository(repo.db_path, force_init=True)
                for cache_key in ("matrice_mese_calcolata", "alloc_mese_euro", "alloc_mese_ore", "alloc_mese_dettaglio", "df_presenze_mese", "ore_corso_df"):
                    st.session_state.pop(cache_key, None)
                st.sidebar.success("Database verificato e ripristinato in sicurezza!")
                st.rerun()
            except Exception as exc:
                st.sidebar.error(f"Ripristino annullato: {exc}")

    if is_server_mode:
        st.sidebar.caption(f"🌐 **Web App attiva** · DB: `{repo.db_path.name}` ({SQLITE_JOURNAL_MODE})")

    # ---------------------------------------------------------
    # CORPO PRINCIPALE
    # ---------------------------------------------------------
    st.title("Gestione Integrata OF/2024 — AUO & Allocazione Personale")

    tab_cruscotto, tab_nuovo, tab_auo, tab_dipendenti, tab_festivita, tab_cartellino, tab_mensile, tab_ottimizzazione, tab_export = st.tabs([
        "📊 Cruscotto Saldi AUO", 
        "➕ Nuova Iniziativa", 
        "📑 Rendicontazione AUO",
        "👥 Anagrafica Dipendenti", 
        "🏛️ Calendario & Chiusure",    # <-- Nuova scheda Presenze 1
        "📅 Cartellino Presenze",       # <-- Nuova scheda Presenze 2
        "⚙️ Consuntivo & Allocazione", 
        "🔮 Ottimizzazione PuLP", 
        "📥 Export"
    ])

    def fmt_prj(prj_code, proj_list):
        for p in proj_list:
            if p.codice_progetto == prj_code: return f"{p.codice_progetto} — {p.titolo_progetto}"
        return prj_code

    # ---------------------------------------------------------
    # TAB 1: CRUSCOTTO AUO
    # ---------------------------------------------------------
    with tab_cruscotto:
        progetti = repo.carica_tutti()
        if not progetti:
            st.info("Nessun progetto in archivio.")
        else:
            righe = []
            for p in progetti:
                r = MotoreRendicontazioneAUO.elabora(p)
                ini_dt = to_date_obj(p.data_inizio) or date(2024, 9, 1)
                fa_dt = to_date_obj(p.data_fine_aula) or date(2029, 6, 30)
                fauo_dt = to_date_obj(p.data_fine_auo) or date(2029, 10, 31)
                
                # --- CALCOLI NUOVI ---
                speso = p.speso_totale or 0.0
                incassato = r.acconti_incassati
                perc_speso = (speso / incassato * 100) if incassato > 0 else 0.0
                
                # Allarme se speso supera l'80% di quanto incassato
                if incassato > 0 and speso >= (incassato * 0.8):
                    alert_status = "⚠️ Speso ≥ 80%"
                else:
                    alert_status = "✅ OK"

                righe.append({
                    "Codice": p.codice_progetto, "Profilo": p.titolo_progetto, "Sede": p.sede_operativa,
                    "N° Conto Corrente": getattr(p, "conto_corrente", "") or "",
                    "Inizio Progetto": ini_dt, "Fine Aula": fa_dt, "Fine AUO": fauo_dt, 
                    "Concesso (€)": p.regolamento.finanziamento_massimo_auo,
                    "Max Rendicontabile (€)": r.massimo_rendicontabile, 
                    "Ricevuto (€)": incassato,
                    "Speso (€)": speso,
                    "% Speso / Ricevuto": f"{format_num_eu(perc_speso, 1)} %",
                    "Alert Liquidità": alert_status,
                    "Saldo Spendibile (€)": r.saldo_vs_speso, 
                })
            
            tot_concesso = sum(r['Concesso (€)'] for r in righe)
            tot_ricevuto = sum(r['Ricevuto (€)'] for r in righe)
            tot_speso = sum(r['Speso (€)'] for r in righe)
            tot_saldo = sum(r['Saldo Spendibile (€)'] for r in righe)

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Totale Concesso", format_euro(tot_concesso))
            c2.metric("Totale Ricevuto (Acconti)", format_euro(tot_ricevuto))
            c3.metric("Totale Speso Effettivo", format_euro(tot_speso))
            c4.metric("Saldo Spendibile Residuo", format_euro(tot_saldo))

            # --- INIZIO MOTORE DI STAMPA CRUSCOTTO ---
            st.markdown("<br>", unsafe_allow_html=True)
            
            def genera_pdf_cruscotto(dati_righe, t_conc, t_ric, t_speso, t_saldo):
                from fpdf import FPDF
                
                # Funzione sicura per il PDF: converte € in EUR 
                def fmt_pdf(valore):
                    return format_euro(valore).replace("€", "EUR").replace("\u20ac", "EUR")
                
                # Funzione per pulire i testi da caratteri speciali
                def clean_text(testo):
                    return str(testo).encode('latin-1', 'replace').decode('latin-1')
                
                pdf = FPDF(orientation="L", unit="mm", format="A4")
                pdf.add_page()
                
                # Titolo
                pdf.set_font("Arial", style="B", size=15)
                pdf.cell(0, 10, f"Riepilogo Cruscotto Saldi AUO - {dt.date.today().strftime('%d/%m/%Y')}", ln=True, align="C")
                
                # Barra dei Totali
                pdf.set_font("Arial", style="B", size=10)
                pdf.set_fill_color(240, 240, 240)
                testo_totali = f"Totale Concesso: {fmt_pdf(t_conc)}  |  Ricevuto: {fmt_pdf(t_ric)}  |  Speso: {fmt_pdf(t_speso)}  |  Saldo: {fmt_pdf(t_saldo)}"
                pdf.cell(0, 10, testo_totali, border=1, ln=True, align="C", fill=True)
                pdf.ln(5)
                
                # --- MOTORE INTELLIGENTE PER TESTO A CAPO AUTOMATICO ---
                def stampa_riga(testi, larghezze, allineamenti, grassetto=False):
                    if grassetto:
                        pdf.set_font("Arial", style="B", size=8)
                        h_linea = 8
                    else:
                        pdf.set_font("Arial", size=7)
                        h_linea = 4  # Altezza di ogni singola riga di testo a capo
                        
                    # 1. Calcola quante righe fisiche servono per il testo più lungo
                    max_linee = 1
                    for i, testo in enumerate(testi):
                        w_utile = larghezze[i] - 2
                        w_testo = pdf.get_string_width(testo)
                        linee = int(w_testo / w_utile) + 1
                        if linee > max_linee:
                            max_linee = linee
                            
                    h_riga = max_linee * h_linea
                    
                    # 2. Salto pagina automatico se la riga non ci sta
                    if pdf.get_y() + h_riga > 190:
                        pdf.add_page()
                        
                    x_start = pdf.get_x()
                    y_start = pdf.get_y()
                    
                    # 3. Stampa le celle una per una
                    for i, testo in enumerate(testi):
                        x_corrente = pdf.get_x()
                        # Disegna il recinto della cella (vuoto ma con i bordi alti quanto la riga)
                        pdf.cell(larghezze[i], h_riga, "", border=1)
                        
                        # Torna indietro, calcola l'allineamento verticale e scrivi il testo
                        y_offset = (h_riga - h_linea)/2 if max_linee == 1 else 1
                        pdf.set_xy(x_corrente, y_start + y_offset)
                        pdf.multi_cell(larghezze[i], h_linea, testo, border=0, align=allineamenti[i])
                        
                        # Avanza alla colonna successiva
                        pdf.set_xy(x_corrente + larghezze[i], y_start)
                        
                    # Posiziona il cursore alla fine della riga generata
                    pdf.set_y(y_start + h_riga)
                # --------------------------------------------------------
                
                # Colonne Rimodulate: ELIMINATO ALERT, AGGIUNTO N° C/C
                col_w = [25, 60, 32, 20, 25, 25, 25, 18, 47] 
                headers = ["Codice", "Profilo", "N° C/C", "Fine AUO", "Concesso", "Ricevuto", "Speso", "% Spesa", "Saldo"]
                aligns = ["C", "L", "C", "C", "R", "R", "R", "C", "R"]
                
                # Stampa Intestazione
                stampa_riga(headers, col_w, aligns, grassetto=True)
                
                # Stampa Corpo Tabella
                for r in dati_righe:
                    f_auo = r["Fine AUO"].strftime("%d/%m/%y") if pd.notnull(r["Fine AUO"]) else ""
                    
                    valori = [
                        clean_text(r["Codice"]),
                        clean_text(r["Profilo"]),
                        clean_text(r.get("N° Conto Corrente", "") or "—"),
                        f_auo,
                        fmt_pdf(r["Concesso (€)"]),
                        fmt_pdf(r["Ricevuto (€)"]),
                        fmt_pdf(r["Speso (€)"]),
                        clean_text(r["% Speso / Ricevuto"]),
                        fmt_pdf(r["Saldo Spendibile (€)"])
                    ]
                    
                    stampa_riga(valori, col_w, aligns, grassetto=False)
                    
                temp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
                tmp_path = temp_pdf.name
                temp_pdf.close()
                try:
                    pdf.output(tmp_path)
                    with open(tmp_path, "rb") as f:
                        return f.read()
                finally:
                    if os.path.exists(tmp_path):
                        os.unlink(tmp_path)

            c_btn1, c_btn2 = st.columns([1, 1])
            with c_btn1:
                if st.button("⚙️ Prepara Stampa PDF", use_container_width=True):
                    try:
                        st.session_state['pdf_cruscotto'] = genera_pdf_cruscotto(righe, tot_concesso, tot_ricevuto, tot_speso, tot_saldo)
                    except ImportError:
                        st.error("⚠️ Manca la libreria fpdf. Esegui nel terminale: pip install fpdf")
            
            with c_btn2:
                if 'pdf_cruscotto' in st.session_state:
                    st.download_button(
                        label="📥 Scarica File PDF",
                        data=st.session_state['pdf_cruscotto'],
                        file_name="Cruscotto_AUO.pdf",
                        mime="application/pdf",
                        type="primary",
                        use_container_width=True
                    )
            st.markdown("<br>", unsafe_allow_html=True)
            # --- FINE MOTORE DI STAMPA CRUSCOTTO ---

            # Visualizzazione in formato europeo (€ 1.234,56) con parsing automatico al salvataggio
            df_cruscotto_ed = pd.DataFrame(righe)
            for _col_eu in ["Concesso (€)", "Max Rendicontabile (€)", "Ricevuto (€)", "Speso (€)", "Saldo Spendibile (€)"]:
                df_cruscotto_ed[_col_eu] = df_cruscotto_ed[_col_eu].apply(format_euro)

            ed_df = st.data_editor(
                df_cruscotto_ed, hide_index=True, use_container_width=True,
                column_config={
                    "N° Conto Corrente": st.column_config.TextColumn(label="N° Conto Corrente", help="Numero di conto corrente o IBAN dedicato all'iniziativa"),
                    "Inizio Progetto": st.column_config.DateColumn(format="DD-MM-YYYY"),
                    "Fine Aula": st.column_config.DateColumn(format="DD-MM-YYYY"),
                    "Fine AUO": st.column_config.DateColumn(format="DD-MM-YYYY"),
                    "Concesso (€)": st.column_config.TextColumn(help="Formato europeo: es. 630.402,50"),
                    "Max Rendicontabile (€)": st.column_config.TextColumn(disabled=True),
                    "Ricevuto (€)": st.column_config.TextColumn(disabled=True),
                    "Speso (€)": st.column_config.TextColumn(help="Formato europeo: es. 45.000,00"),
                    "% Speso / Ricevuto": st.column_config.TextColumn(disabled=True),
                    "Alert Liquidità": st.column_config.TextColumn(disabled=True),
                    "Saldo Spendibile (€)": st.column_config.TextColumn(disabled=True)
                }
            )
            if st.button("💾 Salva Modifiche Cruscotto", type="primary"):
                mappa = {p.codice_progetto: p for p in progetti}
                for _, row in ed_df.iterrows():
                    cod = str(row["Codice"])
                    if cod in mappa:
                        mappa[cod].titolo_progetto = str(row["Profilo"]).strip()
                        mappa[cod].sede_operativa = str(row["Sede"]).strip()
                        mappa[cod].conto_corrente = str(row.get("N° Conto Corrente", "") or "").strip()
                        mappa[cod].regolamento.finanziamento_massimo_auo = parse_euro_eu(row.get("Concesso (€)", 0.0))
                        mappa[cod].speso_totale = parse_euro_eu(row.get("Speso (€)", 0.0))
                        if pd.notna(row.get("Inizio Progetto")): mappa[cod].data_inizio = format_date_it(row.get("Inizio Progetto"))
                        if pd.notna(row.get("Fine Aula")): mappa[cod].data_fine_aula = format_date_it(row.get("Fine Aula"))
                        if pd.notna(row.get("Fine AUO")): mappa[cod].data_fine_auo = format_date_it(row.get("Fine AUO"))
                        repo.salva(mappa[cod])
                st.rerun()

                

    # ---------------------------------------------------------
    # TAB 2: NUOVA INIZIATIVA (CON RESET AUTOMATICO)
    # ---------------------------------------------------------
    with tab_nuovo:
        if "form_new_id" not in st.session_state: st.session_state.form_new_id = 0
        st.subheader("➕ Inserisci Nuova Iniziativa")
        with st.form(f"form_new_{st.session_state.form_new_id}"):
            c1, c2 = st.columns(2)
            pratica = c1.text_input("Codice Pratica (8 caratteri) *", placeholder="Es. 934233C4").strip().upper()
            cup = c2.text_input("Codice CUP (15 caratteri) *", placeholder="Es. B54D26005390009").strip().upper()
            titolo = st.text_input("Titolo / Profilo Professionale *", placeholder="Es. Operatore della ristorazione")
            c_s1, c_s2 = st.columns(2)
            sede = c_s1.text_input("Sede Operativa *", placeholder="Es. Via C. Pavese, 60 - Corato (BA)")
            conto_corrente = c_s2.text_input("Numero Conto Corrente / IBAN", placeholder="Es. IT00X0000000000000000000000").strip()
            
            c_d1, c_d2, c_d3, c_d4 = st.columns(4)
            importo = c_d1.number_input("Finanziamento Concesso (€)", value=630402.50, step=1000.0)
            dt_ini = c_d2.date_input("Data Avvio / Inizio *", value=dt.date(2024, 9, 1), format="DD-MM-YYYY")
            dt_fa = c_d3.date_input("Fine Lezioni Aula", value=dt.date(2029, 6, 30), format="DD-MM-YYYY")
            dt_fauo = c_d4.date_input("Termine Ultimo AUO", value=dt.date(2029, 10, 31), format="DD-MM-YYYY")

            col_b1, col_b2 = st.columns([3, 1])
            submit = col_b1.form_submit_button("💾 Salva Dati Iniziativa", type="primary", use_container_width=True)
            pulisci = col_b2.form_submit_button("🧹 Pulisci", use_container_width=True)

            if pulisci:
                st.session_state.form_new_id += 1
                st.rerun()

            if submit and pratica and titolo:
                cod = f"{pratica} ({cup})" if cup else pratica
                p_new = ProgettoFormativo(
                    codice_progetto=cod, codice_pratica=pratica, codice_cup=cup,
                    titolo_progetto=titolo, sede_operativa=sede,
                    conto_corrente=conto_corrente,
                    data_inizio=format_date_it(dt_ini),
                    data_fine_aula=format_date_it(dt_fa),
                    data_fine_auo=format_date_it(dt_fauo),
                    regolamento=RegolamentoAvvisoAUO(finanziamento_massimo_auo=importo)
                )
                repo.salva(p_new)
                st.session_state.form_new_id += 1
                st.success("Iniziativa registrata con successo e campi azzerati!")
                st.rerun()

    # ---------------------------------------------------------
    # TAB 3: RENDICONTAZIONE AUO (6 SOTTO-SCHEDE + ELIMINAZIONE)
    # ---------------------------------------------------------
    with tab_auo:
        progetti = repo.carica_tutti()
        if not progetti:
            st.info("Nessun progetto disponibile. Aggiungine uno nella scheda '➕ Nuova Iniziativa'.")
        else:
            sel_auo = st.selectbox("Seleziona Progetto:", [p.codice_progetto for p in progetti], format_func=lambda x: fmt_prj(x, progetti), key="sel_auo_tab3")
            prog = next(p for p in progetti if p.codice_progetto == sel_auo)
            ris = MotoreRendicontazioneAUO.elabora(prog)

            cc_str = getattr(prog, "conto_corrente", "") or "Non specificato"
            st.markdown(f"**📍 Sede:** {prog.sede_operativa} &nbsp;|&nbsp; **🏦 C/C:** {cc_str} &nbsp;|&nbsp; **Regolamento:** {prog.regolamento.estremi_avviso} — {prog.regolamento.estremi_auo}")
            if ris.saldo_vs_acconti > 0:
                delta_acconti_lbl = f"+{format_euro(ris.saldo_vs_acconti)} (Credito)"
                delta_acconti_col = "normal"
            elif ris.saldo_vs_acconti < 0:
                delta_acconti_lbl = f"-{format_euro(abs(ris.saldo_vs_acconti))} (Da restituire)"
                delta_acconti_col = "normal"
            else:
                delta_acconti_lbl = "€ 0,00 (Pareggio)"
                delta_acconti_col = "off"

            k1, k2, k3, k4, k5 = st.columns(5)
            k1.metric("Finanziamento AUO", format_euro(prog.regolamento.finanziamento_massimo_auo))
            k2.metric("Max Rendicontabile", format_euro(ris.massimo_rendicontabile))
            k3.metric("Acconti Incassati", format_euro(ris.acconti_incassati))
            k4.metric("Speso Effettivo", format_euro(ris.speso_effettivo))
            k5.metric(
                "Saldo Spendibile",
                format_euro(ris.saldo_vs_speso),
                delta=delta_acconti_lbl,
                delta_color=delta_acconti_col,
                help="Saldo Spendibile = Max Rendicontabile - Speso Effettivo - Impegni. Il badge sotto indica la differenza tra Max Rendicontabile e Acconti Incassati."
            )

            st.divider()

            sub_anagrafica, sub_didattica, sub_costi_reali, sub_contabilita, sub_quadro_auo, sub_parametri = st.tabs([
                "1. 🏢 Dati Attività & CUP", "2. 🏫 Didattica & Presenze", "3. ⚖️ Costi Reali & Presenze",
                "4. 💶 Contabilità & Acconti", "5. 📋 Prospetto Ufficiale AUO", "6. ⚙️ Parametri Regolamento & UCS"
            ])

            with sub_anagrafica:
                st.markdown("#### Modifica Dati Identificativi (CUP, Pratica, Titolo, Sede, Conto Corrente)")
                with st.form(f"form_anagrafica_{prog.codice_progetto}"):
                    c_an1, c_an2 = st.columns(2)
                    n_cup = c_an1.text_input("Codice CUP", value=prog.codice_cup).strip().upper()
                    n_prat = c_an2.text_input("Codice Pratica", value=prog.codice_pratica).strip().upper()
                    n_titolo = st.text_input("Titolo Profilo", value=prog.titolo_progetto).strip()
                    c_an3, c_an4 = st.columns(2)
                    n_sede = c_an3.text_input("Sede Operativa", value=prog.sede_operativa).strip()
                    n_cc = c_an4.text_input("Numero Conto Corrente / IBAN", value=getattr(prog, "conto_corrente", "") or "").strip()

                    n_cod_composto = f"{n_prat} ({n_cup})" if n_cup and n_prat else (n_prat or n_cup or prog.codice_progetto)
                    st.info(f"Identificativo risultante: `{n_cod_composto}`")

                    if st.form_submit_button("💾 Salva Dati Identificativi", type="primary"):
                        old_key = prog.codice_progetto
                        prog.codice_cup, prog.codice_pratica, prog.titolo_progetto, prog.sede_operativa = n_cup, n_prat, n_titolo, n_sede
                        prog.conto_corrente = n_cc
                        prog.codice_progetto = n_cod_composto
                        repo.salva(prog, vecchio_codice=old_key)
                        st.success("Dati aggiornati!")
                        st.rerun()

            with sub_didattica:
                st.markdown("#### Calendario e Tempistiche")
                c_d0, c_d1, c_d2 = st.columns(3)
                v_ini = to_date_obj(prog.data_inizio) or date(2024, 9, 1)
                v_fa = to_date_obj(prog.data_fine_aula) or date(2029, 6, 30)
                v_fauo = to_date_obj(prog.data_fine_auo) or date(2029, 10, 31)
                with c_d0:
                    n_ini = st.date_input("🚀 Data Avvio / Inizio Progetto *", value=v_ini, format="DD-MM-YYYY", key=f"ini_{prog.codice_progetto}")
                    prog.data_inizio = format_date_it(n_ini)
                with c_d1:
                    n_fa = st.date_input("📅 Fine Lezioni d'Aula", value=v_fa, format="DD-MM-YYYY", key=f"fa_{prog.codice_progetto}")
                    prog.data_fine_aula = format_date_it(n_fa)
                with c_d2:
                    n_fauo = st.date_input("🏁 Termine Ultimo AUO (Art. 14)", value=v_fauo, format="DD-MM-YYYY", key=f"fauo_{prog.codice_progetto}")
                    prog.data_fine_auo = format_date_it(n_fauo)

                st.markdown("---")
                c_al1, c_al2 = st.columns(2)
                prog.allievi_iscritti_effettivi = c_al1.number_input(
                    "Allievi Previsti",
                    min_value=1,
                    value=max(1, int(prog.allievi_iscritti_effettivi))
                )
                val_all_validi = max(0, min(int(prog.allievi_validi_sopra_soglia), int(prog.allievi_iscritti_effettivi)))
                prog.allievi_validi_sopra_soglia = c_al2.number_input(
                    "Allievi Validi (Freq. >= 50%)",
                    min_value=0,
                    max_value=int(prog.allievi_iscritti_effettivi),
                    value=val_all_validi
                )

                st.markdown("---")
                c_au1, c_au2 = st.columns(2)
                with c_au1:
                    st.markdown(f"##### 🏫 Aula ({format_num_eu(prog.regolamento.ucs_docenti_aula_ora)} €/h docenza)")
                    prog.ore_aula_svolte = st.number_input("Ore Aula Svolte", min_value=0.0, value=max(0.0, float(prog.ore_aula_svolte)), step=10.0)
                    max_p_aula = max(0.0, round(prog.ore_aula_svolte * prog.allievi_validi_sopra_soglia, 2))
                    raw_p_aula = max(0.0, float(prog.monte_ore_presenza_aula_allievi))
                    if raw_p_aula > max_p_aula:
                        st.warning(
                            f"⚠️ Presenze Aula salvate ({format_num_eu(raw_p_aula, 1)} h) superiori al massimo teorico "
                            f"({format_num_eu(max_p_aula, 0)} h = {format_num_eu(prog.ore_aula_svolte, 0)} h × {prog.allievi_validi_sopra_soglia} allievi): "
                            f"valore adeguato al tetto ammissibile."
                        )
                    val_p_aula = min(raw_p_aula, max_p_aula)
                    prog.monte_ore_presenza_aula_allievi = st.number_input(
                        f"Presenze Aula Allievi (Max {format_num_eu(max_p_aula, 0)} h)",
                        min_value=0.0,
                        value=val_p_aula,
                        max_value=max_p_aula,
                        step=50.0
                    )
                    prog.ore_orientamento_svolte = st.number_input("Ore Orientamento Erogate", min_value=0.0, value=max(0.0, float(prog.ore_orientamento_svolte)), step=5.0)
                with c_au2:
                    st.markdown(f"##### 🏭 Stage (Solo Quota Allievi {format_num_eu(prog.regolamento.ucs_allievi_ora)} €/h)")
                    prog.ore_stage_svolte = st.number_input("Ore Stage Erogate", min_value=0.0, value=max(0.0, float(prog.ore_stage_svolte)), step=10.0)
                    max_p_stage = max(0.0, round(prog.ore_stage_svolte * prog.allievi_validi_sopra_soglia, 2))
                    raw_p_stage = max(0.0, float(prog.monte_ore_presenza_stage_allievi))
                    if raw_p_stage > max_p_stage:
                        st.warning(
                            f"⚠️ Presenze Stage salvate ({format_num_eu(raw_p_stage, 1)} h) superiori al massimo teorico "
                            f"({format_num_eu(max_p_stage, 0)} h = {format_num_eu(prog.ore_stage_svolte, 0)} h × {prog.allievi_validi_sopra_soglia} allievi): "
                            f"valore adeguato al tetto ammissibile."
                        )
                    val_p_stage = min(raw_p_stage, max_p_stage)
                    prog.monte_ore_presenza_stage_allievi = st.number_input(
                        f"Presenze Stage Allievi (Max {format_num_eu(max_p_stage, 0)} h)",
                        min_value=0.0,
                        value=val_p_stage,
                        max_value=max_p_stage,
                        step=50.0
                    )

            with sub_costi_reali:
                if not prog.regolamento.costi_reali_previsti:
                    st.info("Costi reali non previsti dal regolamento.")
                else:
                    with st.expander("⚖️ 1. Sportelli Specialistici (50 €/h)", expanded=True):
                        c_sp1, c_sp2 = st.columns(2)
                        prog.costi_reali.ore_presenza_legalita = c_sp1.number_input("Ore presenza allievo (Legalità)", value=float(prog.costi_reali.ore_presenza_legalita), step=5.0)
                        prog.costi_reali.spesa_fatturata_legalita = c_sp1.number_input("Spesa Fatturata Legalità (€)", value=float(prog.costi_reali.spesa_fatturata_legalita), step=100.0)
                        prog.costi_reali.ore_presenza_psicologico = c_sp2.number_input("Ore presenza allievo (Psicologico)", value=float(prog.costi_reali.ore_presenza_psicologico), step=5.0)
                        prog.costi_reali.spesa_fatturata_psicologico = c_sp2.number_input("Spesa Fatturata Psicologico (€)", value=float(prog.costi_reali.spesa_fatturata_psicologico), step=100.0)

                    with st.expander("🔬 2. Laboratori Tematici & Altre Spese", expanded=True):
                        c_lb1, c_lb2 = st.columns(2)
                        prog.costi_reali.ore_presenza_laboratori = c_lb1.number_input("Ore presenza classe (Laboratori)", value=float(prog.costi_reali.ore_presenza_laboratori), step=5.0)
                        prog.costi_reali.spesa_fatturata_laboratori = c_lb1.number_input("Spesa Fatturata Laboratori (€)", value=float(prog.costi_reali.spesa_fatturata_laboratori), step=100.0)
                        prog.costi_reali.altre_spese_quietanzate = c_lb2.number_input("Altre Spese Reali Quietanzate (€)", value=float(prog.costi_reali.altre_spese_quietanzate), step=100.0)

                    with st.expander("🚌 3. Viaggi ed Eventi Culturali", expanded=True):
                        c_vi1, c_vi2 = st.columns(2)
                        prog.costi_reali.presenze_allievi_viaggi = c_vi1.number_input("Presenze Allievi ai Viaggi", value=int(prog.costi_reali.presenze_allievi_viaggi))
                        prog.costi_reali.spesa_fatturata_viaggi = c_vi1.number_input("Spesa Fatturata Viaggi (€)", value=float(prog.costi_reali.spesa_fatturata_viaggi), step=200.0)
                        prog.costi_reali.presenze_allievi_eventi = c_vi2.number_input("Presenze Allievi ad Eventi", value=int(prog.costi_reali.presenze_allievi_eventi))
                        prog.costi_reali.spesa_fatturata_eventi = c_vi2.number_input("Spesa Fatturata Eventi (€)", value=float(prog.costi_reali.spesa_fatturata_eventi), step=100.0)

            with sub_contabilita:
                st.markdown("##### 💶 Gestione Speso Effettivo ed Equilibrio Finanziario")
                prog.speso_totale = st.number_input("Speso Totale Complessivo di Commessa (€)", value=float(prog.speso_totale or 0.0), step=1000.0, help="Aggiornato anche dal consolidamento delle ore mensili del personale!")
                
                st.markdown("---")
                st.markdown("##### 📥 Tranche Acconti Ricevuti dalla Regione")
                st.caption("Aggiungi le singole tranche di acconto o saldo. Il totale verrà calcolato e mostrato nel cruscotto.")
                
                acconti_list = [{"Data": a.data_operazione, "Tipo": a.tipo, "Importo (€)": format_euro(a.importo), "Note": a.note} for a in prog.acconti]
                if not acconti_list:
                    acconti_list = [{"Data": dt.date.today().strftime("%d-%m-%Y"), "Tipo": "Acconto 1", "Importo (€)": format_euro(0.0), "Note": ""}]

                ed_acconti = st.data_editor(
                    pd.DataFrame(acconti_list), num_rows="dynamic", use_container_width=True, key=f"grid_acc_{prog.codice_progetto}",
                    column_config={"Importo (€)": st.column_config.TextColumn(help="Formato europeo: es. 48.742,65")}
                )

                tot_acconti = round(sum(max(0.0, parse_euro_eu(v)) for v in ed_acconti["Importo (€)"].tolist()), 2)
                st.info(f"Totale Incassato: **{format_euro(tot_acconti)}**")

                prog.acconti_incassati_manuale = float(tot_acconti)
                nuovi_acconti = []
                for _, row in ed_acconti.iterrows():
                    imp_val = max(0.0, parse_euro_eu(row.get("Importo (€)", 0.0)))
                    if imp_val > 0:
                        nuovi_acconti.append(AccontoModel(
                            data_operazione=clean_cell_str(row.get("Data", "")),
                            tipo=clean_cell_str(row.get("Tipo", "")) or "Acconto / Anticipazione",
                            importo=imp_val,
                            note=clean_cell_str(row.get("Note", ""))
                        ))
                prog.acconti = nuovi_acconti

                st.markdown("---")
                st.markdown("##### 💡 Impegni di Spesa Interni (Manuale)")
                st.caption("Inserisci manualmente gli importi totali previsti o impegnati per i docenti e per l'indennità degli allievi.")
                
                c_imp1, c_imp2, c_imp3 = st.columns(3)
                prog.impegno_docenti_manuale = c_imp1.number_input("Impegno Spesa Docenti (€)", value=float(prog.impegno_docenti_manuale or 0.0), step=500.0)
                prog.impegno_allievi_manuale = c_imp2.number_input("Impegno Indennità Allievi (€)", value=float(prog.impegno_allievi_manuale or 0.0), step=500.0)
                c_imp3.metric("Totale Impegni Inseriti", format_euro((prog.impegno_docenti_manuale or 0.0) + (prog.impegno_allievi_manuale or 0.0)))

            with sub_quadro_auo:
                df_voci = pd.DataFrame([
                    {"Voce": v.voce, "Regime": v.regime, "Budget AUO (€)": v.budget_massimo_auo, "Svolto/Presenze": v.parametro_svolto_presenza, "Riconosciuto (€)": v.importo_riconosciuto, "Decurtazione (€)": v.decurtazione_applicata, "Note": v.note_conformita}
                    for v in ris.voci_analitiche
                ])
                st.dataframe(
                    df_voci.style.format({
                        "Budget AUO (€)": format_euro,
                        "Riconosciuto (€)": format_euro,
                        "Decurtazione (€)": format_euro
                    }),
                    hide_index=True,
                    use_container_width=True
                )

            with sub_parametri:
                with st.form(f"form_param_{prog.codice_progetto}"):
                    st.markdown("##### Parametri Generali e Limiti AUO")
                    c_p1, c_p2, c_p3 = st.columns(3)
                    p_fin = c_p1.number_input("Finanziamento Max (€)", value=float(prog.regolamento.finanziamento_massimo_auo), step=1000.0)
                    p_ore_a_max = c_p2.number_input("Tetto Ore Aula AUO", value=float(prog.regolamento.ore_formazione_aula), step=10.0)
                    p_ore_s_max = c_p3.number_input("Tetto Ore Stage AUO", value=float(prog.regolamento.ore_stage_aziendale), step=10.0)
                    
                    c_p4, c_p5, c_p6 = st.columns(3)
                    p_doc = c_p4.number_input("UCS Docenti (€/h)", value=float(prog.regolamento.ucs_docenti_aula_ora), step=1.0)
                    p_all = c_p5.number_input("UCS Allievi (€/h)", value=float(prog.regolamento.ucs_allievi_ora), format="%.2f", step=0.05)
                    p_all_prev = c_p6.number_input("Allievi Previsti (Tetto)", value=int(prog.regolamento.allievi_previsti_auo), min_value=1)

                    if st.form_submit_button("Aggiorna Parametri"):
                        prog.regolamento.finanziamento_massimo_auo = p_fin
                        prog.regolamento.ore_formazione_aula = p_ore_a_max
                        prog.regolamento.ore_stage_aziendale = p_ore_s_max
                        prog.regolamento.ucs_docenti_aula_ora = p_doc
                        prog.regolamento.ucs_allievi_ora = p_all
                        prog.regolamento.allievi_previsti_auo = p_all_prev
                        repo.salva(prog)
                        st.rerun()

            # --- TASTI OPERATIVI SALVATAGGIO ED ELIMINAZIONE CORSO ---
            st.divider()
            b_col1, b_col2 = st.columns([3, 1])
            with b_col1:
                if st.button("💾 Salva Modifiche Corso & Avanzamento", type="primary", use_container_width=True):
                    repo.salva(prog)
                    st.toast("Dati salvati con successo!")
                    st.rerun()
            with b_col2:
                with st.expander("🗑️ Elimina Corso"):
                    conferma_del = st.checkbox("Confermo cancellazione definitiva", key=f"del_chk_{prog.codice_progetto}")
                    if st.button("Elimina Definitivamente", type="secondary", disabled=not conferma_del, use_container_width=True, key="btn_del_corso_auo"):
                        repo.elimina(prog.codice_progetto)
                        st.warning("Corso eliminato dal database.")
                        st.rerun()

    # ---------------------------------------------------------
    # TAB 4: ANAGRAFICA DIPENDENTI 
    # ---------------------------------------------------------
    with tab_dipendenti:
        with get_db_conn(repo.db_path) as conn:
            df_d_curr = pd.read_sql_query("SELECT * FROM dipendenti ORDER BY cognome COLLATE NOCASE ASC, nome COLLATE NOCASE ASC", conn)

        st.subheader("Anagrafica Collaboratori e Docenti")

        # --- TABELLA EDITABILE RAPIDA ---
        if not df_d_curr.empty:
            df_d_disp = df_d_curr.copy()
            df_d_disp["costo_orario"] = df_d_disp["costo_orario"].apply(format_euro)
            df_ed_dip = st.data_editor(
                df_d_disp, disabled=["id", "ruolo", "orario_settimanale_json"], use_container_width=True,
                key=f"grid_dip_{st.session_state['key_grid_dip']}",
                column_config={
                    "nome": st.column_config.TextColumn("Nome"),
                    "cognome": st.column_config.TextColumn("Cognome"),
                    "tipologia_contratto": st.column_config.SelectboxColumn("Contratto", options=["Assunto", "Co.co.co"]),
                    "livello": st.column_config.SelectboxColumn("Livello", options=LIVELLI_CCNL),
                    "costo_orario": st.column_config.TextColumn("Costo/h (€)", help="Formato europeo: es. 33,50"),
                    "ore_residue": st.column_config.NumberColumn("Ore Residue"),
                    "is_trasversale": st.column_config.CheckboxColumn("Trasversale"),
                    "sedi": st.column_config.TextColumn("Sedi Assegnate"),
                    "orario_settimanale_json": st.column_config.TextColumn("Orario Sett. (modifica sotto)")
                }
            )
            if not df_ed_dip.equals(df_d_disp):
                with get_db_conn(repo.db_path) as conn:
                    for _, r in df_ed_dip.iterrows():
                        conn.execute("UPDATE dipendenti SET nome=?, cognome=?, is_trasversale=?, sedi=?, costo_orario=?, ore_residue=?, tipologia_contratto=?, livello=? WHERE id=?",
                                     (r.get("nome", ""), r["cognome"], int(r["is_trasversale"]), r["sedi"], parse_euro_eu(r["costo_orario"]), float(r["ore_residue"]), r["tipologia_contratto"], r["livello"], r["id"]))
                    conn.commit()
                st.rerun()

        # --- AGGIUNGI DIPENDENTE ---
        st.divider()
        with st.form("form_add_dip", clear_on_submit=True):
            st.markdown("#### ➕ Aggiungi Dipendente")
            num_max = max([int(did.split("_")[1]) for did in df_d_curr["id"].tolist() if did.startswith("DIP_") and did.split("_")[1].isdigit()] or [0])
            id_sugg = f"DIP_{num_max + 1:02d}"

            c1, c2a, c2b, c3 = st.columns([1, 1, 1, 2])
            nid = c1.text_input("ID", value=id_sugg)
            nnome = c2a.text_input("Nome")
            ncognome = c2b.text_input("Cognome")
            nruoli = c3.multiselect("Mansioni / Ruoli", RUOLI_DISPONIBILI)

            c4, c5 = st.columns(2)
            ntrasv = c4.checkbox("Figura Trasversale (Opera su tutte le sedi)", value=False)
            s_sel = c5.multiselect("Sedi Assegnate (ignorato se Trasversale):", SEDI_DISPONIBILI, default=[SEDI_DISPONIBILI[0]], max_selections=2)

            c6, c7, c8, c9 = st.columns(4)
            ntipo = c6.selectbox("Contratto", ["Assunto", "Co.co.co"])
            nliv = c7.selectbox("Livello CCNL", LIVELLI_CCNL, index=5)
            ncosto = c8.number_input("Costo Orario Reale (€/h)", value=25.0, step=0.5)
            nore = c9.number_input("Ore Residue", value=800.0, step=10.0)

            st.caption("Orario contrattuale settimanale (ore/giorno):")
            n_or_cols = st.columns(7)
            n_orario_dict = {}
            for idx_g, g_key in enumerate(["Lun", "Mar", "Mer", "Gio", "Ven", "Sab", "Dom"]):
                n_orario_dict[g_key] = n_or_cols[idx_g].number_input(
                    g_key, min_value=0.0, max_value=12.0, value=float(DEFAULT_ORARIO_SETTIMANALE[g_key]), step=0.5, key=f"add_or_{g_key}"
                )

            if st.form_submit_button("➕ Salva Nuovo Dipendente", type="primary") and nid and ncognome:
                ids_esistenti = df_d_curr["id"].tolist() if not df_d_curr.empty else []
                if nid in ids_esistenti:
                    st.error("Errore: L'ID inserito esiste già.")
                else:
                    nsedi = "Tutte (Trasversale)" if ntrasv else ", ".join(s_sel)
                    with get_db_conn(repo.db_path) as conn:
                        conn.execute(
                            "INSERT INTO dipendenti (id, nome, cognome, ruolo, costo_orario, ore_residue, is_trasversale, sedi, tipologia_contratto, livello, orario_settimanale_json) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                            (nid, nnome.strip(), ncognome.strip(), ", ".join(nruoli), ncosto, nore, 1 if ntrasv else 0, nsedi, ntipo, nliv, json.dumps(n_orario_dict))
                        )
                        conn.commit()
                    st.session_state["key_grid_dip"] += 1
                    st.success("Dipendente registrato!")
                    st.rerun()

        # --- MODIFICA DIPENDENTE ESISTENTE ---
        st.divider()
        st.markdown("#### ✏️ Modifica Dipendente Esistente")
        if not df_d_curr.empty:
            edit_id = st.selectbox("Seleziona Dipendente da Modificare:", df_d_curr["id"].tolist(), format_func=lambda x: f"{df_d_curr.loc[df_d_curr['id'] == x, 'nome'].values[0]} {df_d_curr.loc[df_d_curr['id'] == x, 'cognome'].values[0]} ({x})", key="edit_dip_sel")
            row_edit = df_d_curr[df_d_curr["id"] == edit_id].iloc[0]
            orario_edit_curr = parse_orario_settimanale(row_edit.get("orario_settimanale_json", ""))

            with st.form(f"form_edit_dip_{edit_id}"):
                st.caption("Usa questo modulo per variare mansioni, sedi, dettagli anagrafici e orario settimanale contrattuale.")
                e_c1, e_c2a, e_c2b, e_c3 = st.columns([1, 1, 1, 2])
                e_id = e_c1.text_input("ID", value=row_edit["id"], disabled=True)
                e_nome = e_c2a.text_input("Nome", value=row_edit.get("nome", ""))
                e_cognome = e_c2b.text_input("Cognome", value=row_edit["cognome"])

                ruoli_attuali = [r.strip() for r in str(row_edit["ruolo"]).split(",") if r.strip() in RUOLI_DISPONIBILI]
                e_ruoli = e_c3.multiselect("Mansioni / Ruoli", RUOLI_DISPONIBILI, default=ruoli_attuali)

                e_c4, e_c5 = st.columns(2)
                e_trasv = e_c4.checkbox("Figura Trasversale (Opera su tutte le sedi)", value=bool(row_edit["is_trasversale"]))

                sedi_attuali = [s.strip() for s in str(row_edit["sedi"]).split(",") if s.strip() in SEDI_DISPONIBILI]
                e_sedi_sel = e_c5.multiselect("Sedi Assegnate (ignorato se Trasversale):", SEDI_DISPONIBILI, default=sedi_attuali, max_selections=2)

                e_c6, e_c7, e_c8, e_c9 = st.columns(4)
                tipo_idx = 0 if row_edit["tipologia_contratto"] == "Assunto" else 1
                e_tipo = e_c6.selectbox("Contratto", ["Assunto", "Co.co.co"], index=tipo_idx)

                liv_val = row_edit["livello"]
                liv_idx = LIVELLI_CCNL.index(liv_val) if liv_val in LIVELLI_CCNL else 5
                e_liv = e_c7.selectbox("Livello CCNL", LIVELLI_CCNL, index=liv_idx)

                e_costo = e_c8.number_input("Costo Orario Reale (€/h)", value=float(row_edit["costo_orario"]), step=0.5)
                e_ore = e_c9.number_input("Ore Residue", value=float(row_edit["ore_residue"]), step=10.0)

                st.caption("Orario contrattuale settimanale (ore/giorno):")
                e_or_cols = st.columns(7)
                e_orario_dict = {}
                for idx_g, g_key in enumerate(["Lun", "Mar", "Mer", "Gio", "Ven", "Sab", "Dom"]):
                    e_orario_dict[g_key] = e_or_cols[idx_g].number_input(
                        g_key, min_value=0.0, max_value=12.0, value=max(0.0, min(12.0, float(orario_edit_curr[g_key]))), step=0.5, key=f"edit_or_{edit_id}_{g_key}"
                    )

                if st.form_submit_button("💾 Salva Modifiche Dipendente", type="primary"):
                    e_sedi_str = "Tutte (Trasversale)" if e_trasv else ", ".join(e_sedi_sel)
                    with get_db_conn(repo.db_path) as conn:
                        conn.execute(
                            "UPDATE dipendenti SET nome=?, cognome=?, ruolo=?, costo_orario=?, ore_residue=?, is_trasversale=?, sedi=?, tipologia_contratto=?, livello=?, orario_settimanale_json=? WHERE id=?",
                            (e_nome.strip(), e_cognome.strip(), ", ".join(e_ruoli), e_costo, e_ore, 1 if e_trasv else 0, e_sedi_str, e_tipo, e_liv, json.dumps(e_orario_dict), edit_id)
                        )
                        conn.commit()
                    st.session_state["key_grid_dip"] += 1
                    st.success("Dipendente e orario settimanale aggiornati correttamente!")
                    st.rerun()

        # --- RIMUOVI DIPENDENTE ---
        st.divider()
        st.markdown("#### 🗑️ Rimuovi Dipendente")
        if not df_d_curr.empty:
            del_d1, del_d2 = st.columns([3, 1])
            id_del = del_d1.selectbox("Seleziona Dipendente da Rimuovere:", df_d_curr["id"].tolist(), format_func=lambda x: f"{df_d_curr.loc[df_d_curr['id'] == x, 'nome'].values[0]} {df_d_curr.loc[df_d_curr['id'] == x, 'cognome'].values[0]} ({x})", key="del_dip_sel")
            if del_d2.button("Elimina Definitivamente", use_container_width=True, key="btn_del_dipendente"):
                with get_db_conn(repo.db_path) as conn:
                    conn.execute("DELETE FROM dipendenti WHERE id = ?", (id_del,))
                    conn.commit()
                st.session_state["key_grid_dip"] += 1
                st.warning(f"Dipendente {id_del} eliminato.")
                st.rerun()

    # ---------------------------------------------------------
    # TAB 5: CALENDARIO & CHIUSURE ENTE
    # ---------------------------------------------------------
    with tab_festivita:
        st.header("🏛️ Calendario Festività Nazionali, Ponti e Chiusure Ente")

        anni_cal = [2026, 2027, 2028, 2029, 2030]
        c_yr1, c_yr2 = st.columns([1.2, 3])
        with c_yr1:
            anno_cal = st.selectbox(
                "Anno Calendario:",
                anni_cal,
                index=anni_cal.index(anno_simulazione) if anno_simulazione in anni_cal else 0,
                key=f"cal_anno_sel_{anno_simulazione}",
                help="Si sincronizza automaticamente con l'Esercizio Contabile selezionato nella barra laterale."
            )
        with c_yr2:
            st.caption(f"Festività nazionali (incluse Pasqua, Pasquetta e Festa Patronale del 09/08), rilevamento automatico dei ponti e chiusure registrate per l'anno **{anno_cal}**.")

        with get_db_conn(repo.db_path) as conn:
            df_chiusure = pd.read_sql("SELECT * FROM chiusure_ente ORDER BY start_date ASC", conn)

        def _data_coperta_da_chiusura(d_chk: dt.date, df_ch: pd.DataFrame) -> bool:
            if df_ch.empty:
                return False
            for _, r_ch in df_ch.iterrows():
                try:
                    if dt.date.fromisoformat(str(r_ch["start_date"])) <= d_chk <= dt.date.fromisoformat(str(r_ch["end_date"])):
                        return True
                except Exception:
                    continue
            return False

        # --- SEZIONE 1: RILEVAMENTO AUTOMATICO PONTI ---
        feste_anno_map = get_festivita_anno(anno_cal)
        ponti_anno = trova_ponti_anno(anno_cal)

        st.subheader(f"🌉 Eventuali Ponti nell'Anno {anno_cal}")
        if not ponti_anno:
            st.info(f"Nessun ponte da singolo giorno lavorativo rilevato nel calendario nazionale del **{anno_cal}**.")
        else:
            righe_ponti = []
            ponti_non_registrati = []
            for pt in ponti_anno:
                gia_reg = _data_coperta_da_chiusura(pt["data"], df_chiusure)
                righe_ponti.append({
                    "Data Ponte": pt["data"].strftime("%d-%m-%Y"),
                    "Giorno": pt["giorno_sett"],
                    "Festività Collegata": pt["festivita_collegata"],
                    "Riposo Continuo": pt["riposo_continuo"],
                    "Stato Chiusure": "✅ Già registrato" if gia_reg else "🟡 Non registrato",
                })
                if not gia_reg:
                    ponti_non_registrati.append(pt)

            st.dataframe(pd.DataFrame(righe_ponti), hide_index=True, use_container_width=True)

            if ponti_non_registrati:
                c_p1, c_p2, c_p3 = st.columns([2, 1.5, 1.5])
                with c_p1:
                    opz_ponti = {
                        pt["data"].isoformat(): f"{pt['data'].strftime('%d-%m-%Y')} ({pt['giorno_sett']}) — {pt['descrizione_suggerita']}"
                        for pt in ponti_non_registrati
                    }
                    ponte_sel_iso = st.selectbox(
                        "Seleziona un ponte da aggiungere alle chiusure:",
                        options=list(opz_ponti.keys()),
                        format_func=lambda k: opz_ponti[k],
                        key=f"sel_ponte_{anno_cal}"
                    )
                with c_p2:
                    tipo_ponte_add = st.selectbox(
                        "Causale chiusura ponte:",
                        ["Ferie Collettive Ente", "Chiusura Ente / Straordinaria"],
                        key=f"tipo_ponte_{anno_cal}"
                    )
                with c_p3:
                    st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                    if st.button("➕ Registra Ponte Selezionato", use_container_width=True, key=f"btn_add_ponte_{anno_cal}"):
                        pt_obj = next(pt for pt in ponti_non_registrati if pt["data"].isoformat() == ponte_sel_iso)
                        with get_db_conn(repo.db_path) as conn:
                            conn.execute(
                                "INSERT INTO chiusure_ente (start_date, end_date, descrizione, tipo) VALUES (?, ?, ?, ?)",
                                (pt_obj["data"].isoformat(), pt_obj["data"].isoformat(), pt_obj["descrizione_suggerita"], tipo_ponte_add)
                            )
                            conn.commit()
                        st.success(f"Ponte del {pt_obj['data'].strftime('%d-%m-%Y')} registrato nelle chiusure ente!")
                        st.rerun()
            else:
                st.success(f"Tutti i ponti individuati nel {anno_cal} risultano già coperti nelle chiusure ente.")

        # --- SEZIONE 2: CALENDARIO FESTIVITÀ NAZIONALI ---
        with st.expander(f"📅 Calendario Festività & Patrono {anno_cal} ({len(feste_anno_map)} ricorrenze)", expanded=False):
            ponti_dates_set = {pt["data"] for pt in ponti_anno}
            righe_feste = []
            for f_dt, f_nome in feste_anno_map.items():
                g_sett = DAYS_NAME_IT[f_dt.weekday()]
                if f_dt.weekday() >= 5:
                    esito_ponte = "Weekend"
                elif (f_dt - dt.timedelta(days=1)) in ponti_dates_set:
                    esito_ponte = f"🌉 Ponte {(f_dt - dt.timedelta(days=1)).strftime('%d-%m-%Y')}"
                elif (f_dt + dt.timedelta(days=1)) in ponti_dates_set:
                    esito_ponte = f"🌉 Ponte {(f_dt + dt.timedelta(days=1)).strftime('%d-%m-%Y')}"
                else:
                    esito_ponte = "Feriale (nessun ponte)"
                righe_feste.append({
                    "Data": f_dt.strftime("%d-%m-%Y"),
                    "Giorno": g_sett,
                    "Festività": f_nome,
                    "Note Ponte": esito_ponte,
                })
            st.dataframe(pd.DataFrame(righe_feste), hide_index=True, use_container_width=True)

        st.divider()

        # --- SEZIONE 3: INSERIMENTO MANUALE E PERIODI REGISTRATI ---
        c_add, c_view = st.columns([1, 1.5])

        with c_add:
            st.subheader("➕ Inserisci Chiusura / Ferie Ente")
            default_ch_dt = dt.date.today() if dt.date.today().year == anno_cal else dt.date(anno_cal, 1, 2)
            with st.form("form_chiusura"):
                start_d = st.date_input("Dal giorno", value=default_ch_dt, format="DD-MM-YYYY")
                end_d = st.date_input("Al giorno", value=default_ch_dt, format="DD-MM-YYYY")
                tipo_c = st.selectbox("Tipologia Evento", ["Ferie Collettive Ente", "Chiusura Ente / Straordinaria"])
                desc_c = st.text_input("Descrizione / Causa", value="Chiusura Estiva")

                if st.form_submit_button("💾 Salva Periodo"):
                    if end_d < start_d:
                        st.error("La data di fine periodo non può precedere la data di inizio.")
                    else:
                        with get_db_conn(repo.db_path) as conn:
                            conn.execute("INSERT INTO chiusure_ente (start_date, end_date, descrizione, tipo) VALUES (?, ?, ?, ?)",
                                         (start_d.isoformat(), end_d.isoformat(), desc_c, tipo_c))
                            conn.commit()
                        st.success("Periodo registrato con successo nel database!")
                        st.rerun()

        with c_view:
            st.subheader(f"📋 Periodi Registrati (Anno {anno_cal} / Tutti)")
            mostra_tutti_ch = st.checkbox("Mostra chiusure di tutti gli anni", value=True, key="chk_all_chiusure")
            df_ch_view = df_chiusure.copy()
            if not mostra_tutti_ch and not df_ch_view.empty:
                df_ch_view = df_ch_view[
                    df_ch_view["start_date"].astype(str).str.startswith(str(anno_cal))
                    | df_ch_view["end_date"].astype(str).str.startswith(str(anno_cal))
                ]

            if not df_ch_view.empty:
                st.dataframe(df_ch_view, hide_index=True, use_container_width=True)

                del_id = st.selectbox("Seleziona ID Chiusura da eliminare", df_ch_view['id'].tolist())
                if st.button("🗑️ Elimina Periodo Selezionato"):
                    with get_db_conn(repo.db_path) as conn:
                        conn.execute("DELETE FROM chiusure_ente WHERE id = ?", (del_id,))
                        conn.commit()
                    st.rerun()
            else:
                st.info("Nessuna chiusura aziendale registrata per il filtro selezionato.")

    # ---------------------------------------------------------
    # TAB 6: CARTELLINO PRESENZE
    # ---------------------------------------------------------
    with tab_cartellino:
        st.header("📅 Cartellino Presenze Mensile")

        with get_db_conn(repo.db_path) as conn:
            dip_df = pd.read_sql("SELECT id, nome, cognome, ruolo, costo_orario, livello, tipologia_contratto, orario_settimanale_json FROM dipendenti ORDER BY cognome COLLATE NOCASE ASC, nome COLLATE NOCASE ASC", conn)
            
        if dip_df.empty:
            st.warning("Archivio vuoto. Vai in 'Anagrafica Dipendenti' (Tab 4) per aggiungere il personale.")
        else:
            ctrl1, ctrl2, ctrl3 = st.columns(3)
            dip_map = {row['id']: f"{row['cognome']} {row['nome']} ({row['tipologia_contratto']})".strip() for _, row in dip_df.iterrows()}
            
            sel_id = ctrl1.selectbox("Seleziona Dipendente / Collaboratore", options=list(dip_map.keys()), format_func=lambda x: dip_map[x])
            sel_year_init = max(2024, min(2030, int(st.session_state.get("a_sel_box", dt.date.today().year))))
            sel_year = ctrl2.number_input("Anno", min_value=2024, max_value=2030, value=sel_year_init)
            sel_month_init = MESI_ANNO.index(st.session_state["m_sel_box"]) + 1 if "m_sel_box" in st.session_state else dt.date.today().month
            sel_month = ctrl3.selectbox("Mese", options=list(range(1, 13)), index=max(0, min(11, sel_month_init - 1)), format_func=lambda m: f"{m:02d} - {MESI_ANNO[m-1]}")

            # Dashboard riepilogo stato presenze del mese selezionato (Assunti vs Co.co.co)
            with get_db_conn(repo.db_path) as conn:
                salvati_check_df = pd.read_sql("SELECT DISTINCT dipendente_id FROM presenze_giornaliere WHERE anno=? AND mese=?", conn, params=(sel_year, sel_month))
                salvati_cococo_check_df = pd.read_sql("SELECT DISTINCT dipendente_id FROM presenze_riepilogo_cococo WHERE anno=? AND mese=?", conn, params=(sel_year, sel_month))
                
            assunti_ids = set(dip_df[dip_df['tipologia_contratto'] == 'Assunto']['id'])
            cococo_ids = set(dip_df[dip_df['tipologia_contratto'] == 'Co.co.co']['id'])
            num_assunti_salvati = len(set(salvati_check_df['dipendente_id']).intersection(assunti_ids))
            num_cococo_salvati = len(set(salvati_cococo_check_df['dipendente_id']).intersection(cococo_ids))
            tot_assunti = len(assunti_ids)
            tot_cococo = len(cococo_ids)
            nome_mese_sel = MESI_ANNO[sel_month - 1] if 1 <= sel_month <= 12 else str(sel_month)
            
            c_dash1, c_dash2 = st.columns(2)
            with c_dash1:
                if tot_assunti > 0:
                    if num_assunti_salvati == tot_assunti:
                        st.success(f"🟢 **Assunti ({num_assunti_salvati}/{tot_assunti})**: tutti i cartellini giornalieri salvati per {nome_mese_sel} {sel_year}.")
                    elif num_assunti_salvati > 0:
                        st.warning(f"🟡 **Assunti ({num_assunti_salvati}/{tot_assunti})**: {tot_assunti - num_assunti_salvati} cartellini da compilare/salvare.")
                    else:
                        st.info(f"ℹ️ **Assunti (0/{tot_assunti})**: nessun cartellino giornaliero registrato per {nome_mese_sel} {sel_year}.")
            with c_dash2:
                if tot_cococo > 0:
                    if num_cococo_salvati == tot_cococo:
                        st.success(f"🟢 **Co.co.co ({num_cococo_salvati}/{tot_cococo})**: tutti i riepiloghi mensili registrati per {nome_mese_sel} {sel_year}.")
                    elif num_cococo_salvati > 0:
                        st.warning(f"🟡 **Co.co.co ({num_cococo_salvati}/{tot_cococo})**: {tot_cococo - num_cococo_salvati} riepiloghi da compilare/salvare.")
                    else:
                        st.info(f"ℹ️ **Co.co.co (0/{tot_cococo})**: nessun riepilogo mensile registrato per {nome_mese_sel} {sel_year}.")

            row_sel_dip = dip_df[dip_df['id'] == sel_id].iloc[0]
            is_cococo = (row_sel_dip['tipologia_contratto'] == "Co.co.co")

            if is_cococo:
                st.markdown(f"#### 📋 Riepilogo Mensile Collaboratore: **{row_sel_dip['cognome']} {row_sel_dip['nome']}**")
                st.info("ℹ️ **Collaboratore a Progetto (Co.co.co)**: per i contratti di collaborazione coordinata e continuativa non si compila il cartellino orario giornaliero con causali di presenza/assenza, ma si registra esclusivamente il **riepilogo mensile del monte ore e delle attività svolte**.")
                
                with get_db_conn(repo.db_path) as conn:
                    rec_co = pd.read_sql("SELECT * FROM presenze_riepilogo_cococo WHERE dipendente_id=? AND anno=? AND mese=?", conn, params=(sel_id, sel_year, sel_month))
                
                ore_co_val = float(rec_co['ore_lavorate'].values[0]) if not rec_co.empty else 0.0
                note_co_val = str(rec_co['note'].values[0]) if not rec_co.empty and pd.notna(rec_co['note'].values[0]) else ""
                costo_h = float(row_sel_dip['costo_orario'])
                
                c_co1, c_co2 = st.columns([1.5, 3])
                with c_co1:
                    ore_mese_co = st.number_input(
                        "Ore Lavorate nel Mese:",
                        min_value=0.0, max_value=350.0, value=max(0.0, min(350.0, float(ore_co_val))), step=0.5,
                        key=f"ore_co_{sel_id}_{sel_year}_{sel_month}"
                    )
                    tot_comp = ore_mese_co * costo_h
                    st.metric(
                        "Compenso Lordo Maturato",
                        format_euro(tot_comp),
                        help=f"Tariffa oraria contrattuale: {format_euro(costo_h)}/h (Livello CCNL: {row_sel_dip.get('livello', 'VI')})"
                    )
                with c_co2:
                    note_co = st.text_area(
                        "Attività Svolte / Descrizione Prestazioni:",
                        value=note_co_val,
                        height=120,
                        placeholder="Es: Docenza modulo X, tutoraggio allievi, coordinamento didattico...",
                        key=f"note_co_{sel_id}_{sel_year}_{sel_month}"
                    )
                
                if st.button("💾 Salva Riepilogo Mensile Co.co.co", type="primary", key=f"btn_save_co_{sel_id}"):
                    with get_db_conn(repo.db_path) as conn:
                        conn.execute("""
                            INSERT OR REPLACE INTO presenze_riepilogo_cococo 
                            (dipendente_id, anno, mese, ore_lavorate, note) 
                            VALUES (?, ?, ?, ?, ?)
                        """, (sel_id, sel_year, sel_month, float(ore_mese_co), note_co.strip()))
                        # Elimina eventuali presenze giornaliere registrate per questo Co.co.co
                        conn.execute("DELETE FROM presenze_giornaliere WHERE dipendente_id=? AND anno=? AND mese=?", (sel_id, sel_year, sel_month))
                        conn.commit()
                        
                    for k in list(st.session_state.keys()):
                        if k.startswith(f"excel_matrice_{sel_year}_{sel_month}") or k.startswith(f"excel_bpe_{sel_year}_{sel_month}") or k == "df_presenze_mese":
                            st.session_state.pop(k, None)
                    st.success(f"Riepilogo mensile di {row_sel_dip['cognome']} {row_sel_dip['nome']} ({format_num_eu(ore_mese_co, 1)}h — {format_euro(tot_comp)}) salvato correttamente!")
                    st.rerun()

            else:
                # Estrai orario contrattuale dal DB per dipendenti Assunti
                orario_str = row_sel_dip['orario_settimanale_json']
                try:
                    orario = json.loads(orario_str) if orario_str else {}
                except:
                    orario = {}
                default_h = [orario.get("Lun", 8.0), orario.get("Mar", 8.0), orario.get("Mer", 8.0), 
                             orario.get("Gio", 6.0), orario.get("Ven", 6.0), orario.get("Sab", 0.0), orario.get("Dom", 0.0)]
                
                # Carica dati salvati e chiusure ente
                with get_db_conn(repo.db_path) as conn:
                    salvati_df = pd.read_sql("SELECT * FROM presenze_giornaliere WHERE dipendente_id=? AND anno=? AND mese=?", conn, params=(sel_id, sel_year, sel_month))
                    chiusure_df = pd.read_sql("SELECT * FROM chiusure_ente", conn)

                num_days = calendar.monthrange(sel_year, sel_month)[1]
                rows = []
                
                for day in range(1, num_days + 1):
                    d_date = dt.date(sel_year, sel_month, day)
                    day_idx = d_date.weekday()
                    day_name = DAYS_NAME_IT[day_idx]
                    is_weekend = day_idx >= 5
                    contract_h = float(default_h[day_idx])
                    
                    # Calcola festività (incluse Pasqua/Pasquetta) e chiusure ente
                    is_nat_hol, nat_desc = is_festivita_nazionale(d_date)
                    is_comp_hol, comp_type, comp_desc = False, "", ""

                    for _, ch in chiusure_df.iterrows():
                        if dt.date.fromisoformat(ch['start_date']) <= d_date <= dt.date.fromisoformat(ch['end_date']):
                            is_comp_hol, comp_type, comp_desc = True, str(ch['tipo']), str(ch['descrizione'])
                            break

                    # Mappa sicura delle causali chiusura ente verso LISTA_CAUSALI_LEGGE
                    comp_causale_legge = "Ferie" if "ferie" in comp_type.lower() else "Chiusura Aziendale"

                    # Determina stato di default logico
                    if is_weekend: def_st, def_hr, def_nt = "Riposo (Weekend)", 0.0, ""
                    elif is_nat_hol: def_st, def_hr, def_nt = "Festività", 0.0, nat_desc
                    elif is_comp_hol: def_st, def_hr, def_nt = comp_causale_legge, 0.0, comp_desc
                    elif contract_h > 0: def_st, def_hr, def_nt = "Lavorato Ordinario", contract_h, ""
                    else: def_st, def_hr, def_nt = "Riposo (Weekend)", 0.0, ""

                    # Sovrascrivi se l'utente aveva già salvato qualcosa nel DB per quel giorno
                    day_saved = salvati_df[salvati_df['giorno'] == day]
                    if not day_saved.empty:
                        causale_db = day_saved['causale'].values[0]
                        def_st = causale_db if causale_db in LISTA_CAUSALI_LEGGE else "Lavorato Ordinario"
                        def_hr = float(day_saved['ore_lavorate'].values[0])
                        def_nt = day_saved['note'].values[0]

                    rows.append({"Giorno": day, "Giorno Sett.": day_name, "Ore Contratto": contract_h, "Causale": def_st, "Ore Lavorate": def_hr, "Note": def_nt})

                # Genera Editor Visivo integrando la nuova lista
                ed_cartellino = st.data_editor(
                    pd.DataFrame(rows), hide_index=True, use_container_width=True,
                    disabled=["Giorno", "Giorno Sett.", "Ore Contratto"],
                    column_config={
                        "Causale": st.column_config.SelectboxColumn(options=LISTA_CAUSALI_LEGGE, required=True),
                        "Ore Lavorate": st.column_config.NumberColumn(min_value=0.0, max_value=24.0, step=0.5),
                        "Note": st.column_config.TextColumn()
                    },
                    key=f"grid_presenze_{sel_id}_{sel_year}_{sel_month}"
                )

                # Salvataggio su database con AUTO-CORREZIONE
                if st.button("💾 Salva Cartellino Mensile", type="primary"):
                    causali_zero_ore = [
                        "Ferie", "Malattia", "Infortunio sul Lavoro", "Malattia Professionale", 
                        "Maternità / Paternità (Obbligatorio)", "Congedo Parentale (Facoltativo)", 
                        "Congedo Matrimoniale", "Aspettativa Non Retribuita", "Assenza Ingiustificata"
                    ]
                    
                    with get_db_conn(repo.db_path) as conn:
                        for _, r in ed_cartellino.iterrows():
                            causale_scelta = r['Causale']
                            ore_effettive = float(r['Ore Lavorate'])
                            if causale_scelta in causali_zero_ore:
                                ore_effettive = 0.0
                                
                            conn.execute("""
                                INSERT OR REPLACE INTO presenze_giornaliere 
                                (dipendente_id, anno, mese, giorno, causale, ore_lavorate, note) 
                                VALUES (?, ?, ?, ?, ?, ?, ?)
                            """, (sel_id, sel_year, sel_month, int(r['Giorno']), causale_scelta, ore_effettive, str(r['Note']) if pd.notna(r['Note']) else ""))
                        conn.commit()
                    for k in list(st.session_state.keys()):
                        if k.startswith(f"excel_matrice_{sel_year}_{sel_month}") or k.startswith(f"excel_bpe_{sel_year}_{sel_month}") or k == "df_presenze_mese":
                            st.session_state.pop(k, None)
                    st.success(f"Cartellino di {dip_map[sel_id]} salvato correttamente nel database!")
                    st.rerun()

            # =========================================================================
            # SEZIONE ESPORTAZIONI: MATRICE PRESENZE E TRACCIATO BUONI PASTO (BPE)
            # =========================================================================
            st.markdown("---")
            st.subheader("📤 Esportazioni Mensili")
            st.caption(f"Genera la matrice presenze e il file per la ricarica dei Buoni Pasto Elettronici in tabelle Excel professionali con bordi completi per il mese di **{MESI_ANNO[sel_month-1]} {sel_year}**.")

            col_cfg1, col_cfg2, col_cfg3 = st.columns([1.2, 1.2, 1.2])
            with col_cfg1:
                soglia_bp = st.number_input(
                    "Soglia minima ore presenza per Buono Pasto:",
                    min_value=1.0, max_value=12.0, value=DEFAULT_SOGLIA_BUONO_PASTO, step=0.5,
                    key="soglia_bp_globale",
                    help="Assegna 1 buono pasto esclusivamente nei giorni in cui le ore effettivamente lavorate raggiungono o superano questa soglia (default: 8.0h)."
                )
            with col_cfg2:
                solo_salvati = st.checkbox(
                    "Esporta solo dipendenti con cartellino salvato", 
                    value=False, 
                    help="Se selezionato, esclude i dipendenti per cui non è ancora stato compilato/salvato il cartellino nel mese."
                )
            with col_cfg3:
                mese_in_uso_bpe = st.selectbox(
                    "Mese nella colonna BPE (Mese in uso):",
                    options=list(range(1, 13)),
                    index=dt.date.today().month - 1,
                    format_func=lambda m: f"{m:02d} ({MESI_ANNO[m-1]})",
                    help="Il mese che compare nella colonna 'Mese Ricarica' del file Excel BPE (di default il mese corrente in uso)."
                )

            col_exp1, col_exp2 = st.columns(2)
            with col_exp1:
                btn_prepara_matrice = st.button("📊 Prepara Matrice Presenze (Excel)", type="secondary", use_container_width=True)
            with col_exp2:
                btn_prepara_bpe = st.button("🍱 Prepara Tracciato Buoni Pasto (BPE)", type="secondary", use_container_width=True)

            k_mat = f"excel_matrice_{sel_year}_{sel_month}_{soglia_bp}_{solo_salvati}"
            k_bpe = f"excel_bpe_{sel_year}_{sel_month}_{soglia_bp}_{solo_salvati}_{mese_in_uso_bpe}"

            if btn_prepara_matrice:
                with st.spinner("Generazione Matrice Presenze Excel in corso..."):
                    bytes_matrice = genera_matrice_presenze_excel(repo.db_path, sel_year, sel_month, soglia_buono_pasto=soglia_bp, solo_salvati=solo_salvati)
                    st.session_state[k_mat] = bytes_matrice
                st.success("Matrice Presenze generata correttamente con bordi completi e codici chiari!")

            if btn_prepara_bpe:
                with st.spinner("Generazione Tracciato Buoni Pasto BPE in corso..."):
                    bytes_bpe = genera_tracciato_bpe_excel(
                        repo.db_path, sel_year, sel_month, 
                        soglia_buono_pasto=soglia_bp, 
                        solo_salvati=solo_salvati,
                        mese_in_uso=mese_in_uso_bpe,
                        anno_in_uso=sel_year
                    )
                    st.session_state[k_bpe] = bytes_bpe
                st.success(f"Tracciato Buoni Pasto generato correttamente con bordi completi (Colonna Mese: {mese_in_uso_bpe:02d} - {MESI_ANNO[mese_in_uso_bpe-1]})!")

            # Pulsanti di download
            c_dl1, c_dl2 = st.columns(2)
            with c_dl1:
                if k_mat in st.session_state:
                    st.download_button(
                        label=f"📊 SCARICA MATRICE PRESENZE EXCEL ({sel_month:02d}/{sel_year})",
                        data=st.session_state[k_mat],
                        file_name=f"Matrice_Presenze_{sel_year}_{sel_month:02d}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )

            with c_dl2:
                if k_bpe in st.session_state:
                    st.download_button(
                        label=f"🍱 SCARICA TRACCIATO BUONI PASTO BPE ({sel_month:02d}/{sel_year})",
                        data=st.session_state[k_bpe],
                        file_name=f"Tracciato_Buoni_Pasto_{sel_year}_{sel_month:02d}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )          

    # ---------------------------------------------------------
    # TAB 7: ALLOCAZIONE MENSILE E TIMESHEET
    # ---------------------------------------------------------
    with tab_mensile:
        st.subheader("Pianificazione & Consolidamento Mensile Risorse")

        with get_db_conn(repo.db_path) as conn:
            df_d_all = pd.read_sql_query("SELECT * FROM dipendenti ORDER BY cognome COLLATE NOCASE ASC, nome COLLATE NOCASE ASC", conn)

        progetti = repo.carica_tutti()

        if df_d_all.empty or not progetti:
            st.info("⚠️ Inserisci almeno un Progetto e un Dipendente per poter compilare il Timesheet e l'Allocazione Mensile.")
        else:
            c_m1, c_m2, _ = st.columns([1.5, 1.5, 3])
            mese_scelto = c_m1.selectbox("Mese Riferimento:", MESI_ANNO, index=max(0, datetime.now().month - 1), key="m_sel_box")
            anno_scelto = c_m2.selectbox("Anno Riferimento:", [2024, 2025, 2026, 2027, 2028, 2029], index=2, key="a_sel_box")
            chiave_mese = f"{mese_scelto}_{anno_scelto}"

            mese_num = MESI_ANNO.index(mese_scelto) + 1
            data_inizio_mese = dt.date(anno_scelto, mese_num, 1)
            if mese_num == 12: data_fine_mese = date(anno_scelto, 12, 31)
            else: data_fine_mese = dt.date(anno_scelto, mese_num + 1, 1) - pd.Timedelta(days=1)
            
            prj_attivi_mese = []
            prj_non_avviati = []
            for p in progetti:
                d_ini = to_date_obj(p.data_inizio) or dt.date(2024, 9, 1)
                scad = to_date_obj(p.data_fine_auo) or dt.date(2029, 10, 31)
                
                # Se il progetto non è partito ufficialmente entro il mese selezionato, non può essere allocato
                if d_ini > data_fine_mese:
                    prj_non_avviati.append((p.codice_progetto, p.titolo_progetto, d_ini))
                    continue
                
                # Se il progetto è già scaduto prima dell'inizio del mese corrente, è concluso
                if scad < data_inizio_mese:
                    continue

                # Saldo spendibile = max rendicontabile - speso effettivo (da MotoreRendicontazioneAUO)
                ris_auo = MotoreRendicontazioneAUO.elabora(p)
                res_b = max(0.0, ris_auo.saldo_vs_speso)
                # Mesi mancanti alla chiusura compreso il mese corrente selezionato
                mesi_mancanti = (scad.year - anno_scelto) * 12 + (scad.month - mese_num) + 1
                if mesi_mancanti <= 0:
                    mesi_mancanti = 1
                quota_mensile = res_b / mesi_mancanti if mesi_mancanti > 0 else res_b
                
                prj_attivi_mese.append({
                    "id": p.codice_progetto, "nome": p.titolo_progetto, "sede": p.sede_operativa, 
                    "conto_corrente": getattr(p, "conto_corrente", "") or "",
                    "data_inizio": d_ini,
                    "scadenza_dt": scad,
                    "data_fine_auo": scad, "data_fine_aula": to_date_obj(p.data_fine_aula),
                    "budget_totale": res_b,
                    "mesi_mancanti": mesi_mancanti,
                    "quota_mensile": quota_mensile
                })
            df_prj_mese_sorted = pd.DataFrame(prj_attivi_mese)
            if not df_prj_mese_sorted.empty: df_prj_mese_sorted = df_prj_mese_sorted.sort_values(by="scadenza_dt").reset_index(drop=True)

            if prj_non_avviati:
                with st.expander(f"ℹ️ {len(prj_non_avviati)} commesse non ancora avviate nel mese di {mese_scelto} {anno_scelto} (Escluse dall'allocazione)"):
                    for cod_na, tit_na, d_na in prj_non_avviati:
                        st.write(f"• **{cod_na}** — {tit_na} *(Data Avvio Ufficiale: {d_na.strftime('%d/%m/%Y')})*")

            # 1. Griglia presenze con importazione Excel e sincronizzazione automatica con Cartellino
            st.markdown("##### 1. Presenze Effettive del Mese")
            if "df_presenze_mese" not in st.session_state or st.session_state.get("presenze_chiave") != chiave_mese:
                input_presenze_data = []
                # Carica ore effettive salvate nei cartellini mensili per il mese/anno selezionato
                with get_db_conn(repo.db_path) as conn:
                    salvati_ore_df = pd.read_sql(
                        "SELECT dipendente_id, SUM(ore_lavorate) as tot_ore FROM presenze_giornaliere WHERE anno=? AND mese=? GROUP BY dipendente_id",
                        conn,
                        params=(anno_scelto, mese_num)
                    )
                    salvati_cococo_df = pd.read_sql(
                        "SELECT dipendente_id, ore_lavorate as tot_ore FROM presenze_riepilogo_cococo WHERE anno=? AND mese=?",
                        conn,
                        params=(anno_scelto, mese_num)
                    )
                    ore_salvate_map = {}
                    if not salvati_ore_df.empty:
                        ore_salvate_map.update(dict(zip(salvati_ore_df['dipendente_id'], salvati_ore_df['tot_ore'])))
                    if not salvati_cococo_df.empty:
                        ore_salvate_map.update(dict(zip(salvati_cococo_df['dipendente_id'], salvati_cococo_df['tot_ore'])))

                for _, d in df_d_all.iterrows():
                    is_co = (d.get("tipologia_contratto") == "Co.co.co")
                    default_h_val = 0.0 if is_co else 140.0
                    ore_eff = float(ore_salvate_map.get(d["id"], default_h_val))
                    costo_h = float(d["costo_orario"])
                    input_presenze_data.append({
                        "id": d["id"], "Nome": d.get("nome", ""), "Cognome": d["cognome"], "Tipologia": d.get("tipologia_contratto", "Assunto"),
                        "Livello": d.get("livello", "VI"), "Ruoli": d["ruolo"], "Ore Lavorate nel Mese": ore_eff,
                        "Costo Orario Mese (€/h)": costo_h, "Totale Mese (€)": ore_eff * costo_h
                    })
                if not input_presenze_data:
                    st.session_state["df_presenze_mese"] = pd.DataFrame(columns=["id", "Nome", "Cognome", "Tipologia", "Livello", "Ruoli", "Ore Lavorate nel Mese", "Costo Orario Mese (€/h)", "Totale Mese (€)"])
                else:
                    st.session_state["df_presenze_mese"] = pd.DataFrame(input_presenze_data)
                st.session_state["presenze_chiave"] = chiave_mese

            with st.expander("📥 Importa Presenze da File Excel (XLS / XLSX / XLSM)"):
                f_pres = st.file_uploader("Trascina file presenze", type=["xls", "xlsx", "xlsm"], key="upl_pres")
                if f_pres and st.button("🔄 Elabora Presenze da File"):
                    try:
                        df_r = pd.read_excel(f_pres, header=None)
                        c_n, c_o, h_idx = None, None, None
                        for idx, r in df_r.head(30).iterrows():
                            r_strs = [str(x).strip().lower() for x in r.values]
                            for i, val in enumerate(r_strs):
                                if any(k in val for k in ['cognom', 'dipendent', 'nominativ', 'nome']) and c_n is None: c_n = i
                                if any(k in val for k in ['ore', 'presenz', 'o.l']) and c_o is None: c_o = i
                            if c_n is not None and c_o is not None:
                                h_idx = idx; break
                        if h_idx is not None:
                            df_m = st.session_state["df_presenze_mese"]
                            for _, rx in df_r.iloc[h_idx+1:].iterrows():
                                nm = str(rx.iloc[c_n]).strip().lower()
                                oh = parse_ore_importate(rx.iloc[c_o])
                                if oh is None:
                                    continue
                                for i_m, r_m in df_m.iterrows():
                                    n_db = str(r_m.get("Nome", "")).strip().lower()
                                    c_db = str(r_m.get("Cognome", "")).strip().lower()
                                    if c_db in nm or nm in f"{n_db} {c_db}" or nm in f"{c_db} {n_db}":
                                        df_m.at[i_m, "Ore Lavorate nel Mese"] = oh
                                        df_m.at[i_m, "Totale Mese (€)"] = oh * r_m["Costo Orario Mese (€/h)"]
                                        break
                            st.session_state["df_presenze_mese"] = df_m
                            st.success("Presenze aggiornate!")
                            st.rerun()
                    except Exception as e: st.error(f"Errore lettura file: {e}")

            if "df_presenze_mese" in st.session_state and isinstance(st.session_state["df_presenze_mese"], pd.DataFrame) and not st.session_state["df_presenze_mese"].empty and "Cognome" in st.session_state["df_presenze_mese"].columns:
                sort_cols = ["Cognome", "Nome"] if "Nome" in st.session_state["df_presenze_mese"].columns else ["Cognome"]
                st.session_state["df_presenze_mese"] = st.session_state["df_presenze_mese"].sort_values(by=sort_cols, key=lambda col: col.astype(str).str.lower()).reset_index(drop=True)

            df_pres_disp = st.session_state["df_presenze_mese"].copy()
            if not df_pres_disp.empty:
                df_pres_disp["Costo Orario Mese (€/h)"] = df_pres_disp["Costo Orario Mese (€/h)"].apply(format_euro)
                df_pres_disp["Totale Mese (€)"] = df_pres_disp["Totale Mese (€)"].apply(format_euro)

            ed_pres_raw = st.data_editor(
                df_pres_disp, key=f"ed_pr_{chiave_mese}",
                disabled=["id", "Nome", "Cognome", "Tipologia", "Livello", "Ruoli", "Totale Mese (€)"], use_container_width=True,
                column_config={
                    "Ore Lavorate nel Mese": st.column_config.NumberColumn(min_value=0, step=0.5),
                    "Costo Orario Mese (€/h)": st.column_config.TextColumn(help="Formato europeo: es. 33,00"),
                    "Totale Mese (€)": st.column_config.TextColumn(disabled=True)
                }
            )

            ed_pres = ed_pres_raw.copy()
            if "Ore Lavorate nel Mese" in ed_pres.columns and not ed_pres.empty:
                ed_pres["Costo Orario Mese (€/h)"] = ed_pres["Costo Orario Mese (€/h)"].apply(lambda v: max(1.0, parse_euro_eu(v, 1.0)))
                ed_pres["Totale Mese (€)"] = ed_pres["Ore Lavorate nel Mese"].astype(float) * ed_pres["Costo Orario Mese (€/h)"]
                st.session_state["df_presenze_mese"]["Ore Lavorate nel Mese"] = ed_pres["Ore Lavorate nel Mese"]
                st.session_state["df_presenze_mese"]["Costo Orario Mese (€/h)"] = ed_pres["Costo Orario Mese (€/h)"]
                st.session_state["df_presenze_mese"]["Totale Mese (€)"] = ed_pres["Totale Mese (€)"]

            st.markdown("##### 2. Ore Didattica Erogate nel Mese (Vincolo: Tutor Max 100%, Coord Max 60%)")
            st.caption("Inserisci le ore didattiche (aula e stage) erogate nel mese per ciascuna commessa attiva nel periodo selezionato.")
            df_prj_didattica = df_prj_mese_sorted
            chiave_didattica = chiave_mese

            # Carica dal database le ore aula/stage già salvate per questo mese/anno
            with get_db_conn(repo.db_path) as conn:
                salvati_didattica = pd.read_sql(
                    "SELECT progetto_id, ore_aula, ore_stage FROM ore_didattica_mensili WHERE anno=? AND mese=?",
                    conn,
                    params=(anno_scelto, mese_num)
                )
            aula_salvata_map = dict(zip(salvati_didattica['progetto_id'], salvati_didattica['ore_aula'])) if not salvati_didattica.empty else {}
            stage_salvato_map = dict(zip(salvati_didattica['progetto_id'], salvati_didattica['ore_stage'])) if not salvati_didattica.empty else {}

            if "ore_corso_df" not in st.session_state or st.session_state.get("ore_corso_k") != chiave_didattica:
                dati_ore = []
                for _, p in df_prj_didattica.iterrows():
                    p_id = p["id"]
                    dati_ore.append({
                        "id": p_id,
                        "Commessa": p["nome"],
                        "Ore Aula Mese": int(aula_salvata_map.get(p_id, 0)),
                        "Ore Stage Mese": int(stage_salvato_map.get(p_id, 0))
                    })
                st.session_state["ore_corso_df"] = pd.DataFrame(dati_ore, columns=["id", "Commessa", "Ore Aula Mese", "Ore Stage Mese"])
                st.session_state["ore_corso_k"] = chiave_didattica

            ed_ore_corso = st.data_editor(
                st.session_state["ore_corso_df"], 
                key=f"grid_ore_corso_{chiave_didattica}",
                hide_index=True, 
                disabled=["id", "Commessa"], 
                use_container_width=True,
                column_config={
                    "Ore Aula Mese": st.column_config.NumberColumn(min_value=0, step=1),
                    "Ore Stage Mese": st.column_config.NumberColumn(min_value=0, step=1)
                }
            )
            st.session_state["ore_corso_df"] = ed_ore_corso

            ore_aula_dict = dict(zip(ed_ore_corso["id"], ed_ore_corso["Ore Aula Mese"])) if not ed_ore_corso.empty else {}
            ore_stage_dict = dict(zip(ed_ore_corso["id"], ed_ore_corso["Ore Stage Mese"])) if not ed_ore_corso.empty else {}

            col_salva_d1, col_salva_d2 = st.columns([1.5, 3])
            with col_salva_d1:
                if st.button("💾 Salva Ore Aula & Stage Mensili", type="secondary", use_container_width=True, help="Salva permanentemente nel database le ore di aula e stage erogate per questo mese"):
                    with get_db_conn(repo.db_path) as conn:
                        for _, r in ed_ore_corso.iterrows():
                            conn.execute("""
                                INSERT OR REPLACE INTO ore_didattica_mensili 
                                (progetto_id, anno, mese, ore_aula, ore_stage) 
                                VALUES (?, ?, ?, ?, ?)
                            """, (r["id"], anno_scelto, mese_num, float(r["Ore Aula Mese"]), float(r["Ore Stage Mese"])))
                        conn.commit()
                    st.success(f"Ore didattica di {mese_scelto} {anno_scelto} salvate con successo nel database!")
                    st.rerun()

            with col_salva_d2:
                tot_aula_m = int(ed_ore_corso["Ore Aula Mese"].sum()) if not ed_ore_corso.empty else 0
                tot_stage_m = int(ed_ore_corso["Ore Stage Mese"].sum()) if not ed_ore_corso.empty else 0
                st.caption(f"Totale registrato nel mese: **{tot_aula_m} ore Aula** e **{tot_stage_m} ore Stage** su tutte le commesse attive.")

            
            if st.button(f"🚀 Esegui Ottimizzazione Allocazione per {mese_scelto} {anno_scelto}", type="primary"):
                if not PULP_AVAILABLE:
                    st.error("PuLP non installato.")
                elif df_prj_mese_sorted.empty:
                    st.error("Nessun progetto con budget compatibile in questo mese.")
                else:
                    prob = pulp.LpProblem(f"Alloc_{chiave_mese}", pulp.LpMaximize)
                    _c_map = dict(zip(ed_pres["id"], ed_pres["Cognome"]))
                    _n_map = dict(zip(ed_pres["id"], ed_pres["Nome"])) if "Nome" in ed_pres.columns else {}
                    dip_ids_m = sorted(ed_pres["id"].tolist(), key=lambda x: (str(_c_map.get(x, "")).strip().lower(), str(_n_map.get(x, "")).strip().lower()))
                    costi_map_m = dict(zip(ed_pres["id"], ed_pres["Costo Orario Mese (€/h)"]))
                    ore_map_m = dict(zip(ed_pres["id"], ed_pres["Ore Lavorate nel Mese"].astype(float)))
                    livello_map_m = dict(zip(ed_pres["id"], ed_pres["Livello"])) if "Livello" in ed_pres.columns else dict(zip(df_d_all["id"], df_d_all["livello"]))

                    ruoli_map_m = dict(zip(df_d_all["id"], df_d_all["ruolo"]))
                    trasv_map_m = dict(zip(df_d_all["id"], df_d_all["is_trasversale"]))
                    sedi_dip_map_m = dict(zip(df_d_all["id"], df_d_all["sedi"]))

                    ore_aula_dict = dict(zip(ed_ore_corso["id"], ed_ore_corso["Ore Aula Mese"])) if not ed_ore_corso.empty else {}
                    ore_stage_dict = dict(zip(ed_ore_corso["id"], ed_ore_corso["Ore Stage Mese"])) if not ed_ore_corso.empty else {}
                    budget_residuo_prj = dict(zip(df_prj_mese_sorted["id"], df_prj_mese_sorted["budget_totale"]))
                    quota_mensile_prj = dict(zip(df_prj_mese_sorted["id"], df_prj_mese_sorted["quota_mensile"]))

                    data_corrente_riferimento = dt.date(anno_scelto, mese_num, 1)

                    def parse_ruoli_dipendente(r_str):
                        ruoli_raw = [r.strip() for r in str(r_str).split(",") if r.strip()]
                        res = []
                        for r in ruoli_raw:
                            nome_ruolo = r.split("|")[0].strip()
                            res.append((nome_ruolo, r))
                        return res

                    x = {}
                    z = {}

                    for i in dip_ids_m:
                        ore_dip = ore_map_m.get(i, 0)
                        if ore_dip <= 0:
                            continue
                        is_trasv = trasv_map_m.get(i, 0)
                        sedi_dip = sedi_dip_map_m.get(i, "")
                        ruoli_dip = parse_ruoli_dipendente(ruoli_map_m.get(i, ""))

                        for _, p in df_prj_mese_sorted.iterrows():
                            j = p["id"]
                            sede_prj = p["sede"]
                            if not is_compatibile(is_trasv, sedi_dip, sede_prj):
                                continue
                            if p["budget_totale"] <= 0:
                                continue

                            oj = int(ore_aula_dict.get(j, 0) + ore_stage_dict.get(j, 0))
                            ore_stage_j = int(ore_stage_dict.get(j, 0) or 0)

                            for r_nome, r_full in ruoli_dip:
                                is_tut_role = is_aula(r_nome)
                                is_coor_role = is_coor(r_nome)
                                is_stage_role = is_stage(r_nome)

                                # Vincolo Stage: tutte le mansioni di stage (Assistente Stage, Tutor Stage, ecc.) assegnabili SOLO se ci sono ore stage nel mese
                                if is_stage_role and ore_stage_j <= 0:
                                    continue

                                # Didattica (Tutor e Coordinatore) assegnabili SOLO con ore aula/stage nel mese
                                if (is_tut_role or is_coor_role) and not is_stage_role and oj == 0:
                                    continue

                                # Rispetto sequenza temporale: blocco progettazione se corso in chiusura o aula terminata
                                if "progettaz" in r_nome.lower():
                                    if (p["scadenza_dt"] - data_corrente_riferimento).days < 180 or (p["data_fine_aula"] and p["data_fine_aula"] <= data_corrente_riferimento):
                                        continue

                                v_k = (i, j, r_nome)
                                clean_i = str(i)
                                clean_j = str(j).split()[0]
                                clean_r = r_nome.replace(" ", "_").replace("'", "")[:20]

                                x[v_k] = pulp.LpVariable(f"x_{clean_i}_{clean_j}_{clean_r}", lowBound=0)
                                z[v_k] = pulp.LpVariable(f"z_{clean_i}_{clean_j}_{clean_r}", cat="Binary")

                                prob += x[v_k] <= 500 * z[v_k]
                                prob += x[v_k] >= 0.5 * z[v_k]

                    # ---------------------------------------------------------
                    # FUNZIONE OBIETTIVO CON PRIORITÀ TEMPORALE STRETTA (SCADENZE IMMEDIATE)
                    # ---------------------------------------------------------
                    obj_terms = []
                    for (i, j, r_nome), var in x.items():
                        p = df_prj_mese_sorted[df_prj_mese_sorted["id"] == j].iloc[0]
                        scad = p["scadenza_dt"]
                        oj = int(ore_aula_dict.get(j, 0) + ore_stage_dict.get(j, 0))

                        mesi_mancanti = (scad.year - data_corrente_riferimento.year) * 12 + (scad.month - data_corrente_riferimento.month)
                        if mesi_mancanti <= 0:
                            mesi_mancanti = 1

                        is_tut = is_aula(r_nome)
                        is_co = is_coor(r_nome)
                        is_st = is_stage(r_nome)

                        # Didattica (Tutor, Stage e Coord) su attività effettive
                        if is_st and int(ore_stage_dict.get(j, 0) or 0) > 0:
                            base_priority = 45_000_000.0
                        elif (is_tut or is_co) and oj > 0:
                            base_priority = 50_000_000.0 if is_tut else 40_000_000.0
                        else:
                            # Mansioni non-docente / amministrative: priorità gerarchica su progetti a scadenza imminente
                            if mesi_mancanti <= 3:      # Progetti che scadono subito (es. 2026) -> Massima urgenza assoluta
                                base_priority = 10_000_000.0
                            elif mesi_mancanti <= 15:   # Progetti in chiusura entro l'anno successivo (2027)
                                base_priority = 100_000.0
                            elif mesi_mancanti <= 27:   # Progetti a medio termine (2028)
                                base_priority = 1_000.0
                            else:                       # Progetti a lungo termine (es. 2029) -> Usati solo come estrema risorsa
                                base_priority = 10.0

                        fine_tune = max(1.0, 50.0 - mesi_mancanti)
                        obj_terms.append(var * (base_priority + fine_tune))

                    prob += pulp.lpSum(obj_terms)

                    # ---------------------------------------------------------
                    # VINCOLI OPERATIVI ED HR
                    # ---------------------------------------------------------
                    # 1. Ore massime per dipendente
                    for i in dip_ids_m:
                        dip_vars = [x[v_k] for v_k in x if v_k[0] == i]
                        if dip_vars:
                            prob += pulp.lpSum(dip_vars) <= ore_map_m.get(i, 0)

                    # 2. Quota mensile residua di spesa:
                    # Per il progetto che scade prima (es. su Bisceglie per Zitoli prima dell'altro corso),
                    # si consuma tutto il residuo disponibile prima di riversare ore sul progetto successivo
                    for j in df_prj_mese_sorted["id"]:
                        prj_b_vars = [x[v_k] * costi_map_m[v_k[0]] for v_k in x if v_k[1] == j]
                        if prj_b_vars:
                            p_row = df_prj_mese_sorted[df_prj_mese_sorted["id"] == j].iloc[0]
                            p_sede_lower = str(p_row["sede"]).lower()
                            sedi_conosciute = ["bisceglie", "corato", "taranto", "andria", "modugno"]
                            sede_chiave = next((s for s in sedi_conosciute if s in p_sede_lower), None)
                            if sede_chiave:
                                min_scad_sede = df_prj_mese_sorted[df_prj_mese_sorted["sede"].str.lower().str.contains(sede_chiave)]["scadenza_dt"].min()
                                if p_row["scadenza_dt"] == min_scad_sede:
                                    cap_j = p_row["budget_totale"]
                                else:
                                    cap_j = quota_mensile_prj[j]
                            else:
                                cap_j = quota_mensile_prj[j]
                            prob += pulp.lpSum(prj_b_vars) <= cap_j

                    # 3. Vincolo ore aula/stage: Tutor max 100% aula, Coordinatore max 60%, Stage max 100% ore stage
                    for j in df_prj_mese_sorted["id"]:
                        oj = int(ore_aula_dict.get(j, 0) + ore_stage_dict.get(j, 0))
                        ore_st_j = int(ore_stage_dict.get(j, 0) or 0)
                        ore_au_j = int(ore_aula_dict.get(j, 0) or 0)

                        tut_vars = [x[v_k] for v_k in x if v_k[1] == j and is_aula(v_k[2]) and not is_stage(v_k[2])]
                        if tut_vars:
                            prob += pulp.lpSum(tut_vars) <= ore_au_j

                        coor_vars = [x[v_k] for v_k in x if v_k[1] == j and is_coor(v_k[2])]
                        if coor_vars:
                            prob += pulp.lpSum(coor_vars) <= int(oj * 0.60)

                        stage_vars = [x[v_k] for v_k in x if v_k[1] == j and is_stage(v_k[2])]
                        if stage_vars:
                            prob += pulp.lpSum(stage_vars) <= ore_st_j

                    # 4. Divieto di assegnare più dipendenti con la stessa mansione nello stesso progetto
                    roles_in_prj = {}
                    for v_k in z:
                        roles_in_prj.setdefault((v_k[1], v_k[2]), []).append(z[v_k])

                    for (j_k, r_k), z_list in roles_in_prj.items():
                        if len(z_list) > 1:
                            prob += pulp.lpSum(z_list) <= 1

                    # 5. Sbloccato per tutti i dipendenti con più mansioni contrattuali:
                    # Ciascun dipendente può svolgere liberamente le proprie mansioni autorizzate sullo stesso progetto
                    # rispettando la disponibilità oraria del progetto (aula, stage, capienza budget) e l'unicità di ciascun ruolo per commessa.

                    # 6. Indicatore di assegnazione dipendente i su commessa j (per dipendenti con sede trasversale)
                    # Linearizzazione esatta (OR logico): consente più mansioni allo stesso dipendente trasversale sulla stessa commessa
                    z_dip_prj = {}
                    for i in dip_ids_m:
                        if trasv_map_m.get(i, 0) == 1:
                            for j in df_prj_mese_sorted["id"]:
                                vars_ij = [z[v_k] for v_k in z if v_k[0] == i and v_k[1] == j]
                                if vars_ij:
                                    clean_i = str(i)
                                    clean_j = str(j).split()[0]
                                    z_dip_prj[i, j] = pulp.LpVariable(f"zp_{clean_i}_{clean_j}", cat="Binary")
                                    for z_var in vars_ij:
                                        prob += z_var <= z_dip_prj[i, j]
                                    prob += z_dip_prj[i, j] <= pulp.lpSum(vars_ij)

                    # 7. Vincolo dipendenti sede trasversale: mai due con lo stesso livello nello stesso progetto
                    livelli_trasv = {}
                    for i in dip_ids_m:
                        if trasv_map_m.get(i, 0) == 1:
                            liv = str(livello_map_m.get(i, "")).strip().upper()
                            livelli_trasv.setdefault(liv, []).append(i)

                    for j in df_prj_mese_sorted["id"]:
                        for liv, dips_liv in livelli_trasv.items():
                            if len(dips_liv) > 1:
                                z_trasv_liv_j = [z_dip_prj[i_d, j] for i_d in dips_liv if (i_d, j) in z_dip_prj]
                                if len(z_trasv_liv_j) > 1:
                                    clean_j = str(j).split()[0]
                                    prob += pulp.lpSum(z_trasv_liv_j) <= 1, f"Max1_Trasv_Liv_{liv}_{clean_j}"

                    # ---------------------------------------------------------
                    # RISOLUZIONE E POPOLAMENTO DATI
                    # ---------------------------------------------------------
                    prob.solve(get_pulp_solver(time_limit=10))

                    if prob.status != pulp.LpStatusOptimal:
                        st.session_state["matrice_mese_calcolata"] = False
                        st.error(f"Ottimizzazione non completata: {pulp.LpStatus[prob.status]}. Nessun risultato aggiornato.")
                    else:
                        alloc_mese_euro = {i: {j: 0.0 for j in df_prj_mese_sorted["id"]} for i in dip_ids_m}
                        alloc_mese_ore = {i: {j: 0.0 for j in df_prj_mese_sorted["id"]} for i in dip_ids_m}
                        alloc_mese_dettaglio = {i: {j: {"tut": 0.0, "coor": 0.0, "oth": 0.0, "ruoli_dettaglio": {}} for j in df_prj_mese_sorted["id"]} for i in dip_ids_m}

                        for (i, j, r_nome), var in x.items():
                            h_val = round(float(var.varValue or 0.0), 2)
                            if h_val > 0:
                                alloc_mese_ore[i][j] += h_val
                                alloc_mese_euro[i][j] += float(h_val * costi_map_m.get(i, 0.0))
                                alloc_mese_dettaglio[i][j]["ruoli_dettaglio"][r_nome] = alloc_mese_dettaglio[i][j]["ruoli_dettaglio"].get(r_nome, 0.0) + h_val
                                if is_aula(r_nome):
                                    alloc_mese_dettaglio[i][j]["tut"] += h_val
                                elif is_coor(r_nome):
                                    alloc_mese_dettaglio[i][j]["coor"] += h_val
                                else:
                                    alloc_mese_dettaglio[i][j]["oth"] += h_val

                        st.session_state["matrice_mese_calcolata"] = True
                        st.session_state["alloc_mese_chiave"] = chiave_mese
                        st.session_state["alloc_mese_euro"] = alloc_mese_euro
                        st.session_state["alloc_mese_ore"] = alloc_mese_ore
                        st.session_state["alloc_mese_dettaglio"] = alloc_mese_dettaglio
                        st.success("Allocazione ottimizzata calcolata con successo rispettando le scadenze e i vincoli HR!")

            # 4. Visualizzazione Risultati Dettagliata
            if st.session_state.get("matrice_mese_calcolata", False) and st.session_state.get("alloc_mese_chiave") == chiave_mese:
                
                # PULSANTE DI STAMPA BEN VISIBILE QUI SOPRA I RISULTATI
                components.html("""
                    <style> .btn-stampa { background-color: #007bff; color: #ffffff; border: none; border-radius: 6px; padding: 12px 24px; font-weight: 700; cursor: pointer; display: block; width: 100%; font-size: 16px; margin-bottom: 10px; }
                            .btn-stampa:hover { background-color: #0056b3; }
                    </style>
                    <button class="btn-stampa" onclick="stampaMensile()">🖨️ Stampa Report PDF Mensile</button>
                    <script>
                    function stampaMensile() {
                        try {
                            var el = window.parent.document.getElementById('sezione-stampa-mensile');
                            if(!el) { alert('Report non pronto o non visibile.'); return; }
                            var iframe = window.parent.document.getElementById('iframe-stampa');
                            if (!iframe) {
                                iframe = window.parent.document.createElement('iframe');
                                iframe.id = 'iframe-stampa'; iframe.style.position = 'fixed'; iframe.style.top = '-10000px';
                                window.parent.document.body.appendChild(iframe);
                            }
                            var doc = iframe.contentWindow.document;
                            doc.open();
                            doc.write('<html><head><style>@page { size: landscape; margin: 10mm; } body { font-family: Arial; } table { width: 100%; border-collapse: collapse; font-size: 10px; } th, td { border: 1px solid #000; padding: 4px; }</style></head><body>' + el.innerHTML + '</body></html>');
                            doc.close();
                            setTimeout(function() { iframe.contentWindow.print(); }, 200);
                        } catch (err) {
                            alert('Stampa diretta bloccata dal browser in questo contesto web. Usa il pulsante "Scarica Report PDF Mensile" qui sotto.');
                        }
                    }
                    </script>
                """, height=65)

                alloc_mese_euro = st.session_state["alloc_mese_euro"]
                alloc_mese_ore = st.session_state["alloc_mese_ore"]
                alloc_mese_dettaglio = st.session_state["alloc_mese_dettaglio"]
                cognomi_solo_map_m = dict(zip(ed_pres["id"], ed_pres["Cognome"]))
                nomi_solo_map_m = dict(zip(ed_pres["id"], ed_pres["Nome"])) if "Nome" in ed_pres.columns else {}
                cognomi_orig_map_m = {r["id"]: f"{r['Cognome']} {r.get('Nome', '')}".strip() for _, r in ed_pres.iterrows()}
                cognomi_map_m = {r["id"]: f"{r['Cognome']} {r.get('Nome', '')} ({r['Tipologia']})".strip() for _, r in ed_pres.iterrows()}
                dip_ids_m = sorted(
                    ed_pres["id"].tolist(),
                    key=lambda x: (str(cognomi_solo_map_m.get(x, "")).strip().lower(), str(nomi_solo_map_m.get(x, "")).strip().lower())
                )
                tipo_map_m = dict(zip(ed_pres["id"], ed_pres["Tipologia"]))
                costi_map_m = dict(zip(ed_pres["id"], ed_pres["Costo Orario Mese (€/h)"]))
                ore_map_m = dict(zip(ed_pres["id"], ed_pres["Ore Lavorate nel Mese"].astype(float)))
                livello_map_m = dict(zip(ed_pres["id"], ed_pres["Livello"]))
                ruoli_map_m = dict(zip(df_d_all["id"], df_d_all["ruolo"]))
                sedi_dip_map_m = dict(zip(df_d_all["id"], df_d_all["sedi"]))
                trasv_map_m = dict(zip(df_d_all["id"], df_d_all["is_trasversale"]))
                if "ore_stage_dict" not in locals() or not ore_stage_dict:
                    ore_stage_dict = dict(zip(ed_ore_corso["id"], ed_ore_corso["Ore Stage Mese"])) if ("ed_ore_corso" in locals() and not ed_ore_corso.empty) else {}
                if "ore_aula_dict" not in locals() or not ore_aula_dict:
                    ore_aula_dict = dict(zip(ed_ore_corso["id"], ed_ore_corso["Ore Aula Mese"])) if ("ed_ore_corso" in locals() and not ed_ore_corso.empty) else {}

                righe_m_output = []
                dati_stampa_long = []
                budget_residuo_prj_fine = {}

                for _, p_row in df_prj_mese_sorted.iterrows():
                    j = p_row["id"]
                    tot_assunti_m = sum(alloc_mese_euro.get(i, {}).get(j, 0.0) for i in dip_ids_m if tipo_map_m.get(i, "Assunto") == "Assunto")
                    tot_cococo_m = sum(alloc_mese_euro.get(i, {}).get(j, 0.0) for i in dip_ids_m if tipo_map_m.get(i, "Assunto") == "Co.co.co")
                    tot_p_m = tot_assunti_m + tot_cococo_m
                    budget_residuo_prj_fine[j] = p_row['budget_totale'] - tot_p_m

                    r = {
                        "PRJ": j,
                        "Inizio": p_row["data_inizio"].strftime("%d/%m/%Y") if isinstance(p_row.get("data_inizio"), (date, dt.date)) else str(p_row.get("data_inizio", "")),
                        "Scadenza": p_row["scadenza_dt"].strftime("%d/%m/%Y"),
                        "Nome Commessa": p_row["nome"],
                        "Sede": p_row["sede"],
                        "N° C/C": p_row.get("conto_corrente", "") or "—",
                    }
                    for i in dip_ids_m:
                        ore_i = alloc_mese_ore.get(i, {}).get(j, 0.0)
                        euro_i = alloc_mese_euro.get(i, {}).get(j, 0.0)
                        if ore_i > 0:
                            dettaglio = alloc_mese_dettaglio.get(i, {}).get(j, {})
                            ruoli_attivi_str = []
                            ruoli_list = [rx.strip() for rx in str(ruoli_map_m[i]).split(",")]
                            if dettaglio.get("ruoli_dettaglio"):
                                for r_nome_k, h_k in dettaglio["ruoli_dettaglio"].items():
                                    if h_k > 0:
                                        ruoli_attivi_str.append(f"{r_nome_k} ({h_k}h)")
                            else:
                                if dettaglio.get("tut", 0) > 0:
                                    r_aula = [rx.split("|")[0].strip() for rx in ruoli_list if is_aula(rx)]
                                    n_aula = r_aula[0] if r_aula else "Tutor"
                                    ruoli_attivi_str.append(f"{n_aula} ({dettaglio['tut']}h)")
                                if dettaglio.get("coor", 0) > 0:
                                    r_coor = [rx.split("|")[0].strip() for rx in ruoli_list if is_coor(rx)]
                                    n_coor = r_coor[0] if r_coor else "Coord."
                                    ruoli_attivi_str.append(f"{n_coor} ({dettaglio['coor']}h)")
                                if dettaglio.get("oth", 0) > 0:
                                    r_oth = [rx.split("|")[0].strip() for rx in ruoli_list if not is_aula(rx) and not is_coor(rx)]
                                    n_oth = r_oth[0] if r_oth else "Non Docente"
                                    ruoli_attivi_str.append(f"{n_oth} ({dettaglio['oth']}h)")
                            ruolo_attivo = " + ".join(ruoli_attivi_str)
                            r[cognomi_map_m[i]] = f"<b>{ore_i} h</b><br>{format_euro(euro_i)}<br><span style='font-size: 0.85em; color: #888;'>🏷 {ruolo_attivo}</span>"
                            
                            dati_stampa_long.append({
                                "_cognome_sort": str(cognomi_solo_map_m.get(i, "")).strip().lower(),
                                "_nome_sort": str(nomi_solo_map_m.get(i, "")).strip().lower(),
                                "Dipendente": cognomi_orig_map_m[i], "PRJ": j, "Commessa": p_row["nome"],
                                "Contratto": tipo_map_m[i], "Livello": livello_map_m.get(i, ""),
                                "Sede": "Trasversale" if trasv_map_m.get(i, 0) == 1 else sedi_dip_map_m.get(i, ""),
                                "N° C/C": p_row.get("conto_corrente", "") or "—",
                                "Mansione": ruolo_attivo, "Ore": f"{ore_i} h", "Importo": format_euro(euro_i)
                            })
                        else:
                            r[cognomi_map_m[i]] = "—"
                    
                    r["Totale Assunti (€)"] = format_euro(tot_assunti_m)
                    r["Totale Co.co.co (€)"] = format_euro(tot_cococo_m)
                    r["Totale Spalmato nel Mese (€)"] = format_euro(tot_p_m)
                    p_sede_lower = str(p_row["sede"]).lower()
                    sedi_conosciute = ["bisceglie", "corato", "taranto", "andria", "modugno"]
                    sede_chiave = next((s for s in sedi_conosciute if s in p_sede_lower), None)
                    is_full_budget = False
                    if sede_chiave:
                        min_scad_sede = df_prj_mese_sorted[df_prj_mese_sorted["sede"].str.lower().str.contains(sede_chiave)]["scadenza_dt"].min()
                        is_full_budget = (p_row["scadenza_dt"] == min_scad_sede)
                    r["Quota Mensile Max (€)"] = f"{format_euro(p_row.get('budget_totale', 0.0))} (Residuo Completo)" if is_full_budget else f"{format_euro(p_row.get('quota_mensile', 0.0))} ({p_row.get('mesi_mancanti', 1)}m)"
                    r["Saldo Spendibile Inizio Mese (€)"] = format_euro(p_row['budget_totale'])
                    r["Saldo Spendibile Fine Mese (€)"] = format_euro(budget_residuo_prj_fine[j])
                    righe_m_output.append(r)

                df_matrice_m_out = pd.DataFrame(righe_m_output)
                df_stampa_long = pd.DataFrame(dati_stampa_long)
                if not df_stampa_long.empty:
                    df_stampa_long = df_stampa_long.sort_values(
                        by=["_cognome_sort", "_nome_sort", "PRJ"]
                    ).drop(columns=["_cognome_sort", "_nome_sort"]).reset_index(drop=True)

                st.markdown(f"### Matrice di Carico del Mese: {chiave_mese}")
                html_str = df_matrice_m_out.to_html(escape=False, index=False)
                html_str = html_str.replace('<table border="1" class="dataframe">', '<table style="width: 100%; border-collapse: collapse; text-align: center; border: 1px solid #555; font-size: 14px;">')
                html_str = html_str.replace('<th>', '<th style="border: 1px solid #555; padding: 10px; background-color: rgba(128,128,128,0.1); font-weight: bold; min-width: 150px;">')
                html_str = html_str.replace('<td>', '<td style="border: 1px solid #555; padding: 10px; vertical-align: middle;">')
                html_str = html_str.replace('<tr style="text-align: right;">', '<tr>')
                st.markdown(f'<div style="overflow-x: auto;">{html_str}</div>', unsafe_allow_html=True)

                st.markdown(f"### Quadratura Dipendenti e Saldo Non Coperto nel Mese")
                quadratura_m = []
                for i in dip_ids_m:
                    tot_imp_m = sum(alloc_mese_euro.get(i, {}).values())
                    ore_spalmate = sum(alloc_mese_ore.get(i, {}).values())
                    imp_tot_m = ore_map_m[i] * costi_map_m[i]
                    non_coperto_m = round(imp_tot_m - tot_imp_m, 2)
                    quadratura_m.append({
                        "Dipendente": cognomi_orig_map_m[i], "Tipologia": tipo_map_m[i],
                        "Ore Lavorate Mese": f"{ore_map_m[i]} h", "Ore Spalmabili nel Mese": f"{ore_spalmate} h",
                        "Costo Orario": format_euro(costi_map_m[i]), "Fabbisogno Mese (€)": imp_tot_m,
                        "Totale Imputato nel Mese (€)": tot_imp_m, "Scoperto a Carico Ente (€)": non_coperto_m,
                    })
                df_quad_m = pd.DataFrame(quadratura_m)
                st.dataframe(df_quad_m.style.format({"Fabbisogno Mese (€)": format_euro, "Totale Imputato nel Mese (€)": format_euro, "Scoperto a Carico Ente (€)": format_euro}), use_container_width=True)

                # ASSISTENTE OTTIMIZZAZIONE
                st.markdown("### 💡 Assistente di Ottimizzazione (Priorità Sede)")
                for i in dip_ids_m:
                    ore_scoperte = ore_map_m[i] - sum(alloc_mese_ore.get(i, {}).values())
                    if ore_scoperte > 0:
                        livello_dip = str(livello_map_m.get(i, 'VI')).strip()
                        prj_compatibili = []
                        sedi_dip_lista = [s.strip().lower() for s in str(sedi_dip_map_m[i]).split(",")]
                        for j in df_prj_mese_sorted["id"]:
                            p_sede = df_prj_mese_sorted[df_prj_mese_sorted["id"] == j].iloc[0]["sede"]
                            if is_compatibile(trasv_map_m[i], sedi_dip_map_m[i], p_sede):
                                if budget_residuo_prj_fine[j] >= (costi_map_m[i] * 5):
                                    priorita_sede = 1 if p_sede.lower() in sedi_dip_lista else 0
                                    prj_compatibili.append((j, budget_residuo_prj_fine[j], priorita_sede, p_sede))
                        if prj_compatibili:
                            prj_compatibili.sort(key=lambda x: (x[2], x[1]), reverse=True)
                            top_prj_id, top_prj_budget, _, top_prj_sede = prj_compatibili[0]
                            top_prj_nome = df_prj_mese_sorted[df_prj_mese_sorted["id"] == top_prj_id].iloc[0]["nome"]
                            top_ore_stage = int(ore_stage_dict.get(top_prj_id, 0) or 0) if ("ore_stage_dict" in locals() and ore_stage_dict) else 0
                            ruoli_sugg = []
                            for r in RUOLI_DISPONIBILI:
                                parts = r.split("|")
                                r_cand_name = parts[0].strip()
                                # Non suggerire mansioni di stage se la commessa ha 0 ore di stage
                                if is_stage(r_cand_name) and top_ore_stage <= 0:
                                    continue
                                if len(parts) >= 3 and livello_dip in parts[2].replace(" ", "").split("-") and r not in str(ruoli_map_m[i]):
                                    ruoli_sugg.append(r_cand_name)
                            sugg_str = ", ".join(ruoli_sugg[:3])
                            st.warning(f"⚠️ **{cognomi_orig_map_m[i]}** ha **{ore_scoperte} ore non coperte**.\n👉 Potresti abilitarlo a mansioni come: **{sugg_str}**.\n🏢 La commessa **{top_prj_nome} (Sede: {top_prj_sede})** ha fondi residui (**{format_euro(top_prj_budget)}**).")

                c_con1, c_con2 = st.columns([1.5, 1.5])
                with c_con1:
                    if st.button("💾 Consolida Tutte le Ore nel Database AUO", type="primary", use_container_width=True):
                        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
                        speso_aggiunto_per_prj = {}
                        with get_db_conn(repo.db_path) as conn:
                            cur = conn.cursor()
                            # Salva le ore aula e stage correnti per il mese
                            for _, r in ed_ore_corso.iterrows():
                                cur.execute("""
                                    INSERT OR REPLACE INTO ore_didattica_mensili 
                                    (progetto_id, anno, mese, ore_aula, ore_stage) 
                                    VALUES (?, ?, ?, ?, ?)
                                """, (r["id"], anno_scelto, mese_num, float(r["Ore Aula Mese"]), float(r["Ore Stage Mese"])))
                            for i in dip_ids_m:
                                for j in df_prj_mese_sorted["id"]:
                                    h = alloc_mese_ore.get(i, {}).get(j, 0.0)
                                    if h > 0:
                                        tot = alloc_mese_euro.get(i, {}).get(j, 0.0)
                                        cur.execute("INSERT INTO consuntivi_mensili (data_registrazione, mese_riferimento, dipendente_id, progetto_id, ore, costo_orario, importo_totale) VALUES (?, ?, ?, ?, ?, ?, ?)",
                                                     (now_str, f"{mese_scelto} {anno_scelto}", i, j, h, costi_map_m[i], tot))
                                        cur.execute("UPDATE dipendenti SET ore_residue = MAX(0, ore_residue - ?) WHERE id = ?", (h, i))
                                        speso_aggiunto_per_prj[j] = speso_aggiunto_per_prj.get(j, 0.0) + tot
                            conn.commit()

                        # Aggiornamento progetti fuori dal blocco conn per evitare lock concorrente
                        for j, tot_p in speso_aggiunto_per_prj.items():
                            p_obj = next((px for px in progetti if px.codice_progetto == j), None)
                            if p_obj:
                                p_obj.speso_totale = (p_obj.speso_totale or 0.0) + tot_p
                                repo.salva(p_obj)

                        st.success("Tutte le ore consolidate, ore didattica salvate e speso commesse aggiornato!")
                        st.rerun()

                with c_con2:
                    if OPENPYXL_AVAILABLE and not df_matrice_m_out.empty:
                        buf_alloc = io.BytesIO()
                        df_matrice_excel = df_matrice_m_out.apply(lambda col: col.map(strip_html_for_excel))
                        with pd.ExcelWriter(buf_alloc, engine='openpyxl') as writer:
                            df_matrice_excel.to_excel(writer, sheet_name="Allocazione", index=False)
                            format_excel_table(writer.sheets["Allocazione"], header_fill_color="1F4E78", is_zebra=True)
                            ed_ore_corso.to_excel(writer, sheet_name="Didattica_Mese", index=False)
                            format_excel_table(writer.sheets["Didattica_Mese"], header_fill_color="2F5597", is_zebra=True)
                            df_quad_m.to_excel(writer, sheet_name="Quadratura", index=False)
                            ws_quad = writer.sheets["Quadratura"]
                            format_excel_table(ws_quad, header_fill_color="1F4E78", is_zebra=True)
                            for _r_q in range(2, ws_quad.max_row + 1):
                                for _c_q in [6, 7, 8]:
                                    _cell_q = ws_quad.cell(row=_r_q, column=_c_q)
                                    if isinstance(_cell_q.value, (int, float)):
                                        _cell_q.number_format = '€ #,##0.00' 
                        st.download_button(
                            "📊 Scarica Matrice Carico e Didattica (Excel)",
                            data=buf_alloc.getvalue(),
                            file_name=f"Allocazione_Didattica_{chiave_mese}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True
                        )
                        soglia_bp_attiva = float(st.session_state.get("soglia_bp_globale", DEFAULT_SOGLIA_BUONO_PASTO))
                        bytes_bpe_tab7 = genera_tracciato_bpe_excel(
                            repo.db_path, anno_scelto, mese_num,
                            soglia_buono_pasto=soglia_bp_attiva,
                            mese_in_uso=dt.date.today().month,
                            anno_in_uso=dt.date.today().year
                        )
                        st.download_button(
                            f"🍱 Scarica Tracciato Buoni Pasto BPE (Soglia ≥ {soglia_bp_attiva:g}h — Mese: {dt.date.today().month:02d}/{dt.date.today().year})",
                            data=bytes_bpe_tab7,
                            file_name=f"Tracciato_Buoni_Pasto_{anno_scelto}_{mese_num:02d}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True
                        )
                    if not df_matrice_m_out.empty:
                        try:
                            pdf_mensile_bytes = genera_pdf_mensile(chiave_mese, df_stampa_long, df_quad_m)
                            st.download_button(
                                "📄 Scarica Report PDF Mensile (.pdf)",
                                data=pdf_mensile_bytes,
                                file_name=f"Report_Allocazione_{chiave_mese}.pdf",
                                mime="application/pdf",
                                use_container_width=True
                            )
                        except ImportError:
                            pass

                # Blocco HTML invisibile per la generazione corretta del PDF
                df_quad_print = df_quad_m.copy()
                for col in ["Fabbisogno Mese (€)", "Totale Imputato nel Mese (€)", "Scoperto a Carico Ente (€)"]: df_quad_print[col] = df_quad_print[col].apply(format_euro)
                html_tab_m = (
                    f'<div id="sezione-stampa-mensile">'
                    f'<h2>Report Mensile {chiave_mese}</h2>'
                    f'<h3>1. Dettaglio Operativo</h3>{df_stampa_long.to_html(index=False)}'
                    f'<h3>2. Quadratura Dipendenti</h3>{df_quad_print.to_html(index=False)}</div>'
                )
                st.markdown(html_tab_m, unsafe_allow_html=True)

        st.divider()
        st.markdown("##### Registro Storico Timesheet & Storno")
        with get_db_conn(repo.db_path) as conn:
            df_st = pd.read_sql_query("SELECT c.id, c.data_registrazione, c.mese_riferimento, d.nome, d.cognome, c.progetto_id, c.ore, c.importo_totale, c.dipendente_id FROM consuntivi_mensili c JOIN dipendenti d ON c.dipendente_id = d.id ORDER BY c.id DESC", conn)

        if not df_st.empty:
            df_st["Dipendente"] = df_st.apply(lambda row: f"{row['cognome']} {row['nome']}".strip(), axis=1)
            st.dataframe(
                df_st[["id", "data_registrazione", "mese_riferimento", "Dipendente", "progetto_id", "ore", "importo_totale"]].style.format({"importo_totale": format_euro}),
                use_container_width=True
            )
            c_s1, c_s2 = st.columns([3, 1])
            id_storno = c_s1.selectbox("Seleziona registrazione da annullare:", df_st["id"].tolist())
            if c_s2.button("🗑️ Storna e Ripristina Saldi", use_container_width=True):
                row_s = df_st[df_st["id"] == id_storno].iloc[0]
                with get_db_conn(repo.db_path) as conn:
                    conn.execute("UPDATE dipendenti SET ore_residue = ore_residue + ? WHERE id = ?", (float(row_s["ore"]), row_s["dipendente_id"]))
                    conn.execute("DELETE FROM consuntivi_mensili WHERE id = ?", (id_storno,))
                    conn.commit()
                
                p_s = next((p for p in progetti if p.codice_progetto == row_s["progetto_id"]), None)
                if p_s:
                    p_s.speso_totale = max(0.0, (p_s.speso_totale or 0.0) - float(row_s["importo_totale"]))
                    repo.salva(p_s)
                
                st.warning("Registrazione stornata e saldo ripristinato.")
                st.rerun()

    # ---------------------------------------------------------
    # TAB 8: OTTIMIZZAZIONE PREVISIONALE PULP
    # ---------------------------------------------------------
    with tab_ottimizzazione:
        st.subheader(f"Ottimizzazione Previsionale Pluriennale — Esercizio {anno_simulazione}")
        st.caption("Pianificazione automatica della copertura oraria sulle commesse aperte ordinate per scadenza.")
        
        if st.button("🚀 Esegui Calcolo Ottimizzazione Pluriennale", type="primary"):
            if not PULP_AVAILABLE:
                st.error("PuLP non installato.")
            else:
                try:
                    progetti = repo.carica_tutti()
                    with get_db_conn(repo.db_path) as conn:
                        df_dip_opt = pd.read_sql_query("SELECT * FROM dipendenti ORDER BY cognome COLLATE NOCASE ASC, nome COLLATE NOCASE ASC", conn)

                    df_prj_val = [p for p in progetti if (to_date_obj(p.data_fine_auo) or dt.date(2029, 10, 31)).year >= anno_simulazione and (to_date_obj(p.data_inizio) or dt.date(2024, 9, 1)).year <= anno_simulazione]
                    df_prj_val.sort(key=lambda x: to_date_obj(x.data_fine_auo) or dt.date(2029, 10, 31))

                    if not df_prj_val or df_dip_opt.empty:
                        st.warning("Dati insufficienti per il calcolo.")
                    else:
                        prob_prev = pulp.LpProblem("PrevOpt", pulp.LpMaximize)
                        costi_d = dict(zip(df_dip_opt["id"], df_dip_opt["costo_orario"]))
                        ore_d = dict(zip(df_dip_opt["id"], [ore_annue_base] * len(df_dip_opt)))
                        rif_sim = dt.date(anno_simulazione, 1, 1)
                        cap_p = {}
                        perc_applicata_p = {}
                        for p in df_prj_val:
                            saldo_p = max(0.0, MotoreRendicontazioneAUO.elabora(p).saldo_vs_speso)
                            if usa_schema_auto:
                                scad_p = to_date_obj(p.data_fine_auo) or dt.date(2029, 10, 31)
                                mesi_res = max(0, (scad_p.year - rif_sim.year) * 12 + (scad_p.month - rif_sim.month))
                                if mesi_res < 2:
                                    perc_f = perc_2m
                                elif mesi_res < 6:
                                    perc_f = perc_6m
                                elif mesi_res < 12:
                                    perc_f = perc_12m
                                elif mesi_res < 24:
                                    perc_f = perc_24m
                                else:
                                    perc_f = perc_oltre
                            else:
                                perc_f = 100
                            cap_p[p.codice_progetto] = round(saldo_p * (perc_f / 100.0), 2)
                            perc_applicata_p[p.codice_progetto] = perc_f

                        indici_validi = [
                            (i, p.codice_progetto)
                            for i in df_dip_opt["id"]
                            for p in df_prj_val
                            if is_compatibile(
                                df_dip_opt.loc[df_dip_opt["id"] == i, "is_trasversale"].values[0],
                                df_dip_opt.loc[df_dip_opt["id"] == i, "sedi"].values[0],
                                p.sede_operativa
                            )
                        ]

                        y_vars = pulp.LpVariable.dicts("y", indici_validi, lowBound=0)
                        theta = pulp.LpVariable("theta", lowBound=0, upBound=1.0)

                        # Vincoli di Budget per commessa (con cap percentuale da sidebar)
                        for p in df_prj_val:
                            j = p.codice_progetto
                            c_i = [i for i in df_dip_opt["id"] if (i, j) in y_vars]
                            if c_i and cap_p[j] > 0:
                                prob_prev += pulp.lpSum(y_vars[i, j] * costi_d[i] for i in c_i) <= cap_p[j]
                                prob_prev += pulp.lpSum(y_vars[i, j] * costi_d[i] for i in c_i) >= theta * cap_p[j]

                        # Vincoli di Ore massime per dipendente
                        for i in df_dip_opt["id"]:
                            c_j = [p.codice_progetto for p in df_prj_val if (i, p.codice_progetto) in y_vars]
                            if c_j:
                                prob_prev += pulp.lpSum(y_vars[i, j] for j in c_j) <= ore_d[i]

                        prob_prev += 100000.0 * theta + pulp.lpSum(y_vars[i, j] * costi_d[i] for (i, j) in y_vars)
                        prob_prev.solve(get_pulp_solver())

                        if prob_prev.status != pulp.LpStatusOptimal:
                            st.error(f"Ottimizzazione non completata: {pulp.LpStatus[prob_prev.status]}.")
                        else:
                            st.success("✅ Ottimizzazione completata con successo!")
                            res_prev = []
                            for p in df_prj_val:
                                j = p.codice_progetto
                                row_p = {
                                    "Commessa": fmt_prj(j, df_prj_val),
                                    "Sede": p.sede_operativa,
                                    "N° C/C": getattr(p, "conto_corrente", "") or "—",
                                    "% Max Cap": f"{perc_applicata_p.get(j, 100)}%",
                                    "Cap Budget (€)": format_euro(cap_p.get(j, 0.0))
                                }
                                for _, d in df_dip_opt.iterrows():
                                    i = d["id"]
                                    h_opt = float(y_vars[i, j].varValue or 0.0) if (i, j) in y_vars else 0.0
                                    lbl_nome = f"{d['cognome']} {d.get('nome', '')}".strip()
                                    row_p[lbl_nome] = f"{h_opt:.0f}h" if h_opt > 0 else "—"
                                res_prev.append(row_p)
                            st.dataframe(pd.DataFrame(res_prev), use_container_width=True)
                except Exception as e:
                    st.error(f"Errore: {e}")

    # ---------------------------------------------------------
    # TAB 9: ESPORTAZIONE RENDICONTI
    # ---------------------------------------------------------
    with tab_export:
        st.subheader("Esportazione Rendiconto AUO")
        progetti = repo.carica_tutti()
        if progetti:
            sel_esp = st.selectbox("Seleziona Progetto:", [p.codice_progetto for p in progetti], format_func=lambda x: fmt_prj(x, progetti), key="sel_esp_tab7")
            p_esp = next(p for p in progetti if p.codice_progetto == sel_esp)
            ris_esp = MotoreRendicontazioneAUO.elabora(p_esp)
            
            c_d1, c_d2 = st.columns(2)
            with c_d1:
                if OPENPYXL_AVAILABLE:
                    xls_data = EsportatoreRendiconto.genera_excel(p_esp, ris_esp)
                    st.download_button("📥 Scarica Report Excel (.xlsx)", xls_data, f"Rendiconto_{p_esp.codice_pratica}_{dt.date.today().strftime('%d-%m-%Y')}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                else: st.warning("openpyxl non installato.")
            with c_d2:
                csv_data = EsportatoreRendiconto.genera_csv(p_esp, ris_esp)
                st.download_button("📥 Scarica Tabella CSV (.csv)", csv_data, f"Rendiconto_{p_esp.codice_pratica}_{dt.date.today().strftime('%d-%m-%Y')}.csv", "text/csv")

if __name__ == "__main__":
    main()