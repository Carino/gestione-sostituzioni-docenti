"""
gestione_sostituzioni.utils
Funzioni di utilità: pulizia stringhe, slug, riconoscimento materie,
normalizzazione classi e parsing ore.
"""

import re
import logging
from typing import Dict, Optional, Set

from .config import Configuration

logger = logging.getLogger("GestioneSostituzioni.Utils")


def clean_str(s: str) -> str:
    """Rimuove spazi e virgolette da una stringa."""
    return s.strip().replace('"', '') if s else ""


def to_slug(str_val: str) -> str:
    """
    Converte un nome docente in uno slug univoco.
    Include le prime 3 lettere del nome per disambiguare omonimie.
    Gestisce cognomi composti con prefissi (De, Di, Lo, La, ecc.).
    """
    if not str_val:
        return ""
    no_parens = re.sub(r'\([^)]*\)', ' ', str_val)
    clean = re.sub(r'[^A-Z0-9\s]', ' ', no_parens.upper())
    parts = clean.split()
    if not parts:
        return ""
    surname = parts[0]
    prefixes = ["DE", "DI", "LO", "LA", "IL", "DEL", "DELLA", "DEGLI", "DAL", "SAN", "SANTA", "DA"]
    if len(parts) > 1 and surname in prefixes:
        surname += parts[1]
        if len(parts) > 2:
            surname += parts[2][:3]
    elif len(parts) > 1:
        surname += parts[1][:3]
    return surname


def is_subject(word: str, strict_surname_guard: bool = False) -> bool:
    """
    Determina se una parola è il nome di una materia scolastica.
    Se strict_surname_guard=True (usato nei pool docenti come potenziamento/pagamento),
    esclude parole ambigue che possono essere cognomi reali (es. SALA, FRANCESE, CONVERSO, GEORGI).
    """
    if not word:
        return False
    w = word.upper().replace('.', '').replace(',', '')
    if strict_surname_guard:
        SAFE_SUBJECTS = {
            "ITALIANO", "STORIA", "INGLESE", "MATEMATICA", "RELIGIONE",
            "SOSTEGNO", "DIRITTO", "ECONOMIA", "INFORMATICA", "SCIENZE",
            "CHIMICA", "FISICA", "LETTERE", "LABORATORIO", "ENOGASTRONOMIA",
            "CUCINA", "VENDITA", "ACCOGLIENZA", "TURISTICA",
            "ALIMENTAZIONE", "TEDESCO", "SPAGNOLO", "TIC", "TTP",
            "EDFISICA", "GEOGRAFIA"
        }
        return w in SAFE_SUBJECTS

    EXACT_MATCH = {
        "ITALIANO", "STORIA", "INGLESE", "MATEMATICA", "RELIGIONE",
        "SOSTEGNO", "DIRITTO", "ECONOMIA", "INFORMATICA", "SCIENZE",
        "CHIMICA", "FISICA", "LETTERE", "LABORATORIO", "ENOGASTRONOMIA",
        "CUCINA", "SALA", "VENDITA", "ACCOGLIENZA", "TURISTICA",
        "ALIMENTAZIONE", "FRANCESE", "TEDESCO", "SPAGNOLO", "TIC", "TTP"
    }
    PREFIX_MATCH = {"EDFISICA", "LABOR", "CONV", "GEO"}
    return w in EXACT_MATCH or any(w.startswith(p) for p in PREFIX_MATCH)


def normalize_class(name: str) -> str:
    """
    Normalizza il nome di una classe scolastica.
    Le sigle esplicite di biennio (AB, BB, CB, DB, EB, FB) vengono espanse,
    supportando anche le classi sdoppiate di laboratorio vendita/sala.
    """
    if not name:
        return ""
    n = name.upper().strip()
    n = re.sub(r'\s+PALESTRA$', '', n)
    n = re.sub(r'\s+[csCS]$', '', n)
    is_vendita = ("VENDITA" in n) or ("SALA" in n and bool(re.match(r'^[12]', n)))
    # Per il biennio rimuovi parole descrittive di laboratorio/vendita per isolare la classe base
    if bool(re.match(r'^[12]', n)) or "VENDITA" in n or "LAB" in n:
        clean_base = re.sub(r'[\(\)\s]*(LAB|SALA|VENDITA)[\(\)\s]*', '', n).strip()
    else:
        clean_base = n.strip()
    clean_base = re.sub(r'\s+', '', clean_base)
    BIENNIO_SUFFIXES = {"AB", "BB", "CB", "DB", "EB", "FB"}
    m = re.match(r'^(\d)([A-Z]{2})$', clean_base)
    if m and m.group(2) in BIENNIO_SUFFIXES:
        clean_base = m.group(1) + m.group(2)[0] + "BIENNIO"
    if "BIENNIO" in clean_base:
        clean_base = clean_base.replace("BIENNIO", "ABIENNIO").replace("AA", "A")
    is_biennio = bool(re.match(r'^[12]', clean_base)) or bool(re.match(r'^[12]', n))
    if is_vendita and is_biennio:
        return f"{clean_base} VENDITA"
    return clean_base


def canonical_class_key(name: str) -> str:
    """
    Restituisce una chiave canonica univoca per il confronto esatto tra classi
    provenienti da quadri diversi (es. '1A', '1AB', '1ABIENNIO' -> '1A',
    '1B', '1BB', '1BABIENNIO' -> '1B', '4ACC' e '4AACC' -> '4AACC',
    '1ABIENNIO VENDITA' e '1ASALA' -> '1A_VENDITA').
    """
    if not name:
        return ""
    norm = normalize_class(name)
    u = norm.upper().strip()

    # Gestione esplicita laboratorio vendita/sala biennio
    is_bi_sala = False
    if u.endswith(" VENDITA") or (re.match(r'^[12][A-F]SALA$', u)):
        is_bi_sala = True
        u = u.replace(" VENDITA", "")
        if u.endswith("SALA"):
            u = u[:-4]

    # Biennio: estrai anno (1 o 2) e sezione (A-F)
    m_bi = re.match(r'^([12])\s*([A-F])', u)
    if m_bi:
        base = f"{m_bi.group(1)}{m_bi.group(2)}"
        return f"{base}_VENDITA" if is_bi_sala else base

    # Triennio: normalizza 3ACC / 3AACC -> 3AACC, 5ASAL / 5ASALA -> 5ASAL
    m_tri = re.match(r'^([3-5])([A-F]?)(ACC|ENO|SAL|SALA)?$', u)
    if m_tri:
        yr = m_tri.group(1)
        sec = m_tri.group(2) or 'A'
        spec = m_tri.group(3) or ''
        if spec == 'SALA':
            spec = 'SAL'
        return f"{yr}{sec}{spec}"

    return u


def classes_match(cls_a: str, cls_b: str) -> bool:
    """
    Confronta due nomi di classe in modo rigoroso (senza falsi positivi da sottostringa
    come '3A' in '3ACC').
    """
    if not cls_a or not cls_b:
        return False
    if cls_a.strip().upper() == cls_b.strip().upper():
        return True
    ka = canonical_class_key(cls_a)
    kb = canonical_class_key(cls_b)
    if ka and kb:
        return ka == kb
    na = normalize_class(cls_a)
    nb = normalize_class(cls_b)
    return bool(na and nb and na == nb)


def resolve_school_class(raw_text: str) -> str:
    """
    Risolve ed estrae il nome normalizzato della classe da una cella dell'orario
    (es. orario docenti di sostegno contenente 'SCIENZE 1B', '4 A acc - Accoglienza',
    '3 C SALA DIR E TECN', '1F alimentazione', ecc.).
    Restituisce la classe normalizzata o una stringa vuota se non didattica.
    """
    if not raw_text:
        return ""
    text = ' '.join(raw_text.replace('\n', ' ').strip().split()).upper()
    if any(k in text for k in ['RICEVIMENTO', 'DISPOSIZIONE', 'AULA BES', 'F.S.', 'COORDINAMENTO', 'INCLUSIONE']):
        return ""

    # Triennio (classi 3, 4, 5)
    m_tri = re.search(r'([3-5])\s*([A-F])(?:\s*(ACC|ENO|SAL|SALA|CUCINA|S))?', text)
    if m_tri:
        year = m_tri.group(1)
        sec = m_tri.group(2)
        spec = m_tri.group(3) or ''

        if any(w in text for w in ['ACC', 'ACCOGLIENZA']):
            return f"{year}ACC" if sec == 'A' else f"{year}{sec}ACC"
        if any(w in text for w in ['SAL', 'SALA']):
            return f"{year}{sec}SAL"
        if any(w in text for w in ['ENO', 'CUCINA', 'ENOGASTRONOMIA']):
            return f"{year}{sec}ENO"
        if spec == 'S':
            return f"{year}{sec}SAL"

        if sec == 'A' and 'ACC' in text:
            return f"{year}ACC"
        if sec == 'A' and ('SAL' in text or spec == 'S'):
            return f"{year}ASAL"
        if sec == 'A':
            return f"{year}AENO"
        if sec == 'B':
            return f"{year}BENO"
        if sec == 'C':
            return f"{year}CENO"
        return f"{year}{sec}"

    # Biennio (classi 1 e 2)
    m_bi = re.search(r'([1-2])\s*([A-F])', text)
    if m_bi:
        year = m_bi.group(1)
        sec = m_bi.group(2)
        if 'SALA' in text and 'CUCINA' not in text:
            return f"{year}{sec}SALA"
        return f"{year}{sec}ABIENNIO"

    return normalize_class(text)


def get_hour(text: str) -> int:
    """
    Estrae il numero dell'ora scolastica da una stringa.
    Supporta sia ore ordinali (1-8, o '1ª') sia fasce orarie reali (07:45 - 15:30).
    """
    if not text:
        return 0
    s = text.strip().replace('ª', '').replace('°', '')
    # Tentativo 1: Numero semplice 1-8 (ora scolastica diretta)
    if s.isdigit():
        h = int(s)
        if 1 <= h <= 8:
            return h
    # Tentativo 2: Formato orario HH:MM o HH.MM
    match = re.search(r'(^|\s|:)0?(\d{1,2})[:\.](\d{2})?', s)
    if not match:
        match = re.search(r'^0?(\d{1,2})$', s)
    if match:
        try:
            val = match.group(2) if len(match.groups()) > 1 and match.group(2) else match.group(1)
            h = int(val)
            if h == 7:
                return 1
            if 8 <= h <= 15:
                return h - 7
        except Exception:
            logger.debug(f"Impossibile interpretare ora da: '{text}'")
            return 0
    return 0


def parse_absent_classes(raw_text: str) -> Dict[str, Optional[Set[int]]]:
    """
    Analizza il testo delle classi assenti (intere giornate o singole ore).

    Formati supportati (separati da a capo, virgola o punto e virgola):
    - "3AENO"                -> assente tutto il giorno (valore None)
    - "1ABIENNIO VENDITA"    -> assente tutto il giorno (valore None)
    - "3AENO 4 5"            -> assente solo alla 4ª e 5ª ora (valore {4, 5})
    - "3AENO 4-6"            -> assente dalla 4ª alla 6ª ora (valore {4, 5, 6})
    - "1ABIENNIO VENDITA 2ª 3ª" -> assente alla 2ª e 3ª ora (valore {2, 3})

    Se la stessa classe compare più volte:
    - una voce "tutto il giorno" prevale sulle ore parziali;
    - più voci parziali uniscono i rispettivi insiemi di ore.
    """
    result: Dict[str, Optional[Set[int]]] = {}
    if not raw_text:
        return result

    for entry in re.split(r'[\n,;]+', raw_text):
        entry = entry.strip()
        if len(entry) <= 1:
            continue

        tokens = entry.split()
        hours: Set[int] = set()

        # Estrae eventuali ore o intervalli orari in coda (mantenendo almeno 1 token per la classe)
        while len(tokens) > 1:
            tok = tokens[-1].strip()
            m_range = re.match(r'^([1-8])[ª°]?\s*-\s*([1-8])[ª°]?$', tok)
            if m_range:
                h1, h2 = int(m_range.group(1)), int(m_range.group(2))
                if h1 > h2:
                    h1, h2 = h2, h1
                hours.update(range(h1, h2 + 1))
                tokens.pop()
                continue
            m_single = re.match(r'^([1-8])[ª°]?$', tok)
            if m_single:
                hours.add(int(m_single.group(1)))
                tokens.pop()
                continue
            break

        cls_raw = " ".join(tokens).strip()
        cls_norm = normalize_class(cls_raw)
        if not cls_norm or len(cls_norm) <= 1:
            continue

        if not hours:
            # Assente tutto il giorno
            result[cls_norm] = None
        else:
            if cls_norm in result:
                if result[cls_norm] is not None:
                    result[cls_norm].update(hours)
            else:
                result[cls_norm] = set(hours)

    return result


def parse_off_site_teachers(raw_text: str) -> Dict[str, Optional[Set[int]]]:
    """
    Analizza il testo dei docenti fuori sede (missioni, incarichi, accompagnamenti),
    sia per l'intera giornata sia per singole ore o intervalli orari.

    Formati supportati (separati da a capo, virgola o punto e virgola):
    - "ROSSI"         -> fuori sede tutto il giorno (valore None)
    - "DE LUCA"       -> fuori sede tutto il giorno (valore None)
    - "ROSSI 2 3"     -> fuori sede solo alla 2ª e 3ª ora (valore {2, 3})
    - "ROSSI 2-4"     -> fuori sede dalla 2ª alla 4ª ora (valore {2, 3, 4})
    - "ROSSI 2ª 3ª"   -> fuori sede alla 2ª e 3ª ora (valore {2, 3})

    Se lo stesso docente compare più volte:
    - una voce "tutto il giorno" prevale sulle ore parziali;
    - più voci parziali uniscono i rispettivi insiemi di ore.
    """
    result: Dict[str, Optional[Set[int]]] = {}
    if not raw_text:
        return result

    for entry in re.split(r'[\n,;]+', raw_text):
        entry = entry.strip()
        if len(entry) <= 1:
            continue

        tokens = entry.split()
        hours: Set[int] = set()

        while len(tokens) > 1:
            tok = tokens[-1].strip()
            m_range = re.match(r'^([1-8])[ª°]?\s*-\s*([1-8])[ª°]?$', tok)
            if m_range:
                h1, h2 = int(m_range.group(1)), int(m_range.group(2))
                if h1 > h2:
                    h1, h2 = h2, h1
                hours.update(range(h1, h2 + 1))
                tokens.pop()
                continue
            m_single = re.match(r'^([1-8])[ª°]?$', tok)
            if m_single:
                hours.add(int(m_single.group(1)))
                tokens.pop()
                continue
            break

        teacher_raw = " ".join(tokens).strip()
        slug = to_slug(teacher_raw)
        if not slug or len(slug) <= 1:
            continue

        if not hours:
            result[slug] = None
        else:
            if slug in result:
                if result[slug] is not None:
                    result[slug].update(hours)
            else:
                result[slug] = set(hours)

    return result


def compute_ccnl_recovery_due_date(leave_date_iso: str) -> str:
    """
    Calcola la data di scadenza del recupero di un permesso breve ex art. 16 CCNL Scuola:
    'entro i due mesi lavorativi successivi a quello di fruizione' -> ultimo giorno del mese (M + 2).
    Esempio: 2026-12-15 -> 2027-02-28; 2027-01-10 -> 2027-03-31.
    """
    import calendar
    from datetime import datetime
    try:
        dt = datetime.strptime(leave_date_iso.strip(), "%Y-%m-%d")
    except Exception:
        dt = datetime.now()
    month_idx = dt.month + 2
    year = dt.year + (month_idx - 1) // 12
    month = ((month_idx - 1) % 12) + 1
    last_day = calendar.monthrange(year, month)[1]
    return f"{year:04d}-{month:02d}-{last_day:02d}"
