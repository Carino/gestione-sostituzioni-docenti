"""
gestione_sostituzioni.engine
Motore di calcolo delle sostituzioni (Versione 4.6).
Supporta gerarchia estesa, rotazione Round-Robin persistente/idempotente,
confronto rigoroso delle classi, classi assenti per l'intera giornata o per singole ore
e raccolta delle alternative per ogni ora.
"""

import re
import logging
from typing import Dict, List, Tuple, Any, Optional, Union, Collection, Set

from .data_manager import DataManager
from .utils import to_slug, is_subject, normalize_class, classes_match

logger = logging.getLogger("GestioneSostituzioni.Engine")


class SubstitutionEngine:
    """Motore di calcolo per l'individuazione dei docenti sostituti."""

    def __init__(self, data_manager: DataManager):
        self.dm = data_manager
        self.pot_usage: Dict[str, int] = {}   # Contatore d'uso per round-robin potenziamento
        self.pay_usage: Dict[str, int] = {}   # Contatore d'uso per round-robin pagamento
        self._base_pot_usage: Dict[str, int] = {}
        self._base_pay_usage: Dict[str, int] = {}
        self.last_freed_teachers = {h: [] for h in range(1, 9)}
        self.last_alternatives: Dict[Tuple[str, int], List[Tuple[str, str, str]]] = {}
        self.last_advance_proposals: List[Dict[str, Any]] = []
        self.last_advance_by_slot: Dict[Tuple[str, int], List[Dict[str, Any]]] = {}
        self.recovery_credits: Dict[str, Dict[str, Any]] = {}
        self.recovery_priority: str = "before_pot"  # "before_pot" | "after_pot" | "manual_only"
        self.last_locked_keys: Set[Tuple[str, int]] = set()
        self.last_locked_conflicts: List[str] = []
        self.last_day = ""

    @staticmethod
    def _extract_assigned_substitute(sub_text: str) -> Optional[Tuple[str, str]]:
        """
        Estrae (nome, slug) del docente sostituto da una cella assegnata (es. 'POTENZIAMENTO: BIANCHI').
        Restituisce None per note libere come 'LA CLASSE ENTRA ALLA 2ª ORA', 'COPERTA MANUALMENTE', 'CLASSE SCOPERTA'.
        """
        if not sub_text:
            return None
        first_line = str(sub_text).splitlines()[0].strip()
        m = re.match(
            r'^(?:POTENZIAMENTO|PAGAMENTO|DISPOSIZIONE|DISP\.\s*DA\s*CLASSE\s*ASSENTE|RECUPERO\s+PERMESSO|ANTICIPO\s+ORA|COMPRESENZA(?:\s+SOSTEGNO)?)\s*:\s*([^\(\n]+)',
            first_line,
            re.IGNORECASE,
        )
        if not m:
            return None
        name = m.group(1).strip()
        slug = to_slug(name)
        return (name, slug) if slug else None

    def set_recovery_credits(self, credits_map: Dict[str, Dict[str, Any]], priority: str = "before_pot"):
        """Imposta i docenti con ore di permesso breve da recuperare (Art. 16 CCNL) e la priorità scelta."""
        self.recovery_credits = dict(credits_map or {})
        self.recovery_priority = priority if priority in ("before_pot", "after_pot", "manual_only") else "before_pot"

    def set_historical_usage(self, pot_counts: Dict[str, int], pay_counts: Dict[str, int] = None):
        """Imposta i conteggi storici dal database per un bilanciamento multi-giorno."""
        self._base_pot_usage = dict(pot_counts or {})
        self._base_pay_usage = dict(pay_counts or {})
        self.pot_usage = dict(self._base_pot_usage)
        self.pay_usage = dict(self._base_pay_usage)

    def find_substitutions(self, day: str, target_teachers_slugs: List[str],
                           blacklist: List[str], short_leaves: Dict[str, List[int]],
                           absent_classes_slugs: Union[List[str], Dict[str, Optional[Collection[int]]]],
                           locked_rows: Optional[Dict[Tuple[str, int], Tuple[Any, ...]]] = None) -> List[Tuple[Any, ...]]:
        """
        Calcola le sostituzioni per i docenti indicati nel giorno specificato.

        Args:
            absent_classes_slugs:
                - lista di classi assenti per l'intera giornata (es. ["3AENO", "2B"]), oppure
                - dizionario {classe: None | {h1, h2, ...}} dove None indica l'intera giornata
                  e un insieme/lista di ore indica l'assenza parziale solo in quelle ore.
            locked_rows:
                - dizionario opzionale {(classe, ora): (cls, h, sit, sub, tag, slug)} di righe
                  modificate/bloccate manualmente (es. da Bozza) da preservare durante il ricalcolo.

        Returns:
            Lista di tuple (classe, ora, situazione, sostituzione, tag, teacher_slug)
        """
        results = []
        freed_teachers = {h: [] for h in range(1, 9)}
        used_teachers = {}
        self.last_day = day
        self.last_alternatives = {}
        self.last_advance_proposals = []
        self.last_advance_by_slot = {}
        self.last_locked_keys = set()
        self.last_locked_conflicts = []

        # Ripristina i conteggi base ad ogni ricalcolo per evitare gonfiamenti (B6)
        self.pot_usage = dict(self._base_pot_usage)
        self.pay_usage = dict(self._base_pay_usage)
        recovery_remaining: Dict[str, int] = {
            slug: int(info.get("remaining", 0))
            for slug, info in self.recovery_credits.items()
            if int(info.get("remaining", 0)) > 0
        }
        recovery_busy_cache: Dict[str, Set[int]] = {}

        # Normalizza absent_classes_slugs in mappa {classe: Optional[Set[int]]}
        absent_classes_map: Dict[str, Optional[Set[int]]] = {}
        if isinstance(absent_classes_slugs, dict):
            for a_cls, hrs in absent_classes_slugs.items():
                if not a_cls:
                    continue
                norm_c = normalize_class(str(a_cls))
                if not norm_c:
                    continue
                if hrs is None:
                    absent_classes_map[norm_c] = None
                else:
                    h_set = {int(x) for x in hrs}
                    if not h_set:
                        absent_classes_map[norm_c] = None
                    elif norm_c in absent_classes_map:
                        if absent_classes_map[norm_c] is not None:
                            absent_classes_map[norm_c].update(h_set)
                    else:
                        absent_classes_map[norm_c] = h_set
        elif absent_classes_slugs:
            for a_cls in absent_classes_slugs:
                if a_cls:
                    absent_classes_map[normalize_class(str(a_cls))] = None

        def is_teacher_absent(t_slug: str, h_int: int) -> bool:
            return (t_slug in blacklist) or (t_slug in short_leaves and h_int in short_leaves[t_slug])

        def cls_matches_absent(c_name: str, h_int: Optional[int] = None) -> bool:
            """Verifica se la classe è assente (tutto il giorno o nella specifica ora h_int)."""
            if not c_name or not absent_classes_map:
                return False
            for a_cls, hrs in absent_classes_map.items():
                if a_cls and classes_match(c_name, a_cls):
                    if hrs is None or h_int is None or h_int in hrs:
                        return True
            return False

        def tokenize_cell(text: str) -> List[str]:
            clean = re.sub(r'[\-\/\.;&,]', ' ', text.upper())
            return [w for w in clean.split() if len(w) > 1 and "COMPR" not in w and not is_subject(w)]

        # Raccolta docenti liberati dalle classi assenti (intere giornate o singole ore)
        if absent_classes_map:
            # 1. Docenti curriculari liberati (db_main)
            for cls_key in self.dm.db_main:
                if day in self.dm.db_main[cls_key]:
                    for h, cell in self.dm.db_main[cls_key][day].items():
                        if cls_matches_absent(cls_key, h):
                            for t in tokenize_cell(cell['text']):
                                t_slug = to_slug(t)
                                if not is_teacher_absent(t_slug, h) and not any(to_slug(x) == t_slug for x in freed_teachers[h]):
                                    freed_teachers[h].append(t)

            # 2. Docenti di sostegno liberati dalle classi assenti (db_sos)
            for s_slug, s_data in self.dm.db_sos.items():
                if isinstance(s_data, dict) and day in s_data:
                    for h_val, sos_cls in s_data[day].items():
                        if h_val == '_name':
                            continue
                        try:
                            h_int = int(h_val)
                        except (ValueError, TypeError):
                            continue
                        if sos_cls and cls_matches_absent(sos_cls, h_int):
                            if not is_teacher_absent(s_slug, h_int) and not any(to_slug(x) == s_slug for x in freed_teachers[h_int]):
                                s_name = s_data.get('_name', s_slug)
                                freed_teachers[h_int].append(s_name)

            # 3. Docenti di materia alternativa liberati dalle classi assenti (db_alt)
            if day in self.dm.db_alt:
                for h_val, alt_map in self.dm.db_alt[day].items():
                    try:
                        h_int = int(h_val)
                    except (ValueError, TypeError):
                        continue
                    for alt_cls, alt_teacher in alt_map.items():
                        if alt_cls and cls_matches_absent(alt_cls, h_int):
                            a_slug = to_slug(alt_teacher)
                            if a_slug and not is_teacher_absent(a_slug, h_int) and not any(to_slug(x) == a_slug for x in freed_teachers[h_int]):
                                freed_teachers[h_int].append(alt_teacher)

        self.last_freed_teachers = {h: list(freed_teachers[h]) for h in freed_teachers}

        # Pre-elaborazione righe bloccate manualmente (es. da Bozza salvata il giorno prima)
        # Prenota i sostituti già assegnati e verifica eventuali conflitti se il sostituto è ora assente!
        active_locked: Dict[Tuple[str, int], Tuple[Any, ...]] = {}
        if locked_rows:
            for (l_cls, l_h), l_row in locked_rows.items():
                l_h_int = int(l_h)
                if cls_matches_absent(l_cls, l_h_int):
                    continue
                sub_info = self._extract_assigned_substitute(str(l_row[3]))
                if sub_info:
                    sub_name, sub_slug = sub_info
                    if is_teacher_absent(sub_slug, l_h_int):
                        self.last_locked_conflicts.append(
                            f"⚠️ {sub_name} era assegnato manualmente in bozza su {l_cls} ({l_h_int}ª ora), "
                            f"ma ora risulta assente: la riga è stata sbloccata e ricalcolata."
                        )
                        continue
                    used_teachers[f"{l_h_int}-{sub_slug}"] = True
                    used_teachers[f"{l_h_int}-{sub_name}"] = True
                    l_tag = str(l_row[4]) if len(l_row) > 4 else ""
                    if l_tag == "potenziamento":
                        self.pot_usage[sub_slug] = self.pot_usage.get(sub_slug, 0) + 1
                    elif l_tag == "pagamento":
                        self.pay_usage[sub_slug] = self.pay_usage.get(sub_slug, 0) + 1
                    elif l_tag == "recupero" and sub_slug in recovery_remaining:
                        recovery_remaining[sub_slug] = max(0, recovery_remaining[sub_slug] - 1)
                active_locked[(str(l_cls), l_h_int)] = l_row

        def process_entry(cls, h, cell_data, source, teacher_slug):
            """Processa un singolo slot orario e trova il sostituto appropriato."""
            if teacher_slug in short_leaves and h not in short_leaves[teacher_slug]:
                return

            # Se la riga è bloccata manualmente (da Bozza o modifica utente), la preserva intatta!
            if (cls, int(h)) in active_locked:
                l_row = active_locked[(cls, int(h))]
                self.last_locked_keys.add((cls, int(h)))
                results.append((
                    str(l_row[0]),
                    int(l_row[1]),
                    str(l_row[2]),
                    str(l_row[3]),
                    str(l_row[4]),
                    str(l_row[5]) if len(l_row) > 5 and l_row[5] else teacher_slug,
                ))
                return

            txt = cell_data['text']
            tokens = tokenize_cell(txt)

            if source == 'main':
                if not tokens:
                    return
                t_slug_tokens = [to_slug(x) for x in tokens]
                if teacher_slug not in t_slug_tokens:
                    return

                # Regola del titolare: il primo nome (prima di '(Compr:') è il docente titolare
                if not cell_data.get('blocked'):
                    clean_txt = re.sub(r'[\-\/\.;&,]', ' ', txt.upper())
                    main_part = re.split(r'\(\s*COMPR', clean_txt, maxsplit=1)[0]
                    main_tokens = [w for w in main_part.split() if len(w) > 1 and "COMPR" not in w and not is_subject(w)]
                    if main_tokens:
                        holder = to_slug(main_tokens[0])
                        if holder != teacher_slug and not is_teacher_absent(holder, h):
                            logger.debug(f"{cls} ora {h}: titolare {holder} presente, nessuna sostituzione per {teacher_slug}")
                            return

            res_txt = "CLASSE SCOPERTA"
            tag = "scoperta"
            subs = [t for t in tokens if to_slug(t) != teacher_slug] if source == 'main' else []

            slot_alternatives: List[Tuple[str, str, str]] = []

            # 1. Compresenze interne
            valid_int = []
            for s in subs:
                s_slug = to_slug(s)
                blocked = any(to_slug(b) == s_slug or to_slug(b) in s_slug for b in cell_data.get('blocked', []))
                if not blocked and not is_teacher_absent(s_slug, h):
                    valid_int.append(s)
                    slot_alternatives.append((f"COMPRESENZA: {s}", "compresenza", "Già compresente nella classe"))

            # 2. Compresenza sostegno
            valid_sos = []
            for s_slug, s_data in self.dm.db_sos.items():
                if isinstance(s_data, dict) and day in s_data and h in s_data[day]:
                    sos_cls = s_data[day][h]
                    if classes_match(sos_cls, cls):
                        if not is_teacher_absent(s_slug, h):
                            sos_name = s_data.get('_name', s_slug)
                            valid_sos.append(sos_name)
                            slot_alternatives.append((f"COMPRESENZA SOSTEGNO: {sos_name}", "sostegno", f"Docente di sostegno in {cls}"))

            # 3. Liberati da classe assente
            av_freed = [t for t in freed_teachers.get(h, []) if f"{h}-{to_slug(t)}" not in used_teachers and f"{h}-{t}" not in used_teachers]
            for ft in av_freed:
                slot_alternatives.append((f"DISP. DA CLASSE ASSENTE: {ft}", "disp_class", "Liberato per classe fuori sede"))

            # 4. Disposizione dall'orario personale (D / DISP)
            disps = getattr(self.dm, 'db_disp', {}).get(day, {}).get(h, [])
            valid_disps = []
            for d_t in disps:
                d_slug = to_slug(d_t)
                if not is_teacher_absent(d_slug, h) and f"{h}-{d_slug}" not in used_teachers:
                    valid_disps.append(d_t)
                    slot_alternatives.append((f"DISPOSIZIONE: {d_t}", "disposizione", "Ora di disposizione in orario personale"))

            # 4b. Recupero Permessi Brevi (Art. 16 CCNL — solo ora buca o 1h adiacente all'orario)
            valid_recoveries = []
            for r_slug, r_info in self.recovery_credits.items():
                rem = recovery_remaining.get(r_slug, 0)
                if rem <= 0 or is_teacher_absent(r_slug, h) or f"{h}-{r_slug}" in used_teachers:
                    continue
                if r_slug not in recovery_busy_cache:
                    recovery_busy_cache[r_slug] = self._get_teacher_busy_hours(day, r_slug, cls_matches_absent)
                r_busy = recovery_busy_cache[r_slug]
                # Deve lavorare in quel giorno (non giorno libero) ed essere libero all'ora h
                if not r_busy or h in r_busy:
                    continue
                min_h, max_h = min(r_busy), max(r_busy)
                if min_h < h < max_h:
                    contig_rank = 0
                    slot_reason = "ora buca"
                elif h == min_h - 1:
                    contig_rank = 1
                    slot_reason = "1h prima dell'inizio"
                elif h == max_h + 1:
                    contig_rank = 1
                    slot_reason = "1h dopo la fine"
                else:
                    # Ora scollegata / lontana dall'orario del docente (es. 1ª ora se entra alla 4ª) -> esclusa
                    continue
                valid_recoveries.append((contig_rank, slot_reason, r_slug, r_info))

            valid_recoveries.sort(
                key=lambda item: (
                    item[0],
                    item[3].get("earliest_due", "9999-99-99"),
                    -recovery_remaining.get(item[2], 0),
                    item[3].get("name", item[2]),
                )
            )
            for contig_rank, slot_reason, r_slug, r_info in valid_recoveries:
                r_name = r_info.get("name", r_slug)
                rem = recovery_remaining.get(r_slug, 0)
                due_iso = r_info.get("earliest_due", "")
                due_short = f"{due_iso[8:10]}/{due_iso[5:7]}" if len(due_iso) >= 10 else due_iso
                rec_lbl = f"RECUPERO PERMESSO: {r_name} ({slot_reason}, residuo: {rem}h, scad. {due_short})"
                slot_alternatives.append((rec_lbl, "recupero", f"Recupero permesso ex art. 16 CCNL — {slot_reason} (scad. {due_short})"))

            # 5. Potenziamento
            pots = self.dm.db_pot.get(day, {}).get(h, [])
            valid_pots = []
            for p in pots:
                p_slug = to_slug(p)
                if not is_teacher_absent(p_slug, h) and f"{h}-{p_slug}" not in used_teachers:
                    valid_pots.append(p)
                    u_cnt = self.pot_usage.get(p_slug, 0)
                    slot_alternatives.append((f"POTENZIAMENTO: {p}", "potenziamento", f"Potenziamento (utilizzi: {u_cnt})"))

            # 6. Ore a pagamento
            pays = self.dm.db_pay.get(day, {}).get(h, [])
            valid_pays = []
            for p in pays:
                p_slug = to_slug(p)
                if not is_teacher_absent(p_slug, h) and f"{h}-{p_slug}" not in used_teachers:
                    valid_pays.append(p)
                    u_cnt = self.pay_usage.get(p_slug, 0)
                    slot_alternatives.append((f"PAGAMENTO: {p}", "pagamento", f"Disponibilità a pagamento (utilizzi: {u_cnt})"))

            self.last_alternatives[(cls, h)] = slot_alternatives

            def _assign_recovery():
                _, slot_reason, r_slug, r_info = valid_recoveries[0]
                r_name = r_info.get("name", r_slug)
                rem = recovery_remaining.get(r_slug, 1)
                due_iso = r_info.get("earliest_due", "")
                due_short = f"{due_iso[8:10]}/{due_iso[5:7]}" if len(due_iso) >= 10 else due_iso
                recovery_remaining[r_slug] = max(0, rem - 1)
                used_teachers[f"{h}-{r_slug}"] = True
                return f"RECUPERO PERMESSO: {r_name} ({slot_reason}, residuo: {rem}h, scad. {due_short})", "recupero"

            def _assign_pot():
                sel = min(valid_pots, key=lambda p: self.pot_usage.get(to_slug(p), 0))
                sel_slug = to_slug(sel)
                self.pot_usage[sel_slug] = self.pot_usage.get(sel_slug, 0) + 1
                used_teachers[f"{h}-{sel_slug}"] = True
                logger.debug(f"Potenziamento assegnato: {sel} (uso: {self.pot_usage[sel_slug]})")
                return f"POTENZIAMENTO: {sel}", "potenziamento"

            # Selezione secondo gerarchia (con priorità configurabile per Recupero Permessi)
            if valid_int:
                res_txt = f"COMPRESENZA: {valid_int[0]}"
                if len(valid_int) > 1:
                    res_txt += f" (o {', '.join(valid_int[1:])})"
                tag = "compresenza"
            elif valid_sos:
                res_txt = f"COMPRESENZA SOSTEGNO: {valid_sos[0]}"
                tag = "sostegno"
            elif av_freed:
                sel = av_freed[0]
                sel_slug = to_slug(sel)
                used_teachers[f"{h}-{sel_slug}"] = True
                used_teachers[f"{h}-{sel}"] = True
                res_txt = f"DISP. DA CLASSE ASSENTE: {sel}"
                if len(av_freed) > 1:
                    res_txt += f" (altri: {', '.join(av_freed[1:])})"
                tag = "disp_class"
            elif valid_disps:
                sel_d = valid_disps[0]
                sel_d_slug = to_slug(sel_d)
                used_teachers[f"{h}-{sel_d_slug}"] = True
                res_txt = f"DISPOSIZIONE: {sel_d}"
                if len(valid_disps) > 1:
                    res_txt += f" (altri: {', '.join(valid_disps[1:])})"
                tag = "disposizione"
            elif self.recovery_priority == "before_pot" and valid_recoveries:
                res_txt, tag = _assign_recovery()
            elif valid_pots:
                res_txt, tag = _assign_pot()
            elif self.recovery_priority == "after_pot" and valid_recoveries:
                res_txt, tag = _assign_recovery()
            elif valid_pays:
                sel_pay = min(valid_pays, key=lambda p: self.pay_usage.get(to_slug(p), 0))
                sel_pay_slug = to_slug(sel_pay)
                self.pay_usage[sel_pay_slug] = self.pay_usage.get(sel_pay_slug, 0) + 1
                used_teachers[f"{h}-{sel_pay_slug}"] = True
                others = [p for p in valid_pays if p != sel_pay]
                res_txt = f"PAGAMENTO: {sel_pay}"
                if others:
                    res_txt += f" (altri: {', '.join(others)})"
                tag = "pagamento"

            if source != 'alt':
                alt = self.dm.db_alt.get(day, {}).get(h, {}).get(cls)
                if alt:
                    a_slug = to_slug(alt)
                    if not is_teacher_absent(a_slug, h):
                        alt_note = f"ALTERNATIVA: {alt} (Non avvalentesi)"
                        if tag == "scoperta":
                            res_txt = f"CLASSE SCOPERTA\n{alt_note}"
                            tag = "alternativa"
                        else:
                            res_txt += f"\n{alt_note}"
            else:
                if tag == "scoperta":
                    res_txt = "CLASSE SCOPERTA (Non avvalentesi)"
                else:
                    res_txt += " (Non avvalentesi)"

            results.append((cls, h, txt, res_txt, tag, teacher_slug))

        # Fase 1: orario principale, personale, sostegno
        for teacher_slug in target_teachers_slugs:
            covered_hours = set()
            for cls in self.dm.db_main:
                if day in self.dm.db_main[cls]:
                    for h in range(1, 9):
                        if cls_matches_absent(cls, h):
                            continue
                        if h in self.dm.db_main[cls][day]:
                            cell = self.dm.db_main[cls][day][h]
                            tokens = [to_slug(w) for w in tokenize_cell(cell['text'])]
                            if teacher_slug in tokens:
                                covered_hours.add(h)
                                existing_idx = next((i for i, r in enumerate(results) if r[0] == cls and r[1] == h), None)
                                if existing_idx is not None and not cell.get('blocked'):
                                    prev_r = results[existing_idx]
                                    prev_slugs = str(prev_r[5]).split(',')
                                    if teacher_slug not in prev_slugs:
                                        combined_slugs = f"{prev_r[5]},{teacher_slug}"
                                        results[existing_idx] = (prev_r[0], prev_r[1], prev_r[2], prev_r[3], prev_r[4], combined_slugs)
                                    continue
                                process_entry(cls, h, cell, 'main', teacher_slug)

            if teacher_slug in self.dm.db_pers and day in self.dm.db_pers[teacher_slug]:
                for h_key, cls in self.dm.db_pers[teacher_slug][day].items():
                    if h_key == '_name':
                        continue
                    try:
                        h_int = int(h_key)
                    except (ValueError, TypeError):
                        continue
                    if h_int in covered_hours or cls_matches_absent(cls, h_int):
                        continue
                    covered_hours.add(h_int)
                    existing_idx = next((i for i, r in enumerate(results) if classes_match(r[0], cls) and r[1] == h_int), None)
                    if existing_idx is not None:
                        prev_r = results[existing_idx]
                        prev_slugs = str(prev_r[5]).split(',')
                        if teacher_slug not in prev_slugs:
                            combined_slugs = f"{prev_r[5]},{teacher_slug}"
                            results[existing_idx] = (prev_r[0], prev_r[1], prev_r[2], prev_r[3], prev_r[4], combined_slugs)
                        continue
                    process_entry(cls, h_int, {'text': f'(Da Personale: {teacher_slug})', 'blocked': []}, 'pers', teacher_slug)

        # Fase 2: orario alternativa
        if day in self.dm.db_alt:
            for teacher_slug in target_teachers_slugs:
                for h in range(1, 9):
                    if h in self.dm.db_alt[day]:
                        for cls, alt_teacher in self.dm.db_alt[day][h].items():
                            if to_slug(alt_teacher) == teacher_slug:
                                if cls_matches_absent(cls, h):
                                    continue
                                if teacher_slug in short_leaves and h not in short_leaves[teacher_slug]:
                                    continue
                                if any(classes_match(r[0], cls) and r[1] == h for r in results):
                                    continue
                                rel_note = " (Religione presente)" if (
                                    cls in self.dm.db_main and day in self.dm.db_main[cls] and h in self.dm.db_main[cls][day]
                                ) else ""
                                cell_info = {'text': f'MAT. ALTERNATIVA: {alt_teacher}{rel_note}', 'blocked': []}
                                process_entry(cls, h, cell_info, 'alt', teacher_slug)

        # Fase 3: calcolo proposte di anticipo ora (docenti della stessa classe liberi all'ora scoperta)
        self._compute_advance_hour_proposals(
            day=day,
            results=results,
            is_teacher_absent=is_teacher_absent,
            cls_matches_absent=cls_matches_absent,
            tokenize_cell=tokenize_cell,
            used_teachers=used_teachers,
        )

        logger.info(
            f"Calcolo sostituzioni completato: {len(results)} risultati per {day} "
            f"({len(self.last_advance_proposals)} proposte di anticipo ora)"
        )
        return results

    def _get_teacher_busy_hours(self, day: str, teacher_slug: str, cls_matches_absent) -> Set[int]:
        """Restituisce l'insieme di tutte le ore (1..8) in cui il docente è impegnato in quel giorno."""
        busy: Set[int] = set()
        if not teacher_slug or not day:
            return busy

        # 1. Orario classi principale (db_main)
        for cls in self.dm.db_main:
            if day in self.dm.db_main[cls]:
                for h_val, cell in self.dm.db_main[cls][day].items():
                    try:
                        h_int = int(h_val)
                    except (ValueError, TypeError):
                        continue
                    if cls_matches_absent(cls, h_int):
                        continue
                    clean = re.sub(r'[\-\/\.;&,]', ' ', cell.get('text', '').upper())
                    tokens = [to_slug(w) for w in clean.split() if len(w) > 1 and "COMPR" not in w and not is_subject(w)]
                    if teacher_slug in tokens:
                        busy.add(h_int)

        # 2. Orario personale (db_pers)
        if teacher_slug in self.dm.db_pers and day in self.dm.db_pers[teacher_slug]:
            for h_key, cls in self.dm.db_pers[teacher_slug][day].items():
                if h_key == '_name':
                    continue
                try:
                    h_int = int(h_key)
                except (ValueError, TypeError):
                    continue
                if cls_matches_absent(cls, h_int):
                    continue
                busy.add(h_int)

        # 3. Orario sostegno (db_sos)
        if teacher_slug in self.dm.db_sos and isinstance(self.dm.db_sos[teacher_slug], dict) and day in self.dm.db_sos[teacher_slug]:
            for h_key, cls in self.dm.db_sos[teacher_slug][day].items():
                if h_key == '_name':
                    continue
                try:
                    h_int = int(h_key)
                except (ValueError, TypeError):
                    continue
                if cls_matches_absent(cls, h_int):
                    continue
                busy.add(h_int)

        # 4. Materia alternativa (db_alt)
        if day in self.dm.db_alt:
            for h_val, alt_map in self.dm.db_alt[day].items():
                try:
                    h_int = int(h_val)
                except (ValueError, TypeError):
                    continue
                for cls, alt_t in alt_map.items():
                    if to_slug(alt_t) == teacher_slug and not cls_matches_absent(cls, h_int):
                        busy.add(h_int)

        # 5. Disposizioni orarie (db_disp)
        if hasattr(self.dm, 'db_disp') and day in self.dm.db_disp:
            for h_val, disp_list in self.dm.db_disp[day].items():
                try:
                    h_int = int(h_val)
                except (ValueError, TypeError):
                    continue
                if any(to_slug(d) == teacher_slug for d in disp_list):
                    busy.add(h_int)

        return busy

    def _compute_advance_hour_proposals(
        self,
        day: str,
        results: List[Tuple[Any, ...]],
        is_teacher_absent,
        cls_matches_absent,
        tokenize_cell,
        used_teachers: Dict[str, bool],
    ):
        """
        Individua per ogni ora scoperta/sostituita i docenti della STESSA classe che hanno lezione
        in un'ora successiva (con priorità all'ultima ora della classe per consentire l'uscita
        anticipata) e risultano LIBERI all'ora scoperta (per ora buca o perché iniziano le lezioni dopo).
        """
        proposals: List[Dict[str, Any]] = []
        by_slot: Dict[Tuple[str, int], List[Dict[str, Any]]] = {}
        busy_cache: Dict[str, Set[int]] = {}
        seen_keys: Set[Tuple[str, int, str, int]] = set()

        for r in results:
            cls = str(r[0])
            h = int(r[1])
            sit_txt = str(r[2])
            res_txt = str(r[3])
            tag = str(r[4])

            if cls not in self.dm.db_main or day not in self.dm.db_main[cls]:
                continue

            # Ore attive della classe nel giorno (escluse eventuali ore in cui la classe è assente)
            day_slots = self.dm.db_main[cls][day]
            valid_class_hours = sorted(
                int(hk) for hk in day_slots.keys()
                if str(hk).isdigit() and not cls_matches_absent(cls, int(hk))
            )
            if not valid_class_hours:
                continue

            last_class_hour = max(valid_class_hours)

            # Esamina tutte le ore successive della stessa classe (priorità all'ultima ora)
            for h_later in sorted([x for x in valid_class_hours if x > h], reverse=True):
                cell_later = day_slots.get(h_later)
                if not cell_later:
                    continue
                later_tokens = tokenize_cell(cell_later.get('text', ''))
                if not later_tokens:
                    continue
                # Conta i docenti curricolari (escludendo eventuali docenti di sostegno scritti nella stessa cella)
                curric_tokens = [tk for tk in later_tokens if to_slug(tk) not in self.dm.db_sos]
                is_compresenza = len(curric_tokens) > 1 or bool(cell_later.get('blocked'))

                for t_name in later_tokens:
                    t_slug = to_slug(t_name)
                    if not t_slug:
                        continue
                    dedup_key = (cls, h, t_slug, h_later)
                    if dedup_key in seen_keys:
                        continue

                    is_sostegno_teacher = t_slug in self.dm.db_sos

                    # Il docente non deve essere assente/fuori sede/in permesso né all'ora h né all'ora h_later
                    if is_teacher_absent(t_slug, h) or is_teacher_absent(t_slug, h_later):
                        continue

                    # Non deve essere già impegnato in una sostituzione all'ora h
                    if used_teachers.get(f"{h}-{t_slug}"):
                        continue

                    # Calcola tutte le ore occupate del docente in quel giorno (con cache)
                    if t_slug not in busy_cache:
                        busy_cache[t_slug] = self._get_teacher_busy_hours(day, t_slug, cls_matches_absent)
                    busy_hours = busy_cache[t_slug]

                    # Deve essere completamente LIBERO all'ora h
                    if h in busy_hours:
                        continue

                    # Determina il motivo della disponibilità all'ora h
                    has_earlier = any(bh < h for bh in busy_hours)
                    if has_earlier:
                        availability_type = "ora_buca"
                        reason = "Ora buca (già a scuola)"
                    else:
                        first_busy = min(busy_hours) if busy_hours else h_later
                        availability_type = "entra_dopo"
                        reason = f"Inizia le lezioni alla {first_busy}ª ora"

                    is_last_hour = (h_later == last_class_hour)
                    sos_suffix = " (sostegno presente)" if tag == "sostegno" else ""
                    if is_last_hour and not is_compresenza:
                        effect = f"Anticipa l'ultima ora ({h_later}ª → {h}ª): uscita anticipata{sos_suffix}"
                        suggested_text = f"ANTICIPO ORA: {t_name} (anticipa la {h_later}ª ora — uscita anticipata)"
                    elif is_last_hour:
                        effect = f"Anticipa l'ultima ora ({h_later}ª → {h}ª, in compresenza){sos_suffix}"
                        suggested_text = f"ANTICIPO ORA: {t_name} (anticipa la {h_later}ª ora)"
                    else:
                        effect = f"Spostamento interno ({h_later}ª → {h}ª){sos_suffix}"
                        suggested_text = f"ANTICIPO ORA: {t_name} (anticipa la {h_later}ª ora)"

                    # Priorità: 1) curricolare prima di sostegno, 2) scoperta/pagamento/solo sostegno, 3) ultima ora, 4) singolo, 5) ora buca
                    tag_rank = {"scoperta": 0, "pagamento": 1, "sostegno": 2}.get(tag, 3)
                    priority_score = (
                        1 if is_sostegno_teacher else 0,
                        tag_rank,
                        0 if is_last_hour else 1,
                        0 if not is_compresenza else 1,
                        0 if availability_type == "ora_buca" else 1,
                        -h_later,
                        cls,
                        h,
                    )

                    prop = {
                        "class": cls,
                        "hour": h,
                        "situation": sit_txt,
                        "current_tag": tag,
                        "current_sub": res_txt,
                        "teacher": t_name,
                        "teacher_slug": t_slug,
                        "is_sostegno": is_sostegno_teacher,
                        "from_hour": h_later,
                        "is_last_hour": is_last_hour,
                        "is_compresenza": is_compresenza,
                        "availability_type": availability_type,
                        "reason": reason,
                        "effect": effect,
                        "suggested_text": suggested_text,
                        "priority_score": priority_score,
                    }
                    seen_keys.add(dedup_key)
                    proposals.append(prop)
                    by_slot.setdefault((cls, h), []).append(prop)

        proposals.sort(key=lambda p: p["priority_score"])
        for slot_key in by_slot:
            by_slot[slot_key].sort(key=lambda p: p["priority_score"])

        self.last_advance_proposals = proposals
        self.last_advance_by_slot = by_slot

    def count_teacher_scheduled_hours(
        self,
        day: str,
        teacher_slug: str,
        absent_classes_slugs: Union[List[str], Dict[str, Optional[Collection[int]]]] = None,
        only_hours: Optional[Collection[int]] = None,
    ) -> int:
        """
        Conta le ore di lezione effettive di un docente nel giorno indicato (per le statistiche assenze),
        senza impegnare risorse di sostituzione. Usato per i docenti assenti esclusi dal FILTRO DOCENTE
        (es. docenti in malattia coperti da supplente esterno).
        """
        if not teacher_slug or not day:
            return 0

        absent_map: Dict[str, Optional[Set[int]]] = {}
        if isinstance(absent_classes_slugs, dict):
            for a_cls, hrs in absent_classes_slugs.items():
                if a_cls:
                    absent_map[normalize_class(str(a_cls))] = {int(x) for x in hrs} if hrs else None
        elif absent_classes_slugs:
            for a_cls in absent_classes_slugs:
                if a_cls:
                    absent_map[normalize_class(str(a_cls))] = None

        def cls_is_absent(c_name: str, h_int: int) -> bool:
            if not c_name or not absent_map:
                return False
            for a_cls, hrs in absent_map.items():
                if a_cls and classes_match(c_name, a_cls):
                    if hrs is None or h_int in hrs:
                        return True
            return False

        only_set = {int(x) for x in only_hours} if only_hours is not None else None
        hours_found: Set[int] = set()

        # 1. Orario classi principale (db_main)
        for cls in self.dm.db_main:
            if day in self.dm.db_main[cls]:
                for h_val, cell in self.dm.db_main[cls][day].items():
                    try:
                        h_int = int(h_val)
                    except (ValueError, TypeError):
                        continue
                    if only_set is not None and h_int not in only_set:
                        continue
                    if cls_is_absent(cls, h_int):
                        continue
                    clean = re.sub(r'[\-\/\.;&,]', ' ', cell.get('text', '').upper())
                    tokens = [to_slug(w) for w in clean.split() if len(w) > 1 and "COMPR" not in w and not is_subject(w)]
                    if teacher_slug in tokens:
                        hours_found.add(h_int)

        # 2. Orario personale (db_pers)
        if teacher_slug in self.dm.db_pers and day in self.dm.db_pers[teacher_slug]:
            for h_key, cls in self.dm.db_pers[teacher_slug][day].items():
                if h_key == '_name':
                    continue
                try:
                    h_int = int(h_key)
                except (ValueError, TypeError):
                    continue
                if only_set is not None and h_int not in only_set:
                    continue
                if cls_is_absent(cls, h_int):
                    continue
                hours_found.add(h_int)

        # 3. Orario sostegno (db_sos)
        if teacher_slug in self.dm.db_sos and isinstance(self.dm.db_sos[teacher_slug], dict) and day in self.dm.db_sos[teacher_slug]:
            for h_key, cls in self.dm.db_sos[teacher_slug][day].items():
                if h_key == '_name':
                    continue
                try:
                    h_int = int(h_key)
                except (ValueError, TypeError):
                    continue
                if only_set is not None and h_int not in only_set:
                    continue
                if cls_is_absent(cls, h_int):
                    continue
                hours_found.add(h_int)

        # 4. Materia alternativa (db_alt)
        if day in self.dm.db_alt:
            for h_val, alt_map in self.dm.db_alt[day].items():
                try:
                    h_int = int(h_val)
                except (ValueError, TypeError):
                    continue
                if only_set is not None and h_int not in only_set:
                    continue
                for cls, alt_t in alt_map.items():
                    if to_slug(alt_t) == teacher_slug and not cls_is_absent(cls, h_int):
                        hours_found.add(h_int)

        return len(hours_found)
