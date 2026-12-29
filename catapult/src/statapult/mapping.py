"""Zuordnung von Versuchsplan-Spalten zu Simulator-Faktoren.

Unterstuetzt die Header-Formate des DMAIC-Notebooks (helper.py):
natuerliche Spalten wie "Abzugswinkel (Grad)" und kodierte Spalten wie
"Abzugswinkel (Grad)_coded" oder "Abzugswinkel (kodiert)".

Regeln:
- Namensvergleich ist EXAKT (normalisiert), kein Substring-Matching --
  verhindert Fehlzuordnungen wie "winkel" in "Abzugswinkel".
- Natuerliche Spalten haben Vorrang; kodierte Spalten dienen nur als
  Fallback und werden vom Aufrufer via Factor.natural() umgerechnet.
- Nicht zuordenbare Spalten und Faktoren ohne Spalte werden als Warnung
  gemeldet, statt still ignoriert zu werden.
"""

from __future__ import annotations

import warnings
from typing import Dict, Tuple

from .factors import ALL_FACTORS

# Spalten, die in Versuchsplaenen ueblich sind, aber keine Faktoren
# bezeichnen -- fuer diese wird keine Warnung ausgegeben.
_IGNORED_TOKENS = (
    "ergebnis", "wurfweite", "weite", "versuch", "nr", "reihenfolge",
    "standard", "run", "block", "wiederholung", "centerpoint", "cp",
    "notiz", "bemerkung", "kommentar", "datum", "wurf", "messung",
    "operator", "person", "typ",
)

_CODED_TOKENS = ("kodiert", "coded")


def _normalize(text: str) -> str:
    return str(text).strip().lower().replace("-", "_").replace(" ", "_")


def _split_header(header: str) -> Tuple[str, bool]:
    """Zerlegt einen Spaltenkopf in (Namensteil, ist_kodiert)."""
    h = str(header).strip()
    h_lower = h.lower()
    is_coded = any(tok in h_lower for tok in _CODED_TOKENS)

    # Suffixe wie "_coded" / "_kodiert" entfernen
    for suffix in ("_coded", "_kodiert"):
        if h_lower.endswith(suffix):
            h = h[: -len(suffix)]
            break

    # Einheiten-/Kodiert-Klammern entfernen: "Name (Grad)" -> "Name"
    name_part = h.split("(")[0].strip()
    return name_part, is_coded


def _match_factor(name_part: str):
    """Findet den Faktor-Key zu einem Namensteil -- exakt, kein Substring."""
    normalized = _normalize(name_part)
    for key, factor in ALL_FACTORS.items():
        if normalized == key or normalized == _normalize(factor.name):
            return key
    return None


def resolve_factor_columns(columns) -> Dict[str, Tuple[str, bool]]:
    """Mappt Spaltennamen auf Faktoren.

    Parameters
    ----------
    columns : iterable of str
        Spaltenkoepfe eines Versuchsplans.

    Returns
    -------
    dict
        {spaltenname: (faktor_key, ist_kodiert)} -- pro Faktor genau eine
        Spalte; natuerliche Werte haben Vorrang vor kodierten.
    """
    natural_cols: Dict[str, str] = {}   # key -> Spaltenname
    coded_cols: Dict[str, str] = {}
    unmapped = []

    for col in columns:
        name_part, is_coded = _split_header(col)
        key = _match_factor(name_part)
        if key is None:
            norm = _normalize(name_part)
            if not any(tok in norm for tok in _IGNORED_TOKENS):
                unmapped.append(str(col))
            continue
        target = coded_cols if is_coded else natural_cols
        if key in target:
            warnings.warn(
                f"Mehrere Spalten fuer Faktor '{key}' "
                f"({target[key]!r} und {col!r}) -- verwende {target[key]!r}.",
                stacklevel=3,
            )
            continue
        target[key] = col

    result: Dict[str, Tuple[str, bool]] = {}
    for key in ALL_FACTORS:
        if key in natural_cols:
            result[natural_cols[key]] = (key, False)
        elif key in coded_cols:
            result[coded_cols[key]] = (key, True)

    if unmapped:
        warnings.warn(
            "Spalten ohne Faktor-Zuordnung (werden ignoriert): "
            + ", ".join(repr(c) for c in unmapped),
            stacklevel=3,
        )

    # Hinweis: Faktoren ohne Spalte sind KEIN Warnfall -- Plaene nutzen
    # ueblicherweise bewusst nur eine Teilmenge der Faktoren; fuer die
    # uebrigen gelten die Defaults.

    return result


def settings_from_row(row: Dict, col_map: Dict[str, Tuple[str, bool]]) -> Dict[str, float]:
    """Baut ein Settings-Dict aus einer Plan-Zeile.

    Kodierte Werte werden via Factor.natural() in natuerliche Werte
    umgerechnet.
    """
    settings: Dict[str, float] = {}
    for col, (key, is_coded) in col_map.items():
        if col not in row:
            continue
        val = row[col]
        if val is None or isinstance(val, str):
            continue
        val = float(val)
        settings[key] = ALL_FACTORS[key].natural(val) if is_coded else val
    return settings
