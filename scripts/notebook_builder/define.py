"""DMAIC phase DEFINE: cells 5..16 of the notebook."""
from __future__ import annotations

from .cells import code, colab_code, factor_def_cell, md, phase_export_cell

# Faktor-Definitionen: einfach editieren. Werden als 5 gleichartige Zellen
# emittiert (3 Pflicht + 2 optional). Diese Definition ist bewusst früh in
# DEFINE, damit Min/Max-Vermessung und die Projektbeschreibung schon auf die
# benannten Faktoren zugreifen können.
FACTOR_DEFAULTS = [
    # Klassisches Six-Sigma-Katapult, Stufen wie im KONZEPT; fest bleiben Stopp 3 und Becher 6.
    dict(n=1, name="Abzugswinkel",  unit="Grad", low=160.0, high=180.0),
    dict(n=2, name="Turmposition",  unit="Pos.", low=2.0,   high=4.0),
    dict(n=3, name="Hakenposition", unit="Pos.", low=2.0,   high=4.0),
    dict(n=4, optional=True,
         optional_hint="optional – leer lassen wenn nur 3 Faktoren",
         no_factor_msg="Kein 4. Faktor definiert (3-Faktor-Design)"),
    dict(n=5, optional=True,
         optional_hint="optional – leer lassen wenn nur 3–4 Faktoren",
         no_factor_msg="Kein 5. Faktor definiert"),
]

_DEFINE_05_TITLE_PROJEKT_EINRICHTEN = r"""modus = "Neues Projekt" #@param ["Neues Projekt", "Fortschritt laden"]
gruppenname = "Gruppe A" #@param {type:"string"}
gruppennummer = 1 #@param {type:"integer"}
zielweite = 300.0 #@param {type:"number"}
toleranz = 15 #@param {type:"number"}
speicherstand_nr = 0 #@param {type:"integer"}

if modus == "Fortschritt laden":
    _staende = helper.finde_speicherstaende()
    if not _staende:
        print("❌ Keine Speicherstände im Google Drive gefunden.")
        print("   Wechsle zu 'Neues Projekt' um ein neues Projekt zu starten.")
    elif speicherstand_nr == 0:
        helper.zeige_speicherstand_auswahl(_staende)
        print("\n👆 Trage die gewünschte Nr. bei 'speicherstand_nr' ein und führe diese Zelle erneut aus.")
    else:
        if speicherstand_nr > len(_staende):
            print(f"❌ Nr. {speicherstand_nr} existiert nicht (max. {len(_staende)}).")
        else:
            _s = _staende[speicherstand_nr - 1]
            projekt = helper.lade_fortschritt(_s["gruppenname"], _s["gruppennummer"])
            if projekt is not None:
                helper.zeige_restore_zusammenfassung(projekt)
            else:
                print("❌ Laden fehlgeschlagen.")
else:
    # Neues Projekt oder auto-detect existierenden Speicherstand
    _restored = helper.lade_fortschritt(gruppenname, gruppennummer)
    if _restored is not None:
        projekt = _restored
        helper.zeige_restore_zusammenfassung(projekt)
    else:
        projekt = helper.init_projekt(gruppenname, gruppennummer,
                                      zielweite=zielweite, toleranz=toleranz)
        helper.speichere_fortschritt(projekt)
        print(f"✅ Neues Projekt initialisiert!")
        print(f"   Gruppe: {projekt.gruppenname} (Nr. {projekt.gruppennummer})")
        print(f"   Zielweite: {projekt.zielweite:.0f} cm ± {projekt.toleranz:.0f} cm")
        print(f"   (Zielweite könnt ihr nach der Katapult-Vermessung unten noch anpassen.)")
"""

_DEFINE_06_X = r"""---
# Phase 1: DEFINE

## Was ist das Problem? Wie schlecht ist es?

In der Define-Phase beschreibt ihr zunächst euer Katapult, vermesst dessen Reichweite und legt dann die **Zielweite** fest, die ihr reproduzierbar treffen wollt."""

_DEFINE_06A_FAKTOREN_INTRO = r"""## Schritt 1 – Faktoren definieren

Euer Katapult hat fünf **Einstellungen**: Abzugswinkel, Stopp-, Turm-, Haken- und Becherposition. Wählt mindestens drei als Faktoren, darunter den Abzugswinkel. Die übrigen bleiben fest. Tragt Name, Einheit und die beiden geplanten Stufen (Low/High) ein. Diese Faktoren werden gleich für die Min/Max-Vermessung und später in ANALYZE für den Versuchsplan verwendet.

> **Stetig vs. zweistufig:** Lässt sich die Mitte zwischen Low und High einstellen (Abzugswinkel, oder Turm 2 und 4 mit Mitte 3), `centerpoint` auf `True` lassen. Bei benachbarten Bohrungen (z.B. Stopp 2 und 3) auf `False`."""

_DEFINE_06B_FAKTOREN_UEBERNEHMEN = r"""_faktoren_neu = [faktor1, faktor2, faktor3]
try:
    if faktor4 and faktor4.get("name"):
        _faktoren_neu.append(faktor4)
except NameError:
    pass
try:
    if faktor5 and faktor5.get("name"):
        _faktoren_neu.append(faktor5)
except NameError:
    pass

for f in _faktoren_neu:
    if f["low"] == f["high"]:
        print(f"❌ Faktor '{f['name']}': Low und High sind identisch ({f['low']}). Bitte unterschiedliche Stufen wählen!")
    elif f["low"] > f["high"]:
        f["low"], f["high"] = f["high"], f["low"]
        print(f"⚠️ Faktor '{f['name']}': Low und High vertauscht – automatisch korrigiert.")

projekt.faktoren = _faktoren_neu
print(f"✅ {len(projekt.faktoren)} Faktoren übernommen:")
for f in projekt.faktoren:
    print(f"   • {f['name']} [{f['low']} – {f['high']} {f['einheit']}]")
helper.speichere_fortschritt(projekt)
"""

_DEFINE_MESSVORSCHRIFT = r"""## Messvorschrift (verbindlich für alle Würfe)

**Wurfweite** = horizontale Distanz vom Abschusspunkt (vorderste Kante des Katapults) bis zur **ersten Bodenkontaktstelle** des Balls. Die **Streuung** wird als Spannweite (größte minus kleinste Weite) über 3 Würfe bei unveränderter Einstellung gemessen. Diese Definition gilt identisch für die PM-Abnahme und alle QM-Versuche.

So messt ihr in der Praxis:

1. Erste Bodenkontaktstelle **sofort markieren** (Kreppband) – nicht den Liegepunkt nach dem Ausrollen!
2. Mit dem Maßband von der vordersten Katapultkante bis zur Markierung messen, Wert notieren, dann erst die Markierung entfernen.
3. Bei unveränderter Einstellung gilt die Anforderung aus dem Projektsteckbrief: Spannweite über 3 Würfe **kleiner/gleich 50 cm** (sonst zuerst die Reproduzierbarkeit des Katapults verbessern).

> 📋 Quelle: Projektsteckbrief Katapult, Abschnitt „Messvorschrift Wurfweite". Diese Zelle ist die fachliche Referenz – alle Messungen in diesem Notebook (Vermessung, MSA, Baseline, DoE, Konfirmation) folgen ihr."""

_DEFINE_06C_VERMESSUNG_INTRO = r"""## Schritt 2 – Katapult vermessen

Ermittelt die **Reichweiten-Spanne** eures Katapults:

1. Stellt alle Faktoren so ein, dass ihr die **kürzeste** Wurfweite erwartet. Werft 3× (Messung nach der Messvorschrift oben) und tragt die Werte unten ein.
2. Stellt alle Faktoren so ein, dass ihr die **längste** Wurfweite erwartet. Werft 3× und tragt ein.
3. Die tatsächlich eingestellten Werte pro Faktor werden ebenfalls dokumentiert – vorbelegt sind Low (Min) bzw. High (Max) eurer Faktordefinition.

> So erhaltet ihr einen realistischen Bereich, in dem ihr gleich die Zielweite festlegt, und eine reproduzierbare Katapult-Beschreibung."""

_DEFINE_06D_VERMESSUNG_MIN = r'''# Einstellungen bei Min-Konfiguration (pro Faktor)
# Trage hier die tatsächlich eingestellten Werte ein. Wenn du 0 stehen lässt,
# wird der Low-Wert aus der Faktor-Definition übernommen.
min_val_1 = 0.0 #@param {type:"number"}
min_val_2 = 0.0 #@param {type:"number"}
min_val_3 = 0.0 #@param {type:"number"}
min_val_4 = 0.0 #@param {type:"number"}
min_val_5 = 0.0 #@param {type:"number"}

# Drei Würfe bei Min-Konfiguration
min_wurf_1 = 0.0 #@param {type:"number"}
min_wurf_2 = 0.0 #@param {type:"number"}
min_wurf_3 = 0.0 #@param {type:"number"}

_min_vals_raw = [min_val_1, min_val_2, min_val_3, min_val_4, min_val_5]
_min_einst = {}
for i, f in enumerate(projekt.faktoren):
    _min_einst[f["name"]] = _min_vals_raw[i] if _min_vals_raw[i] != 0.0 else f["low"]
_min_wuerfe = [min_wurf_1, min_wurf_2, min_wurf_3]

if any(w > 0 for w in _min_wuerfe):
    helper.speichere_vermessung(
        projekt,
        min_wuerfe=_min_wuerfe,
        max_wuerfe=[],
        min_einstellung=_min_einst,
        max_einstellung={},
    )
    print(f"✅ Min-Konfiguration gespeichert (μ={float(np.mean(projekt.vermessung_min_wuerfe)):.1f} cm).")
elif len(projekt.vermessung_min_wuerfe) > 0:
    print(f"ℹ️ Min-Würfe aus gespeichertem Fortschritt: μ={float(np.mean(projekt.vermessung_min_wuerfe)):.1f} cm.")
else:
    print("⚠️ Bitte mindestens einen Min-Wurf eingeben (Wert > 0).")
'''

_DEFINE_06E_VERMESSUNG_MAX = r'''# Einstellungen bei Max-Konfiguration (pro Faktor)
# Trage hier die tatsächlich eingestellten Werte ein. Wenn du 0 stehen lässt,
# wird der High-Wert aus der Faktor-Definition übernommen.
max_val_1 = 0.0 #@param {type:"number"}
max_val_2 = 0.0 #@param {type:"number"}
max_val_3 = 0.0 #@param {type:"number"}
max_val_4 = 0.0 #@param {type:"number"}
max_val_5 = 0.0 #@param {type:"number"}

# Drei Würfe bei Max-Konfiguration
max_wurf_1 = 0.0 #@param {type:"number"}
max_wurf_2 = 0.0 #@param {type:"number"}
max_wurf_3 = 0.0 #@param {type:"number"}

beschreibung = "" #@param {type:"string"}

_max_vals_raw = [max_val_1, max_val_2, max_val_3, max_val_4, max_val_5]
_max_einst = {}
for i, f in enumerate(projekt.faktoren):
    _max_einst[f["name"]] = _max_vals_raw[i] if _max_vals_raw[i] != 0.0 else f["high"]
_max_wuerfe = [max_wurf_1, max_wurf_2, max_wurf_3]

if any(w > 0 for w in _max_wuerfe):
    helper.speichere_vermessung(
        projekt,
        min_wuerfe=[],
        max_wuerfe=_max_wuerfe,
        min_einstellung={},
        max_einstellung=_max_einst,
        beschreibung=beschreibung,
    )
    print(f"✅ Max-Konfiguration gespeichert (μ={float(np.mean(projekt.vermessung_max_wuerfe)):.1f} cm).")
elif len(projekt.vermessung_max_wuerfe) > 0:
    print(f"ℹ️ Max-Würfe aus gespeichertem Fortschritt: μ={float(np.mean(projekt.vermessung_max_wuerfe)):.1f} cm.")
else:
    print("⚠️ Bitte mindestens einen Max-Wurf eingeben (Wert > 0).")
'''

_DEFINE_06F_VERMESSUNG_ANZEIGE = r"""helper.zeige_vermessung(projekt)"""

_DEFINE_06G_ZIELWEITE_ANPASSEN = r"""## Schritt 3 – Zielweite festlegen

Eure Zielweite ist aktuell **300 cm** (Default aus der Projekt-Einrichtung). Passt den Wert an, wenn euer Katapult die 300 cm nicht stabil erreicht oder ihr eine andere Herausforderung wählen wollt. Die Toleranz (siehe oben) definiert zusammen mit der Zielweite die **Testgrenzen** (LSL/USL), auf die wir in der CONTROL-Phase (Cpk) zurückkommen."""

_DEFINE_06H_ZIELWEITE_SET = r"""neue_zielweite = 300.0 #@param {type:"number"}
helper.setze_zielweite(projekt, neue_zielweite)
"""

_DEFINE_07_TITLE_EURE_ZIELWEITE = r"""print(f"{'='*50}")
print(f"  EURE AUFGABE")
print(f"  Zielweite:  {projekt.zielweite:.0f} cm")
print(f"  Toleranz:   ±{projekt.toleranz:.0f} cm")
print(f"  Zielband:   [{projekt.zielweite - projekt.toleranz:.0f}, {projekt.zielweite + projekt.toleranz:.0f}] cm")
print(f"{'='*50}")
print(f"\nFindet per OFAT-Annäherung eine Einstellung nahe der Zielweite")
print(f"und macht dann 5 Testwürfe, um die Streuung (CV) zu bewerten.")"""

_DEFINE_07B_OFAT_ANLEITUNG = r"""## Schritt 4 – Initiale Einstellung finden (OFAT)

Bevor ihr Testwürfe macht, **sucht** ihr am Katapult eine Einstellung, mit der ihr der Zielweite schon nahe kommt. Geht dabei nach **One-Factor-At-A-Time (OFAT)** vor:

1. Startet bei einer mittleren Einstellung (z.B. jeweils zwischen Low und High eurer Faktor-Definition)
2. Macht einen Probewurf und vergleicht mit der Zielweite
3. **Ändert pro Iteration nur einen Faktor** und werft erneut
4. Wiederholt, bis ihr mit einem Wurf nahe an der Zielweite liegt
5. Tragt die gefundene Einstellung unten ein – sie gilt für die 5 Testwürfe und später die Baseline

> 💡 **Warum nur ein Faktor pro Iteration?** Dann könnt ihr eindeutig sehen, wie sich *dieser* Faktor auswirkt. Wechselwirkungen zwischen Faktoren findet später das DoE in ANALYZE — hier geht es um ein erstes Gefühl."""

_DEFINE_07C_INITIALE_EINSTELLUNG = r"""# Tragt die durch OFAT gefundene Einstellung ein.
# Felder für nicht genutzte Faktoren bleiben auf 0.
init_val_1 = 0.0 #@param {type:"number"}
init_val_2 = 0.0 #@param {type:"number"}
init_val_3 = 0.0 #@param {type:"number"}
init_val_4 = 0.0 #@param {type:"number"}
init_val_5 = 0.0 #@param {type:"number"}

_init_vals_raw = [init_val_1, init_val_2, init_val_3, init_val_4, init_val_5]
_init_einst = {f["name"]: _init_vals_raw[i] for i, f in enumerate(projekt.faktoren)}

if any(v != 0.0 for v in _init_einst.values()):
    helper.setze_initiale_einstellung(projekt, _init_einst)
elif projekt.initiale_einstellung:
    print("ℹ️ Initiale Einstellung aus gespeichertem Fortschritt:")
    for name, val in projekt.initiale_einstellung.items():
        einheit = next((f["einheit"] for f in projekt.faktoren if f["name"] == name), "")
        print(f"   • {name}: {val} {einheit}")
else:
    print("⚠️ Bitte die gefundenen Einstellungswerte eintragen.")
"""

_DEFINE_08_TESTW_RFE_DURCHF_HREN = r"""## Schritt 5 – Testwürfe (CV bei initialer Einstellung)

1. Behaltet die eben dokumentierte **initiale Einstellung** bei
2. Macht **5 Würfe** und messt die Wurfweite
3. Tragt die Werte unten ein

> ⚠️ Noch keine Optimierung – es geht hier um die Reproduzierbarkeit eurer Ausgangseinstellung (CV)."""

_DEFINE_09_TITLE_TESTW_RFE_EINGEBEN = r"""wurf_1 = 0.0 #@param {type:"number"}
wurf_2 = 0.0 #@param {type:"number"}
wurf_3 = 0.0 #@param {type:"number"}
wurf_4 = 0.0 #@param {type:"number"}
wurf_5 = 0.0 #@param {type:"number"}

wuerfe = np.array([wurf_1, wurf_2, wurf_3, wurf_4, wurf_5])
wuerfe = wuerfe[wuerfe > 0]  # Nullen entfernen

if len(wuerfe) > 0:
    projekt.testwuerfe = wuerfe
    print(f"✅ {len(wuerfe)} Testwürfe eingetragen: {wuerfe}")
    helper.speichere_fortschritt(projekt)
elif len(projekt.testwuerfe) > 0:
    print(f"ℹ️ {len(projekt.testwuerfe)} Testwürfe aus gespeichertem Fortschritt geladen.")
else:
    print("⚠️ Bitte mindestens einen Testwurf eingeben!")
"""

_DEFINE_10_TITLE_TESTWURF_AUSWERTUNG = r"""helper.zeige_testwurf_ergebnis(projekt)"""

_DEFINE_12_PROJEKTCHARTER = r"""### Projektcharter

Die Projektcharter dokumentiert euer Qualitätsverbesserungsprojekt. Sie ist das zentrale Dokument der Define-Phase.

> 📋 **Für den Bericht:** Die Projektcharter gehört vollständig in euren Bericht!"""

_DEFINE_13_TITLE_PROJEKTCHARTER_AUSF_LLEN = r"""problemstellung = "z.B. Katapult trifft die Zielweite nicht reproduzierbar" #@param {type:"string"}
projektziel = "z.B. Wurfweite 300 cm ± 15 cm mit Cpk > 1.0" #@param {type:"string"}
scope = "z.B. Optimierung der Faktoreinstellungen, nicht der Konstruktion" #@param {type:"string"}
projektleiter = "" #@param {type:"string"}
protokollant = "" #@param {type:"string"}
versuchsdurchfuehrende = "" #@param {type:"string"}
datum = "" #@param {type:"string"}

projekt.charter = {
    "Gruppenname": projekt.gruppenname,
    "Zielweite": f"{projekt.zielweite:.0f} cm ± {projekt.toleranz:.0f} cm",
    "Problemstellung": problemstellung,
    "Projektziel": projektziel,
    "Scope": scope,
    "Projektleiter/in": projektleiter,
    "Protokollant/in": protokollant,
    "Versuchsdurchführende": versuchsdurchfuehrende,
    "Datum": datum,
}

display(HTML(helper.formatiere_charter(projekt)))
helper.speichere_fortschritt(projekt)
"""

_DEFINE_14_DIV_STYLE_PADDING_10PX_BORDER = r"""<div style="padding:10px; border-left:4px solid #2563EB; background:#DBEAFE; border-radius:4px;">
📋 <strong>Für den Bericht:</strong> Die Projektcharter und die Zielscheibe der Testwürfe gehören in die Define-Phase eures Berichts. Exportiert die Grafiken am Ende des Tages.
</div>"""

_DEFINE_15_DETAILS_STYLE_MARGIN_10PX_0_PA = r"""<details style="margin:10px 0; padding:8px; background:#F9FAFB; border:1px solid #E5E7EB; border-radius:6px;">
<summary style="cursor:pointer; font-weight:bold; color:#2563EB;">
🔍 Für Neugierige: Was ist der Variationskoeffizient (CV)?
</summary>
<div style="margin-top:8px; padding:8px; font-size:0.95em;">

Der **Variationskoeffizient** (CV) setzt die Standardabweichung ins Verhältnis zum Mittelwert:

$$CV = \frac{\sigma}{\bar{x}} \times 100\%$$

Er ist ein **dimensionsloser** Streuungsmaß – damit kann man die Streuung verschiedener Prozesse vergleichen, unabhängig von der absoluten Größe.

**Interpretation für Katapulte:**
- CV < 15%: Katapult ist reproduzierbar
- CV 15-30%: Grenzwertig
- CV > 30%: Grundlegendes Problem mit der Reproduzierbarkeit
</div>
</details>"""


def cells():
    return [
        colab_code("📝 Projekt einrichten", _DEFINE_05_TITLE_PROJEKT_EINRICHTEN),
        md(_DEFINE_06_X),
        md(_DEFINE_06A_FAKTOREN_INTRO),
        *[factor_def_cell(**kw) for kw in FACTOR_DEFAULTS],
        colab_code("📋 Faktoren übernehmen", _DEFINE_06B_FAKTOREN_UEBERNEHMEN),
        md(_DEFINE_MESSVORSCHRIFT),
        md(_DEFINE_06C_VERMESSUNG_INTRO),
        colab_code("🎯 Min-Konfiguration eintragen", _DEFINE_06D_VERMESSUNG_MIN),
        colab_code("🎯 Max-Konfiguration eintragen", _DEFINE_06E_VERMESSUNG_MAX),
        colab_code("📊 Vermessung anzeigen", _DEFINE_06F_VERMESSUNG_ANZEIGE),
        md(_DEFINE_06G_ZIELWEITE_ANPASSEN),
        colab_code("🎯 Zielweite anpassen (optional)", _DEFINE_06H_ZIELWEITE_SET),
        colab_code("🎯 Eure Zielweite", _DEFINE_07_TITLE_EURE_ZIELWEITE),
        md(_DEFINE_07B_OFAT_ANLEITUNG),
        colab_code("📝 Initiale Einstellung eintragen", _DEFINE_07C_INITIALE_EINSTELLUNG),
        md(_DEFINE_08_TESTW_RFE_DURCHF_HREN),
        md(_DEFINE_15_DETAILS_STYLE_MARGIN_10PX_0_PA),
        colab_code("📝 Testwürfe eingeben", _DEFINE_09_TITLE_TESTW_RFE_EINGEBEN),
        colab_code("📊 Testwurf-Auswertung", _DEFINE_10_TITLE_TESTWURF_AUSWERTUNG),
        md(_DEFINE_12_PROJEKTCHARTER),
        colab_code("📝 Projektcharter ausfüllen", _DEFINE_13_TITLE_PROJEKTCHARTER_AUSF_LLEN),
        md(_DEFINE_14_DIV_STYLE_PADDING_10PX_BORDER),
        phase_export_cell("DEFINE"),
    ]
