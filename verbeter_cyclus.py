"""Beoordeel en verbeter ieder dossier automatisch in rondes.

Per dossier:
  ronde 0: LLM-checks op het dossier zoals het is gegenereerd;
  ronde 1: fails verbeteren -> _v1, daarna LLM-checks op _v1.

Standaard is dat één verbeterronde. Met --max-rondes kun je er meer kiezen
(bijvoorbeeld 3: dan zo nodig _v2 en _v3, telkens gevolgd door LLM-checks).

Een dossier stopt eerder als er geen fails meer zijn, of als het model in een
ronde niets meer kon aanpassen (alleen fails die niet op te lossen zijn).

Dit script gebruikt llm_checks.py en verbeter_dossiers.py; die moeten in
dezelfde map staan, net als precies één Checklist*.xlsx. Bestaat er al een
LLM-resultaat voor de huidige versie van een dossier, dan wordt dat gebruikt
en niet opnieuw betaald.

Gebruik (alle dossiers in de map van dit script):

    python verbeter_cyclus.py

Opties:

    --record pad/naar/dossier.xlsx   alleen dit dossier (mag vaker)
    --max-rondes 1                   maximaal aantal verbeterrondes (standaard 1)
    --gelijktijdig 3                 aantal dossiers tegelijk

Uitvoer, naast de versies, LLM-resultaten en verbeterlogs per ronde:
- verbetercyclus_overzicht_<tijdstip>.xlsx: per dossier en per ronde het
  aantal Pass, Fail en Missing;
- llm_checks_overzicht_ronde0_<tijdstip>.xlsx en
  llm_checks_overzicht_eind_<tijdstip>.xlsx: per criterium de uitkomst in
  ieder dossier, voor en na het verbeteren.
"""

from __future__ import annotations

import argparse
import sys
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from getpass import getpass
from pathlib import Path

from openpyxl import Workbook, load_workbook

MAP_SCRIPT = Path(__file__).resolve().parent
sys.path.insert(0, str(MAP_SCRIPT))

import llm_checks  # noqa: E402
import verbeter_dossiers as verbeter  # noqa: E402


def lees_llm_resultaat(pad: Path) -> dict[str, llm_checks.Oordeel]:
    """Lees een bestaand llm_checks-resultaat terug als oordelen per criterium."""
    blad = load_workbook(pad, data_only=True)["Resultaten"]
    kop = [llm_checks.tekst(c.value) for c in blad[1]]
    k = {naam: kop.index(naam) for naam in ("Nr", "Uitkomst", "Toelichting", "NHG-aanbeveling")}
    oordelen = {}
    for rij in blad.iter_rows(min_row=2, values_only=True):
        uitkomst = llm_checks.tekst(rij[k["Uitkomst"]])
        if uitkomst in ("Pass", "Fail", "Missing"):
            oordelen[llm_checks.tekst(rij[k["Nr"]])] = llm_checks.Oordeel(
                uitkomst=uitkomst,
                toelichting=llm_checks.tekst(rij[k["Toelichting"]]),
                nhg_aanbeveling=llm_checks.tekst(rij[k["NHG-aanbeveling"]]),
            )
    return oordelen


def cyclus(client, dossierpad: Path, checklistpad, criteria, regels, aanroepen, max_rondes: int) -> dict:
    basis, _ = verbeter.splits_versie(dossierpad)
    label = basis.removeprefix("synthetisch_epd_")
    rondes = []
    eerste = laatste = None
    pad = dossierpad

    for ronde in range(max_rondes + 1):
        bestaand = verbeter.zoek_llm_resultaat(pad)
        if bestaand is not None:
            llm_checks.meld(label, f"Ronde {ronde}: bestaand LLM-resultaat gebruikt ({bestaand.name})")
            resultaten, fouten, llm_pad = lees_llm_resultaat(bestaand), 0, bestaand
        else:
            llm_checks.meld(label, f"Ronde {ronde}: LLM-checks op {pad.name}")
            uitkomst = llm_checks.beoordeel_dossier(client, pad, checklistpad, criteria, regels, aanroepen, None)
            resultaten, fouten = uitkomst["resultaten"], uitkomst["fouten"]
            llm_pad = pad.with_name(uitkomst["uitvoer"])

        samenvatting = {"dossier": pad.name, "resultaten": resultaten, "fouten": fouten, "uitvoer": llm_pad.name}
        eerste = eerste or samenvatting
        laatste = samenvatting
        p, f, m, van_beoordeeld, _ = llm_checks.tel([o.uitkomst for o in resultaten.values()])
        rij = {"Dossier": label, "Ronde": ronde, "Versie": pad.name, "Pass": p, "Fail": f, "Missing": m,
               "Pass van beoordeeld": van_beoordeeld, "Wijzigingen na deze ronde": "", "Opmerking": ""}
        rondes.append(rij)
        if fouten:
            rij["Opmerking"] = f"{fouten} aanroep(en) mislukt; niet alle criteria beoordeeld. "

        if f == 0:
            rij["Opmerking"] += "Geen fails meer."
            break
        if ronde == max_rondes:
            rij["Opmerking"] += f"Maximum van {max_rondes} verbeterrondes bereikt."
            break

        fails, _ = verbeter.lees_fails(llm_pad)
        llm_checks.meld(label, f"Ronde {ronde + 1}: {len(fails)} fail(s) verbeteren")
        verbeterd = verbeter.verbeter_dossier(client, pad, llm_pad, fails)
        rij["Wijzigingen na deze ronde"] = verbeterd["doorgevoerd"]
        if verbeterd["doorgevoerd"] == 0:
            rij["Opmerking"] += "Model kon niets meer aanpassen; gestopt."
            # De nieuwe versie is gelijk aan de vorige; die hoeft niet opnieuw beoordeeld.
            break
        pad = verbeterd["nieuw"]

    return {"label": label, "rondes": rondes, "eerste": eerste, "laatste": laatste, "eindversie": pad}


def sla_cyclusoverzicht_op(pad: Path, uitkomsten: list[dict]) -> None:
    werkboek = Workbook()
    werkboek.remove(werkboek.active)
    kolommen = ["Dossier", "Ronde", "Versie", "Pass", "Fail", "Missing", "Pass van beoordeeld",
                "Wijzigingen na deze ronde", "Opmerking"]
    llm_checks.schrijf_blad(
        werkboek, "Per ronde", kolommen,
        [[r[k] for k in kolommen] for u in uitkomsten for r in u["rondes"]],
        [12, 7, 50, 7, 7, 9, 18, 14, 50],
    )
    rijen = []
    for u in uitkomsten:
        begin, eind = u["rondes"][0], u["rondes"][-1]
        rijen.append([u["label"], len(u["rondes"]) - 1, begin["Pass"], begin["Fail"], begin["Pass van beoordeeld"],
                      eind["Pass"], eind["Fail"], eind["Pass van beoordeeld"], eind["Versie"]])
    llm_checks.schrijf_blad(
        werkboek, "Per dossier",
        ["Dossier", "Aantal verbeterrondes", "Pass ronde 0", "Fail ronde 0", "Pass van beoordeeld ronde 0",
         "Pass eind", "Fail eind", "Pass van beoordeeld eind", "Eindversie"],
        rijen, [12, 12, 10, 10, 16, 10, 10, 16, 50],
    )
    werkboek.save(pad)


def main() -> int:
    parser = argparse.ArgumentParser(description="Beoordeel en verbeter dossiers automatisch in rondes.")
    parser.add_argument("--record", type=Path, action="append", default=[], help="Alleen dit dossier; mag vaker")
    parser.add_argument("--map", type=Path, help="Map met dossiers (standaard: map van dit script)")
    parser.add_argument("--checklist", type=Path, help="Pad naar Checklist*.xlsx")
    parser.add_argument("--max-rondes", type=int, default=1, help="Maximaal aantal verbeterrondes (standaard 1)")
    parser.add_argument("--gelijktijdig", type=int, default=3, help="Aantal dossiers tegelijk (standaard 3)")
    argumenten = parser.parse_args()

    map_ = argumenten.map or MAP_SCRIPT
    try:
        dossierpaden = list(argumenten.record) or verbeter.nieuwste_versies(map_)
        if not dossierpaden:
            raise FileNotFoundError(f"Geen dossiers (synthetisch_epd*.xlsx zonder '_ruis') gevonden in {map_}.")
        ontbrekend = [str(p) for p in dossierpaden if not p.exists()]
        if ontbrekend:
            raise FileNotFoundError("Niet gevonden: " + ", ".join(ontbrekend))
        if argumenten.max_rondes < 0 or argumenten.gelijktijdig < 1:
            raise ValueError("--max-rondes moet 0 of meer zijn en --gelijktijdig minimaal 1.")
        checklistpad = argumenten.checklist or llm_checks.zoek_een_bestand(MAP_SCRIPT, "Checklist*.xlsx", "checklist")
        criteria, regels = llm_checks.lees_checklist(checklistpad)
        aanroepen = llm_checks.kies_aanroepen(criteria, [])
        for pad in dossierpaden:
            verbeter.lees_dossier(pad)
    except Exception as fout:
        print(f"Kon niet starten: {fout}", file=sys.stderr)
        return 2

    print(f"Checklist: {checklistpad.name} ({len(criteria)} criteria)")
    print(f"Maximaal {argumenten.max_rondes} verbeterronde(s) per dossier. Dossiers:")
    for pad in dossierpaden:
        print(f"  - {pad.name}")

    api_key = getpass("Plak hier je API-key en druk op Enter: ").strip()
    if not api_key:
        print("Er is geen API-key ingevoerd.", file=sys.stderr)
        return 2
    from openai import OpenAI
    client = OpenAI(api_key=api_key, timeout=llm_checks.API_TIMEOUT_SECONDEN,
                    max_retries=llm_checks.API_HERHAALPOGINGEN)

    def taak(pad: Path):
        try:
            return cyclus(client, pad, checklistpad, criteria, regels, aanroepen, argumenten.max_rondes)
        except Exception as fout:
            llm_checks.meld(pad.stem, f"Gestopt door een fout: {fout}", fout=True)
            return None

    tijdstip = datetime.now().strftime("%Y%m%d_%H%M%S")
    with ThreadPoolExecutor(max_workers=min(argumenten.gelijktijdig, len(dossierpaden))) as pool:
        uitkomsten = list(pool.map(taak, dossierpaden))

    gelukt = [u for u in uitkomsten if u]
    mislukt = [p.name for p, u in zip(dossierpaden, uitkomsten) if u is None]
    if gelukt:
        overzicht = map_ / f"verbetercyclus_overzicht_{tijdstip}.xlsx"
        sla_cyclusoverzicht_op(overzicht, gelukt)
        llm_checks.sla_overzicht_op(map_ / f"llm_checks_overzicht_ronde0_{tijdstip}.xlsx",
                                    criteria, [u["eerste"] for u in gelukt])
        llm_checks.sla_overzicht_op(map_ / f"llm_checks_overzicht_eind_{tijdstip}.xlsx",
                                    criteria, [u["laatste"] for u in gelukt])
        print("\nResultaat per dossier (pass van beoordeeld, ronde 0 -> eind):")
        for u in gelukt:
            begin, eind = u["rondes"][0], u["rondes"][-1]
            print(f"  {u['label']:<28} {begin['Pass van beoordeeld']:>5} -> {eind['Pass van beoordeeld']:>5}"
                  f"  ({len(u['rondes']) - 1} ronde(s), eindversie {eind['Versie']})")
        print(f"\nOverzicht opgeslagen: {overzicht.name}")
    if mislukt:
        print("Gestopt door een fout: " + ", ".join(mislukt), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
