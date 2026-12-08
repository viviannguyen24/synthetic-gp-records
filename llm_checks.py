"""LLM-beoordeling van synthetische huisartsdossiers.

Het script stuurt een gegenereerd dossier per aanroep (domein) naar het model en
laat ieder criterium beoordelen als Pass, Fail of Missing met een toelichting.
De criteria en beoordelingsregels komen uit de checklist (tabbladen 'LLM' en
'Beoordelingsregels'). Pas je daar iets aan, dan neemt het script dat bij de
volgende run mee.

Bij criteria met 'Ja' in de kolom NHG mag het model zoeken op de NHG-site
(richtlijnen.nhg.org). De pagina's die het model daarbij gebruikt, worden in
het resultaat vastgelegd.

Eenvoudig gebruik: zet dit script, precies één Checklist*.xlsx en de dossiers in
dezelfde map. Alle schone dossiers (synthetisch_epd*.xlsx zonder '_ruis' in de
naam) worden dan beoordeeld:

    python llm_checks.py

Een andere map met dossiers:

    python llm_checks.py --map "pad/naar/map met dossiers"

Eén of enkele dossiers:

    python llm_checks.py --record synthetisch_epd_P01.xlsx --record synthetisch_epd_P02.xlsx

Standaard worden 3 dossiers tegelijk beoordeeld. Met --gelijktijdig 1 gaan ze
één voor één (trager, maar minder kans op een limiet van de API).

Alleen bepaalde aanroepen (bijvoorbeeld om te testen):

    python llm_checks.py --aanroep 1 --aanroep 6

Ieder dossier krijgt een eigen llm_checks_<dossier>_<tijdstip>.xlsx. Bij meer dan
één dossier komt er ook een llm_checks_overzicht_<tijdstip>.xlsx met de
uitkomsten per dossier.
"""

from __future__ import annotations

import argparse
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from getpass import getpass
from pathlib import Path
from typing import Literal

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field, create_model

MODEL_NAAM = "gpt-5.6"
NHG_DOMEIN = "richtlijnen.nhg.org"

# Zoektool voor criteria met NHG = Ja. Alleen pagina's van de NHG-site.
NHG_ZOEKTOOL = {"type": "web_search", "filters": {"allowed_domains": [NHG_DOMEIN]}}

# Ruim tijd per aanroep; een dossier met zoekopdrachten kan lang duren.
API_TIMEOUT_SECONDEN = 1800
API_HERHAALPOGINGEN = 1


# ---------------------------------------------------------------------------
# Checklist lezen
# ---------------------------------------------------------------------------

class Criterium(BaseModel):
    nr: str
    aanroep: str
    tekst: str
    nhg: bool


def tekst(waarde) -> str:
    if waarde is None:
        return ""
    if isinstance(waarde, float) and waarde.is_integer():
        return str(int(waarde))
    return str(waarde).strip()


def lees_checklist(pad: Path) -> tuple[list[Criterium], list[tuple[str, str]]]:
    werkboek = load_workbook(pad, data_only=True)
    if "LLM" not in werkboek.sheetnames:
        raise ValueError(f"Tabblad 'LLM' ontbreekt in {pad.name}.")
    blad = werkboek["LLM"]
    kop = [tekst(cel.value) for cel in blad[1]]
    verplicht = ["Nr", "Aanroep", "Criterium", "NHG"]
    ontbrekend = [naam for naam in verplicht if naam not in kop]
    if ontbrekend:
        raise ValueError(
            "Tabblad 'LLM' mist kolom(men): " + ", ".join(ontbrekend)
            + ". Verwacht: Nr, Aanroep, Criterium, NHG."
        )
    kolom = {naam: kop.index(naam) for naam in verplicht}
    criteria = []
    for rij in blad.iter_rows(min_row=2, values_only=True):
        nr = tekst(rij[kolom["Nr"]])
        criterium = tekst(rij[kolom["Criterium"]])
        if not nr or not criterium:
            continue
        criteria.append(Criterium(
            nr=nr,
            aanroep=tekst(rij[kolom["Aanroep"]]) or "Overig",
            tekst=criterium,
            nhg=tekst(rij[kolom["NHG"]]).lower() in {"ja", "yes", "j"},
        ))
    if not criteria:
        raise ValueError("Tabblad 'LLM' bevat geen criteria.")
    if len({c.nr for c in criteria}) != len(criteria):
        raise ValueError("Tabblad 'LLM' bevat dubbele nummers in de kolom Nr.")

    regels = []
    if "Beoordelingsregels" in werkboek.sheetnames:
        for rij in werkboek["Beoordelingsregels"].iter_rows(min_row=2, values_only=True):
            naam, betekenis = tekst(rij[0]), tekst(rij[1] if len(rij) > 1 else "")
            if naam and betekenis:
                regels.append((naam, betekenis))
    return criteria, regels


# ---------------------------------------------------------------------------
# Dossier als tekst
# ---------------------------------------------------------------------------

def dossier_als_tekst(pad: Path) -> str:
    """Zet alle tabbladen van het dossier om in leesbare tekst.

    Iedere rij wordt één regel met de gevulde cellen gescheiden door ' | '.
    Lange cellen (SOEP, brieven, kweekverslagen) houden hun regeleinden.
    """
    werkboek = load_workbook(pad, data_only=True)
    delen = []
    for blad in werkboek.worksheets:
        regels = []
        for rij in blad.iter_rows(values_only=True):
            waarden = [tekst(waarde) for waarde in rij if tekst(waarde)]
            if waarden:
                regels.append(" | ".join(waarden))
        if regels:
            delen.append(f"===== TABBLAD: {blad.title} =====\n" + "\n".join(regels))
    if not delen:
        raise ValueError(f"Het dossier {pad.name} is leeg.")
    return "\n\n".join(delen)


# ---------------------------------------------------------------------------
# Prompt en uitvoermodel
# ---------------------------------------------------------------------------

class Oordeel(BaseModel):
    uitkomst: Literal["Pass", "Fail", "Missing"]
    toelichting: str = Field(
        description=(
            "Korte onderbouwing. Noem bij Fail iedere fout met contact-ID, datum of "
            "brief. Geef bij Missing aan waarom het criterium niet van toepassing of "
            "niet te beoordelen is."
        )
    )
    nhg_aanbeveling: str = Field(
        description=(
            "Alleen bij criteria waarbij de NHG-Standaard is gebruikt: de standaard "
            "en de aanbeveling waarop het oordeel is gebaseerd. Anders leeg laten."
        )
    )


def veldnaam(nr: str) -> str:
    return "criterium_" + "".join(teken if teken.isalnum() else "_" for teken in nr)


def maak_uitvoermodel(criteria: list[Criterium]) -> type[BaseModel]:
    """Eén verplicht veld per criterium, zodat het model geen criterium kan overslaan."""
    velden = {
        veldnaam(c.nr): (Oordeel, Field(description=f"Oordeel over criterium {c.nr}: {c.tekst}"))
        for c in criteria
    }
    return create_model("Beoordeling", **velden)


SYSTEEMPROMPT = """
Je bent een ervaren Nederlandse huisarts die een synthetisch (fictief)
huisartsdossier beoordeelt op realisme en kwaliteit. Je beoordeelt alleen de
criteria die hieronder onder 'TE BEOORDELEN' staan. Ieder criterium krijgt
precies één uitkomst: Pass, Fail of Missing, met een korte toelichting.

Werkwijze:
- Lees het hele dossier: patiëntgegevens, episodelijst, journaal (inclusief
  postverwerkingen), medicatie, allergieën, laboratorium, vitale parameters,
  microbiologie en correspondentie.
- Beoordeel ieder criterium voor het hele dossier. Eén fout is genoeg voor Fail.
- Noem bij Fail iedere fout concreet, met contact-ID, datum of brief.
- Baseer je alleen op wat in het dossier staat. Vul niets aan.

BEOORDELINGSREGELS
{regels}

VOLLEDIGE CRITERIUMLIJST (ter informatie: de criteria van andere aanroepen
worden apart beoordeeld; keur een fout die daar beter past hier niet af)
{alle_criteria}

TE BEOORDELEN ({aanroep})
{te_beoordelen}
{nhg_instructie}
""".strip()

NHG_INSTRUCTIE = """
NHG-STANDAARDEN
Bij de criteria met [NHG] toets je aan de NHG-Standaarden. Zoek daarvoor op
richtlijnen.nhg.org de standaarden die horen bij de episodes in dit dossier
(bijvoorbeeld Diabetes mellitus type 2, Cardiovasculair risicomanagement,
Urineweginfecties). Gebruik de actuele standaard en noem bij ieder van deze
criteria in 'nhg_aanbeveling' de standaard en de aanbeveling waarop je oordeel
is gebaseerd. Gebruik geen andere bronnen dan de NHG-site.
""".strip()


def maak_systeemprompt(
    aanroep: str,
    groep: list[Criterium],
    alle: list[Criterium],
    regels: list[tuple[str, str]],
) -> str:
    regeltekst = "\n".join(f"- {naam}: {betekenis}" for naam, betekenis in regels) or "- (geen)"
    alle_tekst = "\n".join(f"{c.nr} ({c.aanroep}): {c.tekst}" for c in alle)
    groep_tekst = "\n".join(
        f"{c.nr}{' [NHG]' if c.nhg else ''}: {c.tekst}" for c in groep
    )
    return SYSTEEMPROMPT.format(
        regels=regeltekst,
        alle_criteria=alle_tekst,
        aanroep=aanroep,
        te_beoordelen=groep_tekst,
        nhg_instructie="\n" + NHG_INSTRUCTIE if any(c.nhg for c in groep) else "",
    )


# ---------------------------------------------------------------------------
# Aanroepen
# ---------------------------------------------------------------------------

def verzamel_bronnen(response) -> list[str]:
    """Haal de NHG-pagina's uit de zoekacties en de bronvermeldingen in het antwoord."""
    gevonden: list[str] = []

    def voeg_toe(url) -> None:
        if url and url not in gevonden:
            gevonden.append(url)

    for item in getattr(response, "output", None) or []:
        soort = getattr(item, "type", "")
        if soort == "web_search_call":
            actie = getattr(item, "action", None)
            for bron in getattr(actie, "sources", None) or []:
                voeg_toe(getattr(bron, "url", None))
            voeg_toe(getattr(actie, "url", None))
        elif soort == "message":
            for inhoud in getattr(item, "content", None) or []:
                for annotatie in getattr(inhoud, "annotations", None) or []:
                    voeg_toe(getattr(annotatie, "url", None))
    return gevonden


def beoordeel_aanroep(client, aanroep, groep, alle, regels, dossiertekst):
    model = maak_uitvoermodel(groep)
    argumenten = dict(
        model=MODEL_NAAM,
        input=[
            {"role": "system", "content": maak_systeemprompt(aanroep, groep, alle, regels)},
            {"role": "user", "content": "DOSSIER\n\n" + dossiertekst},
        ],
        text_format=model,
    )
    if any(c.nhg for c in groep):
        argumenten["tools"] = [NHG_ZOEKTOOL]
        argumenten["include"] = ["web_search_call.action.sources"]
    response = client.responses.parse(**argumenten)
    uitkomst = response.output_parsed
    if uitkomst is None:
        raise RuntimeError(f"Geen bruikbare beoordeling ontvangen voor aanroep '{aanroep}'.")
    oordelen = {c.nr: getattr(uitkomst, veldnaam(c.nr)) for c in groep}
    return oordelen, verzamel_bronnen(response), getattr(response, "usage", None)


# ---------------------------------------------------------------------------
# Opslaan
# ---------------------------------------------------------------------------

KOP = PatternFill("solid", fgColor="1F4E78")
KLEUR = {"Pass": "E2EFDA", "Fail": "F8CBAD", "Missing": "EDEDED"}


def schrijf_blad(werkboek, naam, koppen, rijen, breedtes, kleurkolom=None):
    blad = werkboek.create_sheet(naam)
    blad.append(koppen)
    for cel in blad[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = KOP
        cel.alignment = Alignment(vertical="center", wrap_text=True)
    for rij in rijen:
        blad.append(rij)
    for nummer, breedte in enumerate(breedtes, start=1):
        blad.column_dimensions[get_column_letter(nummer)].width = breedte
    for rij in blad.iter_rows(min_row=2):
        for cel in rij:
            cel.alignment = Alignment(wrap_text=True, vertical="top")
        if kleurkolom is not None and rij[kleurkolom].value in KLEUR:
            rij[kleurkolom].fill = PatternFill("solid", fgColor=KLEUR[rij[kleurkolom].value])
    blad.freeze_panes = "A2"
    return blad


def tel(oordelen: list[str]) -> tuple[int, int, int, str, str]:
    p, f, m = oordelen.count("Pass"), oordelen.count("Fail"), oordelen.count("Missing")
    beoordeeld = p + f
    van_beoordeeld = f"{p / beoordeeld:.0%}" if beoordeeld else "-"
    van_totaal = f"{p / len(oordelen):.0%}" if oordelen else "-"
    return p, f, m, van_beoordeeld, van_totaal


def sla_op(pad, dossierpad, checklistpad, criteria, resultaten, bronnen, runinfo):
    werkboek = Workbook()
    werkboek.remove(werkboek.active)

    rijen = []
    for c in criteria:
        oordeel = resultaten.get(c.nr)
        rijen.append([
            c.nr, c.aanroep, c.tekst, "Ja" if c.nhg else "Nee",
            oordeel.uitkomst if oordeel else "Niet uitgevoerd",
            oordeel.toelichting if oordeel else "",
            oordeel.nhg_aanbeveling if oordeel else "",
        ])
    schrijf_blad(
        werkboek, "Resultaten",
        ["Nr", "Aanroep", "Criterium", "NHG", "Uitkomst", "Toelichting", "NHG-aanbeveling"],
        rijen, [6, 26, 70, 7, 11, 70, 45], kleurkolom=4,
    )

    samenvatting = []
    for aanroep in dict.fromkeys(c.aanroep for c in criteria):
        uitkomsten = [resultaten[c.nr].uitkomst for c in criteria if c.aanroep == aanroep and c.nr in resultaten]
        if uitkomsten:
            samenvatting.append([aanroep, *tel(uitkomsten)])
    alle_uitkomsten = [o.uitkomst for o in resultaten.values()]
    samenvatting.append(["Totaal", *tel(alle_uitkomsten)])
    schrijf_blad(
        werkboek, "Samenvatting",
        ["Aanroep", "Pass", "Fail", "Missing", "Pass van beoordeeld (Pass+Fail)", "Pass van alle criteria"],
        samenvatting, [34, 8, 8, 10, 22, 20],
    )

    schrijf_blad(
        werkboek, "NHG-bronnen", ["Aanroep", "Pagina"],
        [[aanroep, url] for aanroep, urls in bronnen.items() for url in urls] or [["-", "Geen NHG-pagina's gebruikt"]],
        [34, 90],
    )

    schrijf_blad(
        werkboek, "Run", ["Onderdeel", "Waarde"],
        [
            ["Datum en tijd", runinfo["tijdstip"]],
            ["Model", MODEL_NAAM],
            ["Dossier", dossierpad.name],
            ["Checklist", checklistpad.name],
            *[[f"Duur {aanroep}", f"{duur:.0f} s"] for aanroep, duur in runinfo["duur"].items()],
            *[[f"Tokens {aanroep}", gebruik] for aanroep, gebruik in runinfo["tokens"].items()],
            *[[f"Fout {aanroep}", fout] for aanroep, fout in runinfo["fouten"].items()],
        ],
        [34, 90],
    )
    werkboek.save(pad)


# ---------------------------------------------------------------------------
# Start
# ---------------------------------------------------------------------------

def zoek_een_bestand(map_: Path, patroon: str, omschrijving: str) -> Path:
    kandidaten = [p for p in map_.glob(patroon) if not p.name.startswith("~$")]
    if len(kandidaten) == 1:
        return kandidaten[0]
    if not kandidaten:
        raise FileNotFoundError(f"Geen {omschrijving} ({patroon}) gevonden in {map_}.")
    raise ValueError(
        f"Meerdere {omschrijving} gevonden: {', '.join(p.name for p in kandidaten)}. "
        "Geef het juiste bestand op met het bijbehorende argument."
    )


def zoek_schone_dossiers(map_: Path) -> list[Path]:
    """Alle schone dossiers in een map: synthetisch_epd*.xlsx zonder '_ruis'."""
    dossiers = sorted(
        p for p in map_.glob("synthetisch_epd*.xlsx")
        if not p.name.startswith("~$") and "_ruis" not in p.stem
    )
    if not dossiers:
        raise FileNotFoundError(f"Geen schone dossiers (synthetisch_epd*.xlsx zonder '_ruis') gevonden in {map_}.")
    return dossiers


def bouw_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="LLM-beoordeling van synthetische huisartsdossiers.")
    parser.add_argument("--record", type=Path, action="append", default=[],
                        help="Pad naar een dossier (synthetisch_epd*.xlsx); mag vaker")
    parser.add_argument("--map", type=Path,
                        help="Map met dossiers; alle synthetisch_epd*.xlsx zonder '_ruis' worden beoordeeld")
    parser.add_argument("--checklist", type=Path, help="Pad naar de checklist (Checklist*.xlsx)")
    parser.add_argument("--output", type=Path, help="Pad voor het resultaat (.xlsx); alleen bij één dossier")
    parser.add_argument("--gelijktijdig", type=int, default=3,
                        help="Aantal dossiers dat tegelijk wordt beoordeeld (standaard 3)")
    parser.add_argument(
        "--aanroep", action="append", default=[],
        help="Alleen deze aanroep(en) uitvoeren, op nummer of naam; mag vaker.",
    )
    return parser


def kies_aanroepen(criteria: list[Criterium], keuzes: list[str]) -> list[str]:
    alle = list(dict.fromkeys(c.aanroep for c in criteria))
    if not keuzes:
        return alle
    gekozen = [
        aanroep for aanroep in alle
        if any(aanroep.split(".")[0].strip() == k.strip() or k.lower() in aanroep.lower() for k in keuzes)
    ]
    if not gekozen:
        raise ValueError(f"Geen aanroep gevonden voor {keuzes}. Beschikbaar: {alle}")
    return gekozen


_PRINTSLOT = threading.Lock()


def meld(label: str, bericht: str, fout: bool = False) -> None:
    """Print met de dossiernaam ervoor, zodat parallelle meldingen leesbaar blijven."""
    with _PRINTSLOT:
        print(f"[{label}] {bericht}", file=sys.stderr if fout else sys.stdout, flush=True)


def beoordeel_dossier(client, dossierpad, checklistpad, criteria, regels, aanroepen, uitvoerpad) -> dict:
    """Beoordeel één dossier met alle gekozen aanroepen en sla het resultaat op."""
    label = dossierpad.stem
    dossiertekst = dossier_als_tekst(dossierpad)
    tijdstip = datetime.now()
    resultaten: dict[str, Oordeel] = {}
    bronnen: dict[str, list[str]] = {}
    runinfo = {"tijdstip": f"{tijdstip:%Y-%m-%d %H:%M}", "duur": {}, "tokens": {}, "fouten": {}}
    for nummer, aanroep in enumerate(aanroepen, start=1):
        groep = [c for c in criteria if c.aanroep == aanroep]
        zoekt = " (met NHG-zoekopdracht)" if any(c.nhg for c in groep) else ""
        meld(label, f"{nummer}/{len(aanroepen)} {aanroep}: {len(groep)} criteria{zoekt}...")
        start = time.monotonic()
        try:
            oordelen, urls, gebruik = beoordeel_aanroep(client, aanroep, groep, criteria, regels, dossiertekst)
        except Exception as fout:
            runinfo["fouten"][aanroep] = str(fout)
            meld(label, f"Mislukt: {aanroep}: {fout}", fout=True)
            continue
        finally:
            runinfo["duur"][aanroep] = time.monotonic() - start
        resultaten.update(oordelen)
        bronnen[aanroep] = urls
        if gebruik is not None:
            runinfo["tokens"][aanroep] = (
                f"invoer {getattr(gebruik, 'input_tokens', '?')}, "
                f"uitvoer {getattr(gebruik, 'output_tokens', '?')}"
            )
        p, f, m, *_ = tel([o.uitkomst for o in oordelen.values()])
        meld(label, f"Klaar in {runinfo['duur'][aanroep]:.0f} s: Pass {p}, Fail {f}, Missing {m}"
             + (f", {len(urls)} NHG-pagina('s)" if urls else ""))

    uitvoerpad = uitvoerpad or dossierpad.with_name(f"llm_checks_{label}_{tijdstip:%Y%m%d_%H%M%S}.xlsx")
    sla_op(uitvoerpad, dossierpad, checklistpad, criteria, resultaten, bronnen, runinfo)
    p, f, m, van_beoordeeld, _ = tel([o.uitkomst for o in resultaten.values()])
    meld(label, f"Totaal: Pass {p}, Fail {f}, Missing {m} | Pass van beoordeeld: {van_beoordeeld}")
    meld(label, f"Opgeslagen: {uitvoerpad.name}")
    return {"dossier": dossierpad.name, "resultaten": resultaten,
            "fouten": len(runinfo["fouten"]), "uitvoer": uitvoerpad.name}


def sla_overzicht_op(pad: Path, criteria: list[Criterium], uitkomsten: list[dict]) -> None:
    """Eén bestand met de uitkomsten van alle dossiers naast elkaar."""
    werkboek = Workbook()
    werkboek.remove(werkboek.active)

    rijen = []
    for u in uitkomsten:
        oordelen = [o.uitkomst for o in u["resultaten"].values()]
        p, f, m, van_beoordeeld, van_totaal = tel(oordelen)
        status = "Niet alle aanroepen gelukt" if u["fouten"] else "Volledig"
        rijen.append([u["dossier"], p, f, m, van_beoordeeld, van_totaal, status, u["uitvoer"]])
    alle = [o.uitkomst for u in uitkomsten for o in u["resultaten"].values()]
    rijen.append(["Totaal", *tel(alle), "", ""])
    schrijf_blad(
        werkboek, "Per dossier",
        ["Dossier", "Pass", "Fail", "Missing", "Pass van beoordeeld (Pass+Fail)",
         "Pass van alle criteria", "Status", "Resultaatbestand"],
        rijen, [44, 8, 8, 10, 22, 20, 26, 60],
    )

    namen = [u["dossier"].removesuffix(".xlsx") for u in uitkomsten]
    per_criterium = []
    for c in criteria:
        uitslagen = [
            u["resultaten"][c.nr].uitkomst if c.nr in u["resultaten"] else "Niet uitgevoerd"
            for u in uitkomsten
        ]
        per_criterium.append([
            c.nr, c.aanroep, c.tekst,
            uitslagen.count("Pass"), uitslagen.count("Fail"), uitslagen.count("Missing"),
            *uitslagen,
        ])
    blad = schrijf_blad(
        werkboek, "Per criterium",
        ["Nr", "Aanroep", "Criterium", "Pass", "Fail", "Missing", *namen],
        per_criterium, [6, 26, 60, 7, 7, 9, *[16] * len(namen)],
    )
    for rij in blad.iter_rows(min_row=2, min_col=7):
        for cel in rij:
            if cel.value in KLEUR:
                cel.fill = PatternFill("solid", fgColor=KLEUR[cel.value])
    werkboek.save(pad)


def main() -> int:
    argumenten = bouw_parser().parse_args()
    map_ = Path(__file__).resolve().parent
    try:
        if argumenten.record:
            dossierpaden = list(argumenten.record)
            ontbrekend = [str(p) for p in dossierpaden if not p.exists()]
            if ontbrekend:
                raise FileNotFoundError("Dossier(s) niet gevonden: " + ", ".join(ontbrekend))
        else:
            dossierpaden = zoek_schone_dossiers(argumenten.map or map_)
        if argumenten.output and len(dossierpaden) > 1:
            raise ValueError("--output kan alleen bij één dossier; laat het weg bij meerdere dossiers.")
        if argumenten.gelijktijdig < 1:
            raise ValueError("--gelijktijdig moet minimaal 1 zijn.")
        checklistpad = argumenten.checklist or zoek_een_bestand(map_, "Checklist*.xlsx", "checklist")
        criteria, regels = lees_checklist(checklistpad)
        aanroepen = kies_aanroepen(criteria, argumenten.aanroep)
        for pad in dossierpaden:
            dossier_als_tekst(pad)  # vooraf controleren dat elk dossier leesbaar is
    except Exception as fout:
        print(f"Beoordeling kon niet starten: {fout}", file=sys.stderr)
        return 2

    print(f"Checklist: {checklistpad.name} ({len(criteria)} criteria, {len(aanroepen)} aanroepen)")
    print(f"{len(dossierpaden)} dossier(s) worden beoordeeld:")
    for pad in dossierpaden:
        print(f"  - {pad.name}")

    api_key = getpass("Plak hier je API-key en druk op Enter: ").strip()
    if not api_key:
        print("Er is geen API-key ingevoerd.", file=sys.stderr)
        return 2
    from openai import OpenAI
    client = OpenAI(api_key=api_key, timeout=API_TIMEOUT_SECONDEN, max_retries=API_HERHAALPOGINGEN)

    def taak(pad: Path):
        try:
            return beoordeel_dossier(client, pad, checklistpad, criteria, regels, aanroepen, argumenten.output)
        except Exception as fout:
            meld(pad.stem, f"Beoordeling mislukt: {fout}", fout=True)
            return None

    tijdstip = datetime.now()
    with ThreadPoolExecutor(max_workers=min(argumenten.gelijktijdig, len(dossierpaden))) as pool:
        uitkomsten = list(pool.map(taak, dossierpaden))

    gelukt = [u for u in uitkomsten if u is not None]
    mislukt = [pad.name for pad, u in zip(dossierpaden, uitkomsten) if u is None]
    onvolledig = [u["dossier"] for u in gelukt if u["fouten"]]

    if len(dossierpaden) > 1 and gelukt:
        overzichtpad = dossierpaden[0].with_name(f"llm_checks_overzicht_{tijdstip:%Y%m%d_%H%M%S}.xlsx")
        sla_overzicht_op(overzichtpad, criteria, gelukt)
        print(f"\nOverzicht opgeslagen: {overzichtpad}")

    print(f"\nKlaar: {len(gelukt)} van {len(dossierpaden)} dossier(s) beoordeeld.")
    if onvolledig:
        print("Niet alle aanroepen gelukt bij: " + ", ".join(onvolledig)
              + " (zie het tabblad Run in hun resultaatbestand).", file=sys.stderr)
    if mislukt:
        print("Mislukt: " + ", ".join(mislukt), file=sys.stderr)
    return 1 if (mislukt or onvolledig) else 0


if __name__ == "__main__":
    raise SystemExit(main())
