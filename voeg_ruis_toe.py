"""Voeg documentatieruis toe aan een schoon synthetisch huisartsendossier.

Werkwijze
---------
1. Lees de ruisinstellingen uit ruis_settings.xlsx (vier ruistypen met elk een
   kans tussen 0 en 1, plus model, seed en batchgrootte).
2. Lees het tabblad 'Journaal' van een schoon dossier. Iedere rij is één
   consult; de kolom 'SOEP' bevat de onderdelen S, O, E en P onder elkaar. Ieder
   onderdeel wordt als aparte SOEP-regel behandeld.
3. Python loot per SOEP-regel en per ruistype of dat ruistype wordt toegepast
   (onafhankelijk, met de opgegeven kans en een vaste seed).
4. Alleen regels met minimaal één geloot ruistype gaan via de OpenAI-API naar
   het taalmodel, dat uitsluitend die ruistypen toepast.
5. Python controleert iedere herschreven regel: alle getallen uit de schone
   regel moeten behouden blijven en er mogen geen pijltjes in staan. Mislukt dat
   ook na één nieuwe poging, dan blijft de schone regel staan.
6. Het dossier wordt als kopie opgeslagen met '_ruis' in de naam. Een apart
   logbestand vermeldt per regel de gelote ruistypen, de oude en nieuwe tekst
   en de status. Het log staat bewust niet in het dossier zelf.

Alleen de vrije tekst van SOEP-regels wordt gewijzigd. De overige kolommen van
het journaal (contact-ID, datum, zorgverlener, contactvorm, episode), de
episodelijst, medicatie, correspondentie, allergieën, uitslagen en vitale
parameters blijven ongewijzigd.

Gebruik:
    python voeg_ruis_toe.py
    python voeg_ruis_toe.py --map "pad/naar/map met dossiers"

Met --map krijgen alle schone dossiers in die map (synthetisch_epd*.xlsx zonder
'_ruis' in de naam) achter elkaar ruis, met één keer de API-key.

Welk schoon dossier wordt gebruikt, vul je in bij 'dossier' op het tabblad
'Algemeen' van ruis_settings.xlsx. Laat je dat leeg, dan zoekt het script zelf
naar precies één schoon synthetisch_epd*.xlsx in deze map. Met --record kun je
de instelling eenmalig overschrijven.
"""

from __future__ import annotations

import argparse
import json
import random
import re
import sys
from datetime import datetime
from getpass import getpass
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from pydantic import BaseModel, Field

SETTINGS_BESTANDSNAAM = "ruis_settings.xlsx"
VERWACHTE_RUISTYPEN = {
    1: "Spelfouten",
    2: "Afkortingen",
    3: "Leestekenfouten",
    4: "Klinische shorthand",
}
SOEP_LABELS = ("S", "O", "E", "P")
SOEP_ONDERDEEL_PATROON = re.compile(r"^([SOEP]|Postverwerking|Beleid huisarts):\s?(.*)$")
# De kopregel of brieftekst onder "Postverwerking" is niet door de huisarts
# geschreven en krijgt geen ruis. In het nieuwe formaat staat daarna een O met
# de conclusie en het beleid uit de brief (overgenomen tekst, ook geen ruis) en
# een P van de huisarts (wel ruis). In oudere dossiers staat de volledige brief
# onder "Postverwerking", gevolgd door "Beleid huisarts:".
ONDERDELEN_ZONDER_RUIS = {"Postverwerking"}
# Klinische shorthand (+/-) hoort bij uitgevraagde klachten (S) en de urinestick
# (O). In de E, de P en het beleid bij een postverwerking wordt het niet geloot.
SHORTHAND = "Klinische shorthand"
ONDERDELEN_MET_SHORTHAND = {"S", "O"}
VERBODEN_TEKENS = ("↑", "↓", "→", "←")
GETAL_PATROON = re.compile(r"\d+(?:[.,]\d+)?")

RUIS_PROMPT = """
Je bewerkt regels uit een synthetisch Nederlands huisartsendossier om
realistische documentatieruis toe te voegen. Bij iedere regel staat welke
ruistypen je moet toepassen. Pas uitsluitend die ruistypen toe; laat andere
aspecten van de schrijfstijl ongewijzigd. De regels zijn in telegramstijl
geschreven; behoud die stijl.

Harde regels:
- De klinische inhoud blijft exact gelijk. Voeg geen klachten, bevindingen,
  diagnoses, medicatie, uitslagen of beleid toe en laat niets weg.
- Ontkenningen blijven ontkenningen en bevestigingen blijven bevestigingen.
- Alle getallen blijven behouden (waarden, doseringen, data, duur). Je mag een
  getal niet veranderen; een uitgeschreven getal mag wel als cijfer worden
  geschreven bij afkortingen.
- Maak geen spelfouten in getallen, eenheden, medicijnnamen of doseringen.
- Pas de ruis gedoseerd toe, zoals een drukke huisarts dat zou doen; niet
  iedere zin hoeft te veranderen.
- Gebruik nooit pijltjes (↑, ↓, →).
- Herhaal geen zinnen of zinsdelen.
- Gebruik + en - alleen zoals beschreven bij klinische shorthand: in een
  opsomming van uitgevraagde klachten (vooral klachten die afwezig zijn, zoals
  'POB-, koorts-') en achter onderdelen van een urinestick. Zet nooit een +
  achter de hoofdklacht of achter een klacht die in een zin met duur, beloop of
  omstandigheden wordt beschreven, dus niet 'snelle onregelmatige hartslag+' of
  'sneller moe+'. Zet nooit de hele S in deze notatie. Nooit achter diagnoses,
  conclusies of metingen.
- Klinische shorthand wordt geloot voor het hele onderdeel, maar pas het alleen
  toe op de opsomming van uitgevraagde klachten (meestal de zinnen met 'geen')
  of op een urinestick. Staat zo'n opsomming of urinestick er niet in, laat de
  tekst dan voor dit ruistype ongewijzigd.
- Behoud regeleinden binnen een regel.
- Geef voor iedere regel alleen de bewerkte tekst terug, zonder SOEP-label,
  zonder toelichting en met exact hetzelfde regel_id.

Ruistypen:
{ruistypen}
""".strip()


# ---------------------------------------------------------------------------
# Instellingen
# ---------------------------------------------------------------------------

class Ruistype(BaseModel):
    nummer: int
    naam: str
    kans: float
    omschrijving: str
    voorbeelden: str


class RuisInstellingen(BaseModel):
    ruistypen: list[Ruistype]
    model: str
    seed: int
    batchgrootte: int
    dossier: str = ""


def lees_ruisinstellingen(pad: Path) -> RuisInstellingen:
    if not pad.exists():
        raise FileNotFoundError(
            f"Instellingenbestand niet gevonden: {pad}. Plaats {SETTINGS_BESTANDSNAAM} "
            "in dezelfde map als dit Python-bestand."
        )
    tabel = pd.read_excel(pad, sheet_name="Ruistypen", dtype=object)
    tabel = tabel[pd.to_numeric(tabel["nummer"], errors="coerce").notna()]

    ruistypen = []
    for _, rij in tabel.iterrows():
        nummer = int(rij["nummer"])
        naam = str(rij["ruistype"]).strip()
        try:
            kans = float(str(rij["kans"]).replace(",", "."))
        except ValueError as fout:
            raise ValueError(f"Kans bij ruistype '{naam}' is geen getal: {rij['kans']}") from fout
        if not 0 <= kans <= 1:
            raise ValueError(f"Kans bij ruistype '{naam}' moet tussen 0 en 1 liggen (nu {kans}).")
        ruistypen.append(Ruistype(
            nummer=nummer,
            naam=naam,
            kans=kans,
            omschrijving=str(rij.get("omschrijving") or "").strip(),
            voorbeelden=str(rij.get("voorbeelden") or "").strip(),
        ))

    gevonden = {r.nummer: r.naam for r in ruistypen}
    if gevonden != VERWACHTE_RUISTYPEN:
        raise ValueError(
            "Tabblad 'Ruistypen' moet precies deze vier ruistypen bevatten: "
            + ", ".join(f"{n}. {naam}" for n, naam in VERWACHTE_RUISTYPEN.items())
        )

    algemeen = pd.read_excel(pad, sheet_name="Algemeen", dtype=object)
    waarden = {str(r["instelling"]).strip(): r["waarde"] for _, r in algemeen.iterrows()}
    try:
        seed = int(waarden["seed"])
        batchgrootte = int(waarden["batchgrootte"])
        model = str(waarden["model"]).strip()
    except (KeyError, ValueError) as fout:
        raise ValueError("Tabblad 'Algemeen' mist een geldige model-, seed- of batchgrootte-instelling.") from fout
    if batchgrootte < 1:
        raise ValueError("batchgrootte moet minimaal 1 zijn.")

    dossier = waarden.get("dossier")
    dossier = "" if dossier is None or pd.isna(dossier) else str(dossier).strip().strip('"')

    return RuisInstellingen(ruistypen=sorted(ruistypen, key=lambda r: r.nummer),
                            model=model, seed=seed, batchgrootte=batchgrootte,
                            dossier=dossier)


# ---------------------------------------------------------------------------
# Dossier lezen en loten
# ---------------------------------------------------------------------------

class SoepRegel(BaseModel):
    regel_id: str
    excelrij: int
    contact_id: str
    soep: str
    tekst: str
    ruistypen: list[str] = []
    uit_brief: bool = False  # O van een postverwerking: overgenomen uit de brief


def zoek_journaalkolommen(werkblad) -> dict[str, int]:
    """Zoek de kolomnummers van het journaal op basis van de kopregel."""
    kolommen = {}
    for kolom in range(1, werkblad.max_column + 1):
        kop = werkblad.cell(1, kolom).value
        if kop in ("Contact-ID", "SOEP") and kop not in kolommen:
            kolommen[kop] = kolom
    if "SOEP" not in kolommen or "Contact-ID" not in kolommen:
        raise ValueError(
            "Het tabblad 'Journaal' heeft geen kolommen 'Contact-ID' en 'SOEP'. "
            "Mogelijk is dit dossier gemaakt met een oudere versie van het "
            "generatiescript (één rij per S/O/E/P-regel)."
        )
    return kolommen


def splits_soep(inhoud: str) -> list[tuple[str, str]]:
    """Splits de SOEP-cel in onderdelen. Regels zonder label horen bij het vorige onderdeel."""
    onderdelen: list[list[str]] = []
    oud_formaat = "\nBeleid huisarts:" in str(inhoud)
    for regel in str(inhoud).split("\n"):
        match = SOEP_ONDERDEEL_PATROON.match(regel)
        in_brief = oud_formaat and bool(onderdelen) and onderdelen[-1][0] == "Postverwerking"
        if match and in_brief and match.group(1) != "Beleid huisarts":
            match = None  # een regel in de brief die toevallig met "S:" e.d. begint
        if match:
            onderdelen.append([match.group(1), match.group(2)])
        elif onderdelen:
            onderdelen[-1][1] += "\n" + regel
        elif regel.strip():
            raise ValueError(f"SOEP-tekst begint niet met S:, O:, E:, P: of Postverwerking:: {regel[:60]}")
    return [(label, tekst) for label, tekst in onderdelen]


def lees_soepregels(dossierpad: Path) -> list[SoepRegel]:
    werkblad = load_workbook(dossierpad)["Journaal"]
    kolommen = zoek_journaalkolommen(werkblad)
    regels = []
    for rij in range(2, werkblad.max_row + 1):
        contact_id = werkblad.cell(rij, kolommen["Contact-ID"]).value
        inhoud = werkblad.cell(rij, kolommen["SOEP"]).value
        if not contact_id or not inhoud:
            continue
        onderdelen = splits_soep(inhoud)
        is_postverwerking = any(label == "Postverwerking" for label, _ in onderdelen)
        for label, tekst in onderdelen:
            regels.append(SoepRegel(
                regel_id=f"R{len(regels) + 1:04d}",
                excelrij=rij,
                contact_id=str(contact_id),
                soep=label,
                tekst=tekst,
                uit_brief=is_postverwerking and label == "O",
            ))
    if not regels:
        raise ValueError("Geen SOEP-regels gevonden in tabblad 'Journaal'.")
    return regels


def loot_ruistypen(regels: list[SoepRegel], instellingen: RuisInstellingen) -> None:
    """Loot per regel en per ruistype onafhankelijk, reproduceerbaar via de seed."""
    generator = random.Random(instellingen.seed)
    for regel in regels:
        if regel.soep in ONDERDELEN_ZONDER_RUIS or regel.uit_brief:
            regel.ruistypen = []
            continue
        # Er wordt voor ieder ruistype gedobbeld, ook als het daarna vervalt,
        # zodat de loting van de andere ruistypen gelijk blijft bij dezelfde seed.
        geloot = [
            ruistype.naam
            for ruistype in instellingen.ruistypen
            if generator.random() < ruistype.kans
        ]
        regel.ruistypen = [
            naam for naam in geloot
            if naam != SHORTHAND or regel.soep in ONDERDELEN_MET_SHORTHAND
        ]


# ---------------------------------------------------------------------------
# API
# ---------------------------------------------------------------------------

class RuisRegelInvoer(BaseModel):
    regel_id: str
    soep: str
    toe_te_passen_ruistypen: list[str]
    tekst: str


class RuisRegelUitvoer(BaseModel):
    regel_id: str = Field(description="Exact hetzelfde regel_id als in de invoer")
    tekst: str = Field(description="De bewerkte tekst van de regel, zonder SOEP-label")


class RuisBatchUitvoer(BaseModel):
    regels: list[RuisRegelUitvoer]


def maak_systeemprompt(instellingen: RuisInstellingen) -> str:
    blokken = []
    for ruistype in instellingen.ruistypen:
        voorbeelden = "\n".join(f"  {regel}" for regel in ruistype.voorbeelden.splitlines() if regel.strip())
        blokken.append(f"{ruistype.nummer}. {ruistype.naam}: {ruistype.omschrijving}\n  Voorbeelden:\n{voorbeelden}")
    return RUIS_PROMPT.format(ruistypen="\n\n".join(blokken))


def vraag_ruis_aan(client, model: str, systeemprompt: str, regels: list[SoepRegel]) -> dict[str, str]:
    invoer = [
        RuisRegelInvoer(regel_id=r.regel_id, soep=r.soep,
                        toe_te_passen_ruistypen=r.ruistypen, tekst=r.tekst).model_dump()
        for r in regels
    ]
    response = client.responses.parse(
        model=model,
        input=[
            {"role": "system", "content": systeemprompt},
            {"role": "user", "content": "Bewerk de volgende regels:\n" + json.dumps(invoer, ensure_ascii=False, indent=1)},
        ],
        text_format=RuisBatchUitvoer,
    )
    uitvoer = response.output_parsed
    if uitvoer is None:
        return {}
    return {regel.regel_id: regel.tekst for regel in uitvoer.regels}


def getallen(tekst: str) -> set[str]:
    return {g.replace(",", ".") for g in GETAL_PATROON.findall(tekst)}


def controleer_regel(origineel: str, nieuw: str | None) -> str | None:
    """Geef een foutreden terug, of None als de herschreven regel acceptabel is."""
    if nieuw is None:
        return "ontbrak in de API-uitvoer"
    if not nieuw.strip():
        return "lege tekst teruggekregen"
    verdwenen = getallen(origineel) - getallen(nieuw)
    if verdwenen:
        return "getal(len) verdwenen of gewijzigd: " + ", ".join(sorted(verdwenen))
    pijltjes = [teken for teken in VERBODEN_TEKENS if teken in nieuw and teken not in origineel]
    if pijltjes:
        return "pijltje(s) gebruikt: " + " ".join(pijltjes)
    return None


def pas_ruis_toe(client, instellingen: RuisInstellingen, regels: list[SoepRegel]) -> list[dict]:
    """Stuur de gelote regels in batches naar de API; één herkansing per mislukte regel."""
    systeemprompt = maak_systeemprompt(instellingen)
    te_bewerken = [r for r in regels if r.ruistypen]
    resultaat: dict[str, tuple[str, str]] = {}

    def verwerk(batchregels: list[SoepRegel]) -> list[SoepRegel]:
        mislukt = []
        for start in range(0, len(batchregels), instellingen.batchgrootte):
            batch = batchregels[start:start + instellingen.batchgrootte]
            antwoorden = vraag_ruis_aan(client, instellingen.model, systeemprompt, batch)
            for regel in batch:
                nieuw = antwoorden.get(regel.regel_id)
                reden = controleer_regel(regel.tekst, nieuw)
                if reden is None:
                    resultaat[regel.regel_id] = (nieuw.strip(), "toegepast")
                else:
                    resultaat[regel.regel_id] = (regel.tekst, f"teruggezet naar schone tekst: {reden}")
                    mislukt.append(regel)
        return mislukt

    print(f"Ruis toepassen op {len(te_bewerken)} van {len(regels)} SOEP-regels...")
    mislukt = verwerk(te_bewerken)
    if mislukt:
        print(f"Tweede poging voor {len(mislukt)} regel(s)...")
        verwerk(mislukt)

    log = []
    for regel in regels:
        standaard = (
            "overgeslagen: brieftekst"
            if regel.soep in ONDERDELEN_ZONDER_RUIS or regel.uit_brief
            else "geen ruis geloot"
        )
        nieuw, status = resultaat.get(regel.regel_id, (regel.tekst, standaard))
        log.append({
            "Regel-ID": regel.regel_id,
            "Excelrij Journaal": regel.excelrij,
            "Contact-ID": regel.contact_id,
            "SOEP": regel.soep,
            "Gelote ruistypen": ", ".join(regel.ruistypen),
            "Schone tekst": regel.tekst,
            "Tekst met ruis": nieuw,
            "Status": status,
        })
    return log


# ---------------------------------------------------------------------------
# Opslaan
# ---------------------------------------------------------------------------

def schrijf_ruisdossier(dossierpad: Path, log: list[dict], uitvoerpad: Path) -> None:
    """Zet per consult de S, O, E en P (met ruis) weer onder elkaar in de SOEP-cel."""
    werkboek = load_workbook(dossierpad)
    werkblad = werkboek["Journaal"]
    soep_kolom = zoek_journaalkolommen(werkblad)["SOEP"]
    per_rij: dict[int, list[str]] = {}
    for regel in log:
        per_rij.setdefault(regel["Excelrij Journaal"], []).append(
            f"{regel['SOEP']}: {regel['Tekst met ruis']}"
        )
    for rij, onderdelen in per_rij.items():
        werkblad.cell(rij, soep_kolom).value = "\n".join(onderdelen)
    werkboek.save(uitvoerpad)


def schrijf_log(log: list[dict], instellingen: RuisInstellingen, dossierpad: Path, logpad: Path) -> None:
    samenvatting = pd.DataFrame(
        [{"Ruistype": r.naam, "Kans": r.kans,
          "Aantal regels geloot": sum(r.naam in regel["Gelote ruistypen"].split(", ") for regel in log)}
         for r in instellingen.ruistypen]
    )
    algemeen = pd.DataFrame([
        {"Onderdeel": "Schoon dossier", "Waarde": dossierpad.name},
        {"Onderdeel": "Model", "Waarde": instellingen.model},
        {"Onderdeel": "Seed", "Waarde": instellingen.seed},
        {"Onderdeel": "Aantal SOEP-regels", "Waarde": len(log)},
        {"Onderdeel": "Regels met ruis toegepast", "Waarde": sum(r["Status"] == "toegepast" for r in log)},
        {"Onderdeel": "Regels teruggezet", "Waarde": sum(r["Status"].startswith("teruggezet") for r in log)},
        {"Onderdeel": "Aangemaakt op", "Waarde": datetime.now().strftime("%d-%m-%Y %H:%M")},
    ])
    with pd.ExcelWriter(logpad, engine="openpyxl") as writer:
        algemeen.to_excel(writer, sheet_name="Samenvatting", index=False)
        samenvatting.to_excel(writer, sheet_name="Samenvatting", index=False, startrow=len(algemeen) + 2)
        pd.DataFrame(log).to_excel(writer, sheet_name="Regels", index=False)
        blad = writer.book["Regels"]
        for kolom, breedte in {"A": 10, "B": 10, "C": 11, "D": 6, "E": 30, "F": 60, "G": 60, "H": 40}.items():
            blad.column_dimensions[kolom].width = breedte
        writer.book["Samenvatting"].column_dimensions["A"].width = 28
        writer.book["Samenvatting"].column_dimensions["B"].width = 50


def zoek_schoon_dossier(map_: Path) -> Path:
    kandidaten = [
        p for p in map_.glob("synthetisch_epd*.xlsx")
        if "_ruis" not in p.stem and not p.name.startswith("~$")
    ]
    if len(kandidaten) == 1:
        return kandidaten[0]
    if not kandidaten:
        raise FileNotFoundError(
            "Geen schoon synthetisch_epd*.xlsx gevonden. Vul de bestandsnaam in bij 'dossier' "
            f"in {SETTINGS_BESTANDSNAAM} (tabblad Algemeen)."
        )
    raise ValueError(
        "Meerdere schone dossiers gevonden: " + ", ".join(p.name for p in kandidaten)
        + f". Vul de juiste bestandsnaam in bij 'dossier' in {SETTINGS_BESTANDSNAAM} (tabblad Algemeen)."
    )


def zoek_schone_dossiers(map_: Path) -> list[Path]:
    """Alle schone dossiers in een map (zonder '_ruis' en zonder ruislog)."""
    paden = sorted(
        p for p in map_.glob("synthetisch_epd*.xlsx")
        if "_ruis" not in p.stem and not p.name.startswith("~$")
    )
    if not paden:
        raise FileNotFoundError(f"Geen schone synthetisch_epd*.xlsx gevonden in {map_}.")
    return paden


def verwerk_dossier(client, instellingen: RuisInstellingen, dossierpad: Path) -> int:
    """Voeg ruis toe aan één dossier. Geeft het aantal teruggezette regels terug."""
    regels = lees_soepregels(dossierpad)
    loot_ruistypen(regels, instellingen)

    print(f"\nDossier: {dossierpad.name}")
    for ruistype in instellingen.ruistypen:
        aantal = sum(ruistype.naam in r.ruistypen for r in regels)
        print(f"  {ruistype.naam:<20} kans {ruistype.kans:.2f} -> {aantal} van {len(regels)} regels")

    log = pas_ruis_toe(client, instellingen, regels)

    tijdstip = datetime.now().strftime("%Y%m%d_%H%M%S")
    uitvoerpad = dossierpad.with_name(f"{dossierpad.stem}_ruis_{tijdstip}.xlsx")
    logpad = dossierpad.with_name(f"ruislog_{dossierpad.stem}_{tijdstip}.xlsx")
    schrijf_ruisdossier(dossierpad, log, uitvoerpad)
    schrijf_log(log, instellingen, dossierpad, logpad)

    teruggezet = sum(r["Status"].startswith("teruggezet") for r in log)
    print(f"Klaar: {uitvoerpad.name}")
    print(f"Log:   {logpad.name}")
    if teruggezet:
        print(f"Let op: {teruggezet} regel(s) teruggezet naar de schone tekst; zie het log.")
    return teruggezet


def main() -> int:
    parser = argparse.ArgumentParser(description="Voeg documentatieruis toe aan schone synthetische dossiers.")
    parser.add_argument("--record", type=Path, action="append", default=[],
                        help="Pad naar een schoon synthetisch_epd*.xlsx; mag vaker")
    parser.add_argument("--map", type=Path,
                        help="Map met schone dossiers; alle synthetisch_epd*.xlsx zonder '_ruis' krijgen ruis")
    parser.add_argument("--settings", type=Path, help=f"Pad naar {SETTINGS_BESTANDSNAAM}")
    argumenten = parser.parse_args()

    map_ = Path(__file__).resolve().parent
    instellingen = lees_ruisinstellingen(argumenten.settings or map_ / SETTINGS_BESTANDSNAAM)
    if argumenten.record:
        dossierpaden = argumenten.record
    elif argumenten.map:
        dossierpaden = zoek_schone_dossiers(argumenten.map)
    elif instellingen.dossier:
        dossierpad = Path(instellingen.dossier)
        if not dossierpad.is_absolute():
            dossierpad = map_ / dossierpad
        if dossierpad.suffix.lower() != ".xlsx":
            dossierpad = dossierpad.with_name(dossierpad.name + ".xlsx")
        if not dossierpad.exists():
            raise FileNotFoundError(
                f"Het dossier uit {SETTINGS_BESTANDSNAAM} (tabblad Algemeen) bestaat niet: {dossierpad}"
            )
        dossierpaden = [dossierpad]
    else:
        dossierpaden = [zoek_schoon_dossier(map_)]

    print(f"{len(dossierpaden)} dossier(s) krijgen ruis:")
    for pad in dossierpaden:
        print(f"  - {pad.name}")

    if any(r.kans > 0 for r in instellingen.ruistypen):
        api_key = getpass("Plak hier je API-key en druk op Enter: ").strip()
        if not api_key:
            raise ValueError("Er is geen API-key ingevoerd.")
        from openai import OpenAI
        client = OpenAI(api_key=api_key)
    else:
        client = None
        print("Alle kansen staan op 0; de dossiers blijven schoon.")

    mislukt = []
    for pad in dossierpaden:
        try:
            verwerk_dossier(client, instellingen, pad)
        except Exception as fout:
            mislukt.append((pad, fout))
            print(f"Mislukt: {pad.name}: {fout}")

    print(f"\nGelukt: {len(dossierpaden) - len(mislukt)}, mislukt: {len(mislukt)}.")
    for pad, fout in mislukt:
        print(f"  - {pad.name}: {fout}")
    return 1 if mislukt else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as fout:
        print(f"Ruis kon niet worden toegevoegd: {fout}", file=sys.stderr)
        raise SystemExit(2)
