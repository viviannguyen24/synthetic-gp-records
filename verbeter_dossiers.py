"""Verbeter synthetische huisartsdossiers op basis van de fails uit de LLM-checks.

Werkwijze per dossier (één ronde per keer):
1. Het script zoekt de nieuwste versie van ieder dossier in de map en het
   bijbehorende resultaat van llm_checks.py (llm_checks_<dossier>_<tijdstip>.xlsx).
2. Het leest de criteria met uitkomst Fail en stuurt die samen met het dossier
   naar het model. Het model geeft een lijst met gerichte wijzigingen terug:
   per tabel en rij welke kolom een nieuwe waarde krijgt, of welke rij erbij
   komt of vervalt. Per fail legt het model uit wat het heeft gedaan.
3. Python controleert iedere wijziging (bestaande rij en kolom, toegestane
   waarden, datums als DD-MM-JJJJ, geen wijziging van vaste gegevens) en
   voert alleen goedgekeurde wijzigingen door.
4. Het verbeterde dossier wordt opgeslagen als nieuwe versie (_v1, _v2, ...)
   met dezelfde opmaak. Daarnaast komt er een verbeterlog met per fail de aanpak
   en per wijziging de oude en nieuwe tekst.
5. De vorige versie en zijn LLM-resultaat gaan naar de submap 'eerdere_versies'.
   Zo staat in de map steeds alleen de nieuwste versie van ieder dossier en
   werken llm_checks.py, quality_checks_complete.py en voeg_ruis_toe.py zonder
   aanpassing op de nieuwste versies.

Vaste onderdelen die niet mogen veranderen, omdat ze uit de instellingen komen:
het aantal contacten in het journaal en hun Contact-ID, de episodes (naam en
volgorde) en de vaste patiëntgegevens (ID, geboortedatum, leeftijd, geslacht,
dossierperiode). Is een fail alleen zo op te lossen, dan blijft hij staan en
staat de reden in het log.

Gebruik (alle dossiers in de map van dit script):

    python verbeter_dossiers.py

Andere map of losse dossiers:

    python verbeter_dossiers.py --map "pad/naar/map"
    python verbeter_dossiers.py --record synthetisch_epd_P01_..._v1.xlsx

Daarna draai je llm_checks.py opnieuw op de nieuwe versies (het script print
aan het eind welke dat zijn) en zo nodig nog een ronde.
"""

from __future__ import annotations

import argparse
import difflib
import json
import re
import shutil
import sys
import threading
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from getpass import getpass
from pathlib import Path
from typing import Literal

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

MODEL_NAAM = "gpt-5.6"
API_TIMEOUT_SECONDEN = 1800
API_HERHAALPOGINGEN = 1
MAP_EERDERE_VERSIES = "eerdere_versies"

VERSIE_PATROON = re.compile(r"^(?P<basis>.+?)(?:_v(?P<versie>\d+))?$")
LLM_TIJDSTIP_PATROON = re.compile(r"^\d{8}_\d{6}\.xlsx$")
DATUM_PATROON = re.compile(r"^\d{2}-\d{2}-\d{4}$")

# ---------------------------------------------------------------------------
# Opbouw van het dossier (gelijk aan generate_soep_epd_zonder_ruis.py)
# ---------------------------------------------------------------------------

JOURNAAL_KOLOMMEN = ["Contact-ID", "Datum", "Zorgverlener", "Contactvorm", "Episode", "SOEP"]
JOURNAAL_BREEDTES = [11, 12, 17, 16, 28, 100]
EERSTE_ZIJKOLOM = len(JOURNAAL_KOLOMMEN) + 2  # 1-gebaseerd; één lege kolom ertussen
ZIJ_BREEDTES = [24, 14, 22, 32, 14, 14, 12, 30, 100, 14]

# (sleutel, titel in het dossier, kolommen, titelkleur, kopkleur)
ZIJTABELLEN = [
    ("medicatie", "MEDICATIELIJST",
     ["Geneesmiddel", "Sterkte", "Dosering", "Indicatie", "Startdatum", "Einddatum", "Status"],
     "548235", "70AD47"),
    ("correspondentie", "CORRESPONDENTIE – VERWIJS-, SPECIALISTEN-, SEH- EN ONTSLAGBRIEVEN",
     ["Traject-ID", "Datum", "Type", "Specialisme", "Episode", "Van", "Aan", "Onderwerp", "Brieftekst"],
     "7030A0", "9E66B4"),
    ("allergieen", "ALLERGIEËN",
     ["Allergeen", "Type", "Reactie", "Ernst", "Registratiedatum", "Status"],
     "C65911", "ED7D31"),
    ("laboratorium", "LABORATORIUMAANVRAGEN EN -UITSLAGEN",
     ["Aanvraag-ID", "Datum", "Episode", "Bepaling", "Waarde", "Eenheid", "Referentiewaarde", "Afwijking"],
     "2F5597", "4472C4"),
    ("microbiologie", "MICROBIOLOGIE",
     ["Afnamedatum", "Datum uitslag", "Episode", "Materiaal", "Uitslag", "Kweekverslag"],
     "008C95", "00A6B2"),
    ("vitale_parameters", "VITALE PARAMETERS",
     ["Datum", "Contact-ID", "Episode", "Parameter", "Waarde", "Eenheid"],
     "A50021", "C00000"),
]
ZIJTABEL = {sleutel: (titel, kolommen, tk, kk) for sleutel, titel, kolommen, tk, kk in ZIJTABELLEN}

PATIENT_KOLOMMEN = ["Onderdeel", "Waarde"]
EPISODE_KOLOMMEN = ["Volgorde", "Episode", "ICPC-code", "Startdatum", "Einddatum", "Status"]

ALLE_KOLOMMEN = {
    "patientgegevens": PATIENT_KOLOMMEN,
    "episodelijst": EPISODE_KOLOMMEN,
    "journaal": JOURNAAL_KOLOMMEN,
    **{sleutel: kolommen for sleutel, (_, kolommen, _, _) in ZIJTABEL.items()},
}
TABELNAMEN = list(ALLE_KOLOMMEN)

VITALE_PARAMETER_EENHEDEN = {
    "Bloeddruk": "mmHg",
    "Hartfrequentie": "slagen/min",
    "Ademhalingsfrequentie": "/min",
    "Temperatuur": "°C",
    "Zuurstofsaturatie": "%",
    "Lichaamsgewicht": "kg",
    "Lengte": "cm",
    "BMI": "kg/m²",
    "Buikomtrek": "cm",
}

# Toegestane waarden per (tabel, kolom).
VASTE_WAARDEN = {
    ("journaal", "Zorgverlener"): ["Huisarts", "POH-S", "POH-GGZ", "Doktersassistente"],
    ("journaal", "Contactvorm"): ["Praktijkconsult", "Telefonisch", "Huisbezoek", "Administratief"],
    ("episodelijst", "Status"): ["Actief", "Afgesloten"],
    ("medicatie", "Status"): ["Actief", "Gestopt", "Eenmalig"],
    ("correspondentie", "Type"): ["Verwijsbrief", "Specialistenbrief", "SEH-brief", "Ontslagbrief"],
    ("allergieen", "Type"): ["Geneesmiddel", "Voedsel", "Omgeving", "Overig"],
    ("allergieen", "Ernst"): ["Mild", "Matig", "Ernstig", "Onbekend"],
    ("allergieen", "Status"): ["Actief", "Inactief"],
    ("laboratorium", "Afwijking"): ["Laag", "Normaal", "Hoog", "Niet van toepassing"],
    ("microbiologie", "Uitslag"): ["Positief", "Negatief", "Gemengde flora"],
    ("vitale_parameters", "Parameter"): list(VITALE_PARAMETER_EENHEDEN),
}
VASTE_PATIENTGEGEVENS = {
    "Patiënt-ID", "Geboortedatum", "Leeftijd einde dossierperiode", "Formeel geslacht", "Dossierperiode",
}
# Tabellen waarin geen rijen bij mogen of weg mogen.
VASTE_RIJEN = {"patientgegevens", "episodelijst", "journaal"}
# Kolommen die niet mogen veranderen.
VASTE_KOLOMMEN = {
    ("patientgegevens", "Onderdeel"),
    ("episodelijst", "Volgorde"),
    ("episodelijst", "Episode"),
    ("journaal", "Contact-ID"),
}
DATUMKOLOMMEN = {
    "Datum", "Startdatum", "Einddatum", "Registratiedatum", "Afnamedatum", "Datum uitslag",
}
# Kolommen die leeg mogen zijn.
MAG_LEEG = {"Einddatum"}


# ---------------------------------------------------------------------------
# Dossier lezen
# ---------------------------------------------------------------------------

def celtekst(waarde) -> str:
    if waarde is None:
        return ""
    if isinstance(waarde, float) and waarde.is_integer():
        return str(int(waarde))
    if isinstance(waarde, datetime):
        return waarde.strftime("%d-%m-%Y")
    return str(waarde).strip()


def zoek_kopregel(blad, eerste_kop: str) -> int:
    for rij in range(1, min(blad.max_row, 20) + 1):
        if celtekst(blad.cell(rij, 1).value) == eerste_kop:
            return rij
    raise ValueError(f"Kopregel '{eerste_kop}' niet gevonden op tabblad {blad.title}.")


def lees_tabel(blad, kopregel: int, eerste_kolom: int, kolommen: list[str]) -> list[dict]:
    """Lees rijen onder een kopregel tot de eerste volledig lege rij."""
    gevonden = [celtekst(blad.cell(kopregel, eerste_kolom + i).value) for i in range(len(kolommen))]
    if gevonden != kolommen:
        raise ValueError(
            f"Onverwachte kolommen op tabblad {blad.title}, rij {kopregel}: {gevonden}. "
            f"Verwacht: {kolommen}."
        )
    rijen = []
    rij = kopregel + 1
    while rij <= blad.max_row:
        waarden = {k: blad.cell(rij, eerste_kolom + i).value for i, k in enumerate(kolommen)}
        if not any(celtekst(w) for w in waarden.values()):
            break
        rijen.append(waarden)
        rij += 1
    return rijen


def lees_dossier(pad: Path) -> dict[str, list[dict]]:
    werkboek = load_workbook(pad)
    for naam in ("Patiëntgegevens", "Episodelijst", "Journaal"):
        if naam not in werkboek.sheetnames:
            raise ValueError(f"Tabblad '{naam}' ontbreekt in {pad.name}.")

    tabellen: dict[str, list[dict]] = {}
    blad = werkboek["Patiëntgegevens"]
    tabellen["patientgegevens"] = lees_tabel(blad, zoek_kopregel(blad, "Onderdeel"), 1, PATIENT_KOLOMMEN)
    blad = werkboek["Episodelijst"]
    tabellen["episodelijst"] = lees_tabel(blad, zoek_kopregel(blad, "Volgorde"), 1, EPISODE_KOLOMMEN)
    blad = werkboek["Journaal"]
    tabellen["journaal"] = lees_tabel(blad, 1, 1, JOURNAAL_KOLOMMEN)

    titels = {}
    for rij in range(1, blad.max_row + 1):
        waarde = celtekst(blad.cell(rij, EERSTE_ZIJKOLOM).value)
        for sleutel, (titel, _, _, _) in ZIJTABEL.items():
            if waarde == titel:
                titels[sleutel] = rij
    for sleutel, (titel, kolommen, _, _) in ZIJTABEL.items():
        if sleutel not in titels:
            raise ValueError(
                f"Tabel '{titel}' niet gevonden op het tabblad Journaal van {pad.name}. "
                "Is dit dossier met een oudere versie van het generatiescript gemaakt?"
            )
        tabellen[sleutel] = lees_tabel(blad, titels[sleutel] + 1, EERSTE_ZIJKOLOM, kolommen)
    return tabellen


# ---------------------------------------------------------------------------
# Dossier schrijven (zelfde opmaak als het generatiescript)
# ---------------------------------------------------------------------------

def schat_rijhoogte(tekst: str, kolombreedte: int, regelhoogte: float = 15) -> float:
    tekens_per_regel = max(kolombreedte - 2, 10)
    aantal = sum(max(1, -(-len(regel) // tekens_per_regel)) for regel in tekst.split("\n"))
    return regelhoogte * aantal


def schrijf_dossier(tabellen: dict[str, list[dict]], pad: Path) -> None:
    werkboek = Workbook()
    werkboek.remove(werkboek.active)
    wit_vet = Font(bold=True, color="FFFFFF")
    midden = Alignment(horizontal="center", vertical="center")
    terugloop = Alignment(wrap_text=True, vertical="top")

    def vul(kleur: str) -> PatternFill:
        return PatternFill("solid", fgColor=kleur)

    # --- Patiëntgegevens ---
    blad = werkboek.create_sheet("Patiëntgegevens")
    patient = tabellen["patientgegevens"]
    blad.merge_cells("A1:B1")
    blad["A1"] = "PATIËNT- EN ACHTERGRONDGEGEVENS"
    blad["A1"].font = Font(bold=True, color="FFFFFF", size=14)
    blad["A1"].fill = vul("1F4E78")
    blad["A1"].alignment = Alignment(horizontal="center")
    for i, kop in enumerate(PATIENT_KOLOMMEN, start=1):
        cel = blad.cell(3, i, kop)
        cel.font, cel.fill, cel.alignment = wit_vet, vul("5B9BD5"), midden
    for r, rij in enumerate(patient, start=4):
        a = blad.cell(r, 1, rij["Onderdeel"])
        b = blad.cell(r, 2, rij["Waarde"])
        a.font, a.fill = Font(bold=True, color="1F1F1F"), vul("DDEBF7")
        b.fill = vul("FFF2CC")
        a.alignment = b.alignment = terugloop
    blad.freeze_panes = "A4"
    blad.auto_filter.ref = f"A3:B{len(patient) + 3}"
    blad.column_dimensions["A"].width = 32
    blad.column_dimensions["B"].width = 85

    # --- Episodelijst ---
    blad = werkboek.create_sheet("Episodelijst")
    episodes = tabellen["episodelijst"]
    blad.merge_cells("A1:F1")
    blad["A1"] = "EPISODE-/PROBLEEMLIJST"
    blad["A1"].font = Font(bold=True, color="FFFFFF", size=14)
    blad["A1"].fill = vul("1F4E78")
    blad["A1"].alignment = Alignment(horizontal="center")
    for i, kop in enumerate(EPISODE_KOLOMMEN, start=1):
        cel = blad.cell(3, i, kop)
        cel.font, cel.fill, cel.alignment = wit_vet, vul("5B9BD5"), midden
    for r, rij in enumerate(episodes, start=4):
        for i, kop in enumerate(EPISODE_KOLOMMEN, start=1):
            cel = blad.cell(r, i, rij[kop])
            cel.alignment = (
                Alignment(horizontal="center", vertical="top") if i in (1, 3, 6) else terugloop
            )
    blad.freeze_panes = "A4"
    blad.auto_filter.ref = f"A3:F{len(episodes) + 3}"
    for kolom, breedte in {"A": 10, "B": 32, "C": 13, "D": 14, "E": 14, "F": 14}.items():
        blad.column_dimensions[kolom].width = breedte

    # --- Journaal ---
    blad = werkboek.create_sheet("Journaal")
    journaal = tabellen["journaal"]
    for i, kop in enumerate(JOURNAAL_KOLOMMEN, start=1):
        cel = blad.cell(1, i, kop)
        cel.font, cel.fill, cel.alignment = wit_vet, vul("1F4E78"), midden
    for r, rij in enumerate(journaal, start=2):
        for i, kop in enumerate(JOURNAAL_KOLOMMEN, start=1):
            blad.cell(r, i, rij[kop]).alignment = terugloop
        blad.row_dimensions[r].height = schat_rijhoogte(celtekst(rij["SOEP"]), JOURNAAL_BREEDTES[-1])
    blad.freeze_panes = "A2"
    blad.auto_filter.ref = f"A1:{get_column_letter(len(JOURNAAL_KOLOMMEN))}{len(journaal) + 1}"
    for i, breedte in enumerate(JOURNAAL_BREEDTES, start=1):
        blad.column_dimensions[get_column_letter(i)].width = breedte
    for i, breedte in enumerate(ZIJ_BREEDTES):
        blad.column_dimensions[get_column_letter(EERSTE_ZIJKOLOM + i)].width = breedte

    def laatste(aantal: int) -> int:
        return EERSTE_ZIJKOLOM + aantal - 1

    briefkolommen = len(ZIJTABEL["correspondentie"][1])
    titelrij = 1
    for sleutel, titel, kolommen, titelkleur, kopkleur in ZIJTABELLEN:
        rijen = tabellen[sleutel]
        breedte = briefkolommen if sleutel == "microbiologie" else len(kolommen)
        blad.merge_cells(start_row=titelrij, start_column=EERSTE_ZIJKOLOM,
                         end_row=titelrij, end_column=laatste(breedte))
        cel = blad.cell(titelrij, EERSTE_ZIJKOLOM, titel)
        cel.font, cel.fill, cel.alignment = wit_vet, vul(titelkleur), Alignment(horizontal="center")
        for i, kop in enumerate(kolommen):
            cel = blad.cell(titelrij + 1, EERSTE_ZIJKOLOM + i, kop)
            cel.font, cel.fill, cel.alignment = wit_vet, vul(kopkleur), midden
        for r, rij in enumerate(rijen, start=titelrij + 2):
            for i, kop in enumerate(kolommen):
                blad.cell(r, EERSTE_ZIJKOLOM + i, rij[kop]).alignment = terugloop
        eindrij = titelrij + 1 + len(rijen)
        if sleutel == "microbiologie":
            verslag = EERSTE_ZIJKOLOM + kolommen.index("Kweekverslag")
            verslag_breedte = sum(ZIJ_BREEDTES[verslag - EERSTE_ZIJKOLOM: briefkolommen])
            for r in range(titelrij + 1, eindrij + 1):
                blad.merge_cells(start_row=r, start_column=verslag, end_row=r, end_column=laatste(briefkolommen))
            for r in range(titelrij + 2, eindrij + 1):
                cel = blad.cell(r, verslag)
                cel.font = Font(name="Courier New", size=9)
                cel.alignment = terugloop
                blad.row_dimensions[r].height = schat_rijhoogte(celtekst(cel.value), verslag_breedte, 12)
        titelrij = eindrij + 3

    werkboek.save(pad)


# ---------------------------------------------------------------------------
# LLM-resultaat lezen
# ---------------------------------------------------------------------------

class Fail(BaseModel):
    nr: str
    criterium: str
    toelichting: str


def lees_fails(pad: Path) -> tuple[list[Fail], int]:
    """Geef de fails en het aantal niet-uitgevoerde criteria terug."""
    blad = load_workbook(pad, data_only=True)["Resultaten"]
    kop = [celtekst(c.value) for c in blad[1]]
    k = {naam: kop.index(naam) for naam in ("Nr", "Criterium", "Uitkomst", "Toelichting")}
    fails, niet_uitgevoerd = [], 0
    for rij in blad.iter_rows(min_row=2, values_only=True):
        uitkomst = celtekst(rij[k["Uitkomst"]])
        if uitkomst == "Fail":
            fails.append(Fail(nr=celtekst(rij[k["Nr"]]), criterium=celtekst(rij[k["Criterium"]]),
                              toelichting=celtekst(rij[k["Toelichting"]])))
        elif uitkomst == "Niet uitgevoerd":
            niet_uitgevoerd += 1
    return fails, niet_uitgevoerd


# ---------------------------------------------------------------------------
# Prompt en uitvoermodel
# ---------------------------------------------------------------------------

class KolomWaarde(BaseModel):
    kolom: str = Field(description="Exacte kolomnaam uit de tabel")
    waarde: str = Field(description="Nieuwe waarde van de cel, als tekst")


class Wijziging(BaseModel):
    tabel: Literal[
        "patientgegevens", "episodelijst", "journaal", "medicatie", "correspondentie",
        "allergieen", "laboratorium", "microbiologie", "vitale_parameters",
    ]
    actie: Literal["wijzigen", "toevoegen", "verwijderen"]
    rij_id: str = Field(description="Rij-ID uit de invoer, bijvoorbeeld R12; leeg bij toevoegen")
    velden: list[KolomWaarde] = Field(
        description="Bij wijzigen alleen de kolommen die veranderen; bij toevoegen alle kolommen; "
                    "bij verwijderen leeg"
    )
    criteria: list[str] = Field(description="Nummers van de fails die deze wijziging oplost, bijvoorbeeld L21")
    toelichting: str = Field(description="Korte uitleg van de wijziging")


class AanpakFail(BaseModel):
    nr: str = Field(description="Nummer van de fail, bijvoorbeeld L21")
    aangepast: bool = Field(description="True als de fout met de wijzigingen is opgelost")
    toelichting: str = Field(
        description="Wat er is aangepast, of waarom niet (bijvoorbeeld onterechte fail, of alleen op te "
                    "lossen door een contact toe te voegen)"
    )


class Verbetering(BaseModel):
    aanpak_per_fail: list[AanpakFail]
    wijzigingen: list[Wijziging]


SYSTEEMPROMPT = """
Je bent een ervaren Nederlandse huisarts. Je verbetert een synthetisch (fictief)
huisartsdossier. Een eerdere beoordeling heeft fouten (fails) gevonden; die
staan hieronder met de toelichting van de beoordelaar. Het dossier krijg je als
tabellen in JSON, met een rij-ID per rij.

Werkwijze
- Los alleen de genoemde fails op. Verander niets anders aan het dossier.
- Geef gerichte wijzigingen terug: per tabel en rij-ID welke kolommen een
  nieuwe waarde krijgen, of welke rij erbij komt of vervalt.
- Bij een tekstcel (SOEP, brieftekst, kweekverslag) geef je de volledige
  nieuwe celtekst terug, waarin alleen het foute deel is aangepast. De rest
  van de tekst blijft letterlijk gelijk, inclusief de labels S:, O:, E:, P:,
  de kopregel van een postverwerking en de regeleinden.
- Houd het dossier consistent. Verander je iets in een notitie dat ook in een
  tabel staat (medicatie, laboratorium, brief, allergie, vitale parameters),
  pas die tabel dan ook aan, en andersom. De O van een postverwerking is de
  conclusie en het beleid uit de brief: verander je de brief, pas die O dan
  ook aan.
- Schrijf in dezelfde stijl als de rest van het dossier (telegramstijl in
  notities, volledige zinnen in brieven) en zonder spel- of typefouten.
- Datums altijd als DD-MM-JJJJ.
- Een nieuwe laboratoriumregel krijgt dezelfde eenheid en referentiewaarde
  als bestaande regels van dezelfde bepaling, en een Afwijking die klopt met
  die referentiewaarde.

Niet toegestaan (deze onderdelen komen uit de instellingen):
- contacten in het journaal toevoegen of verwijderen, of een Contact-ID wijzigen;
- episodes toevoegen of verwijderen, of de naam of volgorde van een episode
  wijzigen;
- de vaste patiëntgegevens wijzigen: Patiënt-ID, geboortedatum, leeftijd,
  geslacht en dossierperiode.
Is een fail alleen op te lossen met zo'n wijziging, laat hem dan staan en leg
in aanpak_per_fail uit waarom.

Vind je een fail onterecht, verander dan niets en leg uit waarom. Geef voor
iedere fail precies één regel in aanpak_per_fail.

Toegestane waarden
{vaste_waarden}
""".strip()


def maak_systeemprompt() -> str:
    regels = [f"- {tabel}.{kolom}: {', '.join(waarden)}" for (tabel, kolom), waarden in VASTE_WAARDEN.items()]
    return SYSTEEMPROMPT.format(vaste_waarden="\n".join(regels))


def dossier_als_json(tabellen: dict[str, list[dict]]) -> str:
    uitvoer = {
        tabel: [{"rij_id": f"R{i}", **{k: celtekst(v) for k, v in rij.items()}}
                for i, rij in enumerate(rijen, start=1)]
        for tabel, rijen in tabellen.items()
    }
    return json.dumps(uitvoer, ensure_ascii=False, indent=1)


def fails_als_tekst(fails: list[Fail]) -> str:
    return "\n\n".join(f"{f.nr}: {f.criterium}\nToelichting beoordelaar: {f.toelichting}" for f in fails)


def vraag_verbetering(client, tabellen, fails) -> tuple[Verbetering, object]:
    response = client.responses.parse(
        model=MODEL_NAAM,
        input=[
            {"role": "system", "content": maak_systeemprompt()},
            {"role": "user", "content": "FAILS\n\n" + fails_als_tekst(fails)
                                        + "\n\nDOSSIER\n\n" + dossier_als_json(tabellen)},
        ],
        text_format=Verbetering,
    )
    if response.output_parsed is None:
        raise RuntimeError("Geen bruikbaar antwoord van het model ontvangen.")
    return response.output_parsed, getattr(response, "usage", None)


# ---------------------------------------------------------------------------
# Wijzigingen controleren en doorvoeren
# ---------------------------------------------------------------------------

def geldige_datum(tekst: str) -> bool:
    if not DATUM_PATROON.match(tekst):
        return False
    try:
        datetime.strptime(tekst, "%d-%m-%Y")
    except ValueError:
        return False
    return True


def controleer_velden(tabel: str, velden: dict[str, str], nieuw: bool) -> str | None:
    kolommen = ALLE_KOLOMMEN[tabel]
    onbekend = [k for k in velden if k not in kolommen]
    if onbekend:
        return f"onbekende kolom(men): {', '.join(onbekend)}"
    for kolom, waarde in velden.items():
        if not nieuw and (tabel, kolom) in VASTE_KOLOMMEN:
            return f"kolom {kolom} mag niet veranderen"
        toegestaan = VASTE_WAARDEN.get((tabel, kolom))
        if toegestaan and waarde not in toegestaan:
            return f"waarde '{waarde}' niet toegestaan in {kolom} ({', '.join(toegestaan)})"
        if kolom in DATUMKOLOMMEN and waarde and not geldige_datum(waarde):
            return f"ongeldige datum in {kolom}: '{waarde}' (verwacht DD-MM-JJJJ)"
        if kolom in DATUMKOLOMMEN and not waarde and kolom not in MAG_LEEG:
            return f"{kolom} mag niet leeg zijn"
    return None


def rijlabel(tabel: str, rij: dict) -> str:
    """Herkenbare omschrijving van een rij voor het log."""
    sleutelkolom = {
        "patientgegevens": "Onderdeel", "episodelijst": "Episode", "journaal": "Contact-ID",
        "medicatie": "Geneesmiddel", "correspondentie": "Type", "allergieen": "Allergeen",
        "laboratorium": "Bepaling", "microbiologie": "Materiaal", "vitale_parameters": "Parameter",
    }[tabel]
    delen = [celtekst(rij.get(sleutelkolom))]
    for extra in ("Datum", "Startdatum", "Afnamedatum", "Traject-ID", "Contact-ID"):
        if extra in rij and extra != sleutelkolom and celtekst(rij.get(extra)):
            delen.append(celtekst(rij[extra]))
            break
    return " ".join(d for d in delen if d)


def verschil(oud: str, nieuw: str) -> str:
    """Korte weergave van wat er in een tekst is weggehaald (-) en toegevoegd (+)."""
    a, b = oud.split(), nieuw.split()
    delen = []
    for code, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if code in ("replace", "delete"):
            delen.append("- " + " ".join(a[i1:i2]))
        if code in ("replace", "insert"):
            delen.append("+ " + " ".join(b[j1:j2]))
    return "\n".join(delen)


def datumsleutel(tekst: str):
    try:
        return datetime.strptime(celtekst(tekst), "%d-%m-%Y")
    except ValueError:
        return datetime.max


def voer_wijzigingen_door(tabellen, verbetering: Verbetering):
    """Geef (nieuwe tabellen, doorgevoerde wijzigingen, afgewezen wijzigingen) terug."""
    nieuw = {t: {f"R{i}": dict(rij) for i, rij in enumerate(rijen, start=1)} for t, rijen in tabellen.items()}
    toegevoegd = {t: [] for t in tabellen}
    doorgevoerd, afgewezen = [], []

    def wijs_af(w: Wijziging, reden: str) -> None:
        afgewezen.append({"Tabel": w.tabel, "Actie": w.actie, "Rij-ID": w.rij_id,
                          "Velden": "; ".join(f"{v.kolom} = {v.waarde}" for v in w.velden),
                          "Criteria": ", ".join(w.criteria), "Reden afwijzing": reden})

    for w in verbetering.wijzigingen:
        velden = {v.kolom: v.waarde.strip() for v in w.velden}
        rijen = nieuw[w.tabel]
        if w.actie in ("toevoegen", "verwijderen") and w.tabel in VASTE_RIJEN:
            wijs_af(w, f"in {w.tabel} mogen geen rijen worden toegevoegd of verwijderd")
            continue
        if w.actie == "toevoegen":
            if w.tabel == "vitale_parameters" and velden.get("Parameter") in VITALE_PARAMETER_EENHEDEN:
                velden["Eenheid"] = VITALE_PARAMETER_EENHEDEN[velden["Parameter"]]
            volledig = {k: velden.get(k, "") for k in ALLE_KOLOMMEN[w.tabel]}
            reden = controleer_velden(w.tabel, velden, nieuw=True) or controleer_velden(w.tabel, volledig, nieuw=True)
            if reden:
                wijs_af(w, reden)
                continue
            toegevoegd[w.tabel].append(volledig)
            doorgevoerd.append({"Tabel": w.tabel, "Actie": "toevoegen", "Rij": rijlabel(w.tabel, volledig),
                                "Kolom": "", "Oude waarde": "",
                                "Nieuwe waarde": "\n".join(f"{k}: {v}" for k, v in volledig.items() if v),
                                "Verschil": "", "Criteria": ", ".join(w.criteria), "Toelichting": w.toelichting})
            continue
        if w.rij_id not in rijen:
            wijs_af(w, f"rij {w.rij_id} bestaat niet (meer) in {w.tabel}")
            continue
        rij = rijen[w.rij_id]
        if w.actie == "verwijderen":
            del rijen[w.rij_id]
            doorgevoerd.append({"Tabel": w.tabel, "Actie": "verwijderen", "Rij": rijlabel(w.tabel, rij),
                                "Kolom": "", "Oude waarde": " | ".join(celtekst(v) for v in rij.values()),
                                "Nieuwe waarde": "", "Verschil": "",
                                "Criteria": ", ".join(w.criteria), "Toelichting": w.toelichting})
            continue
        # wijzigen
        if not velden:
            wijs_af(w, "geen velden opgegeven")
            continue
        if w.tabel == "patientgegevens" and celtekst(rij["Onderdeel"]) in VASTE_PATIENTGEGEVENS:
            wijs_af(w, f"'{celtekst(rij['Onderdeel'])}' is een vast patiëntgegeven")
            continue
        if w.tabel == "vitale_parameters" and velden.get("Parameter") in VITALE_PARAMETER_EENHEDEN:
            velden["Eenheid"] = VITALE_PARAMETER_EENHEDEN[velden["Parameter"]]
        reden = controleer_velden(w.tabel, velden, nieuw=False)
        if reden:
            wijs_af(w, reden)
            continue
        for kolom, waarde in velden.items():
            oud = celtekst(rij[kolom])
            if oud == waarde:
                continue
            rij[kolom] = waarde
            lang = "\n" in oud or len(oud) > 120
            doorgevoerd.append({"Tabel": w.tabel, "Actie": "wijzigen", "Rij": rijlabel(w.tabel, rij),
                                "Kolom": kolom, "Oude waarde": oud, "Nieuwe waarde": waarde,
                                "Verschil": verschil(oud, waarde) if lang else "",
                                "Criteria": ", ".join(w.criteria), "Toelichting": w.toelichting})

    resultaat = {t: list(rijen.values()) + toegevoegd[t] for t, rijen in nieuw.items()}
    # Zelfde volgorde als het generatiescript.
    sorteer = {
        "journaal": lambda r: datumsleutel(r["Datum"]),
        "correspondentie": lambda r: (datumsleutel(r["Datum"]), celtekst(r["Traject-ID"])),
        "laboratorium": lambda r: (datumsleutel(r["Datum"]), celtekst(r["Aanvraag-ID"]), celtekst(r["Bepaling"])),
        "microbiologie": lambda r: datumsleutel(r["Datum uitslag"]),
        "vitale_parameters": lambda r: (datumsleutel(r["Datum"]), celtekst(r["Contact-ID"]), celtekst(r["Parameter"])),
    }
    for tabel, sleutel in sorteer.items():
        resultaat[tabel].sort(key=sleutel)
    return resultaat, doorgevoerd, afgewezen


# ---------------------------------------------------------------------------
# Log
# ---------------------------------------------------------------------------

KOP = PatternFill("solid", fgColor="1F4E78")


def schrijf_blad(werkboek, naam, koppen, rijen, breedtes):
    blad = werkboek.create_sheet(naam)
    blad.append(koppen)
    for cel in blad[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = KOP
        cel.alignment = Alignment(vertical="center", wrap_text=True)
    for rij in rijen:
        blad.append(rij)
    for i, breedte in enumerate(breedtes, start=1):
        blad.column_dimensions[get_column_letter(i)].width = breedte
    for rij in blad.iter_rows(min_row=2):
        for cel in rij:
            cel.alignment = Alignment(wrap_text=True, vertical="top")
    blad.freeze_panes = "A2"
    return blad


def schrijf_log(pad, fails, verbetering, doorgevoerd, afgewezen, runinfo):
    werkboek = Workbook()
    werkboek.remove(werkboek.active)
    aanpak = {a.nr: a for a in verbetering.aanpak_per_fail}
    rijen = []
    for f in fails:
        a = aanpak.get(f.nr)
        aantal = sum(f.nr in [c.strip() for c in d["Criteria"].split(",")] for d in doorgevoerd)
        rijen.append([f.nr, f.criterium, f.toelichting,
                      ("Ja" if a.aangepast else "Nee") if a else "Niet besproken",
                      a.toelichting if a else "", aantal])
    blad = schrijf_blad(werkboek, "Fails", ["Nr", "Criterium", "Toelichting LLM-check", "Aangepast",
                                             "Aanpak", "Aantal wijzigingen"], rijen, [7, 50, 60, 11, 60, 11])
    kleur = {"Ja": "E2EFDA", "Nee": "F8CBAD", "Niet besproken": "EDEDED"}
    for rij in blad.iter_rows(min_row=2):
        if rij[3].value in kleur:
            rij[3].fill = PatternFill("solid", fgColor=kleur[rij[3].value])

    kolommen = ["Tabel", "Actie", "Rij", "Kolom", "Oude waarde", "Nieuwe waarde", "Verschil", "Criteria", "Toelichting"]
    schrijf_blad(werkboek, "Wijzigingen", kolommen, [[d[k] for k in kolommen] for d in doorgevoerd]
                 or [["-", "", "", "", "", "Geen wijzigingen doorgevoerd", "", "", ""]],
                 [16, 11, 24, 14, 60, 60, 40, 10, 40])
    kolommen = ["Tabel", "Actie", "Rij-ID", "Velden", "Criteria", "Reden afwijzing"]
    schrijf_blad(werkboek, "Afgewezen", kolommen, [[d[k] for k in kolommen] for d in afgewezen]
                 or [["-", "", "", "Geen wijzigingen afgewezen", "", ""]], [16, 11, 8, 70, 10, 50])
    schrijf_blad(werkboek, "Run", ["Onderdeel", "Waarde"], [[k, v] for k, v in runinfo.items()], [28, 90])
    werkboek.save(pad)


# ---------------------------------------------------------------------------
# Bestanden zoeken
# ---------------------------------------------------------------------------

def splits_versie(pad: Path) -> tuple[str, int]:
    m = VERSIE_PATROON.match(pad.stem)
    return m.group("basis"), int(m.group("versie") or 0)


def nieuwste_versies(map_: Path) -> list[Path]:
    """Per dossier alleen de hoogste versie (zonder _ruis)."""
    per_basis: dict[str, tuple[int, Path]] = {}
    for pad in map_.glob("synthetisch_epd*.xlsx"):
        if pad.name.startswith("~$") or "_ruis" in pad.stem:
            continue
        basis, versie = splits_versie(pad)
        if basis not in per_basis or versie > per_basis[basis][0]:
            per_basis[basis] = (versie, pad)
    return sorted(pad for _, pad in per_basis.values())


def zoek_llm_resultaat(dossierpad: Path) -> Path | None:
    """Nieuwste llm_checks_<dossier>_<JJJJMMDD_UUMMSS>.xlsx van precies deze versie."""
    prefix = f"llm_checks_{dossierpad.stem}_"
    kandidaten = [
        p for p in dossierpad.parent.glob(f"{prefix}*.xlsx")
        if LLM_TIJDSTIP_PATROON.match(p.name[len(prefix):])
    ]
    return max(kandidaten, key=lambda p: p.name) if kandidaten else None


# ---------------------------------------------------------------------------
# Start
# ---------------------------------------------------------------------------

_PRINTSLOT = threading.Lock()


def meld(label: str, bericht: str, fout: bool = False) -> None:
    with _PRINTSLOT:
        print(f"[{label}] {bericht}", file=sys.stderr if fout else sys.stdout, flush=True)


def verbeter_dossier(client, dossierpad: Path, llm_pad: Path, fails: list[Fail]) -> dict:
    label = dossierpad.stem
    tabellen = lees_dossier(dossierpad)
    meld(label, f"{len(fails)} fail(s) naar het model: {', '.join(f.nr for f in fails)}")
    verbetering, gebruik = vraag_verbetering(client, tabellen, fails)
    nieuwe_tabellen, doorgevoerd, afgewezen = voer_wijzigingen_door(tabellen, verbetering)

    basis, versie = splits_versie(dossierpad)
    niet_aangepast = [a.nr for a in verbetering.aanpak_per_fail if not a.aangepast]
    if not doorgevoerd:
        # Niets veranderd: geen nieuwe versie, alleen een log met de uitleg per fail.
        logpad = dossierpad.with_name(f"verbeterlog_{basis}_v{versie + 1}_geen_wijzigingen.xlsx")
        schrijf_log(logpad, fails, verbetering, doorgevoerd, afgewezen, {
            "Datum en tijd": datetime.now().strftime("%Y-%m-%d %H:%M"), "Model": MODEL_NAAM,
            "Dossier (invoer)": dossierpad.name, "LLM-resultaat": llm_pad.name,
            "Dossier (uitvoer)": "geen nieuwe versie: geen wijzigingen doorgevoerd",
            "Aantal fails": len(fails), "Wijzigingen afgewezen": len(afgewezen),
        })
        meld(label, f"Geen wijzigingen doorgevoerd ({len(afgewezen)} afgewezen); geen nieuwe versie. "
                    f"Zie {logpad.name}")
        return {"nieuw": None, "log": logpad, "doorgevoerd": 0,
                "afgewezen": len(afgewezen), "niet_aangepast": niet_aangepast}

    nieuw_pad = dossierpad.with_name(f"{basis}_v{versie + 1}.xlsx")
    logpad = dossierpad.with_name(f"verbeterlog_{basis}_v{versie + 1}.xlsx")
    schrijf_dossier(nieuwe_tabellen, nieuw_pad)
    lees_dossier(nieuw_pad)  # controle: het nieuwe bestand is weer leesbaar
    runinfo = {
        "Datum en tijd": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "Model": MODEL_NAAM,
        "Dossier (invoer)": dossierpad.name,
        "LLM-resultaat": llm_pad.name,
        "Dossier (uitvoer)": nieuw_pad.name,
        "Aantal fails": len(fails),
        "Wijzigingen doorgevoerd": len(doorgevoerd),
        "Wijzigingen afgewezen": len(afgewezen),
    }
    if gebruik is not None:
        runinfo["Tokens"] = (f"invoer {getattr(gebruik, 'input_tokens', '?')}, "
                             f"uitvoer {getattr(gebruik, 'output_tokens', '?')}")
    schrijf_log(logpad, fails, verbetering, doorgevoerd, afgewezen, runinfo)

    # Vorige versie en zijn LLM-resultaat opzij zetten.
    archief = dossierpad.parent / MAP_EERDERE_VERSIES
    archief.mkdir(exist_ok=True)
    prefix = f"llm_checks_{dossierpad.stem}_"
    for pad in [dossierpad, *[
        p for p in dossierpad.parent.glob(f"{prefix}*.xlsx") if LLM_TIJDSTIP_PATROON.match(p.name[len(prefix):])
    ]]:
        shutil.move(str(pad), str(archief / pad.name))

    meld(label, f"Klaar: {nieuw_pad.name} ({len(doorgevoerd)} wijziging(en) doorgevoerd, "
                f"{len(afgewezen)} afgewezen)")
    if niet_aangepast:
        meld(label, "Niet aangepast: " + ", ".join(niet_aangepast) + " (zie Fails in het log)")
    return {"nieuw": nieuw_pad, "log": logpad, "doorgevoerd": len(doorgevoerd),
            "afgewezen": len(afgewezen), "niet_aangepast": niet_aangepast}


def main() -> int:
    parser = argparse.ArgumentParser(description="Verbeter dossiers op basis van de fails uit llm_checks.py.")
    parser.add_argument("--map", type=Path, help="Map met dossiers en LLM-resultaten (standaard: map van dit script)")
    parser.add_argument("--record", type=Path, action="append", default=[], help="Losse dossiers; mag vaker")
    parser.add_argument("--gelijktijdig", type=int, default=3, help="Aantal dossiers tegelijk (standaard 3)")
    argumenten = parser.parse_args()

    map_ = argumenten.map or Path(__file__).resolve().parent
    dossierpaden = list(argumenten.record) or nieuwste_versies(map_)
    if not dossierpaden:
        print(f"Geen dossiers (synthetisch_epd*.xlsx) gevonden in {map_}.", file=sys.stderr)
        return 2

    taken = []
    for pad in dossierpaden:
        if not pad.exists():
            print(f"  - {pad.name}: bestand niet gevonden, overgeslagen")
            continue
        llm_pad = zoek_llm_resultaat(pad)
        if llm_pad is None:
            print(f"  - {pad.name}: nog geen LLM-resultaat voor deze versie, overgeslagen")
            continue
        try:
            fails, niet_uitgevoerd = lees_fails(llm_pad)
            lees_dossier(pad)
        except Exception as fout:
            print(f"  - {pad.name}: kan niet worden gelezen: {fout}")
            continue
        opmerking = f" (let op: {niet_uitgevoerd} criteria niet uitgevoerd)" if niet_uitgevoerd else ""
        if not fails:
            print(f"  - {pad.name}: geen fails, niets te verbeteren{opmerking}")
            continue
        print(f"  - {pad.name}: {len(fails)} fail(s), resultaat {llm_pad.name}{opmerking}")
        taken.append((pad, llm_pad, fails))

    if not taken:
        print("\nEr is niets te verbeteren.")
        return 0

    api_key = getpass("\nPlak hier je API-key en druk op Enter: ").strip()
    if not api_key:
        print("Er is geen API-key ingevoerd.", file=sys.stderr)
        return 2
    from openai import OpenAI
    client = OpenAI(api_key=api_key, timeout=API_TIMEOUT_SECONDEN, max_retries=API_HERHAALPOGINGEN)

    def taak(item):
        pad, llm_pad, fails = item
        try:
            return verbeter_dossier(client, pad, llm_pad, fails)
        except Exception as fout:
            meld(pad.stem, f"Mislukt: {fout}", fout=True)
            return None

    with ThreadPoolExecutor(max_workers=max(1, min(argumenten.gelijktijdig, len(taken)))) as pool:
        uitkomsten = list(pool.map(taak, taken))

    gelukt = [u for u in uitkomsten if u]
    nieuw = [u for u in gelukt if u["nieuw"]]
    print(f"\nKlaar: {len(nieuw)} van {len(taken)} dossier(s) hebben een nieuwe versie.")
    if nieuw:
        print("Vorige versies en hun LLM-resultaten staan in de submap "
              f"'{MAP_EERDERE_VERSIES}'.")
        print("Draai de LLM-checks opnieuw op de nieuwe versies met:")
        print("  llm_checks.py " + " ".join(f'--record "{u["nieuw"]}"' for u in nieuw))
    return 0 if len(gelukt) == len(taken) else 1


if __name__ == "__main__":
    raise SystemExit(main())
