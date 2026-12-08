"""Technische controles van synthetische huisartsdossiers.

Het script vergelijkt een Excel-instellingenbestand met een gegenereerd
Excel-dossier. Elke controle krijgt precies een van deze uitkomsten:

TRUE    De controle kon worden uitgevoerd en klopt.
FALSE   De controle kon worden uitgevoerd en klopt niet.
MISSING De benodigde instelling, tabel of waarde ontbreekt, of de controle is
        niet van toepassing omdat het onderdeel niet handmatig is ingesteld.

Eenvoudig gebruik: zet dit script in de map met de instellingenbestanden
(patient_settings*.xlsx) en de dossiers (synthetisch_epd*.xlsx). Alle schone
dossiers (zonder '_ruis' in de naam) worden dan gecontroleerd:

    python quality_checks_complete.py

Ieder dossier wordt gekoppeld aan het instellingenbestand met dezelfde
patiënt-ID (patient_id in de instellingen, Patiënt-ID in het dossier). Per
dossier komt er een quality_check_results_<dossier>.csv, en voor alle dossiers
samen een quality_check_overzicht_<tijdstip>.xlsx. Staan de bestanden in een
andere map:

    python quality_checks_complete.py --map "pad/naar/map"

Eén dossier met expliciete bestandsnamen:

    python quality_checks_complete.py --settings patient_settings.xlsx \
        --record synthetisch_epd.xlsx --report quality_check_results.csv

Als het rapport niet kan worden overschreven, bijvoorbeeld doordat het nog
openstaat in Excel, probeert het script een nieuwe bestandsnaam met datum en
tijd. De daadwerkelijk gebruikte bestandsnaam wordt na het opslaan getoond.

De controles volgen de nummering van het tabblad Python in de checklist
(1 t/m 57). Het script leest de huidige opbouw
van het dossier: één journaalrij per contact met de SOEP in één cel
(inclusief postverwerkingscontacten: 'Postverwerking:' met een kopregel en
daarna O en P, of in oudere dossiers de volledige brief en 'Beleid huisarts:'),
zijtabellen rechts op het tabblad Journaal, waaronder de microbiologietabel
met een kweekverslag per kweek. Een ouder dossier met een apart tabblad
Microbiologie wordt ook nog gelezen.

Laboratoriumcontroles (29, 30, 32 en 34) gebruiken een machineleesbare
labcatalogus. Standaard wordt LESA_referentiewaarden*.xlsx in dezelfde map als
dit script gebruikt (tabblad 'Labcatalogus'). Een ander bestand kan expliciet:

    python quality_checks_complete.py --settings patient_settings.xlsx \
        --record synthetisch_epd.xlsx --lab-catalog LESA_referentiewaarden.xlsx

De catalogus gebruikt de kolommen:
    Bepaling, Synoniemen, Eenheid, Eenheid_alternatieven, Referentie_verplicht,
    Referentie_ondergrens, Ondergrens_inclusief, Referentie_bovengrens,
    Bovengrens_inclusief, Twijfelzone_ondergrens, Twijfelzone_bovengrens,
    Leeftijd_min, Leeftijd_max, Geslacht en Conditie.

Controle 34 toetst of de kolom Afwijking (Laag/Normaal/Hoog) klopt met de
uitslagwaarde ten opzichte van de LESA-referentie. Een waarde buiten de
referentie is dus niet fout (een patiënt mag afwijkende uitslagen hebben),
maar moet dan wel als afwijkend gemarkeerd zijn. De toelichting noemt alle
uitslagen die buiten de LESA-referentie vallen.

Het script interpreteert geen klinische inhoud. Als een criterium een veld
vereist dat niet in het Excelmodel bestaat, is de uitkomst MISSING. Daardoor
wordt een technisch niet-uitvoerbare controle niet ten onrechte als TRUE
gerapporteerd.
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import unicodedata
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


TRUE = "TRUE"
FALSE = "FALSE"
MISSING = "MISSING"


@dataclass(frozen=True)
class Result:
    number: int
    criterion: str
    status: str
    explanation: str


# Journaal: één rij per (deel)contact; de SOEP staat in één cel.
JOURNAL_COLUMNS = ["Contact-ID", "Datum", "Zorgverlener", "Contactvorm", "Episode", "SOEP"]

# Labels in de SOEP-cel. Een postverwerkingscontact heeft 'Postverwerking:' (met
# de volledige brief) en 'Beleid huisarts:' in plaats van S, O, E en P.
SOEP_LABEL_PATTERN = re.compile(r"^(S|O|E|P|Postverwerking|Beleid huisarts):\s?(.*)$")
POSTVERWERKING = "Postverwerking"
BELEID_HUISARTS = "Beleid huisarts"


# Zijtabellen op het tabblad Journaal (rechts van het journaal).
SECTION_SPECS = {
    "medication": {
        "title": lambda value: value == "MEDICATIELIJST",
        "headers": [
            "Geneesmiddel", "Sterkte", "Dosering", "Indicatie",
            "Startdatum", "Einddatum", "Status",
        ],
    },
    "correspondence": {
        "title": lambda value: value.startswith("CORRESPONDENTIE"),
        "headers": [
            "Traject-ID", "Datum", "Type", "Specialisme", "Episode",
            "Van", "Aan", "Onderwerp", "Brieftekst",
        ],
    },
    "allergies": {
        "title": lambda value: value in {"ALLERGIEËN", "ALLERGIEEN"},
        "headers": [
            "Allergeen", "Type", "Reactie", "Ernst",
            "Registratiedatum", "Status",
        ],
    },
    "laboratory": {
        "title": lambda value: value == "LABORATORIUMAANVRAGEN EN -UITSLAGEN",
        "headers": [
            "Aanvraag-ID", "Datum", "Episode", "Bepaling",
            "Waarde", "Eenheid", "Referentiewaarde", "Afwijking",
        ],
    },
    "microbiology": {
        "title": lambda value: value == "MICROBIOLOGIE",
        "headers": [
            "Afnamedatum", "Datum uitslag", "Episode", "Materiaal", "Uitslag", "Kweekverslag",
        ],
    },
    "vital_signs": {
        "title": lambda value: value == "VITALE PARAMETERS",
        "headers": [
            "Datum", "Contact-ID", "Episode", "Parameter", "Waarde", "Eenheid",
        ],
    },
}

# Microbiologie staat als zijtabel op het tabblad Journaal, met per kweek een
# kweekverslag. Oudere dossiers hadden een apart tabblad met deze naam.
MICROBIOLOGY_SHEET = "Microbiologie"
MICROBIOLOGY_COLUMNS = [
    "Afnamedatum", "Datum uitslag", "Episode", "Materiaal", "Uitslag", "Kweekverslag",
]

# Metingen in de O die een getal moeten hebben.
MEASUREMENT_PATTERN = re.compile(
    r"\b(bloeddruk|RR|pols|temperatuur|temp|saturatie|sat|gewicht)\b(?P<rest>[^.;\n]{0,40})",
    re.I,
)

LETTER_TYPES = {"verwijsbrief", "specialistenbrief", "seh-brief", "ontslagbrief"}


# Criteria zoals in de checklist (tabblad Python), genummerd 1 t/m 57.
CRITERIA = {
    1: 'Het veld allergeen is ingevuld wanneer een allergieregistratie aanwezig is.',
    2: "De registratie 'geen bekende allergieën' komt niet tegelijkertijd voor met een actieve allergie.",
    3: 'Ieder ander handmatig ingesteld patiëntgegeven is gelijk aan de overeenkomstige waarde in de configuratie.',
    4: 'Iedere gebeurtenisdatum ligt binnen de begin- en einddatum van het dossier. De startdatum van een episode of medicatie en de registratiedatum van een allergie die al vóór het dossier bestonden, mogen eerder liggen.',
    5: 'Het aantal gegenereerde contacten is gelijk aan het ingestelde totale aantal contacten.',
    6: 'Het aantal contacten per episode is gelijk aan het handmatig ingestelde aantal.',
    7: 'Iedere handmatig ingestelde episode is aanwezig in de gegenereerde episodelijst.',
    8: 'De volgorde op basis van de startdatum is gelijk aan de ingestelde episodevolgorde.',
    9: 'Iedere handmatig opgegeven allergie is aanwezig in de allergielijst.',
    10: 'Iedere handmatig opgegeven laboratoriumuitslag is aanwezig in de laboratoriumtabel.',
    11: 'Iedere handmatig opgegeven microbiologische uitslag is aanwezig in de microbiologietabel.',
    12: 'De datum van ieder contact ligt op of na de startdatum van de gekoppelde episode.',
    13: 'De datum van ieder contact ligt op of vóór de einddatum van de gekoppelde afgesloten episode.',
    14: 'Ieder contact staat in oplopende chronologische volgorde.',
    15: 'Iedere verwijsbrief heeft een briefdatum.',
    16: 'Iedere specialistenbrief heeft een briefdatum.',
    17: 'Iedere SEH-brief en ontslagbrief heeft een briefdatum.',
    18: 'De kolom Type bevat uitsluitend Verwijsbrief, Specialistenbrief, SEH-brief of Ontslagbrief.',
    19: 'Iedere ontslagbrief heeft een SEH-brief met hetzelfde traject-ID en een eerdere of gelijke datum.',
    20: 'Bij iedere specialistenbrief is de kolom Specialisme ingevuld.',
    21: 'Ieder postverwerkingscontact ligt op of na de datum van een specialisten-, SEH- of ontslagbrief met dezelfde episode.',
    22: 'De startdatum van iedere episode is ingevuld.',
    23: 'Iedere episode heeft exact één waarde in het veld episodestatus.',
    24: 'Iedere episode met status Afgesloten heeft een einddatum.',
    25: 'Iedere episode met status Actief heeft geen einddatum.',
    26: 'Iedere laboratoriumuitslag heeft een testnaam.',
    27: 'Iedere laboratoriumuitslag heeft een uitslagwaarde.',
    28: 'Bij iedere laboratoriumuitslag is de kolom Datum ingevuld.',
    29: 'De geregistreerde eenheid is gelijk aan (een toegestane notatie van) de eenheid in de testcatalogus.',
    30: 'Iedere test waarvoor een referentie-interval verplicht is, heeft de onder- en/of bovengrens die de catalogus voor die test definieert.',
    31: 'De ondergrens van het referentie-interval is kleiner dan de bovengrens.',
    32: 'Het referentie-interval is gelijk aan het interval in de referentietabel voor test, eenheid, leeftijdscategorie (op de labdatum) en geslacht.',
    33: 'Dezelfde test komt binnen één aanvraag niet met verschillende uitslagwaarden voor, tenzij een afzonderlijk afnametijdstip of herhaalde-meting-ID aanwezig is.',
    34: "Iedere numerieke laboratoriumuitslag binnen het LESA-referentie-interval is als 'Normaal' gemarkeerd en iedere uitslag daarbuiten als 'Laag' of 'Hoog'.",
    35: 'Iedere medicatieregel heeft een startdatum.',
    36: 'Iedere ingevulde einddatum ligt op of na de startdatum van de medicatie.',
    37: 'Iedere medicatieregel met status Gestopt heeft een einddatum.',
    38: 'Iedere eenmalige medicatie heeft een vastgelegde einddatum.',
    39: 'De indicatie van een medicatieregel noemt geen episode die pas na de startdatum van die regel begint.',
    40: 'Bij iedere microbiologische uitslag is de kolom Episode ingevuld.',
    41: 'Iedere microbiologische uitslag heeft een geregistreerd materiaal.',
    42: 'Bij iedere microbiologische uitslag zijn de afnamedatum en de datum van de uitslag ingevuld.',
    43: 'Iedere microbiologische uitslag heeft als uitslag Positief, Negatief of Gemengde flora.',
    44: 'Bij iedere positieve microbiologische uitslag is een verwekker ingevuld.',
    45: 'Bij een negatieve kweek of gemengde flora is geen verwekker ingevuld.',
    46: 'De afnamedatum ligt op of vóór de datum van de uitslag.',
    47: 'Een antibiogram komt alleen voor bij een positieve kweek.',
    48: 'Het antibiogram bevat per antibioticum uitsluitend de waarde S, I of R.',
    49: 'Een antibioticum dat na de microbiologische uitslag wordt gestart of voortgezet, is in het antibiogram van die uitslag niet als resistent (R) gerapporteerd.',
    50: 'Iedere SOEP-notitie verwijst naar een episode die in de episodelijst van het dossier voorkomt.',
    51: 'Iedere in de O genoemde meting van bloeddruk, pols, temperatuur, saturatie of gewicht heeft een getal als waarde.',
    52: 'Alle verplichte tabbladen en kolommen zijn aanwezig met exact de verwachte namen.',
    53: 'Iedere vitale parameter verwijst naar een bestaand contact met dezelfde datum, en de waarde komt voor in de O van dat contact.',
    54: 'De tekst bevat geen tekens uit de vooraf vastgestelde lijst met beschadigde of ongeldige tekencodering.',
    55: 'De tekst bevat geen patroon uit de vooraf vastgestelde lijst met placeholders, zoals [naam], {{datum}} of <patient>.',
    56: 'De tekst bevat geen patroon uit de vooraf vastgestelde lijst met interne prompts of modelinstructies.',
    57: 'De tekst bevat geen patroon uit de vooraf vastgestelde lijst met programmeercode of technische foutmeldingen.',
}


# Alleen vooraf vastgestelde, letterlijk herkenbare patronen worden gebruikt.
# De validator probeert dus niet zelf te bepalen of tekst "verdacht" klinkt.
BROKEN_ENCODING_TOKENS = (
    "�", "Ã", "Â", "â€™", "â€˜", "â€œ", "â€\u009d", "â€“", "â€”", "ï»¿",
)

PLACEHOLDER_PATTERNS = (
    re.compile(r"\[(?:naam|datum|pati[eë]nt|patient|invullen|placeholder|xxx)\]", re.I),
    re.compile(r"\{\{\s*(?:naam|datum|pati[eë]nt|patient|[^{}]*invullen[^{}]*)\s*\}\}", re.I),
    re.compile(r"<(?:naam|datum|pati[eë]nt|patient|invullen|placeholder)(?:\s[^>]*)?>", re.I),
    re.compile(r"\b(?:naam|datum|pati[eë]nt|patient)\s*:\s*(?:invullen|xxx|\.\.\.)\b", re.I),
)

PROMPT_PATTERNS = (
    re.compile(r"\b(?:system prompt|developer message|assistant message|user prompt)\b", re.I),
    re.compile(r"\b(?:genereer|generate|schrijf|write)\s+(?:een|the|het)\s+(?:fictief|synthetisch|synthetic)\s+(?:dossier|record)\b", re.I),
    re.compile(r"\b(?:volg|follow)\s+(?:deze|these)\s+(?:instructies|instructions)\b", re.I),
)

TECHNICAL_ERROR_PATTERNS = (
    re.compile(r"\bTraceback \(most recent call last\)", re.I),
    re.compile(r"\b(?:ValueError|TypeError|KeyError|FileNotFoundError|RateLimitError|ModuleNotFoundError):", re.I),
    re.compile(r"```(?:python|json|javascript|powershell|bash)", re.I),
    re.compile(
        r"(?m)^\s*(?:def\s+[A-Za-z_]\w*\s*\(|class\s+[A-Za-z_]\w*\s*(?:\(|:)|"
        r"from\s+[A-Za-z_]\w*\s+import\s+|import\s+[A-Za-z_]\w*)",
        re.I,
    ),
)


def text(value: Any) -> str:
    """Zet een Excelwaarde om naar opgeschoonde tekst."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def normalized(value: Any) -> str:
    """Normaliseer alleen hoofdletters en witruimte; interpreteer geen inhoud."""
    return re.sub(r"\s+", " ", text(value)).casefold()


def parse_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = text(value)
    if not raw:
        return None
    for format_string in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(raw, format_string).date()
        except ValueError:
            continue
    return None


def read_settings(path: Path) -> dict[str, Any]:
    workbook = load_workbook(path, data_only=True)
    required_sheets = {"Patient", "Episodes"}
    missing_sheets = required_sheets - set(workbook.sheetnames)
    if missing_sheets:
        raise ValueError(
            "Instellingenbestand mist tabblad(en): "
            + ", ".join(sorted(missing_sheets))
        )

    patient_sheet = workbook["Patient"]
    patient: dict[str, Any] = {}
    header_row = None
    for row in range(1, patient_sheet.max_row + 1):
        if normalized(patient_sheet.cell(row, 1).value) == "instelling":
            header_row = row
            break
    if header_row is None:
        raise ValueError("Kolom 'Instelling' ontbreekt op tabblad Patient.")
    for row in range(header_row + 1, patient_sheet.max_row + 1):
        name = text(patient_sheet.cell(row, 1).value)
        if name:
            patient[name] = patient_sheet.cell(row, 2).value

    episodes = read_simple_table(workbook["Episodes"], header_row=1)
    episodes = [row for row in episodes if text(row.get("episode"))]

    optional_tables = {}
    for sheet_name, key_name in (
        ("Allergieen", "allergies"),
        ("Laboratorium", "laboratory"),
        ("Microbiologie", "microbiology"),
    ):
        if sheet_name not in workbook.sheetnames:
            optional_tables[key_name] = None
            continue
        rows = read_simple_table(workbook[sheet_name], header_row=1)
        cleaned_rows = []
        for row in rows:
            values_without_explanation = [
                value for column, value in row.items()
                if normalized(column) != "toelichting"
            ]
            if any(text(value) for value in values_without_explanation):
                cleaned_rows.append(row)
        optional_tables[key_name] = cleaned_rows

    return {
        "patient": patient,
        "episodes": episodes,
        **optional_tables,
    }


def read_simple_table(sheet, header_row: int) -> list[dict[str, Any]]:
    headers = [text(cell.value) for cell in sheet[header_row]]
    last_column = max(
        (index for index, header in enumerate(headers, start=1) if header),
        default=0,
    )
    headers = headers[:last_column]
    rows = []
    for row_number in range(header_row + 1, sheet.max_row + 1):
        values = [
            sheet.cell(row_number, column).value
            for column in range(1, last_column + 1)
        ]
        if not any(text(value) for value in values):
            continue
        rows.append(
            {
                headers[index]: values[index]
                for index in range(len(headers))
                if headers[index]
            }
        )
    return rows


def find_header_row(sheet, required_headers: set[str]) -> int | None:
    required = {normalized(value) for value in required_headers}
    for row in range(1, min(sheet.max_row, 30) + 1):
        available = {
            normalized(sheet.cell(row, column).value)
            for column in range(1, sheet.max_column + 1)
        }
        if required.issubset(available):
            return row
    return None


def read_patient_output(sheet) -> tuple[dict[str, Any], list[str]]:
    header_row = find_header_row(sheet, {"Onderdeel", "Waarde"})
    if header_row is None:
        return {}, []
    headers = [text(sheet.cell(header_row, column).value) for column in (1, 2)]
    patient = {}
    for row in range(header_row + 1, sheet.max_row + 1):
        name = text(sheet.cell(row, 1).value)
        if name:
            patient[name] = sheet.cell(row, 2).value
    return patient, headers


def read_episode_output(sheet) -> tuple[list[dict[str, Any]], list[str]]:
    header_row = find_header_row(
        sheet,
        {"Volgorde", "Episode", "Startdatum", "Status"},
    )
    if header_row is None:
        return [], []
    headers = []
    for column in range(1, sheet.max_column + 1):
        value = text(sheet.cell(header_row, column).value)
        if not value and headers:
            break
        if value:
            headers.append(value)
    rows = []
    for row in range(header_row + 1, sheet.max_row + 1):
        values = [sheet.cell(row, column).value for column in range(1, len(headers) + 1)]
        if not any(text(value) for value in values):
            continue
        rows.append({headers[index]: values[index] for index in range(len(headers))})
    return rows, headers


def split_soep(content: Any) -> tuple[dict[str, str], list[str]]:
    """Splits de SOEP-cel in onderdelen.

    Regels zonder label horen bij het vorige onderdeel. Binnen de brief onder
    'Postverwerking:' tellen alleen 'Beleid huisarts:' als nieuw onderdeel, zodat
    kopjes in de brief (zoals 'Beleid:') bij de brief blijven.
    """
    sections: list[list[str]] = []
    errors = []
    # Oud formaat: de volledige brief onder 'Postverwerking:' en daarna
    # 'Beleid huisarts:'. Nieuw formaat: alleen een kopregel, gevolgd door O en P.
    oud_formaat = f"\n{BELEID_HUISARTS}:" in text(content)
    for line in text(content).split("\n"):
        match = SOEP_LABEL_PATTERN.match(line)
        in_letter = oud_formaat and bool(sections) and sections[-1][0] == POSTVERWERKING
        if match and in_letter and match.group(1) != BELEID_HUISARTS:
            match = None
        if match:
            sections.append([match.group(1), match.group(2)])
        elif sections:
            sections[-1][1] += "\n" + line
        elif line.strip():
            errors.append(line[:60])
    parsed: dict[str, str] = {}
    for label, body in sections:
        parsed[label] = (parsed[label] + "\n" + body).strip() if label in parsed else body.strip()
    return parsed, errors


def read_contacts(journal_sheet) -> tuple[list[dict[str, Any]] | None, list[str], list[str]]:
    """Lees het journaal: één rij per (deel)contact met de SOEP in één cel."""
    header_row = find_header_row(journal_sheet, set(JOURNAL_COLUMNS))
    if header_row is None:
        return None, [], []
    columns = {}
    for column in range(1, journal_sheet.max_column + 1):
        value = text(journal_sheet.cell(header_row, column).value)
        if value in JOURNAL_COLUMNS and value not in columns:
            columns[value] = column
    headers = [name for name in JOURNAL_COLUMNS if name in columns]
    contacts = []
    errors = []
    for row in range(header_row + 1, journal_sheet.max_row + 1):
        contact_id = text(journal_sheet.cell(row, columns["Contact-ID"]).value)
        if not contact_id:
            continue
        value = lambda name: journal_sheet.cell(row, columns[name]).value
        sections, soep_errors = split_soep(value("SOEP"))
        if soep_errors:
            errors.append(f"{contact_id}: tekst zonder SOEP-label ('{soep_errors[0]}')")
        contacts.append({
            "contact_id": contact_id,
            "date": parse_date(value("Datum")),
            "provider": text(value("Zorgverlener")),
            "contact_type": text(value("Contactvorm")),
            "episode": text(value("Episode")),
            "soep_text": text(value("SOEP")),
            "sections": sections,
            "soap_labels": set(sections),
        })
    return contacts, errors, headers


def find_journal_sections(journal_sheet) -> dict[str, tuple[int, int, int]]:
    """Zoek de titels van de zijtabellen: (titelrij, kopregel, startkolom)."""
    found = {}
    for row in range(1, journal_sheet.max_row + 1):
        for column in range(1, journal_sheet.max_column + 1):
            value = text(journal_sheet.cell(row, column).value).upper()
            if not value:
                continue
            for name, spec in SECTION_SPECS.items():
                if name not in found and spec["title"](value):
                    found[name] = (row, row + 1, column)
    return found


def read_journal_section(
    journal_sheet,
    header_row: int,
    end_row: int,
    start_column: int,
) -> tuple[list[dict[str, Any]], list[str]]:
    headers = []
    for column in range(start_column, journal_sheet.max_column + 1):
        value = text(journal_sheet.cell(header_row, column).value)
        if not value:
            break
        headers.append(value)
    rows = []
    for row in range(header_row + 1, end_row):
        values = [
            journal_sheet.cell(row, column).value
            for column in range(start_column, start_column + len(headers))
        ]
        if not any(text(value) for value in values):
            continue
        # Stop bij de titel van de volgende zijtabel (bijvoorbeeld MICROBIOLOGIE
        # onder het laboratorium), zodat die tabel niet als labregels telt.
        first = text(values[0]).upper()
        if first and any(spec["title"](first) for spec in SECTION_SPECS.values()):
            break
        rows.append({headers[index]: values[index] for index in range(len(headers))})
    return rows, headers


def parse_culture_report(report: Any) -> dict[str, Any]:
    """Haal testaanvraag, verwekker en antibiogram uit het kweekverslag."""
    lines = text(report).split("\n")
    request = ""
    organisms = []
    antibiogram: list[tuple[str, str]] = []
    in_result = False
    in_antibiogram = False
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("Testaanvraag:"):
            request = stripped.split(":", 1)[1].strip()
        elif stripped.startswith("Resultaat:"):
            in_result = True
        elif stripped.startswith("Antibiogram"):
            in_result = False
            in_antibiogram = True
        elif in_antibiogram:
            match = re.match(r"^(.+?)\s{2,}(\S+)\s*$", line)
            if match:
                antibiogram.append((match.group(1).strip(), match.group(2).strip()))
        elif in_result:
            match = re.match(r"^\d+\.\s+(.+)$", stripped)
            if match:
                organisms.append(match.group(1).strip())
    return {
        "Testaanvraag": request,
        "Verwekker": "; ".join(organisms),
        "Antibiogram": antibiogram,
    }


def read_microbiology(sheet) -> tuple[list[dict[str, Any]], list[str]]:
    header_row = find_header_row(sheet, {"Afnamedatum", "Kweekverslag"})
    if header_row is None:
        return [], []
    headers = []
    for column in range(1, sheet.max_column + 1):
        value = text(sheet.cell(header_row, column).value)
        if not value:
            break
        headers.append(value)
    rows = []
    for row in range(header_row + 1, sheet.max_row + 1):
        values = [sheet.cell(row, column).value for column in range(1, len(headers) + 1)]
        if not any(text(value) for value in values):
            continue
        item = {headers[index]: values[index] for index in range(len(headers))}
        item.update(parse_culture_report(item.get("Kweekverslag")))
        rows.append(item)
    return rows, headers


def read_output(path: Path) -> dict[str, Any]:
    workbook = load_workbook(path, data_only=True)
    raw_values = []
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows(values_only=True):
            raw_values.extend(text(value) for value in row if text(value))
    output: dict[str, Any] = {
        "sheet_names": set(workbook.sheetnames),
        "patient": None,
        "patient_headers": None,
        "episodes": None,
        "episode_headers": None,
        "contacts": None,
        "journal_headers": None,
        "contact_parse_errors": [],
        "sections": {},
        "section_headers": {},
        "microbiology_sheet_headers": None,
        "raw_text": "\n".join(raw_values),
    }

    if "Patiëntgegevens" in workbook.sheetnames:
        output["patient"], output["patient_headers"] = read_patient_output(
            workbook["Patiëntgegevens"]
        )
    if "Episodelijst" in workbook.sheetnames:
        output["episodes"], output["episode_headers"] = read_episode_output(
            workbook["Episodelijst"]
        )
    if "Journaal" in workbook.sheetnames:
        journal = workbook["Journaal"]
        (
            output["contacts"],
            output["contact_parse_errors"],
            output["journal_headers"],
        ) = read_contacts(journal)
        sections = find_journal_sections(journal)
        for name, (title_row, header_row, column) in sections.items():
            later_titles = [
                other_title
                for other, (other_title, _, other_column) in sections.items()
                if other_column == column and other_title > title_row
            ]
            end_row = min(later_titles) if later_titles else journal.max_row + 1
            rows, headers = read_journal_section(journal, header_row, end_row, column)
            if name == "microbiology":
                for item in rows:
                    item.update(parse_culture_report(item.get("Kweekverslag")))
                output["microbiology_sheet_headers"] = headers
                if headers:
                    headers = headers + ["Testaanvraag", "Verwekker", "Antibiogram"]
            output["sections"][name] = rows
            output["section_headers"][name] = headers
    # Oudere dossiers: microbiologie op een apart tabblad.
    if "microbiology" not in output["sections"] and MICROBIOLOGY_SHEET in workbook.sheetnames:
        rows, headers = read_microbiology(workbook[MICROBIOLOGY_SHEET])
        output["microbiology_sheet_headers"] = headers
        output["sections"]["microbiology"] = rows
        output["section_headers"]["microbiology"] = (
            headers + ["Testaanvraag", "Verwekker", "Antibiogram"] if headers else headers
        )
    return output


def result(number: Any, criterion: str, status: str, explanation: str) -> Result:
    # Het nummer en de criteriumtekst worden in run_checks gezet (P-nummers).
    return Result(number, criterion, status, explanation)


def literal_value_present(expected: Any, actual: Any) -> bool:
    """Controleer letterlijke gelijkheid of letterlijke opname in uitgebreidere tekst."""
    expected_text = normalized(expected)
    actual_text = normalized(actual)
    return bool(expected_text and (expected_text == actual_text or expected_text in actual_text))


def parse_period(patient_output: dict[str, Any] | None) -> tuple[date | None, date | None]:
    if not patient_output:
        return None, None
    period = text(patient_output.get("Dossierperiode"))
    values = re.findall(r"\d{2}-\d{2}-\d{4}|\d{4}-\d{2}-\d{2}", period)
    if len(values) != 2:
        return None, None
    return parse_date(values[0]), parse_date(values[1])


def all_event_dates(output: dict[str, Any]) -> tuple[list[tuple[str, date]], list[str]]:
    dates: list[tuple[str, date]] = []
    missing_or_invalid = []

    for index, episode in enumerate(output.get("episodes") or [], start=1):
        for column in ("Startdatum", "Einddatum"):
            raw = episode.get(column)
            if not text(raw):
                continue
            parsed = parse_date(raw)
            if parsed is None:
                missing_or_invalid.append(f"episode {index}, {column}: {text(raw)}")
            else:
                dates.append((f"episode {index}, {column}", parsed))

    for contact in output.get("contacts") or []:
        if contact["date"] is None:
            missing_or_invalid.append(f"contact {contact['contact_id']}: ongeldige datum")
        else:
            dates.append((f"contact {contact['contact_id']}", contact["date"]))

    section_date_columns = {
        "medication": ("Startdatum", "Einddatum"),
        "correspondence": ("Datum",),
        "allergies": ("Registratiedatum",),
        "microbiology": ("Afnamedatum", "Datum uitslag"),
        "laboratory": ("Datum",),
    }
    for section_name, columns in section_date_columns.items():
        rows = output["sections"].get(section_name, [])
        for index, row in enumerate(rows, start=1):
            for column in columns:
                raw = row.get(column)
                if not text(raw):
                    continue
                parsed = parse_date(raw)
                if parsed is None:
                    missing_or_invalid.append(
                        f"{section_name} rij {index}, {column}: {text(raw)}"
                    )
                else:
                    dates.append((f"{section_name} rij {index}, {column}", parsed))
    return dates, missing_or_invalid


def check_manual_patient_data(settings: dict[str, Any], output: dict[str, Any]) -> Result:
    criterion = (
        "Ieder ander handmatig ingesteld patiëntgegeven is gelijk aan de "
        "overeenkomstige waarde in de configuratie."
    )
    patient_output = output.get("patient")
    if patient_output is None:
        return result(1, criterion, MISSING, "Tabblad Patiëntgegevens ontbreekt.")

    mapping = {
        "rookstatus": ["Rookstatus"],
        "alcoholgebruik": ["Alcoholgebruik"],
        "familieanamnese": ["Familieanamnese"],
        "woonsituatie": ["Woonsituatie"],
        "beroep_functionele_context": [
            "Beroep/dagbesteding",
            "Functionele context",
        ],
    }
    configured = []
    failures = []
    missing = []
    for setting_name, output_names in mapping.items():
        expected = settings["patient"].get(setting_name)
        if not text(expected) or normalized(expected) == "automatisch":
            continue
        configured.append(setting_name)
        available_values = [
            patient_output.get(output_name)
            for output_name in output_names
            if output_name in patient_output
        ]
        if not available_values:
            missing.append(setting_name)
            continue
        combined = " ".join(text(value) for value in available_values)
        if not literal_value_present(expected, combined):
            failures.append(
                f"{setting_name}: ingesteld '{text(expected)}', gevonden '{combined}'"
            )

    if not configured:
        return result(1, criterion, MISSING, "Er zijn geen andere handmatig ingestelde patiëntgegevens.")
    if missing:
        return result(1, criterion, MISSING, "Uitvoerveld ontbreekt voor: " + ", ".join(missing))
    if failures:
        return result(1, criterion, FALSE, "; ".join(failures))
    return result(1, criterion, TRUE, "Alle handmatig ingestelde patiëntgegevens zijn letterlijk teruggevonden.")


def check_event_dates(settings: dict[str, Any], output: dict[str, Any]) -> Result:
    criterion = (
        "Iedere gebeurtenisdatum ligt binnen de begin- en einddatum van het dossier. De startdatum van een episode of medicatie en de registratiedatum van een allergie die al vóór het dossier bestonden, mogen eerder liggen."
    )
    start = parse_date(settings["patient"].get("begindatum"))
    end = parse_date(settings["patient"].get("einddatum"))
    source = "configuratie"
    if start is None or end is None:
        start, end = parse_period(output.get("patient"))
        source = "Dossierperiode in het gegenereerde dossier"
    if start is None or end is None:
        return result(2, criterion, MISSING, "Begin- of einddatum ontbreekt.")
    event_dates, invalid = all_event_dates(output)
    if invalid:
        return result(2, criterion, MISSING, "Ongeldige datumvelden: " + "; ".join(invalid[:8]))
    if not event_dates:
        return result(2, criterion, MISSING, "Er zijn geen gebeurtenisdatums gevonden.")
    # Een episode, medicatie of allergie die al vóór het dossier bestond, mag een
    # eerdere startdatum (of registratiedatum) hebben. Die datums mogen dus vóór
    # de begindatum liggen, maar niet na de einddatum.
    def mag_eerder(label: str) -> bool:
        return (
            (label.startswith("episode ") and label.endswith("Startdatum"))
            or (label.startswith("medication ") and label.endswith("Startdatum"))
            or (label.startswith("allergies ") and label.endswith("Registratiedatum"))
        )

    outside = []
    eerder = []
    for label, value in event_dates:
        if value > end or (value < start and not mag_eerder(label)):
            outside.append(f"{label}={value.isoformat()}")
        elif value < start:
            eerder.append(f"{label}={value.isoformat()}")
    toelichting_eerder = (
        f" Al vóór het dossier bestaand (toegestaan): {'; '.join(eerder[:10])}." if eerder else ""
    )
    if outside:
        return result(
            2,
            criterion,
            FALSE,
            f"Periode uit {source}: {start} t/m {end}. Buiten periode: "
            + "; ".join(outside[:10]) + "." + toelichting_eerder,
        )
    return result(
        2,
        criterion,
        TRUE,
        f"Alle {len(event_dates)} datums vallen binnen {start} t/m {end} ({source}), "
        f"op toegestane eerdere startdatums na.{toelichting_eerder}",
    )


def check_total_contacts(settings: dict[str, Any], output: dict[str, Any]) -> Result:
    criterion = "Het aantal gegenereerde contacten is gelijk aan het ingestelde totale aantal contacten."
    expected = settings["patient"].get("aantal_deelcontacten")
    contacts = output.get("contacts")
    if not text(expected) or contacts is None:
        return result(3, criterion, MISSING, "Ingesteld aantal of Journaal ontbreekt.")
    try:
        expected_number = int(float(expected))
    except (TypeError, ValueError):
        return result(3, criterion, MISSING, f"Ingesteld aantal is niet numeriek: {text(expected)}")
    actual = len(contacts)
    return result(
        3,
        criterion,
        TRUE if actual == expected_number else FALSE,
        f"Ingesteld: {expected_number}; gegenereerd: {actual}.",
    )


def check_contacts_per_episode(settings: dict[str, Any], output: dict[str, Any]) -> Result:
    criterion = "Het aantal contacten per episode is gelijk aan het handmatig ingestelde aantal."
    contacts = output.get("contacts")
    if contacts is None:
        return result(4, criterion, MISSING, "Journaal ontbreekt.")
    manually_configured = []
    for episode in settings["episodes"]:
        count = episode.get("aantal_deelcontacten")
        if text(count):
            manually_configured.append((text(episode.get("episode")), count))
    if not manually_configured:
        return result(4, criterion, MISSING, "Aantallen per episode zijn automatisch verdeeld.")
    actual_counts = Counter(contact["episode"] for contact in contacts)
    failures = []
    for episode_name, expected in manually_configured:
        try:
            expected_number = int(float(expected))
        except (TypeError, ValueError):
            return result(4, criterion, MISSING, f"Niet-numeriek aantal bij episode '{episode_name}'.")
        if actual_counts[episode_name] != expected_number:
            failures.append(
                f"{episode_name}: ingesteld {expected_number}, gegenereerd {actual_counts[episode_name]}"
            )
    if failures:
        return result(4, criterion, FALSE, "; ".join(failures))
    return result(4, criterion, TRUE, "Alle handmatig ingestelde aantallen per episode kloppen.")


def check_configured_episodes(settings: dict[str, Any], output: dict[str, Any]) -> Result:
    criterion = "Iedere handmatig ingestelde episode is aanwezig in de gegenereerde episodelijst."
    generated_rows = output.get("episodes")
    if generated_rows is None:
        return result(5, criterion, MISSING, "Tabblad Episodelijst ontbreekt.")
    expected = [text(row.get("episode")) for row in settings["episodes"]]
    if not expected:
        return result(5, criterion, MISSING, "Er zijn geen episodes ingesteld.")
    actual = {normalized(row.get("Episode")) for row in generated_rows}
    missing = [episode for episode in expected if normalized(episode) not in actual]
    if missing:
        return result(5, criterion, FALSE, "Ontbrekende episodes: " + ", ".join(missing))
    return result(5, criterion, TRUE, f"Alle {len(expected)} ingestelde episodes zijn aanwezig.")


def check_episode_order(settings: dict[str, Any], output: dict[str, Any]) -> Result:
    criterion = "De volgorde op basis van de startdatum is gelijk aan de ingestelde episodevolgorde."
    generated_rows = output.get("episodes")
    if generated_rows is None:
        return result(6, criterion, MISSING, "Tabblad Episodelijst ontbreekt.")
    expected = [text(row.get("episode")) for row in settings["episodes"]]
    expected_keys = [normalized(value) for value in expected]
    generated_by_name = {
        normalized(row.get("Episode")): row for row in generated_rows
    }
    if any(name not in generated_by_name for name in expected_keys):
        return result(6, criterion, MISSING, "Niet alle ingestelde episodes zijn aanwezig; volgorde kan niet volledig worden bepaald.")
    dated = []
    for original_index, name in enumerate(expected_keys):
        start = parse_date(generated_by_name[name].get("Startdatum"))
        if start is None:
            return result(6, criterion, MISSING, f"Startdatum ontbreekt bij '{expected[original_index]}'.")
        dated.append((start, original_index, name))
    actual_order = [name for _, _, name in sorted(dated)]
    if actual_order != expected_keys:
        readable_actual = [text(generated_by_name[name].get("Episode")) for name in actual_order]
        return result(6, criterion, FALSE, f"Ingesteld: {expected}; op startdatum: {readable_actual}.")
    return result(6, criterion, TRUE, "De episodevolgorde op startdatum komt overeen met de configuratie.")


def row_matches(configured: dict[str, Any], generated: dict[str, Any], mapping: dict[str, str]) -> bool:
    for setting_column, output_column in mapping.items():
        expected = configured.get(setting_column)
        if normalized(expected) in {"", "model bepaalt"}:
            continue
        if normalized(expected) != normalized(generated.get(output_column)):
            return False
    return True


def check_manual_rows(
    number: int,
    criterion: str,
    settings: dict[str, Any],
    output: dict[str, Any],
    setting_name: str,
    settings_table: str,
    output_section: str,
    mapping: dict[str, str],
    row_label: str,
) -> Result:
    mode = normalized(settings["patient"].get(setting_name))
    if mode not in {"zelf invoeren", "manual", "handmatig"}:
        return result(number, criterion, MISSING, f"{setting_name} staat niet op Zelf invoeren/Manual.")
    configured_rows = settings.get(settings_table)
    generated_rows = output["sections"].get(output_section)
    if configured_rows is None:
        return result(number, criterion, MISSING, f"Instellingstabblad voor {row_label} ontbreekt.")
    if not configured_rows:
        return result(number, criterion, MISSING, f"Er zijn geen handmatige {row_label} opgegeven.")
    if generated_rows is None:
        return result(number, criterion, MISSING, f"Uitvoertabel voor {row_label} ontbreekt.")
    missing_rows = []
    for configured in configured_rows:
        if not any(row_matches(configured, generated, mapping) for generated in generated_rows):
            description = ", ".join(
                f"{column}={text(value)}"
                for column, value in configured.items()
                if text(value) and normalized(column) != "toelichting"
            )
            missing_rows.append(description)
    if missing_rows:
        return result(number, criterion, FALSE, "Niet teruggevonden: " + "; ".join(missing_rows))
    return result(number, criterion, TRUE, f"Alle {len(configured_rows)} handmatige {row_label} zijn aanwezig.")


# ---------------------------------------------------------------------------
# Aanvullende, afzonderlijke technische controles
# ---------------------------------------------------------------------------


def matching_column(headers: list[str] | None, aliases: tuple[str, ...]) -> str | None:
    """Geef de werkelijke kolomnaam terug die met een alias overeenkomt."""
    if headers is None:
        return None
    by_key = {normalized(header): header for header in headers}
    for alias in aliases:
        if normalized(alias) in by_key:
            return by_key[normalized(alias)]
    return None


def matching_row_key(row: dict[str, Any], aliases: tuple[str, ...]) -> str | None:
    """Zoek een kolom in één rij zonder de waarde inhoudelijk te interpreteren."""
    by_key = {normalized(column): column for column in row}
    for alias in aliases:
        if normalized(alias) in by_key:
            return by_key[normalized(alias)]
    return None


def row_value(row: dict[str, Any], aliases: tuple[str, ...]) -> Any:
    column = matching_row_key(row, aliases)
    return None if column is None else row.get(column)


def section_rows_and_headers(
    output: dict[str, Any],
    section_name: str,
) -> tuple[list[dict[str, Any]] | None, list[str] | None]:
    return (
        output.get("sections", {}).get(section_name),
        output.get("section_headers", {}).get(section_name),
    )


def nonempty_field_check(
    number: int,
    criterion: str,
    rows: list[dict[str, Any]] | None,
    headers: list[str] | None,
    aliases: tuple[str, ...],
    row_name: str,
) -> Result:
    """Controleer één verplicht veld zonder meerdere criteria samen te voegen."""
    if rows is None or headers is None:
        return result(number, criterion, MISSING, f"De tabel voor {row_name} ontbreekt.")
    if not rows:
        return result(number, criterion, MISSING, f"Er zijn geen {row_name} om te controleren.")
    column = matching_column(headers, aliases)
    if column is None:
        return result(
            number,
            criterion,
            MISSING,
            "Benodigde kolom ontbreekt; verwachte naam of alias: " + ", ".join(aliases) + ".",
        )
    empty_rows = [str(index) for index, row in enumerate(rows, start=1) if not text(row.get(column))]
    if empty_rows:
        return result(number, criterion, FALSE, f"Leeg in rij/rijen: {', '.join(empty_rows)}.")
    return result(number, criterion, TRUE, f"Kolom '{column}' is gevuld in alle {len(rows)} rijen.")


def episode_identifiers(episode: dict[str, Any]) -> set[str]:
    """Accepteer een expliciete episode-ID én de exacte episodenaam als sleutel."""
    values = {
        normalized(row_value(episode, (alias,)))
        for alias in ("Episode-ID", "Episode ID", "episode_id", "Episode", "Episodenaam")
    }
    values.discard("")
    return values


def episode_label(episode: dict[str, Any], index: int) -> str:
    return text(row_value(episode, ("Episode", "Episodenaam", "Episode-ID"))) or f"rij {index}"


def episode_lookup(output: dict[str, Any]) -> dict[str, dict[str, Any]]:
    lookup: dict[str, dict[str, Any]] = {}
    for row in output.get("episodes") or []:
        for identifier in episode_identifiers(row):
            lookup[identifier] = row
    return lookup


def is_closed_status(value: Any) -> bool:
    return normalized(value) in {"closed", "afgesloten", "gesloten"}


def is_active_status(value: Any) -> bool:
    return normalized(value) in {"active", "actief", "open"}


def check_episode_start_present(output: dict[str, Any]) -> Result:
    criterion = "De startdatum van iedere episode is ingevuld."
    episodes = output.get("episodes")
    headers = output.get("episode_headers")
    return nonempty_field_check(
        13, criterion, episodes, headers, ("Startdatum", "Start date"), "episodes"
    )


def check_contact_not_before_episode_start(output: dict[str, Any]) -> Result:
    criterion = "De datum van ieder contact ligt op of na de startdatum van de gekoppelde episode."
    contacts = output.get("contacts")
    episodes = episode_lookup(output)
    if contacts is None or output.get("episodes") is None:
        return result(16, criterion, MISSING, "Journaal of Episodelijst ontbreekt.")
    if not contacts:
        return result(16, criterion, MISSING, "Er zijn geen contacten.")
    violations = []
    unavailable = []
    for contact in contacts:
        contact_id = text(contact.get("contact_id")) or "onbekend"
        episode = episodes.get(normalized(contact.get("episode")))
        start = parse_date(row_value(episode, ("Startdatum", "Start date"))) if episode else None
        contact_date = contact.get("date")
        if episode is None or start is None or contact_date is None:
            unavailable.append(contact_id)
        elif contact_date < start:
            violations.append(f"{contact_id}: {contact_date.isoformat()} vóór {start.isoformat()}")
    if violations:
        return result(16, criterion, FALSE, "; ".join(violations))
    if unavailable:
        return result(16, criterion, MISSING, "Koppeling of datum ontbreekt bij: " + ", ".join(unavailable) + ".")
    return result(16, criterion, TRUE, "Geen contact ligt vóór de startdatum van de gekoppelde episode.")


def check_contact_not_after_closed_episode_end(output: dict[str, Any]) -> Result:
    criterion = (
        "De datum van ieder contact ligt op of vóór de einddatum van de gekoppelde "
        "afgesloten episode."
    )
    contacts = output.get("contacts")
    episodes = episode_lookup(output)
    if contacts is None or output.get("episodes") is None:
        return result(17, criterion, MISSING, "Journaal of Episodelijst ontbreekt.")
    eligible = []
    unavailable = []
    violations = []
    for contact in contacts:
        episode = episodes.get(normalized(contact.get("episode")))
        if episode is None:
            unavailable.append(text(contact.get("contact_id")) or "onbekend")
            continue
        if not is_closed_status(row_value(episode, ("Status", "Episodestatus"))):
            continue
        eligible.append(contact)
        end = parse_date(row_value(episode, ("Einddatum", "End date")))
        contact_date = contact.get("date")
        if end is None or contact_date is None:
            unavailable.append(text(contact.get("contact_id")) or "onbekend")
        elif contact_date > end:
            violations.append(
                f"{text(contact.get('contact_id'))}: {contact_date.isoformat()} na {end.isoformat()}"
            )
    if violations:
        return result(17, criterion, FALSE, "; ".join(violations))
    if unavailable:
        return result(17, criterion, MISSING, "Koppeling of datum ontbreekt bij: " + ", ".join(unavailable) + ".")
    if not eligible:
        return result(17, criterion, MISSING, "Er zijn geen contacten gekoppeld aan afgesloten episodes.")
    return result(17, criterion, TRUE, "Geen contact ligt na het einde van de gekoppelde afgesloten episode.")


def check_contact_order(output: dict[str, Any]) -> Result:
    criterion = "Ieder contact staat in oplopende chronologische volgorde."
    contacts = output.get("contacts")
    if contacts is None:
        return result(18, criterion, MISSING, "Journaal ontbreekt.")
    if len(contacts) < 2:
        return result(18, criterion, MISSING, "Minder dan twee contacten; volgorde is niet toetsbaar.")
    missing = [text(row.get("contact_id")) for row in contacts if row.get("date") is None]
    if missing:
        return result(18, criterion, MISSING, "Contactdatum ontbreekt bij: " + ", ".join(missing) + ".")
    dates = [row["date"] for row in contacts]
    if dates != sorted(dates):
        return result(18, criterion, FALSE, "De volgorde in het Journaal is niet oplopend op contactdatum.")
    return result(18, criterion, TRUE, "De contacten staan in niet-afnemende chronologische volgorde.")


def check_single_episode_status(output: dict[str, Any]) -> Result:
    criterion = "Iedere episode heeft exact één waarde in het veld episodestatus."
    episodes = output.get("episodes")
    headers = output.get("episode_headers")
    if episodes is None or headers is None:
        return result(19, criterion, MISSING, "Episodelijst ontbreekt.")
    if not episodes:
        return result(19, criterion, MISSING, "Er zijn geen episodes.")
    column = matching_column(headers, ("Status", "Episodestatus"))
    if column is None:
        return result(19, criterion, MISSING, "Kolom Status/Episodestatus ontbreekt.")
    invalid = []
    for index, row in enumerate(episodes, start=1):
        value = text(row.get(column))
        if normalized(value) not in {"active", "actief", "open", "closed", "afgesloten", "gesloten"}:
            invalid.append(f"{episode_label(row, index)}='{value or '<leeg>'}'")
    if invalid:
        return result(19, criterion, FALSE, "Geen exact toegestane enkelvoudige status bij: " + "; ".join(invalid))
    return result(19, criterion, TRUE, "Iedere episode heeft exact één status: active/actief of closed/afgesloten.")


def check_closed_episode_has_end_date(output: dict[str, Any]) -> Result:
    criterion = "Iedere episode met status closed heeft een einddatum."
    episodes = output.get("episodes")
    if episodes is None:
        return result(20, criterion, MISSING, "Episodelijst ontbreekt.")
    closed = [row for row in episodes if is_closed_status(row_value(row, ("Status", "Episodestatus")))]
    if not closed:
        return result(20, criterion, MISSING, "Er zijn geen episodes met status closed/afgesloten.")
    empty = [episode_label(row, index) for index, row in enumerate(closed, start=1) if not text(row_value(row, ("Einddatum", "End date")))]
    if empty:
        return result(20, criterion, FALSE, "Einddatum ontbreekt bij: " + ", ".join(empty) + ".")
    return result(20, criterion, TRUE, "Iedere afgesloten episode heeft een einddatum.")


def check_active_episode_has_no_end_date(output: dict[str, Any]) -> Result:
    criterion = "Iedere episode met status active heeft geen einddatum."
    episodes = output.get("episodes")
    if episodes is None:
        return result(21, criterion, MISSING, "Episodelijst ontbreekt.")
    active = [row for row in episodes if is_active_status(row_value(row, ("Status", "Episodestatus")))]
    if not active:
        return result(21, criterion, MISSING, "Er zijn geen episodes met status active/actief.")
    filled = [episode_label(row, index) for index, row in enumerate(active, start=1) if text(row_value(row, ("Einddatum", "End date")))]
    if filled:
        return result(21, criterion, FALSE, "Actieve episode met einddatum: " + ", ".join(filled) + ".")
    return result(21, criterion, TRUE, "Geen actieve episode heeft een einddatum.")


def check_medication_start_date(output: dict[str, Any]) -> Result:
    rows, headers = section_rows_and_headers(output, "medication")
    return nonempty_field_check(
        22,
        "Iedere medicatieregel heeft een startdatum.",
        rows,
        headers,
        ("Startdatum", "Start date"),
        "medicatieregels",
    )


def medication_date_order_check(
    number: int,
    criterion: str,
    output: dict[str, Any],
    later_aliases: tuple[str, ...],
    later_label: str,
) -> Result:
    rows, headers = section_rows_and_headers(output, "medication")
    if rows is None or headers is None:
        return result(number, criterion, MISSING, "Medicatieoverzicht ontbreekt.")
    if not rows:
        return result(number, criterion, MISSING, "Er zijn geen medicatieregels.")
    start_column = matching_column(headers, ("Startdatum", "Start date"))
    later_column = matching_column(headers, later_aliases)
    if start_column is None or later_column is None:
        return result(number, criterion, MISSING, f"Kolom Startdatum of {later_label} ontbreekt.")
    applicable = []
    unavailable = []
    violations = []
    for index, row in enumerate(rows, start=1):
        if not text(row.get(later_column)):
            continue
        applicable.append(index)
        start = parse_date(row.get(start_column))
        later = parse_date(row.get(later_column))
        if start is None or later is None:
            unavailable.append(str(index))
        elif later < start:
            violations.append(f"rij {index}: {later_label} {later} vóór start {start}")
    if violations:
        return result(number, criterion, FALSE, "; ".join(violations))
    if unavailable:
        return result(number, criterion, MISSING, "Ongeldige/ontbrekende datum in rij: " + ", ".join(unavailable) + ".")
    if not applicable:
        return result(number, criterion, MISSING, f"Geen medicatieregel bevat een {later_label}.")
    return result(number, criterion, TRUE, f"Alle ingevulde {later_label.lower()}s liggen op of na de startdatum.")


def check_medication_indication_not_before_episode(output: dict[str, Any]) -> Result:
    criterion = (
        "De indicatie van een medicatieregel noemt geen episode die pas na de "
        "startdatum van die regel begint."
    )
    number = 65
    rows, headers = section_rows_and_headers(output, "medication")
    if rows is None or headers is None or not rows:
        return result(number, criterion, MISSING, "Medicatieoverzicht ontbreekt of is leeg.")
    indication_column = matching_column(headers, ("Indicatie", "Indication"))
    start_column = matching_column(headers, ("Startdatum", "Start date"))
    drug_column = matching_column(headers, ("Geneesmiddel", "Medicatie", "Drug"))
    if indication_column is None or start_column is None:
        return result(number, criterion, MISSING, "Kolom Indicatie of Startdatum ontbreekt.")
    episodes = output.get("episodes") or []
    if not episodes:
        return result(number, criterion, MISSING, "Episodelijst ontbreekt.")

    # Zoeknamen per episode: de volledige naam en, bij 'A / B', ook de delen.
    zoeknamen: list[tuple[str, str, date]] = []
    for episode in episodes:
        naam = text(row_value(episode, ("Episode", "Episodenaam")))
        start = parse_date(row_value(episode, ("Startdatum", "Start date")))
        if not naam or start is None:
            continue
        delen = {naam} | {deel.strip() for deel in naam.split("/") if deel.strip()}
        for deel in delen:
            zoeknamen.append((normalized(deel), naam, start))

    gecontroleerd = 0
    violations = []
    for index, row in enumerate(rows, start=1):
        indicatie = normalized(row.get(indication_column))
        medicatie_start = parse_date(row.get(start_column))
        if not indicatie or medicatie_start is None:
            continue
        gevonden = {naam: start for zoek, naam, start in zoeknamen if zoek and zoek in indicatie}
        if not gevonden:
            continue
        gecontroleerd += 1
        for naam, episode_start in gevonden.items():
            if episode_start > medicatie_start:
                middel = text(row.get(drug_column)) if drug_column else f"rij {index}"
                violations.append(
                    f"{middel} (start {medicatie_start.isoformat()}): indicatie noemt "
                    f"'{naam}', episode start pas {episode_start.isoformat()}"
                )
    if violations:
        return result(number, criterion, FALSE, "; ".join(violations) + ".")
    if not gecontroleerd:
        return result(number, criterion, MISSING, "Geen indicatie bevat een herkenbare episodenaam.")
    return result(number, criterion, TRUE, f"{gecontroleerd} indicaties met episodenaam gecontroleerd; geen indicatie loopt vooruit op de episode.")

def check_medication_end_date_order(output: dict[str, Any]) -> Result:
    return medication_date_order_check(
        23,
        "Iedere ingevulde einddatum ligt op of na de startdatum van de medicatie.",
        output,
        ("Einddatum",),
        "Einddatum",
    )


def check_discontinued_medication_has_stop_date(output: dict[str, Any]) -> Result:
    criterion = "Iedere medicatieregel met status discontinued heeft een stopdatum."
    rows, headers = section_rows_and_headers(output, "medication")
    if rows is None or headers is None:
        return result(25, criterion, MISSING, "Medicatieoverzicht ontbreekt.")
    status_column = matching_column(headers, ("Status", "Medicatiestatus"))
    stop_column = matching_column(headers, ("Stopdatum", "Einddatum", "End date"))
    if status_column is None or stop_column is None:
        return result(25, criterion, MISSING, "Kolom Status of Stopdatum/Einddatum ontbreekt.")
    discontinued = [
        (index, row) for index, row in enumerate(rows, start=1)
        if normalized(row.get(status_column)) in {"discontinued", "gestopt", "stopgezet"}
    ]
    if not discontinued:
        return result(25, criterion, MISSING, "Er zijn geen gestopte medicatieregels.")
    empty = [str(index) for index, row in discontinued if not text(row.get(stop_column))]
    if empty:
        return result(25, criterion, FALSE, "Einddatum ontbreekt in rij/rijen: " + ", ".join(empty) + ".")
    return result(25, criterion, TRUE, "Iedere gestopte medicatieregel heeft een einddatum.")


def check_one_time_medication_date(output: dict[str, Any]) -> Result:
    criterion = "Iedere eenmalige medicatie heeft een vastgelegde toedieningsdatum of einddatum."
    rows, headers = section_rows_and_headers(output, "medication")
    if rows is None or headers is None:
        return result(26, criterion, MISSING, "Medicatieoverzicht ontbreekt.")
    status_column = matching_column(headers, ("Status", "Medicatiestatus"))
    administration_column = matching_column(headers, ("Toedieningsdatum", "Administration date"))
    end_column = matching_column(headers, ("Einddatum", "Stopdatum", "End date"))
    if status_column is None or (administration_column is None and end_column is None):
        return result(26, criterion, MISSING, "Kolom Status en/of Toedieningsdatum/Einddatum ontbreekt.")
    one_time = [
        (index, row) for index, row in enumerate(rows, start=1)
        if normalized(row.get(status_column)) in {"eenmalig", "one-time", "one time"}
    ]
    if not one_time:
        return result(26, criterion, MISSING, "Er zijn geen eenmalige medicatieregels.")
    empty = []
    for index, row in one_time:
        administration = row.get(administration_column) if administration_column else None
        end = row.get(end_column) if end_column else None
        if not text(administration) and not text(end):
            empty.append(str(index))
    if empty:
        return result(26, criterion, FALSE, "Toedienings- en einddatum ontbreken in rij/rijen: " + ", ".join(empty) + ".")
    return result(26, criterion, TRUE, "Iedere eenmalige medicatie heeft een toedienings- of einddatum.")


def check_allergen_present(output: dict[str, Any]) -> Result:
    rows, headers = section_rows_and_headers(output, "allergies")
    return nonempty_field_check(
        27,
        "Het veld allergeen is ingevuld wanneer een allergieregistratie aanwezig is.",
        rows,
        headers,
        ("Allergeen", "Allergen"),
        "allergieregistraties",
    )


def check_no_known_allergy_conflict(output: dict[str, Any]) -> Result:
    criterion = (
        "De registratie 'geen bekende allergieën' komt niet tegelijkertijd voor "
        "met een actieve allergie."
    )
    rows, headers = section_rows_and_headers(output, "allergies")
    if rows is None or headers is None:
        return result(29, criterion, MISSING, "Allergielijst ontbreekt.")
    allergen_column = matching_column(headers, ("Allergeen", "Allergen"))
    status_column = matching_column(headers, ("Status", "Allergiestatus"))
    if allergen_column is None or status_column is None:
        return result(29, criterion, MISSING, "Kolom Allergeen of Status ontbreekt.")
    none_markers = {
        "geen bekende allergie", "geen bekende allergieën", "geen allergie",
        "geen allergieën", "no known allergy", "no known allergies", "none",
    }
    has_none = any(normalized(row.get(allergen_column)) in none_markers for row in rows)
    active_rows = [
        index for index, row in enumerate(rows, start=1)
        if normalized(row.get(allergen_column)) not in none_markers
        and normalized(row.get(status_column)) in {"actief", "active"}
    ]
    if has_none and active_rows:
        return result(29, criterion, FALSE, "Een 'geen bekende allergieën'-registratie staat naast actieve allergie in rij/rijen: " + ", ".join(map(str, active_rows)) + ".")
    return result(29, criterion, TRUE, "Geen gelijktijdige tegenspraak tussen 'geen bekende allergieën' en een actieve allergie gevonden.")


LAB_TEST_ALIASES = ("Bepaling", "Testnaam", "Test", "Test name")
LAB_VALUE_ALIASES = ("Waarde", "Uitslagwaarde", "Resultaat", "Result value")
LAB_UNIT_ALIASES = ("Eenheid", "Unit")
LAB_REQUEST_ID_ALIASES = ("Aanvraag-ID", "Aanvraag ID", "Request-ID", "Request ID")
LAB_REPEAT_ID_ALIASES = ("Herhaalde-meting-ID", "Herhaal-ID", "Meting-ID", "Repeat measurement ID")
LAB_SAMPLE_TIME_ALIASES = ("Afnametijdstip", "Afnametijd", "Sample time")
LAB_LOWER_ALIASES = ("Referentie-ondergrens", "Referentie_ondergrens", "Ondergrens", "Reference lower")
LAB_UPPER_ALIASES = ("Referentie-bovengrens", "Referentie_bovengrens", "Bovengrens", "Reference upper")
LAB_INTERVAL_ALIASES = ("Referentiewaarde", "Referentie-interval", "Reference interval")


def check_lab_field(
    number: int,
    criterion: str,
    output: dict[str, Any],
    aliases: tuple[str, ...],
) -> Result:
    rows, headers = section_rows_and_headers(output, "laboratory")
    return nonempty_field_check(number, criterion, rows, headers, aliases, "laboratoriumuitslagen")


def numeric_text(value: Any) -> float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    raw = text(value).replace(" ", "").replace(",", ".")
    match = re.fullmatch(r"(?:[<>]=?|≤|≥)?(-?\d+(?:\.\d+)?)", raw)
    return float(match.group(1)) if match else None


LAB_CATALOG_SHEET = "Labcatalogus"
LAB_DEVIATION_ALIASES = ("Afwijking", "Afwijkend", "Flag")
LAB_DATE_ALIASES = ("Datum", "Uitslagdatum", "Afnamedatum")
CATALOG_SYNONYM_ALIASES = ("Synoniemen", "Synoniem", "Synonyms")
CATALOG_ALT_UNIT_ALIASES = ("Eenheid_alternatieven", "Eenheid alternatieven", "Alternative units")
CATALOG_CONDITION_ALIASES = ("Conditie", "Condition")
CATALOG_LOWER_INCLUSIVE_ALIASES = ("Ondergrens_inclusief", "Ondergrens inclusief")
CATALOG_UPPER_INCLUSIVE_ALIASES = ("Bovengrens_inclusief", "Bovengrens inclusief")
CATALOG_GREY_LOWER_ALIASES = ("Twijfelzone_ondergrens", "Twijfelzone ondergrens")
CATALOG_GREY_UPPER_ALIASES = ("Twijfelzone_bovengrens", "Twijfelzone bovengrens")
DEVIATION_LABELS = {"laag": "Laag", "normaal": "Normaal", "hoog": "Hoog"}


def read_lab_catalog(path: Path | None) -> list[dict[str, Any]] | None:
    """Lees de labcatalogus.

    Gebruikt bij voorkeur het tabblad 'Labcatalogus' (zoals in
    LESA_referentiewaarden.xlsx); anders het eerste tabblad.
    """
    if path is None:
        return None
    if not path.exists():
        raise FileNotFoundError(f"Laboratoriumcatalogus niet gevonden: {path}")
    workbook = load_workbook(path, data_only=True)
    sheet_name = LAB_CATALOG_SHEET if LAB_CATALOG_SHEET in workbook.sheetnames else workbook.sheetnames[0]
    sheet = workbook[sheet_name]
    header_row = None
    for row_number in range(1, min(sheet.max_row, 30) + 1):
        values = [text(sheet.cell(row_number, column).value) for column in range(1, sheet.max_column + 1)]
        if matching_column(values, LAB_TEST_ALIASES):
            header_row = row_number
            break
    if header_row is None:
        raise ValueError(f"Laboratoriumcatalogus (tabblad {sheet_name}) bevat geen kolom Bepaling/Testnaam.")
    return read_simple_table(sheet, header_row)


def catalog_names(row: dict[str, Any]) -> set[str]:
    names = {normalized(row_value(row, LAB_TEST_ALIASES))}
    for synonym in text(row_value(row, CATALOG_SYNONYM_ALIASES)).split(";"):
        if synonym.strip():
            names.add(normalized(synonym))
    names.discard("")
    return names


def catalog_matches(catalog: list[dict[str, Any]], test_name: Any) -> list[dict[str, Any]]:
    """Catalogusregels waarvan de bepaling of een synoniem exact gelijk is aan de testnaam."""
    wanted = normalized(test_name)
    if not wanted:
        return []
    return [row for row in catalog if wanted in catalog_names(row)]


_SUPERSCRIPTS = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁻", "0123456789-")


def normalized_unit(value: Any) -> str:
    """Vergelijk eenheden zonder te letten op notatieverschillen.

    Genegeerd: hoofdletters, spaties, µ/μ versus u, × versus x, superscript
    versus ^ of E (10⁹ = 10^9 = 10E9) en komma versus punt.
    """
    raw = text(value).translate(_SUPERSCRIPTS).casefold()
    raw = raw.replace("µ", "u").replace("μ", "u").replace("×", "x").replace("*", "x")
    raw = raw.replace(",", ".")
    raw = re.sub(r"\s+", "", raw)
    raw = re.sub(r"10(?:\^|e)(-?\d+)", r"10\1", raw)
    raw = re.sub(r"^x(?=10)", "", raw)
    return raw


def catalog_units(row: dict[str, Any]) -> set[str]:
    units = {normalized_unit(row_value(row, LAB_UNIT_ALIASES))}
    for alternative in text(row_value(row, CATALOG_ALT_UNIT_ALIASES)).split(";"):
        if alternative.strip():
            units.add(normalized_unit(alternative))
    units.discard("")
    return units


def output_patient_age_and_sex(output: dict[str, Any]) -> tuple[int | None, str]:
    patient = output.get("patient") or {}
    age_match = re.search(r"\d+", text(patient.get("Leeftijd einde dossierperiode")))
    age = int(age_match.group()) if age_match else None
    sex = normalized(patient.get("Formeel geslacht"))
    return age, sex


def age_on_date(output: dict[str, Any], on_date: date | None) -> int | None:
    """Leeftijd op de labdatum; anders de leeftijd aan het einde van het dossier."""
    patient = output.get("patient") or {}
    birth_date = parse_date(patient.get("Geboortedatum"))
    if birth_date is not None and on_date is not None:
        years = on_date.year - birth_date.year
        if (on_date.month, on_date.day) < (birth_date.month, birth_date.day):
            years -= 1
        return years
    return output_patient_age_and_sex(output)[0]


def lab_row_age(output: dict[str, Any], row: dict[str, Any]) -> int | None:
    return age_on_date(output, parse_date(row_value(row, LAB_DATE_ALIASES)))


def catalogue_row_applies(row: dict[str, Any], age: int | None, sex: str) -> bool:
    # Regels met een conditie (zwangerschap, neonaat, indicatie, ...) zijn niet
    # uit het dossier af te leiden en worden daarom niet automatisch toegepast.
    if text(row_value(row, CATALOG_CONDITION_ALIASES)):
        return False
    row_sex = normalized(row_value(row, ("Geslacht", "Sex")))
    if row_sex and row_sex not in {"alle", "all", "beide", sex}:
        return False
    min_age = numeric_text(row_value(row, ("Leeftijd_min", "Minimumleeftijd", "Age min")))
    max_age = numeric_text(row_value(row, ("Leeftijd_max", "Maximumleeftijd", "Age max")))
    if (min_age is not None or max_age is not None) and age is None:
        return False
    if age is not None and min_age is not None and age < min_age:
        return False
    if age is not None and max_age is not None and age > max_age:
        return False
    return True


def applicable_catalog_rows(
    catalog: list[dict[str, Any]],
    output: dict[str, Any],
    row: dict[str, Any],
    test_column: str,
    unit_column: str,
) -> list[dict[str, Any]]:
    """Catalogusregels voor deze test, eenheid, leeftijd op labdatum en geslacht."""
    _, sex = output_patient_age_and_sex(output)
    age = lab_row_age(output, row)
    unit = normalized_unit(row.get(unit_column))
    return [
        item for item in catalog_matches(catalog, row.get(test_column))
        if unit in catalog_units(item) and catalogue_row_applies(item, age, sex)
    ]


def catalog_says_not_testable(matches: list[dict[str, Any]]) -> bool:
    """True als de catalogus de test kent maar expliciet geen interval geeft."""
    return bool(matches) and all(
        catalog_reference_required(item) is False and parse_reference_bounds(item) == (None, None)
        for item in matches
    )


def check_lab_unit_against_catalog(output: dict[str, Any], catalog: list[dict[str, Any]] | None) -> Result:
    criterion = "De geregistreerde eenheid is gelijk aan (een toegestane notatie van) de eenheid in de testcatalogus."
    if catalog is None:
        return result(38, criterion, MISSING, "Geen machineleesbare laboratoriumcatalogus meegegeven.")
    rows, headers = section_rows_and_headers(output, "laboratory")
    if rows is None or headers is None or not rows:
        return result(38, criterion, MISSING, "Laboratoriumtabel ontbreekt of is leeg.")
    test_column = matching_column(headers, LAB_TEST_ALIASES)
    unit_column = matching_column(headers, LAB_UNIT_ALIASES)
    if test_column is None or unit_column is None:
        return result(38, criterion, MISSING, "Kolom Bepaling/Testnaam of Eenheid ontbreekt.")
    unavailable = []
    violations = []
    for index, row in enumerate(rows, start=1):
        matches = catalog_matches(catalog, row.get(test_column))
        allowed = set()
        shown = set()
        for item in matches:
            allowed |= catalog_units(item)
            if text(row_value(item, LAB_UNIT_ALIASES)):
                shown.add(text(row_value(item, LAB_UNIT_ALIASES)))
        if not allowed:
            unavailable.append(f"{index} ({text(row.get(test_column)) or '<leeg>'})")
        elif normalized_unit(row.get(unit_column)) not in allowed:
            violations.append(f"rij {index} {text(row.get(test_column))}: '{text(row.get(unit_column))}', verwacht {sorted(shown)}")
    if violations:
        return result(38, criterion, FALSE, "; ".join(violations))
    if unavailable:
        return result(38, criterion, MISSING, "Test niet in catalogus voor rij/rijen: " + ", ".join(unavailable) + ".")
    return result(38, criterion, TRUE, "Alle eenheden komen overeen met de testcatalogus.")


_NUMBER = r"-?\d+(?:[.,]\d+)?"


def _to_float(value: str) -> float:
    return float(value.replace(",", "."))


def parse_reference_bounds(row: dict[str, Any]) -> tuple[float | None, float | None]:
    """Lees (ondergrens, bovengrens); een eenzijdige grens geeft None aan de andere kant.

    Herkent aparte grenskolommen of tekst als '4,0-10,0 x10^9/L', '< 45 U/L',
    '≤ 0,35' en '> 30 nmol/L'.
    """
    lower = numeric_text(row_value(row, LAB_LOWER_ALIASES))
    upper = numeric_text(row_value(row, LAB_UPPER_ALIASES))
    if lower is not None or upper is not None:
        return lower, upper
    interval = text(row_value(row, LAB_INTERVAL_ALIASES))
    match = re.match(rf"\s*({_NUMBER})\s*(?:-|–|—|t/m|tot)\s*({_NUMBER})", interval, re.I)
    if match:
        return _to_float(match.group(1)), _to_float(match.group(2))
    match = re.match(rf"\s*(<=?|≤|>=?|≥)\s*({_NUMBER})", interval)
    if match:
        bound = _to_float(match.group(2))
        return (None, bound) if match.group(1) in {"<", "<=", "≤"} else (bound, None)
    return None, None


def catalog_reference_required(row: dict[str, Any]) -> bool | None:
    value = normalized(row_value(row, ("Referentie_verplicht", "Referentie verplicht", "Reference required")))
    if value in {"ja", "yes", "true", "1"}:
        return True
    if value in {"nee", "no", "false", "0"}:
        return False
    return None


def check_required_reference_bounds(output: dict[str, Any], catalog: list[dict[str, Any]] | None) -> Result:
    criterion = (
        "Iedere test waarvoor een referentie-interval verplicht is, heeft de onder- en/of bovengrens "
        "die de catalogus voor die test definieert."
    )
    if catalog is None:
        return result(39, criterion, MISSING, "Geen machineleesbare laboratoriumcatalogus meegegeven.")
    rows, headers = section_rows_and_headers(output, "laboratory")
    if rows is None or headers is None or not rows:
        return result(39, criterion, MISSING, "Laboratoriumtabel ontbreekt of is leeg.")
    test_column = matching_column(headers, LAB_TEST_ALIASES)
    if test_column is None:
        return result(39, criterion, MISSING, "Kolom Bepaling/Testnaam ontbreekt.")
    unit_column = matching_column(headers, LAB_UNIT_ALIASES)
    required_rows = []
    unavailable = []
    for index, row in enumerate(rows, start=1):
        matches = catalog_matches(catalog, row.get(test_column))
        flags = {catalog_reference_required(item) for item in matches}
        flags.discard(None)
        if not flags:
            unavailable.append(f"{index} ({text(row.get(test_column)) or '<leeg>'})")
        elif True in flags:
            # Alleen de catalogusregels voor de leeftijd op de labdatum, het
            # geslacht en de eenheid bepalen welke grenzen verplicht zijn. Zo
            # telt bijvoorbeeld de ondergrens van de BSE bij kinderen niet mee
            # voor een volwassene, voor wie LESA alleen een bovengrens geeft.
            applicable = (
                applicable_catalog_rows(catalog, output, row, test_column, unit_column)
                if unit_column is not None else []
            )
            if not applicable:
                unavailable.append(
                    f"{index} ({text(row.get(test_column))}: geen catalogusregel voor deze "
                    "leeftijd, dit geslacht of deze eenheid)"
                )
                continue
            needs_lower = any(parse_reference_bounds(item)[0] is not None for item in applicable)
            needs_upper = any(parse_reference_bounds(item)[1] is not None for item in applicable)
            required_rows.append((index, row, needs_lower, needs_upper))
    missing = []
    for index, row, needs_lower, needs_upper in required_rows:
        lower, upper = parse_reference_bounds(row)
        if (needs_lower and lower is None) or (needs_upper and upper is None):
            missing.append(f"{index} ({text(row.get(test_column))})")
    if missing:
        return result(39, criterion, FALSE, "Vereiste referentiegrens ontbreekt in rij/rijen: " + ", ".join(missing) + ".")
    if unavailable:
        return result(39, criterion, MISSING, "Catalogus vermeldt niet of een interval verplicht is voor rij/rijen: " + ", ".join(unavailable) + ".")
    if not required_rows:
        return result(39, criterion, MISSING, "Geen test is in de catalogus als referentie-intervalplichtig gemarkeerd.")
    return result(39, criterion, TRUE, "Alle intervalplichtige tests hebben de vereiste referentiegrens(en).")


def check_reference_lower_below_upper(output: dict[str, Any]) -> Result:
    criterion = "De ondergrens van het referentie-interval is kleiner dan de bovengrens."
    rows, headers = section_rows_and_headers(output, "laboratory")
    if rows is None or headers is None or not rows:
        return result(40, criterion, MISSING, "Laboratoriumtabel ontbreekt of is leeg.")
    intervals = []
    for index, row in enumerate(rows, start=1):
        lower, upper = parse_reference_bounds(row)
        # Eenzijdige grenzen (bijv. '< 45') hebben geen onder- én bovengrens om te vergelijken.
        if lower is not None and upper is not None:
            intervals.append((index, lower, upper))
    violations = [f"rij {index}: {lower} >= {upper}" for index, lower, upper in intervals if lower >= upper]
    if violations:
        return result(40, criterion, FALSE, "; ".join(violations))
    if not intervals:
        return result(40, criterion, MISSING, "Geen tweezijdig numeriek referentie-interval gevonden.")
    return result(40, criterion, TRUE, "Bij alle tweezijdige intervallen is de ondergrens kleiner dan de bovengrens.")


def check_reference_interval_against_catalog(output: dict[str, Any], catalog: list[dict[str, Any]] | None) -> Result:
    criterion = (
        "Het referentie-interval is gelijk aan het interval in de referentietabel "
        "voor test, eenheid, leeftijdscategorie (op de labdatum) en geslacht."
    )
    if catalog is None:
        return result(41, criterion, MISSING, "Geen machineleesbare laboratoriumcatalogus meegegeven.")
    rows, headers = section_rows_and_headers(output, "laboratory")
    if rows is None or headers is None or not rows:
        return result(41, criterion, MISSING, "Laboratoriumtabel ontbreekt of is leeg.")
    test_column = matching_column(headers, LAB_TEST_ALIASES)
    unit_column = matching_column(headers, LAB_UNIT_ALIASES)
    if test_column is None or unit_column is None:
        return result(41, criterion, MISSING, "Kolom Bepaling/Testnaam of Eenheid ontbreekt.")
    unavailable = []
    violations = []
    skipped = 0
    checked = 0
    for index, row in enumerate(rows, start=1):
        label = f"rij {index} ({text(row.get(test_column)) or '<leeg>'})"
        if catalog_says_not_testable(catalog_matches(catalog, row.get(test_column))):
            skipped += 1
            continue
        matches = applicable_catalog_rows(catalog, output, row, test_column, unit_column)
        catalog_bounds = {parse_reference_bounds(item) for item in matches}
        catalog_bounds.discard((None, None))
        actual_bounds = parse_reference_bounds(row)
        if len(catalog_bounds) != 1:
            reason = "meerdere passende catalogusregels" if len(catalog_bounds) > 1 else "geen passende catalogusregel"
            unavailable.append(f"{label}: {reason}")
        elif actual_bounds == (None, None):
            unavailable.append(f"{label}: referentiewaarde in dossier niet numeriek leesbaar ('{text(row_value(row, LAB_INTERVAL_ALIASES))}')")
        elif actual_bounds not in catalog_bounds:
            violations.append(f"{label}: dossier {format_bounds(actual_bounds)}, catalogus {format_bounds(next(iter(catalog_bounds)))}")
        else:
            checked += 1
    if violations:
        return result(41, criterion, FALSE, "; ".join(violations))
    if unavailable:
        return result(41, criterion, MISSING, "Niet toetsbaar: " + "; ".join(unavailable) + ".")
    if not checked:
        return result(41, criterion, MISSING, "Geen uitslag met een toetsbaar catalogusinterval.")
    extra = f" {skipped} uitslag(en) zonder vast LESA-interval overgeslagen." if skipped else ""
    return result(41, criterion, TRUE, f"Alle {checked} toetsbare referentie-intervallen komen overeen met de catalogus.{extra}")


def format_number(value: float | None) -> str:
    return "" if value is None else f"{value:g}".replace(".", ",")


def format_bounds(bounds: tuple[float | None, float | None]) -> str:
    lower, upper = bounds
    if lower is None:
        return f"< {format_number(upper)}"
    if upper is None:
        return f"> {format_number(lower)}"
    return f"{format_number(lower)}-{format_number(upper)}"


def parse_lab_value(value: Any) -> float | None:
    """Alleen een kale getalswaarde; '< 5' of tekst geeft None (niet eenduidig te toetsen)."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    raw = text(value).replace(" ", "")
    if re.fullmatch(_NUMBER, raw):
        return _to_float(raw)
    return None


def expected_deviation(value: float, item: dict[str, Any]) -> set[str]:
    """Welke afwijkingsmarkering(en) bij deze waarde horen volgens één catalogusregel."""
    lower, upper = parse_reference_bounds(item)
    lower_inclusive = normalized(row_value(item, CATALOG_LOWER_INCLUSIVE_ALIASES)) != "nee"
    upper_inclusive = normalized(row_value(item, CATALOG_UPPER_INCLUSIVE_ALIASES)) != "nee"
    if lower is not None and (value < lower or (value == lower and not lower_inclusive)):
        expected = {"Laag"}
    elif upper is not None and (value > upper or (value == upper and not upper_inclusive)):
        expected = {"Hoog"}
    else:
        expected = {"Normaal"}
    grey_lower = numeric_text(row_value(item, CATALOG_GREY_LOWER_ALIASES))
    grey_upper = numeric_text(row_value(item, CATALOG_GREY_UPPER_ALIASES))
    if grey_lower is not None and grey_upper is not None and grey_lower <= value <= grey_upper:
        # Twijfelzone: zowel 'Normaal' als de afwijkende kant zijn verdedigbaar.
        expected |= {"Normaal", "Hoog" if lower is None else "Laag"}
    return expected


def check_lab_value_deviation_against_catalog(output: dict[str, Any], catalog: list[dict[str, Any]] | None) -> Result:
    criterion = (
        "Iedere numerieke laboratoriumuitslag binnen het LESA-referentie-interval is als 'Normaal' "
        "gemarkeerd en iedere uitslag daarbuiten als 'Laag' of 'Hoog'."
    )
    number = 64
    if catalog is None:
        return result(number, criterion, MISSING, "Geen machineleesbare laboratoriumcatalogus meegegeven.")
    rows, headers = section_rows_and_headers(output, "laboratory")
    if rows is None or headers is None or not rows:
        return result(number, criterion, MISSING, "Laboratoriumtabel ontbreekt of is leeg.")
    test_column = matching_column(headers, LAB_TEST_ALIASES)
    unit_column = matching_column(headers, LAB_UNIT_ALIASES)
    value_column = matching_column(headers, LAB_VALUE_ALIASES)
    deviation_column = matching_column(headers, LAB_DEVIATION_ALIASES)
    if None in (test_column, unit_column, value_column, deviation_column):
        return result(number, criterion, MISSING, "Kolom Bepaling, Eenheid, Waarde of Afwijking ontbreekt.")
    unavailable = []
    violations = []
    outside = []
    skipped = 0
    checked = 0
    for index, row in enumerate(rows, start=1):
        name = text(row.get(test_column)) or "<leeg>"
        label = f"rij {index} ({name})"
        if catalog_says_not_testable(catalog_matches(catalog, row.get(test_column))):
            skipped += 1
            continue
        value = parse_lab_value(row.get(value_column))
        if value is None:
            unavailable.append(f"{label}: waarde '{text(row.get(value_column))}' niet als getal te toetsen")
            continue
        matches = applicable_catalog_rows(catalog, output, row, test_column, unit_column)
        bounded = [item for item in matches if parse_reference_bounds(item) != (None, None)]
        distinct = {parse_reference_bounds(item) for item in bounded}
        if len(distinct) != 1:
            reason = "meerdere passende catalogusregels" if len(distinct) > 1 else "geen passende catalogusregel (naam/eenheid/leeftijd/geslacht)"
            unavailable.append(f"{label}: {reason}")
            continue
        expected = expected_deviation(value, bounded[0])
        actual = DEVIATION_LABELS.get(normalized(row.get(deviation_column)), text(row.get(deviation_column)) or "<leeg>")
        lower, upper = parse_reference_bounds(bounded[0])
        interval = f"{format_bounds((lower, upper))} {text(row.get(unit_column))}"
        if "Normaal" not in expected:
            outside.append(f"{name} {text(row.get(value_column))} ({interval})")
        if actual not in expected:
            violations.append(f"{label}: waarde {text(row.get(value_column))}, LESA {interval} → verwacht {'/'.join(sorted(expected))}, dossier '{actual}'")
        else:
            checked += 1
    summary = f" Buiten LESA-referentie: {len(outside)} ({'; '.join(outside)})." if outside else " Geen uitslagen buiten de LESA-referentie."
    if skipped:
        summary += f" {skipped} uitslag(en) zonder vast LESA-interval overgeslagen."
    if violations:
        return result(number, criterion, FALSE, "; ".join(violations) + "." + summary)
    if unavailable:
        return result(number, criterion, MISSING, "Niet toetsbaar: " + "; ".join(unavailable) + "." + summary)
    if not checked:
        return result(number, criterion, MISSING, "Geen uitslag met een toetsbaar catalogusinterval." + summary)
    return result(number, criterion, TRUE, f"Alle {checked} getoetste uitslagen zijn juist gemarkeerd." + summary)


def check_no_conflicting_duplicate_lab_values(output: dict[str, Any]) -> Result:
    criterion = (
        "Dezelfde test komt binnen één aanvraag niet met verschillende uitslagwaarden "
        "voor, tenzij een afzonderlijk afnametijdstip of herhaalde-meting-ID aanwezig is."
    )
    rows, headers = section_rows_and_headers(output, "laboratory")
    if rows is None or headers is None or not rows:
        return result(42, criterion, MISSING, "Laboratoriumtabel ontbreekt of is leeg.")
    request_column = matching_column(headers, LAB_REQUEST_ID_ALIASES)
    test_column = matching_column(headers, LAB_TEST_ALIASES)
    value_column = matching_column(headers, LAB_VALUE_ALIASES)
    if request_column is None or test_column is None or value_column is None:
        return result(42, criterion, MISSING, "Aanvraag-ID, testnaam of uitslagwaarde ontbreekt als kolom.")
    repeat_column = matching_column(headers, LAB_REPEAT_ID_ALIASES)
    sample_time_column = matching_column(headers, LAB_SAMPLE_TIME_ALIASES)
    groups: dict[tuple[str, str], list[tuple[int, dict[str, Any]]]] = {}
    incomplete = []
    for index, row in enumerate(rows, start=1):
        request = normalized(row.get(request_column))
        test_name = normalized(row.get(test_column))
        if not request or not test_name or not text(row.get(value_column)):
            incomplete.append(str(index))
            continue
        groups.setdefault((request, test_name), []).append((index, row))
    violations = []
    for (request, test_name), group in groups.items():
        values = {text(row.get(value_column)) for _, row in group}
        if len(values) <= 1:
            continue
        repeat_values = [text(row.get(repeat_column)) for _, row in group] if repeat_column else []
        sample_times = [text(row.get(sample_time_column)) for _, row in group] if sample_time_column else []
        distinct_repeat_ids = (
            bool(repeat_values)
            and all(repeat_values)
            and len(set(repeat_values)) == len(repeat_values)
        )
        distinct_sample_times = (
            bool(sample_times)
            and all(sample_times)
            and len(set(sample_times)) == len(sample_times)
        )
        distinct_measurements = distinct_repeat_ids or distinct_sample_times
        if not distinct_measurements:
            violations.append(f"aanvraag {request}, test {test_name}: {sorted(values)}")
    if violations:
        return result(42, criterion, FALSE, "; ".join(violations))
    if incomplete:
        return result(42, criterion, MISSING, "Aanvraag-ID, testnaam of waarde ontbreekt in rij/rijen: " + ", ".join(incomplete) + ".")
    return result(42, criterion, TRUE, "Geen onverklaard verschillende waarden voor dezelfde test binnen één aanvraag gevonden.")


MIC_EPISODE_ALIASES = ("Episode",)
MIC_MATERIAL_ALIASES = ("Materiaal", "Afnamemateriaal", "Specimen")
MIC_RESULT_TYPE_ALIASES = ("Uitslagtype", "Uitslag", "Result type", "Result")
MIC_ORGANISM_ALIASES = ("Micro-organisme", "Microorganisme", "Verwekker", "Organism")


def check_micro_field(
    number: int,
    criterion: str,
    output: dict[str, Any],
    aliases: tuple[str, ...],
) -> Result:
    rows, headers = section_rows_and_headers(output, "microbiology")
    return nonempty_field_check(number, criterion, rows, headers, aliases, "microbiologische uitslagen")


def check_positive_micro_has_organism(output: dict[str, Any]) -> Result:
    criterion = "Bij iedere positieve microbiologische uitslag is een micro-organisme ingevuld."
    rows, headers = section_rows_and_headers(output, "microbiology")
    if rows is None or headers is None:
        return result(52, criterion, MISSING, "Microbiologietabel ontbreekt.")
    result_column = matching_column(headers, MIC_RESULT_TYPE_ALIASES)
    organism_column = matching_column(headers, MIC_ORGANISM_ALIASES)
    if result_column is None or organism_column is None:
        return result(52, criterion, MISSING, "Kolom Uitslag(type) of Micro-organisme/Verwekker ontbreekt.")
    positive = [
        (index, row) for index, row in enumerate(rows, start=1)
        if normalized(row.get(result_column)) in {"positief", "positive"}
        or "positief" in normalized(row.get(result_column))
        or "positive" in normalized(row.get(result_column))
    ]
    if not positive:
        return result(52, criterion, MISSING, "Er zijn geen positieve microbiologische uitslagen.")
    empty = [str(index) for index, row in positive if not text(row.get(organism_column))]
    if empty:
        return result(52, criterion, FALSE, "Micro-organisme ontbreekt in rij/rijen: " + ", ".join(empty) + ".")
    return result(52, criterion, TRUE, "Iedere positieve microbiologische uitslag vermeldt een micro-organisme.")


def check_letter_date(
    number: int,
    criterion: str,
    output: dict[str, Any],
    accepted_types: set[str],
    type_label: str,
) -> Result:
    rows, headers = section_rows_and_headers(output, "correspondence")
    if rows is None or headers is None:
        return result(number, criterion, MISSING, "Correspondentietabel ontbreekt.")
    type_column = matching_column(headers, ("Type", "Brieftype", "Type brief"))
    date_column = matching_column(headers, ("Datum", "Briefdatum", "Letter date"))
    if type_column is None or date_column is None:
        return result(number, criterion, MISSING, "Kolom Type of Briefdatum/Datum ontbreekt.")
    selected = [
        (index, row) for index, row in enumerate(rows, start=1)
        if normalized(row.get(type_column)) in accepted_types
    ]
    if not selected:
        return result(number, criterion, MISSING, f"Er zijn geen brieven van het type {type_label}.")
    empty = [str(index) for index, row in selected if not text(row.get(date_column))]
    invalid = [str(index) for index, row in selected if text(row.get(date_column)) and parse_date(row.get(date_column)) is None]
    if empty or invalid:
        parts = []
        if empty:
            parts.append("leeg in rij " + ", ".join(empty))
        if invalid:
            parts.append("ongeldig in rij " + ", ".join(invalid))
        return result(number, criterion, FALSE, "; ".join(parts) + ".")
    return result(number, criterion, TRUE, f"Iedere {type_label} heeft een geldige briefdatum.")


def check_specialist_letter_specialism(output: dict[str, Any]) -> Result:
    criterion = "Bij iedere correspondentierij met Type specialistbrief is de kolom Specialisme ingevuld."
    rows, headers = section_rows_and_headers(output, "correspondence")
    if rows is None or headers is None:
        return result(63, criterion, MISSING, "Correspondentietabel ontbreekt.")
    type_column = matching_column(headers, ("Type", "Brieftype", "Type brief"))
    if type_column is None:
        return result(63, criterion, MISSING, "Kolom voor het brieftype ontbreekt.")
    selected = [(index, row) for index, row in enumerate(rows, start=1)
                if normalized(row.get(type_column)) in
                {"specialistenbrief", "specialistbrief", "specialist letter", "specialist"}]
    if not selected:
        return result(63, criterion, MISSING, "Er zijn geen specialistenbrieven.")
    specialism_column = matching_column(headers, ("Specialisme",))
    if specialism_column is None:
        return result(63, criterion, MISSING, "Kolom Specialisme ontbreekt.")
    empty = [str(index) for index, row in selected if not text(row.get(specialism_column))]
    if empty:
        return result(63, criterion, FALSE,
                      "Specialisme is leeg in correspondentierij(en): " + ", ".join(empty) + ".")
    return result(63, criterion, TRUE,
                  "Bij iedere specialistenbrief is Specialisme ingevuld; de inhoud wordt niet beoordeeld.")


def text_pattern_check(
    number: int,
    criterion: str,
    output: dict[str, Any],
    patterns: tuple[re.Pattern[str], ...] | None = None,
    tokens: tuple[str, ...] | None = None,
) -> Result:
    raw = output.get("raw_text")
    if raw is None:
        return result(number, criterion, MISSING, "Tekst uit het dossier kon niet worden gelezen.")
    found = []
    if tokens:
        found.extend(token for token in tokens if token in raw)
    if patterns:
        found.extend(pattern.pattern for pattern in patterns if pattern.search(raw))
    if found:
        return result(number, criterion, FALSE, "Gevonden patroon/patronen: " + "; ".join(found[:10]) + ".")
    return result(number, criterion, TRUE, "Geen vooraf vastgesteld foutpatroon gevonden.")


def check_soap_episode_exists(output: dict[str, Any]) -> Result:
    criterion = "Een SOEP-notitie verwijst naar een episode die in de episodelijst van het dossier voorkomt."
    contacts = output.get("contacts")
    episodes = output.get("episodes")
    if contacts is None or episodes is None:
        return result(62, criterion, MISSING, "Journaal of Episodelijst ontbreekt.")
    if not contacts:
        return result(62, criterion, MISSING, "Er zijn geen SOEP-contacten.")
    episode_keys = {
        identifier
        for row in episodes
        for identifier in episode_identifiers(row)
    }
    if not episode_keys:
        return result(62, criterion, MISSING, "De episodelijst bevat geen leesbare episode-identificatoren.")
    unknown = [
        text(contact.get("contact_id"))
        for contact in contacts
        if normalized(contact.get("episode")) not in episode_keys
    ]
    if unknown:
        return result(62, criterion, FALSE, "SOEP-contact met niet-bestaande episode: " + ", ".join(unknown) + ".")
    return result(62, criterion, TRUE, "Iedere SOEP-notitie verwijst naar een bestaande episode.")


# ---------------------------------------------------------------------------
# Controles voor de huidige dossieropbouw
# ---------------------------------------------------------------------------


def normalized_drug(value: Any) -> str:
    """Geneesmiddelnaam zonder accenten, hoofdletters en extra spaties."""
    without_accents = "".join(
        character for character in unicodedata.normalize("NFKD", text(value))
        if not unicodedata.combining(character)
    )
    return " ".join(without_accents.casefold().split())


def drug_matches(medication_name: Any, antibiotic: str) -> bool:
    name = normalized_drug(medication_name)
    return name == antibiotic or name.startswith(antibiotic + " ")


def micro_rows(output: dict[str, Any]) -> list[dict[str, Any]] | None:
    return output.get("sections", {}).get("microbiology")


def check_micro_dates_present(output: dict[str, Any]) -> Result:
    rows = micro_rows(output)
    if rows is None:
        return result(0, "", MISSING, "Microbiologietabel ontbreekt.")
    if not rows:
        return result(0, "", MISSING, "Er zijn geen microbiologische uitslagen.")
    problems = []
    for index, row in enumerate(rows, start=1):
        for column in ("Afnamedatum", "Datum uitslag"):
            if parse_date(row.get(column)) is None:
                problems.append(f"rij {index}: {column} leeg of ongeldig")
    if problems:
        return result(0, "", FALSE, "; ".join(problems) + ".")
    return result(0, "", TRUE, f"Afnamedatum en uitslagdatum zijn ingevuld in alle {len(rows)} rijen.")


def check_micro_result_value(output: dict[str, Any]) -> Result:
    rows = micro_rows(output)
    if rows is None or not rows:
        return result(0, "", MISSING, "Er zijn geen microbiologische uitslagen.")
    allowed = {"positief", "negatief", "gemengde flora"}
    invalid = [
        f"rij {index}: '{text(row.get('Uitslag')) or '<leeg>'}'"
        for index, row in enumerate(rows, start=1)
        if normalized(row.get("Uitslag")) not in allowed
    ]
    if invalid:
        return result(0, "", FALSE, "Niet toegestane uitslag: " + "; ".join(invalid) + ".")
    return result(0, "", TRUE, "Iedere uitslag is Positief, Negatief of Gemengde flora.")


def check_negative_micro_without_organism(output: dict[str, Any]) -> Result:
    rows = micro_rows(output)
    if rows is None or not rows:
        return result(0, "", MISSING, "Er zijn geen microbiologische uitslagen.")
    selected = [
        (index, row) for index, row in enumerate(rows, start=1)
        if normalized(row.get("Uitslag")) in {"negatief", "gemengde flora"}
    ]
    if not selected:
        return result(0, "", MISSING, "Er zijn geen negatieve kweken of kweken met gemengde flora.")
    violations = [
        f"rij {index}: {text(row.get('Verwekker'))}"
        for index, row in selected if text(row.get("Verwekker"))
    ]
    if violations:
        return result(0, "", FALSE, "Verwekker bij negatieve kweek of gemengde flora: " + "; ".join(violations) + ".")
    return result(0, "", TRUE, "Geen verwekker bij negatieve kweken of gemengde flora.")


def check_micro_sample_before_result(output: dict[str, Any]) -> Result:
    rows = micro_rows(output)
    if rows is None or not rows:
        return result(0, "", MISSING, "Er zijn geen microbiologische uitslagen.")
    violations = []
    invalid = []
    for index, row in enumerate(rows, start=1):
        sample = parse_date(row.get("Afnamedatum"))
        outcome = parse_date(row.get("Datum uitslag"))
        if sample is None or outcome is None:
            invalid.append(str(index))
        elif sample > outcome:
            violations.append(f"rij {index}: afname {sample.isoformat()} na uitslag {outcome.isoformat()}")
    if violations:
        return result(0, "", FALSE, "; ".join(violations) + ".")
    if invalid:
        return result(0, "", MISSING, "Datum ontbreekt in rij/rijen: " + ", ".join(invalid) + ".")
    return result(0, "", TRUE, "Iedere afnamedatum ligt op of vóór de uitslagdatum.")


def check_antibiogram_only_positive(output: dict[str, Any]) -> Result:
    rows = micro_rows(output)
    if rows is None or not rows:
        return result(0, "", MISSING, "Er zijn geen microbiologische uitslagen.")
    with_antibiogram = [(index, row) for index, row in enumerate(rows, start=1) if row.get("Antibiogram")]
    if not with_antibiogram:
        return result(0, "", MISSING, "Er is geen antibiogram in het dossier.")
    violations = [
        f"rij {index} ({text(row.get('Uitslag'))})"
        for index, row in with_antibiogram
        if normalized(row.get("Uitslag")) != "positief"
    ]
    if violations:
        return result(0, "", FALSE, "Antibiogram bij een niet-positieve kweek: " + "; ".join(violations) + ".")
    return result(0, "", TRUE, "Ieder antibiogram hoort bij een positieve kweek.")


def check_antibiogram_values(output: dict[str, Any]) -> Result:
    rows = micro_rows(output)
    if rows is None or not rows:
        return result(0, "", MISSING, "Er zijn geen microbiologische uitslagen.")
    entries = [(index, name, value) for index, row in enumerate(rows, start=1) for name, value in row.get("Antibiogram") or []]
    if not entries:
        return result(0, "", MISSING, "Er is geen antibiogram in het dossier.")
    invalid = [f"rij {index} {name}: '{value}'" for index, name, value in entries if value not in {"S", "I", "R"}]
    if invalid:
        return result(0, "", FALSE, "Andere waarde dan S, I of R: " + "; ".join(invalid) + ".")
    return result(0, "", TRUE, f"Alle {len(entries)} antibiogramregels hebben S, I of R.")


def check_no_resistant_antibiotic_after_result(output: dict[str, Any]) -> Result:
    """Een middel dat resistent (R) is, wordt na de uitslag niet gestart of voortgezet.

    Een empirisch gestart middel mag tot 3 dagen na de uitslagdatum doorlopen
    (tijd om de uitslag te bespreken en om te zetten). Alleen medicatie die
    rond deze kweek is gestart (vanaf 3 dagen vóór afname tot 14 dagen na de
    uitslag) wordt meegenomen.
    """
    from datetime import timedelta

    rows = micro_rows(output)
    medication, headers = section_rows_and_headers(output, "medication")
    if rows is None or medication is None or headers is None:
        return result(0, "", MISSING, "Microbiologietabel of medicatielijst ontbreekt.")
    drug_column = matching_column(headers, ("Geneesmiddel",))
    start_column = matching_column(headers, ("Startdatum",))
    end_column = matching_column(headers, ("Einddatum", "Stopdatum"))
    if drug_column is None or start_column is None:
        return result(0, "", MISSING, "Kolom Geneesmiddel of Startdatum ontbreekt.")
    cultures = [row for row in rows if any(value == "R" for _, value in row.get("Antibiogram") or [])]
    if not cultures:
        return result(0, "", MISSING, "Er is geen antibiogram met een resistent middel.")
    violations = []
    for culture in cultures:
        sample = parse_date(culture.get("Afnamedatum"))
        outcome = parse_date(culture.get("Datum uitslag"))
        if sample is None or outcome is None:
            continue
        resistant = [normalized_drug(name) for name, value in culture["Antibiogram"] if value == "R"]
        for row in medication:
            start = parse_date(row.get(start_column))
            end = parse_date(row.get(end_column)) if end_column else None
            if start is None or not any(drug_matches(row.get(drug_column), name) for name in resistant):
                continue
            if start < sample - timedelta(days=3) or start > outcome + timedelta(days=14):
                continue
            drug = text(row.get(drug_column))
            if start >= outcome:
                violations.append(f"{drug} gestart op {start.isoformat()}, na uitslag {outcome.isoformat()} (R)")
            elif end is None or end > outcome + timedelta(days=3):
                shown = end.isoformat() if end else "geen einddatum"
                violations.append(f"{drug} loopt door tot {shown}, na uitslag {outcome.isoformat()} (R)")
    if violations:
        return result(0, "", FALSE, "; ".join(violations) + ".")
    return result(0, "", TRUE, "Geen resistent middel gestart of voortgezet na de kweekuitslag.")


def letter_rows(output: dict[str, Any]) -> tuple[list[dict[str, Any]] | None, str | None, str | None]:
    rows, headers = section_rows_and_headers(output, "correspondence")
    if rows is None or headers is None:
        return None, None, None
    return (
        rows,
        matching_column(headers, ("Type", "Brieftype", "Type brief")),
        matching_column(headers, ("Traject-ID", "Traject ID")),
    )


def check_letter_types(output: dict[str, Any]) -> Result:
    rows, type_column, _ = letter_rows(output)
    if rows is None:
        return result(0, "", MISSING, "Correspondentietabel ontbreekt.")
    if not rows:
        return result(0, "", MISSING, "Er is geen correspondentie.")
    if type_column is None:
        return result(0, "", MISSING, "Kolom Type ontbreekt.")
    invalid = [
        f"rij {index}: '{text(row.get(type_column)) or '<leeg>'}'"
        for index, row in enumerate(rows, start=1)
        if normalized(row.get(type_column)) not in LETTER_TYPES
    ]
    if invalid:
        return result(0, "", FALSE, "Niet toegestaan brieftype: " + "; ".join(invalid) + ".")
    return result(0, "", TRUE, "Alle brieven hebben een toegestaan type.")


def check_letter_has_earlier_letter(output: dict[str, Any], letter_type: str, earlier_type: str) -> Result:
    rows, type_column, traject_column = letter_rows(output)
    if rows is None:
        return result(0, "", MISSING, "Correspondentietabel ontbreekt.")
    if type_column is None or traject_column is None:
        return result(0, "", MISSING, "Kolom Type of Traject-ID ontbreekt.")
    selected = [row for row in rows if normalized(row.get(type_column)) == letter_type]
    if not selected:
        return result(0, "", MISSING, f"Er zijn geen brieven van het type {letter_type}.")
    violations = []
    for row in selected:
        traject = normalized(row.get(traject_column))
        letter_date = parse_date(row.get("Datum"))
        earlier = [
            parse_date(other.get("Datum")) for other in rows
            if normalized(other.get(type_column)) == earlier_type
            and normalized(other.get(traject_column)) == traject
        ]
        if not any(value and letter_date and value <= letter_date for value in earlier):
            violations.append(f"{text(row.get(traject_column)) or '<geen traject>'} ({text(row.get('Datum'))})")
    if violations:
        return result(0, "", FALSE, f"Geen eerdere {earlier_type} met hetzelfde traject-ID bij: " + "; ".join(violations) + ".")
    return result(0, "", TRUE, f"Iedere {letter_type} heeft een eerdere {earlier_type} in hetzelfde traject.")


def check_manual_microbiology(settings: dict[str, Any], output: dict[str, Any]) -> Result:
    """Handmatig opgegeven kweken terugzoeken in de microbiologietabel."""
    mode = normalized(settings["patient"].get("microbiologie_modus"))
    if mode not in {"zelf invoeren", "manual", "handmatig"}:
        return result(0, "", MISSING, "microbiologie_modus staat niet op Zelf invoeren.")
    configured = settings.get("microbiology")
    generated = micro_rows(output)
    if configured is None:
        return result(0, "", MISSING, "Instellingstabblad Microbiologie ontbreekt.")
    if not configured:
        return result(0, "", MISSING, "Er zijn geen handmatige microbiologische uitslagen opgegeven.")
    if generated is None:
        return result(0, "", MISSING, "Microbiologietabel ontbreekt in het dossier.")

    def filled(value: Any) -> bool:
        return bool(text(value)) and normalized(value) != "model bepaalt"

    def matches(wanted: dict[str, Any], row: dict[str, Any]) -> bool:
        checks = (
            ("episode", "Episode", True),
            ("materiaal", "Materiaal", False),
            ("onderzoek", "Testaanvraag", False),
            ("gewenste_uitslag", "Uitslag", False),
            ("verwekker", "Verwekker", False),
        )
        for setting, column, exact in checks:
            expected = wanted.get(setting)
            if not filled(expected):
                continue
            if exact and normalized(expected) != normalized(row.get(column)):
                return False
            if not exact and not literal_value_present(expected, row.get(column)):
                return False
        return True

    missing = [
        ", ".join(f"{key}={text(value)}" for key, value in wanted.items() if filled(value) and normalized(key) != "toelichting")
        for wanted in configured
        if not any(matches(wanted, row) for row in generated)
    ]
    if missing:
        return result(0, "", FALSE, "Niet teruggevonden: " + "; ".join(missing) + ".")
    return result(0, "", TRUE, f"Alle {len(configured)} handmatige microbiologische uitslagen zijn aanwezig.")


def contacts_or_missing(output: dict[str, Any]) -> list[dict[str, Any]] | Result:
    contacts = output.get("contacts")
    if contacts is None:
        return result(0, "", MISSING, "Journaal ontbreekt of kon niet worden gelezen.")
    if not contacts:
        return result(0, "", MISSING, "Er zijn geen contacten.")
    return contacts


def is_postprocessing(contact: dict[str, Any]) -> bool:
    return POSTVERWERKING in contact["soap_labels"]


def postprocessing_contacts(output: dict[str, Any]) -> list[dict[str, Any]] | Result:
    contacts = contacts_or_missing(output)
    if isinstance(contacts, Result):
        return contacts
    selected = [contact for contact in contacts if is_postprocessing(contact)]
    if not selected:
        return result(0, "", MISSING, "Er zijn geen postverwerkingscontacten.")
    return selected


def letter_in_postprocessing(contact: dict[str, Any]) -> str:
    """De brieftekst zonder de eerste regel ('Specialistenbrief Cardiologie van ...')."""
    body = contact["sections"].get(POSTVERWERKING, "")
    return body.split("\n", 1)[1] if "\n" in body else ""


POSTVERWERKING_KOP = re.compile(
    r"^(?P<type>\S+)\s+(?P<specialisme>.+?)\s+van\s+(?P<datum>\d{2}-\d{2}-\d{4})\s*$"
)


def matching_letters(output: dict[str, Any], contact: dict[str, Any]) -> list[dict[str, Any]]:
    rows, type_column, _ = letter_rows(output)
    if not rows or type_column is None:
        return []
    letters = [row for row in rows if normalized(row.get(type_column)) != "verwijsbrief"]
    wanted = normalized(letter_in_postprocessing(contact))
    if wanted:
        # Oud formaat: de volledige brief staat in het journaal.
        return [row for row in letters if normalized(row.get("Brieftekst")) == wanted]
    # Nieuw formaat: alleen de kopregel 'Type Specialisme van dd-mm-jjjj'.
    kop = contact["sections"].get(POSTVERWERKING, "").split("\n", 1)[0].strip()
    match = POSTVERWERKING_KOP.match(kop)
    if not match:
        return []
    return [
        row for row in letters
        if normalized(row.get(type_column)) == normalized(match["type"])
        and normalized(row.get("Specialisme")) == normalized(match["specialisme"])
        and parse_date(row.get("Datum")) == parse_date(match["datum"])
    ]


def check_postprocessing_after_letter(output: dict[str, Any]) -> Result:
    contacts = postprocessing_contacts(output)
    if isinstance(contacts, Result):
        return contacts
    violations = []
    unavailable = []
    for contact in contacts:
        letters = matching_letters(output, contact)
        if not letters:
            unavailable.append(contact["contact_id"])
            continue
        letter = letters[0]
        letter_date = parse_date(letter.get("Datum"))
        problems = []
        if letter_date and contact["date"] and contact["date"] < letter_date:
            problems.append(f"datum {contact['date'].isoformat()} vóór brief {letter_date.isoformat()}")
        if normalized(letter.get("Episode")) != normalized(contact["episode"]):
            problems.append(f"episode '{contact['episode']}' ≠ brief '{text(letter.get('Episode'))}'")
        if problems:
            violations.append(f"{contact['contact_id']}: " + "; ".join(problems))
    if violations:
        return result(0, "", FALSE, "; ".join(violations) + ".")
    if unavailable:
        return result(0, "", MISSING, "Bijbehorende brief niet gevonden bij: " + ", ".join(unavailable) + ".")
    return result(0, "", TRUE, "Iedere postverwerking ligt op of na de brief, met dezelfde episode.")


def check_measurements_have_values(output: dict[str, Any]) -> Result:
    contacts = contacts_or_missing(output)
    if isinstance(contacts, Result):
        return contacts
    found = 0
    violations = []
    for contact in contacts:
        if is_postprocessing(contact):
            continue  # de O bevat dan tekst uit de brief, geen eigen metingen
        body = contact["sections"].get("O", "")
        for match in MEASUREMENT_PATTERN.finditer(body):
            found += 1
            if not re.search(r"\d", match.group("rest")):
                violations.append(f"{contact['contact_id']}: '{match.group(0).strip()}'")
    if violations:
        return result(0, "", FALSE, "Meting zonder getal: " + "; ".join(violations[:15]) + ".")
    if not found:
        return result(0, "", MISSING, "Geen bloeddruk, pols, temperatuur, saturatie of gewicht in de O gevonden.")
    return result(0, "", TRUE, f"Alle {found} genoemde metingen in de O hebben een getal.")


def check_vital_signs_match_contacts(output: dict[str, Any]) -> Result:
    rows, headers = section_rows_and_headers(output, "vital_signs")
    contacts = output.get("contacts")
    if rows is None or contacts is None:
        return result(0, "", MISSING, "Overzicht vitale parameters of Journaal ontbreekt.")
    if not rows:
        return result(0, "", MISSING, "Er zijn geen vitale parameters.")
    by_id = {contact["contact_id"]: contact for contact in contacts}
    squash = lambda value: re.sub(r"\s+", "", text(value)).replace(".", ",").casefold()
    violations = []
    for index, row in enumerate(rows, start=1):
        contact = by_id.get(text(row.get("Contact-ID")))
        label = f"rij {index} ({text(row.get('Parameter'))} {text(row.get('Waarde'))})"
        if contact is None:
            violations.append(f"{label}: contact {text(row.get('Contact-ID')) or '<leeg>'} bestaat niet")
            continue
        if parse_date(row.get("Datum")) != contact["date"]:
            violations.append(f"{label}: datum wijkt af van contact {contact['contact_id']}")
        if squash(row.get("Waarde")) not in squash(contact["sections"].get("O", "")):
            violations.append(f"{label}: waarde niet in de O van {contact['contact_id']}")
    if violations:
        return result(0, "", FALSE, "; ".join(violations[:15]) + ".")
    return result(0, "", TRUE, f"Alle {len(rows)} vitale parameters horen bij een contact en staan in de O.")


def check_required_columns(output: dict[str, Any]) -> Result:
    criterion = "Alle verplichte tabbladen en kolommen zijn aanwezig met exact de verwachte namen."
    issues = []
    missing_parts = []

    def compare(name: str, expected: list[str], actual: list[str] | None) -> None:
        if actual is None:
            missing_parts.append(name)
            return
        absent = [header for header in expected if header not in actual]
        if absent:
            issues.append(f"{name}: " + ", ".join(absent))

    compare("Patiëntgegevens", ["Onderdeel", "Waarde"], output.get("patient_headers"))
    compare(
        "Episodelijst",
        ["Volgorde", "Episode", "ICPC-code", "Startdatum", "Einddatum", "Status"],
        output.get("episode_headers"),
    )
    compare("Journaal", JOURNAL_COLUMNS, output.get("journal_headers"))
    if output.get("contact_parse_errors"):
        issues.append("Journaal: " + "; ".join(output["contact_parse_errors"][:5]))
    for section_name, spec in SECTION_SPECS.items():
        compare(section_name, spec["headers"], output["section_headers"].get(section_name))

    if missing_parts:
        return result(0, criterion, MISSING, "Ontbrekende tabbladen/tabellen: " + ", ".join(missing_parts))
    if issues:
        return result(0, criterion, FALSE, "Ontbrekende of anders genoemde kolommen: " + "; ".join(issues))
    return result(0, criterion, TRUE, "Alle vooraf vastgestelde tabbladen en kolomnamen zijn aanwezig.")


def run_checks(
    settings: dict[str, Any],
    output: dict[str, Any],
    lab_catalog: list[dict[str, Any]] | None = None,
) -> list[Result]:
    """Voer alle controles uit in de volgorde en nummering van de checklist (1-57)."""
    checks = {
        1: lambda: check_allergen_present(output),
        2: lambda: check_no_known_allergy_conflict(output),
        3: lambda: check_manual_patient_data(settings, output),
        4: lambda: check_event_dates(settings, output),
        5: lambda: check_total_contacts(settings, output),
        6: lambda: check_contacts_per_episode(settings, output),
        7: lambda: check_configured_episodes(settings, output),
        8: lambda: check_episode_order(settings, output),
        9: lambda: check_manual_rows(
            0, "", settings, output, "allergie_modus", "allergies", "allergies",
            {
                "allergeen": "Allergeen",
                "type_allergie": "Type",
                "reactie": "Reactie",
                "ernst": "Ernst",
                "status": "Status",
            },
            "allergieën",
        ),
        10: lambda: check_manual_rows(
            0, "", settings, output, "laboratorium_modus", "laboratory", "laboratory",
            {
                "episode": "Episode",
                "bepaling": "Bepaling",
                "gewenste_waarde": "Waarde",
                "eenheid": "Eenheid",
            },
            "laboratoriumuitslagen",
        ),
        11: lambda: check_manual_microbiology(settings, output),
        12: lambda: check_contact_not_before_episode_start(output),
        13: lambda: check_contact_not_after_closed_episode_end(output),
        14: lambda: check_contact_order(output),
        15: lambda: check_letter_date(0, "", output, {"verwijsbrief"}, "verwijsbrief"),
        16: lambda: check_letter_date(0, "", output, {"specialistenbrief"}, "specialistenbrief"),
        17: lambda: check_letter_date(0, "", output, {"seh-brief", "ontslagbrief"}, "SEH-brief of ontslagbrief"),
        18: lambda: check_letter_types(output),
        19: lambda: check_letter_has_earlier_letter(output, "ontslagbrief", "seh-brief"),
        20: lambda: check_specialist_letter_specialism(output),
        21: lambda: check_postprocessing_after_letter(output),
        22: lambda: check_episode_start_present(output),
        23: lambda: check_single_episode_status(output),
        24: lambda: check_closed_episode_has_end_date(output),
        25: lambda: check_active_episode_has_no_end_date(output),
        26: lambda: check_lab_field(0, "", output, LAB_TEST_ALIASES),
        27: lambda: check_lab_field(0, "", output, LAB_VALUE_ALIASES),
        28: lambda: check_lab_field(0, "", output, ("Datum",)),
        29: lambda: check_lab_unit_against_catalog(output, lab_catalog),
        30: lambda: check_required_reference_bounds(output, lab_catalog),
        31: lambda: check_reference_lower_below_upper(output),
        32: lambda: check_reference_interval_against_catalog(output, lab_catalog),
        33: lambda: check_no_conflicting_duplicate_lab_values(output),
        34: lambda: check_lab_value_deviation_against_catalog(output, lab_catalog),
        35: lambda: check_medication_start_date(output),
        36: lambda: check_medication_end_date_order(output),
        37: lambda: check_discontinued_medication_has_stop_date(output),
        38: lambda: check_one_time_medication_date(output),
        39: lambda: check_medication_indication_not_before_episode(output),
        40: lambda: check_micro_field(0, "", output, MIC_EPISODE_ALIASES),
        41: lambda: check_micro_field(0, "", output, MIC_MATERIAL_ALIASES),
        42: lambda: check_micro_dates_present(output),
        43: lambda: check_micro_result_value(output),
        44: lambda: check_positive_micro_has_organism(output),
        45: lambda: check_negative_micro_without_organism(output),
        46: lambda: check_micro_sample_before_result(output),
        47: lambda: check_antibiogram_only_positive(output),
        48: lambda: check_antibiogram_values(output),
        49: lambda: check_no_resistant_antibiotic_after_result(output),
        50: lambda: check_soap_episode_exists(output),
        51: lambda: check_measurements_have_values(output),
        52: lambda: check_required_columns(output),
        53: lambda: check_vital_signs_match_contacts(output),
        54: lambda: text_pattern_check(0, "", output, tokens=BROKEN_ENCODING_TOKENS),
        55: lambda: text_pattern_check(0, "", output, patterns=PLACEHOLDER_PATTERNS),
        56: lambda: text_pattern_check(0, "", output, patterns=PROMPT_PATTERNS),
        57: lambda: text_pattern_check(0, "", output, patterns=TECHNICAL_ERROR_PATTERNS),
    }
    results = []
    for number, check in checks.items():
        try:
            outcome = check()
        except Exception as error:  # één kapotte controle mag de rest niet stoppen
            outcome = result(0, "", MISSING, f"Controle kon niet worden uitgevoerd: {error}")
        results.append(Result(number, CRITERIA[number], outcome.status, outcome.explanation))
    return results


def find_single_file(folder: Path, pattern: str, description: str) -> Path:
    candidates = [
        path for path in folder.glob(pattern)
        if not path.name.startswith("~$")
    ]
    if len(candidates) == 1:
        return candidates[0]
    if not candidates:
        raise FileNotFoundError(
            f"Geen {description} gevonden in {folder}. Gebruik het bijbehorende commandoregelargument."
        )
    names = ", ".join(path.name for path in candidates)
    raise ValueError(
        f"Meerdere {description} gevonden: {names}. Geef het juiste bestand expliciet op."
    )


DEFAULT_LAB_CATALOG_PATTERN = "LESA_referentiewaarden*.xlsx"


def find_optional_file(folder: Path, pattern: str) -> Path | None:
    """Geef het bestand terug als er precies één is; anders None."""
    candidates = [path for path in folder.glob(pattern) if not path.name.startswith("~$")]
    if len(candidates) == 1:
        return candidates[0]
    if len(candidates) > 1:
        names = ", ".join(path.name for path in candidates)
        raise ValueError(f"Meerdere labcatalogi gevonden: {names}. Gebruik --lab-catalog.")
    return None


def write_report(
    results: list[Result], path: Path, *, exclusive: bool = False
) -> None:
    mode = "x" if exclusive else "w"
    with path.open(mode, encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file, delimiter=";")
        writer.writerow(["Nummer", "Criterium", "Uitkomst", "Toelichting"])
        for item in results:
            writer.writerow(
                [item.number, item.criterion, item.status, item.explanation]
            )


def save_report(results: list[Result], path: Path) -> Path:
    """Gebruik bij een toegangsweigering een nieuwe bestandsnaam in dezelfde map."""
    try:
        write_report(results, path)
        return path
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")

    attempt = 0
    while True:
        counter = f"_{attempt}" if attempt else ""
        alternative = path.with_name(f"{path.stem}_{timestamp}{counter}{path.suffix}")
        try:
            write_report(results, alternative, exclusive=True)
            return alternative
        except FileExistsError:
            attempt += 1


def print_results(results: list[Result]) -> None:
    print("\nTECHNISCHE KWALITEITSCONTROLES")
    print("=" * 80)
    for item in results:
        print(f"{item.number:>2}. {item.status:<7} {item.criterion}")
        print(f"    {item.explanation}")
    counts = Counter(item.status for item in results)
    print("=" * 80)
    print(
        f"TRUE: {counts[TRUE]} | FALSE: {counts[FALSE]} | "
        f"MISSING: {counts[MISSING]}"
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Voer technische TRUE/FALSE/MISSING-controles uit op synthetische dossiers."
    )
    parser.add_argument("--settings", type=Path, help="Pad naar patient_settings*.xlsx (één dossier)")
    parser.add_argument("--record", type=Path, help="Pad naar synthetisch_epd*.xlsx (één dossier)")
    parser.add_argument(
        "--map", type=Path,
        help="Map met instellingenbestanden en dossiers; alle schone dossiers worden gecontroleerd",
    )
    parser.add_argument(
        "--lab-catalog",
        type=Path,
        help="Optioneel pad naar een gecontroleerde machineleesbare laboratoriumcatalogus.xlsx",
    )
    parser.add_argument("--report", type=Path, help="Pad voor het CSV-resultaat (één dossier)")
    return parser


# ---------------------------------------------------------------------------
# Meerdere dossiers
# ---------------------------------------------------------------------------

def record_patient_id(path: Path) -> str:
    """Patiënt-ID zoals het in het dossier staat (tabblad Patiëntgegevens)."""
    output = read_output(path)
    for name, value in (output.get("patient") or {}).items():
        if normalized(name).replace("ë", "e") in {"patient-id", "patient id", "patientid", "patient_id"}:
            return text(value)
    return ""


def settings_patient_id(path: Path) -> str:
    settings = read_settings(path)
    for name, value in settings["patient"].items():
        if normalized(name).replace("ë", "e") in {"patient_id", "patient-id", "patient id"}:
            return text(value)
    return ""


def clean_records(folder: Path) -> list[Path]:
    """Alle schone dossiers: synthetisch_epd*.xlsx zonder '_ruis' in de naam."""
    return sorted(
        path for path in folder.glob("synthetisch_epd*.xlsx")
        if not path.name.startswith("~$") and "_ruis" not in path.stem
    )


def pair_settings_and_records(folder: Path) -> tuple[list[tuple[Path, Path]], list[str]]:
    """Koppel ieder dossier aan het instellingenbestand met dezelfde patiënt-ID."""
    warnings: list[str] = []
    settings_by_id: dict[str, Path] = {}
    for path in sorted(folder.glob("patient_settings*.xlsx")):
        if path.name.startswith("~$"):
            continue
        try:
            patient_id = settings_patient_id(path)
        except Exception as error:
            warnings.append(f"{path.name} overgeslagen: {error}")
            continue
        if not patient_id:
            warnings.append(f"{path.name} overgeslagen: geen patient_id ingevuld.")
            continue
        if patient_id in settings_by_id:
            warnings.append(
                f"Patiënt-ID {patient_id} staat in zowel {settings_by_id[patient_id].name} "
                f"als {path.name}; {path.name} wordt niet gebruikt."
            )
            continue
        settings_by_id[patient_id] = path

    records_by_id: dict[str, list[Path]] = {}
    for path in clean_records(folder):
        try:
            patient_id = record_patient_id(path)
        except Exception as error:
            warnings.append(f"{path.name} overgeslagen: {error}")
            continue
        records_by_id.setdefault(patient_id, []).append(path)

    pairs = []
    for patient_id, records in records_by_id.items():
        settings_path = settings_by_id.get(patient_id)
        if settings_path is None:
            names = ", ".join(path.name for path in records)
            warnings.append(f"Geen instellingenbestand met patiënt-ID '{patient_id}' voor {names}.")
            continue
        if len(records) > 1:
            # Bij meerdere runs van dezelfde patiënt: het nieuwste dossier.
            records = sorted(records, key=lambda path: path.stat().st_mtime)
            warnings.append(
                f"Meerdere dossiers voor {patient_id}; alleen het nieuwste wordt gecontroleerd: "
                f"{records[-1].name}"
            )
        pairs.append((settings_path, records[-1]))
    for patient_id, settings_path in settings_by_id.items():
        if patient_id not in records_by_id:
            warnings.append(f"Geen dossier gevonden voor {settings_path.name} (patiënt-ID {patient_id}).")
    pairs.sort(key=lambda pair: pair[1].name)
    return pairs, warnings


def save_overview(path: Path, overview: list[tuple[str, str, list[Result]]]) -> None:
    """Eén Excelbestand met de uitkomsten van alle dossiers naast elkaar."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    colours = {TRUE: "E2EFDA", FALSE: "F8CBAD", MISSING: "EDEDED"}
    workbook = Workbook()
    workbook.remove(workbook.active)

    def sheet(name, headers, rows, widths, colour_from=None):
        ws = workbook.create_sheet(name)
        ws.append(headers)
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for row in rows:
            ws.append(row)
        for number, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(number)].width = width
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                if colour_from and cell.column >= colour_from and cell.value in colours:
                    cell.fill = PatternFill("solid", fgColor=colours[cell.value])
        ws.freeze_panes = "A2"

    rows = []
    for record_name, settings_name, results in overview:
        counts = Counter(item.status for item in results)
        rows.append([record_name, settings_name, counts[TRUE], counts[FALSE], counts[MISSING]])
    total = Counter(item.status for _, _, results in overview for item in results)
    rows.append(["Totaal", "", total[TRUE], total[FALSE], total[MISSING]])
    sheet("Per dossier", ["Dossier", "Instellingen", "TRUE", "FALSE", "MISSING"],
          rows, [46, 26, 8, 8, 10])

    names = [record_name.removesuffix(".xlsx") for record_name, _, _ in overview]
    rows = []
    for number, criterion in CRITERIA.items():
        statuses = [
            next((item.status for item in results if item.number == number), "")
            for _, _, results in overview
        ]
        rows.append([number, criterion, statuses.count(TRUE), statuses.count(FALSE),
                     statuses.count(MISSING), *statuses])
    sheet("Per criterium", ["Nr", "Criterium", "TRUE", "FALSE", "MISSING", *names],
          rows, [6, 70, 7, 7, 9, *[16] * len(names)], colour_from=6)

    rows = [
        [record_name.removesuffix(".xlsx"), item.number, item.status, item.explanation]
        for record_name, _, results in overview
        for item in results if item.status != TRUE
    ]
    sheet("FALSE en MISSING", ["Dossier", "Nr", "Uitkomst", "Toelichting"],
          rows, [30, 6, 10, 100], colour_from=3)
    workbook.save(path)


def run_folder(folder: Path, lab_catalog_path: Path | None) -> int:
    pairs, warnings = pair_settings_and_records(folder)
    for warning in warnings:
        print(f"Let op: {warning}")
    if not pairs:
        print(f"Geen dossiers met een bijbehorend instellingenbestand gevonden in {folder}.", file=sys.stderr)
        return 2

    lab_catalog = read_lab_catalog(lab_catalog_path)
    if lab_catalog_path:
        print(f"Labcatalogus: {lab_catalog_path.name}")
    else:
        print("Labcatalogus: niet gevonden (labchecks 29, 30, 32 en 34 worden MISSING)")
    print(f"\n{len(pairs)} dossier(s) worden gecontroleerd:\n")

    overview: list[tuple[str, str, list[Result]]] = []
    failed: list[str] = []
    for settings_path, record_path in pairs:
        try:
            results = run_checks(read_settings(settings_path), read_output(record_path), lab_catalog=lab_catalog)
            report = save_report(results, record_path.with_name(f"quality_check_results_{record_path.stem}.csv"))
        except Exception as error:
            print(f"  {record_path.name}: mislukt: {error}", file=sys.stderr)
            failed.append(record_path.name)
            continue
        counts = Counter(item.status for item in results)
        false_numbers = ", ".join(str(item.number) for item in results if item.status == FALSE)
        print(f"  {record_path.name}  ({settings_path.name})")
        print(f"      TRUE {counts[TRUE]} | FALSE {counts[FALSE]} | MISSING {counts[MISSING]}"
              + (f"   FALSE bij: {false_numbers}" if false_numbers else ""))
        print(f"      Rapport: {report.name}")
        overview.append((record_path.name, settings_path.name, results))

    if overview:
        overview_path = folder / f"quality_check_overzicht_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        save_overview(overview_path, overview)
        total = Counter(item.status for _, _, results in overview for item in results)
        print(f"\nTotaal: TRUE {total[TRUE]} | FALSE {total[FALSE]} | MISSING {total[MISSING]}")
        print(f"Overzicht opgeslagen: {overview_path}")
    if failed:
        print("Mislukt: " + ", ".join(failed), file=sys.stderr)
        return 1
    return 0


def main() -> int:
    arguments = build_parser().parse_args()
    script_folder = Path(__file__).resolve().parent

    # Zonder --settings en --record: alle schone dossiers in de map.
    if not arguments.settings and not arguments.record:
        folder = arguments.map or script_folder
        try:
            lab_catalog_path = arguments.lab_catalog or find_optional_file(
                script_folder, DEFAULT_LAB_CATALOG_PATTERN
            ) or find_optional_file(folder, DEFAULT_LAB_CATALOG_PATTERN)
        except Exception as error:
            print(f"Controle kon niet worden uitgevoerd: {error}", file=sys.stderr)
            return 2
        return run_folder(folder, lab_catalog_path)

    try:
        settings_path = arguments.settings or find_single_file(
            script_folder, "patient_settings*.xlsx", "instellingenbestand"
        )
        record_path = arguments.record or find_single_file(
            script_folder, "synthetisch_epd*.xlsx*", "gegenereerd dossier"
        )
        report_path = arguments.report or script_folder / "quality_check_results.csv"

        settings = read_settings(settings_path)
        output = read_output(record_path)
        lab_catalog_path = arguments.lab_catalog or find_optional_file(
            script_folder, DEFAULT_LAB_CATALOG_PATTERN
        )
        lab_catalog = read_lab_catalog(lab_catalog_path)
        results = run_checks(settings, output, lab_catalog=lab_catalog)
        print(f"Instellingen: {settings_path.name}")
        print(f"Dossier:      {record_path.name}")
        if lab_catalog_path:
            print(f"Labcatalogus: {lab_catalog_path.name}")
        else:
            print("Labcatalogus: niet gevonden (labchecks 29, 30, 32 en 34 worden MISSING)")
        print_results(results)
    except Exception as error:
        print(f"Controle kon niet worden uitgevoerd: {error}", file=sys.stderr)
        return 2

    try:
        saved_report_path = save_report(results, report_path)
    except OSError as error:
        print(
            f"De controles zijn uitgevoerd, maar het CSV-rapport kon niet "
            f"worden opgeslagen: {error}",
            file=sys.stderr,
        )
        return 2

    if saved_report_path != report_path:
        print(
            "\nHet oorspronkelijke rapport kon niet worden overschreven. "
            "Er is een nieuwe bestandsnaam gebruikt."
        )
    print(f"\nRapport opgeslagen: {saved_report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
