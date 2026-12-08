"""Beschrijvende statistiek van de synthetische huisartsdossiers.

Het script telt per dossier wat erin staat (contacten, brieven, lab, kweken,
medicatie, allergieën, vitale parameters en de lengte van de SOEP-notities) en
vat dat samen over alle dossiers: totaal, gemiddelde, minimum en maximum.

Het gebruikt dezelfde inleesfuncties als quality_checks_complete.py. Zet dit
script daarom in dezelfde map als dat bestand.

Gebruik, met de dossiers in dezelfde map als dit script:

    python beschrijvende_statistiek.py

Alle schone dossiers (synthetisch_epd*.xlsx zonder '_ruis' in de naam) worden
dan meegenomen. Met een andere map of losse bestanden:

    python beschrijvende_statistiek.py --map "C:\\pad\\naar\\dossiers"
    python beschrijvende_statistiek.py --bestand P01.xlsx --bestand P02.xlsx

Staan er meerdere versies van een dossier in de map (bijvoorbeeld het origineel
en _v1 na de verbeterronde), dan telt alleen de nieuwste versie mee.

Staan er ruislogs (ruislog_<dossier>_<tijdstip>.xlsx) bij de dossiers, dan telt
het script ook hoeveel SOEP-onderdelen ruis kregen, per ruistype.

Daarnaast telt het per dossier het aantal tokens, zonder en met ruis, om te
zien of een dossier in zijn geheel in het context window van een model past.
Het dossier wordt daarvoor omgezet naar platte tekst: alle tabbladen, iedere
rij op één regel met de cellen gescheiden door ' | ' (dezelfde vorm als in
llm_checks.py). Tellen gebeurt met tiktoken (pip install tiktoken), standaard
met de tokenizer o200k_base van de huidige OpenAI-modellen. Een andere kies je
met --tokenizer.

De uitkomst komt in beschrijvende_statistiek.xlsx (of de naam bij --uitvoer),
met op het tabblad 'Tekst' de alinea's voor de resultaten met de getallen
ingevuld. Dossiers met ruis kunnen ook, met --met-ruis; de aantallen zijn dan
gelijk, alleen de woordaantallen verschillen.
"""

from __future__ import annotations

import argparse
import re
import sys
from datetime import datetime
from pathlib import Path
from statistics import mean, median

import pandas as pd
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    from quality_checks_complete import POSTVERWERKING, read_output
except ImportError as fout:
    raise SystemExit(
        "quality_checks_complete.py niet gevonden. Zet dit script in dezelfde map "
        f"als quality_checks_complete.py. ({fout})"
    )

CONTACTVORMEN = ["Praktijkconsult", "Telefonisch", "Huisbezoek", "Administratief"]
ZORGVERLENERS = ["Huisarts", "POH-S", "POH-GGZ", "Doktersassistente"]
BRIEFTYPEN = ["Verwijsbrief", "Specialistenbrief", "SEH-brief", "Ontslagbrief"]
MEDICATIESTATUS = ["Actief", "Gestopt", "Eenmalig"]
SOEP_ONDERDELEN = ["S", "O", "E", "P"]
WOORD = re.compile(r"\w+", re.UNICODE)


def woorden(tekst: str) -> int:
    return len(WOORD.findall(tekst or ""))


def tel(rijen: list[dict] | None, kolom: str, waarde: str) -> int:
    return sum(str(r.get(kolom) or "").strip() == waarde for r in rijen or [])


def gemiddeld(waarden: list[float]) -> float | None:
    return round(mean(waarden), 1) if waarden else None


def statistiek_dossier(pad: Path) -> tuple[dict, list[dict]]:
    """Geef de kengetallen van één dossier en een regel per SOEP-notitie."""
    uitvoer = read_output(pad)
    contacten = uitvoer.get("contacts") or []
    secties = uitvoer.get("sections", {})
    patient = uitvoer.get("patient") or {}

    rij: dict = {"Dossier": pad.stem}
    for sleutel in ("Patiënt-ID", "Geslacht", "Leeftijd einde dossierperiode",
                    "Begindatum dossier", "Einddatum dossier"):
        if sleutel in patient:
            rij[sleutel] = patient[sleutel]

    # Contacten
    rij["Contacten totaal"] = len(contacten)
    for vorm in CONTACTVORMEN:
        rij[f"Contactvorm: {vorm}"] = sum(c["contact_type"] == vorm for c in contacten)
    rij["Waarvan postverwerking"] = sum(POSTVERWERKING in c["soap_labels"] for c in contacten)
    for zorgverlener in ZORGVERLENERS:
        rij[f"Zorgverlener: {zorgverlener}"] = sum(c["provider"] == zorgverlener for c in contacten)

    # Episodes
    episodes = uitvoer.get("episodes") or []
    rij["Episodes totaal"] = len(episodes)
    rij["Episodes actief"] = tel(episodes, "Status", "Actief")
    rij["Episodes afgesloten"] = tel(episodes, "Status", "Afgesloten")

    # Brieven
    brieven = secties.get("correspondence") or []
    rij["Brieven totaal"] = len(brieven)
    for brieftype in BRIEFTYPEN:
        rij[f"Brief: {brieftype}"] = tel(brieven, "Type", brieftype)

    # Laboratorium en microbiologie
    lab = secties.get("laboratory") or []
    rij["Labuitslagen"] = len(lab)
    rij["Labaanvragen (unieke aanvraag-ID's)"] = len(
        {str(r.get("Aanvraag-ID") or "").strip() for r in lab if r.get("Aanvraag-ID")}
    )
    rij["Labuitslagen afwijkend"] = sum(
        str(r.get("Afwijking") or "").strip() in {"Laag", "Hoog"} for r in lab
    )
    kweken = secties.get("microbiology") or []
    rij["Kweken"] = len(kweken)
    rij["Kweken positief"] = tel(kweken, "Uitslag", "Positief")

    # Medicatie, allergieën, vitale parameters
    medicatie = secties.get("medication") or []
    rij["Medicatieregels totaal"] = len(medicatie)
    for status in MEDICATIESTATUS:
        rij[f"Medicatie: {status}"] = tel(medicatie, "Status", status)
    rij["Allergieën"] = len(secties.get("allergies") or [])
    rij["Vitale parameters"] = len(secties.get("vital_signs") or [])

    # Lengte van de SOEP-notities. Postverwerkingscontacten tellen niet mee,
    # omdat daar vooral de tekst van de brief staat.
    notities = []
    for c in contacten:
        if POSTVERWERKING in c["soap_labels"]:
            continue
        per_onderdeel = {o: woorden(c["sections"].get(o, "")) for o in SOEP_ONDERDELEN}
        notities.append({
            "Dossier": pad.stem,
            "Contact-ID": c["contact_id"],
            "Zorgverlener": c["provider"],
            "Contactvorm": c["contact_type"],
            **{f"Woorden {o}": n for o, n in per_onderdeel.items()},
            "Woorden totaal": sum(per_onderdeel.values()),
        })
    lengtes = [n["Woorden totaal"] for n in notities]
    rij["SOEP-notities (zonder postverwerking)"] = len(notities)
    rij["Woorden per notitie: gemiddeld"] = gemiddeld(lengtes)
    rij["Woorden per notitie: mediaan"] = median(lengtes) if lengtes else None
    rij["Woorden per notitie: minimum"] = min(lengtes) if lengtes else None
    rij["Woorden per notitie: maximum"] = max(lengtes) if lengtes else None
    for o in SOEP_ONDERDELEN:
        rij[f"Woorden {o}: gemiddeld"] = gemiddeld([n[f"Woorden {o}"] for n in notities])
    for zorgverlener in ZORGVERLENERS:
        rij[f"Woorden per notitie {zorgverlener}: gemiddeld"] = gemiddeld(
            [n["Woorden totaal"] for n in notities if n["Zorgverlener"] == zorgverlener]
        )
    for vorm in CONTACTVORMEN:
        rij[f"Woorden per notitie {vorm}: gemiddeld"] = gemiddeld(
            [n["Woorden totaal"] for n in notities if n["Contactvorm"] == vorm]
        )
    return rij, notities


def overzicht(per_dossier: pd.DataFrame) -> pd.DataFrame:
    """Totaal, gemiddelde, minimum en maximum per kengetal over alle dossiers."""
    regels = []
    for kolom in per_dossier.columns:
        waarden = pd.to_numeric(per_dossier[kolom], errors="coerce").dropna()
        if waarden.empty or kolom.startswith(("Leeftijd", "Patiënt")):
            continue
        is_gemiddelde = "Woorden" in kolom and "SOEP-notities" not in kolom
        regels.append({
            "Kengetal": kolom,
            # Een totaal van gemiddelden is zinloos; bij woordaantallen alleen de spreiding.
            "Totaal": None if is_gemiddelde else int(waarden.sum()),
            "Gemiddelde per dossier": round(waarden.mean(), 1),
            "Minimum": round(waarden.min(), 1),
            "Maximum": round(waarden.max(), 1),
        })
    return pd.DataFrame(regels)


def woorden_alle_notities(notities: pd.DataFrame) -> pd.DataFrame:
    """Lengte van alle SOEP-notities samen: totaal, per zorgverlener en per contactvorm."""
    if notities.empty:
        return pd.DataFrame()

    def regel(groep: str, waarden: pd.Series) -> dict:
        return {
            "Groep": groep,
            "Notities (n)": int(waarden.count()),
            "Gemiddelde": round(waarden.mean(), 1),
            "SD": round(waarden.std(), 1) if waarden.count() > 1 else None,
            "Mediaan": waarden.median(),
            "Minimum": int(waarden.min()),
            "Maximum": int(waarden.max()),
        }

    regels = [regel("Alle notities", notities["Woorden totaal"])]
    for o in SOEP_ONDERDELEN:
        regels.append(regel(f"Onderdeel {o}", notities[f"Woorden {o}"]))
    for kolom, waarden_lijst in (("Zorgverlener", ZORGVERLENERS), ("Contactvorm", CONTACTVORMEN)):
        for waarde in waarden_lijst:
            deel = notities.loc[notities[kolom] == waarde, "Woorden totaal"]
            if not deel.empty:
                regels.append(regel(f"{kolom}: {waarde}", deel))
    return pd.DataFrame(regels)


VERSIE = re.compile(r"^(?P<basis>.+?)(?:_v(?P<versie>\d+))?$")


def zoek_dossiers(map_: Path, met_ruis: bool) -> list[Path]:
    """Per dossier alleen de nieuwste versie (origineel, _v1, _v2, ...)."""
    nieuwste: dict[str, tuple[int, Path]] = {}
    for p in map_.glob("synthetisch_epd*.xlsx"):
        if p.name.startswith("~$") or (not met_ruis and "_ruis" in p.stem):
            continue
        m = VERSIE.match(p.stem)
        basis, versie = m.group("basis"), int(m.group("versie") or 0)
        if basis not in nieuwste or versie > nieuwste[basis][0]:
            nieuwste[basis] = (versie, p)
    paden = sorted(p for _, p in nieuwste.values())
    if not paden:
        raise SystemExit(f"Geen synthetisch_epd*.xlsx gevonden in {map_}.")
    return paden


# ---------------------------------------------------------------------------
# Ruis
# ---------------------------------------------------------------------------

RUISTYPEN = ["Spelfouten", "Afkortingen", "Leestekenfouten", "Klinische shorthand"]
LOG_TIJDSTIP = re.compile(r"^\d{8}_\d{6}\.xlsx$")


def zoek_ruislog(dossierpad: Path) -> Path | None:
    """Nieuwste ruislog_<dossier>_<tijdstip>.xlsx van precies deze versie."""
    prefix = f"ruislog_{dossierpad.stem}_"
    logs = [p for p in dossierpad.parent.glob(f"{prefix}*.xlsx") if LOG_TIJDSTIP.match(p.name[len(prefix):])]
    return max(logs, key=lambda p: p.name) if logs else None


def statistiek_ruis(dossierpad: Path) -> dict | None:
    logpad = zoek_ruislog(dossierpad)
    if logpad is None:
        return None
    log = pd.read_excel(logpad, sheet_name="Regels", dtype=str).fillna("")
    # Brieftekst in een postverwerking kan geen ruis krijgen en telt niet mee.
    log = log[~log["Status"].str.startswith("overgeslagen")]
    toegepast = log[log["Status"] == "toegepast"]
    rij = {
        "Dossier": dossierpad.stem,
        "Ruislog": logpad.name,
        "SOEP-onderdelen": len(log),
        "Met ruis": len(toegepast),
        "Teruggezet (controle niet gehaald)": int(log["Status"].str.startswith("teruggezet").sum()),
    }
    for ruistype in RUISTYPEN:
        rij[ruistype] = int(toegepast["Gelote ruistypen"].apply(
            lambda t: ruistype in [x.strip() for x in t.split(",")]).sum())
    return rij


# ---------------------------------------------------------------------------
# Tokens
# ---------------------------------------------------------------------------

def celtekst(waarde) -> str:
    if waarde is None:
        return ""
    if isinstance(waarde, float) and waarde.is_integer():
        return str(int(waarde))
    return str(waarde).strip()


def dossier_als_tekst(pad: Path) -> str:
    """Alle tabbladen als platte tekst; zelfde vorm als in llm_checks.py."""
    delen = []
    for blad in load_workbook(pad, data_only=True).worksheets:
        regels = [" | ".join(w for w in map(celtekst, rij) if w) for rij in blad.iter_rows(values_only=True)]
        regels = [r for r in regels if r]
        if regels:
            delen.append(f"===== TABBLAD: {blad.title} =====\n" + "\n".join(regels))
    return "\n\n".join(delen)


def zoek_ruisdossier(pad: Path) -> Path | None:
    """Nieuwste <dossier>_ruis_<tijdstip>.xlsx van precies deze versie."""
    prefix = f"{pad.stem}_ruis_"
    kandidaten = [p for p in pad.parent.glob(f"{prefix}*.xlsx") if LOG_TIJDSTIP.match(p.name[len(prefix):])]
    return max(kandidaten, key=lambda p: p.name) if kandidaten else None


def laad_tokenizer(naam: str):
    try:
        import tiktoken
    except ImportError:
        print("Let op: tiktoken is niet geïnstalleerd; tokens worden niet geteld. "
              "Installeer het met: pip install tiktoken")
        return None
    return tiktoken.get_encoding(naam)


def tel_tokens(pad: Path, tokenizer) -> dict:
    rij = {"Tekens (zonder ruis)": None, "Tokens (zonder ruis)": None,
           "Tokens (met ruis)": None, "Dossier met ruis": ""}
    tekst = dossier_als_tekst(pad)
    rij["Tekens (zonder ruis)"] = len(tekst)
    if tokenizer is None:
        return rij
    rij["Tokens (zonder ruis)"] = len(tokenizer.encode(tekst))
    ruispad = zoek_ruisdossier(pad)
    if ruispad is not None:
        rij["Tokens (met ruis)"] = len(tokenizer.encode(dossier_als_tekst(ruispad)))
        rij["Dossier met ruis"] = ruispad.name
    return rij


# ---------------------------------------------------------------------------
# Tekst voor de resultaten
# ---------------------------------------------------------------------------

ENGELS_ZORGVERLENER = {
    "Huisarts": "the general practitioner",
    "POH-S": "the practice nurse for somatic care",
    "POH-GGZ": "the practice nurse for mental health",
    "Doktersassistente": "the doctor's assistant",
}
ENGELS_RUIS = {
    "Spelfouten": "spelling errors",
    "Afkortingen": "abbreviations",
    "Leestekenfouten": "punctuation errors",
    "Klinische shorthand": "clinical shorthand",
}


def getal(waarde) -> str:
    waarde = float(waarde)
    return str(int(waarde)) if waarde.is_integer() else f"{waarde:.1f}"


def procent(deel: int, totaal: int) -> str:
    return f"{round(100 * deel / totaal)}%" if totaal else "-"


def maak_tekst(per_dossier: pd.DataFrame, notities: pd.DataFrame, ruis: list[dict],
               tokenizer_naam: str = "o200k_base") -> list[str]:
    som = lambda kolom: int(per_dossier[kolom].sum())  # noqa: E731
    contacten = som("Contacten totaal")
    vormen = {v: som(f"Contactvorm: {v}") for v in CONTACTVORMEN}
    alinea1 = (
        f"Table 4 shows the content of the {len(per_dossier)} final records. The records contained "
        f"{contacten} contacts in total, of which {vormen['Praktijkconsult']} "
        f"({procent(vormen['Praktijkconsult'], contacten)}) were practice consultations, "
        f"{vormen['Telefonisch']} ({procent(vormen['Telefonisch'], contacten)}) telephone contacts, "
        f"{vormen['Huisbezoek']} ({procent(vormen['Huisbezoek'], contacten)}) home visits and "
        f"{vormen['Administratief']} ({procent(vormen['Administratief'], contacten)}) administrative contacts. "
    )
    zorg = sorted(((z, som(f"Zorgverlener: {z}")) for z in ZORGVERLENERS), key=lambda x: -x[1])
    zorg = [(z, n) for z, n in zorg if n]
    delen = [f"{ENGELS_ZORGVERLENER[z]} ({n}, {procent(n, contacten)})" for z, n in zorg]
    if delen:
        alinea1 += f"Most contacts were with {delen[0]}"
        if len(delen) > 1:
            alinea1 += ", followed by " + (", ".join(delen[1:-1]) + " and " if len(delen) > 2 else "") + delen[-1]
        alinea1 += "."

    lab = per_dossier["Labuitslagen"]
    zonder_kweek = int((per_dossier["Kweken"] == 0).sum())
    alinea2 = (
        f"Across the {len(per_dossier)} records, there were {som('Brieven totaal')} letters "
        f"({som('Brief: Verwijsbrief')} referral letters, {som('Brief: Specialistenbrief')} specialist letters, "
        f"{som('Brief: SEH-brief')} emergency department letters and {som('Brief: Ontslagbrief')} discharge letters), "
        f"{som('Labuitslagen')} laboratory results, {som('Kweken')} cultures, "
        f"{som('Medicatieregels totaal')} medication entries, {som('Allergieën')} allergies and "
        f"{som('Vitale parameters')} vital sign measurements. The number of laboratory results per record "
        f"ranged from {int(lab.min())} to {int(lab.max())}, and {zonder_kweek} records contained no culture."
    )

    alinea3 = ""
    if not notities.empty:
        w = notities["Woorden totaal"]
        alinea3 = (
            f"SOEP notes had a median length of {getal(w.median())} words (range {int(w.min())}–{int(w.max())}), "
            "excluding letter processing notes, which mainly contain text copied from the letter."
        )
        medianen = []
        for z in ZORGVERLENERS:
            deel = notities.loc[notities["Zorgverlener"] == z, "Woorden totaal"]
            if not deel.empty:
                medianen.append((z, getal(deel.median())))
        if medianen:
            eerste_z, eerste_m = medianen[0]
            zin = f" Notes written by {ENGELS_ZORGVERLENER[eerste_z]} had a median of {eerste_m} words"
            rest = [f"those by {ENGELS_ZORGVERLENER[z]} {m}" for z, m in medianen[1:]]
            if rest:
                zin += ", " + (", ".join(rest[:-1]) + " and " if len(rest) > 1 else "") + rest[-1]
            alinea3 += zin + "."

    if ruis:
        totaal = sum(r["SOEP-onderdelen"] for r in ruis)
        met = sum(r["Met ruis"] for r in ruis)
        per_record = [r["Met ruis"] for r in ruis]
        deel = "" if len(ruis) == len(per_dossier) else f" in the {len(ruis)} records with a noise log"
        alinea4 = (
            f"Documentation noise was applied to {met} of {totaal} SOEP sections ({procent(met, totaal)}){deel}, "
            f"with {min(per_record)} to {max(per_record)} sections per record. "
            + "Spelling errors were applied to {} sections, abbreviations to {}, punctuation errors to {} "
              "and clinical shorthand to {}. ".format(*(sum(r[t] for r in ruis) for t in RUISTYPEN))
            + f"In {sum(r['Teruggezet (controle niet gehaald)'] for r in ruis)} sections, the rewritten text "
              "did not pass the Python checks and the original text was kept."
        )
    else:
        alinea4 = "(Geen ruislogs gevonden bij deze dossiers; draai eerst voeg_ruis_toe.py.)"

    tokens = per_dossier["Tokens (zonder ruis)"].dropna()
    if tokens.empty:
        alinea5 = "(Tokens niet geteld; installeer tiktoken met: pip install tiktoken.)"
    else:
        alinea5 = (
            f"Converted to plain text, the records contained a median of {getal(tokens.median())} tokens "
            f"(range {int(tokens.min())}–{int(tokens.max())}) without documentation noise"
        )
        ruistokens = per_dossier["Tokens (met ruis)"].dropna()
        if not ruistokens.empty:
            alinea5 += (
                f" and {getal(ruistokens.median())} tokens (range {int(ruistokens.min())}–"
                f"{int(ruistokens.max())}) with documentation noise"
            )
        alinea5 += f", counted with the {tokenizer_naam} tokenizer."
    return [alinea1, alinea2, alinea3, alinea4, alinea5]


def main() -> int:
    parser = argparse.ArgumentParser(description="Beschrijvende statistiek van de synthetische dossiers.")
    parser.add_argument("--map", type=Path, help="Map met de dossiers (standaard: de map van dit script)")
    parser.add_argument("--bestand", type=Path, action="append", default=[], help="Losse dossiers; mag vaker")
    parser.add_argument("--met-ruis", action="store_true", help="Ook dossiers met '_ruis' in de naam meenemen")
    parser.add_argument("--uitvoer", type=Path, help="Naam van het uitvoerbestand")
    parser.add_argument("--tokenizer", default="o200k_base",
                        help="tiktoken-tokenizer voor het tellen van tokens (standaard o200k_base)")
    argumenten = parser.parse_args()

    map_ = argumenten.map or Path(__file__).resolve().parent
    paden = argumenten.bestand or zoek_dossiers(map_, argumenten.met_ruis)
    uitvoerpad = argumenten.uitvoer or map_ / "beschrijvende_statistiek.xlsx"

    tokenizer = laad_tokenizer(argumenten.tokenizer)
    rijen, alle_notities, ruis = [], [], []
    for pad in paden:
        print(f"Inlezen: {pad.name}")
        rij, notities = statistiek_dossier(pad)
        rij.update(tel_tokens(pad, tokenizer))
        rijen.append(rij)
        alle_notities.extend(notities)
        ruisrij = statistiek_ruis(pad)
        if ruisrij:
            ruis.append(ruisrij)

    per_dossier = pd.DataFrame(rijen)
    samenvatting = overzicht(per_dossier)
    notities = pd.DataFrame(alle_notities)
    tekst = maak_tekst(per_dossier, notities, ruis, argumenten.tokenizer)

    try:
        schrijver = pd.ExcelWriter(uitvoerpad, engine="openpyxl")
    except PermissionError:
        uitvoerpad = uitvoerpad.with_name(f"{uitvoerpad.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        schrijver = pd.ExcelWriter(uitvoerpad, engine="openpyxl")
    with schrijver:
        samenvatting.to_excel(schrijver, sheet_name="Overzicht", index=False)
        # Per dossier: kengetallen als rijen, dossiers als kolommen (leest makkelijker).
        per_dossier.set_index("Dossier").T.to_excel(schrijver, sheet_name="Per dossier")
        woorden_alle_notities(notities).to_excel(schrijver, sheet_name="Woorden", index=False)
        notities.to_excel(schrijver, sheet_name="SOEP-notities", index=False)
        if ruis:
            pd.DataFrame(ruis).to_excel(schrijver, sheet_name="Ruis", index=False)
        pd.DataFrame({"Tekst voor de resultaten": tekst}).to_excel(schrijver, sheet_name="Tekst", index=False)
        ws = schrijver.book["Tekst"]
        ws.column_dimensions["A"].width = 140
        from openpyxl.styles import Alignment
        for rij in ws.iter_rows(min_row=2):
            rij[0].alignment = Alignment(wrap_text=True, vertical="top")
        for blad, breedtes in {"Overzicht": [46, 10, 22, 10, 10],
                               "Per dossier": [46] + [16] * len(per_dossier),
                               "Woorden": [32, 12, 12, 8, 10, 10, 10]}.items():
            ws = schrijver.book[blad]
            for i, breedte in enumerate(breedtes):
                ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = breedte

    print("\nTekst voor de resultaten:\n")
    for alinea in tekst:
        print(alinea + "\n")
    print(f"{len(paden)} dossier(s) verwerkt, {len(ruis)} met ruislog.")
    print(f"Opgeslagen: {uitvoerpad}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
