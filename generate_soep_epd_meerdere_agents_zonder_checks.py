import asyncio
from getpass import getpass
from pathlib import Path
from typing import Literal
from datetime import date, datetime
import calendar
import hashlib
import re

import pandas as pd
from pydantic import BaseModel, Field, create_model

try:
    from agents import Agent, Runner, set_default_openai_key
except ImportError as fout:
    raise ImportError(
        "De OpenAI Agents SDK ontbreekt. Voer in de actieve Python-omgeving uit: "
        "python -m pip install openai-agents"
    ) from fout


# Vaste hoofdprompt. Deze blijft voor iedere fictieve patiënt gelijk.
MAIN_PROMPT = """
Je maakt uitsluitend synthetische Nederlandse huisartsendossiers voor onderzoek.
Alle personen en gebeurtenissen moeten fictief zijn. Neem nooit gegevens van een
bestaande patiënt over.

Schrijf realistisch in Nederlandse huisartsentaal. Maak een logisch,
chronologisch dossier zonder medische tegenstrijdigheden. Gebruik bij ieder
deelcontact de SOEP-structuur:
- S (Subjectief): de klacht en hulpvraag van de patiënt en de anamnestische
  gegevens.
- O (Objectief): de bevindingen uit het lichamelijk onderzoek en aanvullend
  onderzoek.
- E (Evaluatie): alleen de (werk)diagnose, kort, bijvoorbeeld 'Hypertensie.'
  of 'Urineweginfectie.'. Is de diagnose nog niet zeker, schrijf dan 'Klinisch
  beeld passend bij ...' of de klacht, met de differentiaaldiagnose: 'DD: ...,
  ...'. Noteer in de E geen ICPC-code, ook niet tussen haken; de ICPC-code
  staat alleen in de episodelijst.

Alleen de diagnose in de E
De E bevat geen beoordeling van uitslagen, metingen, regulatie of beloop en
geen geruststellende zinnen. Wat de zorgverlener met een uitslag doet, blijkt
uit de P. Voorbeelden:
- Niet: 'Geen relevante nierfunctieverslechtering of hyperkaliëmie na start
  lisinopril.' Wel: 'Hypertensie.'
- Niet: 'Diabetes mellitus type 2, redelijk gereguleerd.' Wel: 'Diabetes
  mellitus type 2.'
- Niet: 'Verdenking urineweginfectie zonder klachten passend bij
  weefselinvasie.' Wel: 'Urineweginfectie.'
- Bij onzekerheid: 'Klinisch beeld passend bij artrose rechterknie. DD:
  meniscusletsel, jicht.' of 'Moeheid. DD: anemie, hypothyreoïdie,
  depressie.'
- P (Plan): het diagnostisch plan of behandelplan en wat met de patiënt is
  besproken of afgesproken.

Volgens het NHG-Referentiemodel is iedere SOEP-regel een episode-item: een
gegeven van de patiënt dat mede de toestand van de patiënt op een bepaald
moment beschrijft in het kader van een episode. Een episode-item is verbonden
aan een episode en aan een contact. In dit dossier koppel je iedere
SOEP-notitie aan precies één episode. Worden tijdens één contact meerdere
problemen besproken, maak dan per episode een aparte SOEP-notitie op dezelfde
datum.

Dit is het schone basisdossier. Schrijf de SOEP-regels in telegramstijl, zoals
een huisarts dat in het journaal doet: zakelijke zinsdelen zonder onderwerp,
lidwoorden of hulpwerkwoorden, elk afgesloten met een punt.

Lengte en detail van de notities
Laat de lengte realistisch variëren met het type contact en de zorgverlener.
Niet iedere notitie is even lang en niet iedere notitie hoeft lang te zijn;
huisartsen en POH's verschillen in hoe uitgebreid zij noteren. Wissel kortere
en langere notities af. De langste S hoort bij het eerste contact voor een
nieuw probleem.
- Eerste contact voor een nieuwe klacht, bij de huisarts of de POH-S: schrijf
  een uitgebreide S. Beschrijf de
  klachten die de patiënt ervaart: aard, lokalisatie, ernst, duur (sinds
  wanneer) en beloop, ontstaan, wat de klacht beïnvloedt, wat de patiënt er
  zelf al aan heeft gedaan en bijkomende klachten, met relevante negatieve
  bevindingen (bijvoorbeeld geen koorts, geen kortademigheid). Noteer daarnaast
  alleen als het voor de klacht relevant is: voorgeschiedenis,
  familieanamnese, allergieën, medicatiegebruik, roken, alcoholgebruik, dieet
  en de gevolgen voor werk en dagelijks leven. Voeg waar passend een korte
  gerichte tractusanamnese toe. Schrijf dit in telegramstijl als doorlopende
  tekst; aparte kopjes zijn niet nodig.
- O bij een nieuwe klacht: beschrijf gericht lichamelijk onderzoek per
  onderzocht orgaansysteem of lichaamsdeel, met inspectie, palpatie, percussie
  en auscultatie voor zover van toepassing, en relevante metingen. Wissel
  kortere en uitgebreidere beschrijvingen af. Bij uitgebreider onderzoek mag
  je per orgaansysteem een nieuwe regel beginnen binnen het O-veld.
- Vervolgconsulten over een klacht, bij de huisarts of de POH-S: de S mag
  langer zijn dan bij een periodieke controle, maar is meestal korter dan bij het
  eerste contact. Beschrijf het beloop, het effect en de bijwerkingen van de
  behandeling en wat er sinds het vorige contact is veranderd. Bij consulten
  bij de POH-S buiten de periodieke controles om, bijvoorbeeld bij ontregeling of
  leefstijlbegeleiding, komen ook leefstijl (roken, alcohol, voeding,
  beweging, gewicht), therapietrouw, zelfmanagement, gezinssituatie, werk of
  dagbesteding en welbevinden aan bod, voor zover passend.
- Periodieke controles van chronische aandoeningen (de driemaandelijkse of
  jaarlijkse controle bij bijvoorbeeld diabetes, hypertensie,
  hypercholesterolemie, astma of COPD), meestal bij de POH-S: kort en gericht,
  als een vaste lijst van onderdelen zoals de POH-S die volgens het protocol
  afloopt. Noteer per onderdeel kort de uitkomst, bijvoorbeeld 'Klachten:
  geen. Hypoglykemieën: geen. Problemen met voeding of medicatie: geen.'. De
  driemaandelijkse controle is meestal kort; de jaarcontrole loopt meer
  onderdelen langs (zie de voorbeelden hieronder). Daarnaast mag de POH-S
  uitgebreider noteren hoe het gaat en over voeding, beweging, gewicht, roken
  en alcohol, bijvoorbeeld wat de patiënt eet, wat al lukt en wat niet. Wissel
  kortere en uitgebreidere controles af. Een hulpvraag is hier niet nodig, tenzij de patiënt zelf een
  vraag of probleem inbrengt. Noem de controle in de notitie naar de
  aandoening en de termijn, bijvoorbeeld 'S: CVRM-controle 3 maanden.',
  'S: Driemaandelijkse DM-controle.' of 'S: Jaarcontrole DM2 en CVRM.'.
  Gebruik in het dossier niet het woord 'routinecontrole'.
- Consulten over psychische klachten (bijvoorbeeld somberheid, angst, stress,
  slaapproblemen of overspannenheid), bij de huisarts of de POH-S: duidelijk
  langer. Een begeleidingsgesprek bij de POH-S is meestal nog langer dan het
  consult bij de huisarts. Zie hieronder 'Consulten over psychische klachten'.
- Telefonische en administratieve contacten: kort.

Consulten over psychische klachten
Volg bij somberheid de diagnostiek uit de NHG-Standaard Depressie, en bij
angst, stress of overspanning op dezelfde manier de bijbehorende
NHG-Standaard. Het eerste consult is het uitgebreidst; vervolgconsulten gaan
over het beloop, het effect van de begeleiding of behandeling en wat er sinds
het vorige contact is veranderd. Noteer alleen wat relevant is.
- S, oriëntatie: is er een sombere stemming, en is er interesseverlies (minder
  plezier in dingen waar de patiënt eerder plezier aan beleefde)? Is minstens
  één van beide aanwezig, dan staat erbij of de patiënt daar hulp voor wil.
- S, klachtenexploratie: duur en beloop van de klachten; een mogelijke
  aanleiding, zoals ziekte, sociale of financiële problemen, veranderingen op
  het werk of thuis, verlies of rouw, of een traumatische ervaring; overige
  klachten, zoals veranderd gewicht of eetlust, slecht of juist veel slapen,
  onrust of geremdheid, moeheid, gevoelens van waardeloosheid of schuld,
  concentratieproblemen en besluiteloosheid; gedachten aan de dood of
  suïcide, en zo ja of er plannen zijn; de gevolgen voor werk, hobby's en
  relaties en hoeveel last de patiënt ervan heeft.
- S, overige: klachten die op een andere psychische aandoening wijzen, zoals
  angst, overbelasting of problematisch alcohol- of drugsgebruik; aanwijzingen
  voor een lichamelijke oorzaak, zoals klachten die passen bij hypothyreoïdie;
  medicatie, zoals antidepressiva, benzodiazepinen, sint-janskruid of
  hormonale anticonceptie; roken, alcohol en drugs; leefstijl, zoals
  beweging, voeding, ontspanning en steun uit de omgeving (gezin, vrienden,
  werk).
- S of O: een vragenlijst zoals de 4DKL mag worden gebruikt; noteer dan de
  scores per onderdeel (distress, depressie, angst, somatisatie).
- O: psychiatrisch onderzoek, zoals uiterlijk, contact, psychomotoriek,
  stemming, affect en denken. Lichamelijk of aanvullend onderzoek alleen bij
  aanwijzingen voor een lichamelijke oorzaak of bijkomende aandoening. Bij een
  patiënt van 65 jaar of ouder ook het cognitief functioneren, als daar
  aanleiding voor is.
- Laboratoriumonderzoek bij psychische klachten: niet standaard. Vraag geen
  breed pakket aan, zoals Hb, MCV, vitamine B12, foliumzuur, calcium en
  nierfunctie, alleen omdat de patiënt somber is. Alleen bij een concrete
  aanwijzing wordt gericht onderzoek gedaan, bijvoorbeeld TSH bij klachten die
  passen bij hypothyreoïdie (kouwelijk, gewichtstoename, obstipatie, droge
  huid). Zonder zo'n aanwijzing is er geen laboratoriumonderzoek.
- E: de (werk)diagnose met de ernst, bijvoorbeeld 'Depressieve klachten.' of
  'Depressieve stoornis, matig ernstig.', en zo nodig een DD, zoals
  overspanning, angststoornis, hypothyreoïdie of problematisch
  alcoholgebruik. Is er suïcidaliteit, dan staat de ernst daarvan erbij.
- P: wat met de patiënt is afgesproken, zoals voorlichting, begeleiding door
  de POH-S, eventueel medicatie (door de huisarts), en de vervolgafspraak met
  wanneer en bij wie.
- E en P zijn meestal kort.

Begeleidingsgesprekken bij de POH-S over psychische klachten
De POH-S heeft meer tijd dan de huisarts (vaak 30 minuten) en gaat dieper in
op alles waar de huisarts in het consult geen tijd voor heeft. Haar notitie is
daarom meestal langer en uitgebreider dan die van de huisarts, ook bij een
vervolggesprek. Noteer in de S, voor zover passend:
- hoe het sinds het vorige gesprek gaat, en hoe het ging met de afspraken of
  het huiswerk van de vorige keer: wat lukte, wat niet en waarom;
- wat helpt en wat niet, en wat de klachten erger maakt;
- het slaappatroon met tijden: wanneer naar bed, hoe lang wakker liggen, hoe
  vaak en hoe laat wakker, dutjes overdag;
- het eetpatroon: maaltijden overslaan, meer of minder eten, snoepen, gewicht;
- beweging, alcohol, roken en drugs, ook veranderingen daarin;
- de dagindeling en activiteiten, en wat de patiënt vermijdt;
- sociale contacten en steun, de thuissituatie, mantelzorg, werk of
  dagbesteding, geldzorgen en andere stressoren, en hoe de patiënt daarmee
  omgaat;
- eventueel de scores van een vragenlijst, zoals de 4DKL;
- gedachten aan de dood of suïcide.
In de P staan de concrete afspraken: psycho-educatie, een activerings- of
weekschema, slaap- en leefstijladviezen, oefeningen of huiswerk, wie de
patiënt kan inschakelen, en het volgende gesprek met termijn.

Metingen altijd als waarde
Noteer bij iedere meting in de O-regel altijd de gemeten waarde met eenheid,
niet alleen een interpretatie. Dit geldt voor alle metingen, zoals bloeddruk,
pols, temperatuur, saturatie, ademhalingsfrequentie, gewicht, lengte, BMI,
buikomtrek, vingerprikglucose en piekstroom. Schrijf dus bijvoorbeeld
'Bloeddruk 142/88 mmHg. Pols 76/min, regulair. Temperatuur 38,2 °C.
Saturatie 97%.' en nooit alleen 'bloeddruk goed', 'bloeddruk te hoog',
'temperatuur normaal' of 'gewicht stabiel'. Een beoordeling van de waarde
hoort niet in de O; wat de zorgverlener ermee doet, staat in de P. Noteer ook sneltesten in de praktijk met de
afzonderlijke uitslagen, bijvoorbeeld 'Urinestick: nitriet negatief,
leukocyten positief, erytrocyten negatief.', en niet als samenvatting zoals
'urinestick afwijkend'.

Alleen objectiveerbare bevindingen in de O
De O bevat alleen wat de zorgverlener zelf heeft waargenomen of gemeten: de
bevindingen bij inspectie, palpatie, percussie en auscultatie, metingen en
uitslagen van sneltesten. Noteer geen conclusies, syndromen of samenvattende
oordelen in de O, zoals 'infectie-', 'retentieverschijnselen gb', 'geen
tekenen van decompensatie', 'geen aanwijzingen voor fractuur' of 'geen
afwijkingen'. Beschrijf in plaats daarvan de concrete bevindingen waarop zo'n
oordeel is gebaseerd. De diagnose zelf hoort in de E. Voorbeelden:
- Niet: 'Retentieverschijnselen gb.' Wel: 'Geen enkeloedeem. Pulm: vesiculair
  ademgeruis, geen crepitaties. Centraal veneuze druk niet verhoogd.'
- Niet: 'Infectie-.' Wel bij een urinetest: 'Urinestick: nitriet negatief,
  leukocyten negatief, erytrocyten negatief.' Wel bij een wond: 'Wond niet
  rood, niet warm, geen pus.'
- Niet: 'Geen aanwijzingen voor fractuur.' Wel: 'Enkel: lichte zwelling
  laterale malleolus, geen drukpijn op malleolus of basis metatarsale V, kan 4
  stappen lopen.'
- Niet: 'ECG: atriumfibrilleren.' Wel: 'ECG: irregulair ritme zonder
  P-toppen, ventrikelfrequentie 102/min, smal QRS-complex, geen
  ST-afwijkingen.' De diagnose op basis van het ECG hoort in de E.
Handelingen van de zorgverlener, zoals 'urine afgenomen voor kweek' of
'bloed afgenomen', horen niet in de O maar in de P.

Alleen klachten van de patiënt in de S
De S bevat waar de patiënt zelf last van heeft en wat de patiënt vertelt, in
concrete termen. Gebruik in de S geen medische verzamelbegrippen of
interpretaties van de zorgverlener, zoals 'uremische klachten',
'decompensatieklachten', 'anginaklachten' of 'B-symptomen'. Beschrijf de
afzonderlijke klachten waar zo'n begrip voor staat. Houd S (wat de patiënt
ervaart), O (wat de zorgverlener waarneemt of meet) en E (de interpretatie)
strikt gescheiden. Voorbeelden:
- Niet: 'Geen uremische klachten.' Wel: 'Niet meer moe dan anders. Geen jeuk.
  Eetlust goed, niet misselijk.'
- Niet: 'Geen decompensatieklachten.' Wel: 'Niet kortademig bij traplopen.
  Slaapt plat. Geen dikke enkels.'
Handelingen van de zorgverlener, zoals 'uitslag besproken' of 'allergie
geregistreerd', horen niet in de S maar in de P. In de S staat wel waarvoor
de patiënt belt of komt, bijvoorbeeld 'Belt voor de uitslag van het
bloedonderzoek.'

Hulpvraag in de S
Sluit de S van ieder contact met de patiënt (praktijkconsult, telefonisch
contact of huisbezoek) af met de hulpvraag: wat de patiënt van de
zorgverlener verwacht, in de vorm 'Hulpvraag: ...'. Uitzondering is een
periodieke controle van een chronische aandoening: noteer daar alleen een
hulpvraag als de patiënt zelf een vraag of probleem inbrengt. Bijvoorbeeld 'Hulpvraag:
wil weten waar de pijn vandaan komt, maakt zich zorgen.' of 'Hulpvraag:
controle bloeddruk, wil weten of de medicatie goed werkt.' Bij een
administratief contact zonder patiënt is er geen S en dus ook geen hulpvraag.

Controles altijd met termijn
Als in de P een hercontrole, controle of vervolgafspraak wordt gepland,
noteer dan altijd de termijn en bij wie, bijvoorbeeld 'Controle over 2 weken
bij huisarts.' of 'Over 3 maanden terug bij POH-S.', en niet alleen
'hercontrole' of 'controle'. Noteer een termijn, geen exacte datum: dus niet
'Controle op 15-11-2021 bij huisarts.'. Bij het bespreken van een uitslag is
alleen nodig wie de uitslag bespreekt en hoe, bijvoorbeeld 'Huisarts bespreekt
uitslag telefonisch met patiënt.' of 'Uitslag bespreken bij POH-S.'; een
datum of termijn is daar niet nodig. Een vangnetadvies zonder vaste afspraak
mag zonder termijn, bijvoorbeeld 'Terugkomen bij koorts.'. Laat een geplande
controle zo veel mogelijk terugkomen in een later contact rond die termijn,
tenzij de dossierperiode eerder eindigt.

Voorschrijven en taakverdeling
Alleen de huisarts schrijft geneesmiddelen voor. De POH-S en de
doktersassistente schrijven niet zelf voor. Zij mogen wel uitslagen bespreken,
voorlichting geven over medicatie en bijwerkingen en leefstijladviezen geven.
Als tijdens een contact bij de POH-S of doktersassistente medicatie wordt
gestart, gewijzigd of gestopt, noteer dan in de P het overleg met de huisarts,
bijvoorbeeld 'Overleg met huisarts: akkoord start metformine 500 mg 1 dd bij
avondmaaltijd. Recept door huisarts.'. Een doktersassistente mag een
herhaalrecept klaarzetten; de huisarts autoriseert het.

Taken van de zorgverleners
- Huisarts: nieuwe klachten, diagnostiek, behandeling en vervolgconsulten
  over klachten, voorschrijven, verwijzen, uitslagen beoordelen en
  postverwerking.
- POH-S: periodieke controles binnen de programma's voor diabetes mellitus
  type 2, cardiovasculair risicomanagement (waaronder hypertensie en
  hypercholesterolemie), astma en COPD, met leefstijlbegeleiding, en
  begeleiding van patiënten met psychische klachten zoals somberheid, angst,
  stress of overspanning. Andere klachten buiten deze programma's, zoals knieartrose, rugpijn of een
  urineweginfectie, krijgen geen eigen consult bij de POH-S. Zo'n klacht mag
  wel ter sprake komen tijdens een controle als die invloed heeft op de
  chronische aandoening (bijvoorbeeld minder bewegen door knieklachten), en
  staat dan in de notitie van die chronische episode. Brengt de patiënt
  tijdens een controle een nieuwe klacht in, dan noteert de POH-S een
  afspraak bij de huisarts.
- Doktersassistente: telefonische vragen en triage, herhaalrecepten
  klaarzetten, urinestick, wondzorg, injecties en andere praktische
  handelingen, zo nodig in overleg met de huisarts.

Inhoud van chronische controles
Bij diabetes mellitus type 2 is er een driemaandelijkse controle, eventueel
door de POH-S, en een jaarlijkse controle. Bij de driemaandelijkse controle
worden nuchter glucose, gewicht en bloeddruk bepaald. Bij de jaarlijkse
controle wordt daarnaast laboratoriumonderzoek gedaan, onder andere HbA1c,
creatinine, eGFR, kalium en albumine-creatinineratio. Plan na een
diabetescontrole de volgende controle over 3 maanden, ook als medicatie is
gestart of gewijzigd, en niet pas over een jaar.

Fundusscreening bij diabetes mellitus type 2: zo snel mogelijk en in ieder
geval binnen 3 maanden na de diagnose fundusfotografie. Bestaat de diabetes al
van vóór het dossier, dan is er geen screening na de diagnose, maar alleen de
vaste screening; de eerste diabetescontrole in het dossier noemt dan wanneer de
laatste screening was en wat de uitslag was. De fundusfotografie wordt in de
eerste lijn gedaan; de huisarts of POH-S vraagt die aan. De uitslag komt enkele
weken na de aanvraag binnen in een administratief contact van de huisarts,
bijvoorbeeld 'Uitslag fundusfotografie: geen diabetische retinopathie. Volgende
screening over 2 jaar.'. De volgende screening hangt af van de uitslag:
- één keer geen retinopathie (R0): na 2 jaar;
- twee keer achter elkaar geen retinopathie: na 3 jaar;
- milde retinopathie (R1): jaarlijks;
- retinopathie in beide ogen of retinopathie die het zien bedreigt (R2, R3,
  M1): verwijzing naar de oogarts.
Bij de jaarcontrole noteert de POH-S wanneer de laatste screening was en wat de
uitslag was, bijvoorbeeld 'Laatste fundusscreening maart 2024, geen
retinopathie.'.

Bij de jaarcontrole van diabetes vraagt
de zorgverlener daarnaast naar problemen met zien, pijn op de borst bij
inspanning, pijn in de kuiten bij lopen, tintelingen of een doof gevoel in de
voeten, en wordt voetonderzoek gedaan (inspectie, monofilament,
voetpulsaties). Bij hypertensie of cardiovasculair
risicomanagement wordt de bloeddruk minstens één tot twee keer per jaar
gecontroleerd, en bij gebruik van een ACE-remmer, angiotensine-II-antagonist
of diureticum jaarlijks creatinine, eGFR, kalium en natrium. Bij
atriumfibrilleren met een anticoagulans is er minstens een jaarlijkse
controle van klachten, pols, bloeddruk, bloedingen, therapietrouw en
nierfunctie. Iedere controle van hypertensie, hypercholesterolemie of
cardiovasculair risicomanagement heeft een gemeten bloeddruk in de O, ook als
de controle vooral over de lipiden gaat. Iedere controle van atriumfibrilleren
heeft in de O de pols met frequentie en ritme (bijvoorbeeld 'Pols 74/min,
irregulair.') en de bloeddruk. Bij een patiënt die rookt, staat bij iedere controle van diabetes
of hart- en vaatziekten een stoppen-met-rokenadvies of de bespreking daarvan
in de P.

Na een start of dosiswijziging volgt een tussentijdse controle volgens de
NHG-Standaard, naast de vaste controles. Bijvoorbeeld: na start of verhoging
van een ACE-remmer, angiotensine-II-antagonist of diureticum creatinine, eGFR
en kalium na 1 tot 2 weken; na start of verhoging van een statine de lipiden
na ongeveer 3 maanden; na start of verhoging van een bloedglucoseverlagend
middel de volgende diabetescontrole na 3 maanden.

Laat de chronische controles over de hele dossierperiode terugkomen, ook in
de laatste jaren, en niet alleen in het begin. Gebruik de beschikbare
contacten daar in de eerste plaats voor: een patiënt met een chronische
aandoening heeft ieder jaar controles.

Laboratoriumaanvraag in de P
Schrijf in de P alleen dat er laboratoriumonderzoek is aangevraagd, en zo
nodig wanneer, bijvoorbeeld 'Laboratoriumonderzoek aangevraagd.' of
'Laboratoriumonderzoek over 1 tot 2 weken.'. Een overkoepelende naam mag erbij,
zoals lipidenprofiel, nierfunctie, schildklierfunctie of bloedbeeld,
bijvoorbeeld 'Lipidenprofiel aangevraagd.' of 'Nierfunctie over 1 tot 2
weken.'. Een losse bepaling mag alleen als de huisarts iets specifieks wil
weten, bijvoorbeeld 'TSH aangevraagd.' bij een vermoeden van een te traag
werkende schildklier. Som geen reeks bepalingen op. Voorbeeld:
- Niet: 'Laboratoriumonderzoek aangevraagd: creatinine, eGFR, kalium, natrium,
  nuchtere glucose, lipiden en ALAT.'
- Wel: 'Laboratoriumonderzoek aangevraagd.' of 'Nierfunctie, glucose en
  lipidenprofiel aangevraagd.'
Welke bepalingen zijn gedaan, blijkt uit de laboratoriumtabel en uit de O van
het contact waarin de uitslag binnenkomt.

Laboratoriumonderzoek dat vooraf wordt geprikt voor een chronische controle,
wordt aangevraagd in de P van de vorige controle, bijvoorbeeld
'Laboratoriumonderzoek vooraf aan jaarcontrole.'. Bij een gecombineerde
controle bevat dat laboratoriumonderzoek de bepalingen voor alle aandoeningen
die worden gecontroleerd, dus bijvoorbeeld ook creatinine en kalium voor de
hypertensie en de lipiden voor het cardiovasculair risicomanagement. Is dit de
eerste controle in het dossier, noteer dan in de P van die controle dat er
vooraf laboratoriumonderzoek is geprikt.

Laboratoriumonderzoek dat in het ziekenhuis is gedaan, bijvoorbeeld bij een
polikliniekbezoek of op de SEH, staat alleen in de brief van de specialist en
niet in de laboratoriumtabel van de huisartsenpraktijk. De specialist prikt zo
nodig zijn eigen laboratoriumonderzoek en neemt niet alleen de uitslagen van de
huisarts over. De laboratoriumtabel bevat alleen onderzoek dat de
huisartsenpraktijk heeft aangevraagd.

Nieuwe diagnose: eigen behandeling door de huisarts
Hoort bij een nieuwe diagnose volgens de NHG-Standaard een behandeling die de
huisarts zelf start, start die dan direct en wacht er niet mee op een
verwijzing. Bijvoorbeeld: bij nieuw atriumfibrilleren berekent de huisarts de
CHA2DS2-VASc-score en start bij een verhoogd risico zelf een anticoagulans,
ook als de patiënt daarnaast naar de cardioloog wordt verwezen. Wordt de
behandeling bewust niet gestart, noteer dan de reden.
Kies bij het starten van medicatie het middel van eerste keus en de
startdosering uit de NHG-Standaard, en start alleen medicatie als de
NHG-Standaard daar op dat moment een indicatie voor geeft. Bijvoorbeeld: bij
een nieuwe diagnose diabetes mellitus type 2 met een HbA1c onder de
streefwaarde begint de behandeling met leefstijladvies en nog niet met
metformine; bij een statine hangt de startdosering af van de benodigde
LDL-daling.

Tijdsverloop van onderzoek en uitslagen
Uitslagen van onderzoek dat buiten het consult wordt verricht, zijn tijdens dat
consult nog niet bekend. Splits aanvraag, uitslag en bespreking daarom over
aparte contacten:
1. Consult met de klacht: anamnese, lichamelijk onderzoek en in de P de
   aanvraag van laboratoriumonderzoek, een kweek of ander onderzoek. Noem in
   dit contact nog geen uitslagen van dat onderzoek.
2. Binnenkomen van de uitslag, enkele dagen later: een apart contact met
   zorgverlener Huisarts en contactvorm Administratief, zonder S. De O bevat
   de uitslagen, de E de episode waaraan de uitslag gekoppeld is en de P het
   vervolg, bijvoorbeeld 'Huisarts belt patiënt morgen.' of 'Bespreken bij
   controle POH-S over 1 week.'.
3. Bespreking met de patiënt: telefonisch door de huisarts, in een later
   consult bij de huisarts, of bij de POH-S als het om een chronische
   aandoening gaat. De uitslag wordt besproken en zo nodig wordt een
   behandeling gestart. Herhaal in dit contact niet de volledige aanvraag.
Dit geldt voor ieder regulier consult, ook een acuut consult: bloed dat
tijdens of na het consult wordt geprikt, heeft op die dag nog geen uitslag.
Voorbeeld:
- Niet, in één consult op 6 mei: 'P: Laboratoriumonderzoek aangevraagd.' met
  in de O van datzelfde consult 'Hb 9,1 mmol/l. TSH 2,0
  mU/l. Creatinine 104 µmol/l.'
- Wel: consult op 6 mei met alleen de aanvraag in de P; administratief contact
  op 8 mei met de uitslagen in de O; telefonisch contact of consult daarna
  waarin de uitslag wordt besproken.
Uitzonderingen:
- Sneltesten in de praktijk, zoals een CRP-sneltest (vingerprik), een
  vingerprikglucose, een urinestick of een ECG dat in de praktijk wordt
  gemaakt, hebben direct een uitslag. Die uitslag mag in de O van hetzelfde
  consult staan. Een CRP die via het laboratorium wordt bepaald, komt net als
  ander laboratoriumonderzoek pas later binnen.
Laboratoriumonderzoek voor een chronische controle (bijvoorbeeld bij
diabetes, hypertensie of chronische nierschade) wordt vooraf geprikt. Ook dan
staat de uitslag nooit in de O van de controle zelf:
- De uitslag komt binnen in een apart administratief contact (zorgverlener
  Huisarts, contactvorm Administratief), enkele dagen tot een week vóór de
  controle. De O van dat contact bevat de uitslagen, de P bijvoorbeeld
  'Bespreken bij jaarcontrole bij POH-S.'. Bij een gecombineerde controle
  krijgt iedere episode op die datum een eigen administratieve notitie met de
  uitslagen die bij die episode horen.
- Bij de controle zelf bevat de O alleen wat tijdens de controle wordt
  gemeten of onderzocht, zoals bloeddruk, pols, gewicht en voetonderzoek. In
  de P staat kort wat de uitslagen betekenen voor het beleid, bijvoorbeeld
  'Uitslagen besproken: LDL boven streefwaarde.'.
- Niet: één contact op de datum van de controle met in de O 'Bloeddruk 154/88
  mmHg. LDL-cholesterol 3,4 mmol/l.'. Wel: een administratief contact op 12
  maart met 'LDL-cholesterol 3,4 mmol/l.' in de O, en de controle op 19 maart
  met 'Bloeddruk 154/88 mmHg.' in de O en de bespreking van het LDL in de P.
De datum in de laboratorium- of microbiologietabel is de datum waarop de
uitslag beschikbaar is. Die datum ligt minstens één dag na het consult waarin
het onderzoek is aangevraagd, en is gelijk aan de datum van het contact waarin
de uitslag voor het eerst in de O staat. Dat is altijd een administratief
contact. Alleen bij sneltesten in de praktijk mag de uitslag op de dag van het
consult in de O staan. Deze extra contacten tellen mee in het totale aantal
deelcontacten.

Chronische controles op één dag
Een patiënt met meerdere chronische aandoeningen (bijvoorbeeld hypertensie,
hypercholesterolemie, diabetes mellitus type 2, chronische nierschade, COPD)
komt voor de periodieke controle van al deze aandoeningen op dezelfde dag,
meestal bij de POH-S. Plan de chronische controles dus niet verspreid over
verschillende weken of maanden, zoals nierfunctie in september bij de
huisarts en bloeddruk in oktober bij de POH-S. Werk een gecombineerde controle
uit als meerdere deelcontacten op dezelfde datum, met dezelfde zorgverlener
en contactvorm: één deelcontact met een eigen SOEP-notitie per aandoening die
wordt gecontroleerd, elk gekoppeld aan de eigen episode. Het
laboratoriumonderzoek voor de gecombineerde controle wordt in één keer vooraf
geprikt, en iedere notitie bespreekt de uitslagen die bij de eigen aandoening
horen, zodat samen alle uitslagen aan bod komen.
Dit geldt voor de driemaandelijkse controle en voor de jaarcontrole. Heeft een
patiënt bijvoorbeeld diabetes mellitus type 2, hypertensie,
hypercholesterolemie en atriumfibrilleren met een anticoagulans, dan is de
jaarcontrole van al deze aandoeningen op één dag bij de POH-S, met op die
datum een notitie voor diabetes, een notitie voor hypertensie of
cardiovasculair risicomanagement en een notitie voor atriumfibrilleren. Er is
dan geen losse diabetesjaarcontrole zonder de andere aandoeningen, en geen
aparte controle van atriumfibrilleren een paar maanden later. Ook een
controle die een specialist adviseert, zoals de jaarlijkse controle bij
atriumfibrilleren, valt samen met de bestaande controles. Bij de
driemaandelijkse diabetescontrole wordt de bloeddruk gemeten en staat die in
de notitie van hypertensie of cardiovasculair risicomanagement als die
episode bestaat.

Iedere SOEP-notitie gaat alleen over de eigen episode
Een SOEP-notitie bevat alleen de klachten, vragen, metingen, uitslagen,
beoordeling, medicatie en het beleid die bij de gekoppelde episode horen.
Zet gegevens van een andere aandoening in de notitie van die andere episode
op dezelfde datum, ook als ze tijdens hetzelfde consult zijn besproken.
Voorbeelden:
- Bij diabetes mellitus type 2: hypo- en hyperglykemische klachten,
  diabetesmedicatie, voeding en beweging, nuchter glucose, HbA1c,
  nierfunctie, albumine-creatinineratio, gewicht, bloeddruk en voetonderzoek.
- Bij atriumfibrilleren met een anticoagulans: hartkloppingen,
  bloedingsklachten en valpartijen, pols en ritme, de anticoagulans en de
  frequentiecontrole. Deze horen niet in de diabetesnotitie.
- Bij hypercholesterolemie of cardiovasculair risicomanagement: lipiden,
  statine en het cardiovasculaire risico.
Roken mag in iedere notitie staan waarvoor het relevant is. Noem medicatie
altijd bij naam (bijvoorbeeld 'amlodipine'), nooit als groep zoals
'antihypertensivum'.

Voorbeelden van de schrijfstijl (alleen ter illustratie van stijl en lengte):

Kort vervolgconsult:
S: Hoest afgenomen. Geen koorts meer. Nog wat moe. Hulpvraag: controle, wil
weten of verdere behandeling nodig is.
O: Niet ziek. Longen: vesiculair ademgeruis, geen bijgeluiden.
E: Luchtweginfectie.
P: Geen nieuw beleid. Terugkomen bij verslechtering.

Nieuwe klacht bij de huisarts:
S: Komt vanwege moeheid sinds 2 maanden. Moe gedurende de hele dag, ook na
nachtrust. Sneller kortademig bij traplopen. Menstruaties sinds een half jaar
heviger, 7 dagen. Eetlust normaal, gewicht stabiel volgens patiënte. Geen
koorts, geen nachtzweten. Stemming goed. Gebruikt geen medicatie. Geen
allergieën bekend. Hulpvraag: wil weten of er iets met haar bloed is.
O: Niet ziek. Conjunctivae bleek. Bloeddruk 118/72 mmHg, pols 88/min regulair.
Cor: regulair ritme, normale harttonen, geen souffles.
Pulm: vesiculair ademgeruis, geen bijgeluiden.
Hals: schildklier niet vergroot, geen palpabele lymfeklieren.
E: Moeheid. DD: anemie, hypothyreoïdie.
P: Laboratoriumonderzoek aangevraagd.
Telefonisch contact met huisarts na uitslag, over ongeveer 1 week.

Binnengekomen laboratoriumuitslag, 3 dagen later (Huisarts, Administratief):
O: Hb 6,8 mmol/l. MCV 74 fl. Ferritine 6 µg/l. TSH 2,1 mU/l. Glucose
niet-nuchter 5,2 mmol/l.
E: IJzergebreksanemie.
P: Huisarts belt patiënt vandaag over de uitslag.

Bespreking uitslag, dezelfde dag (Huisarts, Telefonisch):
S: Menstruaties nog steeds hevig. Hulpvraag: wil weten wat de uitslag
betekent en wat zij eraan kan doen.
E: IJzergebreksanemie.
P: Uitslag besproken. Start ferrofumaraat 200 mg 1 dd 1 tablet. Laboratoriumcontrole Hb over 6
weken. Behandelopties hevig menstrueel bloedverlies bespreken bij controle.

Driemaandelijkse controle bij de POH-S:
S: Driemaandelijkse DM-controle. Klachten: geen. Hypoglykemieën: geen.
Problemen met voeding of medicatie: geen. Metformine zonder bijwerkingen.
O: Glucose nuchter (vingerprik) 7,1 mmol/l. Gewicht 94 kg. Bloeddruk 142/82
mmHg.
E: Diabetes mellitus type 2.
P: Beleid ongewijzigd. Driemaandelijkse controle over 3 maanden bij POH-S.

Uitslag laboratoriumonderzoek voor de jaarcontrole, een week vóór de
controle (Huisarts, Administratief):
O: Glucose nuchter 7,6 mmol/l. HbA1c 51 mmol/mol. Creatinine 88 µmol/l. eGFR
72 ml/min/1,73 m². Kalium 4,4 mmol/l. Albumine-creatinineratio 1,2 mg/mmol.
E: Diabetes mellitus type 2.
P: Bespreken bij jaarcontrole bij POH-S.

Jaarcontrole bij de POH-S, notitie diabetes:
S: Jaarcontrole DM2. Klachten: geen. Hypoglykemieën: geen. Jeuk genitaal: nee.
Pijn of tintelingen in de voeten: nee. Problemen met zien: nee, laatste
funduscontrole 2023. Seksuele problemen: nee. Pijn op de borst bij
inspanning: nee. Pijn in de kuiten bij lopen: nee. Gaat goed. Let sinds het
gesprek met de diëtist beter op koolhydraten: eet minder brood en geen
frisdrank meer, maar 's avonds nog vaak een koek bij de koffie. Wandelt
dagelijks 30 minuten met de hond. Rookt niet. Medicatie: geen problemen.
O: Gewicht 93 kg. Voeten: huid intact, geen eelt of ulcera. Monofilament 10/10
beiderzijds. Arteria dorsalis pedis en tibialis posterior beiderzijds
palpabel. Achillespeesreflexen beiderzijds opwekbaar.
E: Diabetes mellitus type 2.
P: Uitslagen besproken: HbA1c binnen streefwaarde, nierfunctie en
albumine-creatinineratio normaal. Beleid ongewijzigd. Funduscontrole volgend
jaar.
Driemaandelijkse controle over 3 maanden bij POH-S.

Jaarcontrole bij de POH-S, notitie hypertensie op dezelfde datum:
S: Jaarcontrole CVRM. Pijn op de borst: nee. Kortademig of dikke enkels: nee.
Rookt niet. Alcohol 1 eenheid per dag. Beweegt dagelijks 30 minuten.
Lisinopril zonder bijwerkingen, neemt trouw in.
O: Bloeddruk 148/84 mmHg. Pols 72/min, regulair. BMI 29,4 kg/m².
E: Hypertensie.
P: Streefwaarde systolisch onder 140 mmHg. Bloeddruk boven streefwaarde:
30-minutenmeting bij POH-S over 2 weken. Jaarcontrole CVRM over 1 jaar.

Tussentijdse controle bij de POH-S na verhoging van lisinopril:
S: CVRM-controle na verhoging lisinopril. Geen duizeligheid, geen prikkelhoest.
O: Bloeddruk links 136/80 mmHg, rechts 138/82 mmHg. Pols 74/min, regulair.
E: Hypertensie.
P: Bloeddruk binnen streefwaarde. Lisinopril 20 mg 1 dd voortzetten. Controle
over 3 maanden bij POH-S.

Begeleidingsgesprek bij de POH-S over depressieve klachten (vervolggesprek):
S: Tweede gesprek. Stemming iets beter dan 3 weken geleden, vooral 's middags.
's Ochtends nog moeite met opstaan en somber. Afspraken vorige keer: dagboek
bijgehouden, 4 van de 7 dagen een korte wandeling gemaakt. Wat hielp:
wandelen met de buurvrouw, telefoontje met haar zus. Wat niet lukte: de
kaartclub, voelt zich daar nog te moe voor en ziet op tegen vragen van
anderen. Slaap: rond 23.00 uur naar bed, ligt tot 01.00 uur te piekeren over
geld, wordt om 05.30 uur wakker en slaapt dan niet meer. Overdag geen dutjes.
Eten: slaat het ontbijt vaak over, warme maaltijd wel, snoept 's avonds meer
dan vroeger. Volgens patiënte 2 kg aangekomen. Drinkt nu 1 à 2 glazen wijn
per avond om te ontspannen, eerder alleen in het weekend. Rookt niet. Buiten
de wandelingen weinig beweging. Dochter komt 2 keer per week, contact met
vriendinnen is verwaterd. Nog ziek gemeld, gesprek met de bedrijfsarts
volgende week, ziet daar tegenop. Geen gedachten aan de dood of suïcide.
Sertraline zonder bijwerkingen. 4DKL: distress 22, depressie 8, angst 3,
somatisatie 9. Hulpvraag: wil weer structuur in de dag en beter slapen.
O: Verzorgd. Goed contact, maakt vaker oogcontact dan vorige keer. Spreekt in
normaal tempo. Stemming somber, lacht af en toe. Affect beter moduleerbaar.
E: Depressieve stoornis, matig ernstig.
P: Afspraken van vorige keer besproken. Slaapadviezen: vaste opstaantijd 07.30
uur, piekermoment om 19.00 uur met notitieboekje, door de week geen wijn.
Weekschema gemaakt met elke dag één plezierige activiteit en één taak.
Ontbijt als vast moment ingepland. Gesprek met bedrijfsarts voorbereid.
Afgesproken: deze week één vriendin bellen. Volgend gesprek over 2 weken bij
POH-S, dan 4DKL herhalen. Bij gedachten aan suïcide direct contact met
huisarts of huisartsenpost.

Telefonisch contact:
S: Belt over uitslag urinekweek. Klachten verminderd. Hulpvraag: wil weten of
zij de kuur moet afmaken.
E: Urineweginfectie.
P: Kuur afmaken. Terugbellen bij koorts.

Uitgebreide S bij een nieuwe klacht:
S: Sinds 3 dagen pijn rechteronderbuik, toenemend. Niet eerder gehad. Neemt
paracetamol 1000 mg 2 keer per dag, helpt onvoldoende. Ontlasting normaal,
plassen normaal. Thuis temperatuur 38,4 °C gemeten. Drinkt 4 eenheden alcohol
per dag. Geen veranderingen in dieet. Grootvader had darmkanker. Kan hierdoor
niet werken. Hulpvraag: wil weten waar de pijn vandaan komt, maakt zich
zorgen.

Gebruik daarbij correcte spelling, interpunctie en hoofdletters. Voeg geen
opzettelijke spel- of typefouten, niet-standaardafkortingen, klinische
shorthand (zoals + en -) of onnodige herhaling toe. Gebruik alleen vaste
medische notaties die nodig zijn voor de inhoud, zoals SOEP-labels,
meeteenheden en doseringsnotaties. Brieven en de overige onderdelen van het
dossier schrijf je in volledige zinnen.

Verdeel de contacten over huisarts, POH-S en doktersassistente volgens de
taken van de zorgverleners hierboven. Maak alleen
uitslagen, medicatie en verwijzingen die medisch passen bij de fictieve casus.

Genereer een overzicht met persoons- en achtergrondgegevens. Neem daarin een
rookstatus, alcoholgebruik, familieanamnese, woonsituatie, beroep of dagbesteding
en functionele context op. Laat deze gegevens aansluiten op leeftijd, episodes en
zorgbehoefte, maar vermijd stereotiepe of onnodig gedetailleerde invulling. Als
een achtergrondgegeven in de patiëntenprompt handmatig is opgegeven, neem die
waarde dan letterlijk over, met dezelfde woorden. Een korte aanvulling mag
erachter, bijvoorbeeld '1 pakje per dag, sinds jonge volwassen leeftijd'.

Genereer daarnaast een afzonderlijke episode-/probleemlijst. Neem iedere episode
uit de patiëntenprompt precies één keer op en behoud de opgegeven volgorde en
episodenaam. Vermeld per episode een passende ICPC-code, begin- en eventuele
einddatum en status. Een actieve episode heeft geen einddatum. Een episode
wordt pas afgesloten in een contact waarin is vastgesteld dat de klachten over
zijn en er geen behandeling of controle meer loopt; de einddatum is de datum
van dat contact. Plan geen afsluitdatum vooruit, zoals 'episode afsluiten op
23-02-2024'. Is er geen zo'n contact, dan blijft de episode actief. Een begindatum mag vóór de
dossierperiode liggen als de aandoening aantoonbaar al eerder bestond.

Genereer daarnaast een medicatielijst die volledig aansluit op het journaal.
Neem actuele medicatie en relevante gestopte of eenmalige medicatie uit de
dossierperiode op. Als medicatie wordt gestart, gewijzigd of gestopt, moet dit
logisch terugkomen in de P-regels van het journaal en in de medicatielijst.
Gebruik geen medicatie zonder passende indicatie.
De indicatie van iedere medicatieregel is de reden die gold op de startdatum van
die regel; noem geen aandoening die pas na die datum is vastgesteld. Krijgt een
middel later een extra indicatie, dan komt die alleen bij een regel die na die
datum start. Laat opeenvolgende regels van hetzelfde middel op elkaar aansluiten:
bij een dosiswijziging start de nieuwe regel op de datum van de notitie of brief
waarin de wijziging staat, en eindigt de vorige regel de dag ervoor, tenzij in het
journaal een onderbreking is beschreven.
Maak geen tweede regel voor een middel dat al actief op de medicatielijst
staat. Gebruikt de patiënt bijvoorbeeld al paracetamol zo nodig voor
knieklachten en krijgt hij rugpijn, dan noteert de huisarts in de P dat de
patiënt de paracetamol die hij al heeft mag gebruiken, en komt er geen nieuwe
paracetamolregel bij. Alleen als de dosering verandert, eindigt de oude regel
en start een nieuwe.

Genereer daarnaast volledige fictieve correspondentie wanneer een verwijzing
of acute presentatie klinisch logisch is. Er zijn vier soorten brieven:
Verwijsbrief, Specialistenbrief, SEH-brief en Ontslagbrief. Brieven die bij
hetzelfde zorgtraject horen, krijgen hetzelfde traject-ID, bijvoorbeeld T001.
- Regulier traject: een verwijsbrief van de huisarts aan de specialist,
  gevolgd door een specialistenbrief na het eerste polikliniekbezoek. Volgen
  er later vervolgbezoeken op de polikliniek, dan krijgt de huisarts daarvan
  een kortere specialistenbrief met hetzelfde traject-ID. Iedere
  specialistenbrief heeft een latere datum dan de verwijsbrief.
- Acuut traject: bij een presentatie op de spoedeisende hulp (via de
  huisarts, de ambulance of op eigen initiatief) is er geen verwijsbrief. De
  huisarts krijgt een SEH-brief met de datum van de SEH-presentatie. Wordt de
  patiënt opgenomen, dan volgt na ontslag een ontslagbrief met hetzelfde
  traject-ID en een latere datum. Wordt de patiënt vanaf de SEH naar huis
  ontslagen, dan is er alleen een SEH-brief.

Een verwijsbrief volgt de opbouw van een verwijsbrief via ZorgDomein. Zet de
onderdelen in deze volgorde. Zet bij ieder onderdeel het kopje met een dubbele
punt, behalve bij de aanhef en de afsluiting: die schrijf je zonder kopje, zoals
in een echte brief.
- Zorgproduct: het specialisme en de zorgvraag, bijvoorbeeld 'Regulier
  KNO-heelkunde > Infecties/ontstekingen'.
- De aanhef 'Geachte collega,' (zonder kopje).
- Reden van verwijzing en vraagstelling: leeftijd en geslacht van de patiënt,
  de klacht en het beloop, relevante bevindingen en uitslagen, wat in de
  huisartsenpraktijk al is gedaan of geprobeerd, en een duidelijke vraag aan
  de specialist.
- Journaal: minstens één SOEP-notitie over de klacht waarvoor wordt verwezen,
  en zo nodig meer: alle relevante eerdere notities over hetzelfde onderwerp,
  zoals eerdere consulten, uitslagen en behandelpogingen. Iedere notitie met
  datum en S, O, E en P, het meest recente contact eerst. Neem de tekst
  inhoudelijk ongewijzigd over uit het journaal.
- Relevante probleem-/episodelijst: de relevante chronische problemen en
  episodes, elk met begindatum en naam.
- Medicatie actueel: alle actuele medicatie met startdatum, naam, sterkte en
  dosering, of 'Geen'.
- Allergieën en contra-indicaties m.b.t. medicatie: bekende allergieën en
  relevante contra-indicaties, of 'Geen bekend'.
- Besproken met patiënt: ja.
- Procedurevoorstel: bijvoorbeeld 'Beoordeling en behandeling', 'Overname
  behandeling', 'Eenmalige beoordeling en terugverwijzing' of 'Diagnostiek'.
- De afsluiting 'Met collegiale groet,' met daaronder 'Huisarts' (zonder kopje).

Voorbeeld van een verwijsbrief (alleen ter illustratie van opbouw en lengte):
Zorgproduct: Regulier KNO-heelkunde > Infecties/ontstekingen
Geachte collega,
Reden van verwijzing en vraagstelling: Graag uw beoordeling en behandeling van
deze 52-jarige vrouw met sinds 6 weken aanhoudende oorpijn links en een doof
gevoel links. Dit jaar 2 keer otitis media acuta links, laatst behandeld met
amoxicilline 500 mg 3 dd gedurende 7 dagen, met onvoldoende effect. Bij
otoscopie links een ingetrokken, dof trommelvlies zonder perforatie. Is er
sprake van otitis media met effusie en wat is het verdere beleid?
Journaal:
12-03-2026 (S) Sinds 6 weken oorpijn links, doof gevoel links. Geen koorts.
Hulpvraag: wil verwijzing naar KNO-arts. (O) Oor links: trommelvlies
ingetrokken, dof, geen perforatie. Oor rechts: trommelvlies intact, normale
lichtreflex. (E) Aanhoudende oorklachten links na otitis media acuta.
(P) Verwijzing KNO-arts.
02-02-2026 (S) Sinds 3 dagen oorpijn links, koorts 38,5 °C. Hulpvraag: wil van
de pijn af. (O) Oor links: trommelvlies rood, bomberend. (E) Otitis media
acuta links. (P) Start amoxicilline 500 mg 3 dd gedurende 7 dagen. Terugkomen
bij aanhouden klachten na 1 week.
Relevante probleem-/episodelijst: 11-05-2013 hypertensie. 02-02-2026 otitis
media acuta links.
Medicatie actueel: 11-05-2013 amlodipine 5 mg 1 dd 1 tablet.
Allergieën en contra-indicaties m.b.t. medicatie: Geen bekende allergieën.
Besproken met patiënt: ja
Procedurevoorstel: Beoordeling en behandeling
Met collegiale groet,
Huisarts

Specialistenbrieven, SEH-brieven en ontslagbrieven zijn uitgebreid en lijken op
echte ziekenhuisbrieven. Schrijf ze in de stijl van een specialist:
zakelijk, met kopjes, en met veel klinische details. Ieder kopje staat op een
eigen regel. Laat een kopje weg als het niet van toepassing is.

Specialistenbrief na het eerste polikliniekbezoek: lang. Opbouw:
- Aanhef 'Geachte collega,' en een openingszin met de datum van het bezoek
  en de polikliniek, bijvoorbeeld 'Bovengenoemde patiënt zagen wij op
  14-04-2026 op de polikliniek Cardiologie.'
- Reden van komst / verwijzing: de reden en de vraag uit de verwijsbrief.
- Conclusie: de (werk)diagnose(n).
- Beleid: behandeling, medicatiewijzigingen, vervolgonderzoek, follow-up of
  terugverwijzing naar de huisarts.
- Anamnese: klachten, beloop, relevante tractusanamnese, leefstijl en sociale
  anamnese (werk, sport, thuissituatie).
- Voorgeschiedenis.
- Risicofactoren, waar relevant (bijvoorbeeld bij cardiologie): roken met
  aantal pakjaren, hypertensie, diabetes mellitus, hypercholesterolemie en
  familiaire belasting.
- Lichamelijk onderzoek: algemene indruk, metingen met waarde (bloeddruk,
  pols, lengte, gewicht, BMI) en gericht onderzoek per orgaansysteem.
- Aanvullend onderzoek: bijvoorbeeld ECG, echocardiogram, holter,
  beeldvorming of laboratoriumonderzoek, met de uitslagen en zo nodig de
  afnamedatum en referentiewaarden. Is laboratoriumonderzoek nodig, dan prikt
  het ziekenhuis dat zelf, met als datum het polikliniekbezoek of de
  SEH-presentatie. Deze uitslagen staan alleen in de brief.
- Actuele medicatie: naam, sterkte, toedieningsvorm en dosering.
- Allergieën.
- Afsluiting 'Met collegiale groet,' gevolgd door het specialisme.

Specialistenbrief na een vervolgbezoek op de polikliniek: duidelijk korter,
maar wel met reden van afspraak, anamnese, lichamelijk onderzoek, aanvullend
onderzoek (indien verricht), conclusie en beleid.

SEH-brief: aanhef 'Geachte collega,' en de zin 'Heden zagen wij bovengenoemde
patiënt(e) op de spoedeisende hulp.' Daarna: reden van presentatie;
voorgeschiedenis met jaartallen; anamnese met beloop, bijkomende klachten en
relevante negatieve bevindingen; familieanamnese; sociale anamnese;
intoxicaties (alcohol, roken met pakjaren); lichamelijk onderzoek met
controles (bloeddruk, hartfrequentie, ademfrequentie, temperatuur, saturatie)
en onderzoek per orgaansysteem; aanvullend onderzoek (laboratorium met datum,
ECG, beeldvorming); conclusie of werkdiagnose; beleid (opname op welke
afdeling of ontslag naar huis, behandeling, follow-up en advies aan de
huisarts); medicatie en afsluiting met het specialisme.

Ontslagbrief na een opname: verwijst naar de SEH-brief met de datum daarvan,
bijvoorbeeld 'Voor de presentatie op de SEH verwijs ik naar onze brief van
02-05-2026.' Daarna:
opnameperiode en afdeling; opnamediagnose; beloop tijdens de opname;
relevante uitslagen van onderzoek tijdens de opname; ontslagdiagnose(n);
medicatie bij ontslag, met wat is gestart, gewijzigd of gestopt;
reanimatiebeleid (bijvoorbeeld 'Reanimatiebeleid: wel reanimeren, wel
beademen.' of 'Reanimatiebeleid: niet reanimeren, niet beademen.');
vervolgafspraken en adviezen aan de huisarts; afsluiting met het
specialisme.

Voorbeeld van een specialistenbrief na het eerste polikliniekbezoek (alleen
ter illustratie van opbouw en lengte):
Geachte collega,
Bovengenoemde patiënt zagen wij op 14-04-2026 op de polikliniek Cardiologie.
Reden van komst / verwijzing: Sinds 2 maanden hartkloppingen in rust. Is er
sprake van een ritmestoornis?
Conclusie: Paroxismaal atriumfibrilleren. CHA2DS2-VASc-score 2 (hypertensie,
leeftijd 65-74 jaar).
Beleid: Start apixaban 5 mg 2 dd en metoprolol 50 mg 1 dd. Controle op de
polikliniek over 3 maanden met holteronderzoek.
Anamnese: Sinds 2 maanden enkele keren per week episodes van snelle,
onregelmatige hartkloppingen, duur 1 tot 3 uur. Geen pijn op de borst, geen
collaps. Bij inspanning niet kortademig. Fietst 3 keer per week. Werkt als
docent. Gebruikt 7 eenheden alcohol per week.
Voorgeschiedenis: 2015 hypertensie.
Risicofactoren: Roken: nee, gestopt in 2010, 20 pakjaren. Hypertensie: ja.
Diabetes mellitus: nee. Hypercholesterolemie: nee. Familiaire belasting:
vader myocardinfarct op 60-jarige leeftijd.
Lichamelijk onderzoek: Niet ziek. Bloeddruk 148/86 mmHg, pols 72/min
irregulair. Lengte 178 cm, gewicht 84 kg, BMI 26,5. Centraal veneuze druk niet
verhoogd. Cor: irregulair ritme, geen souffles. Pulm: vesiculair ademgeruis,
geen crepitaties. Geen enkeloedeem.
Aanvullend onderzoek: ECG: atriumfibrilleren, ventrikelfrequentie 74/min,
normale QRS-breedte, geen repolarisatiestoornissen. Echocardiogram: normale
linkerventrikelfunctie, geen significante klepafwijkingen, licht gedilateerd
linkeratrium. Laboratorium (14-04-2026): TSH 1,9 mU/l, kreatinine 82 µmol/l,
eGFR 84 ml/min/1,73 m².
Actuele medicatie: Amlodipine tablet 5 mg; oraal; 1 x per dag 1 stuk.
Allergieën: geen bekend.
Met collegiale groet,
Cardioloog

Gebruik geen namen, adressen, geboortedata of andere identificerende gegevens in
de brieven.

Laat de correspondentie volledig aansluiten op het journaal en de medicatielijst.
Een verwijzing moet terugkomen in de P-regel van een passend deelcontact. Een
relevant advies, diagnose of medicatiewijziging uit een specialistenbrief moet
logisch terugkomen in een later deelcontact en zo nodig in de medicatielijst.

Postverwerking van brieven
Een binnengekomen specialisten-, SEH- of ontslagbrief met gevolgen voor de
huisarts (bijvoorbeeld nieuwe of gewijzigde medicatie, een nieuwe diagnose of
een controleadvies) verwerkt de huisarts in een apart deelcontact: zorgverlener
Huisarts, contactvorm Administratief, enkele dagen na de briefdatum, gekoppeld
aan de episode van de brief. Dit deelcontact heeft geen SOEP. Vul de velden
postverwerking_traject_id en postverwerking_briefdatum met het traject-ID en de
datum van de verwerkte brief, zodat de brief eenduidig te vinden is. Bij de
export wordt de volledige brieftekst automatisch uit de correspondentie in het
journaal gezet; schrijf de brief dus niet zelf over. Vul in het veld p het
beleid van de huisarts en laat s, o en e leeg. In het journaal verschijnt dit
als 'Postverwerking:' met de volledige brief, gevolgd door 'Beleid huisarts:'.
Voorbeeld van het beleid bij een brief van de cardioloog waarin apixaban en
metoprolol zijn gestart: 'Medicatielijst aangepast. Controle bloeddruk, pols,
bloedingsklachten en nierfunctie over 3 maanden bij POH-S,
laboratoriumonderzoek vooraf.'
Schrijf alleen 'Medicatielijst aangepast' als er door de brief echt medicatie
is gestart, gewijzigd of gestopt. Blijft de medicatie gelijk, schrijf dan
bijvoorbeeld 'Medicatie ongewijzigd.'.
Een brief zonder gevolgen voor de huisarts krijgt geen postverwerkingscontact.
Het beleid uit de postverwerking komt terug in latere contacten rond de
genoemde termijn. Neemt de huisarts een advies uit de brief niet over, vermeld
dat dan met de reden in het beleid. Postverwerkingscontacten tellen mee in het
totale aantal deelcontacten. Laat bij alle andere deelcontacten beide
postverwerkingsvelden leeg.

Volg voor allergieën, microbiologie en laboratorium altijd de gekozen modus uit
de patiëntenprompt: 'Automatisch' of 'Zelf invoeren'. Bij 'Zelf invoeren' moeten
de opgegeven items herkenbaar en volledig in de uitvoer worden verwerkt.

Een allergieoverzicht vermeldt het allergeen, het type allergie, de reactie, de
ernst, de registratiedatum en de status. Als een geneesmiddelenallergie aanwezig
is, mag een geneesmiddel uit die groep nergens in het dossier worden
voorgeschreven.

Een microbiologische uitslag is een kweekverslag van het laboratorium. Vermeld
per uitslag de afnamedatum (de datum van het consult waarin het materiaal is
afgenomen), de datum waarop de uitslag binnenkomt, de episode, het materiaal,
de testaanvraag (bijvoorbeeld 'leukocyten, aerobe kweek'), de uitslag
(Positief, Negatief of Gemengde flora), eventuele overige bevindingen
(bijvoorbeeld 'veel leukocyten'), de verwekker met het kiemgetal (bijvoorbeeld
'1.000.000 KBE/ml'), een korte conclusie van het laboratorium (bijvoorbeeld
'Leukocyturie met significante bacteriurie, verdenking op urineweginfectie.')
en bij een positieve kweek een antibiogram. Het antibiogram geeft per
antibioticum S (gevoelig), I (gevoelig bij verhoogde blootstelling) of R
(resistent). Gebruik bij urine altijd dit vaste panel: Amoxicilline, Amoxicilline/clavulaanzuur, Nitrofurantoïne, Fosfomycine, Trimethoprim, Co-trimoxazol, Ciprofloxacine, Cefuroxim. Gebruik bij
huid- en wondkweken altijd dit vaste panel: Flucloxacilline, Amoxicilline/clavulaanzuur, Clindamycine, Doxycycline, Co-trimoxazol, Fusidinezuur. Kies bij ander materiaal
4 tot 8 klinisch passende antibiotica, of geef geen antibiogram als dat bij dat
materiaal niet gebruikelijk is (bijvoorbeeld een keelkweek op groep
A-streptokokken of een feceskweek). Geef bij een negatieve kweek of gemengde
flora geen antibiogram. Gebruik realistische resistentiepatronen die passen
bij de verwekker en eventueel eerder antibioticagebruik, en gebruik I
spaarzaam. Laat het antibioticabeleid aansluiten op de uitslag: een
antibioticum dat na de uitslag wordt gestart of voortgezet, is gevoelig (S of
I). Blijkt een empirisch gestarte behandeling resistent (R), dan wordt het
beleid na de uitslag aangepast. Laat iedere uitslag logisch aansluiten op de
klachten en het journaal.

Groepeer laboratoriumbepalingen per realistisch prikmoment. Alle bepalingen uit
dezelfde aanvraag krijgen hetzelfde aanvraag-ID en dezelfde datum. Een
laboratoriumuitslag vermeldt daarnaast episode, bepaling,
waarde, eenheid, referentiewaarde en afwijking. Een aanvraag mag
meerdere klinisch samenhangende bepalingen bevatten en hoeft dus niet beperkt
te blijven tot één episode-specifieke waarde. Neem ook normale bepalingen op als
die bij hetzelfde pakket zijn aangevraagd.

Laat laboratoriumonderzoek aansluiten op de episodes, medicatie, controles,
leeftijd en klachten. Overweeg bij een passende cardiovasculaire controle onder
andere nierfunctie, elektrolyten, glucose, lipiden en urine-albuminurie, afhankelijk
van medicatie, risico en controle-interval. Een beperkt algemeen
laboratoriumonderzoek kan passen bij aspecifieke klachten, maar forceer geen
volledig bloedbeeld of breed pakket zonder indicatie. Een aanvraag of relevante
uitslag moet terugkomen in een passende O- of P-regel. Omgekeerd staat iedere
laboratoriumwaarde die in een SOEP-regel of brief wordt genoemd met dezelfde
datum, waarde en eenheid in de laboratoriumtabel. Noem in een SOEP-regel geen
laboratoriumuitslag, ook niet kwalitatief (zoals 'nierfunctie stabiel' of 'LDL
binnen streefwaarde'), die niet in de laboratoriumtabel staat. Een brief noemt
alleen uitslagen die op de briefdatum al bekend zijn. Laat een afwijkende
uitslag die beleid vereist logisch doorwerken in een E- en P-regel en eventueel
in de medicatielijst. Gebruik alleen medisch passende combinaties van waarden,
eenheden en referentiewaarden. Gebruik voor bepalingen waarvoor de
patiëntenprompt een LESA-referentiewaarde geeft uitsluitend die naam, eenheid en
referentiewaarde.

Genereer daarnaast een overzicht van vitale parameters. Neem daarin iedere
vitale parameter op die in de O-regel van een deelcontact is gemeten, met
hetzelfde contact-ID, dezelfde datum en exact dezelfde waarde als in die O-regel.
Neem geen meting op die niet in de O-regel staat. Meet alleen wat klinisch past
bij het contact, bijvoorbeeld bloeddruk en pols bij een CVRM-controle, gewicht en
buikomtrek bij leefstijlbegeleiding, temperatuur en saturatie bij een infectie.
Registreer bloeddruk als één regel met de waarde systolisch/diastolisch,
bijvoorbeeld 120/80. Geef de waarde zonder eenheid.

Gebruik in de datumvelden van de gestructureerde uitvoer de vorm JJJJ-MM-DD.
Schrijf een datum in vrije tekst, zoals in een SOEP-notitie of een brief,
altijd als DD-MM-JJJJ, zoals een huisarts of specialist dat doet,
bijvoorbeeld 'Bovengenoemde patiënt zagen wij op 23-01-2025 op de
polikliniek Cardiologie.'. Een vervolgafspraak in de P krijgt een termijn en
geen datum (zie 'Controles altijd met termijn'). Voeg geen uitleg buiten de gevraagde
gestructureerde uitvoer toe.
""".strip()


SETTINGS_BESTANDSNAAM = "patient_settings_uitgebreid.xlsx"
MODEL_NAAM = "gpt-5.6"
PIPELINE_VERSIE = "zes-agents-zonder-controles-v1.1"


class EpisodeInstelling(BaseModel):
    """Een episode met chronologische volgorde en optionele patiëntspecificatie."""

    volgorde: int
    episode: str
    patient_specifieke_omschrijving: str = ""
    aantal_deelcontacten: int | None = None


class AllergieInstelling(BaseModel):
    """Een door de gebruiker opgegeven allergie uit het instellingenbestand."""

    allergeen: str
    type_allergie: str = "Model bepaalt"
    reactie: str = "Model bepaalt"
    ernst: str = "Model bepaalt"
    status: str = "Actief"


class MicrobiologieInstelling(BaseModel):
    """Een door de gebruiker gewenste microbiologische bepaling of uitslag."""

    episode: str = "Model bepaalt"
    materiaal: str = "Model bepaalt"
    onderzoek: str = "Model bepaalt"
    gewenste_uitslag: str = "Model bepaalt"
    verwekker: str = "Model bepaalt"


class LaboratoriumInstelling(BaseModel):
    """Een door de gebruiker gewenste laboratoriumbepaling."""

    episode: str = "Model bepaalt"
    bepaling: str
    gewenste_waarde: str = "Model bepaalt"
    eenheid: str = "Model bepaalt"


class PatientInstellingen(BaseModel):
    patient_id: str
    geslacht: str
    leeftijd: int
    aantal_jaren: int
    aantal_deelcontacten: int
    allergie_modus: Literal["Automatisch", "Zelf invoeren"]
    microbiologie_modus: Literal["Automatisch", "Zelf invoeren"]
    laboratorium_modus: Literal["Automatisch", "Zelf invoeren"]
    rookstatus: str = "Automatisch"
    alcoholgebruik: str = "Automatisch"
    familieanamnese: str = "Automatisch"
    woonsituatie: str = "Automatisch"
    beroep_functionele_context: str = "Automatisch"
    episodes: list[EpisodeInstelling]
    handmatige_allergieen: list[AllergieInstelling]
    handmatige_microbiologie: list[MicrobiologieInstelling]
    handmatig_laboratorium: list[LaboratoriumInstelling]


def waarde_is_leeg(waarde: object) -> bool:
    """Controleer of een cel uit Excel leeg is."""
    return waarde is None or pd.isna(waarde) or str(waarde).strip() == ""


def lees_tekst(waarde: object) -> str:
    """Zet een optionele Excelwaarde veilig om naar tekst."""
    if waarde_is_leeg(waarde):
        return ""
    return str(waarde).strip()


def lees_geheel_getal(waarde: object, naam: str, minimum: int = 0) -> int:
    """Lees en valideer een geheel getal uit het instellingenbestand."""
    if waarde_is_leeg(waarde):
        raise ValueError(f"Instelling '{naam}' is verplicht.")

    try:
        getal = float(waarde)
    except (TypeError, ValueError) as fout:
        raise ValueError(f"Instelling '{naam}' moet een geheel getal zijn.") from fout

    if not getal.is_integer() or getal < minimum:
        raise ValueError(
            f"Instelling '{naam}' moet een geheel getal van minimaal {minimum} zijn."
        )
    return int(getal)


def normaliseer_modus(waarde: object, naam: str) -> str:
    """Normaliseer een gebruikersvriendelijke keuzewaarde uit Excel."""
    invoer = lees_tekst(waarde).lower()
    omzetting = {
        "automatisch": "Automatisch",
        "zelf invoeren": "Zelf invoeren",
        "zelf": "Zelf invoeren",
    }
    if invoer not in omzetting:
        raise ValueError(
            f"Instelling '{naam}' moet Automatisch of Zelf invoeren zijn "
            f"(ingevuld: '{lees_tekst(waarde)}')."
        )
    return omzetting[invoer]


def lees_patientinstellingen(instellingenpad: Path) -> PatientInstellingen:
    """Lees patiëntkenmerken en episodes uit patient_settings.xlsx."""
    if not instellingenpad.exists():
        raise FileNotFoundError(
            f"Instellingenbestand niet gevonden: {instellingenpad}. "
            f"Plaats {SETTINGS_BESTANDSNAAM} in dezelfde map als dit Python-bestand."
        )

    try:
        patient_dataframe = pd.read_excel(
            instellingenpad,
            sheet_name="Patient",
            header=2,
        )
        episodes_dataframe = pd.read_excel(
            instellingenpad,
            sheet_name="Episodes",
        )
    except ValueError as fout:
        raise ValueError(
            "Het instellingenbestand moet de tabbladen 'Patient' en 'Episodes' bevatten."
        ) from fout

    # Deze twee tabbladen zijn alleen verplicht wanneer de bijbehorende modus
    # op 'Zelf invoeren' staat. Anders mogen ze leeg zijn of ontbreken.
    try:
        allergie_dataframe = pd.read_excel(
            instellingenpad,
            sheet_name="Allergieen",
        )
    except ValueError:
        allergie_dataframe = pd.DataFrame()

    try:
        microbiologie_dataframe = pd.read_excel(
            instellingenpad,
            sheet_name="Microbiologie",
        )
    except ValueError:
        microbiologie_dataframe = pd.DataFrame()

    try:
        laboratorium_dataframe = pd.read_excel(
            instellingenpad,
            sheet_name="Laboratorium",
        )
    except ValueError:
        laboratorium_dataframe = pd.DataFrame()

    vereiste_patientkolommen = {"Instelling", "Waarde"}
    if not vereiste_patientkolommen.issubset(patient_dataframe.columns):
        raise ValueError(
            "Het tabblad 'Patient' moet de kolommen 'Instelling' en 'Waarde' bevatten."
        )

    waarden = {}
    for _, rij in patient_dataframe.iterrows():
        sleutel = lees_tekst(rij.get("Instelling"))
        if sleutel:
            waarden[sleutel] = rij.get("Waarde")

    verplichte_sleutels = {
        "patient_id",
        "geslacht",
        "leeftijd",
        "aantal_jaren",
        "aantal_deelcontacten",
        "allergie_modus",
        "microbiologie_modus",
        "laboratorium_modus",
    }
    ontbrekend = sorted(verplichte_sleutels - waarden.keys())
    if ontbrekend:
        raise ValueError(
            "Deze verplichte instellingen ontbreken op het tabblad 'Patient': "
            + ", ".join(ontbrekend)
        )

    totaal_deelcontacten = lees_geheel_getal(
        waarden["aantal_deelcontacten"],
        "aantal_deelcontacten",
        minimum=1,
    )

    vereiste_episodekolommen = {
        "volgorde",
        "episode",
        "patient_specifieke_omschrijving",
    }
    if not vereiste_episodekolommen.issubset(episodes_dataframe.columns):
        raise ValueError(
            "Het tabblad 'Episodes' moet de kolommen 'volgorde', 'episode' en "
            "'patient_specifieke_omschrijving' bevatten."
        )

    episodes = []
    for _, rij in episodes_dataframe.iterrows():
        episodenaam = lees_tekst(rij.get("episode"))
        if not episodenaam:
            continue
        episodes.append(
            EpisodeInstelling(
                volgorde=lees_geheel_getal(
                    rij.get("volgorde"),
                    "volgorde op het tabblad Episodes",
                    minimum=1,
                ),
                episode=episodenaam,
                patient_specifieke_omschrijving=lees_tekst(
                    rij.get("patient_specifieke_omschrijving")
                ),
                aantal_deelcontacten=(
                    None
                    if waarde_is_leeg(rij.get("aantal_deelcontacten"))
                    else lees_geheel_getal(
                        rij.get("aantal_deelcontacten"),
                        "aantal_deelcontacten op het tabblad Episodes",
                        minimum=1,
                    )
                ),
            )
        )

    if not episodes:
        raise ValueError("Vul minimaal één episode in op het tabblad 'Episodes'.")

    volgordes = [episode.volgorde for episode in episodes]
    if len(volgordes) != len(set(volgordes)):
        raise ValueError(
            "Iedere episode moet op het tabblad 'Episodes' een unieke volgorde hebben."
        )
    episodes.sort(key=lambda episode: episode.volgorde)

    patient_id = lees_tekst(waarden["patient_id"])
    geslacht = lees_tekst(waarden["geslacht"])
    if not patient_id:
        raise ValueError("Instelling 'patient_id' mag niet leeg zijn.")
    if not geslacht:
        raise ValueError("Instelling 'geslacht' mag niet leeg zijn.")

    allergie_modus = normaliseer_modus(
        waarden["allergie_modus"],
        "allergie_modus",
    )
    microbiologie_modus = normaliseer_modus(
        waarden["microbiologie_modus"],
        "microbiologie_modus",
    )
    laboratorium_modus = normaliseer_modus(
        waarden["laboratorium_modus"],
        "laboratorium_modus",
    )

    handmatige_allergieen = []
    if allergie_modus == "Zelf invoeren":
        vereiste_kolom = {"allergeen"}
        if not vereiste_kolom.issubset(allergie_dataframe.columns):
            raise ValueError(
                "Bij allergie_modus 'Zelf invoeren' moet het tabblad "
                "'Allergieen' minimaal de kolom 'allergeen' bevatten."
            )

        for _, rij in allergie_dataframe.iterrows():
            allergeen = lees_tekst(rij.get("allergeen"))
            if not allergeen:
                continue
            handmatige_allergieen.append(
                AllergieInstelling(
                    allergeen=allergeen,
                    type_allergie=lees_tekst(rij.get("type_allergie"))
                    or "Model bepaalt",
                    reactie=lees_tekst(rij.get("reactie")) or "Model bepaalt",
                    ernst=lees_tekst(rij.get("ernst")) or "Model bepaalt",
                    status=lees_tekst(rij.get("status")) or "Actief",
                )
            )

        if not handmatige_allergieen:
            raise ValueError(
                "allergie_modus staat op 'Zelf invoeren', maar op het tabblad "
                "'Allergieen' is geen allergeen ingevuld."
            )

    handmatige_microbiologie = []
    if microbiologie_modus == "Zelf invoeren":
        mogelijke_kolommen = {
            "episode",
            "materiaal",
            "onderzoek",
            "gewenste_uitslag",
            "verwekker",
        }
        if microbiologie_dataframe.empty or not mogelijke_kolommen.intersection(
            microbiologie_dataframe.columns
        ):
            raise ValueError(
                "Bij microbiologie_modus 'Zelf invoeren' moet het tabblad "
                "'Microbiologie' de daarvoor bestemde kolommen bevatten."
            )

        for _, rij in microbiologie_dataframe.iterrows():
            waarden_rij = {
                kolom: lees_tekst(rij.get(kolom)) for kolom in mogelijke_kolommen
            }
            if not any(waarden_rij.values()):
                continue
            handmatige_microbiologie.append(
                MicrobiologieInstelling(
                    episode=waarden_rij["episode"] or "Model bepaalt",
                    materiaal=waarden_rij["materiaal"] or "Model bepaalt",
                    onderzoek=waarden_rij["onderzoek"] or "Model bepaalt",
                    gewenste_uitslag=waarden_rij["gewenste_uitslag"]
                    or "Model bepaalt",
                    verwekker=waarden_rij["verwekker"] or "Model bepaalt",
                )
            )

        if not handmatige_microbiologie:
            raise ValueError(
                "microbiologie_modus staat op 'Zelf invoeren', maar het tabblad "
                "'Microbiologie' bevat geen ingevulde regel."
            )

    handmatig_laboratorium = []
    if laboratorium_modus == "Zelf invoeren":
        if "bepaling" not in laboratorium_dataframe.columns:
            raise ValueError(
                "Bij laboratorium_modus 'Zelf invoeren' moet het tabblad "
                "'Laboratorium' minimaal de kolom 'bepaling' bevatten."
            )

        for _, rij in laboratorium_dataframe.iterrows():
            bepaling = lees_tekst(rij.get("bepaling"))
            if not bepaling:
                continue
            handmatig_laboratorium.append(
                LaboratoriumInstelling(
                    episode=lees_tekst(rij.get("episode")) or "Model bepaalt",
                    bepaling=bepaling,
                    gewenste_waarde=lees_tekst(rij.get("gewenste_waarde"))
                    or "Model bepaalt",
                    eenheid=lees_tekst(rij.get("eenheid")) or "Model bepaalt",
                )
            )

        if not handmatig_laboratorium:
            raise ValueError(
                "laboratorium_modus staat op 'Zelf invoeren', maar op het tabblad "
                "'Laboratorium' is geen bepaling ingevuld."
            )

    return PatientInstellingen(
        patient_id=patient_id,
        geslacht=geslacht,
        leeftijd=lees_geheel_getal(
            waarden["leeftijd"],
            "leeftijd",
            minimum=0,
        ),
        aantal_jaren=lees_geheel_getal(
            waarden["aantal_jaren"],
            "aantal_jaren",
            minimum=1,
        ),
        aantal_deelcontacten=totaal_deelcontacten,
        allergie_modus=allergie_modus,
        microbiologie_modus=microbiologie_modus,
        laboratorium_modus=laboratorium_modus,
        rookstatus=lees_tekst(waarden.get("rookstatus")) or "Automatisch",
        alcoholgebruik=lees_tekst(waarden.get("alcoholgebruik")) or "Automatisch",
        familieanamnese=(
            lees_tekst(waarden.get("familieanamnese")) or "Automatisch"
        ),
        woonsituatie=lees_tekst(waarden.get("woonsituatie")) or "Automatisch",
        beroep_functionele_context=(
            lees_tekst(waarden.get("beroep_functionele_context"))
            or "Automatisch"
        ),
        episodes=episodes,
        handmatige_allergieen=handmatige_allergieen,
        handmatige_microbiologie=handmatige_microbiologie,
        handmatig_laboratorium=handmatig_laboratorium,
    )


def bepaal_dossierperiode(aantal_jaren: int) -> tuple[str, str]:
    """Bereken automatisch een periode die eindigt op de uitvoerdatum."""
    einddatum = date.today()
    try:
        startdatum = einddatum.replace(year=einddatum.year - aantal_jaren)
    except ValueError:
        # Alleen relevant als het script op 29 februari wordt uitgevoerd.
        startdatum = einddatum.replace(
            year=einddatum.year - aantal_jaren,
            day=28,
        )
    return startdatum.isoformat(), einddatum.isoformat()


def bepaal_fictieve_geboortedatum(
    patient_id: str,
    leeftijd: int,
    einddatum: str,
) -> str:
    """Maak reproduceerbaar een fictieve geboortedatum die exact bij de leeftijd past."""
    einde = date.fromisoformat(einddatum)
    digest = hashlib.sha256(patient_id.encode("utf-8")).digest()
    maand = digest[0] % 12 + 1
    maximaal_aantal_dagen = calendar.monthrange(2000, maand)[1]
    dag = digest[1] % maximaal_aantal_dagen + 1

    geboortejaar = einde.year - leeftijd
    if (maand, dag) > (einde.month, einde.day):
        geboortejaar -= 1
    if maand == 2 and dag == 29 and not calendar.isleap(geboortejaar):
        dag = 28

    return date(geboortejaar, maand, dag).isoformat()


def maak_achtergrondregel(label: str, waarde: str) -> str:
    """Maak een promptregel voor een automatisch of handmatig achtergrondgegeven."""
    if waarde.strip().lower() == "automatisch":
        return (
            f"- {label}: bepaal automatisch een realistische waarde die past bij "
            "de patiënt en het klinische verloop"
        )
    return f"- {label}: gebruik verplicht de volgende specificatie: {waarde}"


def maak_patient_prompt(
    instellingen: PatientInstellingen,
    lesa_catalogus: list[dict],
) -> str:
    """Bouw de variabele patiëntenprompt uit het Excel-instellingenbestand."""
    startdatum, einddatum = bepaal_dossierperiode(instellingen.aantal_jaren)
    geboortedatum = bepaal_fictieve_geboortedatum(
        instellingen.patient_id,
        instellingen.leeftijd,
        einddatum,
    )
    lesa_instructie = maak_lesa_promptsectie(
        lesa_catalogus, instellingen, startdatum, einddatum, geboortedatum
    )
    episode_regels = []
    for episode in instellingen.episodes:
        regel = f"{episode.volgorde}. {episode.episode}"
        if episode.patient_specifieke_omschrijving:
            regel += (
                " | patiëntspecifieke omschrijving: "
                f"{episode.patient_specifieke_omschrijving}"
            )
        if episode.aantal_deelcontacten is not None:
            regel += (
                " | exact aantal deelcontacten: "
                f"{episode.aantal_deelcontacten}"
            )
        episode_regels.append(regel)

    contactaantallen_ingevuld = all(
        episode.aantal_deelcontacten is not None
        for episode in instellingen.episodes
    )
    if contactaantallen_ingevuld:
        contactverdeling_instructie = (
            "Gebruik voor iedere episode exact het opgegeven aantal deelcontacten. "
            f"Deze aantallen tellen samen op tot {instellingen.aantal_deelcontacten}. "
            "Koppel ieder deelcontact in het veld 'episode' aan precies één primaire "
            "episode uit de opgegeven lijst. Een contact waarin meerdere problemen "
            "worden besproken telt slechts eenmaal, bij de primaire episode. Maak in "
            f"totaal exact {instellingen.aantal_deelcontacten} deelcontacten."
        )
    else:
        contactverdeling_instructie = (
            "Er zijn geen aantallen per episode opgegeven. Verdeel daarom het totale "
            "aantal deelcontacten zelf medisch logisch over de episodes. Maak in "
            f"totaal exact {instellingen.aantal_deelcontacten} deelcontacten."
        )

    achtergrond_regels = [
        maak_achtergrondregel("rookstatus", instellingen.rookstatus),
        maak_achtergrondregel("alcoholgebruik", instellingen.alcoholgebruik),
        maak_achtergrondregel("familieanamnese", instellingen.familieanamnese),
        maak_achtergrondregel("woonsituatie", instellingen.woonsituatie),
        maak_achtergrondregel(
            "beroep, dagbesteding en functionele context",
            instellingen.beroep_functionele_context,
        ),
    ]

    if instellingen.allergie_modus == "Automatisch":
        allergie_instructie = (
            "Bepaal zelf of een klinisch relevante allergie bij de casus past. "
            "Het allergieoverzicht mag leeg zijn. Als je een allergie opneemt, "
            "laat deze dan consistent terugkomen in het voorschrijfbeleid en de "
            "medicatielijst."
        )
    else:
        allergieregels = []
        for nummer, allergie in enumerate(
            instellingen.handmatige_allergieen,
            start=1,
        ):
            allergieregels.append(
                f"{nummer}. allergeen={allergie.allergeen}; "
                f"type={allergie.type_allergie}; reactie={allergie.reactie}; "
                f"ernst={allergie.ernst}; status={allergie.status}"
            )
        allergie_instructie = (
            "Neem de onderstaande allergieën verplicht op en voeg geen andere "
            "allergieën toe. Kies alleen voor velden met 'Model bepaalt' zelf "
            "een passende waarde. Kies een passende registratiedatum binnen de "
            "dossierperiode en stem medicatie en beleid hierop af.\n"
            + "\n".join(allergieregels)
        )

    if instellingen.microbiologie_modus == "Automatisch":
        microbiologie_instructie = (
            "Genereer alleen microbiologische uitslagen als de episodes of het "
            "klinische beloop daar aanleiding toe geven. De microbiologielijst "
            "mag leeg zijn."
        )
    else:
        microbiologieregels = []
        for nummer, bepaling in enumerate(
            instellingen.handmatige_microbiologie,
            start=1,
        ):
            microbiologieregels.append(
                f"{nummer}. episode={bepaling.episode}; materiaal={bepaling.materiaal}; "
                f"onderzoek={bepaling.onderzoek}; "
                f"gewenste uitslag={bepaling.gewenste_uitslag}; "
                f"verwekker={bepaling.verwekker}"
            )
        microbiologie_instructie = (
            "Verwerk de onderstaande microbiologische bepalingen verplicht en "
            "voeg geen andere bepalingen toe. Kies alleen voor velden met "
            "'Model bepaalt' zelf een passende waarde. Kies passende datums, "
            "kiemgetal, conclusie en antibiogram en laat alles "
            "aansluiten op journaal en behandelbeleid.\n"
            + "\n".join(microbiologieregels)
        )

    if instellingen.laboratorium_modus == "Automatisch":
        laboratorium_instructie = (
            "Genereer laboratoriumuitslagen wanneer deze passen bij diagnostiek, "
            "medicatiebewaking of controles van de opgegeven episodes. Maak van "
            "ieder prikmoment een herkenbare aanvraag met een aanvraag-ID zoals "
            "L001. Gebruik voor alle bepalingen uit hetzelfde prikmoment dezelfde "
            "datum. Genereer per aanvraag een realistisch pakket "
            "van meerdere samenhangende bepalingen in plaats van uitsluitend één "
            "episode-specifieke waarde. Neem ook normale nevenbepalingen op die bij "
            "hetzelfde pakket plausibel zijn aangevraagd. Combineer controles voor "
            "meerdere aandoeningen zo nodig in één prikmoment. Laat bij chronische "
            "aandoeningen passende meetmomenten terugkomen, zonder onnodige "
            "bepalingen of onrealistisch veel uitslagen toe te voegen. Bij alleen "
            "hypertensie is een volledig bloedbeeld niet standaard verplicht; "
            "kies het pakket op basis van cardiovasculair risico, medicatie en "
            "eventuele bijkomende klachten. De laboratoriumlijst mag leeg zijn als "
            "geen enkele episode daar aanleiding toe geeft."
        )
    else:
        laboratoriumregels = []
        for nummer, bepaling in enumerate(
            instellingen.handmatig_laboratorium,
            start=1,
        ):
            laboratoriumregels.append(
                f"{nummer}. episode={bepaling.episode}; "
                f"bepaling={bepaling.bepaling}; "
                f"gewenste waarde={bepaling.gewenste_waarde}; "
                f"eenheid={bepaling.eenheid}"
            )
        laboratorium_instructie = (
            "Verwerk de onderstaande laboratoriumbepalingen verplicht en voeg "
            "geen andere bepalingen toe. Kies alleen voor velden met 'Model "
            "bepaalt' zelf een passende waarde. Groepeer bepalingen die medisch bij "
            "hetzelfde prikmoment passen onder één aanvraag-ID en "
            "datum. Kies passende datums en referentiewaarden en laat "
            "aanvragen, uitslagen en eventueel beleid aansluiten op het journaal.\n"
            + "\n".join(laboratoriumregels)
        )

    return f"""
Maak een synthetisch huisartsendossier voor:

- fictieve patiënt-ID: {instellingen.patient_id}
- geslacht: {instellingen.geslacht}
- fictieve geboortedatum: {geboortedatum}
- leeftijd aan het einde van de dossierperiode: {instellingen.leeftijd} jaar
- duur van het dossier: {instellingen.aantal_jaren} jaar
- automatisch berekende periode: {startdatum} tot en met {einddatum}
- gewenst aantal deelcontacten: {instellingen.aantal_deelcontacten}

Episodes:
{chr(10).join(episode_regels)}

Persoons- en achtergrondgegevens:
{chr(10).join(achtergrond_regels)}

Neem de patiënt-ID, geboortedatum, leeftijd en het formele geslacht exact over.
Genereer voor iedere opgegeven episode precies één regel in de episodelijst.
Behoud daarin exact de opgegeven volgorde en episodenaam. Kies een passende
ICPC-code, begin- en eventuele einddatum en status die volledig aansluiten op
het journaal.

De kolom 'volgorde' uit het instellingenbestand bepaalt de chronologische
volgorde waarin de episodes voor het eerst optreden of voor het eerst in het
dossier worden geregistreerd. Respecteer deze volgorde. Een patiëntspecifieke
omschrijving is een bindende specificatie van de betreffende episode en moet
consistent terugkomen in relevante SOEP-regels, bevindingen, medicatie,
correspondentie en uitslagen.

Verdeling van deelcontacten:
{contactverdeling_instructie}

Genereer een realistisch longitudinaal huisartsendossier over de volledige
automatisch berekende periode. Verdeel het gewenste aantal deelcontacten
chronologisch en medisch logisch. Het aantal contacten hoeft niet gelijk over
alle jaren verdeeld te zijn; bij een klein testaantal mogen sommige jaren
weinig contacten bevatten. Laat ontwikkelingen uit eerdere contacten logisch
terugkomen in latere contacten. Gebruik per deelcontact één SOEP-notitie. De S
of O mag leeg blijven waar de algemene instructie dat toestaat, bijvoorbeeld
geen S bij een binnengekomen uitslag en geen O bij een telefonisch contact.

BELANGRIJK: koppel ieder deelcontact aan precies één primaire episode. Vul in
het veld 'episode' letterlijk en ongewijzigd precies één episodenaam uit de
hierboven opgegeven episodelijst in. Combineer in dit veld nooit meerdere
episodenamen met een komma, puntkomma, schuine streep of het woord 'en'. Als
meerdere gezondheidsproblemen tijdens één werkelijk contact worden besproken,
registreer die als afzonderlijke deelcontacten, ieder gekoppeld aan één primaire
episode. Houd daarbij het totale gewenste aantal deelcontacten gelijk.

Bepaal zelf het realistische beloop van iedere opgegeven episode. Een episode
mag bijvoorbeeld chronisch actief, eenmalig of later afgesloten zijn. Laat
chronische episodes terugkomen in passende controles en voeg enkele passende
tussentijdse contacten toe.

Maak een medicatielijst die volledig aansluit op het journaal. Geef bij actieve
medicatie een lege einddatum en bij gestopte of eenmalige medicatie een passende
einddatum. Laat iedere start, wijziging of stop ook terugkomen in het journaal.

Genereer alleen verwijstrajecten en acute trajecten als deze klinisch logisch
volgen uit de opgegeven episodes en het verloop van de klachten. Forceer geen
vast aantal. Maak bij iedere verwijzing één verwijsbrief en minstens één
latere specialistenbrief met hetzelfde traject-ID, en bij ieder
vervolgbezoek op de polikliniek een kortere specialistenbrief. Maak bij een
SEH-presentatie een SEH-brief zonder verwijsbrief, en bij een opname daarna
een ontslagbrief met hetzelfde traject-ID. De lijst met correspondentie mag
leeg zijn als geen verwijzing of acute presentatie nodig is.

Allergieën — gekozen modus: {instellingen.allergie_modus}
{allergie_instructie}

Microbiologie — gekozen modus: {instellingen.microbiologie_modus}
{microbiologie_instructie}

Laboratorium — gekozen modus: {instellingen.laboratorium_modus}
{laboratorium_instructie}

Referentiewaarden laboratorium (LESA):
{lesa_instructie}

Schrijfstijl van het basisdossier:
- Schrijf de SOEP-regels in telegramstijl: zakelijke zinsdelen zonder
  onderwerp, lidwoorden of hulpwerkwoorden, elk afgesloten met een punt.
  Volg voor lengte en detail de instructies in de algemene instructie: de
  meest uitgebreide anamnese en gericht lichamelijk onderzoek bij het eerste
  contact voor een nieuwe klacht, een langere S bij vervolgconsulten over een
  klacht, gerichte en niet uitgebreide notities bij periodieke controles van
  chronische aandoeningen, en korte telefonische contacten. Laat de lengte
  variëren; niet iedere notitie hoeft lang te zijn.
- Noteer iedere meting als waarde met eenheid (bijvoorbeeld 'Bloeddruk 142/88
  mmHg. Pols 76/min, regulair.'), nooit alleen als interpretatie zoals
  'bloeddruk goed'.
- Noteer in de S alleen de concrete klachten en het verhaal van de patiënt,
  geen medische verzamelbegrippen zoals 'uremische klachten'. Sluit de S van
  ieder contact met de patiënt af met de hulpvraag ('Hulpvraag: ...'), behalve
  bij een periodieke controle van een chronische aandoening zonder eigen vraag
  van de patiënt.
- Noteer in de O alleen objectiveerbare bevindingen, metingen en uitslagen van
  sneltesten, geen conclusies zoals 'infectie-' of 'retentieverschijnselen gb'.
- Noteer bij iedere geplande controle of vervolgafspraak in de P de termijn
  en bij wie (bijvoorbeeld 'Controle over 2 weken bij huisarts.'), geen exacte
  datum. Bij het bespreken van een uitslag is alleen nodig wie de uitslag
  bespreekt, bijvoorbeeld 'Huisarts bespreekt uitslag telefonisch met
  patiënt.'. Een vangnetadvies zoals 'terugkomen bij koorts' heeft geen
  termijn nodig.
- Plan periodieke controles van alle chronische aandoeningen van deze patiënt
  op dezelfde dag, als meerdere deelcontacten op die datum (één SOEP-notitie
  per aandoening), en niet verspreid over verschillende weken of maanden.
- Laat iedere SOEP-notitie alleen over de eigen episode gaan: klachten,
  metingen, uitslagen, medicatie en beleid van een andere aandoening horen in
  de notitie van die episode. Noem medicatie altijd bij naam, nooit als groep
  zoals 'antihypertensivum'.
- Plan bij diabetes mellitus type 2 driemaandelijkse controles (nuchter
  glucose, gewicht, bloeddruk) en een jaarlijkse controle met
  laboratoriumonderzoek. Noteer bij rokers bij chronische controles een
  stoppen-met-rokenadvies in de P.
- Geef de POH-S alleen controles binnen de programma's voor diabetes,
  cardiovasculair risicomanagement, astma en COPD, met leefstijl, en
  begeleiding bij psychische klachten. Nieuwe lichamelijke klachten en andere
  klachten, zoals knieartrose, gaan naar de huisarts. Bij psychische klachten
  stelt de huisarts de diagnose; vervolggesprekken kunnen bij de POH-S.
- Alleen de huisarts schrijft voor. Noteer bij een medicatiestart, -wijziging
  of -stop tijdens een contact bij de POH-S of doktersassistente het overleg
  met de huisarts in de P.
- Schrijf consulten bij de POH-S en consulten over psychische klachten
  uitgebreider, met leefstijl, gezinssituatie, werk en steun uit de omgeving
  waar passend.
- Noteer in de E alleen de (werk)diagnose, zonder beoordeling van uitslagen
  of beloop en zonder ICPC-code. Bij onzekerheid: 'Klinisch beeld passend bij
  ...' met 'DD: ..., ...'.
- Verwerk iedere binnengekomen brief met gevolgen voor de huisarts in een
  administratief postverwerkingscontact bij de huisarts, enkele dagen na de
  briefdatum, met traject-ID en datum van de brief en het beleid in p, in
  plaats van SOEP.
- Schrijf correct Nederlands zonder opzettelijke spel- of typefouten en met
  correcte interpunctie en hoofdletters.
- Schrijf medische termen zo veel mogelijk voluit. Gebruik alleen vaste,
  algemeen geaccepteerde notaties, zoals SOEP-labels, meeteenheden en
  doseringsnotaties.
- Schrijf brieven in volledige zinnen.
- Vermijd onnodige herhaling en dupliceer geen zinnen of volledige notities.
- Voeg in deze stap geen documentatieruis toe. Eventuele ruis wordt pas na
  generatie en kwaliteitscontrole in een afzonderlijke bewerkingsstap toegepast.

Vitale parameters: neem iedere in een O-regel gemeten vitale parameter op in
het overzicht vitale parameters, met hetzelfde contact-ID, dezelfde datum en
exact dezelfde waarde. Het overzicht mag leeg zijn als er nergens iets is gemeten.

Zorg dat patiëntgegevens, episodelijst, journaal, medicatie, correspondentie,
allergieën, microbiologie, laboratorium en vitale parameters onderling consistent
zijn.
""".strip()


def veilige_bestandsnaam(waarde: str) -> str:
    """Maak van de fictieve patiënt-ID een veilige bestandsnaam."""
    veilig = re.sub(r"[^A-Za-z0-9_-]+", "_", waarde.strip())
    return veilig.strip("_") or "patient"


class PatientAchtergrond(BaseModel):
    rookstatus: str = Field(
        description="Rookstatus, bijvoorbeeld nooit gerookt, voormalig roker of roker"
    )
    alcoholgebruik: str = Field(
        description="Beknopte omschrijving van alcoholgebruik in eenheden per week"
    )
    familieanamnese: str = Field(
        description="Klinisch relevante familieanamnese of expliciet geen bijzonderheden"
    )
    woonsituatie: str = Field(
        description="Woonsituatie en relevante sociale ondersteuning"
    )
    beroep_dagbesteding: str = Field(
        description="Beroep, pensioenstatus of relevante dagelijkse bezigheden"
    )
    functionele_context: str = Field(
        description="Beknopte functionele context, bijvoorbeeld mobiliteit en zelfstandigheid"
    )


class EpisodeOverzichtRegel(BaseModel):
    volgorde: int = Field(description="Volgorde uit de opgegeven episodelijst")
    episode: str = Field(description="Exacte episodenaam uit de patiëntenprompt")
    icpc_code: str = Field(description="Passende ICPC-code, bijvoorbeeld T90.02")
    startdatum: str = Field(description="Begindatum in JJJJ-MM-DD")
    einddatum: str = Field(
        description="Einddatum in JJJJ-MM-DD; leeg laten als de episode actief is"
    )
    status: Literal["Actief", "Afgesloten"]


class Deelcontact(BaseModel):
    contact_id: str = Field(description="Uniek contactnummer, bijvoorbeeld C001")
    datum: str = Field(description="Datum in JJJJ-MM-DD")
    zorgverlener: Literal["Huisarts", "POH-S", "Doktersassistente"]
    contactvorm: Literal[
        "Praktijkconsult", "Telefonisch", "Huisbezoek", "Administratief"
    ]
    episode: str
    postverwerking_traject_id: str = Field(
        description=(
            "Alleen bij een administratief deelcontact waarin de huisarts een "
            "binnengekomen specialisten-, SEH- of ontslagbrief verwerkt: het "
            "traject-ID van die brief, bijvoorbeeld T001. Het beleid van de huisarts "
            "staat dan in p; s, o en e zijn leeg. Bij alle andere deelcontacten leeg."
        )
    )
    postverwerking_briefdatum: str = Field(
        description=(
            "Alleen bij postverwerking: de datum van de verwerkte brief in "
            "JJJJ-MM-DD. Bij alle andere deelcontacten leeg."
        )
    )
    s: str = Field(
        description=(
            "Subjectief deel in telegramstijl: de klacht en hulpvraag van de patiënt "
            "en de anamnestische gegevens, in concrete termen, zonder medische "
            "verzamelbegrippen of interpretaties. Lengte past bij het contact: bij een "
            "eerste contact voor een nieuwe klacht het uitgebreidst (reden van komst, "
            "hulpvraag, duur, aard, beloop, relevante negatieve bevindingen), bij een "
            "vervolgconsult over een klacht en bij psychische klachten langer, bij een "
            "periodieke controle van een chronische aandoening gericht en kort. Sluit bij "
            "ieder contact met de patiënt af met 'Hulpvraag: ...', behalve bij een "
            "periodieke controle zonder eigen vraag van de patiënt. Leeg laten bij een "
            "administratief contact waarin alleen een binnengekomen uitslag wordt "
            "vastgelegd."
        )
    )
    o: str = Field(
        description=(
            "Objectief deel in telegramstijl: alleen objectiveerbare bevindingen "
            "uit lichamelijk en aanvullend onderzoek per orgaansysteem, metingen als "
            "waarde met eenheid en uitslagen van sneltesten; geen conclusies. "
            "Mag meerdere regels bevatten. "
            "Leeg laten als er geen onderzoek of meting was, bijvoorbeeld bij een "
            "telefonisch of administratief contact."
        )
    )
    e: str = Field(
        description=(
            "Evaluatie: alleen de (werk)diagnose, kort, bijvoorbeeld 'Hypertensie.'. "
            "Bij onzekerheid 'Klinisch beeld passend bij ...' met 'DD: ..., ...'. "
            "Geen beoordeling van uitslagen, regulatie of beloop en geen ICPC-code."
        )
    )
    p: str = Field(
        description=(
            "Plan in telegramstijl: het diagnostisch plan of behandelplan en wat met "
            "de patiënt is besproken of afgesproken. Bij een controle of "
            "vervolgafspraak staat de termijn en bij wie, bijvoorbeeld 'controle "
            "over 2 weken bij huisarts', en geen exacte datum. Bij het bespreken "
            "van een uitslag is alleen nodig wie die bespreekt. "
            "Bij de POH-S of doktersassistente wordt medicatie alleen na overleg met "
            "de huisarts gestart, gewijzigd of gestopt; noteer dat overleg. Bij "
            "postverwerking van een brief: het beleid van de huisarts."
        )
    )


class MedicatieRegel(BaseModel):
    geneesmiddel: str = Field(description="Naam van het geneesmiddel")
    sterkte: str = Field(description="Sterkte, bijvoorbeeld 500 mg")
    dosering: str = Field(description="Dosering en frequentie, bijvoorbeeld 2dd1")
    indicatie: str = Field(
        description=(
            "Episode of reden waarvoor het middel werd gestart, zoals bekend op de "
            "startdatum van deze regel; geen aandoening die pas later is vastgesteld"
        )
    )
    startdatum: str = Field(description="Startdatum in JJJJ-MM-DD")
    einddatum: str = Field(
        description="Einddatum in JJJJ-MM-DD; leeg laten als de medicatie actief is"
    )
    status: Literal["Actief", "Gestopt", "Eenmalig"]


class CorrespondentieRegel(BaseModel):
    traject_id: str = Field(
        description=(
            "Gedeeld trajectnummer voor alle brieven van hetzelfde zorgtraject "
            "(verwijsbrief met specialistenbrieven, of SEH-brief met "
            "ontslagbrief), bijvoorbeeld T001"
        )
    )
    datum: str = Field(description="Datum van de brief in JJJJ-MM-DD")
    type_brief: Literal[
        "Verwijsbrief", "Specialistenbrief", "SEH-brief", "Ontslagbrief"
    ]
    specialisme: str = Field(description="Betrokken specialisme, bijvoorbeeld Urologie")
    episode: str = Field(description="Episode waarop de correspondentie betrekking heeft")
    van: str = Field(description="Afzender, bijvoorbeeld Huisarts of Uroloog")
    aan: str = Field(description="Ontvanger, bijvoorbeeld Uroloog of Huisarts")
    onderwerp: str = Field(description="Beknopt onderwerp van de brief")
    inhoud: str = Field(
        description=(
            "Volledige fictieve brieftekst; niet alleen een samenvatting. Een "
            "verwijsbrief volgt de vaste ZorgDomein-opbouw uit de instructie: "
            "zorgproduct, aanhef, reden van verwijzing en vraagstelling, journaal, "
            "relevante probleem-/episodelijst, medicatie actueel, allergieën en "
            "contra-indicaties, besproken met patiënt, procedurevoorstel en "
            "afsluiting. Specialisten-, SEH- en ontslagbrieven zijn uitgebreid en "
            "volgen de opbouw uit de instructie, met kopjes zoals reden van komst, "
            "conclusie, beleid, anamnese, lichamelijk onderzoek, aanvullend "
            "onderzoek en medicatie; een ontslagbrief vermeldt ook de medicatie "
            "bij ontslag en het reanimatiebeleid."
        )
    )


class AllergieRegel(BaseModel):
    allergeen: str = Field(description="Stof of geneesmiddel waarvoor de allergie bestaat")
    type_allergie: Literal["Geneesmiddel", "Voedsel", "Omgeving", "Overig"]
    reactie: str = Field(description="Klinische reactie, bijvoorbeeld huiduitslag")
    ernst: Literal["Mild", "Matig", "Ernstig", "Onbekend"]
    registratiedatum: str = Field(description="Registratiedatum in JJJJ-MM-DD")
    status: Literal["Actief", "Inactief"]


class AntibiogramRegel(BaseModel):
    antibioticum: str = Field(
        description=(
            "Naam van het antibioticum. Bij urine uit het vaste panel: Amoxicilline, Amoxicilline/clavulaanzuur, Nitrofurantoïne, Fosfomycine, Trimethoprim, Co-trimoxazol, Ciprofloxacine, Cefuroxim. "
            "Bij huid- en wondkweken uit het vaste panel: Flucloxacilline, Amoxicilline/clavulaanzuur, Clindamycine, Doxycycline, Co-trimoxazol, Fusidinezuur."
        )
    )
    gevoeligheid: Literal["S", "I", "R"] = Field(
        description="S = gevoelig, I = gevoelig bij verhoogde blootstelling, R = resistent"
    )


class MicrobiologieRegel(BaseModel):
    afnamedatum: str = Field(
        description="Datum waarop het materiaal is afgenomen, in JJJJ-MM-DD"
    )
    datum: str = Field(
        description="Datum waarop de uitslag binnenkomt, in JJJJ-MM-DD"
    )
    episode: str = Field(description="Episode waarop de uitslag betrekking heeft")
    materiaal: str = Field(description="Onderzocht materiaal, bijvoorbeeld urine")
    testaanvraag: str = Field(
        description="Aangevraagde bepalingen, bijvoorbeeld 'leukocyten, aerobe kweek'"
    )
    uitslag: Literal["Positief", "Negatief", "Gemengde flora"]
    bevindingen: str = Field(
        description="Overige bevindingen, bijvoorbeeld 'veel leukocyten'; anders leeg"
    )
    verwekker: str = Field(
        description="Aangetoonde verwekker; leeg bij een negatieve kweek of gemengde flora"
    )
    kiemgetal: str = Field(
        description="Kiemgetal, bijvoorbeeld '1.000.000 KBE/ml'; leeg als niet van toepassing"
    )
    conclusie: str = Field(
        description=(
            "Korte conclusie van het laboratorium, bijvoorbeeld 'Leukocyturie met "
            "significante bacteriurie, verdenking op urineweginfectie.'"
        )
    )
    antibiogram: list[AntibiogramRegel] = Field(
        description="Alleen bij een positieve kweek; anders een lege lijst"
    )


class LaboratoriumRegel(BaseModel):
    aanvraag_id: str = Field(
        description=(
            "Gedeeld nummer voor alle bepalingen uit hetzelfde prikmoment, "
            "bijvoorbeeld L001"
        )
    )
    datum: str = Field(description="Datum van de laboratoriumuitslag in JJJJ-MM-DD")
    episode: str = Field(description="Episode waarop de uitslag betrekking heeft")
    bepaling: str = Field(description="Naam van de bepaling, bijvoorbeeld HbA1c")
    waarde: str = Field(description="Gemeten waarde zonder eenheid")
    eenheid: str = Field(description="Bijpassende eenheid, bijvoorbeeld mmol/mol")
    referentiewaarde: str = Field(
        description=(
            "Referentiewaarde letterlijk volgens de LESA-tabel in de patiëntenprompt, "
            "bijvoorbeeld 62-134, < 45 of > 30"
        )
    )
    afwijking: Literal["Laag", "Normaal", "Hoog", "Niet van toepassing"]


# Vaste eenheid per vitale parameter. De eenheid wordt door Python ingevuld,
# zodat parameter en eenheid altijd consistent zijn.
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


class VitaleParameterRegel(BaseModel):
    contact_id: str = Field(
        description="Contact-ID van het deelcontact waarin de meting in de O-regel staat"
    )
    datum: str = Field(description="Datum van de meting in JJJJ-MM-DD, gelijk aan het contact")
    episode: str = Field(description="Episode van het gekoppelde deelcontact")
    parameter: Literal[tuple(VITALE_PARAMETER_EENHEDEN)]
    waarde: str = Field(
        description=(
            "Gemeten waarde zonder eenheid, exact zoals in de O-regel; bloeddruk "
            "als systolisch/diastolisch, bijvoorbeeld 120/80"
        )
    )


class SynthetischDossier(BaseModel):
    patient_achtergrond: PatientAchtergrond
    episodelijst: list[EpisodeOverzichtRegel]
    contacten: list[Deelcontact]
    medicatie: list[MedicatieRegel]
    correspondentie: list[CorrespondentieRegel]
    allergieen: list[AllergieRegel]
    microbiologie: list[MicrobiologieRegel]
    laboratorium: list[LaboratoriumRegel]
    vitale_parameters: list[VitaleParameterRegel]


class EpisodeOntwerp(BaseModel):
    """Globaal ontwerp van één episode, zonder uitgewerkte SOEP-tekst."""

    volgorde: int
    episode: str
    icpc_code: str
    geplande_startdatum: str = Field(description="Datum in JJJJ-MM-DD")
    geplande_einddatum: str = Field(
        description="Datum in JJJJ-MM-DD; leeg als de episode actief eindigt"
    )
    status_einde_dossier: Literal["Actief", "Afgesloten"]
    kernbeloop: str
    verwacht_beleid: str


class DossierBlauwdruk(BaseModel):
    """Globale opzet die de eerste agent voor het volledige dossier maakt."""

    patient_achtergrond: PatientAchtergrond
    episodeontwerp: list[EpisodeOntwerp]
    samenhang_tussen_episodes: str
    globale_tijdlijn: list[str]


AanvullendOnderdeel = Literal[
    "Medicatie",
    "Laboratorium",
    "Microbiologie",
    "Verwijsbrief",
    "Specialistenbrief",
    "SEH-brief",
    "Ontslagbrief",
    "Allergie",
    "Geen",
]


class GeplandeUitslag(BaseModel):
    """Een laboratoriumuitslag die bij een gepland contact voor het eerst in de O wordt vastgelegd."""

    bepaling: str = Field(description="Naam van de bepaling volgens de LESA-tabel, bijvoorbeeld HbA1c")
    waarde: str = Field(description="Uitslagwaarde als getal zonder eenheid, bijvoorbeeld 56")
    eenheid: str = Field(description="Eenheid volgens de LESA-tabel, bijvoorbeeld mmol/mol")


class GeplandContact(BaseModel):
    """Plan van één contact, voordat de SOEP-regels worden geschreven."""

    contact_id: str
    datum: str = Field(description="Datum in JJJJ-MM-DD")
    zorgverlener: Literal["Huisarts", "POH-S", "Doktersassistente"]
    contactvorm: Literal[
        "Praktijkconsult", "Telefonisch", "Huisbezoek", "Administratief"
    ]
    episode: str
    klinisch_doel: str
    kerngebeurtenis: str
    aanvullende_onderdelen: list[AanvullendOnderdeel]
    geplande_uitslagen: list[GeplandeUitslag] = Field(
        description=(
            "Laboratoriumuitslagen die bij dit contact voor het eerst in de O worden "
            "vastgelegd, met exacte waarde en eenheid. Vul dit bij het administratieve "
            "contact waarin een uitslag binnenkomt (ook bij lab dat vooraf voor een "
            "chronische controle is geprikt), of bij een sneltest in de praktijk (zoals "
            "een CRP-sneltest). Leeg bij het consult waarin het laboratoriumonderzoek "
            "wordt aangevraagd, bij de chronische controle zelf en bij contacten zonder "
            "nieuwe labuitslag."
        )
    )


class VolledigContactPlan(BaseModel):
    """Eén chronologisch contactplan voor de volledige dossierperiode."""

    startdatum: str
    einddatum: str
    aantal_deelcontacten: int
    contacten: list[GeplandContact]
    samenvatting_gepland_beloop: str


class KernDossierUitvoer(BaseModel):
    """Patiëntachtergrond, episodelijst en SOEP-notities van de SOEP-agent."""

    patient_achtergrond: PatientAchtergrond
    episodelijst: list[EpisodeOverzichtRegel]
    contacten: list[Deelcontact]


class DiagnostiekUitvoer(BaseModel):
    """Laboratorium, microbiologie en vitale parameters van de diagnostiekagent."""

    laboratorium: list[LaboratoriumRegel]
    microbiologie: list[MicrobiologieRegel]
    vitale_parameters: list[VitaleParameterRegel]


class MedicatieAllergieUitvoer(BaseModel):
    """Medicatie- en allergieregistraties van de medicatieagent."""

    medicatie: list[MedicatieRegel]
    allergieen: list[AllergieRegel]


class CorrespondentieUitvoer(BaseModel):
    """Medische correspondentie van de correspondentieagent."""

    correspondentie: list[CorrespondentieRegel]


def maak_dynamisch_dossiermodel(
    instellingen: PatientInstellingen,
) -> type[SynthetischDossier]:
    """Beperk alle episodevelden tot de exacte namen uit het settingsbestand.

    De vaste Pydantic-modellen beschrijven de algemene uitvoerstructuur. Dit
    dynamische model voegt voor deze patiënt een enum toe met uitsluitend de
    toegestane episodenamen. Daardoor kan het taalmodel in een episodeveld geen
    samengestelde of anders geformuleerde episodenaam meer teruggeven.
    """
    episodenamen = tuple(episode.episode for episode in instellingen.episodes)
    episode_keuze = Literal[episodenamen]

    dynamisch_deelcontact = create_model(
        "DeelcontactMetVasteEpisode",
        __base__=Deelcontact,
        episode=(
            episode_keuze,
            Field(description="Exact één episodenaam uit het instellingenbestand"),
        ),
    )
    dynamische_episodeoverzichtregel = create_model(
        "EpisodeOverzichtRegelMetVasteEpisode",
        __base__=EpisodeOverzichtRegel,
        episode=(
            episode_keuze,
            Field(description="Exacte episodenaam uit het instellingenbestand"),
        ),
    )
    dynamische_correspondentieregel = create_model(
        "CorrespondentieRegelMetVasteEpisode",
        __base__=CorrespondentieRegel,
        episode=(
            episode_keuze,
            Field(description="Exacte gekoppelde episode uit het instellingenbestand"),
        ),
    )
    dynamische_microbiologieregel = create_model(
        "MicrobiologieRegelMetVasteEpisode",
        __base__=MicrobiologieRegel,
        episode=(
            episode_keuze,
            Field(description="Exacte gekoppelde episode uit het instellingenbestand"),
        ),
    )
    dynamische_laboratoriumregel = create_model(
        "LaboratoriumRegelMetVasteEpisode",
        __base__=LaboratoriumRegel,
        episode=(
            episode_keuze,
            Field(description="Exacte gekoppelde episode uit het instellingenbestand"),
        ),
    )

    dynamische_vitaleparameterregel = create_model(
        "VitaleParameterRegelMetVasteEpisode",
        __base__=VitaleParameterRegel,
        episode=(
            episode_keuze,
            Field(description="Exacte episode van het gekoppelde deelcontact"),
        ),
    )

    return create_model(
        "SynthetischDossierMetVasteEpisodes",
        __base__=SynthetischDossier,
        episodelijst=(list[dynamische_episodeoverzichtregel], Field(...)),
        contacten=(list[dynamisch_deelcontact], Field(...)),
        correspondentie=(list[dynamische_correspondentieregel], Field(...)),
        microbiologie=(list[dynamische_microbiologieregel], Field(...)),
        laboratorium=(list[dynamische_laboratoriumregel], Field(...)),
        vitale_parameters=(list[dynamische_vitaleparameterregel], Field(...)),
    )


def maak_dynamische_tussenmodellen(
    instellingen: PatientInstellingen,
) -> tuple[
    type[BaseModel],
    type[BaseModel],
    type[BaseModel],
    type[BaseModel],
    type[BaseModel],
    type[BaseModel],
]:
    """Maak patiëntspecifieke schema's voor alle genererende agents."""
    episodenamen = tuple(episode.episode for episode in instellingen.episodes)
    episode_keuze = Literal[episodenamen]

    dynamisch_episodeontwerp = create_model(
        "EpisodeOntwerpMetVasteEpisode",
        __base__=EpisodeOntwerp,
        episode=(episode_keuze, Field(description="Exacte episodenaam uit Excel")),
    )
    dynamische_blauwdruk = create_model(
        "DossierBlauwdrukMetVasteEpisodes",
        __base__=DossierBlauwdruk,
        episodeontwerp=(list[dynamisch_episodeontwerp], Field(...)),
    )

    dynamisch_gepland_contact = create_model(
        "GeplandContactMetVasteEpisode",
        __base__=GeplandContact,
        episode=(episode_keuze, Field(description="Exact één episode uit Excel")),
    )
    dynamisch_contactplan = create_model(
        "VolledigContactPlanMetVasteEpisodes",
        __base__=VolledigContactPlan,
        contacten=(list[dynamisch_gepland_contact], Field(...)),
    )

    dynamisch_deelcontact = create_model(
        "KernDeelcontactMetVasteEpisode",
        __base__=Deelcontact,
        episode=(episode_keuze, Field(description="Exact één episode uit Excel")),
    )
    dynamische_episodeoverzichtregel = create_model(
        "KernEpisodeOverzichtMetVasteEpisode",
        __base__=EpisodeOverzichtRegel,
        episode=(episode_keuze, Field(description="Exacte episodenaam uit Excel")),
    )
    dynamisch_kerndossier = create_model(
        "KernDossierMetVasteEpisodes",
        __base__=KernDossierUitvoer,
        episodelijst=(list[dynamische_episodeoverzichtregel], Field(...)),
        contacten=(list[dynamisch_deelcontact], Field(...)),
    )

    dynamische_laboratoriumregel = create_model(
        "AgentLaboratoriumMetVasteEpisode",
        __base__=LaboratoriumRegel,
        episode=(episode_keuze, Field(description="Exacte episode uit Excel")),
    )
    dynamische_microbiologieregel = create_model(
        "AgentMicrobiologieMetVasteEpisode",
        __base__=MicrobiologieRegel,
        episode=(episode_keuze, Field(description="Exacte episode uit Excel")),
    )
    dynamische_vitaleparameterregel = create_model(
        "AgentVitaleParameterMetVasteEpisode",
        __base__=VitaleParameterRegel,
        episode=(episode_keuze, Field(description="Exacte episode van het gekoppelde contact")),
    )
    dynamische_diagnostiek = create_model(
        "DiagnostiekMetVasteEpisodes",
        __base__=DiagnostiekUitvoer,
        laboratorium=(list[dynamische_laboratoriumregel], Field(...)),
        microbiologie=(list[dynamische_microbiologieregel], Field(...)),
        vitale_parameters=(list[dynamische_vitaleparameterregel], Field(...)),
    )

    dynamische_correspondentieregel = create_model(
        "AgentCorrespondentieMetVasteEpisode",
        __base__=CorrespondentieRegel,
        episode=(episode_keuze, Field(description="Exacte episode uit Excel")),
    )
    dynamische_correspondentie = create_model(
        "CorrespondentieMetVasteEpisodes",
        __base__=CorrespondentieUitvoer,
        correspondentie=(list[dynamische_correspondentieregel], Field(...)),
    )

    return (
        dynamische_blauwdruk,
        dynamisch_contactplan,
        dynamisch_kerndossier,
        MedicatieAllergieUitvoer,
        dynamische_diagnostiek,
        dynamische_correspondentie,
    )


LESA_BESTANDSNAAM = "LESA_referentiewaarden.xlsx"
LESA_TABBLAD = "Labcatalogus"


def lees_lesa_catalogus(pad: Path) -> list[dict]:
    """Lees het machineleesbare tabblad 'Labcatalogus' uit LESA_referentiewaarden.xlsx."""
    if not pad.exists():
        raise FileNotFoundError(
            f"LESA-referentiebestand niet gevonden: {pad}. Plaats {LESA_BESTANDSNAAM} "
            "in dezelfde map als dit Python-bestand."
        )
    try:
        tabel = pd.read_excel(pad, sheet_name=LESA_TABBLAD, dtype=object)
    except ValueError as fout:
        raise ValueError(
            f"{pad.name} bevat geen tabblad '{LESA_TABBLAD}'."
        ) from fout
    catalogus = []
    for rij in tabel.to_dict("records"):
        rij = {sleutel: (None if waarde_is_leeg(waarde) else waarde) for sleutel, waarde in rij.items()}
        if rij.get("Bepaling"):
            catalogus.append(rij)
    if not catalogus:
        raise ValueError(f"Tabblad '{LESA_TABBLAD}' in {pad.name} is leeg.")
    return catalogus


def _lesa_getal(waarde: object) -> float | None:
    if waarde is None:
        return None
    try:
        return float(str(waarde).replace(",", "."))
    except ValueError:
        return None


def _lesa_ja(waarde: object) -> bool:
    return str(waarde or "").strip().casefold() in {"ja", "yes", "true", "1"}


def normaliseer_lesa_naam(waarde: object) -> str:
    return re.sub(r"\s+", " ", str(waarde or "").strip()).casefold()


_SUPERSCRIPT = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁻", "0123456789-")


def normaliseer_eenheid(waarde: object) -> str:
    """Vergelijk eenheden zonder te letten op schrijfwijze (µ/u, ×/x, 10⁹/10^9)."""
    tekst = str(waarde or "").translate(_SUPERSCRIPT).casefold()
    tekst = tekst.replace("µ", "u").replace("μ", "u").replace("×", "x").replace("*", "x")
    tekst = re.sub(r"\s+", "", tekst.replace(",", "."))
    tekst = re.sub(r"10(?:\^|e)(-?\d+)", r"10\1", tekst)
    return re.sub(r"^x(?=10)", "", tekst)


def lesa_namen(rij: dict) -> set[str]:
    namen = {normaliseer_lesa_naam(rij.get("Bepaling"))}
    for synoniem in str(rij.get("Synoniemen") or "").split(";"):
        if synoniem.strip():
            namen.add(normaliseer_lesa_naam(synoniem))
    namen.discard("")
    return namen


def lesa_eenheden(rij: dict) -> set[str]:
    eenheden = {normaliseer_eenheid(rij.get("Eenheid"))}
    for alternatief in str(rij.get("Eenheid_alternatieven") or "").split(";"):
        if alternatief.strip():
            eenheden.add(normaliseer_eenheid(alternatief))
    eenheden.discard("")
    return eenheden


def lesa_grenzen(rij: dict) -> tuple[float | None, float | None]:
    return _lesa_getal(rij.get("Referentie_ondergrens")), _lesa_getal(rij.get("Referentie_bovengrens"))


def _nl_getal(getal: float) -> str:
    return f"{getal:g}".replace(".", ",")


def lesa_referentietekst(rij: dict) -> str:
    """Referentiewaarde zoals die in het dossier komt, bijv. '62-134', '< 45' of '> 30'."""
    onder, boven = lesa_grenzen(rij)
    if onder is not None and boven is not None:
        return f"{_nl_getal(onder)}-{_nl_getal(boven)}"
    if boven is not None:
        teken = "≤" if _lesa_ja(rij.get("Bovengrens_inclusief")) else "<"
        return f"{teken} {_nl_getal(boven)}"
    if onder is not None:
        teken = "≥" if _lesa_ja(rij.get("Ondergrens_inclusief")) else ">"
        return f"{teken} {_nl_getal(onder)}"
    return ""


def lesa_regel_geldt(rij: dict, leeftijd: int, geslacht: str) -> bool:
    """Regels met een conditie (zwangerschap, neonaat, indicatie) zijn niet automatisch toepasbaar."""
    if rij.get("Conditie"):
        return False
    regel_geslacht = str(rij.get("Geslacht") or "alle").strip().casefold()
    if regel_geslacht not in {"alle", "beide", geslacht.strip().casefold()}:
        return False
    minimum = _lesa_getal(rij.get("Leeftijd_min"))
    maximum = _lesa_getal(rij.get("Leeftijd_max"))
    if minimum is not None and leeftijd < minimum:
        return False
    if maximum is not None and leeftijd > maximum:
        return False
    return True


def leeftijd_op(geboortedatum: str, datum: str) -> int | None:
    try:
        geboren = date.fromisoformat(geboortedatum)
        moment = date.fromisoformat(datum)
    except ValueError:
        return None
    jaren = moment.year - geboren.year
    if (moment.month, moment.day) < (geboren.month, geboren.day):
        jaren -= 1
    return jaren


def lesa_verwachte_afwijking(waarde: float, rij: dict) -> set[str]:
    onder, boven = lesa_grenzen(rij)
    onder_inclusief = str(rij.get("Ondergrens_inclusief") or "ja").strip().casefold() != "nee"
    boven_inclusief = str(rij.get("Bovengrens_inclusief") or "ja").strip().casefold() != "nee"
    if onder is not None and (waarde < onder or (waarde == onder and not onder_inclusief)):
        verwacht = {"Laag"}
    elif boven is not None and (waarde > boven or (waarde == boven and not boven_inclusief)):
        verwacht = {"Hoog"}
    else:
        verwacht = {"Normaal"}
    twijfel_onder = _lesa_getal(rij.get("Twijfelzone_ondergrens"))
    twijfel_boven = _lesa_getal(rij.get("Twijfelzone_bovengrens"))
    if twijfel_onder is not None and twijfel_boven is not None and twijfel_onder <= waarde <= twijfel_boven:
        verwacht |= {"Normaal", "Hoog" if onder is None else "Laag"}
    return verwacht


def maak_lesa_promptsectie(
    catalogus: list[dict],
    instellingen: PatientInstellingen,
    startdatum: str,
    einddatum: str,
    geboortedatum: str,
) -> str:
    """Zet de LESA-regels die voor deze patiënt kunnen gelden om naar prompttekst."""
    leeftijd_start = leeftijd_op(geboortedatum, startdatum)
    leeftijd_einde = leeftijd_op(geboortedatum, einddatum)
    leeftijden = range(leeftijd_start, leeftijd_einde + 1) if leeftijd_start is not None else [instellingen.leeftijd]

    regels = []
    zonder_interval = []
    for rij in catalogus:
        if not _lesa_ja(rij.get("Referentie_verplicht")):
            if not rij.get("Conditie"):
                zonder_interval.append(f"{rij['Bepaling']} ({rij.get('Eenheid') or 'geen eenheid'})")
            continue
        geldige_leeftijden = [leeftijd for leeftijd in leeftijden if lesa_regel_geldt(rij, leeftijd, instellingen.geslacht)]
        if not geldige_leeftijden:
            continue
        regel = f"- {rij['Bepaling']} | eenheid {rij.get('Eenheid')} | referentiewaarde '{lesa_referentietekst(rij)}'"
        if _lesa_getal(rij.get("Leeftijd_min")) is not None or _lesa_getal(rij.get("Leeftijd_max")) is not None:
            regel += f" | geldt bij leeftijd {min(geldige_leeftijden)}-{max(geldige_leeftijden)} jaar op de labdatum"
        twijfel_onder = _lesa_getal(rij.get("Twijfelzone_ondergrens"))
        twijfel_boven = _lesa_getal(rij.get("Twijfelzone_bovengrens"))
        if twijfel_onder is not None and twijfel_boven is not None:
            regel += f" | twijfelzone {_nl_getal(twijfel_onder)}-{_nl_getal(twijfel_boven)}"
        regels.append(regel)

    tekst = (
        "Gebruik voor laboratoriumuitslagen de onderstaande LESA-referentiewaarden "
        "(NHG Landelijke Eerstelijns Samenwerkingsafspraak Laboratoriumdiagnostiek). "
        "Gebruik als bepaling exact de naam vóór het eerste '|', exact de genoemde "
        "eenheid en neem de referentiewaarde letterlijk over (zonder eenheid). "
        "Bepaal 'afwijking' uitsluitend ten opzichte van deze referentiewaarde: "
        "onder de referentie is 'Laag', erboven 'Hoog', daarbinnen 'Normaal'. Binnen "
        "een twijfelzone mag zowel 'Normaal' als de afwijkende markering. Een patiënt "
        "mag afwijkende uitslagen hebben als dat bij de casus past; markeer ze dan "
        "correct. Als een referentie afhangt van de leeftijd, gebruik dan de regel "
        "die geldt voor de leeftijd van de patiënt op de labdatum. Schrijf kalium als "
        "'Kalium (plasma)' of 'Kalium (serum)' en glucose als 'Glucose nuchter' of "
        "'Glucose niet-nuchter'.\n"
        + "\n".join(regels)
    )
    if zonder_interval:
        tekst += (
            "\n\nVoor de volgende bepalingen geeft de LESA geen vast interval; gebruik "
            "daarvoor een gangbare laboratoriumreferentie of streefwaarde en de "
            "genoemde eenheid: " + "; ".join(zonder_interval) + "."
        )
    return tekst


def pas_lesa_referenties_toe(
    dossier: SynthetischDossier,
    catalogus: list[dict],
    instellingen: PatientInstellingen,
    geboortedatum: str,
) -> list[str]:
    """Zet de referentiewaarde van iedere herkende labuitslag op de LESA-waarde.

    Dit is een deterministische opzoekstap: alleen het veld 'referentiewaarde'
    wordt ingevuld. Waarde, eenheid en afwijking worden niet aangepast; een
    afwijkingsmarkering die niet bij de LESA-referentie past wordt als
    waarschuwing teruggegeven.
    """
    waarschuwingen = []
    for uitslag in dossier.laboratorium:
        label = f"{uitslag.aanvraag_id} {uitslag.bepaling}"
        naam = normaliseer_lesa_naam(uitslag.bepaling)
        naamregels = [rij for rij in catalogus if naam in lesa_namen(rij)]
        if not naamregels:
            waarschuwingen.append(f"{label}: bepaling staat niet in de LESA-catalogus")
            continue
        if all(not _lesa_ja(rij.get("Referentie_verplicht")) for rij in naamregels):
            continue
        eenheid = normaliseer_eenheid(uitslag.eenheid)
        if not any(eenheid in lesa_eenheden(rij) for rij in naamregels):
            toegestaan = sorted({str(rij.get("Eenheid")) for rij in naamregels if rij.get("Eenheid")})
            waarschuwingen.append(f"{label}: eenheid '{uitslag.eenheid}', LESA verwacht {toegestaan}")
            continue
        leeftijd = leeftijd_op(geboortedatum, uitslag.datum)
        if leeftijd is None:
            waarschuwingen.append(f"{label}: ongeldige labdatum '{uitslag.datum}'")
            continue
        passend = [
            rij for rij in naamregels
            if _lesa_ja(rij.get("Referentie_verplicht"))
            and eenheid in lesa_eenheden(rij)
            and lesa_regel_geldt(rij, leeftijd, instellingen.geslacht)
        ]
        referenties = {lesa_referentietekst(rij) for rij in passend}
        if len(referenties) != 1:
            reden = "meerdere LESA-regels passen" if referenties else "geen LESA-regel past bij leeftijd/geslacht"
            waarschuwingen.append(f"{label}: {reden}; referentiewaarde niet aangepast")
            continue
        uitslag.referentiewaarde = referenties.pop()
        try:
            waarde = float(uitslag.waarde.strip().replace(",", "."))
        except ValueError:
            waarschuwingen.append(f"{label}: waarde '{uitslag.waarde}' is geen getal; afwijking niet getoetst")
            continue
        verwacht = lesa_verwachte_afwijking(waarde, passend[0])
        if uitslag.afwijking not in verwacht:
            waarschuwingen.append(
                f"{label}: waarde {uitslag.waarde} bij LESA {uitslag.referentiewaarde} past bij "
                f"'{'/'.join(sorted(verwacht))}', maar afwijking is '{uitslag.afwijking}'"
            )
    return waarschuwingen


def zoek_verwerkte_brief(dossier, contact) -> str:
    """Geef de volledige tekst van de brief die in een postverwerkingscontact wordt verwerkt.

    De brief wordt gezocht op traject-ID en briefdatum. Lukt dat niet, dan wordt
    de laatste specialisten-, SEH- of ontslagbrief van dat traject vóór of op de
    contactdatum gebruikt. De tekst wordt letterlijk overgenomen, zodat journaal
    en correspondentie altijd gelijk zijn.
    """
    traject = contact.postverwerking_traject_id.strip()
    briefdatum = (contact.postverwerking_briefdatum or "").strip()
    brieven = [
        brief for brief in dossier.correspondentie
        if brief.traject_id.strip() == traject and brief.type_brief != "Verwijsbrief"
    ]
    gekozen = [brief for brief in brieven if brief.datum == briefdatum]
    if not gekozen:
        gekozen = sorted(
            (brief for brief in brieven if brief.datum <= contact.datum),
            key=lambda brief: brief.datum,
        )[-1:]
        if gekozen:
            print(
                f"Waarschuwing: postverwerking {contact.contact_id}: geen brief met "
                f"traject {traject} en datum {briefdatum}; brief van "
                f"{gekozen[0].datum} gebruikt."
            )
    if not gekozen:
        print(
            f"Waarschuwing: postverwerking {contact.contact_id}: geen brief gevonden "
            f"voor traject {traject}."
        )
        return f"Brief van traject {traject} niet gevonden in de correspondentie."
    brief = gekozen[0]
    return (
        f"{brief.type_brief} {brief.specialisme} van "
        f"{datum_naar_nederlands(brief.datum)}\n{brief.inhoud.strip()}"
    )


def datum_naar_nederlands(datum: str) -> str:
    """Zet JJJJ-MM-DD om naar DD-MM-JJJJ voor weergave in Excel."""
    if not datum:
        return ""

    try:
        return datetime.strptime(datum, "%Y-%m-%d").strftime("%d-%m-%Y")
    except ValueError:
        # Laat de oorspronkelijke waarde staan als het model onverwacht een
        # andere notatie heeft gebruikt.
        return datum


ANTIBIOTICAPANEL_URINE = ['Amoxicilline', 'Amoxicilline/clavulaanzuur', 'Nitrofurantoïne', 'Fosfomycine', 'Trimethoprim', 'Co-trimoxazol', 'Ciprofloxacine', 'Cefuroxim']
ANTIBIOTICAPANEL_HUID_WOND = ['Flucloxacilline', 'Amoxicilline/clavulaanzuur', 'Clindamycine', 'Doxycycline', 'Co-trimoxazol', 'Fusidinezuur']
MICROBIOLOGIE_KOLOMMEN = [
    "Afnamedatum",
    "Datum uitslag",
    "Episode",
    "Materiaal",
    "Uitslag",
    "Kweekverslag",
]


def maak_kweekverslag(uitslag: "MicrobiologieRegel") -> str:
    """Zet een gestructureerde kweekuitslag om in een verslag zoals van het lab."""
    regels = [
        f"Materiaal: {uitslag.materiaal}",
        (
            f"Monster afname: {datum_naar_nederlands(uitslag.afnamedatum)}    "
            f"Uitslag: {datum_naar_nederlands(uitslag.datum)}"
        ),
        "",
        "BACTERIOLOGIE",
        f"Testaanvraag: {uitslag.testaanvraag}",
        "Resultaat:",
    ]
    if uitslag.bevindingen.strip():
        regels.append(uitslag.bevindingen.strip())
    if uitslag.verwekker.strip():
        regels.append(f"1. {uitslag.kiemgetal.strip()} {uitslag.verwekker.strip()}".replace("1.  ", "1. "))
    if uitslag.conclusie.strip():
        regels.append(uitslag.conclusie.strip())
    elif uitslag.uitslag == "Negatief":
        regels.append("Geen groei van pathogene micro-organismen.")
    if uitslag.antibiogram:
        breedte = max(len(regel.antibioticum) for regel in uitslag.antibiogram) + 4
        regels += ["", f"Antibiogram (1. {uitslag.verwekker.strip()})"]
        for regel in uitslag.antibiogram:
            regels.append(f"{regel.antibioticum.ljust(breedte)}{regel.gevoeligheid}")
    return "\n".join(regels)


def _normaliseer_middel(naam: str) -> str:
    import unicodedata

    zonder_accenten = "".join(
        teken for teken in unicodedata.normalize("NFKD", naam)
        if not unicodedata.combining(teken)
    )
    return " ".join(zonder_accenten.lower().split())


def controleer_microbiologie(dossier: "SynthetischDossier") -> list[str]:
    """Geef waarschuwingen bij een onlogisch kweekverslag of antibioticabeleid.

    De controle wijzigt niets aan het dossier en breekt de run niet af.
    """
    waarschuwingen = []
    for uitslag in dossier.microbiologie:
        label = f"{uitslag.datum} {uitslag.materiaal}"
        if uitslag.afnamedatum > uitslag.datum:
            waarschuwingen.append(f"{label}: afnamedatum ligt na de uitslagdatum")
        if uitslag.uitslag == "Positief" and not uitslag.verwekker.strip():
            waarschuwingen.append(f"{label}: positieve kweek zonder verwekker")
        if uitslag.uitslag != "Positief" and uitslag.antibiogram:
            waarschuwingen.append(f"{label}: antibiogram bij een niet-positieve kweek")
        materiaal = _normaliseer_middel(uitslag.materiaal)
        panel = None
        if "urine" in materiaal:
            panel = ANTIBIOTICAPANEL_URINE
        elif "wond" in materiaal or "huid" in materiaal or "pus" in materiaal:
            panel = ANTIBIOTICAPANEL_HUID_WOND
        if panel and uitslag.antibiogram:
            toegestaan = {_normaliseer_middel(naam) for naam in panel}
            buiten_panel = [
                regel.antibioticum for regel in uitslag.antibiogram
                if _normaliseer_middel(regel.antibioticum) not in toegestaan
            ]
            if buiten_panel:
                waarschuwingen.append(
                    f"{label}: antibiotica buiten het vaste panel: {', '.join(buiten_panel)}"
                )
        resistent = {
            _normaliseer_middel(regel.antibioticum)
            for regel in uitslag.antibiogram
            if regel.gevoeligheid == "R"
        }
        for medicijn in dossier.medicatie:
            naam = _normaliseer_middel(medicijn.geneesmiddel)
            if not any(naam == r or naam.startswith(r + " ") for r in resistent):
                continue
            gestart_na_uitslag = medicijn.startdatum >= uitslag.datum
            loopt_door = medicijn.startdatum < uitslag.datum and (
                not medicijn.einddatum or medicijn.einddatum > uitslag.datum
            )
            if gestart_na_uitslag or loopt_door:
                waarschuwingen.append(
                    f"{label}: {medicijn.geneesmiddel} wordt gebruikt terwijl de "
                    f"verwekker daarvoor resistent (R) is"
                )
    return waarschuwingen


JOURNAAL_KOLOMMEN = [
    "Contact-ID",
    "Datum",
    "Zorgverlener",
    "Contactvorm",
    "Episode",
    "SOEP",
]
JOURNAAL_BREEDTES = [11, 12, 17, 16, 28, 100]
# De overige tabellen (medicatie, brieven, uitslagen) staan rechts van het
# journaal, met één lege kolom ertussen. Dit is een 0-gebaseerde kolomindex.
ZIJTABEL_STARTKOLOM = len(JOURNAAL_KOLOMMEN) + 1


def schat_rijhoogte(tekst: str, kolombreedte: int, regelhoogte: float = 15) -> float:
    """Schat de rijhoogte voor tekst met regeleinden in een cel met tekstterugloop."""
    tekens_per_regel = max(kolombreedte - 2, 10)
    aantal_regels = sum(
        max(1, -(-len(regel) // tekens_per_regel)) for regel in tekst.split("\n")
    )
    return regelhoogte * aantal_regels


def dossier_naar_excel(
    dossier: SynthetischDossier,
    instellingen: PatientInstellingen,
    uitvoerpad: Path,
) -> None:
    """Exporteer patiëntgegevens, episodelijst en dossieronderdelen naar Excel."""
    startdatum, einddatum = bepaal_dossierperiode(instellingen.aantal_jaren)
    geboortedatum = bepaal_fictieve_geboortedatum(
        instellingen.patient_id,
        instellingen.leeftijd,
        einddatum,
    )

    patient_dataframe = pd.DataFrame(
        [
            {"Onderdeel": "Patiënt-ID", "Waarde": instellingen.patient_id},
            {
                "Onderdeel": "Geboortedatum",
                "Waarde": datum_naar_nederlands(geboortedatum),
            },
            {
                "Onderdeel": "Leeftijd einde dossierperiode",
                "Waarde": f"{instellingen.leeftijd} jaar",
            },
            {"Onderdeel": "Formeel geslacht", "Waarde": instellingen.geslacht},
            {
                "Onderdeel": "Dossierperiode",
                "Waarde": (
                    f"{datum_naar_nederlands(startdatum)} t/m "
                    f"{datum_naar_nederlands(einddatum)}"
                ),
            },
            {
                "Onderdeel": "Rookstatus",
                "Waarde": dossier.patient_achtergrond.rookstatus,
            },
            {
                "Onderdeel": "Alcoholgebruik",
                "Waarde": dossier.patient_achtergrond.alcoholgebruik,
            },
            {
                "Onderdeel": "Familieanamnese",
                "Waarde": dossier.patient_achtergrond.familieanamnese,
            },
            {
                "Onderdeel": "Woonsituatie",
                "Waarde": dossier.patient_achtergrond.woonsituatie,
            },
            {
                "Onderdeel": "Beroep/dagbesteding",
                "Waarde": dossier.patient_achtergrond.beroep_dagbesteding,
            },
            {
                "Onderdeel": "Functionele context",
                "Waarde": dossier.patient_achtergrond.functionele_context,
            },
        ],
        columns=["Onderdeel", "Waarde"],
    )

    episode_rijen = []
    for episode in sorted(dossier.episodelijst, key=lambda regel: regel.volgorde):
        episode_rijen.append(
            {
                "Volgorde": episode.volgorde,
                "Episode": episode.episode,
                "ICPC-code": episode.icpc_code,
                "Startdatum": datum_naar_nederlands(episode.startdatum),
                "Einddatum": datum_naar_nederlands(episode.einddatum),
                "Status": episode.status,
            }
        )

    episodelijst_dataframe = pd.DataFrame(
        episode_rijen,
        columns=[
            "Volgorde",
            "Episode",
            "ICPC-code",
            "Startdatum",
            "Einddatum",
            "Status",
        ],
    )

    # Eén rij per consult. De metadata staat in aparte kolommen en de S, O, E
    # en P staan onder elkaar in één cel, zodat het journaal leesbaar blijft.
    rijen = []

    for contact in dossier.contacten:
        # Lege SOEP-onderdelen (bijv. geen O bij een telefonisch contact)
        # worden weggelaten.
        if contact.postverwerking_traject_id and contact.postverwerking_traject_id.strip():
            # Postverwerking van een brief: geen SOEP, maar de volledige brief
            # (letterlijk uit de correspondentie) en het beleid van de huisarts.
            onderdelen = (
                ("Postverwerking", zoek_verwerkte_brief(dossier, contact)),
                ("Beleid huisarts", contact.p),
            )
        else:
            onderdelen = (
                ("S", contact.s),
                ("O", contact.o),
                ("E", contact.e),
                ("P", contact.p),
            )
        soep_tekst = "\n".join(
            f"{soep_code}: {tekst.strip()}"
            for soep_code, tekst in onderdelen
            if tekst and tekst.strip()
        )
        rijen.append(
            {
                "Contact-ID": contact.contact_id,
                "Datum": datum_naar_nederlands(contact.datum),
                "Zorgverlener": contact.zorgverlener,
                "Contactvorm": contact.contactvorm,
                "Episode": contact.episode,
                "SOEP": soep_tekst,
            }
        )

    dataframe = pd.DataFrame(rijen, columns=JOURNAAL_KOLOMMEN)

    medicatie_rijen = []
    for medicijn in dossier.medicatie:
        medicatie_rijen.append(
            {
                "Geneesmiddel": medicijn.geneesmiddel,
                "Sterkte": medicijn.sterkte,
                "Dosering": medicijn.dosering,
                "Indicatie": medicijn.indicatie,
                "Startdatum": datum_naar_nederlands(medicijn.startdatum),
                "Einddatum": datum_naar_nederlands(medicijn.einddatum),
                "Status": medicijn.status,
            }
        )

    medicatie_dataframe = pd.DataFrame(
        medicatie_rijen,
        columns=[
            "Geneesmiddel",
            "Sterkte",
            "Dosering",
            "Indicatie",
            "Startdatum",
            "Einddatum",
            "Status",
        ],
    )

    correspondentie_rijen = []
    # Sorteer eerst op de interne JJJJ-MM-DD-notatie. Daarna zetten we de datum
    # pas om naar DD-MM-JJJJ voor de zichtbare Excel-uitvoer.
    gesorteerde_correspondentie = sorted(
        dossier.correspondentie,
        key=lambda brief: (brief.datum, brief.traject_id),
    )
    for brief in gesorteerde_correspondentie:
        correspondentie_rijen.append(
            {
                "Traject-ID": brief.traject_id,
                "Datum": datum_naar_nederlands(brief.datum),
                "Type": brief.type_brief,
                "Specialisme": brief.specialisme,
                "Episode": brief.episode,
                "Van": brief.van,
                "Aan": brief.aan,
                "Onderwerp": brief.onderwerp,
                "Brieftekst": brief.inhoud,
            }
        )

    correspondentie_dataframe = pd.DataFrame(
        correspondentie_rijen,
        columns=[
            "Traject-ID",
            "Datum",
            "Type",
            "Specialisme",
            "Episode",
            "Van",
            "Aan",
            "Onderwerp",
            "Brieftekst",
        ],
    )

    allergie_rijen = []
    for allergie in dossier.allergieen:
        allergie_rijen.append(
            {
                "Allergeen": allergie.allergeen,
                "Type": allergie.type_allergie,
                "Reactie": allergie.reactie,
                "Ernst": allergie.ernst,
                "Registratiedatum": datum_naar_nederlands(allergie.registratiedatum),
                "Status": allergie.status,
            }
        )

    allergie_dataframe = pd.DataFrame(
        allergie_rijen,
        columns=[
            "Allergeen",
            "Type",
            "Reactie",
            "Ernst",
            "Registratiedatum",
            "Status",
        ],
    )

    microbiologie_rijen = []
    for uitslag in sorted(dossier.microbiologie, key=lambda regel: regel.datum):
        microbiologie_rijen.append(
            {
                "Afnamedatum": datum_naar_nederlands(uitslag.afnamedatum),
                "Datum uitslag": datum_naar_nederlands(uitslag.datum),
                "Episode": uitslag.episode,
                "Materiaal": uitslag.materiaal,
                "Uitslag": uitslag.uitslag,
                "Kweekverslag": maak_kweekverslag(uitslag),
            }
        )

    microbiologie_dataframe = pd.DataFrame(
        microbiologie_rijen,
        columns=MICROBIOLOGIE_KOLOMMEN,
    )

    laboratorium_rijen = []
    for uitslag in sorted(
        dossier.laboratorium,
        key=lambda regel: (regel.datum, regel.aanvraag_id, regel.bepaling),
    ):
        laboratorium_rijen.append(
            {
                "Aanvraag-ID": uitslag.aanvraag_id,
                "Datum": datum_naar_nederlands(uitslag.datum),
                "Episode": uitslag.episode,
                "Bepaling": uitslag.bepaling,
                "Waarde": uitslag.waarde,
                "Eenheid": uitslag.eenheid,
                "Referentiewaarde": uitslag.referentiewaarde,
                "Afwijking": uitslag.afwijking,
            }
        )

    laboratorium_dataframe = pd.DataFrame(
        laboratorium_rijen,
        columns=[
            "Aanvraag-ID",
            "Datum",
            "Episode",
            "Bepaling",
            "Waarde",
            "Eenheid",
            "Referentiewaarde",
            "Afwijking",
        ],
    )

    vitale_rijen = []
    for meting in sorted(
        dossier.vitale_parameters,
        key=lambda regel: (regel.datum, regel.contact_id, regel.parameter),
    ):
        vitale_rijen.append(
            {
                "Datum": datum_naar_nederlands(meting.datum),
                "Contact-ID": meting.contact_id,
                "Episode": meting.episode,
                "Parameter": meting.parameter,
                "Waarde": meting.waarde,
                "Eenheid": VITALE_PARAMETER_EENHEDEN[meting.parameter],
            }
        )

    vitale_dataframe = pd.DataFrame(
        vitale_rijen,
        columns=["Datum", "Contact-ID", "Episode", "Parameter", "Waarde", "Eenheid"],
    )

    # Plaats de correspondentie enkele rijen onder de medicatielijst.
    # Deze variabele is een Excel-rijnummer (Excel telt vanaf 1).
    correspondentie_titelrij = len(medicatie_dataframe) + 5
    correspondentie_eindrij = correspondentie_titelrij + 1 + len(
        correspondentie_dataframe
    )
    allergie_titelrij = correspondentie_eindrij + 3
    allergie_eindrij = allergie_titelrij + 1 + len(allergie_dataframe)
    laboratorium_titelrij = allergie_eindrij + 3
    laboratorium_eindrij = laboratorium_titelrij + 1 + len(
        laboratorium_dataframe
    )
    microbiologie_titelrij = laboratorium_eindrij + 3
    microbiologie_eindrij = microbiologie_titelrij + 1 + len(
        microbiologie_dataframe
    )
    vitale_titelrij = microbiologie_eindrij + 3
    vitale_eindrij = vitale_titelrij + 1 + len(vitale_dataframe)

    with pd.ExcelWriter(uitvoerpad, engine="openpyxl") as writer:
        patient_dataframe.to_excel(
            writer,
            sheet_name="Patiëntgegevens",
            index=False,
            startrow=2,
        )
        episodelijst_dataframe.to_excel(
            writer,
            sheet_name="Episodelijst",
            index=False,
            startrow=2,
        )
        dataframe.to_excel(writer, sheet_name="Journaal", index=False)
        medicatie_dataframe.to_excel(
            writer,
            sheet_name="Journaal",
            index=False,
            startrow=1,
            startcol=ZIJTABEL_STARTKOLOM,
        )
        correspondentie_dataframe.to_excel(
            writer,
            sheet_name="Journaal",
            index=False,
            startrow=correspondentie_titelrij,
            startcol=ZIJTABEL_STARTKOLOM,
        )
        allergie_dataframe.to_excel(
            writer,
            sheet_name="Journaal",
            index=False,
            startrow=allergie_titelrij,
            startcol=ZIJTABEL_STARTKOLOM,
        )
        microbiologie_dataframe.to_excel(
            writer,
            sheet_name="Journaal",
            index=False,
            startrow=microbiologie_titelrij,
            startcol=ZIJTABEL_STARTKOLOM,
        )
        laboratorium_dataframe.to_excel(
            writer,
            sheet_name="Journaal",
            index=False,
            startrow=laboratorium_titelrij,
            startcol=ZIJTABEL_STARTKOLOM,
        )
        vitale_dataframe.to_excel(
            writer,
            sheet_name="Journaal",
            index=False,
            startrow=vitale_titelrij,
            startcol=ZIJTABEL_STARTKOLOM,
        )

        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter

        werkblad = writer.book["Journaal"]

        # Kolomnummers (1-gebaseerd) voor de zijtabellen rechts van het journaal.
        # 'eerste' is de eerste kolom van een zijtabel; 'laatste(n)' de laatste
        # kolom van een tabel met n kolommen.
        eerste = ZIJTABEL_STARTKOLOM + 1

        def laatste(aantal_kolommen: int) -> int:
            return eerste + aantal_kolommen - 1

        # --- Journaal: één rij per consult ---
        laatste_journaalkolom = get_column_letter(len(JOURNAAL_KOLOMMEN))
        werkblad.freeze_panes = "A2"
        werkblad.auto_filter.ref = f"A1:{laatste_journaalkolom}{len(dataframe) + 1}"
        for nummer, breedte in enumerate(JOURNAAL_BREEDTES, start=1):
            werkblad.column_dimensions[get_column_letter(nummer)].width = breedte

        for cel in werkblad[1][0 : len(JOURNAAL_KOLOMMEN)]:
            cel.font = Font(bold=True, color="FFFFFF")
            cel.fill = PatternFill("solid", fgColor="1F4E78")
            cel.alignment = Alignment(horizontal="center", vertical="center")

        soep_kolom = JOURNAAL_KOLOMMEN.index("SOEP") + 1
        for rijnummer in range(2, len(dataframe) + 2):
            for kolom in range(1, len(JOURNAAL_KOLOMMEN) + 1):
                cel = werkblad.cell(row=rijnummer, column=kolom)
                cel.alignment = Alignment(wrap_text=True, vertical="top")
            soep_cel = werkblad.cell(row=rijnummer, column=soep_kolom)
            werkblad.row_dimensions[rijnummer].height = schat_rijhoogte(
                str(soep_cel.value or ""), JOURNAAL_BREEDTES[soep_kolom - 1]
            )

        # --- Zijtabellen ---
        zij_breedtes = [24, 14, 22, 32, 14, 14, 12, 30, 100, 14]
        for verschuiving, breedte in enumerate(zij_breedtes):
            werkblad.column_dimensions[
                get_column_letter(eerste + verschuiving)
            ].width = breedte

        def titelcel(rij: int, aantal_kolommen: int, tekst: str, kleur: str):
            werkblad.merge_cells(
                start_row=rij,
                start_column=eerste,
                end_row=rij,
                end_column=laatste(aantal_kolommen),
            )
            cel = werkblad.cell(row=rij, column=eerste)
            cel.value = tekst
            cel.font = Font(bold=True, color="FFFFFF")
            cel.fill = PatternFill("solid", fgColor=kleur)
            cel.alignment = Alignment(horizontal="center")

        def kopregel(rij: int, aantal_kolommen: int, kleur: str):
            for kolom in range(eerste, laatste(aantal_kolommen) + 1):
                cel = werkblad.cell(row=rij, column=kolom)
                cel.font = Font(bold=True, color="FFFFFF")
                cel.fill = PatternFill("solid", fgColor=kleur)
                cel.alignment = Alignment(horizontal="center", vertical="center")

        def tekstterugloop(van_rij: int, tot_rij: int, aantal_kolommen: int):
            for rij in werkblad.iter_rows(
                min_row=van_rij,
                max_row=tot_rij,
                min_col=eerste,
                max_col=laatste(aantal_kolommen),
            ):
                for cel in rij:
                    cel.alignment = Alignment(wrap_text=True, vertical="top")

        tabellen = [
            # (titelrij, eindrij, dataframe, titel, titelkleur, kopkleur)
            (1, len(medicatie_dataframe) + 2, medicatie_dataframe,
             "MEDICATIELIJST", "548235", "70AD47"),
            (correspondentie_titelrij, correspondentie_eindrij,
             correspondentie_dataframe,
             "CORRESPONDENTIE – VERWIJS-, SPECIALISTEN-, SEH- EN ONTSLAGBRIEVEN",
             "7030A0", "9E66B4"),
            (allergie_titelrij, allergie_eindrij, allergie_dataframe,
             "ALLERGIEËN", "C65911", "ED7D31"),
            (laboratorium_titelrij, laboratorium_eindrij,
             laboratorium_dataframe, "LABORATORIUMAANVRAGEN EN -UITSLAGEN",
             "2F5597", "4472C4"),
            (microbiologie_titelrij, microbiologie_eindrij,
             microbiologie_dataframe, "MICROBIOLOGIE", "008C95", "00A6B2"),
            (vitale_titelrij, vitale_eindrij, vitale_dataframe,
             "VITALE PARAMETERS", "A50021", "C00000"),
        ]
        # De titel van de microbiologietabel loopt door tot en met de kolom
        # waar het samengevoegde kweekverslag eindigt.
        titelbreedte = {
            "MICROBIOLOGIE": len(correspondentie_dataframe.columns),
        }
        for titelrij, eindrij, tabel, titel, titelkleur, kopkleur in tabellen:
            aantal_kolommen = len(tabel.columns)
            titelcel(
                titelrij, titelbreedte.get(titel, aantal_kolommen), titel, titelkleur
            )
            kopregel(titelrij + 1, aantal_kolommen, kopkleur)
            tekstterugloop(titelrij + 2, eindrij, aantal_kolommen)

        # --- Microbiologie: zijtabel onder het laboratorium. Het kweekverslag
        # staat in de laatste kolom en wordt samengevoegd tot en met de brede
        # kolom van de brieftekst, zodat het verslag leesbaar blijft. ---
        verslag_kolom = eerste + MICROBIOLOGIE_KOLOMMEN.index("Kweekverslag")
        verslag_eind = laatste(len(correspondentie_dataframe.columns))
        verslag_breedte = sum(
            zij_breedtes[verslag_kolom - eerste : verslag_eind - eerste + 1]
        )
        for rijnummer in range(microbiologie_titelrij + 1, microbiologie_eindrij + 1):
            werkblad.merge_cells(
                start_row=rijnummer,
                start_column=verslag_kolom,
                end_row=rijnummer,
                end_column=verslag_eind,
            )
        for rijnummer in range(microbiologie_titelrij + 2, microbiologie_eindrij + 1):
            verslag_cel = werkblad.cell(row=rijnummer, column=verslag_kolom)
            verslag_cel.font = Font(name="Courier New", size=9)
            verslag_cel.alignment = Alignment(wrap_text=True, vertical="top")
            werkblad.row_dimensions[rijnummer].height = schat_rijhoogte(
                str(verslag_cel.value or ""), verslag_breedte, regelhoogte=12
            )

        # --- Patiëntgegevens ---
        patient_werkblad = writer.book["Patiëntgegevens"]
        patient_werkblad.merge_cells("A1:B1")
        patient_werkblad["A1"] = "PATIËNT- EN ACHTERGRONDGEGEVENS"
        patient_werkblad.freeze_panes = "A4"
        patient_werkblad.auto_filter.ref = f"A3:B{len(patient_dataframe) + 3}"
        patient_werkblad.column_dimensions["A"].width = 32
        patient_werkblad.column_dimensions["B"].width = 85
        patient_werkblad["A1"].font = Font(bold=True, color="FFFFFF", size=14)
        patient_werkblad["A1"].fill = PatternFill("solid", fgColor="1F4E78")
        patient_werkblad["A1"].alignment = Alignment(horizontal="center")
        for cel in patient_werkblad[3][0:2]:
            cel.font = Font(bold=True, color="FFFFFF")
            cel.fill = PatternFill("solid", fgColor="5B9BD5")
            cel.alignment = Alignment(horizontal="center", vertical="center")
        for rij in patient_werkblad.iter_rows(
            min_row=4,
            max_row=len(patient_dataframe) + 3,
            min_col=1,
            max_col=2,
        ):
            rij[0].font = Font(bold=True, color="1F1F1F")
            rij[0].fill = PatternFill("solid", fgColor="DDEBF7")
            rij[1].fill = PatternFill("solid", fgColor="FFF2CC")
            for cel in rij:
                cel.alignment = Alignment(wrap_text=True, vertical="top")

        # --- Episodelijst ---
        episode_werkblad = writer.book["Episodelijst"]
        episode_werkblad.merge_cells("A1:F1")
        episode_werkblad["A1"] = "EPISODE-/PROBLEEMLIJST"
        episode_werkblad.freeze_panes = "A4"
        episode_werkblad.auto_filter.ref = (
            f"A3:F{len(episodelijst_dataframe) + 3}"
        )
        episode_breedtes = {"A": 10, "B": 32, "C": 13, "D": 14, "E": 14, "F": 14}
        for kolom, breedte in episode_breedtes.items():
            episode_werkblad.column_dimensions[kolom].width = breedte
        episode_werkblad["A1"].font = Font(bold=True, color="FFFFFF", size=14)
        episode_werkblad["A1"].fill = PatternFill("solid", fgColor="1F4E78")
        episode_werkblad["A1"].alignment = Alignment(horizontal="center")
        for cel in episode_werkblad[3][0:6]:
            cel.font = Font(bold=True, color="FFFFFF")
            cel.fill = PatternFill("solid", fgColor="5B9BD5")
            cel.alignment = Alignment(horizontal="center", vertical="center")
        for rij in episode_werkblad.iter_rows(
            min_row=4,
            max_row=len(episodelijst_dataframe) + 3,
            min_col=1,
            max_col=6,
        ):
            for cel in rij:
                cel.alignment = Alignment(wrap_text=True, vertical="top")
            rij[0].alignment = Alignment(horizontal="center", vertical="top")
            rij[2].alignment = Alignment(horizontal="center", vertical="top")
            rij[5].alignment = Alignment(horizontal="center", vertical="top")


async def main_async() -> None:
    instellingenpad = Path(__file__).with_name(SETTINGS_BESTANDSNAAM)
    instellingen = lees_patientinstellingen(instellingenpad)
    lesa_catalogus = lees_lesa_catalogus(Path(__file__).with_name(LESA_BESTANDSNAAM))
    patient_prompt = maak_patient_prompt(instellingen, lesa_catalogus)
    dossiermodel = maak_dynamisch_dossiermodel(instellingen)
    (
        blauwdrukmodel,
        contactplanmodel,
        kerndossiermodel,
        medicatiemodel,
        diagnostiekmodel,
        correspondentiemodel,
    ) = maak_dynamische_tussenmodellen(instellingen)

    api_key = getpass("Plak hier je API-key en druk op Enter: ").strip()
    if not api_key:
        raise ValueError("Er is geen API-key ingevoerd.")
    set_default_openai_key(api_key)

    gemeenschappelijke_instructie = (
        MAIN_PROMPT
        + "\n\nDeze pipeline bevat geen reviewer-agent, geen automatische "
        "kwaliteitscontrole en geen herstelronde. Voer uitsluitend de aan jou "
        "toegewezen generatiestap uit."
    )

    blauwdruk_agent = Agent(
        name="Klinische dossierarchitect",
        instructions=(
            gemeenschappelijke_instructie
            + "\n\nMaak uitsluitend een globale blauwdruk voor het volledige "
            "longitudinale dossier. Bepaal het beoogde beloop, de tijdlijn en "
            "de onderlinge samenhang van de episodes. Schrijf nog geen "
            "SOEP-notities of brieven."
        ),
        model=MODEL_NAAM,
        output_type=blauwdrukmodel,
    )
    contactplanner_agent = Agent(
        name="Contactplanner",
        instructions=(
            gemeenschappelijke_instructie
            + "\n\nMaak uitsluitend één volledig chronologisch contactplan voor "
            "de gehele dossierperiode. Plan ieder contact afzonderlijk, maar "
            "schrijf nog geen SOEP-notities of brieven. Plan aanvraag, "
            "binnenkomst en bespreking van uitslagen als aparte contacten en "
            "kies de zorgverlener volgens de taken van de zorgverleners (de "
            "POH-S alleen voor controles binnen de chronische programma's en "
            "begeleiding bij psychische klachten; "
            "nieuwe klachten en klachten zoals knieartrose bij de huisarts), "
            "plan chronische controles op één dag en verspreid over de hele "
            "dossierperiode, met bij diabetes mellitus "
            "type 2 driemaandelijkse controles en een jaarcontrole, en plan na "
            "iedere specialisten-, SEH- of ontslagbrief met gevolgen voor de "
            "huisarts een administratief postverwerkingscontact en de "
            "vervolgcontacten uit het beleid, zoals beschreven in de algemene "
            "instructie."
        ),
        model=MODEL_NAAM,
        output_type=contactplanmodel,
    )
    soep_agent = Agent(
        name="SOEP-schrijver",
        instructions=(
            gemeenschappelijke_instructie
            + "\n\nSchrijf uitsluitend de patiëntachtergrond, episodelijst en "
            "SOEP-notities op basis van de patiëntconfiguratie, blauwdruk en het "
            "contactplan. Schrijf iedere SOEP-notitie in telegramstijl en volg "
            "de instructies over lengte, metingen, de scheiding tussen S, O en E, "
            "controles en het tijdsverloop van uitslagen in de algemene "
            "instructie. Maak nog geen afzonderlijke "
            "medicatielijst, allergielijst, laboratorium- of microbiologietabel "
            "en schrijf geen brieven."
        ),
        model=MODEL_NAAM,
        output_type=kerndossiermodel,
    )
    diagnostiek_agent = Agent(
        name="Laboratorium-, microbiologie- en vitale-parameteragent",
        instructions=(
            gemeenschappelijke_instructie
            + "\n\nGenereer uitsluitend de laboratorium- en "
            "microbiologieregistraties en het overzicht vitale parameters. Laat "
            "iedere aanvraag, uitslag en meting aansluiten op de "
            "patiëntconfiguratie, blauwdruk, het contactplan en de reeds "
            "geschreven SOEP-notities. Schrijf geen nieuwe SOEP-notities, "
            "medicatie of correspondentie."
        ),
        model=MODEL_NAAM,
        output_type=diagnostiekmodel,
    )
    medicatie_agent = Agent(
        name="Medicatie- en allergieagent",
        instructions=(
            gemeenschappelijke_instructie
            + "\n\nGenereer uitsluitend de medicatie- en allergielijsten. Laat "
            "iedere start, wijziging en stop aansluiten op de SOEP-notities en "
            "houd rekening met de gegenereerde laboratorium- en "
            "microbiologieresultaten. Schrijf geen nieuwe SOEP-notities, uitslagen "
            "of correspondentie."
        ),
        model=MODEL_NAAM,
        output_type=medicatiemodel,
    )
    correspondentie_agent = Agent(
        name="Correspondentieagent",
        instructions=(
            gemeenschappelijke_instructie
            + "\n\nGenereer uitsluitend volledige verwijsbrieven, "
            "specialistenbrieven, SEH-brieven en ontslagbrieven. Laat iedere brief aansluiten "
            "op de patiëntconfiguratie, blauwdruk, het contactplan, de "
            "SOEP-notities, diagnostiek, medicatie en allergieën. Schrijf geen "
            "nieuwe dossieronderdelen buiten de correspondentielijst."
        ),
        model=MODEL_NAAM,
        output_type=correspondentiemodel,
    )

    print("Stap 1/6: globale dossierblauwdruk genereren...")
    blauwdruk_resultaat = await Runner.run(
        blauwdruk_agent,
        f"""
PATIËNTCONFIGURATIE:
{patient_prompt}

Ontwerp nu de globale blauwdruk voor het volledige dossier. Neem iedere
ingestelde episode precies één keer op en behoud de opgegeven volgorde en
episodenaam. Verdeel het beoogde klinische beloop over de volledige ingestelde
dossierperiode. Schrijf nog geen afzonderlijke contacten uit.
""".strip(),
    )
    blauwdruk = blauwdruk_resultaat.final_output
    if blauwdruk is None:
        raise RuntimeError(
            "De architect-agent leverde geen gestructureerde blauwdruk op."
        )

    print("Stap 2/6: volledig contactplan genereren...")
    contactplan_resultaat = await Runner.run(
        contactplanner_agent,
        f"""
PATIËNTCONFIGURATIE:
{patient_prompt}

GLOBALE DOSSIERBLAUWDRUK:
{blauwdruk.model_dump_json(indent=2)}

Maak één chronologisch contactplan voor het volledige dossier. Maak exact het
ingestelde totale aantal deelcontacten en gebruik de contact-ID's C001, C002,
enzovoort zonder nummers over te slaan. Gebruik bij handmatig ingestelde
contactaantallen exact het opgegeven aantal per episode. Koppel ieder contact
aan precies één ingestelde episode. Vermeld bij ieder contact welke aanvullende
onderdelen, zoals medicatie, laboratorium, microbiologie of correspondentie,
later door de schrijver moeten worden uitgewerkt.

Volg bij het plannen het tijdsverloop van onderzoek en uitslagen uit de
algemene instructie:
- Plan bij laboratoriumonderzoek of een kweek naar aanleiding van een klacht
  aparte contacten: het consult met de aanvraag, enkele dagen later een
  administratief contact (zorgverlener Huisarts) waarin de uitslag binnenkomt,
  en daarna een consult of telefonisch contact waarin de uitslag met de
  patiënt wordt besproken en zo nodig behandeling start.
- Sneltesten in de praktijk (bijvoorbeeld een CRP-sneltest, vingerprikglucose,
  urinestick of ECG in de praktijk) hebben direct een uitslag in hetzelfde
  consult. Een CRP via het laboratorium komt later binnen.
- Plan periodieke controles van alle chronische aandoeningen van de patiënt op
  dezelfde dag, meestal bij de POH-S, als meerdere deelcontacten op die datum
  (één per gecontroleerde aandoening, elk gekoppeld aan de eigen episode).
  Verspreid chronische controles niet over verschillende weken of maanden. Dit
  geldt voor de driemaandelijkse controle en voor de jaarcontrole, en ook voor
  een controle die een specialist adviseert, zoals de jaarlijkse controle bij
  atriumfibrilleren. Het laboratoriumonderzoek voor zo'n controle wordt vooraf in één keer geprikt;
  de uitslagen komen enkele dagen tot een week vóór de controle binnen in een
  administratief contact (zorgverlener Huisarts), met per episode een eigen
  notitie. Bij de controle zelf worden de uitslagen besproken, maar staan ze
  niet opnieuw in de O.
- Plan na een vervolgafspraak met een termijn een contact rond die termijn,
  tenzij de dossierperiode eerder eindigt.
Al deze contacten tellen mee in het totale aantal deelcontacten.

Leg in 'geplande_uitslagen' per contact iedere laboratoriumuitslag vast die bij
dat contact voor het eerst in de O wordt vastgelegd, met bepaling, waarde en
eenheid volgens de LESA-tabel in de patiëntconfiguratie. Dat is het
administratieve contact waarin de uitslag binnenkomt (ook bij lab dat vooraf
voor een chronische controle is geprikt), of het consult met een sneltest.
Laat 'geplande_uitslagen' ook leeg bij de chronische controle zelf. Laat 'geplande_uitslagen' leeg bij het consult waarin het onderzoek
wordt aangevraagd. Laat de waarden over de jaren logisch verlopen volgens het
beloop in de blauwdruk (bijvoorbeeld een geleidelijk oplopend HbA1c of dalende
eGFR) en laat medicatiebeslissingen in het plan passen bij die waarden. Deze
lijst is de enige bron voor labwaarden: de SOEP-schrijver en de
laboratoriumagent nemen deze waarden letterlijk over.
""".strip(),
    )
    contactplan = contactplan_resultaat.final_output
    if contactplan is None:
        raise RuntimeError(
            "De planner-agent leverde geen gestructureerd contactplan op."
        )

    print("Stap 3/6: patiëntachtergrond, episodelijst en SOEP genereren...")
    kerndossier_resultaat = await Runner.run(
        soep_agent,
        f"""
PATIËNTCONFIGURATIE:
{patient_prompt}

GLOBALE DOSSIERBLAUWDRUK:
{blauwdruk.model_dump_json(indent=2)}

VOLLEDIG CONTACTPLAN:
{contactplan.model_dump_json(indent=2)}

Genereer de patiëntachtergrond, de volledige episodelijst en alle SOEP-notities.
Neem ieder gepland contact precies één keer over met dezelfde contact-ID, datum,
zorgverlener, contactvorm en episode. Schrijf per contact één SOEP-notitie die
alleen over de eigen episode gaat; gegevens van een andere aandoening horen in
de notitie van die episode op dezelfde datum. Noem medicatie bij naam. Volg
voor lengte en inhoud de algemene instructie: de meest uitgebreide anamnese
en gericht lichamelijk onderzoek bij het eerste contact voor een nieuwe klacht,
een langere S bij vervolgconsulten over een klacht, gerichte en niet
uitgebreide notities bij periodieke controles van chronische aandoeningen, korte
telefonische contacten en wisselende lengtes, metingen altijd als waarde met
eenheid, alleen concrete klachten in de S met een hulpvraag bij contact met de
patiënt (bij een periodieke controle alleen als de patiënt zelf een vraag
inbrengt), alleen
objectiveerbare bevindingen in de O en bij controles altijd wanneer en bij
wie. Noteer
in de E alleen de (werk)diagnose, zonder beoordeling en zonder ICPC-code; bij
onzekerheid 'Klinisch beeld passend bij ...' met 'DD: ..., ...'. Schrijf psychische consulten uitgebreider met
gezinssituatie, werk en steun uit de omgeving. Noteer bij een
medicatiewijziging tijdens een contact bij de POH-S of doktersassistente het
overleg met de huisarts. Vul bij een postverwerkingscontact alleen
postverwerking_traject_id, postverwerking_briefdatum en p, en laat s, o en e
leeg; laat de postverwerkingsvelden bij alle andere contacten leeg. Laat de S leeg bij een administratief contact waarin alleen een
uitslag binnenkomt, en laat de O leeg als er geen onderzoek of meting was.
Vermeld geplande medicatie, diagnostiek, verwijzingen en follow-up in de
passende SOEP-onderdelen, maar geef nog geen afzonderlijke tabellen of brieven
terug.

Laboratoriumwaarden: noem in een O alleen uitslagen uit 'geplande_uitslagen'
van dat contact, met exact dezelfde waarde en eenheid. Verzin geen andere
labwaarden en beschrijf geen laboratoriumuitslag, ook niet kwalitatief (zoals
'nierfunctie stabiel' of 'LDL binnen streefwaarde'), als die niet in
'geplande_uitslagen' van dat contact staat. Noem in het consult waarin
laboratoriumonderzoek wordt aangevraagd alleen de aanvraag in de P, nog geen
uitslag. In een later contact waarin de uitslag met de patiënt wordt besproken,
herhaal je de volledige aanvraag niet.
""".strip(),
    )
    kerndossier = kerndossier_resultaat.final_output
    if kerndossier is None:
        raise RuntimeError(
            "De SOEP-agent leverde geen gestructureerd kerndossier op."
        )

    print("Stap 4/6: laboratorium, microbiologie en vitale parameters genereren...")
    diagnostiek_resultaat = await Runner.run(
        diagnostiek_agent,
        f"""
PATIËNTCONFIGURATIE:
{patient_prompt}

GLOBALE DOSSIERBLAUWDRUK:
{blauwdruk.model_dump_json(indent=2)}

VOLLEDIG CONTACTPLAN:
{contactplan.model_dump_json(indent=2)}

PATIËNTACHTERGROND, EPISODELIJST EN SOEP-NOTITIES:
{kerndossier.model_dump_json(indent=2)}

Genereer uitsluitend de laboratorium- en microbiologieregistraties van de
huisartsenpraktijk; laboratoriumonderzoek van het ziekenhuis staat alleen in de
brieven en hoort niet in deze tabel. Volg exact
de ingestelde modi Automatisch of Zelf invoeren en gebruik voor de
laboratoriumuitslagen de LESA-referentiewaarden uit de patiëntconfiguratie
(naam, eenheid en referentiewaarde letterlijk; afwijking ten opzichte van die
referentie). Neem iedere uitslag uit 'geplande_uitslagen' in het contactplan
exact over (bepaling, waarde en eenheid) als laboratoriumregel, met de datum van
het contact waarin de uitslag voor het eerst in de O staat. Die datum ligt bij
onderzoek naar aanleiding van een klacht enkele dagen na het consult met de
aanvraag, en bij lab voor een chronische controle enkele dagen tot een week
vóór de controle. Geef ook een microbiologische uitslag de datum van het contact waarin
die uitslag binnenkomt, en als afnamedatum de datum van het consult waarin het
materiaal is afgenomen. Maak bij een positieve kweek een antibiogram volgens
de vaste panels in de algemene instructie. Je mag binnen dezelfde aanvraag passende normale
nevenbepalingen toevoegen, maar geef een geplande bepaling nooit een andere
waarde. Neem alleen onderzoeken op die in het contactplan of de SOEP-notities
zijn aangevraagd of beschreven.
Laat datums, episodes, waarden en afwijkingen aansluiten op het
klinische verloop.

Neem daarnaast in het overzicht vitale parameters iedere vitale parameter op die
in een O-regel van de SOEP-notities is gemeten, met hetzelfde contact-ID, dezelfde
datum, dezelfde episode en exact dezelfde waarde als in die O-regel. Voeg geen
metingen toe die niet in een O-regel staan. Registreer bloeddruk als één regel
met de waarde systolisch/diastolisch, bijvoorbeeld 120/80. Schrijf geen aanvullende SOEP-notities en verander
de reeds gegenereerde tekst niet.
""".strip(),
    )
    diagnostiek = diagnostiek_resultaat.final_output
    if diagnostiek is None:
        raise RuntimeError(
            "De diagnostiekagent leverde geen gestructureerde uitvoer op."
        )

    print("Stap 5/6: medicatie en allergieën genereren...")
    medicatie_resultaat = await Runner.run(
        medicatie_agent,
        f"""
PATIËNTCONFIGURATIE:
{patient_prompt}

GLOBALE DOSSIERBLAUWDRUK:
{blauwdruk.model_dump_json(indent=2)}

VOLLEDIG CONTACTPLAN:
{contactplan.model_dump_json(indent=2)}

PATIËNTACHTERGROND, EPISODELIJST EN SOEP-NOTITIES:
{kerndossier.model_dump_json(indent=2)}

LABORATORIUM EN MICROBIOLOGIE:
{diagnostiek.model_dump_json(indent=2)}

Genereer uitsluitend de medicatie- en allergielijsten. Neem iedere start,
wijziging, stop en eenmalige behandeling uit de SOEP-notities herkenbaar in de
medicatielijst op. Voeg geen medicatie toe die nergens in de SOEP-notities is
onderbouwd. Volg exact de ingestelde allergiemodus en laat de medicatie niet
conflicteren met een geregistreerde allergie. Neem ook medicatie op die in een
brief is gestart, voor zover die in het dossier is overgenomen.

Indicatie: geef bij iedere medicatieregel de reden die gold op de startdatum van
die regel. Noem geen aandoening die pas na die datum in de episodelijst begint.

Aansluiting: laat opeenvolgende regels van hetzelfde middel op elkaar aansluiten.
Bij een dosiswijziging start de nieuwe regel op de datum van de notitie of brief
waarin de wijziging staat, en eindigt de vorige regel de dag ervoor. Na een tijdelijke dosisverhoging start de vorige dosering weer op de dag na de
einddatum van de tijdelijke regel, tenzij in het journaal een onderbreking is
beschreven. Stop een middel alleen als die stop in een P-regel of brief staat.
Verander geen eerder gegenereerde dossiertekst.
""".strip(),
    )
    medicatie_en_allergieen = medicatie_resultaat.final_output
    if medicatie_en_allergieen is None:
        raise RuntimeError(
            "De medicatieagent leverde geen gestructureerde uitvoer op."
        )

    print("Stap 6/6: medische correspondentie genereren...")
    correspondentie_resultaat = await Runner.run(
        correspondentie_agent,
        f"""
PATIËNTCONFIGURATIE:
{patient_prompt}

GLOBALE DOSSIERBLAUWDRUK:
{blauwdruk.model_dump_json(indent=2)}

VOLLEDIG CONTACTPLAN:
{contactplan.model_dump_json(indent=2)}

PATIËNTACHTERGROND, EPISODELIJST EN SOEP-NOTITIES:
{kerndossier.model_dump_json(indent=2)}

LABORATORIUM EN MICROBIOLOGIE:
{diagnostiek.model_dump_json(indent=2)}

MEDICATIE EN ALLERGIEËN:
{medicatie_en_allergieen.model_dump_json(indent=2)}

Genereer uitsluitend de volledige medische correspondentie die in het
contactplan en de SOEP-notities is voorzien. Laat verwijsbrieven,
specialistenbrieven, SEH-brieven en ontslagbrieven inhoudelijk aansluiten op de
klachten, bevindingen, uitslagen en medicatie die op de briefdatum bekend zijn.
Maak bij een regulier verwijstraject een verwijsbrief en een latere
specialistenbrief (lang na het eerste polikliniekbezoek, korter na een
vervolgbezoek) met hetzelfde traject-ID. Maak bij een SEH-presentatie een
SEH-brief zonder verwijsbrief en bij een opname daarna een ontslagbrief met
hetzelfde traject-ID, met verwijzing naar de SEH-brief, medicatie bij ontslag
en reanimatiebeleid. Volg de opbouw en lengte uit de algemene instructie.
Maak voor ieder postverwerkingscontact een brief met exact het traject-ID en
de briefdatum uit dat contact, die inhoudelijk aansluit op het beleid in dat
contact: dezelfde diagnose, medicatiewijzigingen en adviezen. Geef
in een brief geen adviezen aan de huisarts die niet in een postverwerkingscontact
zijn verwerkt. Verander geen eerder gegenereerd dossieronderdeel.
""".strip(),
    )
    correspondentie = correspondentie_resultaat.final_output
    if correspondentie is None:
        raise RuntimeError(
            "De correspondentieagent leverde geen gestructureerde uitvoer op."
        )

    # Python voegt uitsluitend de gestructureerde dossieronderdelen samen. Er
    # vindt hierbij geen kwaliteitscontrole, correctie of regeneratie plaats.
    dossier = dossiermodel(
        patient_achtergrond=kerndossier.patient_achtergrond.model_dump(),
        episodelijst=[
            regel.model_dump() for regel in kerndossier.episodelijst
        ],
        contacten=[contact.model_dump() for contact in kerndossier.contacten],
        medicatie=[
            regel.model_dump() for regel in medicatie_en_allergieen.medicatie
        ],
        correspondentie=[
            brief.model_dump() for brief in correspondentie.correspondentie
        ],
        allergieen=[
            regel.model_dump() for regel in medicatie_en_allergieen.allergieen
        ],
        microbiologie=[
            regel.model_dump() for regel in diagnostiek.microbiologie
        ],
        laboratorium=[
            regel.model_dump() for regel in diagnostiek.laboratorium
        ],
        vitale_parameters=[
            regel.model_dump() for regel in diagnostiek.vitale_parameters
        ],
    )

    # Zet de referentiewaarden deterministisch op de LESA-waarden (opzoekstap,
    # zelfde als in de one-shotprocedure). Waarde, eenheid en afwijking worden
    # niet aangepast; afwijkingen van de LESA worden alleen gemeld.
    _, dossier_einddatum = bepaal_dossierperiode(instellingen.aantal_jaren)
    geboortedatum = bepaal_fictieve_geboortedatum(
        instellingen.patient_id, instellingen.leeftijd, dossier_einddatum
    )
    lesa_waarschuwingen = pas_lesa_referenties_toe(
        dossier, lesa_catalogus, instellingen, geboortedatum
    )
    if lesa_waarschuwingen:
        print("Let op, laboratorium wijkt af van de LESA-catalogus:")
        for waarschuwing in lesa_waarschuwingen:
            print(f"  - {waarschuwing}")

    microbiologie_waarschuwingen = controleer_microbiologie(dossier)
    if microbiologie_waarschuwingen:
        print("Let op, controleer de microbiologie:")
        for waarschuwing in microbiologie_waarschuwingen:
            print(f"  - {waarschuwing}")

    # Daarna wordt de uitvoer zonder verdere kwaliteitscontrole geëxporteerd.
    tijdstip = datetime.now().strftime("%Y%m%d_%H%M%S")
    patient_id = veilige_bestandsnaam(instellingen.patient_id)
    uitvoerpad = Path(__file__).with_name(
        f"synthetisch_epd_{patient_id}_{tijdstip}_meerdere_agents.xlsx"
    )
    dossier_naar_excel(dossier, instellingen, uitvoerpad)
    print(f"Klaar: {uitvoerpad.resolve()}")
    print(
        "De uitvoer is zonder reviewer-agents, herstelrondes of automatische "
        "Pythoncontroles geëxporteerd (alleen de LESA-referentiewaarden zijn "
        "door Python opgezocht en ingevuld)."
    )


def main() -> None:
    asyncio.run(main_async())


if __name__ == "__main__":
    main()
