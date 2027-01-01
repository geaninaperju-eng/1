#!/usr/bin/env python3
"""Dosare de ofertă BILZI STEEL PROFILE S.R.L. – licitații acoperișuri (02.10.2026).

Model: dosarul „Lucrări acoperiș hala producție S.D.F. Onești” (ADV1550112), depus pe 01.10.2026.
Ieșire: output/*.docx și output/*.xlsx

Datele din anunț și din caietul de sarcini (nr. anunț, CPV, oră, durată, garanție, articolele și
cantitățile F3) sunt completate; prețurile și ce rămâne de verificat sunt evidențiate cu galben.
"""
import re
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill, Font
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "output"
BLANK = "____________"

FIRMA = {
    "denumire": "BILZI STEEL PROFILE S.R.L.",
    "cui": "39666285",
    "rc": "J10/757/2018",
    "sediu": "Municipiul Buzău, Șoseaua Nordului nr. 9C, județul Buzău",
    "admin": "Șerban Marius",
    "tel": "0761 144 238",
    "email": "marius807@yahoo.com",
}

# Experiență similară dovedibilă (vezi „Experiență similară BILZI STEEL PROFILE – praguri”)
EXPERIENTA = [
    ("Reabilitare și înlocuire acoperiș cămin cultural, sat Lilieci",
     "Comuna Sinești, jud. Ialomița", "nr. 2309 / 23.05.2024", "80.000,00",
     "23.05.2024 – 03.06.2024", "PV de recepție nr. 2455 / 03.06.2024"),
    ("Reparație acoperiș clădire publică Post Poliție Alexeni",
     "UAT Comuna Alexeni, jud. Ialomița", "nr. 2005 / 05.03.2024", "42.454,94",
     "05.03.2024 – 04.04.2024", "PV de recepție nr. 2453 / 04.04.2024"),
]


def B(text):
    return (text, {"b": True})


def Y(text):
    """Text propus, de verificat – evidențiat cu galben."""
    return (text, {"y": True})


LICITATII = {
    "dofteana": {
        "fisier": "Parc_Dofteana",
        "titlu": "Înlocuire acoperiș clădire Parc Dofteana – DSBC 2026 II",
        "autoritate": "REGIA NAȚIONALĂ A PĂDURILOR – ROMSILVA prin DIRECȚIA SILVICĂ BACĂU",
        "autoritate_scurt": "Direcția Silvică Bacău",
        "email_depunere": "anunturi.seap@bacau.rosilva.ro",
        "nr_anunt": "ADV1549806",
        "data_anunt": "01.10.2026",
        "termen": "07.10.2026",
        "ora": "10:00",
        "cpv": "45261910-6 – Reparare de acoperișuri",
        "valoare": 252389.69,
        "amplasament": "Clădirea Parc Dofteana, Ocolul Silvic Tg. Ocna, localitatea Dofteana, județul Bacău",
        "procedura": "cumpărare directă",
        "durata": "60 (șaizeci) de zile calendaristice de la ordinul de începere (2 luni, conform caietului de "
                  "sarcini și art. 5.1 din contract), dar nu mai târziu de 31.12.2026",
        "garantie": "24",
        "catalog": True,
        "decizie": "Pădureanu Leonard – Director, Bitir Ioan – Director Tehnic, Tabacaru Ion – Director Economic",
        "experienta": False,
        "acces": False,
        "vizita": False,
        "lucrari": [
            "demontarea învelitorii existente din țiglă ceramică, cu recuperarea materialului, a sistemului pluvial, a "
            "instalației de paratrăsnet, a șorțurilor, capacelor și tubulaturii ceramice a coșurilor, a lambriului de la "
            "intradosul streașinii și a elementelor din lemn degradate (astereală, șipci, contrașipci, pazii), precum și "
            "a firidei electrice în vederea repoziționării;",
            "reparații locale la căpriori și grinzi prin eclisare și completare de secțiune, reparații și consolidări "
            "locale la lucarne, terasă și elementele decorative din lemn;",
            "curățarea vopselei vechi de pe elementele din lemn prin sablare laser, chituire, tratament de profunzime, "
            "impregnare și vopsire cu lazură opacă microporoasă în 2 straturi;",
            "înlocuirea generală a asterelei din scândură de rășinoase de 25 mm, montarea șipcilor 50×50 mm și a "
            "contrașipcilor 30×50 mm, tratate fungicid/insecticid;",
            "montarea foliei anticondens de minimum 120 g/mp și a învelitorii noi din țiglă ceramică Creaton "
            "Melodie/Balance, roșu cupru angobat (sau echivalent), cu accesoriile de fixare, conform NP 069-2014;",
            "coamă ventilată din țiglă ceramică, dolii, șorțuri de streașină, de fronton și de racord la perete (lucarne) "
            "din tablă prevopsită de 0,50 mm și opritori de zăpadă;",
            "lambriu și pazii din lemn de larice termotratat clasa A la intradosul streașinii, prinse cu șuruburi inox;",
            "refacerea instalației de paratrăsnet (I 7-2011, SR EN 62305), cu buletin PRAM, și repoziționarea firidei "
            "electrice, de către electrician autorizat ANRE;",
            "sistem pluvial din tablă prevopsită: jgheab 125 mm, burlan Ø90 mm, colțuri, racorduri, prelungitoare, coturi, "
            "coliere și descărcare liberă la sol;",
            "coșuri de fum (4 buc., cca. 31,90 mp): reparații cu cărămidă plină și mortar CT29, refacerea rosturilor, "
            "hidrofobizare, tubulatură inox AISI 304 Ø180 mm, coronamente și șorțuri de coș din tablă prevopsită;",
            "transportul și manipularea materialelor pe șantier și evacuarea deșeurilor din demontări, colectate selectiv "
            "(OUG 92/2021, HG 856/2002).",
        ],
        "etape": [
            "Etapa 1 – Predarea amplasamentului, constatarea stării elementelor existente, mostre și fișe tehnice pentru "
            "țiglă, accesorii și tinichigerie, supuse aprobării beneficiarului înainte de montaj.",
            "Etapa 2 – Demontări pe tronsoane: învelitoare cu recuperarea țiglei, sistem pluvial, paratrăsnet, șorțuri și "
            "tubulatură coșuri, lambriu, elemente din lemn degradate, firida electrică.",
            "Etapa 3 – Verificarea structurii din lemn după decopertare; reparații prin eclisare, consolidări la lucarne și "
            "terasă (orice situație neprevăzută se comunică beneficiarului înainte de intervenție).",
            "Etapa 4 – Sablare laser, chituire, tratament și vopsire a elementelor din lemn păstrate.",
            "Etapa 5 – Astereală nouă, folie anticondens, șipci și contrașipci, țiglă ceramică, coamă ventilată.",
            "Etapa 6 – Tinichigerie (dolii, șorțuri de streașină, fronton și racord), opritori de zăpadă.",
            "Etapa 7 – Coșuri de fum: reparații zidărie, rosturi, hidrofobizare, tubulatură inox, coronamente și șorțuri.",
            "Etapa 8 – Lambriu și pazii din larice termotratat; sistem pluvial.",
            "Etapa 9 – Paratrăsnet și firida electrică; măsurători PRAM; curățenie, evacuarea deșeurilor, recepție.",
        ],
        "materiale": [
            "țiglă ceramică ", Y("Creaton Melodie/Balance, roșu cupru angobat (sau echivalent)"),
            ", cu piese speciale, coamă, capete de coamă și bandă de coamă ventilată din aceeași gamă; folie anticondens "
            "minimum 120 g/mp; tablă prevopsită de minimum 0,50 mm, finisaj mat, pentru dolii, șorțuri și coronamente; "
            "sistem pluvial din tablă prevopsită (jgheab 125 mm, burlan Ø90 mm); cherestea de rășinoase uscată tehnic și "
            "tratată; lambriu și pazii din larice termotratat clasa A; tubulatură inox AISI 304 Ø180 mm; conductor OL-Zn Ø8 mm "
            "pentru paratrăsnet.",
        ],
        "f3": [
            ("02 Demontări", [
                ("DEM001", "Demontare învelitoare țiglă ceramică existentă, cu recuperarea materialului", "mp", 600),
                ("DEM002", "Demontare sistem pluvial existent (jgheaburi, burlane, cârlige, brățări)", "ml", 175.82),
                ("DEM003", "Demontare instalație paratrăsnet existentă inclusiv console și elemente de fixare", "LS", 1),
                ("DEM004", "Demontare șorțuri, capace și elemente metalice aferente coșurilor de fum", "buc", 4),
                ("DEM005", "Demontare tubulatură ceramică existentă coș fum", "ml", 40),
                ("DEM006", "Demontare lambriu intrados streașină existent", "mp", 155),
                ("DEM007", "Demontare elemente lemn degradate (astereală, șipci, contrașipci, pazii)", "mp", 600),
                ("DEM008", "Demontare firidă electrică și elemente suport existente pentru repoziționare", "buc", 1),
                ("DEM09", "Transportul manual al materialelor, în spații libere și neaccidentate, prin purtat direct pe "
                          "primii 10 m distanță orizontală, cu încărcătura de cel mult 50 kg, la o distanță de cel mult 60 m",
                 "t", 19),
            ]),
            ("03 Reparații suport lemn", [
                ("REP001", "Reparații locale căpriori și grinzi lemn existente prin eclisare și completare secțiune în pod",
                 "mc", 1),
                ("REP002", "Reparații locale lucarne, terasă existentă, elemente decor lemn (include și consolidări "
                           "structură de lemn)", "buc", 4),
                ("REP003", "Curățare strat vechi de vopsea de pe elemente lemn prin sablare laser", "ora", 200),
                ("REP004", "Chituire, tratament de profunzime, impregnare și vopsire lemn exterior vechi după curățare laser",
                 "mp", 50),
            ]),
            ("04 Înlocuire învelitoare", [
                ("ACS001", "Înlocuire generală astereală existentă din scândură rășinoase de 25 mm", "mp", 600),
                ("ACS002", "Montaj șipci 50×50 mm și contrașipci rășinoase 30×50 mm", "mp", 600),
                ("ACS004", "Montaj folie anticondens 120 g/mp", "mp", 600),
                ("ACS005", "Montaj țiglă ceramică inclusiv accesorii de fixare", "mp", 600),
                ("ACS006", "Montaj coamă ventilată din țiglă ceramică", "ml", 92.18),
                ("ACS007", "Montaj dolie din tablă prevopsită", "ml", 26.63),
                ("ACS008", "Montaj șorț streașină din tablă prevopsită", "ml", 110),
                ("ACS009", "Montaj șorț fronton din tablă prevopsită", "ml", 9.80),
                ("ACS010", "Montaj opritori de zăpadă pentru țigla ceramică", "ml", 70),
                ("ACS012", "Montaj șorț de racord la perete (lucarne)", "ml", 25.40),
            ]),
            ("05 Montaj intrados streașină, pazii din lemn", [
                ("ACS001", "Montaj lambriu lemn – larice termotratat, clasa A", "mp", 155),
                ("ACS003", "Montaj pazie lemn – larice termotratat, clasa A", "ml", 105),
            ]),
            ("06 Lucrări la instalații electrice și de protecție la trăsnet", [
                ("ACS012", "Refacere instalație paratrăsnet acoperiș", "LS", 1),
                ("ACS013", "Repoziționare firidă electrică și adaptare suport", "buc", 1),
            ]),
            ("07 Tinichigerie și pluvial", [
                ("TIN001", "Montaj jgheab 125 mm RAL 8019", "ml", 116.01),
                ("TIN002", "Montaj burlan 90 mm / 3 m", "ml", 60),
                ("TIN003", "Montaj colț exterior jgheab 90 grade 125", "buc", 5),
                ("TIN004", "Montaj racord jgheab-burlan 125/90", "buc", 12),
                ("TIN005", "Montaj prelungitor intermediar burlan 90 (lungime produs 1 m / 1,2 m)", "buc", 12),
                ("TIN006", "Montaj coturi burlan 60 grade", "buc", 24),
                ("TIN007", "Montaj cot evacuare burlan", "buc", 12),
                ("TIN008", "Montaj coliere burlan 90", "buc", 24),
                ("TIN009", "Descărcare ape pluviale liber la sol", "buc", 12),
            ]),
            ("08 Coșuri de fum", [
                ("COS000", "Reparații și curățare exterioară coșuri de fum existente", "mp", 31.90),
                ("COS001", "Conservare finisaj original coș fum, refacere rosturi și hidrofobizare", "mp", 31.90),
                ("COS002", "Montaj tubulatură coș fum inox", "buc", 4),
                ("COS003", "Confecționare coronament coș din tablă 0,50 mm RAL 7016, ieșire 40 cm față de coș", "buc", 4),
                ("COS004", "Montaj șorțuri coș – set complet față, laterale, spate", "buc", 4),
            ]),
        ],
        "note_f3": "Sursa: F3 din documentația de atribuire (Deviz nr. 8076/1/22.07.2026, devizele 02–08). F3-ul "
                   "original are și resursele pe fiecare articol (material, manoperă, utilaj, transport); C6–C9 se "
                   "completează din aceleași liste. Culorile din F3 (jgheab RAL 8019, șorț streașină RAL 8017, "
                   "coronament RAL 7016) diferă de caietul de sarcini (roșu cupru) – de clarificat.",
    },
    "c4": {
        "fisier": "Cazarma_3589_Pav_C4",
        "titlu": "Lucrări de reparații acoperiș pav. C4, cazarma 3589 București",
        "autoritate": "INSTITUTUL NAȚIONAL DE CERCETARE-DEZVOLTARE MEDICO-MILITARĂ „CANTACUZINO”",
        "autoritate_scurt": "INCDMM „Cantacuzino”",
        "email_depunere": "office.cantacuzino@mapn.ro",
        "nr_anunt": "ADV1550471",
        "data_anunt": "30.09.2026",
        "termen": "05.10.2026",
        "ora": "14:00",
        "cpv": "45453000-7 – Lucrări de reparații generale și de renovare",
        "valoare": 77677.10,
        "amplasament": "Pavilionul C4 din cazarma 3589, INCDMM „Cantacuzino”, Splaiul Independenței nr. 103, sector 5, "
                       "București",
        "procedura": "cumpărare directă",
        "durata": "45 (patruzeci și cinci) de zile calendaristice de la data emiterii ordinului de începere",
        "garantie": "36",
        "catalog": True,
        "decizie": Y("de completat – anunțul nu le nominalizează; documentația este aprobată de Col. medic "
                     "Conf. Univ. Dr. Cătălin-Gabriel Smarandache (comandant) și avizată de Col. Mihai-Andrei "
                     "Părăușanu (director administrativ) – cereți lista la bap@cantacuzino.ro"),
        "experienta": True,
        "acces": True,
        "vizita": True,
        "lucrari": [
            "desfacerea învelitorii din olane / țigle solzi sau profilate pe șipci, inclusiv desfacerea șipcilor doliilor "
            "(480 mp), cu sortarea materialelor recuperabile;",
            "refacerea învelitorii din țiglă solzi sau olane pe șipci de lemn noi, tratate, cu coame, inclusiv doliile, "
            "paziile și șorțurile (480 mp): se refolosesc țiglele recuperate în stare bună, iar cele sparte sau degradate se "
            "înlocuiesc cu țiglă nouă compatibilă ca model și culoare (ofertat: cca. 15% din suprafață, adică cca. 2.600 "
            "buc.; procentul se confirmă la vizită), cu verificarea și înlocuirea foliei anticondens unde este cazul;",
            "reparații la învelitoarea din țigle profilate, cu țigle și coame în mortar de ciment, la acoperiș fără "
            "astereală (65 mp);",
            "jgheaburi din tablă zincată 0,5 mm, semirotunde D=12,5 cm, executate pe șantier, cu colțuri, capace și ștuț "
            "de racord (70 m);",
            "panouri parazăpezi din metal cu ancore prinse în căpriori (70 buc.);",
            "etanșarea / fixarea protecțiilor din tablă la îmbinări cu inele din bandă de aluminiu 1×20 mm (60 m);",
            "plasă metalică de protecție pe cadru de oțel, cu ușă din plasă (64 mp);",
            "manipularea materialelor cu macaraua (35 t) și schelă metalică de susținere 3–6 m la parter (64 mp);",
            "gestionarea deșeurilor rezultate (depozitare, sortare și evacuare).",
        ],
        "etape": [
            "Etapa 1 – Vizita la amplasament (obligatorie înainte de ofertare), predarea amplasamentului, aprobarea listei "
            "nominale de acces în cazarmă.",
            "Etapa 2 – Montarea schelei, a sistemelor de siguranță și a jgheaburilor de evacuare a molozului.",
            "Etapa 3 – Desfacerea tinichigeriei și a învelitorii, de la coamă spre streașină, pe fâșii; sortarea țiglelor "
            "recuperabile; coborârea molozului în siguranță (fără aruncare de pe acoperiș).",
            "Etapa 4 – Verificarea și repararea foliei anticondens, șipci noi, montarea țiglelor de la streașină spre coamă, "
            "cu fixare mecanică perimetrală; dolii din tablă zincată de minimum 0,5 mm.",
            "Etapa 5 – Reparațiile la zona fără astereală: înlocuirea țiglelor profilate rupte, coame în mortar M100.",
            "Etapa 6 – Jgheaburi semirotunde D=12,5 cm cu pantă de 2–5 mm/m, cârlige la 60–80 cm, îmbinări cositorite.",
            "Etapa 7 – Parazăpezi pe rândul 2–3 de țigle, ancorate în căpriori; inele de etanșare din bandă Al.",
            "Etapa 8 – Plasa metalică de protecție pe cadru de oțel, cu ușă; curățenie, evacuarea deșeurilor, recepție.",
        ],
        "materiale": [
            "țiglă solzi / olane ", Y("compatibile cu învelitoarea existentă (model și culoare de stabilit la vizită)"),
            ", coame, folie anticondens, șipci de rășinoase tratate; tablă zincată la cald de 0,5 mm pentru jgheaburi și "
            "dolii, aliaj Staniu-Plumb LP30 pentru lipituri; parazăpezi din oțel galvanizat la cald; bandă de aluminiu "
            "1×20 mm; mortar de ciment-var M100; plasă metalică și profile din oțel pentru cadru.",
        ],
        "f3": [
            ("Pavilion C4 – antemăsurătoare (Anexa 1)", [
                ("RPCT26B1", "Desfacerea învelitorilor din olane, țigle solzi sau profilate pe șipci, incl. desfacerea "
                             "șipcilor doliilor", "mp", 480),
                ("RPCI01C", "Învelitori din țiglă solzi sau olane, coame așezate pe șipci de lemn, inclusiv doliile, "
                            "paziile, șorțurile", "mp", 480),
                ("RPCI05XB", "Reparații la învelitori de țigle profilate cu țigle și coame din mortar de ciment la "
                             "acoperiș fără astereală", "mp", 65),
                ("RCSI18A", "Jgheaburi tablă zincată 0,5 mm, semirotunde, D=12,5 cm, exec. pe șantier, incl. "
                            "colțuri/capace/ștuț racord", "m", 70),
                ("RPDE13A", "Montarea panourilor de parazăpezi din metal, cu ancore", "buc", 70),
                ("RPIZD31B", "Etanșarea sau fixarea protecțiilor din tablă la îmbinări sau a izolației cu inele din "
                             "bandă Al 1×20 mm", "m", 60),
                ("W1C11B1", "Plasă metalică de protecție pe cadru de oțel, ușă din plasă – montare", "mp", 64),
                ("TRB22E6B", "Manipulat materiale și elemente prefabricate cu macara turn, greutatea sarcinii la "
                             "fiecare transport = 0,5–1 t", "tonă", 35),
                ("CB41B1", "Susțineri din schelă metalică, sarcina 1000 daN/mp, cu înălțimea de 3–6 m, la parter",
                 "mp", 64),
            ]),
        ],
        "note_f3": "Sursa: Antemăsurătoarea pav. C4 (Anexa 1, întocmit ing. Iulia Păunescu) din documentația anunțului "
                   "ADV1550471. Specificațiile tehnice (Anexa 2) cer: termen de execuție 45 de zile calendaristice, "
                   "garanție 36 de luni, vizitarea obligatorie a amplasamentului.",
    },
}


# ---------------------------------------------------------------- licitații noi 12.11.2026
CFR_GL_DECIZIE = ("Marian Profir – Director; Cristian Calinov – Contabil Șef; Adrian Bocșan – Șef Divizie Exploatare "
                  "Tehnic; Marian Ilie – Consilier juridic; Nicoleta Iorga – Șef Serviciu O.T.D. și IT; Lucian Jacota – "
                  "Șef Serviciu Aprovizionare, Achiziții și Administrativ; Grigore Dan Ungureanu – Expert Achiziții "
                  "Publice; Stelian Băncilă – Economist Serviciul Aprovizionare, Achiziții și Administrativ")
CFR_CT_DECIZIE = ("Niculae Auraș Gavrilă – Director; Florentina Sima – Contabil Șef; Ionuț Popa – Șef Divizie Exploatare "
                  "Comercială și Marketing; Hristu Aurelian Tanef – Șef Serviciu AAA; Marinela Olteanu – Șef Serviciu OTD "
                  "și IT; Cristina Avisalon – Șef Serviciu Financiar; Violeta Mihaela Dragomir – Economist Serviciul AAA; "
                  "Paul Țânțar – Inginer Serviciul AAA; Valentin Roman – Inginer Serviciul OTD și IT; Mirela Georgescu – "
                  "Consilier Juridic; Florentina Țurcanu – Consilier Juridic")

LICITATII.update({
    "romeo": {
        "fisier": "ADV1556879_Cabana_Romeo",
        "titlu": "Înlocuire învelitoare acoperiș Cabana de vânătoare Romeo – DSBC2026",
        "autoritate": "REGIA NAȚIONALĂ A PĂDURILOR – ROMSILVA prin DIRECȚIA SILVICĂ BACĂU",
        "autoritate_scurt": "Direcția Silvică Bacău (O.S. Tg. Ocna)",
        "email_depunere": "anunturi.seap@bacau.rosilva.ro",
        "nr_anunt": "ADV1556879",
        "data_anunt": "10.11.2026",
        "termen": "16.11.2026",
        "ora": "08:00",
        "cpv": "45261910-6 – Reparare de acoperișuri",
        "valoare": 51539.86,
        "amplasament": "Cabana de vânătoare Romeo, fond forestier, Ocolul Silvic Tg. Ocna, județul Bacău (coordonate "
                       "Stereo 70 din caietul de sarcini; acces foarte greu – ultimii 7,5 km pe drum forestier)",
        "procedura": "cumpărare directă",
        "durata": "30 (treizeci) de zile calendaristice de la ordinul de începere, dar nu mai târziu de 31.12.2026",
        "garantie": "24",
        "catalog": True,
        "decizie": "Pădureanu Leonard – Director, Bitir Ioan – Director Tehnic, Tabacaru Ion – Director Economic",
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 190 km (Buzău – Focșani – Onești – Tg. Ocna) + 7,5 km drum forestier",
        "saptamani": 5,
        "durata_scurt": "30 zile calendaristice (5 săptămâni)",
        "lucrari": [
            "desfacerea învelitorii existente din șindrilă bituminoasă (256,50 mp), cu sortarea și evacuarea deșeurilor;",
            "astereală din OSB 10 mm în zonele degradate (50 mp);",
            "rigle din lemn de rășinoase tratate pe căpriori (256,50 mp) și folie anticondens (307,80 mp);",
            "învelitoare din țiglă metalică BILKA Balcanic mat 0,50 mm, maro închis RAL 8019 (256,50 mp), prinsă cu "
            "holzșuruburi cu garnitură EPDM;",
            "coame mari BILKA RAL 8019 cu bandă de coamă și capace (13,50 ml), dolii (13,50 ml), borduri de streașină "
            "(27 ml) și de fronton (38 ml), opritori de zăpadă (36 ml);",
            "sistem pluvial BILKA RAL 8019: jgheab semicircular D125 (13,50 m), burlane D90 (12 m), cârlige, racorduri, "
            "capace, coturi, coliere, prelungitoare;",
            "transportul materialelor până la cabană și evacuarea deșeurilor.",
        ],
        "etape": [
            "Etapa 1 – Predarea amplasamentului, transportul materialelor pe drumul forestier, organizarea de șantier.",
            "Etapa 2 – Desfacerea șindrilei bituminoase pe tronsoane, verificarea astereli și a căpriorilor.",
            "Etapa 3 – Înlocuirea astereli degradate cu OSB 10 mm, folie anticondens, rigle tratate.",
            "Etapa 4 – Montajul țiglei metalice de la streașină spre coamă, cu holzșuruburi cu garnitură EPDM.",
            "Etapa 5 – Coame, dolii, borduri, opritori de zăpadă; etanșări cu mastic.",
            "Etapa 6 – Sistem pluvial; curățenie, evacuarea deșeurilor, recepția la terminarea lucrărilor.",
        ],
        "materiale": [
            "țiglă metalică ", Y("BILKA Balcanic mat 0,50 mm RAL 8019 (ca în F3)"),
            ", coame, capace, dolii, borduri și opritori din aceeași gamă; folie anticondens; OSB 10 mm; rigle de "
            "rășinoase tratate; sistem pluvial BILKA D125/D90 RAL 8019; holzșuruburi cu garnitură EPDM; mastic.",
        ],
        "f3": [
            ("Deviz DMH937 – Înlocuire învelitoare acoperiș Cabana Romeo", [
                ("RPCT26D1", "Desfacerea învelitorilor din șindrilă bituminoasă – Tegola", "mp", 256.5),
                ("CE18A1", "asim – Astereală executată din OSB gr. = 10 mm", "mp", 50),
                ("3270480", "OSB 10 mm", "mp", 51.5),
                ("CE20A1", "Rigle din lemn de rășinoase așezate pe căpriori", "mp", 256.5),
                ("CE05A1", "Învelitori din tablă BILKA Balcanic mat 0,5 mm maro închis RAL 8019 – montaj", "mp", 256.5),
                ("3270481", "Țiglă metalică BILKA Balcanic mat (RAL 8019), 0,5 mm", "mp", 307.8),
                ("7299982", "Folie anticondens", "mp", 307.8),
                ("7299995", "Holzșurub", "buc", 2565),
                ("7299992", "Tablă plană", "buc", 2),
                ("7299996", "Opritor zăpadă", "ml", 36),
                ("CE08A%9", "asim – Montat coame pentru învelitori din tablă BILKA RAL 8019", "ml", 13.5),
                ("3270482", "Coamă mare BILKA maro închis mat (RAL 8019) 0,5 mm", "buc", 7),
                ("3270483", "Capac coamă BILKA maro mat (RAL 8019) 0,5 mm", "buc", 2),
                ("7299994", "Bandă pentru coamă", "buc", 3),
                ("CE08A%6", "asim – Montat bordură streașină", "ml", 27),
                ("7299997", "Bordură streașină", "ml", 27),
                ("CE08A%7", "asim – Montat bordură fronton BILKA RAL 8019", "ml", 38),
                ("3270468", "Bordură fronton BILKA maro închis mat (RAL 8019) 0,5 mm", "buc", 19),
                ("CE08A%8", "asim – Montat dolii pentru învelitori din tablă BILKA RAL 8019", "ml", 13.5),
                ("3270484", "Dolie BILKA maro închis mat (RAL 8019) 0,5 mm EN 10143", "buc", 7),
                ("7299993", "Mastic premium", "buc", 3),
                ("CE13A1", "asim – Montat jgheaburi din tablă BILKA RAL 8019", "m", 13.5),
                ("3270485", "Jgheab de scurgere metalic semicircular D 125 mm BILKA RAL 8019", "m", 14),
                ("7299989", "Cârlig jgheab", "buc", 19),
                ("7299987", "Elemente îmbinare jgheab", "buc", 4),
                ("7299986", "Racord jgheab/burlan", "buc", 3),
                ("3270487", "Capac jgheab BILKA 125 mm RAL 8019", "buc", 2),
                ("CE14A1", "asim – Montat burlane din tablă BILKA RAL 8019", "m", 12),
                ("3270486", "Burlan de scurgere metalic circular BILKA RAL 8019 D 90 mm", "m", 12),
                ("7299988", "Colier burlan", "buc", 9),
                ("7299984", "Prelungitor intermediar 1 m", "buc", 3),
                ("7299985", "Cot de 60 grade", "buc", 9),
                ("TRA02A40", "Transportul rutier al materialelor, semifabricatelor cu autocamionul pe dist. = 40 km",
                 "tonă", 10),
            ]),
        ],
        "note_f3": "Sursa: Formularul F3 – Deviz ofertă DMH937 (O.S. Tg. Ocna) din documentația anunțului ADV1556879, "
                   "33 de poziții, cu aceleași coduri și cantități. Caietul de sarcini: termen 30 de zile, garanție 24 "
                   "de luni, vizitarea amplasamentului recomandată (acces foarte greu).",
    },
    "loto": {
        "fisier": "ADV1556660_Loto_Bacau_terasa",
        "titlu": "Lucrări de reparații hidroizolație la terasa agenției 04-013 din cadrul SZ Galați – PLJ Bacău",
        "autoritate": "COMPANIA NAȚIONALĂ LOTERIA ROMÂNĂ S.A.",
        "autoritate_scurt": "C.N. Loteria Română S.A.",
        "email_depunere": "achizitii.publice@loto.ro",
        "nr_anunt": "ADV1556660",
        "data_anunt": "11.11.2026",
        "termen": "18.11.2026",
        "ora": "12:00",
        "cpv": "45261310-0 – Lucrări de hidroizolare",
        "valoare": 44235.18,
        "amplasament": "Agenția Loto 04-013, str. Logofăt Tăutu nr. 1C, Bacău",
        "procedura": "cumpărare directă",
        "durata": Y("15 (cincisprezece) zile calendaristice de la ordinul de începere"),
        "garantie": "36",
        "catalog": False,
        "decizie": Y("de completat – anunțul nu le nominalizează; cereți lista la achizitii.publice@loto.ro"),
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 180 km (Buzău – Focșani – Bacău)",
        "saptamani": 3,
        "durata_scurt": "15 zile calendaristice (3 săptămâni)",
        "lucrari": [
            "desfacerea straturilor friabile ale hidroizolației existente și a învelitorii aticurilor, pregătirea "
            "suprafeței (95 mp);",
            "reparații locale cu membrană bituminoasă V3 după desfacere (95 mp) și șapă de pantă pentru corecția "
            "pantelor spre gura de scurgere (95 mp);",
            "amorsă bituminoasă (95 mp), membrană P4 termosudată – strat 1 (95 mp) și membrană PA4,5 cu ardezie – "
            "strat 2 (95 mp), cu racordări la atice;",
            "gură de scurgere Ø90–110 mm (1 buc.) și căciuli de ventilație (2 buc.);",
            "glafuri din tablă la atice, cu profil picurător (24 ml);",
            "ridicarea materialelor pe terasă, evacuarea molozului și a deșeurilor (0,2 t).",
        ],
        "etape": [
            "Etapa 1 – Predarea amplasamentului; protejarea agenției (activitatea continuă).",
            "Etapa 2 – Desfacerea straturilor friabile și a glafurilor, curățarea suportului.",
            "Etapa 3 – Șapă de pantă, reparații locale cu V3, uscarea suportului.",
            "Etapa 4 – Amorsă, membrană P4, membrană PA4,5 cu ardezie, racordări la atice și guri.",
            "Etapa 5 – Gura de scurgere, căciulile de ventilație, glafurile de atic; proba de etanșeitate, recepție.",
        ],
        "materiale": [
            "membrane bituminoase termosudabile ", Y("V3, P4 și PA4,5 cu ardezie (Sika Festa/Ecobit sau echivalent)"),
            ", amorsă bituminoasă cu solvent; șapă de ciment pentru pante; gură de scurgere Ø110 cu manșon bituminos; "
            "căciuli de ventilație; tablă prevopsită 0,50 mm pentru glafuri cu picurător.",
        ],
        "f3": [
            ("Deviz estimativ – terasa agenției 04-013 Bacău", [
                ("1", "Desfacere straturi friabile – pregătire suprafață", "mp", 95),
                ("2", "Montare membrană bituminoasă V3 kg/mp – strat 1 reparații locale și completări după desfacere",
                 "mp", 95),
                ("3", "Turnare șapă de pantă – corecție pante", "mp", 95),
                ("4", "Aplicare amorsă bituminoasă", "mp", 95),
                ("5", "Montare membrană bituminoasă P4 kg/mp – strat 1", "mp", 95),
                ("6", "Montare membrană bituminoasă PA4,5 kg/mp – strat 2", "mp", 95),
                ("7", "Montare guri de scurgere diametru 90–110 mm", "buc", 1),
                ("8", "Montare căciulă ventilație 90–110 mm", "buc", 2),
                ("9", "Montare glafuri din tablă la atice (profil picurător)", "ml", 24),
                ("10", "Material mărunt", "buc", 1),
                ("11", "Ridicare materiale și accesorii pe acoperiș", "buc", 1),
                ("12", "Evacuare gunoi, moloz, deșeuri", "tone", 0.2),
            ]),
        ],
        "note_f3": "Sursa: „Deviz estimativ lucrare AG 04-013 – PLJ Bacău” din anunțul ADV1556660 (12 poziții, fără "
                   "prețuri). Vizionarea amplasamentului: zile lucrătoare 12–15, dl. Cosmin Năstac, 0750.622.503. "
                   "Achizitorul nu acordă avans; prețul este ferm.",
    },
    "cfr_galati": {
        "fisier": "SCN1181822_CFR_Galati_hidroizolatie",
        "titlu": "Reparație hidroizolație fostă clădire centrală termică Revizia Vagoane Galați",
        "autoritate": "SNTFC „CFR CĂLĂTORI” S.A. – Sucursala Regională de Transport Feroviar de Călători Galați",
        "autoritate_scurt": "S.R.T.F.C. Galați",
        "email_depunere": "depunere online în SEAP (procedura simplificată SCN1181822)",
        "nr_anunt": "SCN1181822",
        "data_anunt": "05.11.2026",
        "termen": "23.11.2026",
        "ora": "15:00",
        "cpv": "45261310-0 – Lucrări de hidroizolare",
        "valoare": 104904.00,
        "amplasament": "Revizia Vagoane Galați, str. Alexandru Davila nr. 1, Galați – fosta clădire a centralei "
                       "termice (terasă 459 mp, cu 114 panouri fotovoltaice de 455 W)",
        "procedura": "procedură simplificată (Legea nr. 99/2016)",
        "sectorial": True,
        "durata": "60 (șaizeci) de zile de la ordinul de începere (durata contractului: 5 luni)",
        "garantie": Y("36"),
        "catalog": False,
        "decizie": CFR_GL_DECIZIE,
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 130 km (Buzău – Brăila – Galați)",
        "saptamani": 9,
        "durata_scurt": "60 zile (9 săptămâni)",
        "lucrari": [
            "demontarea celor 114 panouri fotovoltaice de pe acoperiș, cu depozitarea lor în siguranță;",
            "decopertarea membranei afectate (459 mp), reparații cu mortar rapid (4 mp) și la golurile din tavan (2 mp);",
            "aplicarea amorsei bituminoase cu solvent (459 mp) și a hidroizolației din membrană termosudabilă cu ardezie "
            "(459 mp), cu racordări la atice și la gurile de scurgere;",
            "remontarea celor 114 panouri fotovoltaice, inclusiv setarea și conexiunea pentru funcționare (electrician "
            "autorizat ANRE);",
            "utilizarea macaralei (4 ore) și transportul deșeurilor la depozit autorizat (2,5 t).",
        ],
        "etape": [
            "Etapa 1 – Predarea amplasamentului; deconectarea sistemului fotovoltaic de către electrician autorizat.",
            "Etapa 2 – Demontarea și coborârea panourilor (macara), depozitare pe paleți, inventariere.",
            "Etapa 3 – Decopertarea membranei afectate, curățare, reparații cu mortar rapid și la tavan.",
            "Etapa 4 – Amorsă, membrană cu ardezie termosudată la peste +5 °C, fără ploaie; racordări.",
            "Etapa 5 – Remontarea structurii și a panourilor, reconectare, punere în funcțiune, verificări.",
            "Etapa 6 – Evacuarea deșeurilor, curățenie, recepție.",
        ],
        "materiale": [
            "membrană bituminoasă termosudabilă cu armătură din poliester și ardezie ",
            Y("min. 4 mm, flexibilitate la rece ≤ -10 °C, stabilitate la cald ≥ 120 °C (Sika Ecobit PA4,5 sau echivalent)"),
            "; amorsă bituminoasă cu solvent; mortar rapid de reparații; accesorii de fixare și conectare a panourilor.",
        ],
        "f3": [
            ("Lista cantităților de lucrări – hidroizolație fostă CT Revizia Vagoane", [
                ("1", "Demontare panouri fotovoltaice de pe acoperiș", "buc", 114),
                ("2", "Decopertare membrană afectată", "mp", 459),
                ("3", "Efectuare reparații cu mortar rapid", "mp", 4),
                ("4", "Reparații goluri tavan", "mp", 2),
                ("5", "Aplicare amorsă cu solvent", "mp", 459),
                ("6", "Hidroizolație cu ardezie", "mp", 459),
                ("7", "Montare panouri fotovoltaice pe acoperiș, inclusiv setare și conexiune pentru funcționare",
                 "buc", 114),
                ("8", "Utilizare macara", "ore", 4),
                ("9", "Transportul și predarea la depozitul deșeurilor", "tone", 2.5),
            ]),
        ],
        "note_f3": "Sursa: Lista cantităților de lucrări din caietul de sarcini GL6/2/865/12.05.2026 (S.R.T.F.C. Galați), "
                   "anunț SCN1181822. Garanție de participare 1.049 lei (3 luni), garanție de bună execuție 5%. "
                   "Fără cerințe de experiență, cifră de afaceri sau ISO.",
    },
    "cfr_mangalia": {
        "fisier": "SCN1181778_CFR_Mangalia_Vila_C",
        "titlu": "Reparație acoperiș clădire Dormitor personal CF – Stația Mangalia (Vila C)",
        "autoritate": "SNTFC „CFR CĂLĂTORI” S.A. – Sucursala Regională de Transport Feroviar de Călători Constanța",
        "autoritate_scurt": "S.R.T.F.C. Constanța",
        "email_depunere": "depunere online în SEAP (procedura simplificată SCN1181778)",
        "nr_anunt": "SCN1181778",
        "data_anunt": "03.11.2026",
        "termen": "20.11.2026",
        "ora": "15:00",
        "cpv": "45261900-3 – Lucrări de reparare și de întreținere a acoperișurilor",
        "valoare": 172000.00,
        "amplasament": "Clădirea Dormitor personal CF – Stația Mangalia (Vila C), nr. inventar C08/Y801/803117, "
                       "Șos. Constanței nr. 86, Mangalia, județul Constanța (P+1E, acoperiș cca. 236 mp)",
        "procedura": "procedură simplificată (Legea nr. 99/2016)",
        "sectorial": True,
        "durata": "60 (șaizeci) de zile de la predarea amplasamentului (durata contractului: 5 luni)",
        "garantie": "24",
        "catalog": False,
        "decizie": CFR_CT_DECIZIE,
        "experienta": False, "acces": False, "vizita": True,
        "distanta": "cca. 230 km (Buzău – Slobozia – Constanța – Mangalia)",
        "saptamani": 9,
        "durata_scurt": "60 zile (9 săptămâni)",
        "lucrari": [
            "demontarea instalației de panouri solare, a învelitorii din tablă profilată, a jgheaburilor, burlanelor și "
            "a astereli;",
            "astereală nouă din scândură de rășinoase tratată, termoizolație din saltele de vată minerală, folie "
            "anticondens, șipci și contrașipci (spațiu de ventilare 3–5 cm);",
            "învelitoare din țiglă metalică din oțel zincat (min. 275 g/mp Zn) și prevopsit, grosime min. 0,50 mm, cu "
            "garanție de producător de min. 25 de ani, prinsă cu șuruburi autoforante cu garnitură EPDM;",
            "coame, dolii, borduri, jgheaburi și burlane din același sistem integrat;",
            "remontarea panourilor solare existente / pregătirea pentru instalația fotovoltaică;",
            "evacuarea deșeurilor la depozit autorizat.",
        ],
        "etape": [
            "Etapa 0 – Vizitarea obligatorie a amplasamentului (solicitare la marinela.olteanu@cfrcalatori.ro) și "
            "antemăsurătoarea proprie, pe care se bazează oferta.",
            "Etapa 1 – Predarea amplasamentului, convenția SSM/PSI, organizarea de șantier.",
            "Etapa 2 – Demontarea panourilor solare, a pluvialului, a tablei și a astereli, pe tronsoane.",
            "Etapa 3 – Astereală, vată minerală, folie anticondens, șipci și contrașipci.",
            "Etapa 4 – Țiglă metalică, coame, dolii, borduri; sistem pluvial.",
            "Etapa 5 – Remontarea panourilor solare, curățenie, evacuarea deșeurilor, recepție.",
        ],
        "materiale": [
            "țiglă metalică ", Y("BILKA mat 0,50 mm, Z275, garanție 25+ ani (sau echivalent)"),
            ", cu coame, dolii, borduri și sistem pluvial BILKA din același sistem; scândură de rășinoase tratată; vată "
            "minerală 10 cm; folie anticondens; șipci și contrașipci; șuruburi autoforante cu garnitură EPDM.",
        ],
        "f3": [
            ("Antemăsurătoare estimată (de confirmat la vizita obligatorie)", [
                ("D01", "Demontare instalație panouri solare existentă, cu depozitare pentru remontare", "set", 1),
                ("D02", "Desfacere învelitoare din tablă profilată, inclusiv tinichigerie", "mp", 236),
                ("D03", "Demontare jgheaburi și burlane", "ml", 70),
                ("D04", "Desfacere astereală degradată", "mp", 236),
                ("A01", "Astereală din scândură de rășinoase 25 mm, tratată", "mp", 236),
                ("A02", "Termoizolație cu saltele de vată minerală 10 cm", "mp", 236),
                ("A03", "Folie anticondens", "mp", 236),
                ("A04", "Șipci și contrașipci de rășinoase tratate", "mp", 236),
                ("A05", "Învelitoare din țiglă metalică 0,50 mm Z275, cu accesorii de fixare", "mp", 236),
                ("A06", "Coame din tablă, cu bandă de ventilare și capace", "ml", 30),
                ("A07", "Dolii din tablă", "ml", 12),
                ("A08", "Borduri de streașină și fronton", "ml", 64),
                ("P01", "Jgheaburi D125 cu cârlige și accesorii", "ml", 40),
                ("P02", "Burlane D90 cu coliere și coturi", "ml", 30),
                ("S01", "Remontare instalație panouri solare existentă", "set", 1),
                ("E01", "Evacuarea deșeurilor la depozit autorizat (container)", "buc", 2),
            ]),
        ],
        "note_f3": "Caietul de sarcini CT6/3/1807/30.10.2026 NU conține listă de cantități: oferta se face pe baza "
                   "antemăsurătorii proprii, după vizitarea OBLIGATORIE a amplasamentului (cca. 236 mp de acoperiș). "
                   "Cantitățile de mai sus sunt estimate și trebuie confirmate la vizită. Garanție de participare 1.720 "
                   "lei (90 de zile). Fără cerințe de experiență, cifră de afaceri sau ISO.",
    },
})

# ---------------------------------------------------------------- licitații noi 13.11.2026
CFR_BV_DECIZIE = ("Răzvan Cîrjan – Director; Radu Caleș – Contabil Șef; Valentin Bulmaci – Șef Serviciu O.T.D. și IT; "
                  "Paula Caleș – Șef Serviciu Achiziții și Administrativ")
SALUBRIS_DECIZIE = ("ec. Cătălin Neculău – Director General; ec. Virginica Pipirig – Contabil Șef; ec. Alina Pantea – "
                    "Control Financiar Preventiv; cons. jr. Marinel Anușca – Serviciul Juridic; ec. Oana Bularda – "
                    "Serviciul Achiziții Aprovizionare-Pază; Carmen Damian – Serviciul Tehnic")
LICITATII.update({
    "cfr_sibiu": {
        "fisier": "SCN1182052_CFR_Sibiu_baraca",
        "titlu": "Reparații acoperiș baracă metalică la Depoul Sibiu – S.R.T.F.C. Brașov",
        "autoritate": "SNTFC „CFR CĂLĂTORI” S.A. – Sucursala Regională de Transport Feroviar de Călători Brașov",
        "autoritate_scurt": "S.R.T.F.C. Brașov",
        "email_depunere": "depunere online în SEAP (procedura simplificată SCN1182052)",
        "nr_anunt": "SCN1182052",
        "data_anunt": "12.11.2026",
        "termen": "02.12.2026",
        "ora": "15:00",
        "cpv": "45261910-6 – Reparare de acoperișuri",
        "valoare": 60000.00,
        "amplasament": "Depoul Sibiu – hala procesului tehnologic (baraca metalică), str. Dorobanților nr. 22, Sibiu "
                       "(o apă a acoperișului în două ape, cca. 350 mp, plăci de azbociment din 1991)",
        "procedura": "procedură simplificată (Legea nr. 99/2016)",
        "sectorial": True,
        "durata": "30 (treizeci) de zile calendaristice de la predarea amplasamentului",
        "garantie": Y("36"),
        "catalog": False,
        "decizie": CFR_BV_DECIZIE,
        "experienta": False, "acces": False, "vizita": True,
        "distanta": "cca. 290 km (Buzău – Brașov – Făgăraș – Sibiu)",
        "saptamani": 5,
        "durata_scurt": "30 zile calendaristice (5 săptămâni)",
        "lucrari": [
            "organizarea și delimitarea zonei de lucru, plan de lucru pentru îndepărtarea azbestului notificat la "
            "Inspectoratul Teritorial de Muncă Sibiu (HG nr. 1875/2005);",
            "demontarea învelitorii din plăci de azbociment (350 mp) fără spargere, cu umectarea/încapsularea fibrelor, "
            "manipularea, colectarea și ambalarea etanșă în folie PE și saci big-bag marcați;",
            "transportul și predarea deșeurilor cu azbest (cod 17 06 05*) la operator autorizat, cu documente de "
            "trasabilitate (formular de încărcare–descărcare deșeuri periculoase);",
            "verificarea și pregătirea structurii metalice (pane, contravântuiri), remedierea locală a elementelor "
            "deteriorate și protecție anticorozivă;",
            "învelitoare nouă din tablă cutată prevopsită grosime 0,50 mm (350 mp), fixată cu șuruburi autoforante cu "
            "garnitură EPDM, cu suprapuneri etanșate;",
            "elemente de tinichigerie (coamă/racord cu apa existentă, borduri, închideri), profile de etanșare și "
            "elemente pentru evacuarea apelor pluviale;",
            "curățarea amplasamentului și evacuarea tuturor deșeurilor rezultate.",
        ],
        "etape": [
            "Etapa 0 – Vizionarea obligatorie a obiectivului (str. Dorobanților nr. 22, Sibiu) înainte de depunerea "
            "ofertei; antemăsurătoarea proprie.",
            "Etapa 1 – Predarea amplasamentului; plan de lucru azbest notificat la ITM; delimitare, semnalizare, linii "
            "de ancorare.",
            "Etapa 2 – Umectare, demontarea plăcilor de azbociment pe tronsoane, coborâre fără aruncare, ambalare etanșă.",
            "Etapa 3 – Verificarea structurii metalice, remedieri locale, protecție anticorozivă.",
            "Etapa 4 – Montarea tablei cutate pe tronsonul descoperit în aceeași zi; etanșări și tinichigerie.",
            "Etapa 5 – Sistem pluvial, verificare vizuală și tehnică, predarea deșeurilor la operator autorizat, "
            "curățenie, recepție.",
        ],
        "materiale": [
            "tablă cutată prevopsită ", Y("BILKA T35 lucios 0,50 mm, culoare la alegerea beneficiarului (sau echivalent)"),
            ", cu coame și accesorii de tinichigerie din același material; șuruburi autoforante pentru oțel cu "
            "garnitură EPDM; profile de etanșare din spumă și bandă butilică; jgheaburi și burlane BILKA; folie PE "
            "0,2 mm și saci big-bag pentru azbest; soluție de încapsulare a fibrelor; vopsea anticorozivă.",
        ],
        "f3": [
            ("Lista de cantități – Anexa la CS ETT54/3/1/318/2026", [
                ("1", "Organizarea și pregătirea zonei de lucru", "lucrare", 1),
                ("2", "Demontarea învelitorii existente din plăci de azbociment", "mp", 350),
                ("3", "Manipulare, colectare și ambalare plăci de azbociment", "mp", 350),
                ("4", "Transport și predare deșeuri din azbociment la operator autorizat", "lucrare", 1),
                ("5", "Verificarea și pregătirea structurii metalice existente", "mp", 350),
                ("6", "Remedierea locală a elementelor metalice deteriorate, dacă este cazul", "lucrare", 1),
                ("7", "Învelitoare tablă metalică profilată, grosime 0,5 mm", "mp", 350),
                ("8", "Elemente de fixare pentru tablă metalică, cu garnituri de etanșare", "buc", 2100),
                ("9", "Elemente de etanșare și accesorii pentru îmbinări", "ml", 70),
                ("10", "Elemente de tinichigerie, margini, racorduri, închideri", "ml", 90),
                ("11", "Elemente pentru evacuarea apelor pluviale", "ml", 60),
                ("12", "Curățarea și evacuarea deșeurilor rezultate în urma lucrărilor", "lucrare", 1),
            ]),
        ],
        "note_f3": "Sursa: Lista de cantități din Anexa la caietul de sarcini ETT54/3/1/318/05.10.2026 (S.R.T.F.C. "
                   "Brașov), anunț SCN1182052. Pozițiile 8–11 sunt „conform necesarului/măsurătorilor” – cantitățile "
                   "sunt estimate de noi și se confirmă la VIZIONAREA OBLIGATORIE a obiectivului. Deșeuri cu azbest "
                   "estimate la 4,5 t (cca. 13 kg/mp). Garanție de participare 600 lei (6 luni), garanție de bună execuție "
                   "5%. Fără cerințe de experiență, cifră de afaceri sau ISO.",
    },
    "salubris": {
        "fisier": "ADV1557141_Salubris_Iasi_hidroizolatie",
        "titlu": "Lucrări de reparații hidroizolație – birourile Salubris S.A., str. Aurel Vlaicu nr. 76, Iași",
        "autoritate": "SALUBRIS S.A. Iași",
        "autoritate_scurt": "Salubris S.A. Iași",
        "email_depunere": "office@salubris.ro (simultan cu postarea ofertei în SEAP)",
        "nr_anunt": "ADV1557141",
        "data_anunt": "12.11.2026",
        "termen": "16.11.2026",
        "ora": "09:00",
        "cpv": "45261310-0 – Lucrări de hidroizolare",
        "valoare": 13000.00,
        "amplasament": "Birourile Salubris S.A., str. Aurel Vlaicu nr. 76, Iași (terasă cca. 110 mp)",
        "procedura": "cumpărare directă",
        "durata": "7 (șapte) zile lucrătoare de la semnarea contractului și emiterea ordinului de începere "
                  "(maximum admis: 10 zile lucrătoare)",
        "garantie": "60",
        "catalog": True,
        "decizie": SALUBRIS_DECIZIE,
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 300 km (Buzău – Focșani – Bacău – Iași)",
        "saptamani": 2,
        "durata_scurt": "7 zile lucrătoare (2 săptămâni)",
        "lucrari": [
            "pregătirea suprafeței în funcție de situația existentă – curățare, îndepărtarea porțiunilor desprinse, "
            "tăierea bulelor (110 mp);",
            "șapă de corecție a pantei spre gurile de scurgere (15 mp);",
            "amorsarea suprafeței cu amorsă bituminoasă (110 mp);",
            "strat izolant din membrană bituminoasă PA 4,2 mm cu ardezie, flexibilitate la rece ≤ -15 °C, termosudată "
            "(110 mp), cu racordări la atice;",
            "șlițuirea peretelui pentru rost (8 ml) și rost din tablă zincată fixat pe perete și etanșat (8 ml);",
            "izolarea gurilor de scurgere (2 buc.), evacuarea deșeurilor.",
        ],
        "etape": [
            "Etapa 1 – Ordinul de începere; aducerea echipei și a materialelor; protejarea zonei de lucru.",
            "Etapa 2 – Pregătirea suprafeței, șapa de corecție a pantei, uscarea.",
            "Etapa 3 – Amorsă, membrană PA 4,2 mm termosudată, racordări la atice și la gurile de scurgere.",
            "Etapa 4 – Șlițuire, rost din tablă zincată, etanșare; proba de etanșeitate, curățenie, recepție.",
        ],
        "materiale": [
            "membrană bituminoasă SBS ", Y("PA 4,2 mm cu ardezie, flexibilitate la rece ≤ -15 °C (Sika/Bauder/Icopal "
            "sau echivalent)"), ", amorsă bituminoasă cu solvent; șapă de ciment pentru pante; tablă zincată 0,50 mm "
            "pentru rost; mastic poliuretanic; butelii propan pentru termosudare.",
        ],
        "f3": [
            ("Lista cantităților de lucrări – solicitarea Salubris nr. 33347/12.11.2026", [
                ("1", "Pregătire suprafață în funcție de situația existentă", "mp", 110),
                ("2", "Turnare șapă corecție pantă", "mp", 15),
                ("3", "Amorsare suprafață", "mp", 110),
                ("4", "Strat izolant PA 4,2 mm (flexibilitate la rece -15 °C)", "mp", 110),
                ("5", "Șlițuire perete pentru rost", "ml", 8),
                ("6", "Rost tablă zincată pe perete", "ml", 8),
                ("7", "Izolații guri scurgere", "buc", 2),
            ]),
        ],
        "note_f3": "Sursa: solicitarea de ofertă Salubris S.A. nr. 33347/12.11.2026 (anunț ADV1557141). Termen de execuție "
                   "maxim 10 zile lucrătoare, garanție 60 de luni, garanție de bună execuție 7%, plata la 30 de zile. "
                   "Deplasarea și cazarea echipei (Buzău – Iași) sunt incluse în poziția 1. Informații tehnice: ing. "
                   "Carmen Damian, 0745 586 852, carmen.damian@salubris.ro.",
    },
})


# ---------------------------------------------------------------- licitații 16.11.2026
LICITATII.update({
    "cfr_sibiu_admin": {
        "fisier": "CN1098200_CFR_Sibiu_acoperis_admin",
        "valabilitate": "180 (o sută optzeci)",
        "titlu": "Lucrări de reparații acoperiș clădire administrativă la Depoul Sibiu – S.R.T.F.C. Brașov",
        "autoritate": "SNTFC „CFR CĂLĂTORI” S.A. – Sucursala Regională de Transport Feroviar de Călători Brașov",
        "autoritate_scurt": "S.R.T.F.C. Brașov",
        "email_depunere": "depunere online în SEAP (licitația deschisă CN1098200)",
        "nr_anunt": "CN1098200",
        "data_anunt": "09.11.2026",
        "termen": "14.12.2026",
        "ora": "15:00",
        "cpv": "45261910-6 – Reparare de acoperișuri",
        "valoare": 300000.00,
        "amplasament": "Depoul Sibiu – clădirea administrativă (construită în 1910), str. Dorobanților nr. 22, Sibiu "
                       "(învelitoare din țiglă ceramică pe șarpantă din lemn, cca. 1.000–1.300 mp, 10 coșuri de fum)",
        "procedura": "licitație deschisă (Legea nr. 99/2016)",
        "sectorial": True,
        "durata": "60 (șaizeci) de zile calendaristice de la predarea amplasamentului",
        "garantie": Y("36"),
        "catalog": False,
        "decizie": CFR_BV_DECIZIE,
        "experienta": False, "acces": False, "vizita": True,
        "distanta": "cca. 290 km (Buzău – Brașov – Făgăraș – Sibiu)",
        "saptamani": 9,
        "durata_scurt": "60 zile calendaristice (9 săptămâni)",
        "lucrari": [
            "organizarea și delimitarea zonei de lucru, protecția spațiilor de birouri care rămân în funcțiune, linii "
            "de ancorare și plase de protecție, schelă pe zonele de streașină;",
            "desfacerea învelitorii din țiglă ceramică (1.000 mp), sortarea țiglei recuperabile, coborârea controlată "
            "cu macaraua/tobogan, fără aruncare de la înălțime;",
            "demontarea șipcilor și a elementelor deteriorate ale suportului învelitorii;",
            "demolarea controlată, etapizată, a celor 10 coșuri de fum scoase din uz și închiderea golurilor în șarpantă;",
            "verificarea vizuală și tehnică a șarpantei, înlocuirea elementelor degradate (căpriori, pane, cosoroabe) "
            "cu lemn de rășinoase tratat ignifug și fungicid, consolidări locale cu eclise și scoabe;",
            "verificarea streașinii pe toată lungimea: înlocuirea elementelor degradate, curățarea și vopsirea în două "
            "straturi a elementelor din lemn păstrate;",
            "folie anticondens min. 120 g/mp, contrașipci și șipci din rășinoase tratate;",
            "învelitoare nouă din țiglă metalică 0,50 mm, RAL 8017 maro închis, cu protecție anticorozivă Z275 și "
            "strat de vopsea rezistent la UV, fixată cu șuruburi autoforante cu garnitură EPDM;",
            "tinichigerie aferentă: coame, dolii, șorțuri la racorduri, borduri de streașină și fronton, pazii;",
            "încărcarea, transportul și predarea deșeurilor (țiglă, moloz, lemn) la depozit autorizat, cu documente "
            "de trasabilitate; curățarea finală și eliberarea amplasamentului.",
        ],
        "etape": [
            "Etapa 0 – Vizionarea obligatorie a obiectivului (str. Dorobanților nr. 22, Sibiu) înainte de depunerea "
            "ofertei; măsurători proprii și constatarea stării șarpantei și a streașinii.",
            "Etapa 1 – Predarea amplasamentului; delimitare, semnalizare, linii de ancorare, schelă la streașină, "
            "protecția spațiilor interioare.",
            "Etapa 2 – Desfacerea învelitoarei pe tronsoane (maxim ce se poate reacoperi în 1–2 zile), sortarea și "
            "coborârea țiglei, demolarea coșurilor de fum.",
            "Etapa 3 – Verificarea șarpantei pe tronsonul descoperit, înlocuirea elementelor degradate, consolidări, "
            "tratamente; constatările se consemnează cu beneficiarul.",
            "Etapa 4 – Folie anticondens, contrașipci, șipci și țiglă metalică pe același tronson (protecție provizorie "
            "cu prelate la sfârșitul zilei).",
            "Etapa 5 – Coame, dolii, șorțuri, borduri, pazii; refacerea și vopsirea streașinii.",
            "Etapa 6 – Evacuarea deșeurilor, curățenia finală, verificarea etanșeității, recepția la terminarea lucrărilor.",
        ],
        "materiale": [
            "țiglă metalică ", Y("BILKA Clasic/Balcanic mat 0,50 mm, RAL 8017 maro închis, Z275 (sau echivalent)"),
            ", cu coame, capace de coamă, dolii, borduri și șorțuri din același material; folie anticondens "
            "min. 120 g/mp; șipci 50×50 mm și contrașipci 30×50 mm din rășinoase tratate; cherestea de rășinoase "
            "tratată pentru înlocuirea elementelor de șarpantă; scoabe, eclise, cuie, șuruburi autoforante cu EPDM; "
            "bandă de coamă ventilată; lazură/vopsea pentru lemn exterior, tratament fungicid-insecticid.",
        ],
        "f3": [
            ("Lista de cantități – Anexa la CS ETT54/3/1/319/2026", [
                ("1", "Organizarea și pregătirea zonei de lucru", "lucrare", 1),
                ("2", "Demontarea învelitorii existente din țiglă ceramică", "mp", 1000),
                ("3", "Sortarea, manipularea și coborârea țiglei rezultate din demolare", "mp", 1000),
                ("4", "Demontarea elementelor deteriorate ale suportului învelitorii", "mp", 1000),
                ("5", "Demolarea coșurilor de fum existente", "buc", 10),
                ("6", "Verificarea și remedierea locală a șarpantei existente", "lucrare", 1),
                ("7", "Înlocuirea elementelor de șarpantă degradate (estimat 30% din suprafață)", "mp", 300),
                ("8", "Demontarea streașinii existente deteriorate (estimat)", "ml", 70),
                ("9", "Montare streașină nouă din lemn (estimat)", "ml", 70),
                ("10", "Vopsirea elementelor din lemn ale streașinii (estimat)", "mp", 120),
                ("11", "Montare folie anticondens", "mp", 1000),
                ("12", "Montare șipci și contrașipci din lemn", "mp", 1000),
                ("13", "Montare învelitoare din tablă tip țiglă metalică", "mp", 1000),
                ("14", "Elemente de tinichigerie aferente acoperișului (borduri streașină și fronton) (estimat)", "ml", 160),
                ("15", "Coame pentru învelitoare (estimat)", "ml", 70),
                ("16", "Șorțuri, dolii, pazii și elemente de racord (estimat)", "ml", 90),
                ("17", "Încărcarea și transportul materialelor rezultate din demolări (estimat)", "t", 60),
                ("18", "Curățarea finală și eliberarea amplasamentului", "lucrare", 1),
            ]),
        ],
        "note_f3": "Sursa: Lista de cantități din Anexa la caietul de sarcini ETT54/3/1/319/05.10.2026 (S.R.T.F.C. "
                   "Brașov), anunț CN1098200. Pozițiile 7–10 și 14–17 sunt „conform constatărilor/măsurătorilor” – "
                   "cantitățile sunt estimate de noi (30% din șarpantă de înlocuit; perimetru streașină cca. 140 ml; "
                   "deșeuri cca. 45 t țiglă + 12 t moloz din coșuri + 3 t lemn) și se confirmă la VIZIONAREA "
                   "OBLIGATORIE. Garanție de participare 3.000 lei (6 luni), garanție de bună execuție 5%. "
                   "Fără cerințe de experiență, cifră de afaceri sau ISO.",
    },
})


# ---------------------------------------------------------------- licitații 18.11.2026
BJT_DECIZIE = ("dr. Dima Ligia – Manager; Mihai Tudor – referent de specialitate (persoană de contact); Elena Ghionu – "
               "achiziții")
DGASPC_DECIZIE = (
    "Director General: Ristea Mihaela; Director Executiv Protecția Copilului: Marcoșanu Silviu Mihai; Director Executiv "
    "Asistență Socială Persoane Adulte: Urziceanu Petre; Serviciul Achiziții Publice Urmărire Contracte: Sotir Anișoara, "
    "Constantin Antonela Dana, Grosu Chirana Georgiana, Neculae Laura-Cristina, Aldea Răzvan Gabriel, Masaca Cosmin, "
    "Șerban Laura Alexandra; Compartiment Taxe, Avize, Autorizații și Urmărire Lucrări: Lupu Marius Dumitru, Iacoboaie "
    "Mirabela; Serviciu Juridic Contencios: Ghițulescu Anca, Guță Titiana, Larie Petre, Checiu Cristina, Ciocîrlan "
    "Monica-Mihaela, Creangă Cătălina Georgeta Iuliana; Serviciul Contabilitate, Buget: Stamule Zoica, Neculaev Alina, "
    "Geamalingă Tanța, Cosma Felicia Iuliana, Marius Eremia, Butoi Meral, Acatrinei Florentina; CIRUL-DASPA: Macovei "
    "Marius, Andrei Liviu, Mititelu Radu, Meroșneac Cătălin, Monea Florin, Nurla Aysel, Iordache Ionela")
LICITATII.update({
    "bjt_tulcea": {
        "fisier": "ADV1558035_Biblioteca_Tulcea_acoperis",
        "valabilitate": "30 (treizeci)",
        "titlu": "Lucrări de reparații curente acoperiș Biblioteca Județeană „Panait Cerna” Tulcea",
        "autoritate": "BIBLIOTECA JUDEȚEANĂ „PANAIT CERNA” TULCEA",
        "autoritate_scurt": "Biblioteca Județeană „Panait Cerna” Tulcea",
        "email_depunere": "bjt@tulcealibrary.ro (subiect: „Ofertă – Lucrări reparații curente acoperiș – Biblioteca "
                          "Județeană Panait Cerna Tulcea”)",
        "nr_anunt": "ADV1558035",
        "data_anunt": "17.11.2026",
        "termen": "20.11.2026",
        "ora": "12:00",
        "cpv": "45453000-7 – Lucrări de reparații generale și de renovare",
        "valoare": 32979.69,
        "amplasament": "Sediul Bibliotecii Județene „Panait Cerna”, str. Isaccei nr. 16A, Tulcea – acoperiș tip "
                       "terasă/pantă mică (≤ 7%), 217 mp",
        "procedura": "cumpărare directă",
        "durata": "10 (zece) zile calendaristice de la comunicarea ordinului de începere (maximum admis: 30 de zile)",
        "garantie": "24",
        "catalog": False,
        "decizie": BJT_DECIZIE,
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 230 km (Buzău – Brăila – Măcin – Tulcea)",
        "saptamani": 2,
        "durata_scurt": "10 zile calendaristice (2 săptămâni)",
        "lucrari": [
            "curățarea și aspirarea suprafețelor în vederea pregătirii pentru hidroizolație (217 mp);",
            "amorsarea suprafețelor cu amorsă bituminoasă, conform instrucțiunilor producătorului (217 mp);",
            "strat de membrană bituminoasă cauciucată (SBS) cu inserție din împâslitură de fibră de sticlă, simplu "
            "așezată/termosudată, pe suprafețe orizontale sau înclinate până la 7%, inclusiv suportul la perforațiile "
            "stratului de difuziune (217 mp);",
            "stratul hidroizolant cauciucat de finisaj – membrană SBS cu ardezie, rezistentă UV, cu racordări la atice, "
            "străpungeri și guri de scurgere (217 mp);",
            "protejarea elementelor adiacente, colectarea și evacuarea deșeurilor, predarea fișelor tehnice și a "
            "declarațiilor de performanță ale materialelor.",
        ],
        "etape": [
            "Etapa 1 – Ordinul de începere; aducerea echipei și a materialelor; protejarea zonelor adiacente.",
            "Etapa 2 – Curățarea și aspirarea suprafeței, verificarea suportului; amorsarea și uscarea amorsei.",
            "Etapa 3 – Stratul 1 de membrană SBS cu fibră de sticlă, cu suprapuneri de min. 10 cm.",
            "Etapa 4 – Stratul 2 de membrană SBS cu ardezie, decalat față de stratul 1, racordări la atice și guri.",
            "Etapa 5 – Verificarea etanșeității, curățenia, evacuarea deșeurilor, recepția.",
        ],
        "materiale": [
            "membrane bituminoase elastomerice SBS ", Y("4 kg/mp cu fibră de sticlă (strat 1) și cu ardezie gri (strat 2) – "
            "Sika/Bauder/Icopal sau echivalent"), ", amorsă bituminoasă cu solvent; butelii propan pentru termosudare; "
            "mastic poliuretanic pentru racorduri.",
        ],
        "f3": [
            ("Formular 3 – Anexa nr. 1 la anunțul de publicitate nr. 2579/17.11.2026", [
                ("1", "Curățarea și aspirarea suprafețelor", "mp", 217),
                ("2", "Amorsarea suprafețelor în vederea executării hidroizolației", "mp", 217),
                ("3", "Executarea stratului de membrană cauciucată la acoperișuri și terase", "mp", 217),
                ("4", "Executarea stratului hidroizolant cauciucat la terase și acoperișuri", "mp", 217),
                ("5", "Alte cheltuieli (deplasare și cazare echipă, material mărunt, evacuare deșeuri)", "buc", 1),
            ]),
        ],
        "note_f3": "Sursa: Anexa nr. 1 – Formular 3 din anunțul de publicitate nr. 2579/17.11.2026 (ADV1558035). Fără "
                   "cerințe de experiență, cifră de afaceri sau ISO. Vizitarea amplasamentului este recomandată (nu "
                   "obligatorie) – contact Mihai Tudor, tel. 0240 513 833. Se atașează fișele tehnice și declarațiile "
                   "de performanță ale membranelor. Câștigătorul publică oferta în catalogul electronic SEAP.",
    },
    "dgaspc_mangalia": {
        "fisier": "ADV1558019_DGASPC_Mangalia_terasa",
        "titlu": "Execuția lucrărilor necesare remedierii infiltrațiilor și refacerii sistemului de termo-hidroizolație "
                 "al acoperișului tip terasă al imobilului în care funcționează Centrul de Zi și Recuperare Mangalia",
        "autoritate": "DIRECȚIA GENERALĂ DE ASISTENȚĂ SOCIALĂ ȘI PROTECȚIA COPILULUI CONSTANȚA",
        "autoritate_scurt": "D.G.A.S.P.C. Constanța",
        "email_depunere": "office@dgaspc-ct.ro / achizitii@dgaspc-ct.ro (sau depunere la sediu: str. Decebal nr. 22, "
                          "et. III, Constanța)",
        "nr_anunt": "ADV1558019",
        "data_anunt": "17.11.2026",
        "termen": "25.11.2026",
        "ora": "14:00",
        "cpv": "45261900-3 – Lucrări de reparare și de întreținere de acoperișuri",
        "valoare": 511297.80,
        "amplasament": "Centrul de Zi și Recuperare Mangalia (D.G.A.S.P.C. Constanța) – acoperiș tip terasă, cca. 650 mp",
        "procedura": "cumpărare directă",
        "durata": "40 (patruzeci) de zile calendaristice de la primirea ordinului de începere (maximum admis: 45 de zile)",
        "garantie": "24",
        "catalog": False,
        "decizie": DGASPC_DECIZIE,
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 270 km (Buzău – Slobozia – Constanța – Mangalia)",
        "saptamani": 6,
        "durata_scurt": "40 zile calendaristice (6 săptămâni)",
        "lucrari": [
            "desfacerea hidroizolațiilor și termoizolațiilor existente, inclusiv straturile de protecție și suport "
            "(650 mp), curățarea cu peria de sârmă și rașchetă și spălarea cu jet de apă sub presiune;",
            "colectarea, coborârea și transportul molozului (cca. 26 t) la depozit autorizat, cu documente de trasabilitate;",
            "amorsă bituminoasă în două straturi și barieră de vapori din membrană bituminoasă cu inserție de aluminiu, "
            "sudată cu flacăra (650 mp);",
            "termoizolație din plăci de polistiren extrudat XPS 10 cm, 500 kPa, lipite cu spumă poliuretanică, folie de "
            "separație PE (650 mp);",
            "plasă sudată Ø6/100×100 mm și șapă de egalizare și pantă din beton B400 cu fibre de polipropilenă (49 mc);",
            "hidroizolație în două straturi: membrană SBS 4 kg/mp fără ardezie + membrană SBS cu ardezie gri, "
            "rezistentă UV (650 mp); racordări la atice și scafe (150 ml), etanșarea rosturilor de dilatare (150 ml);",
            "11 guri de scurgere Ø125 cu flanșe hidroizolante și parafrunzare, 10 dispozitive de ventilare a stratului "
            "de difuzie, profile de dilatare Hidroplasto (150 m) și înlocuirea ușii de acces pe terasă.",
        ],
        "etape": [
            "Etapa 1 – Ordinul de începere (începerea efectivă în max. 3 zile lucrătoare); predarea amplasamentului, "
            "organizarea de șantier, protecții, protejarea spațiilor centrului care rămâne în funcțiune.",
            "Etapa 2 – Desfacerea pe tronsoane a straturilor vechi, curățare, spălare, evacuarea molozului; protecție "
            "provizorie cu prelate/membrană la sfârșitul zilei.",
            "Etapa 3 – Amorsă, barieră de vapori, XPS 10 cm, folie PE, plasă sudată.",
            "Etapa 4 – Șapa de pantă din beton B400 cu fibre (turnare mecanizată), maturare și uscare.",
            "Etapa 5 – Guri de scurgere, flanșe, dispozitive de ventilare; hidroizolația în 2 straturi, racordări la "
            "atice și rosturi, profile de dilatare.",
            "Etapa 6 – Ușa de acces pe terasă, proba de etanșeitate (inundare), curățenia finală, recepția.",
        ],
        "materiale": [
            "membrane bituminoase SBS ", Y("4 kg/mp fără ardezie și cu ardezie gri rezistentă UV, barieră de vapori cu "
            "inserție de Al (Sika/Bauder/Icopal sau echivalent)"), "; polistiren extrudat XPS 100 mm, 500 kPa ",
            Y("(Austrotherm XPS TOP 50 sau echivalent)"), "; amorsă bituminoasă; bitum H 80/90; folie PE; plasă sudată "
            "Ø6/100×100; beton B400 cu fibre de polipropilenă; guri de scurgere Ø125 cu flanșă; profile de dilatare "
            "Hidroplasto/Nitriflex 830 sau echivalent; tablă zincată 0,5 mm.",
        ],
        "f3": [
            ("F3 – Lista cu cantități de lucrări (Hidroizolație Mangalia – estimare hidroizolație)", [
                ("1", "RCSE42A% – Desfacerea hidroizolațiilor, termoizolațiilor lipite cu bitum, cu straturile de "
                      "protecție și suport, la terase", "mp", 650),
                ("2", "RpIzE16A% – Curățarea confecțiilor și construcțiilor cu peria de sârmă și rașchetă", "mp", 650),
                ("3", "TRB01A11 – Colectarea, manipularea și coborârea molozului din decopertare (cca. 40 kg/mp)", "t", 26),
                ("4", "TRB01A11 – Transportul molozului cu autobasculanta la groapa autorizată/centru de reciclare, "
                      "inclusiv taxe", "t", 26),
                ("5", "H1B02A1 – Pregătirea suprafeței orizontale prin spălare cu jet de apă sub presiune", "mp", 650),
                ("6", "IZF01A – Amorsarea suprafețelor cu soluție bituminoasă (bitum tăiat), în două straturi", "mp", 650),
                ("6.4", "6101456 – Amorsă bituminoasă Matizol", "kg", 97.5),
                ("7", "IZF04B(1) – Montarea barierei de vapori din membrană bituminoasă cu inserție de aluminiu, sudată "
                      "cu flacăra (inclusiv suprapuneri 10%)", "mp", 650),
                ("7.4", "2600048 – Bitum pentru materiale și lucrări de hidroizolații tip H 80/90", "kg", 975),
                ("7.5", "2601640 – Barieră de vapori din membrană bituminoasă cu inserție de aluminiu", "mp", 715),
                ("8", "IZG06B(1) – Montarea plăcilor de polistiren extrudat XPS 10 cm, 500 kPa, lipite cu spumă "
                      "poliuretanică", "mp", 650),
                ("8.1", "20024709 – Polistiren extrudat XPS 100 mm (Austrotherm XPS 50 GK sau echivalent)", "mp", 715),
                ("9", "IZF09XA(1) – Așezarea foliei de separație din polietilenă peste polistiren", "mp", 650),
                ("9.2", "11232 – Folie PE", "mp", 682.5),
                ("10", "TE06C1(1) – Plasă de armătură sudată STNB d=6 mm, ochiuri 100×100 mm", "mp", 650),
                ("11", "CA01XG02(1) – Prepararea și turnarea șapei mecanizate de egalizare și pantă din beton B400 cu "
                       "fulgi de polipropilenă", "mc", 49),
                ("11.5", "2100086 – Ciment Portland", "kg", 20090),
                ("12", "IZF02A(1) – Hidroizolație strat 1: membrană bituminoasă SBS termosudabilă 4 kg/mp, fără ardezie",
                 "mp", 650),
                ("13", "IZF02B(1) – Hidroizolație strat 2 (finisaj): membrană bituminoasă SBS termosudabilă cu "
                       "protecție de ardezie gri, rezistentă UV", "mp", 650),
                ("13.5", "2600050 – Bitum pentru materiale și lucrări de hidroizolații tip H 82/92", "kg", 325),
                ("14", "IZF05A1(1) – Tratamentul și etanșarea verticală a aticului și scafelor cu membrană bituminoasă "
                       "cu ardezie (ridicare 30–40 cm)", "ml", 150),
                ("14.4", "2600907 – Carton bitumat cu strat de acoperire din ardezie", "mp", 172.5),
                ("15", "RpIzC20E% – Etanșarea rosturilor de dilatare/tasare ale aticurilor, cu protecție din tablă "
                       "(benzi de cca. 300 mm)", "ml", 150),
                ("15.2", "2600660 – Pânză bitumată fără strat de acoperire PI 40", "mp", 153),
                ("15.3", "2600751 – Carton bitumat cu strat de acoperire din nisip CA 300", "mp", 45),
                ("16", "IZF02XG(1) – Flanșă cu hidroizolație pentru guri de scurgere", "buc", 21),
                ("16.3", "Bitum pentru materiale și lucrări de hidroizolații tip H 80/90", "kg", 42),
                ("16.4", "7336692 – Flanșă cu hidroizolație", "buc", 21),
                ("17", "CE25A01+ – Gură de scurgere pentru terase și balcoane, neagră, L 500 mm, D 125 mm", "buc", 11),
                ("17.1", "20055418 – Racord jgheab/burlan Ø125", "buc", 11),
                ("18", "RCSE26B%(1) – Dispozitive de comunicare a stratului de difuzie cu atmosfera, din tablă zincată "
                       "0,5 mm, cu căciulă de protecție", "buc", 10),
                ("19", "RCSE27A%(1) – Parafrunzar Ø120 mm din sârmă zincată pentru gurile de scurgere", "buc", 11),
                ("20", "CR01A02+(1) – Profile de dilatare Hidroplasto pentru pardoseală, tip metal și Nitriflex 830",
                 "m", 150),
                ("20.1", "20025301 – Profil de prindere Hidroplasto metal pentru hidroizolație", "m", 150),
                ("21", "TRA01A50 – Transportul rutier al materialelor și semifabricatelor cu autobasculanta, 50 km",
                 "t", 150),
                ("22", "M3D13A1(1) – Ușă de vizitare/acces pe terasă, înlocuită, cu etanșare", "buc", 1),
            ]),
        ],
        "note_f3": "Sursa: F3 – Lista cu cantități de lucrări din documentația ADV1558019 (Deviz 360, „Hidroizolație "
                   "Mangalia”), cu pozițiile de materiale x.y păstrate separat, ca în formularul autorității. Fără "
                   "cerințe de experiență, cifră de afaceri sau ISO. În propunerea tehnică se nominalizează șeful de "
                   "lucrări cu diplomă de inginer în construcții și personalul calificat pentru hidroizolații. Garanție "
                   "minimă 24 de luni. Depunere pe e-mail office@dgaspc-ct.ro / achizitii@dgaspc-ct.ro sau la sediu "
                   "(str. Decebal nr. 22, et. III). Relații: Sotir Anișoara / Șerban Laura Alexandra, 0241 480 876, "
                   "0732 598 294. Clarificări cu min. 3 zile lucrătoare înainte de termen (până pe 20.11.2026).",
    },
})


# ---------------------------------------------------------------- licitații 24.11.2026
TUIASI_DECIZIE = ("Ing. Marius-Stelian Îmbrea – Director Direcția Achiziții și Investiții; Ing. Monica Gabriela Vlasov – "
                  "Șef Serviciu Achiziții Strategice; Ing. Ionela Pleșcan – Serviciul Achiziții Strategice (responsabil "
                  "achiziție); Ing. Emil Orășanu – Serviciul Investiții")
LICITATII.update({
    "tuiasi_t20": {
        "fisier": "TUIASI_49376_Lot1_Camin_T20_hidroizolatie",
        "valabilitate": "60 (șaizeci)",
        "titlu": "Lucrări de reparații curente a hidroizolației la Cantina Studențească „Tudor Vladimirescu” și la "
                 "căminul T20 – Lot 1: Lucrări de reparații curente a hidroizolației la căminul T20",
        "autoritate": "UNIVERSITATEA TEHNICĂ „GHEORGHE ASACHI” DIN IAȘI – DIRECȚIA ACHIZIȚII ȘI INVESTIȚII",
        "autoritate_scurt": "Universitatea Tehnică „Gheorghe Asachi” din Iași",
        "email_depunere": "ionela.plescan@staff.tuiasi.ro (oferta tehnico-economică detaliată) + prețul Lotului 1 "
                          "publicat în catalogul SICAP (CPV 45261310-0)",
        "nr_anunt": "49376/20.11.2026",
        "data_anunt": "20.11.2026",
        "termen": "25.11.2026",
        "ora": "11:00",
        "cpv": "45261310-0 – Lucrări de hidroizolare",
        "valoare": 278943.00,
        "amplasament": "Căminul T20, Campusul studențesc „Tudor Vladimirescu”, Iași – terasă necirculabilă cca. 1.080 mp "
                       "(scările A, B și C)",
        "procedura": "achiziție directă (catalog SICAP)",
        "durata": "30 (treizeci) de zile calendaristice de la data primirii ordinului de începere (contract pe 3 luni)",
        "garantie": "36",
        "catalog": True,
        "decizie": TUIASI_DECIZIE,
        "experienta": False, "acces": False, "vizita": False, "decl_garantie": True,
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Răspunde de execuție, calitate și SSM"],
            ["Hidroizolatori (montatori membrane termosudabile)", Y("3"), "Amorsă, membrane în 2 straturi, racorduri, "
             "guri de scurgere, deflectoare"],
            ["Tinichigii", Y("1"), "Glafuri la atice, capace ghene din tablă cutată"],
            ["Zidar / lăcătuș", Y("1"), "Reparații tencuieli, pante, cadre metalice capace ghene"],
            ["Muncitori necalificați", Y("2"), "Desfaceri, curățare, manipulare materiale, deșeuri"],
        ],
        "utilaje": [
            "autoutilitară pentru transportul echipei, materialelor și deșeurilor; automacara închiriată pentru "
            "ridicarea materialelor pe terasă (≤ 7,5 t, conform restricției de acces în campus);",
            "arzătoare cu propan și butelii, role de presare, aparat cu aer cald pentru detalii;",
            "aspirator industrial, perii, raclete, mașini de găurit și înșurubat, polizor unghiular;",
            "abkant/foarfeci și clești de fălțuit pentru tablă, aparat de sudură pentru cadrele metalice;",
            "stingătoare (min. 1 la fiecare punct de lucru cu flacără), echipamente individuale de protecție, "
            "hamuri și linii de ancorare pentru lucrul lângă marginea terasei.",
        ],
        "distanta": "cca. 300 km (Buzău – Focșani – Bacău – Iași)",
        "saptamani": 5,
        "durata_scurt": "30 zile calendaristice (5 săptămâni)",
        "lucrari": [
            "desfacerea tablei de pe ghenele de aerisire (36 buc.), a gurilor de scurgere (6 buc.) și a glafurilor de "
            "tablă de la atice (177 ml);",
            "reparații locale la tencuielile ghenelor și chepengurilor (25 mp), la izolațiile hidrofuge existente (90 mp) "
            "și refacerea planeității și a pantelor de scurgere (20 mp);",
            "pregătirea suprafețelor (1.080 mp) și amorsarea în două straturi cu amorsă bituminoasă pe bază de solvent;",
            "hidroizolație în două straturi: membrană termosudabilă fără ardezie (min. 3 kg/mp, voal poliester) + strat "
            "final membrană termosudabilă cu ardezie (min. 4 mm), inclusiv racorduri și sub glafuri (1.080 mp);",
            "6 guri de scurgere noi cu parafrunzare, 18 deflectoare noi, etanșarea a 26 de străpungeri și 26 de guri de "
            "aerisire la străpungeri existente;",
            "glafuri noi din tablă prevopsită 0,50 mm în cele două nuanțe existente (177 ml), îmbinări suprapuse 15 cm "
            "etanșate cu două benzi de mastic poliuretanic, picurător la 3–4 cm, pantă 2–3% spre terasă;",
            "capace noi într-o apă din tablă cutată prevopsită 0,50 mm la ghenele de aerisire (36 buc.), cu 100 mm "
            "spațiu liber, fără prinderi în zidăria ghenei; evacuarea deșeurilor și proba de etanșeitate (inundare 24 h).",
        ],
        "etape": [
            "Etapa 1 – Ordinul de începere; organizarea de șantier, ridicarea materialelor pe terasă, protecții.",
            "Etapa 2 – Desfaceri (tablă ghene, guri de scurgere, glafuri); reparații tencuieli, izolații locale, pante.",
            "Etapa 3 – Pregătirea suprafeței, amorsa în 2 straturi; guri de scurgere, deflectoare, străpungeri.",
            "Etapa 4 – Hidroizolația în 2 straturi pe tronsoane (scările A, B, C), racorduri la atice și ghene.",
            "Etapa 5 – Glafuri și capace de ghene din tablă prevopsită; proba de inundare 24 h, curățenie, recepție.",
        ],
        "materiale": [
            "membrane bituminoase termosudabile ", Y("fără ardezie min. 3 kg/mp, voal poliester, ≥ 500 N/50 mm, "
            "flexibilitate ≤ -10 °C și cu ardezie min. 4 mm, impact ≥ 600 mm (Sika/Bauder/Icopal sau echivalent, toate de "
            "la același producător)"), "; amorsă bituminoasă pe bază de solvent; deflectoare PP cu flanșă termosudabilă; "
            "guri de scurgere cu parafrunzar; tablă prevopsită 0,50 mm (BILKA) pentru glafuri și tablă cutată prevopsită "
            "0,50 mm pentru ghene; mastic poliuretanic monocomponent UV.",
        ],
        "f3": [
            ("Lot 1 – Desfaceri", [
                ("1", "Desfacere tablă cutată ghene aerisire (0,5–0,6 mp/buc)", "buc", 36),
                ("2", "Desfacere guri scurgere", "buc", 6),
                ("3", "Desfacere glaf tablă atice", "ml", 177),
            ]),
            ("Lot 1 – Lucrări de construcții-montaj", [
                ("1", "Reparații locale la tencuieli exterioare ghene aerisire, chepenguri acces terasă", "mp", 25),
                ("2", "Reparații locale la izolații hidrofuge", "mp", 90),
                ("3", "Refacerea planeității suprafețelor și a pantelor de scurgere", "mp", 20),
                ("4", "Pregătirea suprafețelor ce urmează a fi hidroizolate: verificarea pantelor de scurgere și "
                      "eventuale rectificări cu adaos de materiale bituminoase, precum și curățare generală în vederea "
                      "amorsării", "mp", 1080),
                ("5", "Procurare și montare guri de scurgere", "buc", 6),
                ("6", "Procurare și montare deflectoare", "buc", 18),
                ("7", "Procurare și aplicare amorsă pentru hidroizolații", "mp", 1080),
                ("8", "Procurare și montare primul strat membrană termosudabilă", "mp", 1080),
                ("9", "Procurare și montare strat final membrană termosudabilă cu ardezie", "mp", 1080),
                ("10", "Etanșare străpungeri țevi metalice terasă", "buc", 26),
                ("11", "Procurare și montare guri de aerisire la străpungeri existente", "buc", 26),
                ("12", "Procurare și montare glaf tablă la atice, 0,5 mm grosime, 2 nuanțe", "ml", 177),
                ("13", "Procurare și montare tablă cutată prevopsită la ghene aerisire (0,5–0,6 mp/buc)", "buc", 36),
                ("14", "Încărcare, transport și evacuare deșeuri", "ans.", 1),
                ("15", "Verificarea etanșeității prin probă cu apă (inundare 24 h)", "ans.", 1),
            ]),
        ],
        "note_f3": "Sursa: Caietul de sarcini nr. 49365/20.11.2026 și Invitația de participare nr. 49376/20.11.2026 "
                   "(UTGA Iași), Lot 1 – căminul T20, valoare estimată 278.943,00 lei fără TVA. Achiziție directă, "
                   "criteriu: prețul cel mai scăzut din catalogul SICAP. Fără cerințe de experiență, cifră de afaceri "
                   "sau ISO. Garanție de bună execuție 5%, garanția lucrărilor min. 36 de luni, produse cu garanție "
                   "min. 2 ani. Se atașează fișele tehnice ale membranelor (fără ardezie și cu ardezie). Deplasarea și "
                   "cazarea echipei (Buzău – Iași) sunt incluse în poziția 4. Vizită amplasament opțională (L–V "
                   "08:00–15:00). Contact: ing. Ionela Pleșcan, 0232 702 437.",
    },
    "campina": {
        "fisier": "ADV1559372_Scoala_Centrala_Campina_hidroizolatie_plafon",
        "valabilitate": "30 (treizeci)",
        "titlu": "Lucrări de reparații hidroizolație acoperiș și plafon hol",
        "autoritate": "ȘCOALA GIMNAZIALĂ CENTRALĂ – MUNICIPIUL CÂMPINA",
        "autoritate_scurt": "Școala Gimnazială Centrală Câmpina",
        "email_depunere": "scoalacentralaph@gmail.com",
        "nr_anunt": "ADV1559372",
        "data_anunt": "24.11.2026",
        "termen": "02.12.2026",
        "ora": "16:00",
        "cpv": "45261420-4 – Lucrări de impermeabilizare (principal); 45410000-4 – Lucrări de tencuire (secundar)",
        "valoare": 9917.36,
        "amplasament": "Școala Gimnazială Centrală, Calea Doftanei nr. 13, municipiul Câmpina, județul Prahova – etajul II "
                       "(acoperiș deasupra ușii unei săli de clasă și plafonul holului din partea opusă a etajului)",
        "procedura": "cumpărare directă",
        "durata": "10 (zece) zile calendaristice de la data emiterii și comunicării ordinului de începere a lucrărilor",
        "garantie": "24",
        "catalog": False,
        "decizie": Y("Prof. Cazacu Gabriela-Elena (director), Ec. Buzățoiu Elena-Simona (administrator financiar), "
                     "Ing. Popa Eugen (administrator de patrimoniu) – din caietul de sarcini; restul membrilor "
                     "Consiliului de administrație se cer la scoalacentralaph@gmail.com"),
        "experienta": False, "acces": False, "vizita": False,
        "fara_decl_contract": True, "anexa_detaliata": True,
        "opis_extra": ["Certificat de atestare fiscală ANAF, valabil la data depunerii ofertei"],
        "anexa_titlu": "ANEXĂ LA FORMULARUL NR. 5 – CENTRALIZATOR DE PREȚURI",
        "extra": [("decl_asumare_caiet", "Formularul nr. 7 – Declarație privind asumarea cerințelor din caietul de sarcini"),
                  ("consimtamant", "Formularul nr. 8 – Consimțământ privind prelucrarea datelor cu caracter personal"),
                  ("info_generale", "Formularul nr. 9 – Informații generale privind ofertantul"),
                  ("decl_garantie", "Declarație privind perioada de garanție a lucrărilor (24 de luni)")],
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Răspunde de execuție, calitate și SSM"],
            ["Hidroizolator (montator membrane termosudabile)", "1", "Pregătire suport, amorsă, membrană, racorduri"],
            ["Zidar-tencuitor / zugrav", "1", "Decopertare, tinci, glet, lavabil la plafon"],
            ["Muncitor necalificat", "1", "Protecții, curățenie, manipulare materiale, deșeuri"],
        ],
        "utilaje": [
            "autoutilitară pentru transportul echipei, materialelor și deșeurilor;",
            "arzător cu propan și butelie, rolă de presare, stingător lângă punctul de lucru cu flacără;",
            "platformă / schelă mobilă de interior pentru lucrul la plafon (h ≈ 3 m), cu balustradă;",
            "mașină de găurit/șlefuit cu aspirare, gletiere, drișcă, malaxor electric pentru mortar;",
            "folii și benzi pentru protecția pardoselilor, tâmplăriei și echipamentelor; bandă de delimitare.",
        ],
        "distanta": "cca. 110 km (Buzău – Ploiești – Câmpina)",
        "saptamani": 2,
        "durata_scurt": "10 zile calendaristice (2 săptămâni)",
        "lucrari": [
            "acoperiș (30 mp): delimitarea zonei afectate, verificarea hidroizolației existente și a zonelor de racord, "
            "îndepărtarea controlată a porțiunilor desprinse/neaderente, curățarea mecanică și repararea locală a "
            "suportului, până la o suprafață stabilă, curată și complet uscată;",
            "acoperiș: amorsare cu amorsă bituminoasă și membrană bituminoasă modificată cu polimeri SBS, min. 4 mm, "
            "armătură poliester, cu ardezie (protecție UV), termosudată cu suprapuneri continue;",
            "acoperiș: etanșarea completă a îmbinărilor, marginilor și racordurilor la hidroizolația existentă și la "
            "elementele constructive din perimetru (25 ml) – stratul final uniform, fără cute, perforări sau goluri;",
            "plafon hol (15 mp): protejarea pardoselilor, tâmplăriei și echipamentelor, îndepărtarea tencuielii și a "
            "finisajelor neaderente până la betonul stabil, curățarea, desprăfuirea și asperizarea suportului;",
            "plafon: punte de aderență pentru beton, tinci aplicat în max. 1 cm, glet de finisare șlefuit și racordat la "
            "finisajele existente, amorsă și vopsea lavabilă albă de interior în două straturi;",
            "evacuarea tuturor deșeurilor la operatori autorizați, curățenia și predarea amplasamentului fără materiale "
            "sau deșeuri rămase; lucrul cu delimitarea zonei, fără accesul elevilor.",
        ],
        "etape": [
            "Ziua 1 – Ordinul de începere; delimitarea zonelor, protecții, decopertarea plafonului și a porțiunilor "
            "desprinse de hidroizolație.",
            "Zilele 2–3 – Repararea suportului acoperișului, amorsa; punte de aderență și tinci la plafon (uscare).",
            "Zilele 4–5 – Membrana SBS cu ardezie termosudată, etanșarea racordurilor (doar pe vreme uscată, suport uscat).",
            "Zilele 6–8 – Glet, șlefuire, amorsă și lavabil în 2 straturi la plafon.",
            "Zilele 9–10 – Remedieri, evacuarea deșeurilor, curățenia, recepția la terminarea lucrărilor.",
        ],
        "materiale": [
            "membrană bituminoasă ", Y("SBS min. 4 mm, armătură poliester, cu ardezie (Sika / Icopal / Bauder sau "
            "echivalent)"), "; amorsă bituminoasă cu solvent; bandă bitum-aluminiu și mastic pentru racorduri; punte de "
            "aderență pentru beton (Ceresit CT 19 sau echivalent); mortar tinci Ceresit CT 29; glet de finisaj; amorsă și "
            "vopsea lavabilă albă de interior.",
        ],
        "f3": [
            ("1. Reparația hidroizolației acoperișului – 30 mp", [
                ("1.1", "Delimitarea zonei, verificarea hidroizolației existente, îndepărtarea controlată a porțiunilor "
                        "desprinse/neaderente și curățarea mecanică a suprafeței", "mp", 30),
                ("1.2", "Repararea locală a defectelor superficiale ale suportului (mortar de reparații), uscare", "mp", 30),
                ("1.3", "Amorsarea suportului cu amorsă bituminoasă", "mp", 30),
                ("1.4", "Membrană bituminoasă SBS min. 4 mm, armătură poliester, cu ardezie (protecție UV), termosudată, "
                        "cu suprapuneri continue", "mp", 30),
                ("1.5", "Etanșarea îmbinărilor, marginilor și racordurilor la hidroizolația existentă și la elementele din "
                        "perimetru (bandă bitum-aluminiu + mastic)", "ml", 25),
            ]),
            ("2. Reparația plafonului holului – 15 mp", [
                ("2.1", "Delimitarea și protejarea perimetrului de lucru (pardoseli, tâmplărie, echipamente)", "mp", 15),
                ("2.2", "Îndepărtarea controlată a tencuielii și finisajelor neaderente până la suportul din beton, "
                        "colectarea resturilor", "mp", 15),
                ("2.3", "Curățarea mecanică și asperizarea betonului, aplicarea punții de aderență", "mp", 15),
                ("2.4", "Refacerea stratului de tinci pentru interior, grosime max. 1 cm", "mp", 15),
                ("2.5", "Glet de finisare, șlefuire și racordare la finisajele existente", "mp", 15),
                ("2.6", "Amorsă pentru zugrăveli și vopsea lavabilă albă de interior în două straturi", "mp", 15),
                ("2.7", "Platformă / schelă mobilă de interior pentru lucrul la plafon (închiriere 3 zile)", "buc", 1),
            ]),
            ("3. Transport, deșeuri, predarea amplasamentului", [
                ("3.1", "Transportul materialelor și deplasarea echipei Buzău – Câmpina (3 drumuri dus-întors)", "ans.", 1),
                ("3.2", "Colectarea, încărcarea, transportul și predarea deșeurilor la operatori autorizați; curățenia "
                        "finală", "ans.", 1),
            ]),
        ],
        "note_f3": "Sursa: Caietul de sarcini nr. 5714/23.11.2026 (Școala Gimnazială Centrală Câmpina) – cantități "
                   "estimate 30 mp hidroizolație acoperiș și 15 mp reparație plafon; valoare estimată 9.917,36 lei fără "
                   "TVA. Documentația nu are listă de cantități – articolele de mai sus sunt defalcarea BILZI a "
                   "operațiilor din caiet. Fără cerințe de experiență, cifră de afaceri sau ISO. Garanție lucrări 24 luni, "
                   "GBE 5%. Contact: ing. Popa Eugen, 0736 170 588.",
    },
    "termocentrale": {
        "fisier": "ADV1559315_Termocentrale_Constanta_hidroizolatie_vestiare",
        "valabilitate": "60 (șaizeci)",
        "lege99": True,
        "titlu": "Lucrări de refacere izolație hidrofugă la clădiri industriale",
        "autoritate": "TERMOCENTRALE CONSTANȚA S.R.L.",
        "autoritate_scurt": "Termocentrale Constanța S.R.L.",
        "email_depunere": "achizitii@cetpalas.ro (oferta în format PDF)",
        "nr_anunt": "ADV1559315",
        "data_anunt": "24.11.2026",
        "termen": "27.11.2026",
        "ora": "23:30",
        "cpv": "45261310-0 – Lucrări de hidroizolare",
        "valoare": 55000.00,
        "amplasament": "Termocentrale Constanța S.R.L., B-dul Aurel Vlaicu nr. 123, Constanța – Clădirea Extindere Cameră "
                       "de Comandă și vestiare personal exploatare, Secția Chimică (planșeu la +5 m, cca. 600 mp)",
        "procedura": "achiziție directă (sectorială)",
        "durata": "maximum 15 (cincisprezece) zile lucrătoare, începând cu ziua următoare emiterii ordinului de începere "
                  "a lucrărilor",
        "garantie": "60",
        "catalog": False,
        "decizie": Y("Costache Laurențiu (Director General) și persoanele din Compartimentul Achiziții (Tatiana Bangal) – "
                     "lista completă se cere la achizitii@cetpalas.ro"),
        "experienta": False, "acces": False, "vizita": False,
        "extra": [("decl_asumare_caiet", "Declarație privind asumarea cerințelor din caietul de sarcini"),
                  ("decl_garantie", "Declarație privind perioada de garanție a lucrărilor (5 ani)")],
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Execuție, calitate, SSM-SU-PM, convenția cu beneficiarul"],
            ["Hidroizolatori (montatori membrane termosudabile)", Y("2"), "Resudare zone umflate, membrană SBS 3 mm, "
             "racorduri, bandă Aluband"],
            ["Lăcătuș / tinichigiu", Y("1"), "Montaj profile Z din tablă 1,5 mm și pervaze (wassernas)"],
            ["Muncitor necalificat", Y("1"), "Curățare, ridicarea materialelor la +5 m, deșeuri"],
        ],
        "utilaje": [
            "autoutilitară pentru echipă și scule; camion pentru materiale (Buzău – Constanța);",
            "arzătoare cu propan și butelii, role de presare, aparat cu aer cald pentru detalii; stingătoare la fiecare "
            "punct de lucru cu flacără (zona are închideri din fibră de sticlă inflamabilă – se protejează cu plăci/pături "
            "ignifuge pe durata termosudării);",
            "rotopercutor, mașini de înșurubat, polizor unghiular, foarfeci pentru tablă; profilele Z se fasonează la "
            "abkant în atelier;",
            "scripete / automacara pentru ridicarea materialelor pe acoperiș (+5 m) doar prin locurile indicate de "
            "beneficiar;",
            "echipamente individuale de protecție, hamuri și linii de ancorare pentru lucrul la margine.",
        ],
        "distanta": "cca. 230 km (Buzău – Slobozia – Constanța)",
        "saptamani": 3,
        "durata_scurt": "15 zile lucrătoare (3 săptămâni)",
        "lucrari": [
            "inspectarea suprafeței (600 mp), secționarea zonelor umflate și încrețite ale membranei existente și "
            "resudarea lor cu flacăra pe suport; curățarea suprafeței;",
            "profile metalice în formă de Z din tablă zincată 1,5 mm (desfășurată 60–70 cm), 150 ml, prinse de "
            "structura metalică de susținere a închiderii din fibră de sticlă și de placa de bază, pentru etanșarea "
            "racordului cu suprafața orizontală;",
            "pervaze (wassernas) din tablă pe conturul clădirii, 75 ml, fixate cu holșuruburi; în total cca. 600 de "
            "holșuruburi/ancore pentru profile și pervaze;",
            "hidroizolație nouă peste stratul existent: membrană flexibilă din bitum elastomeric (SBS) armată cu voal "
            "poliester nețesut, film termofuzibil pe ambele fețe, 3 mm, flexibilitate la rece -16 °C, stabilitate la "
            "cald 100 °C, aplicată continuu, uniform, aderent, fără bășici sau încrețituri (600 mp), cu întoarceri peste "
            "profilele Z și pervaze;",
            "etanșarea racordurilor cu benzi Aluband (bitum-aluminiu), cca. 150 ml;",
            "ridicarea materialelor pe acoperiș (+5 m) prin locurile indicate de beneficiar, evacuarea și transportul "
            "reziduurilor și decopertărilor; lucrul doar la temperaturi între 10 și 30 °C.",
        ],
        "etape": [
            "Etapa 1 – Convenția SSM-SU-PM, ordinul de începere, predarea amplasamentului; aprovizionarea, ridicarea "
            "materialelor la +5 m.",
            "Etapa 2 – Inspectarea suprafeței, secționarea și resudarea zonelor umflate; curățarea.",
            "Etapa 3 – Montajul profilelor Z (150 ml) și al pervazelor wassernas (75 ml).",
            "Etapa 4 – Membrana SBS 3 mm termosudată pe zone (recepție pe faze, la indicația beneficiarului); bandă Aluband "
            "la racorduri.",
            "Etapa 5 – Verificarea etanșeității, remedieri, evacuarea deșeurilor, recepția la terminarea lucrărilor.",
        ],
        "materiale": [
            "membrană bituminoasă ", Y("SBS 3 mm, voal poliester nețesut, film termofuzibil pe ambele fețe, "
            "flexibilitate la rece -16 °C, stabilitate la cald 100 °C (Sika / Icopal / Bauder / General Membrane sau "
            "echivalent, cu agrement tehnic)"), "; tablă zincată 1,5 mm fasonată în profile Z; tablă prevopsită 0,50 mm "
            "(BILKA) pentru pervaze; holșuruburi cu dibluri metalice; bandă Aluband (bitum-aluminiu); mastic "
            "poliuretanic; propan.",
        ],
        "f3": [
            ("Refacere hidroizolație – zona vestiare Secția Chimică", [
                ("1", "Inspectarea suprafeței, secționarea zonelor umflate/încrețite ale membranei existente și resudarea "
                      "lor cu flacăra pe suport; curățare și amorsare locală", "mp", 600),
                ("2", "Profile Z din tablă zincată 1,5 mm, desfășurată 60–70 cm, fasonate la abkant, montate pe "
                      "structura metalică a închiderii din fibră de sticlă și pe placa de bază", "ml", 150),
                ("3", "Pervaz (wassernas) din tablă pe conturul clădirii, fixat cu holșuruburi", "ml", 75),
                ("4", "Hidroizolație cu membrană SBS 3 mm armată cu voal poliester, termosudată peste hidroizolația "
                      "existentă, inclusiv întoarceri și racorduri", "mp", 600),
                ("5", "Etanșarea racordurilor cu bandă Aluband (bitum-aluminiu)", "ml", 150),
                ("6", "Ridicarea materialelor pe acoperiș (+5 m) prin locurile indicate de beneficiar", "ans.", 1),
                ("7", "Evacuarea și transportul reziduurilor și decopertărilor la depozit autorizat", "ans.", 1),
                ("8", "Transportul materialelor Buzău – Constanța, deplasarea și cazarea echipei", "ans.", 1),
            ]),
        ],
        "note_f3": "Sursa: Caietul de sarcini nr. 6649/19.11.2026 (Termocentrale Constanța S.R.L.) – 600 mp membrană "
                   "bituminoasă peste hidroizolația existentă, profile Z 150 ml (cap. III; cap. II indică 145 ml), "
                   "wassernas 75 ml, cca. 600 holșuruburi, bandă Aluband cca. 150 ml. Achiziție directă sectorială "
                   "(Legea nr. 99/2016), prețul cel mai scăzut; singura cerință de calificare: certificat ONRC. Oferta "
                   "financiară = Formularul 1 + deviz cu cantități, consumuri de materiale, manoperă, utilaje, transport, "
                   "CAM, cheltuieli indirecte și profit (foile F3, Analiza, C6–C9). Garanție lucrări 5 ani, termen 15 "
                   "zile lucrătoare, plată la 30 de zile. Vizită opțională: cerere la mihai.bucineanu@cetpalas.ro cu "
                   "min. 1 zi lucrătoare înainte.",
    },
})


LICITATII.update({
    "depabd": {
        "fisier": "ADV1561120_DGEP_Bucuresti_acoperis_corp_B",
        "valabilitate": "30 (treizeci)",
        "titlu": "Lucrări de reparații la acoperișul corpului B al imobilului administrat de Direcția Generală pentru "
                 "Evidența Persoanelor",
        "autoritate": "MINISTERUL AFACERILOR INTERNE – DIRECȚIA GENERALĂ PENTRU EVIDENȚA PERSOANELOR",
        "autoritate_scurt": "D.G.E.P. București (MAI)",
        "email_depunere": "achizitii.depabd@mai.gov.ro",
        "nr_anunt": "ADV1561120",
        "data_anunt": "09.12.2026",
        "termen": "11.12.2026",
        "ora": "11:00",
        "cpv": "45261900-3 – Lucrări de reparare și de întreținere de acoperișuri",
        "valoare": 264000.00,
        "amplasament": "Imobilul D.G.E.P., str. Obcina Mare nr. 2, sector 6, municipiul București – Corpul B (clădire "
                       "Corp A/B, nr. cadastru intern 65-01-01, edificată în 1965, regim de înălțime Dp+P+3E, acoperiș "
                       "tip șarpantă)",
        "procedura": "cumpărare directă",
        "durata": "maximum 10 (zece) zile calendaristice de la ordinul de începere și predarea amplasamentului",
        "garantie": "60",
        "catalog": False,
        "decizie": Y("Chestor de poliție Ion-Dănuț Crăciun (p. Director general), Comisar-șef de poliție Nicoleta-Daniela "
                     "Ene (Director general adjunct), Comisar-șef de poliție Eduard-Ionuț Soare (Șef Serviciu Logistic), "
                     "Pârvu Mioara (achiziții) – din caietul de sarcini nr. 4953405/08.12.2026 și din anunț; restul "
                     "persoanelor se cer la achizitii.depabd@mai.gov.ro"),
        "experienta": False, "acces": True, "vizita": False,
        "anexa_detaliata": True,
        "anexa_titlu": "FORMULAR F1 – CENTRALIZATORUL CHELTUIELILOR (ANEXĂ LA FORMULARUL DE OFERTĂ)",
        "extra": [("decl_asumare_caiet", "Declarație privind asumarea cerințelor din caietul de sarcini"),
                  ("decl_garantie", "Declarație privind perioada de garanție a lucrărilor (60 de luni)")],
        "opis_extra": ["Fișe tehnice / declarații de performanță: tablă prefălțuită BILKA Retro Plus 0,50 mm, membrană "
                       "anticondens, sistem pluvial BILKA (anexate)"],
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Execuție, calitate, SSM, protecția zilnică a zonelor "
             "decopertate, legătura cu Serviciul Logistic"],
            ["Dulgheri", Y("2"), "Verificarea șarpantei, înlocuirea asterelei (150 mp), ancoraje contra smulgerii, pazie"],
            ["Montatori învelitori / tinichigii", Y("5"), "Membrană, tablă prefălțuită, coame, șorțuri, racorduri, "
             "sistem pluvial"],
            ["Muncitori necalificați", Y("4"), "Demontare, coborâre controlată, deșeuri, prelate, manipulare materiale"],
        ],
        "utilaje": [
            "autocamion pentru materiale (Buzău – București) și autoutilitară pentru echipă și scule;",
            "nacelă / platformă autoridicătoare 18–20 m cu operator pentru streașini, jgheaburi și burlane (fațadă P+3E);",
            "macara / automacara pentru ridicarea paleților de tablă pe acoperiș; tobogan închis pentru coborârea "
            "deșeurilor în container (fără aruncare de la înălțime);",
            "fierăstraie circulare, mașini de înșurubat, foarfeci și clești de fălțuit, abkant portabil pentru "
            "accesorii, mașină de fălțuit;",
            "prelate armate pentru închiderea zilnică a zonelor decopertate; linii de ancorare, hamuri, plase de "
            "protecție și semnalizare;",
        ],
        "distanta": "cca. 115 km (Buzău – București)",
        "saptamani": 2,
        "durata_scurt": "10 zile calendaristice (2 săptămâni)",
        "lucrari": [
            "demontarea integrală a învelitorii existente din tablă zincată fălțuită (cca. 700 mp), inclusiv stratul de "
            "carton bituminos, coamele, șorțurile, racordurile și elementele de prindere; coborârea controlată a "
            "materialelor, inventarierea și predarea materialelor recuperabile beneficiarului;",
            "verificarea șarpantei și a asterelei după decopertare, înlocuirea porțiunilor de astereală deteriorată cu "
            "scânduri de rășinoase de 24 mm, tratate (cca. 150 mp), și remedierea fixărilor șarpantei cu piese contra "
            "smulgerii la căpriori, pe elementele pe care se sprijină și la popi;",
            "membrană de protecție anticondens, impermeabilă la apă și permeabilă la vapori, pe întreaga suprafață "
            "(700 mp), cu suprapunerile și racordurile prescrise de producător;",
            "învelitoare nouă din tablă de oțel zincată și prevopsită, prefălțuită, gri, 0,50 mm (BILKA Retro Plus sau "
            "echivalent), cu cleme ascunse, coame, dolii, șorțuri de streașină, profile de închidere, racorduri, "
            "garnituri și parazăpezi;",
            "înlocuirea integrală a sistemului pluvial cu jgheaburi, burlane, racorduri, coturi, colțare, capace, "
            "cârlige și brățări din tablă zincată prevopsită gri, dimensionat după suprafața acoperișului;",
            "refacerea paziei afectate la corpul A (cca. 6 ml); protecția provizorie zilnică a zonelor decopertate; "
            "colectarea, transportul și predarea deșeurilor la operatori autorizați, cu documente justificative.",
        ],
        "etape": [
            "Ziua 1 – Ordinul de începere, predarea amplasamentului, organizarea de șantier, delimitarea zonelor de risc, "
            "aprovizionarea și ridicarea materialelor pe acoperiș.",
            "Zilele 2–6 – Pe tronsoane (cca. 140–175 mp/zi): demontarea învelitoarei și a cartonului bituminos, "
            "verificarea șarpantei, înlocuirea asterelei, ancorajele, membrana și învelitoarea prefălțuită – fiecare "
            "tronson închis în aceeași zi; prelate pe timp de noapte sau ploaie.",
            "Zilele 6–8 – Coame, dolii, șorțuri, racorduri la coșuri și pereți, parazăpezi; pazia de la corpul A.",
            "Zilele 7–9 – Demontarea și montarea sistemului pluvial cu nacela; verificarea scurgerii.",
            "Ziua 10 – Verificarea etanșeității, remedieri, evacuarea deșeurilor, curățenia, recepția la terminarea "
            "lucrărilor.",
        ],
        "materiale": [
            "tablă prefălțuită ", Y("BILKA Retro Plus mat 0,50 mm, oțel zincat prevopsit, gri (RAL 7024 / 7016 – "
            "nuanța se confirmă cu beneficiarul)"), "; accesorii BILKA din aceeași tablă (coame, dolii, borduri de "
            "streașină și fronton, opritori de zăpadă); membrană anticondens min. 120 g/mp, permeabilă la vapori; "
            "scândură de rășinoase 24 mm tratată fungicid/insecticid; colțare și benzi perforate zincate pentru "
            "ancorarea căpriorilor; sistem pluvial BILKA jgheab 125 / burlan 90 gri; șuruburi autoforante cu "
            "garnitură EPDM, mastic poliuretanic, bandă de coamă.",
        ],
        "f3": [
            ("Deviz – învelitoare 700 mp (lista preliminară a cantităților din caietul de sarcini)", [
                ("1", "Demontare învelitoare din tablă zincată fălțuită și carton bituminos, inclusiv elemente de "
                      "prindere, coame, șorțuri și racorduri; coborâre controlată", "mp", 700),
                ("2", "Desfacere și înlocuire astereală deteriorată cu scânduri de rășinoase 24 mm, tratate", "mp", 150),
                ("3", "Furnizare și montare învelitoare din tablă zincată prevopsită prefălțuită, gri, 0,50 mm, cu "
                      "cleme ascunse", "mp", 700),
                ("4", "Furnizare și montare membrană de protecție anticondens, impermeabilă la apă, permeabilă la "
                      "vapori", "mp", 700),
                ("5", "Coame, dolii, șorțuri de streașină, profile de închidere, racorduri, parazăpezi, accesorii și "
                      "fixări (cca. 80 ml coame, 110 ml streașini, 20 ml dolii/racorduri)", "ans.", 1),
                ("6", "Sistem pluvial nou din tablă zincată prevopsită gri: demontare sistem existent, jgheab 125 mm "
                      "(cca. 110 ml), burlane 90 mm (cca. 8 × 15 m), racorduri, coturi, colțare, capace, cârlige, "
                      "brățări", "ans.", 1),
                ("7", "Remediere fixări șarpantă – piese de fixare contra smulgerii la căpriori, pe elementele de "
                      "sprijin și la popi, completări de lemn", "ans.", 1),
                ("8", "Refacere pazie corp A", "ml", 6),
                ("9", "Organizare de șantier, acces la înălțime (nacelă, macara) și protecții provizorii (prelate, "
                      "linii de ancorare), transportul materialelor și deplasarea echipei", "ans.", 1),
                ("10", "Manipulare, transport și predare deșeuri la operatori autorizați (container, tobogan), "
                       "curățenia finală", "ans.", 1),
            ]),
        ],
        "note_f3": "Sursa: Caietul de sarcini nr. 4953405/08.12.2026 al D.G.E.P. (MAI) și Devizul estimativ din "
                   "07.12.2026 (valoare estimată 264.000 lei fără TVA): 700 mp învelitoare, 150 mp astereală; pozițiile "
                   "5–10 sunt globale în caiet – cantitățile din denumire sunt estimarea BILZI (de confirmat la "
                   "vizita recomandată, programare la Serviciul Logistic, tel. 021 413 55 59). Cumpărare directă, "
                   "prețul cel mai scăzut; fără cerințe de experiență, cifră de afaceri sau ISO. Garanție 60 luni, GBE "
                   "5%, plata la 10 zile. Oferta pe e-mail la achizitii.depabd@mai.gov.ro până la 11.12.2026 ora 11:00.",
    },
})

LICITATII.update({
    "cfr_rad": {
        "fisier": "SCN1183043_CFR_Calatori_Bucuresti_acoperis_hala_RAD",
        "valabilitate": "120 (o sută douăzeci)",
        "titlu": "Reabilitare acoperiș hala RAD + anexele sale la Depoul București Călători",
        "autoritate": "SNTFC „CFR CĂLĂTORI” S.A. – Sucursala Regională de Transport Feroviar de Călători București",
        "autoritate_scurt": "S.R.T.F.C. București",
        "email_depunere": "depunere online în SEAP (procedura simplificată SCN1183043)",
        "nr_anunt": "SCN1183043",
        "data_anunt": "16.12.2026",
        "termen": "04.01.2027",
        "ora": "15:00",
        "cpv": "45261900-3 – Lucrări de reparare și de întreținere de acoperișuri",
        "valoare": 881247.74,
        "amplasament": "Depoul București Călători – hala RAD (corp nou din beton armat și corp vechi cu structură "
                       "metalică) și anexele: birou maistru/analiză/magazie/atelier electric (C3), punct trafo (C4), "
                       "corpurile C5 și C6 – conform Proiectului tehnic nr. 509/2025",
        "procedura": "procedură simplificată (Legea nr. 99/2016)",
        "sectorial": True,
        "durata": "120 (o sută douăzeci) de zile calendaristice de la data prevăzută în ordinul de începere",
        "garantie": Y("36"),
        "catalog": False,
        "decizie": Y("Ciprian Ștefan Franculescu – Director; Iuliana Talpiga – Șef Serviciu O.T.D. și IT; Magdalena "
                     "Manaila – Șef Serviciu Aprovizionare, Achiziții și Administrativ; Cornel Niculescu – întocmit "
                     "documentația (din Documentația de atribuire nr. BC5/7/3235/03.12.2026); restul persoanelor se "
                     "cer entității contractante"),
        "experienta": False, "acces": False, "vizita": True,
        "anexa_detaliata": True,
        "anexa_titlu": "ANEXĂ LA FORMULARUL DE PROPUNERE FINANCIARĂ – CENTRALIZATOR DE PREȚURI PE POZIȚII",
        "extra": [("decl_asumare_caiet", "Declarație privind asumarea cerințelor din Proiectul tehnic nr. 509/2025"),
                  ("consimtamant", "Declarație privind acordul prelucrării datelor cu caracter personal (GDPR)")],
        "opis_extra": ["Formularul de propunere tehnică (tabel cerință – mod de îndeplinire, Cap. 1, 1.1, 1.2 și F3)",
                       "Convențiile SSM (Anexa 4), AII (Anexa 5) și mediu (Anexa 6) – semnate (se semnează la contract)",
                       "Fișe tehnice: membrane SBS (Sika BituSeal T-660 MG sau echivalent), XPS 100 mm, policarbonat "
                       "compact 8 mm, sistem pluvial titan-zinc"],
        "personal": [
            ["Șef de șantier / responsabil tehnic cu execuția (RTE – contractat)", "1",
             "Conducerea lucrării, calitate, legătura cu dirigintele de șantier, procese-verbale de lucrări ascunse"],
            ["Responsabil SSM / PSI", "1", "Instruire, permise de lucru la înălțime și cu foc deschis în depou"],
            ["Montatori învelitori / tinichigii / hidroizolatori", Y("5"),
             "Membrane SBS, tablă, șorțuri, glafuri, jgheaburi și burlane titan-zinc"],
            ["Lăcătuși / sudori", Y("3"), "Pane-distanțieri L120×80×8, confecții metalice, scara pisică"],
            ["Dulgheri", Y("2"), "Astereală ignifugată corp vechi (931 mp)"],
            ["Sablatori / vopsitori", Y("2"), "Sablare, grunduire și vopsire structură metalică (623 mp)"],
            ["Muncitori necalificați", Y("4"), "Demontări, manipulare, deșeuri, curățenie"],
        ],
        "utilaje": [
            "automacara 20 t cu operator (10 zile, conform F3) pentru ridicarea tablei, a profilelor și a paleților;",
            "schelă metalică tubulară cu plasă de protecție (400 mp) și linii de ancorare pe acoperiș;",
            "instalație de sablare cu compresor, pistoale airless pentru vopsire, aparate de sudură, flexuri;",
            "arzătoare cu propan pentru membrane, abkant și mașini de fălțuit pentru tinichigerie;",
            "autocamion pentru materiale (Buzău – București) și autoutilitară pentru echipă și scule; containere "
            "pentru deșeuri.",
        ],
        "distanta": "cca. 115 km (Buzău – București)",
        "saptamani": 17,
        "durata_scurt": "120 zile calendaristice (17 săptămâni)",
        "lucrari": [
            "C1 – corp nou (beton armat): demontarea tablei cutate (665 mp), amorsă și hidroizolație din membrane SBS "
            "în două straturi (autoadeziv + strat cu ardezie, Sika BituSeal T-660 MG sau echivalent), policarbonat "
            "compact 8 mm la ferestre (107,52 mp), glafuri din tablă vopsită, reparații de tencuieli, jgheaburi și "
            "burlane din titan-zinc, repararea scării pisică;",
            "C2 – corp vechi (structură metalică): demontarea tablei lise și a asterelei (931,62 mp), astereală nouă din "
            "lemn ignifugat, învelitoare din tablă de 2 mm, șorțuri, jgheab ascuns, jgheaburi și burlane titan-zinc, "
            "curățarea burlanelor recuperabile, policarbonat compact în locul sticlei armate (130,40 mp);",
            "C3–C6 – anexe: desfacerea hidroizolației, șapă de pantă, barieră de vapori, termoizolație XPS 100 mm cu "
            "pantă de 6%, hidroizolație SBS în două straturi, rigolă metalică, glafuri, jgheaburi și burlane titan-zinc, "
            "tratament cu mastic la C6;",
            "lucrări comune: schelă tubulară cu plasă (400 mp), automacara (10 zile), pane-distanțieri L120×80×8 "
            "sudate (6.607,77 kg), sablarea, grunduirea și vopsirea structurii metalice (622,80 mp), confecții "
            "metalice (3.303,89 kg), transportul materialelor (39,94 t).",
        ],
        "etape": [
            "Etapa 0 – Vizitarea obligatorie a amplasamentului înainte de ofertare (persoana de contact Tudor Botezatu, "
            "tel. 0372 711 378) și verificarea cantităților din F3.",
            "Săptămânile 1–2 – Ordinul de începere, predarea amplasamentului, organizarea de șantier, permise de lucru "
            "în depou, schela și liniile de ancorare; aprovizionarea.",
            "Săptămânile 2–8 – Corpul vechi C2: demontări pe tronsoane, sablare și vopsire structură, pane-distanțieri, "
            "confecții metalice, astereală ignifugată, tablă 2 mm, jgheab ascuns – fiecare tronson închis în aceeași zi.",
            "Săptămânile 6–11 – Corpul nou C1: demontare tablă cutată, amorsă, membrane SBS, policarbonat, glafuri, "
            "tencuieli, scara pisică.",
            "Săptămânile 10–15 – Anexele C3–C6: desfaceri, șapă, barieră de vapori, XPS, membrane, rigole, burlane.",
            "Săptămânile 14–17 – Jgheaburi și burlane titan-zinc, verificarea etanșeității, remedieri, evacuarea "
            "deșeurilor, curățenie, recepția la terminarea lucrărilor.",
        ],
        "materiale": [
            "membrane bituminoase SBS ", Y("Sika BituSeal T-660 MG (-20 °C) HR cu ardezie + strat inferior autoadeziv "
            "(sau echivalent)"), "; amorsă bituminoasă; barieră de vapori cu inserție de aluminiu; polistiren "
            "extrudat XPS 100 mm; tablă de oțel 2 mm zincată; scândură de rășinoase tratată ignifug; jgheaburi și "
            "burlane din titan-zinc 0,7 mm; policarbonat compact transparent 8 mm cu protecție UV; profile laminate "
            "S235 (L120×80×8); grund anticoroziv și email; tablă vopsită în câmp electrostatic pentru glafuri și "
            "șorțuri; mortar M100T; rigolă metalică 400 mm cu grătar.",
        ],
        "f3": [
            ("C1. Hala RAD – corp nou (corp din beton armat)", [
                ("C1.1", "Reparații locale de tencuieli exterioare la fațadă, mortar M100T 1,5 cm (5% din fațadă)", "mp", 63.00),
                ("C1.2", "Demontare tablă cutată existentă pe acoperiș", "mp", 665.00),
                ("C1.3", "Aplicarea amorsei cu bitum pe suprafețe orizontale și verticale", "mp", 665.00),
                ("C1.4", "Hidroizolație membrane bituminoase dublu strat protejată cu ardezie (strat inferior SBS "
                         "autoadeziv + strat superior SBS armat poliester cu ardezie – Sika BituSeal T-660 MG sau "
                         "echivalent)", "mp", 665.00),
                ("C1.5", "Înlocuire foi de geam afectate cu policarbonat compact 8 mm (48 ferestre, 96 foi)", "mp", 107.52),
                ("C1.6", "Glafuri exterioare din tablă vopsită în câmp electrostatic, lățime 25 cm", "ml", 48.00),
                ("C1.7", "Reparații locale de tencuieli exterioare la glafuri și spaleți, mortar M100T 1,5 cm", "mp", 9.60),
                ("C1.8", "Desfacere jgheaburi și burlane", "ml", 100.00),
                ("C1.9", "Jgheaburi titan-zinc (sistem complet)", "ml", 46.80),
                ("C1.10", "Burlane titan-zinc (sistem complet)", "ml", 53.20),
                ("C1.11", "Reparare scară „pisică” existentă (inele de protecție, prinderi de structură)", "kg", 750.00),
            ]),
            ("C2. Hala RAD – corp vechi (structură metalică)", [
                ("C2.1", "Demontare tablă lisă existentă pe acoperiș", "mp", 931.62),
                ("C2.2", "Demontare astereală acoperiș", "mp", 931.62),
                ("C2.3", "Procurare și montare astereală acoperiș din lemn ignifugat, inclusiv material mărunt", "mp", 931.62),
                ("C2.4", "Procurare și montare tablă 2 mm, inclusiv material mărunt, organe de asamblare, accesorii, "
                         "flashing", "mp", 931.62),
                ("C2.5", "Închidere învelitoare cu șorțuri din tablă metalică (L = 200 mm)", "ml", 265.62),
                ("C2.6", "Demontare burlane, jgheaburi, accesorii existente sistem de drenaj (40%)", "ml", 52.00),
                ("C2.7", "Realizare sistem de drenaj ape pluviale cu jgheab ascuns", "ml", 156.35),
                ("C2.8", "Jgheaburi titan-zinc (sistem complet)", "ml", 130.00),
                ("C2.9", "Burlane titan-zinc (sistem complet)", "ml", 156.35),
                ("C2.10", "Curățare burlane existente (60% recuperabile)", "ml", 93.60),
                ("C2.11", "Înlocuire sticlă armată cu panouri policarbonat compact transparent 8 mm (40%)", "mp", 130.40),
            ]),
            ("C3. Anexă birou maistru, birou analiză, magazie materiale, atelier electric", [
                ("C3.1", "Desfacere strat hidroizolant", "mp", 68.50),
                ("C3.2", "Șapă de pantă de beton 50 mm", "mp", 45.87),
                ("C3.3", "Aplicarea amorsei cu bitum pe suprafețe orizontale și verticale", "mp", 107.02),
                ("C3.4", "Barieră de vapori suprafețe orizontale și verticale", "mp", 68.50),
                ("C3.5", "Termoizolare cu polistiren extrudat XPS 100 mm și rectificarea pantei la 6% cu rigolă "
                         "centrală", "mp", 68.50),
                ("C3.6", "Hidroizolație membrane bituminoase dublu strat protejată cu ardezie (Sika BituSeal T-660 MG "
                         "sau echivalent)", "mp", 107.02),
                ("C3.7", "Rigolă metalică cu plasă încorporată 400 mm", "ml", 12.38),
                ("C3.8", "Jgheaburi din tablă titan-zinc (sistem complet)", "ml", 6.90),
                ("C3.9", "Burlane titan-zinc (sistem complet)", "ml", 4.62),
            ]),
            ("C4. Punct trafo", [
                ("C4.1", "Aplicarea amorsei cu bitum pe suprafețe orizontale și verticale", "mp", 120.39),
                ("C4.2", "Barieră de vapori suprafețe orizontale și verticale", "mp", 99.17),
                ("C4.3", "Termoizolare cu polistiren extrudat XPS 100 mm și rectificarea pantei la 6% cu rigolă "
                         "centrală", "mp", 99.17),
                ("C4.4", "Hidroizolație membrane bituminoase dublu strat protejată cu ardezie (Sika BituSeal T-660 MG "
                         "sau echivalent)", "mp", 120.39),
                ("C4.5", "Perforare perete atic pentru trecere burlan", "mc", 1.15),
                ("C4.6", "Burlane titan-zinc (sistem complet)", "ml", 10.46),
                ("C4.7", "Procurare și montare elemente de asamblare demontabile (șuruburi, piulițe)", "kg", 50.00),
                ("C4.8", "Glafuri exterioare din tablă vopsită în câmp electrostatic, lățime 25 cm", "ml", 42.44),
            ]),
            ("C5. Corp C5", [
                ("C5.1", "Desfacere strat hidroizolant atic", "mp", 167.23),
                ("C5.2", "Aplicarea amorsei cu bitum pe suprafețe orizontale și verticale", "mp", 183.43),
                ("C5.3", "Termoizolare cu polistiren extrudat XPS 100 mm și rectificarea pantei la 6% cu rigolă "
                         "centrală", "mp", 167.23),
                ("C5.4", "Barieră de vapori suprafețe orizontale și verticale", "mp", 183.43),
                ("C5.5", "Hidroizolație membrane bituminoase dublu strat protejată cu ardezie (Sika BituSeal T-660 MG "
                         "sau echivalent)", "mp", 183.43),
                ("C5.6", "Jgheaburi titan-zinc (sistem complet)", "ml", 11.06),
                ("C5.7", "Burlane titan-zinc (sistem complet)", "ml", 10.80),
            ]),
            ("C6. Corp C6", [
                ("C6.1", "Curățarea învelitorii existente și tratarea cu mastic pentru membrane bituminoase a fisurilor "
                         "și exfolierilor", "mp", 54.57),
                ("C6.2", "Jgheaburi titan-zinc (sistem complet)", "ml", 7.40),
                ("C6.3", "Burlane titan-zinc (sistem complet)", "ml", 7.78),
            ]),
            ("Lucrări comune – schelă, utilaje, transport, structură metalică", [
                ("G.1", "Schelă metalică tubulară (montare, demontare, transport, utilizare)", "mp", 400.00),
                ("G.2", "Plasă de protecție schelă", "mp", 400.00),
                ("G.3", "Macara", "zile", 10.00),
                ("G.4", "Transportul materialelor – transport auto", "t", 39.94),
                ("G.5", "Procurare și montare pane (distanțieri) L120×80×8 mm, sudate de panele existente", "kg", 6607.77),
                ("G.6", "Sablarea structurii metalice", "mp", 622.80),
                ("G.7", "Grunduirea și vopsirea structurii metalice", "mp", 622.80),
                ("G.8", "Confecții metalice (reparații structură metalică, înlocuire/adăugare elemente, accesorii "
                        "jgheab etc.)", "kg", 3303.89),
            ]),
        ],
        "note_f3": "Sursa: Formularul F3 din Documentația de atribuire nr. BC5/7/3235/03.12.2026 – Proiectul tehnic "
                   "nr. 509/2025 (S.R.T.F.C. București), anunț SCN1183043, valoare estimată 881.247,74 lei fără TVA. "
                   "La C2.4 U.M. lipsește în F3 – s-a considerat mp (931,62 mp, ca la C2.1–C2.3); de clarificat în SEAP. "
                   "Vizitarea amplasamentului este OBLIGATORIE (Tudor Botezatu, tel. 0372 711 378). Procedură "
                   "simplificată, prețul cel mai scăzut; fără cerințe de experiență, cifră de afaceri sau ISO. Garanție "
                   "de participare 8.812 lei (valabilă 4 luni), GBE 10%, plata la 60 de zile, durata 120 de zile. "
                   "Planșele (Planse-semnat.rar, 37 MB) nu au putut fi deschise automat – de verificat.",
    },
})


# ---------------------------------------------------------------- licitații 23.12.2026
LICITATII.update({
    "cfr_admin": {
        "fisier": "SCN1183295_CFR_Calatori_Bucuresti_cladire_administrativa",
        "valabilitate": "90 (nouăzeci)",
        "titlu": "Modernizare acoperiș și refacere sistem evacuare ape pluviale Clădire administrativă + dormitor "
                 "mecanici la Depoul București Călători",
        "autoritate": "SNTFC „CFR CĂLĂTORI” S.A. – Sucursala Regională de Transport Feroviar de Călători București",
        "autoritate_scurt": "S.R.T.F.C. București",
        "email_depunere": "depunere online în SEAP (procedura simplificată SCN1183295, nr. referință SRTFCBUC53/2026)",
        "nr_anunt": "SCN1183295",
        "data_anunt": "22.12.2026",
        "termen": "11.01.2027",
        "ora": "15:00",
        "cpv": "45261310-0 – Lucrări de hidroizolare",
        "valoare": 492235.64,
        "amplasament": "Depoul București Călători, Calea Griviței nr. 347, sector 1, București",
        "procedura": "procedură simplificată (Legea nr. 99/2016)",
        "sectorial": True,
        "durata": "90 (nouăzeci) de zile calendaristice de la predarea amplasamentului și emiterea ordinului de începere",
        "garantie": "24",
        "catalog": False,
        "decizie": "Ciprian Ștefan Franculescu – Director SRTFC București; Roxana Mihaela Mircioiu – Contabil Șef; "
                   "Ștefania Lazăr – Compartiment Juridic; Iuliana Talpiga – Șef Serviciu OTD și IT; Magdalena Manaila – "
                   "Șef Serviciu Aprovizionare, Achiziții și Administrativ; Cornel Niculescu – Economist, Serviciul "
                   "Aprovizionare, Achiziții și Administrativ (din fișa de date DF1287237)",
        "experienta": False, "acces": False, "vizita": True,
        "formular": "formular_cfr_admin", "anexa_fn": "anexa_cfr_admin",
        "norme": "Lucrările se execută cu respectarea Legii nr. 10/1995 privind calitatea în construcții, a HG nr. 343/2017 "
                 "privind recepția lucrărilor, a normativelor NP 121/2006, NP 040/2002 și NP 069/2002, a Legii nr. 50/1991 "
                 "și a celorlalte reglementări din caietul de sarcini, inclusiv a normelor specifice activității feroviare.",
        "extra": [("tabel_cerinte_cfr", "Formularul de propunere tehnică (tabel cerință – mod de îndeplinire, Cap. 1–6)"),
                  ("decl_asumare_caiet", "Declarație privind asumarea cerințelor din caietul de sarcini"),
                  ("consimtamant", "Declarație privind acordul prelucrării datelor cu caracter personal (GDPR)")],
        "opis_extra": ["Fișe tehnice și declarații de performanță: membrană cu ardezie min. 4 mm (armătură poliester "
                       "200 g/mp), membrană perforată de difuzie, amorsă, aeratoare, sifoane, tablă prevopsită"],
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Execuție, calitate, SSM, legătura cu beneficiarul"],
            ["Hidroizolatori (membrane termosudabile)", Y("3"), "Amorsă, strat de difuzie, membrană, sifoane, aeratoare"],
            ["Tinichigii / montatori", Y("1"), "Tabla de atic, coloane pluviale"],
            ["Muncitori necalificați", Y("2"), "Desfacerea hidroizolației vechi, deșeuri, manipulare, curățenie"],
        ],
        "utilaje": [
            "lift electric / elevator de materiale pentru transportul pe verticală, pe durata execuției;",
            "containere metalice pentru deșeuri, amplasate în incintă; autocamion și autoutilitară;",
            "ciocane demolatoare și mașini de tăiat hidroizolația; arzătoare cu regulator de presiune, butelii, role;",
            "abkant și foarfeci pentru tablă, mașini de găurit și înșurubat;",
            "linii de ancorare, hamuri, prelate de protecție și stingătoare la fiecare punct de lucru cu flacără.",
        ],
        "distanta": "cca. 115 km (Buzău – București)",
        "saptamani": 13,
        "durata_scurt": "90 de zile calendaristice (13 săptămâni)",
        "lucrari": [
            "desfacerea integrală a hidroizolației vechi (894 mp), până la placa suport, mecanic și manual;",
            "containere în incintă, încărcarea, transportul și eliminarea deșeurilor (50 mc) la operator autorizat;",
            "lift electric pentru materiale și deșeuri pe durata lucrărilor pe acoperiș;",
            "repararea fisurilor și a zonelor degradate ale plăcii cu mortar M100 (200 mp) și reparații locale cu membrană "
            "bituminoasă (200 mp, conform formularului de ofertă);",
            "amorsă bituminoasă cu solvent (894 mp) și strat de difuzie din membrană perforată (894 mp);",
            "membrană bituminoasă cu ardezie, min. 4 mm, armătură din poliester 200 g/mp, lipită la cald (894 mp), cu "
            "racordare pe atic;",
            "16 aeratoare și 10 sifoane de acoperiș, conform caietului de sarcini;",
            "înlocuirea tablei de atic (195 ml) cu tablă prevopsită, cu suprapuneri etanșe și fixare mecanică;",
            "refacerea sistemului de evacuare a apelor pluviale (9 puncte): racorduri, coloane, piese de trecere, etanșări;",
            "protejarea echipamentelor de pe acoperiș și curățenia la sfârșitul fiecărei zile.",
        ],
        "etape": [
            "Înainte de ofertare – vizitarea obligatorie a amplasamentului și măsurători (suprafață, lățimea aticului, "
            "înălțimea coloanelor pluviale, grosimea straturilor vechi).",
            "Săptămâna 1 – predarea amplasamentului, convențiile SSM, situații de urgență și mediu, organizarea de șantier, "
            "liftul, containerul, liniile de ancorare, aprovizionarea.",
            "Săptămânile 2–6 – pe tronsoane: desfacerea hidroizolației vechi, evacuarea deșeurilor, curățarea plăcii, "
            "repararea fisurilor cu mortar M100 și reparațiile cu membrană. Zona descoperită se protejează în aceeași zi.",
            "Săptămânile 4–10 – montarea sifoanelor și refacerea coloanelor pluviale; amorsa pe suport uscat; stratul de "
            "difuzie; membrana cu ardezie, cu suprapuneri de min. 10 cm pe lungime și 15 cm la capete, începând din punctul "
            "cel mai jos; aeratoarele, distribuite uniform.",
            "Săptămânile 9–12 – demontarea șorțurilor vechi și montarea tablei de atic, etanșarea marginilor.",
            "Săptămâna 13 – verificarea etanșeității, remedieri, curățenie, documentele de calitate și recepția.",
            "Lucrările cu flacără se fac numai pe vreme favorabilă și la temperatura indicată de producătorul membranei, cu "
            "permis de lucru cu foc.",
        ],
        "materiale": [
            Y("membrană bituminoasă cu ardezie de 4,2 mm, armătură din poliester (se confirmă la furnizor armătura de "
              "200 g/mp – General Membrane sau echivalent)"),
            "; membrană perforată pentru strat de difuzie; amorsă bituminoasă cu solvent; membrană PA4 pentru reparații "
            "locale; mortar M100; aeratoare Ø75; sifoane cu flanșă și parafrunzar; tablă prevopsită 0,50 mm (BILKA) "
            "pentru atic; tuburi și piese pentru coloane pluviale.",
        ],
        "f3": [("Modernizare acoperiș și refacere sistem evacuare ape pluviale", [
            ("1", "Desfacere hidroizolație existentă deteriorată, până la nivelul plăcii suport", "mp", 894),
            ("2", "Container pentru debarasare și evacuare deșeuri", "buc", 8),
            ("3", "Îndepărtarea deșeurilor, transportul deșeurilor la o rampă/groapă autorizată", "mc", 50),
            ("4", "Închiriere lift electric pentru manipularea materialelor pe acoperiș", "zi", 40),
            ("5", "Reparații fisuri placă cu mortar M100", "mp", 200),
            ("6", "Reparații cu membrană bituminoasă (petice/straturi locale)", "mp", 200),
            ("7", "Aplicat amorsă pe bază de solvent General Membrane (sau echivalent)", "mp", 894),
            ("8", "Aplicare strat de difuzie – membrană perforată (PVS sau echivalent)", "mp", 894),
            ("9", "Aplicare strat de membrană bituminoasă cu ardezie PA 4 mm, armătură poliester 200 g/mp, similar General "
                  "Membrane", "mp", 894),
            ("10", "Aeratoare – montare (caiet de sarcini, pct. 3.1)", "buc", 16),
            ("11", "Sifoane (receptoare) de acoperiș – montare (caiet de sarcini, pct. 3.1)", "buc", 10),
            ("12", "Înlocuire tablă atic – demontarea șorțurilor existente și montarea unei table noi", "ml", 195),
            ("13", "Refacere sistem evacuare ape pluviale – racorduri la sifoane, coloane pluviale, piese de trecere și "
                   "etanșări", "buc", 9),
            ("14", "Material mărunt și alte materiale", "set", 1),
        ])],
        "note_f3": "Sursa: formularul din Documentația de atribuire nr. BC5/7/3325/09.12.2026 și Caietul de sarcini "
                   "nr. BC 7.1/E1/41/1007/26.06.2026. Formularul sare de la poziția 9 la 12: pozițiile 10 (16 aeratoare) și "
                   "11 (10 sifoane) au fost completate din caiet. Cantitățile lipsă din formular (8 containere, 40 zile de "
                   "lift, 1 set) sunt estimate de ofertant. Reparațiile cu membrană: 200 mp în formular, 894 mp în caiet – "
                   "ofertat 200 mp. „Diverse și neprevăzute” (max. 20%) este sumă distinctă în contract (art. 4) și NU este "
                   "inclusă în preț.",
    },
})


# ---------------------------------------------------------------- utilitare docx

def lei(v):
    s = f"{v:,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def new_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(2.0)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    st.paragraph_format.space_after = Pt(3)
    return doc


def add_runs(par, parts, size=None):
    """parts: str sau (text, opțiuni). None -> spațiu de completat galben."""
    for part in parts:
        opts = {}
        if isinstance(part, tuple):
            part, opts = part
        if part is None:
            r = par.add_run(opts.get("blank", BLANK))
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        else:
            r = par.add_run(str(part))
            if opts.get("y"):
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        r.bold = opts.get("b", False)
        r.italic = opts.get("i", False)
        if size or opts.get("size"):
            r.font.size = Pt(opts.get("size", size))
    return par


def P(doc, *parts, align=None, size=None, after=None, before=None):
    par = doc.add_paragraph()
    add_runs(par, parts, size)
    par.alignment = {"c": WD_ALIGN_PARAGRAPH.CENTER, "r": WD_ALIGN_PARAGRAPH.RIGHT,
                     "j": WD_ALIGN_PARAGRAPH.JUSTIFY}.get(align, par.alignment)
    if after is not None:
        par.paragraph_format.space_after = Pt(after)
    if before is not None:
        par.paragraph_format.space_before = Pt(before)
    return par


def bullet(doc, *parts):
    par = doc.add_paragraph(style="List Bullet")
    add_runs(par, parts)
    par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return par


def shade(cell, color="D9E2F3"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def table(doc, header, rows, widths=None, size=10):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        add_runs(c.paragraphs[0], [B(h)], size)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        shade(c)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            parts = val if isinstance(val, list) else [val]
            add_runs(cells[i].paragraphs[0], parts, size)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    doc.add_paragraph()
    if widths:  # lățimile și în grila tabelului, ca LibreOffice / Google Docs să le respecte
        t.autofit = False
        for col, w in zip(t.columns, widths):
            col.width = Cm(w)
    return t


def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def antet(doc):
    f = FIRMA
    P(doc, "OPERATOR ECONOMIC", after=0, size=10)
    P(doc, B(f["denumire"]), after=0)
    P(doc, f"CUI {f['cui']}, {f['rc']}", after=0, size=10)
    P(doc, f["sediu"], after=10, size=10)


def semnatura(doc, data=True):
    if data:
        P(doc, "Data completării: ", None, before=12)
    P(doc, FIRMA["admin"], before=6, after=0)
    P(doc, "(administrator)", after=0)
    P(doc, "Semnătura autorizată și ștampila")


def footer(doc, text):
    for sec in doc.sections:
        par = sec.footer.paragraphs[0]
        par.text = ""
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = par.add_run(text + " – pagina ")
        r.font.size = Pt(8)
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), "PAGE")
        run = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = "1"
        run.append(t)
        fld.append(run)
        par._p.append(fld)


# ---------------------------------------------------------------- secțiuni dosar

def scrisoare(doc, L, opis):
    antet(doc)
    P(doc, "Către: ", B(L["autoritate"]) if L["autoritate"] else None, after=0)
    P(doc, "E-mail: ", L["email_depunere"], after=12)
    P(doc, B("SCRISOARE DE ÎNAINTARE"), align="c", size=13, after=10)
    parts = ["Ca urmare a anunțului de cumpărare directă ", L["nr_anunt"],
             f" publicat în SEAP la data de {L['data_anunt']}, privind atribuirea contractului „{L['titlu']}”, cod CPV ",
             L["cpv"], f", noi, {FIRMA['denumire']}, vă transmitem alăturat oferta noastră."]
    if L.get("intro"):
        parts = [L["intro"], f" privind atribuirea contractului „{L['titlu']}”, cod CPV ", L["cpv"],
                 f", noi, {FIRMA['denumire']}, vă transmitem alăturat oferta noastră."]
    P(doc, *parts, align="j")
    if L["catalog"]:
        P(doc, "Prețul ofertat a fost publicat în catalogul electronic SEAP, sub denumirea și codul CPV din anunț, "
               f"până la data de {L['termen']}, ora ", L["ora"], ".", align="j")
    P(doc, f"Persoană de contact: {FIRMA['admin']}, telefon {FIRMA['tel']}, e-mail {FIRMA['email']}.", after=10)
    P(doc, B("OPISUL DOCUMENTELOR"), align="c", after=6)
    table(doc, ["Nr.", "Document", "Pagina"],
          [[str(i + 1), d, None] for i, d in enumerate(opis)], widths=[1.2, 13, 2.8])
    P(doc, "Data: ", None)
    semnatura(doc, data=False)


def propunere_tehnica(doc, L):
    antet(doc)
    P(doc, B("PROPUNERE TEHNICĂ"), align="c", size=13, after=0)
    P(doc, f"pentru contractul „{L['titlu']}”", align="c", after=0)
    P(doc, "Cod CPV ", L["cpv"], align="c", after=10)

    P(doc, B("1. Date generale"))
    table(doc, ["Element", "Detalii"], [
        ["Autoritate contractantă", L["autoritate"]],
        ["Ofertant", f"{FIRMA['denumire']}, CUI {FIRMA['cui']}, {FIRMA['rc']}"],
        ["Amplasament", L["amplasament"]],
        ["Obiect", [f"Execuția lucrărilor „{L['titlu']}”, conform caietului de sarcini și listei de cantități F3"]],
        ["Durata de execuție ofertată", [L["durata"]]],
        ["Începerea lucrărilor", L.get("incepere", "În maximum 72 de ore de la emiterea ordinului de începere")],
        ["Garanția lucrărilor", [L["garantie"], " de luni calendaristice de la recepția la terminarea lucrărilor"]],
        ["Distanța sediu – amplasament", [Y(L["distanta"])]],
    ], widths=[5, 12])

    P(doc, B("2. Obiectul lucrărilor"))
    P(doc, "Ne angajăm să executăm integral lucrările prevăzute în caietul de sarcini și în lista de cantități F3. "
           "Lucrările cuprind, în principal:", align="j")
    for t in L["lucrari"]:
        bullet(doc, t)
    
    P(doc, B("3. Organizarea de șantier"), before=6)
    for t in [
        "delimitarea și semnalizarea zonei de lucru și a zonei de depozitare a materialelor, stabilite împreună cu "
        "reprezentantul beneficiarului, astfel încât activitatea din clădire să fie afectată cât mai puțin;",
        "depozitarea materialelor pe paleți și suporți, ferite de umezeală și de lovituri, în ambalajul original până la montaj;",
        "schele, sisteme de acces la înălțime și protecții colective (balustrade, plase, linii de ancorare);",
        "acoperirea provizorie cu prelate a zonelor descoperite, la sfârșitul fiecărei zile și în caz de precipitații;",
        "colectarea molozului în containere sau zone delimitate și evacuarea lui periodică.",
    ]:
        bullet(doc, t)
    if L["acces"]:
        P(doc, "Accesul personalului și al vehiculelor în cazarmă se face numai pe baza listei nominale aprobate de "
               "unitate și cu respectarea regulilor interne privind accesul și protecția informațiilor.", align="j")

    P(doc, B("4. Tehnologia de execuție"), before=6)
    P(doc, "Lucrările se execută pe tronsoane, astfel încât suprafața descoperită simultan să poată fi închisă în aceeași zi.",
      align="j")
    for t in L["etape"]:
        bullet(doc, t)

    P(doc, B("5. Resurse umane"), before=6)
    table(doc, ["Funcție / meserie", "Număr", "Observații"], L.get("personal") or [
        ["Șef de echipă / conducător tehnic al lucrării", "1", "Răspunde de execuție și calitate"],
        ["Dulgheri", Y("3"), "Structură lemn, astereală, rigle"],
        ["Montatori acoperiș / tinichigii", Y("3"), "Învelitoare, tinichigerie, sistem pluvial"],
        ["Muncitori necalificați", Y("2"), "Desfaceri, manipulare materiale, curățenie"],
        ["Conducător auto", "1", "Transport materiale și moloz"],
    ], widths=[7, 2, 8])
    P(doc, "Tot personalul este instruit în domeniul securității și sănătății în muncă și pentru lucrul la înălțime.",
      align="j")

    P(doc, B("6. Utilaje, echipamente și unelte"), before=6)
    for t in L.get("utilaje") or ["autocamion pentru transportul materialelor și al molozului;",
              "schele metalice și scări, cu sisteme de ancorare;",
              "scule electrice profesionale: fierăstraie circulare, mașini de înșurubat, foarfeci pentru tablă, mașini de găurit;",
              "echipament pentru aplicarea soluției ignifuge;",
              "echipamente individuale de protecție: căști, hamuri, centuri de siguranță, mănuși, încălțăminte de protecție."]:
        bullet(doc, t)

    P(doc, B("7. Materiale"), before=6)
    P(doc, "Materialele respectă standardele și normele în vigoare în România și sunt însoțite de certificat de calitate "
           "sau declarație de performanță, certificat de garanție și, după caz, agrement tehnic. Principalele materiale: ",
      *L["materiale"],
      " Specificațiile care indică o anumită marcă se consideră însoțite de mențiunea „sau echivalent”.", align="j")

    P(doc, B("8. Asigurarea calității și recepția"), before=6)
    for t in ["verificarea materialelor la livrare, pe baza documentelor de însoțire;",
              "verificarea pe faze de execuție și procese-verbale de lucrări ascunse acolo unde este cazul;",
              "remedierea pe cheltuiala noastră a oricărei lucrări care nu respectă caietul de sarcini;",
              "situații de lucrări cu antemăsurătorile aferente, la finalizarea fiecărei etape."]:
        bullet(doc, t)
    P(doc, L.get("norme") or "Lucrările se execută cu respectarea Legii nr. 10/1995 privind calitatea în construcții, a HG nr. 273/1994 "
           "privind recepția lucrărilor, a normativelor NP 069-2014, C 37-1988, ST 014-1996, C 56-2002 și a celorlalte "
           "reglementări din caietul de sarcini.", align="j")

    P(doc, B("9. Securitate și sănătate în muncă, PSI și protecția mediului"), before=6)
    for t in ["respectarea Legii nr. 319/2006 a securității și sănătății în muncă, cu accent pe lucrul la înălțime;",
              "respectarea normelor PSI, inclusiv la folosirea sculelor electrice lângă materiale combustibile;",
              "limitarea prafului și a zgomotului, colectarea selectivă a deșeurilor și evacuarea lor la depozite autorizate."]:
        bullet(doc, t)

    P(doc, B("10. Grafic de execuție"), before=6)
    P(doc, "Graficul de execuție fizic și valoric este anexat la propunerea financiară.")
    P(doc, "Declarăm că propunerea tehnică respectă integral cerințele caietului de sarcini și că am ținut cont de "
           "obligațiile relevante din domeniile mediului, social și al relațiilor de muncă.", align="j")
    semnatura(doc)


def formular_oferta(doc, L):
    P(doc, B("FORMULAR DE OFERTĂ"), align="c", size=13, after=10)
    P(doc, "Către ", L["autoritate"])
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    P(doc, f"1. Examinând documentația de atribuire, subsemnații, reprezentanți ai ofertantului {FIRMA['denumire']}, "
           f"declarăm că, în conformitate cu prevederile și cerințele cuprinse în documentația mai sus menționată, vom "
           f"executa „{L['titlu']}” pentru suma de ", suma(L, "total"), " lei fără T.V.A., la care se adaugă T.V.A. în "
      "valoare de ", suma(L, "tva"), " lei, în conformitate cu anexa la formularul de ofertă.", align="j")
    P(doc, "2. Ne angajăm ca, în cazul în care oferta noastră este stabilită câștigătoare, să începem lucrările cât mai "
           "curând posibil după primirea ordinului de începere și să terminăm lucrările în ",
      L["durata"], ".", align="j")
    P(doc, "3. Ne angajăm să menținem această ofertă valabilă pentru o durată de ", Y(L.get("valabilitate", "90 (nouăzeci)")),
      " de zile, respectiv până la data de ", None, ", și ea va rămâne obligatorie pentru noi și poate fi acceptată "
      "oricând înainte de expirarea perioadei de valabilitate.", align="j")
    P(doc, "4. Am înțeles și consimțim ca, în cazul în care oferta noastră este stabilită ca fiind câștigătoare, să "
           "constituim garanția de bună execuție în conformitate cu prevederile din documentația de atribuire.", align="j")
    P(doc, "5. Precizăm că:")
    P(doc, "[ ] depunem ofertă alternativă, ale cărei detalii sunt prezentate într-un formular de ofertă separat, marcat "
           "în mod clar „alternativă”;")
    P(doc, "[X] nu depunem ofertă alternativă.")
    P(doc, "6. Până la încheierea și semnarea contractului de achiziție publică, această ofertă, împreună cu comunicarea "
           "transmisă de dumneavoastră, prin care oferta noastră este acceptată ca fiind câștigătoare, vor constitui un "
           "contract angajant între noi.", align="j")
    P(doc, "7. Înțelegem că nu sunteți obligați să acceptați oferta cu cel mai scăzut preț sau orice altă ofertă primită.",
      align="j")
    P(doc, "Data: ", None, before=8)
    P(doc, f"{FIRMA['admin']}, în calitate de administrator, legal autorizat să semnez oferta pentru și în numele "
           f"{FIRMA['denumire']}", align="j")
    P(doc, "OPERATOR ECONOMIC", after=0)
    P(doc, B(FIRMA["denumire"]), after=0)
    P(doc, "Semnătura autorizată și ștampila")


def in_litere(v):
    """Suma în litere: 12345.67 → „douăsprezece mii trei sute patruzeci și cinci lei și 67 bani”."""
    U = ["", "unu", "doi", "trei", "patru", "cinci", "șase", "șapte", "opt", "nouă", "zece", "unsprezece", "doisprezece",
         "treisprezece", "paisprezece", "cincisprezece", "șaisprezece", "șaptesprezece", "optsprezece", "nouăsprezece"]
    F = {1: "una", 2: "două", 12: "douăsprezece"}

    def sub1000(n, fem=False):
        w = []
        if n >= 100:
            w.append("una sută" if n // 100 == 1 else f"{F.get(n // 100, U[n // 100])} sute")
            n %= 100
        if n >= 20:
            z = {2: "două", 6: "șai"}.get(n // 10, U[n // 10]) + "zeci"
            w.append(z + (f" și {F.get(n % 10, U[n % 10]) if fem else U[n % 10]}" if n % 10 else ""))
        elif n:
            w.append(F.get(n, U[n]) if fem else U[n])
        return " ".join(w)
    lei_, bani = divmod(round(v * 100), 100)
    mii, rest = divmod(lei_, 1000)
    w = []
    if mii:
        w.append("una mie" if mii == 1 else sub1000(mii, True) + (" de" if mii % 100 == 0 or mii % 100 >= 20 else "") + " mii")
    if rest:
        w.append(sub1000(rest))
    de = " de" if lei_ % 100 == 0 or lei_ % 100 >= 20 else ""
    return " ".join(w) + de + f" lei și {bani:02d} bani"


def formular_bacau(doc, L):
    """Modelul „Formular de ofertă” al Primăriei Municipiului Bacău (docx-ul din documentație)."""
    c = L["calc"]
    P(doc, "OFERTANTUL", after=0)
    P(doc, B(FIRMA["denumire"]), after=10)
    P(doc, B("FORMULAR DE OFERTĂ"), align="c", size=13, after=10)
    P(doc, "Către, Primăria Municipiului Bacău, Str. Pictor Theodor Aman nr. 94 C, 600164, BACĂU")
    P(doc, "Domnilor,")
    P(doc, f"1. Având în vedere Invitația de participare nr. 222287 din 18.12.2026, subsemnații, reprezentanți ai "
           f"ofertantului {FIRMA['denumire']}, ne oferim ca, în conformitate cu prevederile și cerințele cuprinse în "
           "Caietul de sarcini, să executăm „Lucrări de reparații și reetanșare a acoperișului la clădirea Teatrului de "
           "Vară „Radu Beligan” Bacău” la o valoare totală de ", B(f"{lei(c['total'])} lei"),
      f" ({in_litere(c['total'])}), la care se adaugă taxa pe valoarea adăugată de ", B(f"{lei(c['tva'])} lei"),
      f" ({in_litere(c['tva'])}).", align="j")
    P(doc, "2. Ne angajăm ca, în cazul în care oferta noastră este stabilită câștigătoare, să executăm lucrările conform "
           "cerințelor beneficiarului.", align="j")
    P(doc, "3. Ne angajăm să menținem această ofertă valabilă pentru o durată de 90 (nouăzeci) zile, respectiv până la "
           "data de 18.04.2027, și ea va rămâne obligatorie pentru noi și poate fi acceptată oricând înainte de "
           "expirarea perioadei de valabilitate.", align="j")
    P(doc, "4. Până la încheierea și semnarea contractului de achiziție publică această ofertă, împreună cu comunicarea "
           "transmisă de dumneavoastră, prin care oferta noastră este stabilită admisibilă, vor constitui un contract "
           "angajant între noi.", align="j")
    P(doc, "5. Precizăm că nu depunem ofertă alternativă.")
    P(doc, "6. Înțelegem că nu sunteți obligați să acceptați oferta cu cel mai scăzut preț sau orice altă ofertă pe care "
           "o puteți primi.", align="j")
    P(doc, "Data: ", None, before=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, în calitate de administrator, legal autorizat să semnez oferta pentru și în "
           f"numele {FIRMA['denumire']}", align="j")
    P(doc, "Semnătura autorizată și ștampila")


def centralizator_bacau(doc, L):
    c = L["calc"]
    t = lei(c["total"])
    P(doc, B("ANEXA 2 – CENTRALIZATORUL CHELTUIELILOR PE CATEGORII DE LUCRĂRI, OBIECT"), align="c", size=13, after=8)
    P(doc, "Beneficiar: Municipiul Bacău", after=0)
    P(doc, f"Executant: {FIRMA['denumire']}", after=0)
    P(doc, "Obiectivul: Reparații acoperiș la Teatrul de Vară „Radu Beligan”. Obiectul: 1 Obiect (Grup Devize) 1")
    table(doc, ["Nr. cap. deviz general", "Cheltuieli pe categoria de lucrări", "Valoare fără TVA (lei)"], [
        ["", B("I. Construcții și instalații"), ""],
        ["4.1.1", "Terasamente, sistematizare pe verticală și amenajări exterioare", "0,00"],
        ["4.1.2", "Rezistență", "0,00"],
        ["4.1.3", "Arhitectură – 1 Reparații acoperiș", t],
        ["4.1.4", "Instalații", "0,00"],
        ["4.1.5", "Alte categorii de construcții", "0,00"],
        ["", B("TOTAL CAPITOL I"), t],
        ["", "TOTAL CAPITOL II – Montaj", "0,00"],
        ["", "TOTAL CAPITOL III – Procurare", "0,00"],
        ["", "TOTAL CAPITOL IV – Probe", "0,00"],
        ["", B("TOTAL fără TVA"), [B(t)]],
        ["", "TVA 21%", lei(c["tva"])],
        ["", B("TOTAL cu TVA"), [B(suma(L, "total_tva"))]],
    ], widths=[3, 10, 4])
    semnatura(doc)


def formular_cfr_admin(doc, L):
    """Modelul „Formular de propunere financiară” din Documentația de atribuire SRTFC București."""
    c = L["calc"]
    P(doc, B(FIRMA["denumire"]), after=10)
    P(doc, B("FORMULAR DE PROPUNERE FINANCIARĂ"), align="c", size=13, after=10)
    P(doc, "Către: S.N.T.F.C. „CFR-CĂLĂTORI” S.A. – S.R.T.F.C. București, Bulevardul Dinicu Golescu nr. 38, sector 1")
    P(doc, f"1. Examinând documentația procedurii, subscrisa {FIRMA['denumire']}, reprezentată legal prin {FIRMA['admin']}, "
           "administrator, în conformitate cu prevederile și cerințele cuprinse în documentația mai sus menționată, ne "
           f"oferim să executăm „{L['titlu']}”, cod CPV 45261310-0, pentru suma de ", B(f"{lei(c['total'])} lei"),
      f" ({in_litere(c['total'])}), la care se adaugă TVA în valoare de ", B(f"{lei(c['tva'])} lei"),
      f" ({in_litere(c['tva'])}).", align="j")
    P(doc, "2. Ne angajăm ca, în cazul în care oferta noastră este stabilită câștigătoare, să executăm lucrarea în termenul "
           f"impus, de {L.get('zile_executie', 90)} de zile calendaristice.", align="j")
    P(doc, "3. Ne angajăm să menținem această ofertă valabilă pentru o durată de 90 (nouăzeci) de zile, respectiv până la "
           f"data de {L.get('valabil_pana', '11.04.2027')}, și ea va rămâne obligatorie pentru noi și poate fi acceptată oricând înainte de expirarea "
           "perioadei de valabilitate.", align="j")
    P(doc, "4. Până la încheierea și semnarea contractului de achiziție publică această ofertă, împreună cu comunicarea "
           "transmisă, prin care oferta noastră este stabilită câștigătoare, vor constitui un contract angajant între noi.",
      align="j")
    P(doc, "5. Precizăm că nu depunem ofertă alternativă.")
    P(doc, "6. Am înțeles și consimțim ca, în cazul în care oferta noastră este stabilită ca fiind câștigătoare, să "
           "constituim garanția de bună execuție în conformitate cu prevederile din documentația de atribuire.", align="j")
    P(doc, "Data completării: ", None, before=8)
    P(doc, f"{FIRMA['admin']}, în calitate de administrator, autorizat să semnez oferta pentru și în numele "
           f"{FIRMA['denumire']}", align="j")
    P(doc, "Semnătura")


def anexa_cfr_admin(doc, L):
    """Tabelul de prețuri al formularului CFR (un singur preț unitar pe poziție)."""
    c = L["calc"]
    k = c["total"] / c["directe"]
    rows = [[cod, den, um, cant, r2_(sum(pu.values()) * k)] for _, cod, den, um, cant, pu, _ in c["linii"]]
    val = [r2_(r[3] * r[4]) for r in rows]
    j = max(i for i, r in enumerate(rows) if r[3] == 1)  # rotunjirile se preiau la ultima poziție cu cantitatea 1
    val[j] = rows[j][4] = r2_(c["total"] - sum(v for i, v in enumerate(val) if i != j))
    P(doc, B("ANEXĂ LA FORMULARUL DE PROPUNERE FINANCIARĂ"), align="c", size=13, after=6)
    P(doc, f"„{L['titlu']}”", align="c", after=6)
    table(doc, ["Nr. crt.", "Capitolul de lucrări", "U.M.", "Cantitate", "Preț unitar (lei fără TVA)",
                "Total (lei fără TVA)"],
          [[r[0], r[1], r[2], f"{r[3]:g}", lei(r[4]), lei(v)] for r, v in zip(rows, val)] +
          [["", B("TOTAL GENERAL fără TVA"), "", "", "", [B(lei(c["total"]))]],
           ["", "TVA 21%", "", "", "", lei(c["tva"])],
           ["", B("TOTAL cu TVA"), "", "", "", [B(suma(L, "total_tva"))]]],
          widths=[1.1, 7.6, 1.2, 1.7, 2.7, 2.9], size=9)
    P(doc, "Prețurile unitare includ manopera, materialele, utilajele, transportul, cheltuielile indirecte și profitul. "
           + L.get("nota_anexa", "Pozițiile 10 și 11 (aeratoare și sifoane) sunt cele din caietul de sarcini, pct. 3.1. "
                   "Cantitățile de la pozițiile 2, 4 și 14, necompletate în formular, sunt estimate de ofertant."),
      size=9, align="j")
    P(doc, "Suma maximă pentru cheltuieli diverse și neprevăzute (cel mult 20% din prețul inițial, conform modelului de "
           f"contract, art. 4): {lei(r2_(c['total'] * 0.2))} lei fără TVA. Este distinctă de prețul ofertei și nu este "
           "inclusă în acesta.", size=9, align="j")
    semnatura(doc)


def r2_(x):
    return ofin.r2(x)


def tabel_cerinte_cfr(doc, L):
    P(doc, B("FORMULAR DE PROPUNERE TEHNICĂ"), align="c", size=13, after=4)
    P(doc, f"„{L['titlu']}”", align="c", after=8)
    if L.get("cerinte_cfr"):
        table(doc, ["Nr. crt.", f"Cerința din Caietul de sarcini nr. {L['caiet_cfr']}", "Referința",
                    "Modul de îndeplinire"],
              [[str(i), t, f"Cap. {i}", m] for i, (t, m) in enumerate(L["cerinte_cfr"], 1)],
              widths=[1, 5, 1.9, 9.1], size=9)
        semnatura(doc)
        return
    table(doc, ["Nr. crt.", "Cerința din Caietul de sarcini nr. BC 7.1/E1/41/1007/26.06.2026", "Referința", "Modul de îndeplinire"], [
        ["1", "Introducere", "Cap. 1", "Cerințele caietului sunt acceptate ca minimale și sunt respectate integral. "
         "Propunerea tehnică urmează capitolele caietului."],
        ["2", "Informații generale privind achiziția", "Cap. 2", "Lucrările se execută la Depoul București Călători, Calea "
         "Griviței nr. 347, sector 1, pentru SNTFC „CFR Călători” S.A. – SRTFC București (Propunerea tehnică, pct. 1)."],
        ["3", "Obiectul contractului", "Cap. 3", "Executăm toate lucrările de la pct. 3.1: desfacere 894 mp, deșeuri, lift, "
         "tablă de atic 195 ml, reparații cu mortar M100 și membrană, 16 aeratoare, 10 sifoane, amorsă, strat de difuzie, "
         "membrană cu ardezie 4 mm / poliester 200 g/mp, sistem pluvial. Respectăm NP 121/2006, NP 040/2002, NP 069/2002, "
         "Legea 10/1995. Materialele au declarații de performanță / conformitate CE (Propunerea tehnică, pct. 2, 4 și 7)."],
        ["4", "Capacitatea tehnică și profesională", "Cap. 4", "Personal calificat, cu relații contractuale; organizare de "
         "șantier, acces, SSM, PSI și norme feroviare în sarcina noastră; hidroizolația se execută numai pe vreme favorabilă; "
         "remediem orice degradare produsă (Propunerea tehnică, pct. 3, 5, 6 și 9)."],
        ["5", "Termene de execuție", "Cap. 5", "90 de zile calendaristice de la predarea amplasamentului și ordinul de "
         "începere (graficul de execuție anexat)."],
        ["6", "Recepția lucrării", "Cap. 6", "Recepție după verificarea etanșeității, a calității și a documentelor "
         "materialelor. Garanție 24 de luni; participăm la recepția finală, conform HG 343/2017, și remediem "
         "deficiențele fără costuri suplimentare (Propunerea tehnică, pct. 8)."],
    ], widths=[1, 5, 1.9, 9.1], size=9)
    semnatura(doc)


def decl_termen_garantie(doc, L):
    """Anexa la propunerea tehnică din documentația SRTFC București: termenul de execuție și garanția."""
    antet(doc)
    P(doc, B("DECLARAȚIE PE PROPRIA RĂSPUNDERE"), align="c", size=13, after=0)
    P(doc, "Anexa la propunerea tehnică", align="c", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, cu sediul în {FIRMA['sediu']}, în "
           f"calitate de ofertant la procedura „{L['titlu']}”, declar că mă oblig să respect următoarele:", align="j")
    bullet(doc, f"termenul de execuție de {L['zile_executie']} de zile calendaristice;")
    bullet(doc, f"garanția de {L['garantie']} de luni ({L['ref_garantie']} din caietul de sarcini nr. {L['caiet_cfr']}).")
    semnatura(doc)


def suma(L, cheie):
    c = L.get("calc")
    if not c:
        return None
    v = c["total"] + c["tva"] if cheie == "total_tva" else c[cheie]
    return lei(v)


def capitole(L):
    return [cap for cap, _ in L["f3"]] if len(L["f3"]) > 1 else []


def suma_cap(L, cap):
    """Valoarea capitolului cu CAM, indirecte și profit repartizate proporțional (ca în foaia Grafic);
    diferența de rotunjire de 1–2 bani se trece la ultimul capitol, ca suma să dea exact totalul."""
    c = L.get("calc")
    if not c:
        return None
    caps = capitole(L)
    val = {}
    for cp in caps:
        directe = sum(sum(v.values()) for x, *_, v in c["linii"] if x == cp)
        val[cp] = round(directe / c["directe"] * c["total"], 2)
    val[caps[-1]] = round(c["total"] - sum(val[cp] for cp in caps[:-1]), 2)
    return lei(val[cap])


def anexa_oferta(doc, L):
    P(doc, B("ANEXA LA FORMULARUL DE OFERTĂ"), align="c", size=13, after=10)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    table(doc, ["Denumire", "Valoare lei (fără T.V.A.)"], [
        *[[cap, suma_cap(L, cap)] for cap in capitole(L)],
        [B("Total general deviz ofertă"), [B(suma(L, "total"))] if L.get("calc") else None],
        ["T.V.A. 21%", suma(L, "tva")],
        [B("Total cu T.V.A."), [B(suma(L, "total_tva"))] if L.get("calc") else None],
    ], widths=[12, 5])
    P(doc, f"Valoarea estimată de autoritatea contractantă: {lei(L['valoare'])} lei fără T.V.A. Oferta nu o poate depăși.",
      size=9)
    P(doc, "Notă: Propunerea financiară cuprinde, pe lângă Formularul de ofertă și Anexa la acesta, Lista cu cantitățile "
           "de lucrări (F3) cu prețuri unitare, listele de consumuri C6, C7, C8, C9 și Graficul de execuție fizic și valoric.",
      align="j")
    semnatura(doc)


def decl_contract(doc, L):
    antet(doc)
    P(doc, B("DECLARAȚIE"), align="c", size=13, after=0)
    P(doc, "privind însușirea modelului de contract", align="c", after=8)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, declar pe propria răspundere că, "
           f"în calitate de ofertant la procedura de {L['procedura']} organizată de ", L["autoritate"],
      f" pentru atribuirea contractului „{L['titlu']}”, ne însușim modelul de contract pus la dispoziție de autoritatea "
      "contractantă în cadrul documentației de atribuire.", align="j")
    P(doc, "În cazul în care oferta noastră va fi declarată câștigătoare, ne angajăm să semnăm contractul în forma "
           "prezentată în documentația de atribuire.", align="j")
    semnatura(doc)


def decl_art51(doc, L):
    antet(doc)
    P(doc, B("DECLARAȚIE PRIVIND SĂNĂTATEA ȘI SECURITATEA ÎN MUNCĂ"), align="c", size=13, after=0)
    P(doc, "(privind respectarea art. 51 din Legea nr. 98/2016 privind achizițiile publice)", align="c", after=8)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant împuternicit al {FIRMA['denumire']}, declar pe propria "
           "răspundere că mă angajez să realizez activitățile din contract în conformitate cu reglementările obligatorii "
           "în domeniile mediului, social și al relațiilor de muncă stabilite prin legislația adoptată la nivelul Uniunii "
           "Europene, legislația națională, prin acorduri colective sau prin tratatele, convențiile și acordurile "
           "internaționale în aceste domenii. De asemenea, declar pe propria răspundere că la elaborarea ofertei am ținut "
           "cont de obligațiile în domeniul mediului, social și al relațiilor de muncă și am inclus în ofertă costul "
           "pentru îndeplinirea acestor obligații.", align="j")
    P(doc, "Totodată, declar că am luat la cunoștință de prevederile art. 326 „Falsul în declarații” din Codul Penal.",
      align="j")
    semnatura(doc)


def decl_art60(doc, L):
    antet(doc)
    P(doc, B("DECLARAȚIE PRIVIND EVITAREA CONFLICTULUI DE INTERESE"), align="c", size=13, after=0)
    P(doc, "potrivit art. 59–60 din Legea nr. 98/2016 privind achizițiile publice", align="c", after=8)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    P(doc, f"1. Subsemnatul {FIRMA['admin']}, reprezentant împuternicit al {FIRMA['denumire']}, cu sediul în "
           f"{FIRMA['sediu']}, în calitate de ofertant la procedura de {L['procedura']}, declar pe propria răspundere, "
           "sub sancțiunea excluderii din procedură și sub sancțiunile aplicabile faptei de fals în acte publice, că nu "
           "mă aflu în situațiile prevăzute la art. 60 din Legea nr. 98/2016.", align="j")
    P(doc, "Persoanele ce dețin funcții de decizie în cadrul autorității contractante, nominalizate potrivit art. 21 "
           "alin. (5) și (6) din H.G. nr. 395/2016, sunt: ", L["decizie"], ".", align="j")
    P(doc, "2. Voi informa imediat autoritatea contractantă dacă vor interveni modificări în prezenta declarație pe "
           "parcursul procedurii sau, în cazul în care vom fi desemnați câștigători, pe parcursul derulării contractului, "
           "având în vedere și prevederile art. 61 din Legea nr. 98/2016.", align="j")
    P(doc, "Informațiile furnizate sunt complete și corecte în fiecare detaliu. Înțeleg că autoritatea contractantă are "
           "dreptul de a solicita orice documente doveditoare și că, în cazul în care această declarație nu este conformă "
           "cu realitatea, sunt pasibil de încălcarea prevederilor legislației penale privind falsul în declarații.",
      align="j")
    semnatura(doc)


def decl_164_165_167(doc, L):
    antet(doc)
    P(doc, B("DECLARAȚIE PRIVIND NEÎNCADRAREA ÎN SITUAȚIILE"), align="c", size=13, after=0)
    P(doc, B("PREVĂZUTE LA ART. 164, 165 ȘI 167 DIN LEGEA NR. 98/2016"), align="c", size=13, after=8)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, în calitate de ofertant, declar pe "
           "propria răspundere, sub sancțiunea excluderii din procedură și a sancțiunilor aplicate faptei de fals în "
           "declarații, că:", align="j")
    for t in [
        "nici operatorul economic, nici administratorul acestuia nu au fost condamnați prin hotărâre definitivă pentru "
        "vreuna dintre infracțiunile prevăzute la art. 164 alin. (1) din Legea nr. 98/2016;",
        "operatorul economic și-a îndeplinit obligațiile de plată a impozitelor, taxelor și contribuțiilor la bugetele "
        "componente ale bugetului general consolidat, conform art. 165 din Legea nr. 98/2016;",
        "operatorul economic nu se află în niciuna dintre situațiile prevăzute la art. 167 alin. (1) din Legea nr. 98/2016 "
        "(nu este în insolvență, faliment sau lichidare, nu a încălcat obligațiile din domeniul mediului, social și al "
        "relațiilor de muncă, nu a avut deficiențe grave în executarea unor contracte anterioare și nu a prezentat "
        "informații false).",
    ]:
        bullet(doc, t)
    P(doc, "Înțeleg că autoritatea contractantă are dreptul de a solicita documente doveditoare (certificate de atestare "
           "fiscală, cazier judiciar și fiscal) în scopul verificării acestei declarații.", align="j")
    semnatura(doc)


def experienta(doc, L):
    antet(doc)
    P(doc, B("LISTA PRINCIPALELOR LUCRĂRI SIMILARE EXECUTATE"), align="c", size=13, after=0)
    P(doc, "în ultimii 5 ani", align="c", after=8)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    table(doc, ["Nr.", "Obiectul contractului", "Beneficiar", "Contract", "Valoare fără TVA (lei)", "Perioada",
                "Document constatator"],
          [[str(i + 1), e[0], e[1], e[2], e[3], e[4], e[5]] for i, e in enumerate(EXPERIENTA)],
          widths=[0.8, 4, 3, 2.4, 2, 2.4, 2.6], size=9)
    P(doc, f"{FIRMA['denumire']} a executat lucrările de mai sus în calitate de contractant unic. Anexăm copii ale "
           "documentelor constatatoare (contract, proces-verbal de recepție la terminarea lucrărilor).", align="j")
    P(doc, B("Total: 122.454,94 lei fără TVA, în 2 contracte cu autorități publice."))
    P(doc, Y("Atenție: PV-ul Alexeni nr. 2453/04.04.2024 îl trece pe Șerban Marius ca reprezentant al „SC LAVITEX PROD SRL” "
             "(eroare materială). Cereți Primăriei Alexeni o rectificare sau o recomandare pe BILZI, altfel se poate contesta."),
      size=9)
    semnatura(doc)


def lista_personal(doc, L):
    antet(doc)
    P(doc, B("LISTA NOMINALĂ A PERSONALULUI ȘI A AUTOVEHICULELOR"), align="c", size=13, after=0)
    P(doc, "pentru accesul în cazarmă pe durata execuției lucrărilor", align="c", after=8)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    table(doc, ["Nr.", "Nume și prenume", "CNP / seria și nr. CI", "Funcția"],
          [[str(i), None, None, None] for i in range(1, 9)], widths=[1, 6, 5, 5])
    table(doc, ["Nr.", "Autovehicul (marcă, tip)", "Nr. de înmatriculare", "Conducător auto"],
          [[str(i), None, None, None] for i in range(1, 3)], widths=[1, 6, 5, 5])
    P(doc, Y("Se completează doar dacă unitatea o cere prin anunț sau la semnarea contractului."), size=9)
    semnatura(doc)


def decl_garantie(doc, L):
    antet(doc)
    P(doc, B("DECLARAȚIE"), align="c", after=0)
    P(doc, "privind perioada de garanție acordată lucrărilor", align="c", after=8)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, declar pe propria răspundere că, "
           f"în cazul atribuirii contractului, acordăm pentru lucrările executate o perioadă de garanție de "
           f"{L['garantie']} de luni calendaristice de la data recepției la terminarea lucrărilor. În perioada de "
           "garanție ne mobilizăm în maximum 5 zile de la solicitarea beneficiarului pentru constatarea defecțiunilor și "
           "le remediem pe cheltuiala noastră în maximum 7 zile de la constatare. Produsele puse în operă beneficiază de "
           "garanția producătorului, de minimum 2 ani, distinctă de garanția de bună execuție.", align="j")
    semnatura(doc)


def preturi_pe_pozitii(L):
    """Prețuri unitare pe poziții (material / manoperă+utilaj+transport) cu CAM, indirecte și profit repartizate
    proporțional; diferența de rotunjire se trece la ultima poziție cu cantitatea 1, ca suma să dea exact totalul."""
    c = L["calc"]
    k = c["total"] / c["directe"]
    rows = []
    for cap, cod, den, um, cant, pu, val in c["linii"]:
        mat = round(pu["Material"] * k, 2)
        man = round(sum(v for kk, v in pu.items() if kk != "Material") * k, 2)
        rows.append([cap, cod, den, um, cant, mat, man, round(cant * (mat + man), 2)])
    dif = round(c["total"] - sum(r[7] for r in rows), 2)
    for r in reversed(rows):
        if r[4] == 1:
            r[6] = round(r[6] + dif, 2)
            r[7] = round(r[5] + r[6], 2)
            break
    return rows


def anexa_detaliata(doc, L):
    P(doc, B(L.get("anexa_titlu", "ANEXĂ LA FORMULARUL DE OFERTĂ – CENTRALIZATOR DE PREȚURI")), align="c", size=13,
      after=6)
    P(doc, f"Titlul contractului: „{L['titlu']}”", after=4)
    P(doc, "Prețul ofertei cuprinde toată gama de lucrări care fac obiectul achiziției, precum și orice alte cheltuieli "
           "suplimentare pentru realizarea lucrărilor. Prețurile sunt exprimate în lei, fără TVA.", size=9, align="j")
    if not L.get("calc"):
        return
    rows = preturi_pe_pozitii(L)
    tr, n = [], 0
    for cap in [cp for cp, _ in L["f3"]]:
        tr.append(["", B(cap), "", "", "", "", ""])
        for r in rows:
            if r[0] == cap:
                n += 1
                tr.append([str(n), r[2], r[3], f"{r[4]:g}", lei(r[5]), lei(r[6]), lei(r[7])])
    tot = L["calc"]["total"]
    tr.append(["", B("TOTAL fără TVA"), "", "", "", "", B(lei(tot))])
    tr.append(["", "TVA 21%", "", "", "", "", lei(L["calc"]["tva"])])
    tr.append(["", B("TOTAL cu TVA"), "", "", "", "", B(lei(round(tot + L["calc"]["tva"], 2)))])
    table(doc, ["Nr. crt.", "Denumire lucrare", "UM", "Cantitate", "Preț unitar material", "Preț unitar manoperă*",
                "Preț total (cant. × (5+6))"], tr, widths=[1, 6.4, 1.1, 1.5, 2.2, 2.2, 2.6], size=9)
    P(doc, "* Prețul unitar de manoperă include și utilajele, transportul, contribuția asiguratorie pentru muncă, "
           "cheltuielile indirecte și profitul; detalierea pe resurse este în Excel (foile F3, Analiza, C6–C9).", size=8)
    semnatura(doc)


def decl_asumare_caiet(doc, L):
    antet(doc)
    P(doc, B("DECLARAȚIE PE PROPRIA RĂSPUNDERE"), align="c", size=13, after=0)
    P(doc, "privind asumarea cerințelor din caietul de sarcini", align="c", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, cu sediul în {FIRMA['sediu']}, în "
           f"calitate de ofertant la achiziția contractului având ca obiect „{L['titlu']}”, cod CPV {L['cpv']}, organizată "
           f"de {L['autoritate']}, declar pe propria răspundere că:", align="j")
    bullet(doc, "la elaborarea ofertei am ținut cont de toate cerințele/obligațiile prevăzute în documentația de "
                "atribuire și în clarificările publicate la aceasta;")
    bullet(doc, "ne asumăm toate cerințele/obligațiile prevăzute în caietul de sarcini.")
    semnatura(doc)


def consimtamant(doc, L):
    antet(doc)
    P(doc, B("CONSIMȚĂMÂNT PENTRU PRELUCRAREA DATELOR CU CARACTER PERSONAL"), align="c", size=13, after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, posesor al CI seria ", None, " nr. ", None, ", în calitate de administrator al "
           f"{FIRMA['denumire']}, declar prin prezenta că sunt de acord ca {L['autoritate']} să fie autorizată, prin "
           "compartimentul de specialitate responsabil cu evaluarea/selecția și contractarea, să proceseze datele mele "
           f"personale/ale entității juridice pe care o reprezint în cadrul procedurii „{L['titlu']}”, în baza "
           "Regulamentului (UE) 2016/679, precum și prelucrarea, stocarea/arhivarea datelor conform normelor legale "
           "incidente, în scopurile:", align="j")
    for t in ["[X] Participarea la procedura de achiziție publică",
              "[X] Totalitatea demersurilor pentru atribuirea contractului de achiziție publică",
              "[X] Executarea contractului de achiziție publică"]:
        P(doc, t, after=0)
    P(doc, "la care sunt parte în calitate de ofertant.", before=4)
    semnatura(doc)


def info_generale(doc, L):
    antet(doc)
    P(doc, B("INFORMAȚII GENERALE PRIVIND OPERATORUL ECONOMIC"), align="c", size=13, after=8)
    table(doc, ["", "Informație"], [
        ["1. Denumirea", FIRMA["denumire"]],
        ["2. Codul fiscal", FIRMA["cui"]],
        ["3. Adresa sediului central", FIRMA["sediu"]],
        ["4. Reprezentant legal / administrator", FIRMA["admin"]],
        ["5. Telefon", FIRMA["tel"]],
        ["6. Fax", "–"],
        ["7. E-mail", FIRMA["email"]],
        ["8. Cont bancar (IBAN) / banca", None],
        ["9. Certificatul de înregistrare", [f"{FIRMA['rc']}, ", Y("CUI 39666285, emis de ONRC Buzău în 2018 – data exactă din certificat")]],
        ["10. Obiectul principal de activitate (CAEN)", Y("4391 – Lucrări de învelitori, șarpante și terase la construcții (de verificat în certificatul constatator)")],
        ["11. Puncte de lucru", Y("– (dacă este cazul)")],
        ["12. Piața principală a afacerilor", "Lucrări de învelitori, tinichigerie și hidroizolații, județul Buzău și județele limitrofe"],
        ["Cifra de afaceri pe ultimul an financiar (31.12.2025)", ["3.214.066 lei (", Y("echivalent euro la cursul mediu BNR 2025"), ")"]],
    ], widths=[6, 11])
    semnatura(doc)


def genereaza_docx(cheie):
    L = LICITATII[cheie]
    doc = new_doc()
    opis = ["Scrisoare de înaintare și opis",
            "Certificat constatator emis de O.N.R.C. (cu CAEN 4391 autorizat)",
            "Propunerea tehnică",
            "Formularul de ofertă",
            "Anexa la formularul de ofertă",
            "Propunerea financiară: F3 cu prețuri unitare, C6, C7, C8, C9, grafic de execuție fizic și valoric",
            "Declarație privind însușirea modelului de contract",
            "Declarație privind respectarea art. 51 din Legea nr. 98/2016 (mediu, social, relații de muncă)",
            "Declarație privind evitarea conflictului de interese (art. 59–60 din Legea nr. 98/2016)"]
    sectiuni = [propunere_tehnica, formular_oferta, anexa_oferta, decl_contract, decl_art51, decl_art60]
    if L.get("anexa_detaliata"):
        sectiuni[2] = anexa_detaliata
        opis[4] = "Anexa la formularul de ofertă – centralizator de prețuri (material / manoperă pe poziții)"
    if L.get("formular"):
        sectiuni[1] = globals()[L["formular"]]
    if L.get("anexa_fn"):
        sectiuni[2] = globals()[L["anexa_fn"]]
    if L.get("fara_decl_contract"):
        sectiuni.remove(decl_contract)
        opis.remove("Declarație privind însușirea modelului de contract")
    if cheie == "c4":
        opis += ["Declarație privind neîncadrarea în art. 164, 165 și 167 din Legea nr. 98/2016",
                 "Lista lucrărilor similare executate, cu documente constatatoare",
                 "Lista nominală a personalului și a autovehiculelor pentru acces în cazarmă"]
        sectiuni += [decl_164_165_167, experienta, lista_personal]
    elif cheie in ("romeo", "loto", "cfr_galati", "cfr_mangalia", "cfr_sibiu", "salubris", "bjt_tulcea",
                   "dgaspc_mangalia", "tuiasi_t20", "campina", "termocentrale", "depabd", "cfr_rad", "fantanele", "teatru_bacau", "cfr_admin",
                   "cfr_remiza", "cfr_grivita", "leresti"):
        opis += ["Declarație privind neîncadrarea în art. 164, 165 și 167 din Legea nr. 98/2016",
                 "Lista lucrărilor similare executate, cu documente constatatoare (informativ)"]
        sectiuni += [decl_164_165_167, experienta]
    if L.get("experienta"):
        opis = [o.replace(" (informativ)", "") for o in opis]
    opis += L.get("opis_extra", [])
    for nume, titlu in L.get("extra", []):
        opis.append(titlu)
        sectiuni.append(globals()[nume])
    if L.get("decl_garantie"):
        opis += ["Declarație privind perioada de garanție acordată lucrărilor (min. 36 de luni)",
                 "Fișele tehnice și declarațiile de performanță ale materialelor (membrane bituminoase fără ardezie "
                 "și cu ardezie)"]
        sectiuni += [decl_garantie]
    if L.get("sectorial"):
        opis.insert(1, "DUAE completat în SEAP (răspuns la DUAE-cererea entității contractante)")
        if not L.get("fara_gp"):
            opis.insert(2, "Dovada constituirii garanției de participare")
    if L.get("vizita"):
        opis.insert(3, "Confirmarea vizitării amplasamentului (obligatorie – fără ea oferta nu este luată în considerare)")
    scrisoare(doc, L, opis)
    for s in sectiuni:
        page_break(doc)
        s(doc, L)
    if L.get("sectorial") or L.get("lege99"):
        lege_sectoriala(doc, L)
    footer(doc, f"{FIRMA['denumire']} – Ofertă „{L['titlu']}”")
    OUT.mkdir(exist_ok=True)
    path = OUT / f"Dosar_oferta_BILZI_{L['fisier']}.docx"
    doc.save(path)
    compacteaza_docx(path)
    return path


SECTORIAL = [
    ("respectarea art. 51 din Legea nr. 98/2016 privind achizițiile publice",
     "respectarea obligațiilor de mediu, sociale și de muncă – Legea nr. 99/2016 privind achizițiile sectoriale"),
    ("respectarea art. 51 din Legea nr. 98/2016", "obligațiile de mediu, sociale și de muncă (Legea nr. 99/2016)"),
    ("art. 59–60 din Legea nr. 98/2016 privind achizițiile publice",
     "art. 72–73 din Legea nr. 99/2016 privind achizițiile sectoriale"),
    ("art. 59–60 din Legea nr. 98/2016", "art. 72–73 din Legea nr. 99/2016"),
    ("prevăzute la art. 60 din Legea nr. 98/2016", "prevăzute la art. 73 din Legea nr. 99/2016"),
    ("art. 21 alin. (5) și (6) din H.G. nr. 395/2016", "H.G. nr. 394/2016"),
    ("având în vedere și prevederile art. 61 din Legea nr. 98/2016", "conform Legii nr. 99/2016"),
    ("ART. 164, 165 ȘI 167 DIN LEGEA NR. 98/2016", "ART. 177, 178 ȘI 180 DIN LEGEA NR. 99/2016"),
    ("art. 164, 165 și 167 din Legea nr. 98/2016", "art. 177, 178 și 180 din Legea nr. 99/2016"),
    ("art. 164 alin. (1) din Legea nr. 98/2016", "art. 177 alin. (1) din Legea nr. 99/2016"),
    ("art. 165 din Legea nr. 98/2016", "art. 178 din Legea nr. 99/2016"),
    ("art. 167 alin. (1) din Legea nr. 98/2016", "art. 180 alin. (1) din Legea nr. 99/2016"),
    ("anunțului de cumpărare directă", "anunțului de participare simplificat"),
    ("Legea nr. 98/2016", "Legea nr. 99/2016"),
]


def lege_sectoriala(doc, L=None):
    """Contract sectorial (CFR): trimiterile la Legea nr. 98/2016 devin trimiteri la Legea nr. 99/2016."""
    pars = list(doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                pars += c.paragraphs
    for par in pars:
        for run in par.runs:
            x = run.text
            for a, b in SECTORIAL:
                if L and L.get("lege99") and a == "anunțului de cumpărare directă":
                    continue
                x = x.replace(a, b)
            if L and "licitație deschisă" in L.get("procedura", ""):
                x = x.replace("anunțului de participare simplificat", "anunțului de participare")
            if x != run.text:
                run.text = x


def compacteaza_docx(path):
    """Scoate din șablonul python-docx părțile nefolosite (stylesWithEffects, miniatura), ca fișierul să fie mic."""
    scoase = ("word/stylesWithEffects.xml", "docProps/thumbnail.jpeg")
    with zipfile.ZipFile(path) as z:
        parti = {n: z.read(n) for n in z.namelist() if n not in scoase}
    for n in ("[Content_Types].xml", "_rels/.rels", "word/_rels/document.xml.rels"):
        x = parti[n].decode("utf-8")
        x = re.sub(r'<Override[^>]*(stylesWithEffects|thumbnail)[^>]*/>', "", x)
        x = re.sub(r'<Relationship[^>]*(stylesWithEffects|thumbnail)[^>]*/>', "", x)
        parti[n] = x.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for n, data in parti.items():
            z.writestr(n, data)


# ---------------------------------------------------------------- propunere financiară (xlsx)

GALBEN = PatternFill("solid", fgColor="FFFF00")
GRI = PatternFill("solid", fgColor="D9E2F3")
SUBTOTAL = PatternFill("solid", fgColor="EDEDED")
LEI = '#,##0.00'


def genereaza_xlsx(cheie):
    """F3 cu articolele și cantitățile din documentația de atribuire; prețurile unitare (galben) se completează,
    totalurile, TVA-ul și graficul de execuție se calculează din formule."""
    L = LICITATII[cheie]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "F3"
    bold = Font(bold=True)
    ws["A1"] = FIRMA["denumire"]
    ws["A1"].font = bold
    ws["A2"] = f"Obiectiv: {L['titlu']} – Beneficiar: {L['autoritate_scurt']}"
    ws["A3"] = "FORMULAR F3 – Lista cu cantitățile de lucrări pe categorii de lucrări (cu prețuri)"
    ws["A3"].font = Font(bold=True, size=13)
    hdr = ["Nr.", "Cod articol", "Capitol de lucrări", "U.M.", "Cantitate", "Preț unitar fără TVA (lei)",
           "Total fără TVA (lei)"]
    for c, h in enumerate(hdr, 1):
        cell = ws.cell(5, c, h)
        cell.font = bold
        cell.fill = GRI
    r = 6
    subtotaluri, capitole = [], []
    for cap, articole in L["f3"]:
        ws.cell(r, 1, cap).font = bold
        r += 1
        first = r
        for n, (cod, den, um, cant) in enumerate(articole, 1):
            ws.cell(r, 1, n)
            ws.cell(r, 2, cod)
            ws.cell(r, 3, den)
            ws.cell(r, 4, um)
            ws.cell(r, 5, cant).number_format = '#,##0.00'
            ws.cell(r, 6).fill = GALBEN
            ws.cell(r, 6).number_format = LEI
            ws.cell(r, 7, f"=ROUND(E{r}*F{r},2)").number_format = LEI
            r += 1
        ws.cell(r, 3, f"Total {cap}").font = bold
        ws.cell(r, 7, f"=SUM(G{first}:G{r - 1})").number_format = LEI
        for c in range(1, 8):
            ws.cell(r, c).fill = SUBTOTAL
        subtotaluri.append(f"G{r}")
        capitole.append((cap, f"F3!G{r}"))
        r += 2
    tot = r
    ws.cell(r, 3, "TOTAL GENERAL fără TVA").font = bold
    ws.cell(r, 7, "=" + "+".join(subtotaluri)).number_format = LEI
    ws.cell(r + 1, 3, "TVA 21%")
    ws.cell(r + 1, 7, f"=ROUND(G{r}*0.21,2)").number_format = LEI
    ws.cell(r + 2, 3, "TOTAL GENERAL cu TVA").font = bold
    ws.cell(r + 2, 7, f"=G{r}+G{r + 1}").number_format = LEI
    ws.cell(r + 4, 3, "Valoarea estimată de autoritatea contractantă (fără TVA) – oferta nu o poate depăși")
    ws.cell(r + 4, 7, L["valoare"]).number_format = LEI
    ws.cell(r + 5, 3, "Diferență față de valoarea estimată (trebuie să fie ≥ 0)")
    ws.cell(r + 5, 7, f"=G{r + 4}-G{tot}").number_format = LEI
    ws.cell(r + 7, 1, "Notă: " + L["note_f3"]).font = Font(italic=True, size=9)
    ws.cell(r + 8, 1, "Prețurile unitare includ materialele, manopera, utilajele, transportul, cheltuielile indirecte și "
                      "profitul. Se completează doar celulele galbene.").font = Font(italic=True, size=9)
    ws.cell(r + 10, 1, f"Data: ____________        {FIRMA['admin']} – administrator, semnătura și ștampila")
    for col, w in zip("ABCDEFG", [6, 11, 70, 7, 11, 16, 18]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=6, max_row=r, max_col=3):
        row[2].alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")

    # Anexa la formularul de ofertă
    an = wb.create_sheet("Anexa oferta")
    an["A1"] = "ANEXA LA FORMULARUL DE OFERTĂ"
    an["A1"].font = Font(bold=True, size=13)
    an["A2"] = f"Titlul contractului: „{L['titlu']}”"
    an["A4"], an["B4"] = "Denumire", "Valoare lei (fără TVA)"
    an["A4"].font = an["B4"].font = bold
    for k, (cap, ref) in enumerate(capitole, 5):
        an.cell(k, 1, cap)
        an.cell(k, 2, f"={ref}").number_format = LEI
    k = 5 + len(capitole)
    an.cell(k, 1, "TOTAL fără TVA").font = bold
    an.cell(k, 2, f"=F3!G{tot}").number_format = LEI
    an.cell(k + 1, 1, "TVA 21%")
    an.cell(k + 1, 2, f"=F3!G{tot + 1}").number_format = LEI
    an.cell(k + 2, 1, "TOTAL cu TVA").font = bold
    an.cell(k + 2, 2, f"=F3!G{tot + 2}").number_format = LEI
    an.column_dimensions["A"].width = 70
    an.column_dimensions["B"].width = 22

    # Grafic de execuție fizic și valoric (procente pe săptămâni, de completat)
    gr = wb.create_sheet("Grafic")
    sapt = L["saptamani"]
    gr["A1"] = "GRAFIC DE EXECUȚIE FIZIC ȘI VALORIC"
    gr["A1"].font = Font(bold=True, size=13)
    gr["A2"] = f"Durata: {L['durata']}. În celulele galbene se trece procentul din capitol executat în fiecare săptămână."
    gr.cell(4, 1, "Capitol").font = bold
    gr.cell(4, 2, "Valoare (lei)").font = bold
    for w in range(sapt):
        gr.cell(4, 3 + w, f"S{w + 1}").font = bold
    gr.cell(4, 3 + sapt, "Total %").font = bold
    for k, (cap, ref) in enumerate(capitole, 5):
        gr.cell(k, 1, cap)
        gr.cell(k, 2, f"={ref}").number_format = LEI
        for w in range(sapt):
            gr.cell(k, 3 + w).fill = GALBEN
            gr.cell(k, 3 + w).number_format = '0%'
        c0 = openpyxl.utils.get_column_letter(3)
        c1 = openpyxl.utils.get_column_letter(2 + sapt)
        gr.cell(k, 3 + sapt, f"=SUM({c0}{k}:{c1}{k})").number_format = '0%'
    k = 5 + len(capitole)
    gr.cell(k, 1, "Valoare executată pe săptămână (lei)").font = bold
    for w in range(sapt):
        col = openpyxl.utils.get_column_letter(3 + w)
        gr.cell(k, 3 + w, "=" + "+".join(f"$B${i}*N({col}{i})" for i in range(5, k))).number_format = LEI
    gr.column_dimensions["A"].width = 55
    gr.column_dimensions["B"].width = 16

    OUT.mkdir(exist_ok=True)
    path = OUT / f"Propunere_financiara_BILZI_{L['fisier']}.xlsx"
    wb.save(path)
    return path


# ---------------------------------------------------------------- licitații 18.12.2026
_F3_FANT = [
    ("RPCT26B1", "Desfacere învelitoare existentă", "mp", 480),
    ("CK19A1", "Montaj lambriuri lemn", "mp", 60),
    ("7100461", "Lambriu lemn grosime 19 mm", "mp", 61.8),
    ("CE05A1", "asim – Montaj sistem învelitoare metalică cu prindere click, accesorii metalice și sistem pluvial",
     "mp", 500),
    ("7100460", "Scândură dimensionată 10 cm × 2,5 cm / 4 ml", "mc", 6.5),
    ("7100462", "Șipcă 5 cm × 2,5 cm / 4 ml", "buc", 250),
    ("7100463", "Cuie 80", "kg", 5),
    ("7100464", "Cuie 100", "kg", 5),
    ("7100465", "Cuie striate 800–4000 buc/cutie", "buc", 2),
    ("7100466", "Gaz Hilti pentru pistol cuie", "buc", 4),
    ("7100467", "Capse prindere folie", "buc", 4),
    ("7100468", "Scândură tivită", "mc", 2),
    ("7100650", "Jgheab L=3 ml", "buc", 10),
    ("7100651", "Brățară jgheab", "buc", 17),
    ("7100652", "Capac universal jgheab", "buc", 25),
    ("7100654", "Cârlig jgheab scurt 185 mm", "buc", 138),
    ("7100655", "Colțar exterior 90 grade", "buc", 3),
    ("7100656", "Colțar interior 90 grade", "buc", 2),
    ("7100657", "Racord jgheab–burlan", "buc", 17),
    ("7100658", "Cot burlan 60 grade", "buc", 48),
    ("7100660", "Prelungitor burlan L=1 m", "buc", 16),
    ("7100661", "Burlan L=3 m", "buc", 22),
    ("7100662", "Brățară burlan", "buc", 40),
    ("7100663", "Ramificație burlan", "buc", 1),
    ("7100664", "Jgheab L=4 m", "buc", 16),
    ("7100667", "Tablă GreenCoat Pural Matt BT 0,53 RAL 7016 gri grafit Clasic Click (sau echivalent)", "mp", 564),
    ("7100668", "Tablă plană 1250×2000", "buc", 3),
    ("7100669", "Element special streașină", "buc", 31),
    ("7100670", "Element special fronton", "buc", 37),
    ("7100671", "Element special coamă", "buc", 33),
    ("7100672", "Element special dolie", "buc", 17),
    ("7100673", "Element special calcan", "buc", 27),
    ("7100674", "Element special etanșare", "buc", 66),
    ("7100675", "Set parazăpadă bare 3 m + prindere", "buc", 22),
    ("7100676", "Adeziv sigilant Colonzinc 290 ml", "buc", 4),
    ("7100678", "Șurub fixare 4,8×35 mm 250 buc/cutie", "buc", 1),
    ("7100679", "Șurub coasere 4,8×20 mm 250 buc/cutie", "buc", 1),
    ("7100680", "Vopsea retuș 0,1 l", "buc", 1),
    ("7100681", "Folie anticondens 140 – 75 mp/rolă", "buc", 9),
    ("7100682", "Șurub clasic 500 buc/cutie zincat", "buc", 12),
    ("CN09A1", "Vopsitorii pe lambriu de lemn, executate cu vopsele de ulei în 2 straturi", "mp", 150),
    ("6103218", "Vopsea ulei orice culoare", "kg", 36),
]

LICITATII.update({
    "fantanele": {
        "fisier": "ADV1561826_DS_Bacau_cazare_OS_Fantanele",
        "valabilitate": "90 (nouăzeci)",
        "titlu": "Lucrări refacere acoperiș spații de cazare DSBC 2026 II (O.S. Fântânele)",
        "autoritate": "REGIA NAȚIONALĂ A PĂDURILOR – ROMSILVA prin DIRECȚIA SILVICĂ BACĂU",
        "autoritate_scurt": "Direcția Silvică Bacău (O.S. Fântânele)",
        "email_depunere": "anunturi.seap@bacau.rosilva.ro",
        "nr_anunt": "ADV1561826",
        "data_anunt": "17.12.2026",
        "termen": "23.12.2026",
        "ora": "15:00",
        "cpv": "45261910-6 – Reparare de acoperișuri",
        "valoare": 155100.27,
        "amplasament": "Spațiile de cazare ale Ocolului Silvic Fântânele, județul Bacău (Direcția Silvică Bacău)",
        "procedura": "cumpărare directă",
        "durata": "2 (două) luni efective de la ordinul de începere (caietul de sarcini nr. 12439/02.12.2026 și art. 5.1 "
                  "din proiectul de contract)",
        "garantie": "24",
        "catalog": True,
        "decizie": "Pădureanu Leonard – Director, Bitir Ioan – Director Tehnic, Tabacaru Ion – Director Economic",
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 200 km (Buzău – Focșani – Bacău – Fântânele; adresa exactă a cantonului se confirmă cu O.S.)",
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Execuție, calitate, SSM, legătura cu O.S. Fântânele"],
            ["Dulgheri", Y("2"), "Structura suport (scândură, șipci), lambriu"],
            ["Montatori învelitori / tinichigii", Y("3"), "Folie, tablă click, elemente speciale, parazăpezi, pluvial"],
            ["Muncitori necalificați", Y("2"), "Desfaceri, manipulare materiale, deșeuri, vopsire lambriu (ajutor)"],
        ],
        "utilaje": [
            "autocamion pentru materiale (Buzău – Fântânele) și autoutilitară/microbuz pentru echipă și scule;",
            "schele metalice și scări, linii de ancorare, hamuri, plase de protecție, prelate pentru închiderea zilnică;",
            "scule electrice profesionale: fierăstraie circulare, mașini de înșurubat, foarfeci și clești pentru tablă, "
            "pistol de cuie cu gaz, capsator pentru folie;",
            "containere pentru deșeuri (2 × 7 mc) și tobogan de evacuare;",
            "echipamente individuale de protecție pentru lucrul la înălțime.",
        ],
        "saptamani": 8,
        "durata_scurt": "2 luni (8 săptămâni)",
        "lucrari": [
            "desfacerea învelitorii existente (480 mp), coborârea controlată, sortarea și evacuarea deșeurilor;",
            "structura suport a învelitorii din scândură dimensionată 10×2,5 cm (6,5 mc), șipci 5×2,5 cm (250 buc) și "
            "scândură tivită (2 mc), cu folie anticondens 140 g/mp (9 role) prinsă cu capse;",
            "învelitoare metalică modulară cu prindere click (fixare ascunsă) din tablă GreenCoat Pural BT 0,53 mm, "
            "zinc min. 275 g/mp, RAL 7016 gri grafit (564 mp), cu elemente speciale din același material: streașină "
            "(31 buc), fronton (37), coamă (33), dolie (17), calcan (27), etanșare (66) și tablă plană (3 foi);",
            "sistem parazăpadă cu bare din țeavă de oțel prevopsită Z200 (22 seturi de 3 m cu prinderi);",
            "sistem pluvial 125/90 din tablă de 0,60 mm (Scandic Color GreenCoat RWS sau echivalent): jgheaburi "
            "(10 × 3 m + 16 × 4 m), 138 cârlige, burlane (22 × 3 m), coturi, racorduri, colțare, capace, brățări;",
            "montaj lambriu din lemn de 19 mm (60 mp) și vopsirea lambriului în 2 straturi (150 mp), RAL 7033;",
            "curățenia finală, evacuarea deșeurilor și recepția la terminarea lucrărilor.",
        ],
        "etape": [
            "Săptămâna 1 – Ordinul de începere, predarea amplasamentului, transportul materialelor (Buzău – Fântânele), "
            "organizarea de șantier, delimitarea zonei de lucru.",
            "Săptămânile 1–3 – Desfacerea învelitorii pe tronsoane, verificarea șarpantei, structura suport din scândură "
            "și șipci, folia anticondens; fiecare tronson se închide în aceeași zi (prelate pe timp de ploaie).",
            "Săptămânile 3–6 – Montajul tablei click de la streașină spre coamă; coame, dolii, calcane, borduri, "
            "elemente de etanșare, parazăpezi.",
            "Săptămânile 6–7 – Sistemul pluvial (jgheaburi, burlane, racorduri), lambriul de lemn.",
            "Săptămâna 8 – Vopsirea lambriului în 2 straturi, retușuri, curățenie, evacuarea deșeurilor, recepția.",
        ],
        "materiale": [
            "tablă click ", Y("RA1 Mat Premium Plus GreenCoat Pural BT 0,53 mm RAL 7016 (sau echivalent – producătorul "
            "și denumirea comercială se confirmă la comandă, cu fișă tehnică, declarație de performanță și garanție "
            "50 ani coroziune / 35 ani culoare)"), "; elemente speciale din același material; sistem pluvial ",
            Y("Scandic Color 0,60 mm GreenCoat RWS sau echivalent"), "; parazăpezi cu țeavă Z200 prevopsită; folie "
            "anticondens 140 g/mp; scândură și șipci de rășinoase; lambriu 19 mm; vopsea pe bază de apă RAL 7033; "
            "șuruburi de fixare și coasere, adeziv Colonzinc.",
        ],
        "f3": [("Deviz ofertă DMI054 (varianta II) – Refacere acoperiș spații de cazare O.S. Fântânele", _F3_FANT)],
        "note_f3": "Sursa: Anexa 1 la caietul de sarcini nr. 12439/02.12.2026 – Lista cu cantitățile de lucrări (F3, "
                   "deviz ofertă DMI054 varianta II), 42 de poziții cu aceleași coduri și cantități. Cumpărare directă, "
                   "prețul cel mai scăzut; fără cerințe de experiență, cifră de afaceri sau ISO (doar certificat ONRC). "
                   "Garanție 24 luni, GBE 5%, durata 2 luni. Oferta pe e-mail la anunturi.seap@bacau.rosilva.ro + "
                   "prețul publicat în catalogul SICAP până la 23.12.2026 ora 15:00. Transportul, cazarea echipei și "
                   "containerele de deșeuri sunt incluse în prețul articolelor de manoperă (F3 nu are rânduri pentru "
                   "ele).",
    },
})


# ---------------------------------------------------------------- licitații 22.12.2026
LICITATII.update({
    "teatru_bacau": {
        "fisier": "Bacau_222287_Teatrul_de_Vara",
        "valabilitate": "90 (nouăzeci)",
        "titlu": "Lucrări de reparații și reetanșare a acoperișului la clădirea Teatrului de Vară „Radu Beligan” Bacău",
        "autoritate": "MUNICIPIUL BACĂU",
        "autoritate_scurt": "Municipiul Bacău",
        "email_depunere": "lacramioara.lita@primariabacau.ro",
        "intro": "Ca urmare a Invitației de participare nr. 222287 din 18.12.2026,",
        "nr_anunt": "Invitația 222287/18.12.2026",
        "data_anunt": "21.12.2026",
        "termen": "18.01.2027",
        "ora": "neprecizată – se depune cel târziu în ziua lucrătoare anterioară",
        "cpv": "45453000-7, 45261900-3, 45261310-0, 45421100-5",
        "valoare": 215000.00,
        "amplasament": "Teatrul de Vară „Radu Beligan”, str. Vasile Alecsandri nr. 39 bis, municipiul Bacău",
        "procedura": "achiziție directă",
        "durata": "60 (șaizeci) de zile calendaristice de la data prevăzută în ordinul de începere",
        "garantie": "60 (5 ani – reetanșarea învelitorii din tablă) și, respectiv, 120 (10 ani – hidroizolația cu membrane "
                    "bituminoase)",
        "catalog": False, "fara_decl_contract": True, "formular": "formular_bacau",
        "extra": [("centralizator_bacau", "Anexa 2 – Centralizatorul cheltuielilor pe categorii de lucrări, obiect"),
                  ("decl_asumare_caiet", "Declarație privind asumarea cerințelor din caietul de sarcini")],
        "opis_extra": ["Fișele tehnice și declarațiile de performanță ale materialelor (membrane, amorsă, șuruburi cu "
                       "șaibă EPDM, șnur de mastic bituminos, bandă bituminoasă, tablă)"],
        "decizie": Y("Lucian-Daniel Stanciu-Viziteu – Primar, Mihaela Grosu – Șef Serviciu Achiziții Publice și "
                     "Contractare Servicii Sociale, Daniel Roșu – Șef Serviciu (semnatarii documentației; lista completă "
                     "se confirmă la Serviciul Achiziții, tel. 0234 581 849)"),
        "experienta": False, "acces": False, "vizita": False,
        "distanta": "cca. 185 km (Buzău – Focșani – Adjud – Bacău)",
        "saptamani": 8,
        "durata_scurt": "60 de zile calendaristice (8 săptămâni)",
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Execuție, calitate, SSM, legătura cu beneficiarul"],
            ["Montatori învelitori metalice / tinichigii", Y("3"), "Șuruburi, șnur de mastic, dolii, deversoare, aticuri"],
            ["Hidroizolatori (montatori membrane termosudabile)", Y("2"), "Amorsă, membrane, receptori, aeratoare"],
            ["Muncitori necalificați", Y("2"), "Desprinderea membranei vechi, manipulare materiale, deșeuri, curățenie"],
        ],
        "utilaje": [
            "autocamion pentru materiale și autoutilitară/microbuz pentru echipă și scule;",
            "nacelă autoridicătoare și automacara, închiriate pentru zilele de acces și ridicare a materialelor;",
            "linii de viață, puncte de ancorare, hamuri și corzi de asigurare pentru lucrul pe suprafața boltită;",
            "mașini de înșurubat cu limitator de cuplu, scule de tăiat și fălțuit tablă;",
            "arzătoare cu furtun și regulator de presiune, butelii cu gaz, role de presare;",
            "stingătoare la fiecare punct de lucru cu flacără deschisă; echipament individual de protecție.",
        ],
        "lucrari": [
            "Zona 1 – revizia învelitorii din tablă curbată (2.580 mp): înlocuirea integrală a șuruburilor cu șuruburi "
            "autoforante noi cu șaibă EPDM, înlocuirea garniturilor deteriorate la străpungeri și inserarea unui șnur "
            "continuu de mastic bituminos la suprapunerile longitudinale și transversale;",
            "modificarea tablei de dolie și confecționarea capacului deversor la liniile de convergență transversale (160 m);",
            "bandă bituminoasă de etanșare a petrecerilor la gurile de aerisire (40 m), cu suprapuneri de min. 10 cm;",
            "Zona 2 – terasa spațiilor tehnice și a cabinelor actorilor (470 mp): desprinderea membranei existente, "
            "curățarea suportului, amorsarea în două straturi;",
            "hidroizolație nouă din membrane bituminoase termosudabile în două straturi (470 mp), cu racorduri la "
            "elementele verticale;",
            "4 guri de scurgere (receptori), 4 parafrunzare și 4 aeratoare de hidroizolație;",
            "repararea/înlocuirea, după caz, a tablei de protecție a aticurilor (tablă min. 0,5 mm);",
            "transportul materialelor, colectarea selectivă și evacuarea deșeurilor la centre autorizate.",
        ],
        "etape": [
            "Săptămâna 1 – ordinul de începere, predarea amplasamentului, măsurători comune, convențiile de mediu, SSM și "
            "situații de urgență; aprovizionare; montarea liniilor de viață și împrejmuirea zonei de lucru.",
            "Săptămânile 1–5 (Zona 1) – verificarea placă cu placă, apoi, pe tronsoane: desfacerea șuruburilor, curățarea "
            "petrecerii, inserarea șnurului de mastic, montarea șuruburilor noi cu strângere controlată, fără deformarea "
            "tablei sau strivirea garniturii. Fiecare tronson se închide în aceeași zi.",
            "Săptămânile 4–6 – modificarea doliilor, capacele deversoare, tabla aticurilor cu pantă de scurgere, banda "
            "bituminoasă pe toată circumferința gurilor de aerisire.",
            "Săptămânile 5–7 (Zona 2) – desprinderea membranei vechi pe porțiuni, curățare, amorsă în două straturi (uscare "
            "min. 2 ore), receptori și aeratoare; primul strat de membrană din zona cea mai joasă spre amonte, țesut, cu "
            "suprapuneri de min. 10 cm frontal și 7 cm longitudinal; verificare prin ciocănire și proces-verbal de lucrări "
            "ascunse; al doilea strat decalat, cu sudurile primului strat acoperite de mijlocul membranei superioare. "
            "Lucrările la cald se fac numai la peste 5 °C și fără ploaie, ninsoare, ceață sau vânt puternic (C112-86).",
            "Săptămâna 8 – verificarea etanșeității și a cuplului de strângere, prin sondaj; remedieri, curățarea "
            "acoperișului, evacuarea deșeurilor, documentele de calitate și recepția.",
            "Lucrările zgomotoase sau care cer acces la scenă se programează împreună cu beneficiarul, în funcție de "
            "programul de spectacole.",
        ],
        "materiale": [
            "șuruburi autoforante zincate cu șaibă de etanșare EPDM; șnur de mastic bituminos elastic, rezistent la UV; ",
            Y("membrane bituminoase SBS termosudabile – strat 1 de 4 kg/mp fără ardezie și strat 2 cu ardezie (tipul exact "
              "și fișele tehnice se confirmă cu furnizorul, compatibile cu garanția de 10 ani)"),
            "; amorsă bituminoasă; bandă bituminoasă autoadezivă de 100 mm; receptori cu flanșă pentru membrane, "
            "parafrunzare, aeratoare; tablă prevopsită 0,50 mm (BILKA) pentru dolii, deversoare și aticuri.",
        ],
        "f3": [("Deviz ofertă – 1. Reparații acoperiș (Anexa nr. 1 la caietul de sarcini)", [
            ("RPCE01A%", "Amorsarea suprafețelor pentru aplicarea izolației hidrofuge, executată cu două straturi din "
                         "soluție bituminoasă de profunzime", "mp", 470),
            ("RPCE35A#", "Izolații hidrofuge la acoperiș cu membrane bituminoase, executate prin încălzire cu flacără, "
                         "2 straturi", "mp", 470),
            ("RPSXB16", "Montarea gurii de scurgere (receptor)", "buc", 4),
            ("RPCE27XA-asim", "Montat parafrunzare", "buc", 4),
            ("SB10XA-asim", "Montat aerator hidroizolație terasă la membrane bituminoase", "buc", 4),
            ("RPCI16XA-asim", "Revizia învelitorilor din tablă cutată (înlocuire șuruburi, garnituri și etanșare îmbinări)",
             "mp", 2580),
            ("RCSI18C%-asim", "Modificare tablă dolie și confecționare capac deversor la liniile de convergență "
                              "transversale", "m", 160),
            ("RPCI08C-01%-asim", "Aplicare bandă bituminoasă etanșare petreceri la partea superioară la hidroizolațiile "
                                 "actuale", "m", 40),
            ("TRA01A12", "Transportul rutier al materialelor, semifabricatelor cu autobasculanta pe dist. = 12 km", "t", 5.26),
            ("TRB05A29", "Transportul materialelor și deșeurilor prin purtat direct, materiale incomode sub 25 kg, "
                         "distanța 90 m", "t", 5.26),
        ])],
        "note_f3": "Sursa: Anexa nr. 1 la caietul de sarcini nr. 185130/07.09.2026 (Deviz „1”), 10 articole cu aceleași "
                   "coduri și cantități. Desprinderea membranei existente și eliminarea deșeurilor sunt incluse în art. 1, "
                   "iar repararea/înlocuirea tablei aticurilor (cca. 48 mp) în art. 7. Prețul din art. 9 acoperă transportul "
                   "real al materialelor până la Bacău. Cheltuieli indirecte 10%, ca în formularul autorității.",
    },
})


# ---------------------------------------------------------------- licitații 24.12.2026 (CFR Călători București)
_CFR_24 = {
    "valabilitate": "90 (nouăzeci)",
    "autoritate": "SNTFC „CFR CĂLĂTORI” S.A. – Sucursala Regională de Transport Feroviar de Călători București",
    "autoritate_scurt": "S.R.T.F.C. București",
    "data_anunt": "23.12.2026",
    "ora": "15:00",
    "cpv": "45261310-0 – Lucrări de hidroizolare",
    "procedura": "procedură simplificată (Legea nr. 99/2016)",
    "sectorial": True, "garantie": "24", "catalog": False,
    "experienta": False, "acces": False, "vizita": True,
    "formular": "formular_cfr_admin", "anexa_fn": "anexa_cfr_admin",
    "extra": [("decl_termen_garantie", "Declarație privind termenul de execuție și garanția (anexa la propunerea tehnică)"),
              ("tabel_cerinte_cfr", "Formularul de propunere tehnică (tabel cerință – mod de îndeplinire, Cap. 1–6)"),
              ("decl_asumare_caiet", "Declarație privind asumarea cerințelor din caietul de sarcini"),
              ("consimtamant", "Declarație privind acordul prelucrării datelor cu caracter personal (GDPR)")],
    "distanta": "cca. 115 km (Buzău – București)",
}
_DECIZIE_CFR = ("Ciprian Ștefan Franculescu – Director SRTFC București; Roxana Mihaela Mircioiu – Contabil Șef; %s – "
                "Consilier Juridic, Compartiment Juridic; Iuliana Talpiga – Șef Serviciu OTD și IT; Magdalena Manaila – "
                "Șef Serviciu Aprovizionare, Achiziții și Administrativ; Lucia Ivascu – Inginer, Serviciul "
                "Aprovizionare, Achiziții și Administrativ (din fișa de date %s)")
LICITATII.update({
    "cfr_remiza": {**_CFR_24,
        "fisier": "SCN1183324_CFR_Calatori_Bucuresti_remiza_linia_20_21",
        "titlu": "Modernizare acoperiș remiza circulară segmentul de la linia 20-21 și refacere sistem evacuare ape pluviale "
                 "pentru protejarea echipamentului „Instalație tensometrică echilibrare a sarcinilor pe roți la materialul "
                 "rulant, seria AET nr. 662002” la Depoul București Călători",
        "email_depunere": "depunere online în SEAP (procedura simplificată SCN1183324, nr. referință SRTFCBUC51/2026)",
        "nr_anunt": "SCN1183324", "termen": "13.01.2027", "valoare": 249172.19,
        "amplasament": "Depoul București Călători – remiza circulară, clădire Cântar, Calea Griviței nr. 347, sector 1, "
                       "București",
        "durata": "60 (șaizeci) de zile calendaristice de la predarea amplasamentului și emiterea ordinului de începere",
        "zile_executie": 60, "valabil_pana": "13.04.2027", "caiet_cfr": "BC 7.1/E1/41/1005/26.06.2026",
        "ref_garantie": "cap. 3.2", "saptamani": 9, "durata_scurt": "60 de zile calendaristice (9 săptămâni)",
        "decizie": _DECIZIE_CFR % ("Marinela Ciobanu", "DF1287404"),
        "norme": "Lucrările se execută cu respectarea Legii nr. 10/1995 privind calitatea în construcții, a HG nr. 343/2017 "
                 "privind recepția lucrărilor, a normativelor NP 121/2006, NP 040/2002 și NP 069/2002, a Legii nr. 50/1991 "
                 "și a celorlalte reglementări din caietul de sarcini, inclusiv a normelor specifice activității feroviare.",
        "nota_anexa": "Cantitățile de la pozițiile 3 (tone), 4 (ore) și 13 (set), necompletate în formular, sunt estimate de "
                      "ofertant. Poziția 2 cuprinde toate ridicările containerului necesare lucrării.",
        "opis_extra": ["Fișe tehnice și declarații de performanță: membrană cu ardezie 4 mm (armătură poliester 200 g/mp), "
                       "membrană SBS rezistentă la rădăcini, membrană pentru reparații, amorsă, mortar M100, jgheaburi și "
                       "burlane"],
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Execuție, calitate, SSM, legătura cu beneficiarul"],
            ["Hidroizolatori (membrane termosudabile)", Y("2"), "Amorsă, reparații, membrane, racorduri la sifoane"],
            ["Zidar", Y("1"), "Reparații placă cu mortar M100"],
            ["Tinichigiu", Y("1"), "Jgheaburi, burlane, coloane pluviale"],
            ["Muncitori necalificați", Y("2"), "Desfacerea hidroizolației vechi, deșeuri, manipulare, curățenie"],
        ],
        "utilaje": [
            "lift electric / elevator de materiale pentru transportul pe verticală;",
            "container metalic pentru deșeuri, amplasat în incintă; autocamion și autoutilitară;",
            "ciocane demolatoare și mașini de tăiat hidroizolația; arzătoare cu regulator de presiune, butelii, role;",
            "malaxor pentru mortar, scule pentru tinichigerie, mașini de găurit și înșurubat;",
            "linii de ancorare, hamuri, prelate de protecție și stingătoare la fiecare punct de lucru cu flacără.",
        ],
        "lucrari": [
            "desfacerea integrală a hidroizolației vechi (490 mp), până la placa suport, mecanic și manual;",
            "container în incintă, încărcarea și transportul deșeurilor la un operator autorizat;",
            "lift electric pentru materiale și deșeuri;",
            "repararea fisurilor și a zonelor degradate ale plăcii cu mortar M100 (10,78 mc);",
            "reparații locale cu membrană bituminoasă (300 mp, cca. 60% din suprafață);",
            "membrană termosudabilă SBS rezistentă la penetrarea rădăcinilor, cu granule de ardezie (303 mp);",
            "amorsă bituminoasă cu solvent pe întreaga suprafață (490 mp);",
            "membrană bituminoasă cu ardezie PA 4 mm, armătură din poliester 200 g/mp, lipită la cald (490 mp);",
            "jgheaburi cu cârlige (12 ml) și burlane cu H = 6 m (12 ml);",
            "refacerea sistemului de evacuare a apelor pluviale: racorduri la sifoane, coloane, piese de trecere, etanșări;",
            "protejarea instalației tensometrice și a celorlalte echipamente din clădire pe toată durata lucrărilor.",
        ],
        "etape": [
            "Înainte de ofertare – vizitarea obligatorie a amplasamentului și măsurători (suprafață, grosimea straturilor "
            "vechi, volumul real de mortar, sifoanele și coloanele pluviale).",
            "Săptămâna 1 – predarea amplasamentului, instructaje și convenții SSM, situații de urgență și mediu, organizarea de "
            "șantier, liftul, containerul, liniile de ancorare; acoperirea instalației tensometrice cu folie și prelate.",
            "Săptămânile 2–4 – pe tronsoane: desfacerea hidroizolației vechi, evacuarea deșeurilor, curățarea plăcii, "
            "reparațiile cu mortar M100. Zona descoperită se protejează în aceeași zi.",
            "Săptămânile 4–7 – amorsa pe suport uscat, reparațiile cu membrană, membrana SBS rezistentă la rădăcini pe zonele "
            "stabilite cu beneficiarul, racordurile la sifoane, apoi membrana finală cu ardezie, cu suprapuneri de min. 10 cm "
            "pe lungime și 15 cm la capete, din punctul cel mai jos.",
            "Săptămânile 7–8 – jgheaburi, burlane, coloane pluviale, etanșări.",
            "Săptămâna 9 – verificarea etanșeității, remedieri, curățenie, documentele de calitate și recepția.",
            "Lucrările cu flacără se fac numai pe vreme favorabilă, la temperatura indicată de producătorul membranei, cu "
            "permis de lucru cu foc.",
        ],
        "materiale": [
            Y("membrană bituminoasă cu ardezie de 4,2 mm, armătură din poliester (se confirmă la furnizor armătura de "
              "200 g/mp – General Membrane sau echivalent); membrană SBS rezistentă la rădăcini, cu ardezie (tip Graviflex sau "
              "echivalent – rezistența la rădăcini se confirmă din fișa tehnică)"),
            "; membrană PA4 pentru reparații locale; amorsă bituminoasă cu solvent; mortar M100; jgheaburi 125 mm și burlane "
            "90 mm din tablă prevopsită (BILKA); sifoane cu flanșă și parafrunzar; tuburi și piese pentru coloane pluviale.",
        ],
        "cerinte_cfr": [
            ("Introducere", "Cerințele caietului sunt acceptate ca minimale și sunt respectate integral."),
            ("Informații generale privind achiziția", "Lucrările se execută la remiza circulară (clădire Cântar), Depoul București "
             "Călători, Calea Griviței nr. 347, sector 1 (Propunerea tehnică, pct. 1)."),
            ("Obiectul contractului", "Executăm toate lucrările de la pct. 3.1 și din formularul de propunere financiară: "
             "desfacere 490 mp, deșeuri, lift, mortar M100, reparații cu membrană 300 mp, membrană rezistentă la rădăcini "
             "303 mp, amorsă și membrană cu ardezie 4 mm / poliester 200 g/mp 490 mp, jgheaburi, burlane, sistem pluvial. "
             "Respectăm NP 121/2006, NP 040/2002, NP 069/2002 și Legea 10/1995. Materialele au declarații de performanță / "
             "conformitate CE, agremente și fișe tehnice (Propunerea tehnică, pct. 2, 4 și 7)."),
            ("Capacitatea tehnică și profesională", "Personal calificat, cu relații contractuale; organizare de șantier, acces, "
             "SSM, PSI și norme feroviare în sarcina noastră; hidroizolația se execută numai pe vreme favorabilă; remediem orice "
             "degradare produsă (Propunerea tehnică, pct. 3, 5, 6 și 9)."),
            ("Termene de execuție", "60 de zile calendaristice de la predarea amplasamentului și ordinul de începere (graficul "
             "de execuție anexat)."),
            ("Recepția", "Recepție după verificarea etanșeității, a calității și a documentelor materialelor. Garanție 24 de luni; "
             "participăm la recepția finală, conform HG 343/2017, și remediem deficiențele fără costuri suplimentare "
             "(Propunerea tehnică, pct. 8)."),
        ],
        "f3": [("Modernizare acoperiș remiza circulară, segment linia 20-21", [
            ("1", "Desfacere hidroizolație existentă deteriorată, până la nivelul plăcii suport", "mp", 490),
            ("2", "Container pentru debarasare și evacuare deșeuri", "buc", 1),
            ("3", "Îndepărtarea deșeurilor, transportul deșeurilor la o rampă/groapă autorizată", "tona", 14),
            ("4", "Închiriere lift electric pentru manipularea materialelor pe acoperiș", "ora", 200),
            ("5", "Reparații fisuri placă cu mortar M100 (cca. 15% din suprafața acoperișului)", "mc", 10.78),
            ("6", "Reparații cu membrană bituminoasă (petice/straturi locale, cca. 60% din suprafață)", "mp", 300),
            ("7", "Membrană termosudabilă, bitum aditivat cu SBS, rezistență mare la penetrarea rădăcinilor, cașerată cu "
                  "granule ardezie", "mp", 303),
            ("8", "Aplicat amorsă pe bază de solvent General Membrane (sau echivalent)", "mp", 490),
            ("9", "Aplicare strat de membrană bituminoasă cu ardezie PA 4 mm, armătură poliester 200 g/mp, similar General "
                  "Membrane", "mp", 490),
            ("10", "Confecționat și montat jgheaburi inclusiv cârlige", "ml", 12),
            ("11", "Confecționat și montat burlane cu H = 6 m inclusiv cârlige", "ml", 12),
            ("12", "Refacere sistem evacuare ape pluviale – racorduri la sifoanele de acoperiș, coloane pluviale, piese de "
                   "trecere și etanșări", "buc", 1),
            ("13", "Material mărunt și alte materiale – elemente consumabile aferente execuției", "set", 1),
        ])],
        "note_f3": "Sursa: formularul din Documentația de atribuire și Caietul de sarcini nr. BC 7.1/E1/41/1005/26.06.2026. "
                   "Cantitățile lipsă din formular (14 t deșeuri, 200 ore de lift, 1 set) sunt estimate de ofertant. Poziția 7 "
                   "(303 mp) apare numai în formular, nu și în caiet – a fost ofertată. 10,78 mc de mortar înseamnă cca. 15 cm "
                   "grosime pe 15% din suprafață – de verificat la vizită. Poziția 12 include 2 sifoane și 12 m de coloane "
                   "(estimare). „Diverse și neprevăzute” (max. 20%) este sumă distinctă în contract și NU este inclusă în preț.",
    },
    "cfr_grivita": {**_CFR_24,
        "fisier": "SCN1183327_CFR_Calatori_Bucuresti_Revizia_Grivita",
        "titlu": "Modernizare acoperiș și refacere sistem evacuare ape pluviale clădire administrativă la Revizia de Vagoane "
                 "Grivița",
        "email_depunere": "depunere online în SEAP (procedura simplificată SCN1183327, nr. referință SRTFCBUC52/2026)",
        "nr_anunt": "SCN1183327", "termen": "15.01.2027", "valoare": 871155.73,
        "amplasament": "Revizia de Vagoane București Grivița, str. Carpați nr. 1-3, sector 1, București",
        "durata": "90 (nouăzeci) de zile calendaristice de la primirea ordinului de începere",
        "zile_executie": 90, "valabil_pana": "15.04.2027", "caiet_cfr": "BC 7.4/V3/3915/07.07.2026",
        "ref_garantie": "cap. 4.1", "saptamani": 13, "durata_scurt": "90 de zile calendaristice (13 săptămâni)",
        "decizie": _DECIZIE_CFR % ("Ștefania Lazăr", "DF1287406"),
        "norme": "Lucrările se execută cu respectarea Legii nr. 10/1995 privind calitatea în construcții, a HG nr. 343/2017 "
                 "privind recepția lucrărilor, a normativelor C 56/2002 și NP 040/2002, a ghidului GP 114-06, a Legii "
                 "nr. 50/1991 și a celorlalte reglementări din caietul de sarcini.",
        "nota_anexa": "Cantitățile de la pozițiile 2 (containere) și 4 (zile de lift), necompletate în formular, sunt estimate "
                      "de ofertant. Poziția 6 este ofertată cu EPS 200 de 10 cm grosime.",
        "opis_extra": ["Declarații de conformitate CE, agremente tehnice, fișe tehnice de securitate și certificate de calitate "
                       "pentru materiale (cerute în fișa de date, III.1.3): barieră de vapori/difuzie, EPS 200, membrană "
                       "4 kg/mp, membrană cu ardezie 5 kg/mp, amorsă, tablă, sifoane"],
        "personal": [
            ["Șef de echipă / conducător tehnic al lucrării", "1", "Execuție, calitate, SSM, legătura cu beneficiarul"],
            ["Hidroizolatori (membrane termosudabile)", Y("4"), "Barieră de vapori, termoizolație, amorsă, membrane, sifoane"],
            ["Zidari / șapiști", Y("2"), "Strat suport de 5 cm, pante"],
            ["Tinichigii", Y("2"), "Tabla de atic, coloane pluviale"],
            ["Muncitori necalificați", Y("4"), "Decopertare, deșeuri, manipulare materiale, curățenie"],
        ],
        "utilaje": [
            "lift electric / elevator de materiale și pompă/malaxor pentru stratul suport;",
            "containere metalice pentru deșeuri, amplasate în incintă; autocamion și autoutilitară;",
            "ciocane demolatoare și mașini de tăiat hidroizolația; arzătoare cu regulator de presiune, butelii, role;",
            "abkant și foarfeci pentru tablă, mașini de găurit și înșurubat;",
            "linii de ancorare, hamuri, prelate de protecție și stingătoare la fiecare punct de lucru cu flacără.",
        ],
        "lucrari": [
            "desfacerea integrală a hidroizolației vechi (2.100 mp), până la placa suport, mecanic și manual;",
            "containere în incintă, încărcarea și transportul deșeurilor (40 mc) la un operator autorizat;",
            "lift electric pentru materiale și deșeuri;",
            "membrană barieră de vapori și strat de difuzie 2 în 1, lipită la cald (1.800 mp);",
            "termoizolație din polistiren expandat EPS 200, 10 cm (1.800 mp);",
            "strat suport de egalizare de 5 cm, armat cu fibre, cu pante spre gurile de scurgere (2.100 mp);",
            "amorsă bituminoasă (2.100 mp);",
            "prim strat de membrană hidroizolantă P 4 kg/mp (2.100 mp) și strat final cu ardezie, 5 kg/mp (2.100 mp);",
            "înlocuirea tablei de atic (220 ml) cu tablă prevopsită, cu suprapuneri etanșe și fixare mecanică;",
            "refacerea sistemului de evacuare a apelor pluviale: racorduri la sifoane, coloane, piese de trecere, etanșări.",
        ],
        "etape": [
            "Înainte de ofertare – vizitarea obligatorie a amplasamentului și măsurători (suprafață, grosimea straturilor "
            "vechi, numărul gurilor de scurgere, înălțimea aticului, starea plăcii).",
            "Săptămâna 1 – predarea amplasamentului, permisele de lucru cu foc, organizarea de șantier, liftul, containerele, "
            "liniile de ancorare, aprovizionarea.",
            "Săptămânile 1–6 – pe tronsoane: decopertarea, evacuarea deșeurilor, curățarea și repararea plăcii, bariera de "
            "vapori. Zona descoperită se închide în aceeași zi cu bariera de vapori sau cu prelate.",
            "Săptămânile 3–9 – montarea plăcilor EPS 200 cu rosturi decalate și turnarea stratului suport de 5 cm, cu pante; "
            "înlocuirea sifoanelor și racordurile.",
            "Săptămânile 5–11 – amorsa pe suport uscat; primul strat de membrană; al doilea strat, cu ardezie, decalat față de "
            "primul, cu suprapuneri de min. 10 cm pe lungime și 15 cm la capete, din punctul cel mai jos.",
            "Săptămânile 10–12 – tabla de atic, coloanele pluviale, etanșarea marginilor.",
            "Săptămâna 13 – proba de etanșeitate, remedieri, curățenie, documentele de calitate și recepția.",
            "Lucrările cu flacără se fac numai pe vreme favorabilă, cu permis de lucru cu foc pentru fiecare operațiune.",
        ],
        "materiale": [
            Y("membrană barieră de vapori și difuzie 2 în 1; EPS 200 de 10 cm (grosimea nu este precizată în documentație – "
              "de confirmat prin clarificare)"),
            "; ciment, agregate și fibre pentru stratul suport; amorsă bituminoasă; membrană SBS 4 kg/mp; membrană SBS cu "
            "ardezie 5 kg/mp; sifoane cu flanșă și parafrunzar; tablă prevopsită 0,50 mm (BILKA) pentru atic; tuburi și "
            "piese pentru coloane pluviale.",
        ],
        "cerinte_cfr": [
            ("Generalități", "Decopertăm și refacem acoperișul clădirii administrative (cca. 2.100 mp) și sistemul pluvial; "
             "materialele au declarație de conformitate CE, agrement tehnic și fișe tehnice de securitate (Propunerea tehnică, "
             "pct. 1, 2 și 7)."),
            ("Cerințe minime", "Executăm lucrările pregătitoare, decopertarea, verificarea suportului și a pantelor, straturile "
             "noi, tinichigeria și sistemul pluvial; protejăm zonele și spațiile interioare; anunțăm beneficiarul dacă apar "
             "degradări suplimentare; lucrul cu flacără se face cu permis și mijloace PSI (Propunerea tehnică, pct. 2–4 și 9)."),
            ("Condiții de execuție", "90 de zile calendaristice de la ordinul de începere; transport și echipamente proprii; "
             "respectăm Legea 319/2006, HG 300/2006, HG 1048/2006, HG 1091/2006, HG 971/2006, OUG 195/2005 și OUG 92/2021; "
             "predăm fișele tehnice, declarațiile de conformitate, garanțiile, instrucțiunile de întreținere și procesele-verbale "
             "(Propunerea tehnică, pct. 3, 8, 9 și 10)."),
            ("Recepție, garanții și obligații", "Garanție 24 de luni pentru lucrare și 24 de luni pentru materiale; remediem pe "
             "cheltuiala noastră infiltrațiile și defectele apărute în garanție; recepție cu proces-verbal."),
            ("Condiții comerciale", "Acceptăm plata prin OP în 60 de zile de la înregistrarea facturii; oferta cuprinde toate "
             "lucrările și materialele necesare; garanția declarată devine obligație contractuală."),
            ("Bază legală și dispoziții finale", "Respectăm legislația de la cap. 6.1; predăm amplasamentul curat, fără deșeuri; "
             "remediem orice neconformitate în termenul stabilit de beneficiar."),
        ],
        "f3": [("Modernizare acoperiș și refacere sistem evacuare ape pluviale", [
            ("1", "Desfacere hidroizolație existentă deteriorată, până la nivelul plăcii suport", "mp", 2100),
            ("2", "Container pentru debarasare și evacuare deșeuri", "buc", 6),
            ("3", "Îndepărtarea deșeurilor, transportul deșeurilor la o rampă/groapă autorizată", "mc", 40),
            ("4", "Închiriere lift electric pentru manipularea materialelor pe acoperiș", "zi", 55),
            ("5", "Izolații hidrofuge executate la cald cu un strat de membrană – barieră de vapori și strat de difuzie 2 în 1",
             "mp", 1800),
            ("6", "Strat termoizolant pentru terase și acoperișuri, cu plăci polistiren expandat EPS 200", "mp", 1800),
            ("7", "Strat suport (egalizare) la repararea teraselor, grosime 5 cm", "mp", 2100),
            ("8", "Amorsarea suprafețelor pentru aplicarea stratului de hidroizolație, cu soluție bituminoasă", "mp", 2100),
            ("9", "Strat hidroizolant la cald cu membrană hidroizolantă, strat intermediar – prim strat P 4 kg", "mp", 2100),
            ("10", "Înlocuire tablă atic – demontarea șorțurilor existente și montarea unei table noi", "m", 220),
            ("11", "Refacere sistem evacuare ape pluviale – racorduri la sifoanele de acoperiș, coloane pluviale, piese de "
                   "trecere și etanșări", "buc", 1),
            ("12", "Izolație hidrofugă la acoperiș cu membrană bituminoasă cu ardezie, prin încălzire cu flacără – strat final "
                   "cu ardezie 5 kg", "mp", 2100),
        ])],
        "note_f3": "Sursa: formularul din Documentația de atribuire și Caietul de sarcini nr. BC 7.4/V3/3915/07.07.2026. "
                   "Cantitățile lipsă din formular (6 containere, 55 zile de lift) sunt estimate de ofertant. Grosimea EPS nu "
                   "este precizată: ofertat 10 cm. 40 mc de deșeuri pe 2.100 mp acoperă numai hidroizolația veche, nu și o "
                   "eventuală termoizolație sau șapă existentă. Poziția 11 include 10 sifoane și cca. 80 m de coloane "
                   "(estimare, numărul se verifică la vizită). Caietul indică 1.650.000 lei preț estimativ, iar anunțul "
                   "871.155,73 lei – s-a folosit valoarea din anunț.",
    },
})


# ---------------------------------------------------------------- licitații 01.01.2027 (Hidroelectrica)
import analize_bilzi

_HIDRO = "S.P.E.E.H. HIDROELECTRICA S.A. București"


def formular_hidro(doc, L):
    """Formularul PF din „Formulare și modele” (Hidroelectrica)."""
    c = L["calc"]
    antet(doc)
    P(doc, "Formular PF", align="r", size=9)
    P(doc, B("FORMULAR DE OFERTĂ"), align="c", size=13, after=4)
    P(doc, f"Pentru executarea lucrărilor: „{L['titlu']}”. Cod CPV: {L['cpv']}", align="c", after=8)
    P(doc, f"Către {_HIDRO}")
    P(doc, "Domnilor,")
    P(doc, f"1. Examinând documentația pentru elaborarea și prezentarea ofertei, subsemnații, reprezentanți ai ofertantului "
           f"{FIRMA['denumire']}, ne oferim ca, în conformitate cu prevederile și cerințele cuprinse în documentația mai sus "
           f"menționată, să executăm „{L['titlu']}”, cod CPV {L['cpv']}, la prețul de ", B(f"{lei(c['total'])} lei"),
      f" ({in_litere(c['total'])}), la care se adaugă taxa pe valoare adăugată în valoare de ", B(f"{lei(c['tva'])} lei"),
      f" ({in_litere(c['tva'])}).", align="j")
    for t in [
        "2. Ne angajăm ca, în cazul în care oferta noastră este stabilită ca fiind câștigătoare, să executăm lucrările în "
        "conformitate cu cerințele achizitorului.",
        "3. Ne angajăm să menținem această ofertă valabilă pentru o durată de 90 de zile de la data limită de depunere a "
        "ofertelor și ea va rămâne obligatorie pentru noi și poate fi acceptată oricând înainte de expirarea perioadei de "
        "valabilitate.",
        "4. Până la încheierea și semnarea contractului de achiziție sectorială, această ofertă, împreună cu comunicarea "
        "transmisă de dumneavoastră, prin care oferta noastră este stabilită ca fiind câștigătoare, vor constitui un contract "
        "angajant între noi.",
        "5. Am înțeles și consimțim ca, în cazul în care oferta noastră este stabilită ca fiind câștigătoare, să constituim "
        "garanția de bună execuție în conformitate cu prevederile din documentația pentru elaborarea și prezentarea ofertei "
        "(10% din valoarea fără TVA a contractului, în 5 zile lucrătoare de la semnare).",
        "6. Înțelegem că nu sunteți obligați să acceptați oferta cu cel mai scăzut preț sau oricare altă ofertă pe care o "
        "puteți primi."]:
        P(doc, t, align="j")
    semnatura(doc)


def _randuri_f3(L):
    """Prețuri unitare complete (cu CAM, indirecte și profit) pe poziții; rotunjirile se preiau la o poziție cu cantitate
    mică, al cărei total se declară separat, ca suma să dea exact totalul ofertei."""
    c = L["calc"]
    k = c["total"] / c["directe"]
    return [[cap, cod, den, um, cant, ofin.r2(sum(pu.values()) * k)] for cap, cod, den, um, cant, pu, _ in c["linii"]]


def anexa_hidro(doc, L):
    c = L["calc"]
    antet(doc)
    P(doc, B("ANEXA 1 – OFERTA FINANCIARĂ"), align="c", size=13, after=6)
    P(doc, f"„{L['titlu']}”", align="c", after=6)
    P(doc, B("1. Preț ofertă și prețuri unitare"))
    table(doc, ["Denumire", "Valoare (lei fără TVA)"],
          [[cap, suma_cap(L, cap)] for cap in capitole(L)] +
          [[B("Valoarea totală a ofertei"), [B(lei(c["total"]))]], ["TVA 21%", lei(c["tva"])],
           [B("Total cu TVA"), [B(suma(L, "total_tva"))]]], widths=[12, 5])
    P(doc, "Prețuri unitare de referință pe articole, cu contribuția asiguratorie, cheltuielile indirecte și profitul incluse. "
           "Totalul angajant este cel din Formularul PF și din Listele cu cantități (Excel, foaia F3), unde aceste cheltuieli "
           "sunt evidențiate separat, ca în modelul entității contractante; față de el pot apărea diferențe de rotunjire.",
      size=9, align="j")
    tr = []
    for cap in capitole(L):
        tr.append(["", B(cap), "", "", ""])
        tr += [[cod, den, um, f"{cant:g}".replace(".", ","), lei(pu)] for cp, cod, den, um, cant, pu in _randuri_f3(L)
               if cp == cap]
    table(doc, ["Simbol", "Denumire", "UM", "Cantitate", "Preț unitar (lei)"], tr, widths=[2.7, 8.6, 1.3, 2, 2.4], size=8)
    P(doc, B("2. Subcontractanți"))
    P(doc, "Procentul lucrărilor executate de subcontractanți: 0% din prețul total ofertat. Denumirea părții subcontractate: "
           "nu este cazul.")
    P(doc, B("3. Persoane responsabile"))
    P(doc, f"Responsabil de contract: {FIRMA['admin']}, telefon {FIRMA['tel']}, e-mail {FIRMA['email']}.")
    P(doc, "În valoarea totală a ofertei sunt incluse toate costurile necesare executării lucrării conform cerințelor "
           "caietului de sarcini.", align="j")
    semnatura(doc)


def pt_hidro(doc, L):
    """Formularul PT: comentariu articol cu articol la cerințele caietului de sarcini."""
    antet(doc)
    P(doc, "Formular PT", align="r", size=9)
    P(doc, f"Către {_HIDRO}")
    P(doc, B("PROPUNERE TEHNICĂ – CORESPONDENȚA CU CAIETUL DE SARCINI NR. 105967/04.11.2026"), align="c", size=12, after=6)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, înmatriculată la Registrul Comerțului "
           f"sub nr. {FIRMA['rc']}, CUI {FIRMA['cui']}, în calitate de ofertant la procedura de atribuire a contractului de "
           f"achiziție sectorială având ca obiect „{L['titlu']}”, organizată de {_HIDRO}, formulăm prezenta propunere tehnică, "
           "ca parte integrantă din oferta noastră:", align="j")
    P(doc, B("1. Declarație referitoare la veridicitatea informațiilor prezentate"))
    P(doc, "Subscrisa, prin reprezentantul legal, declară pe propria răspundere, sub sancțiunile aplicate faptei de fals în "
           "acte publice, că datele și informațiile prezentate în această ofertă sunt reale, complete și corecte și că a luat "
           "la cunoștință de prevederile art. 326 „Falsul în declarații” din Codul penal. Înțelegem că entitatea contractantă "
           "are dreptul de a solicita orice informații suplimentare pentru verificare și autorizăm orice instituție sau "
           "persoană juridică să furnizeze informații reprezentanților Hidroelectrica despre aspectele tehnice de mai jos. "
           "Oferta a fost întocmită în baza documentației de atribuire și a răspunsurilor la clarificări atașate anunțului.",
      align="j")
    P(doc, B("2. Conținutul propunerii tehnice"))
    R = [
        ("1.1 Lucrări necesare: refacere hidroizolație; înlocuirea ferestrelor cu ramă metalică cu ferestre PVC; reparații "
         "tencuieli și zugrăveli lavabile interioare",
         "Executăm integral toate cele trei categorii, în cantitățile din liste: hidroizolație în două straturi 95 mp, ferestre "
         "PVC 21,5 mp (6 bucăți), tencuieli 40 mp, spaleți 45 m, zugrăveli 385 mp."),
        ("1.2 Desfacerea șorțului din tablă zincată și a hidroizolației existente",
         "Demontăm șorțul aticului (cca. 39 m / 12 mp), hidroizolația veche (95 mp) și șapa de protecție (63 mp), pe porțiuni care "
         "se pot închide în aceeași zi. Tabla se predă șefului CHE Lerești, cu proces-verbal."),
        ("1.3 Curățarea suportului cu aer comprimat", "Suflare cu aer comprimat pe 95 mp, pe suport uscat, înainte de șapă și "
         "de amorsare."),
        ("1.4 Turnarea stratului de pantă din șapă de ciment", "Șapă din mortar de ciment de 1,5–2 cm pe 63 mp, cu panta dirijată "
         "către cele 3 guri de scurgere; amorsarea se face după uscare."),
        ("1.5 Amorsarea integrală a suportului", "Amorsă bituminoasă cu solvent pe toată suprafața, orizontal și vertical (95 mp), "
         "cca. 0,3 l/mp."),
        ("1.6 Strat 1: membrană SBS poliester 4 mm / 4 kg/mp, -15 °C sau superior",
         "Membrană elastomerică SBS, armătură din poliester, 4 kg/mp, flexibilitate la rece de cel puțin -15 °C, lipită la cald. "
         "Marca și fișa tehnică: se anexează."),
        ("1.7 Strat final: membrană SBS poliester 5 kg/mp cu ardezie, -15 °C sau superior",
         "Membrană elastomerică SBS cu ardezie, armătură din poliester, 5 kg/mp, flexibilitate la rece de cel puțin -15 °C, cu "
         "rosturile decalate față de primul strat și racord pe atic. Marca și fișa tehnică: se anexează."),
        ("1.8 Montarea șorțului din tablă zincată; gurile de scurgere", "Șorț nou pe 39 m, pe strat de carton bitumat, fixat mecanic "
         "și etanșat; 3 guri de scurgere Ø100 mm înlocuite și izolate."),
        ("1.9 Transportul deșeurilor la puncte speciale de colectare", "Deșeurile nevalorificabile se colectează în recipiente "
         "marcate, se transportă pe cheltuiala noastră la operator autorizat și predăm documentele cerute de HG 1061/2008."),
        ("1.10 Înlocuirea ferestrelor: PVC 5 camere, armare cu oțel zincat, Uw max. 1,5 W/mpK; geam dublu 24 mm, Low-E, max. "
         "1,1 W/mpK; marcaj CE", "Ferestre PVC fixe, 5 camere, armate cu oțel zincat, Uw ≤ 1,5 W/mpK, geam dublu de 24 mm Low-E, "
         "Ug ≤ 1,1 W/mpK, cu marcaj CE: 3 buc. de cca. 1,75 × 2,5 m și 3 buc. de 1,77 × 1,43 m. Facem propriile măsurători înainte "
         "de comandă. Montaj cu ancore, spumă poliuretanică și etanșare cu silicon."),
        ("1.11 Glafuri, spaleți, pervaz exterior din tablă zincată", "Reparăm spaleții pe 45 m și montăm 13 m de pervaz exterior din "
         "tablă zincată, pe pat de mortar și carton bitumat."),
        ("1.12 Protejarea echipamentelor cu folie; tencuieli și zugrăveli interioare", "Acoperim echipamentele înainte de orice "
         "lucrare cu praf. Degresăm 200 mp, refacem 40 mp de tencuială și aplicăm două straturi de vopsea lavabilă de "
         "interior/exterior pe 385 mp."),
        ("1.13 Transportul materialelor cu auto și prin purtare directă", "Inclus în preț, inclusiv ridicarea cu scripetele pe terasă."),
        ("1.14 Condiții de execuție (hidroizolații la peste 5 °C, fără ploaie; măsuri pe timp rece la tencuieli; C 3-76, SR EN "
         "13300, GP 114-2006)", "Membranele se aplică numai la peste 5 °C, pe suport uscat, de lucrători instruiți pentru arzătoare "
         "cu flacără. La temperaturi sub +5 °C protejăm și încălzim zona de tencuieli, conform instrucțiunilor producătorului."),
        ("2.1 Rezultate: lucrări conforme, deșeuri sortate, zonă eliberată, documentații", "Predăm graficul actualizat, "
         "înregistrările de calitate, declarațiile de conformitate/performanță, documentele deșeurilor și zona de lucru curată."),
        ("2.2 Personal: reprezentant de contract și șef de punct de lucru permanent pe șantier",
         f"Reprezentant de contract: {FIRMA['admin']}, tel. {FIRMA['tel']}. Șeful de punct de lucru: ____________ (se nominalizează), "
         "prezent permanent pe șantier. Îndeplinesc toate sarcinile din cap. 3.4. Personalul este calificat, apt medical și "
         "instruit, iar lista se transmite pentru autorizarea accesului."),
        ("3.1 Ordinul de începere", "Începem după semnarea contractului, constituirea garanției de bună execuție și emiterea "
         "ordinului de începere, în funcție de vreme și de acces."),
        ("3.2 Termen de execuție 40 de zile; mobilizare max. 5 zile lucrătoare", "Executăm în 40 de zile calendaristice de la "
         "procesul-verbal de predare-primire a amplasamentului. Ne mobilizăm în cel mult 5 zile lucrătoare."),
        ("4. Garanție tehnică minim 60 de luni", "Acordăm 60 de luni de la aprobarea recepției la terminarea lucrărilor."),
        ("5. Graficul de execuție", "Este prezentat la propunerea tehnică (6 săptămâni)."),
        ("6. Listele cu cantități și listele de consumuri – fără valori", "Sunt prezentate la propunerea tehnică, fără prețuri."),
        ("Cap. 5–6 din caiet: SSM, mediu, calitate, subcontractanți", "Încheiem Convenția SSM/Mediu/SU, respectăm Legea 319/2006, "
         "HG 300/2006, OUG 195/2005 și OUG 92/2021 și predăm lista substanțelor periculoase cu fișele de securitate. Nu folosim "
         "subcontractanți."),
        ("Cap. 7 din caiet: ipoteze și riscuri", "Acceptăm condițiile și alocarea riscurilor din caietul de sarcini."),
    ]
    table(doc, ["Nr.", "Cerința", "Modul de îndeplinire"], [[str(i), a, b] for i, (a, b) in enumerate(R, 1)],
          widths=[1, 6.5, 9.5], size=9)
    semnatura(doc)


def decl_f8(doc, L):
    antet(doc)
    P(doc, "Formular nr. 8", align="r", size=9)
    P(doc, B("DECLARAȚIE"), align="c", size=13, after=0)
    P(doc, "privind respectarea cerințelor de calitate, protecția mediului, securitate și sănătatea muncii", align="c", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, declar pe propria răspundere că mă angajez "
           "să îndeplinesc obligațiile contractuale în conformitate cu regulile obligatorii referitoare la condițiile de muncă și "
           "de protecție a muncii care sunt în vigoare în România. La elaborarea ofertei am ținut cont de aceste obligații și am "
           "inclus costul pentru îndeplinirea lor.", align="j")
    P(doc, "De asemenea, declar, sub sancțiunile aplicate faptei de fals în acte publice, că pe toată durata de execuție a "
           "lucrărilor voi respecta obligațiile în domeniul legislației mediului, al legislației sociale și al legislației "
           "muncii, astfel cum sunt menționate în legislația națională, în documentele achiziției și la articolul 18 alineatul "
           "(2) din Directiva 2014/24/UE.", align="j")
    P(doc, "Prezenta declarație este valabilă pentru întreaga durată a contractului.")
    semnatura(doc)


def decl_f10(doc, L):
    antet(doc)
    P(doc, "Formular 10", align="r", size=9)
    P(doc, B("DECLARAȚIE"), align="c", size=13, after=0)
    P(doc, "privind respectarea măsurilor restrictive aplicate conform Regulamentului (UE) 2022/576 al Consiliului din 8 aprilie "
           "2022 de modificare a Regulamentului (UE) nr. 833/2014", align="c", after=8)
    f = FIRMA["denumire"]
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {f}, în calitate de ofertant la procedura {L['nr_anunt']} pentru "
           f"achiziția de „{L['titlu']}”, organizată de către S.P.E.E.H. Hidroelectrica S.A., cunoscând prevederile Regulamentului "
           "(UE) 2022/576, inclusiv art. 5k, sub sancțiunea excluderii din procedura de atribuire și sub sancțiunile aplicabile "
           "faptei de fals în acte publice, declar următoarele:", align="j")
    for t in [
        f"(a) Operatorul economic {f} pe care îl reprezint nu este un resortisant rus ori o persoană fizică sau juridică, o "
        "entitate sau un organism stabilit în Rusia.",
        f"(b) Operatorul economic {f} nu este o persoană juridică, o entitate sau un organism ale cărui drepturi de proprietate "
        "sunt deținute, în mod direct sau indirect, în proporție de peste 50% de o entitate menționată la litera (a).",
        f"(c) Nici subsemnatul, nici operatorul economic {f} nu suntem o persoană fizică sau juridică, o entitate sau un organism "
        "care acționează în numele sau în conformitate cu instrucțiunile unei entități menționate la litera (a) sau (b).",
        "(d) Niciunul dintre subcontractanții, furnizorii sau entitățile pe ale căror capacități mă bazez și care reprezintă mai "
        "mult de 10% din valoarea contractului nu se încadrează în condițiile de excludere de la literele a), b) și c)."]:
        P(doc, t, align="j", after=0)
        P(doc, "DA [X]        NU [ ]", after=6)
    P(doc, "Înțeleg că, în cazul în care această declarație nu este conformă cu realitatea, sunt pasibil de încălcarea "
           "prevederilor legislației penale privind falsul în declarații.", align="j")
    P(doc, Y("Clientul confirmă răspunsurile înainte de semnare. Formularul se cere și furnizorilor care depășesc 10% din "
             "valoarea contractului (de exemplu, producătorul ferestrelor)."), size=9)
    semnatura(doc)


def decl_f12(doc, L):
    antet(doc)
    P(doc, "Formular 12 – Formular PESC", align="r", size=9)
    P(doc, B("DECLARAȚIE PE PROPRIA RĂSPUNDERE"), align="c", size=13, after=0)
    P(doc, "privind respectarea măsurilor restrictive aplicate conform Regulamentului (UE) 2025/903 al Consiliului din 13 mai "
           "2025 de modificare a Regulamentului (UE) nr. 269/2014", align="c", after=8)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant legal al {FIRMA['denumire']}, în calitate de ofertant la procedura "
           f"{L['nr_anunt']} pentru „{L['titlu']}”, organizată de către S.P.E.E.H. Hidroelectrica S.A., cunoscând prevederile "
           "Regulamentului (UE) 2025/903 și ale Deciziei (PESC) 2025/904, sub sancțiunea excluderii din procedura de atribuire și "
           "sub sancțiunile aplicabile faptei de fals în acte publice, declar următoarele:", align="j")
    for t in [
        f"1. că {FIRMA['denumire']}, precum și entitățile afiliate, subcontractanții și terții susținători nu se află pe lista "
        "entităților supuse măsurilor restrictive impuse de Uniunea Europeană în temeiul Regulamentului (UE) nr. 269/2014, "
        "modificat prin Regulamentul (UE) 2025/903, al Deciziei (PESC) 2014/145, modificată prin Decizia (PESC) 2025/904, și al "
        "Deciziei (PESC) 2014/512, modificată prin Decizia (PESC) 2025/1320;",
        "2. că nu am participat și nu am permis, direct sau indirect, transferul proprietății, al controlului sau al beneficiului "
        "economic al intereselor de afaceri ale unor persoane fizice sau juridice sancționate conform legislației europene;",
        "3. că mă angajez să notific autoritatea contractantă în cazul în care apar modificări în situația juridică a entității "
        "pe care o reprezint, care ar putea conduce la includerea pe lista sancțiunilor."]:
        P(doc, t, align="j")
    semnatura(doc)


def docx_tehnic_hidro(L, resurse):
    """Propunerea tehnică separată, FĂRĂ VALORI: Formular PT + descriere + liste cantități + consumuri + grafic + F8."""
    doc = new_doc()
    pt_hidro(doc, L)
    page_break(doc)
    propunere_tehnica(doc, L)
    page_break(doc)
    P(doc, B("LISTELE CU CANTITĂȚI DE LUCRĂRI PE CATEGORII DE LUCRĂRI – FĂRĂ VALORI"), align="c", size=12)
    for cap, arts in L["f3"]:
        P(doc, B(cap), before=6)
        table(doc, ["Nr.", "Simbol", "Denumire", "UM", "Cantitate"],
              [[str(i), c, d, u, f"{q:g}".replace(".", ",")] for i, (c, d, u, q) in enumerate(arts, 1)],
              widths=[1, 3, 9, 1.5, 2.5], size=9)
    page_break(doc)
    P(doc, B("LISTELE PRIVIND CONSUMURILE – FĂRĂ VALORI"), align="c", size=12)
    tot = {}
    for cap, arts in L["f3"]:
        for c, _, _, q in arts:
            for rc, cons in L["analize"][(cap, c)]:
                tot[rc] = tot.get(rc, 0) + cons * q
    for cat, nume in (("Material", "C6 – Consumuri de resurse materiale"), ("Manopera", "C7 – Consumuri de mână de lucru"),
                      ("Utilaj", "C8 – Ore de funcționare a utilajelor"), ("Transport", "C9 – Transporturi")):
        P(doc, B(nume), before=6)
        r = [(resurse[k]["denumire"], resurse[k]["um"], v) for k, v in tot.items() if resurse[k]["categorie"] == cat]
        table(doc, ["Nr.", "Denumirea resursei", "UM", "Consum"],
              [[str(i), d, u, lei(v)] for i, (d, u, v) in enumerate(r, 1)], widths=[1, 11, 2, 3], size=9)
    page_break(doc)
    P(doc, B("GRAFICUL DE EXECUȚIE PROPUS"), align="c", size=12)
    P(doc, f"Durata: {L['durata_scurt']}", align="c")
    G = [("Predare amplasament, convenții SSM/mediu, măsurători, comanda ferestrelor", "1"),
         ("Desfacere șorț, hidroizolație și șapă; curățare", "12"), ("Șapă de pantă, guri de scurgere, uscare", "23"),
         ("Amorsă și hidroizolație în două straturi, șorț atic", "34"), ("Protejarea echipamentelor, schelă, demontare ferestre", "23"),
         ("Montaj ferestre PVC, pervaze, spaleți", "345"), ("Desfacere și refacere tencuieli, degresare", "34"),
         ("Zugrăveli lavabile", "456"), ("Curățenie, documente, recepție", "6")]
    table(doc, ["Activitate"] + [f"S{i}" for i in range(1, 7)],
          [[a] + ["■" if str(i) in s else "" for i in range(1, 7)] for a, s in G], widths=[9.5] + [1.2] * 6, size=9)
    semnatura(doc)
    page_break(doc)
    decl_f8(doc, L)
    lege_sectoriala(doc, L)
    footer(doc, f"{FIRMA['denumire']} – Propunere tehnică „{L['titlu']}”")
    path = OUT / f"Propunere_tehnica_FARA_VALORI_{L['fisier']}.docx"
    doc.save(path)
    compacteaza_docx(path)
    return path


def clarificari_hidro(L, resurse):
    """Formularul 14 (clarificări, SEAP) și Formularul 13 (cerere de acces pentru vizită)."""
    doc = new_doc()
    P(doc, "Formular nr. 14", align="r", size=9)
    P(doc, f"Cu referire la: procedura simplificată {L['nr_anunt']} (13267213/2026/197M)", after=0)
    P(doc, f"Cod CPV: {L['cpv']}", after=0)
    P(doc, f"Obiect: {L['titlu']}", after=8)
    P(doc, B("SOLICITĂRI DE CLARIFICĂRI – DOCUMENTAȚIE DE ATRIBUIRE"), align="c", size=13)
    Q = [("Caiet de sarcini, cap. 2.1 și listele de cantități (ferestre)", "Fotografiile din caiet arată grilaje metalice la "
          "ferestre. Vă rugăm să precizați dacă grilajele se demontează și se remontează și, dacă da, în ce articol din listă se "
          "cuprinde această lucrare."),
         ("Listele de cantități, cap. 2, art. 4 și 5", "Vă rugăm să confirmați că toate cele 6 ferestre sunt fixe, fără ochi mobil "
          "pentru ventilare sau curățare."),
         ("Caiet de sarcini, cap. 2.1 și lista 1, art. 5", "Caietul cere turnarea stratului de pantă, iar lista prevede mortar de "
          "1,5–2 cm grosime. Vă rugăm să confirmați că panta se corectează în limita acestei grosimi medii."),
         ("Lista 1, art. 7", "Amorsarea integrală nu are rând separat. Vă rugăm să confirmați că se include în articolul 7."),
         ("Listele de cantități, transport", "Molozul și hidroizolația veche depășesc cantitatea de 2,5 t prevăzută la transport. Vă "
          "rugăm să confirmați că eliminarea deșeurilor se include în articolele de desfacere."),
         ("Fișa de date, IV.4.2", "Oferta financiară cere „Formular 10 – Declarație de acceptare a condițiilor contractuale”, dar "
          "Formularul 10 din modele este declarația privind Regulamentul (UE) 2022/576. Vă rugăm să confirmați că depunem ambele "
          "declarații.")]
    table(doc, ["Nr.", "Secțiune", "Întrebare", "Răspuns (entitatea contractantă)"],
          [[str(i), a, b, ""] for i, (a, b) in enumerate(Q, 1)], widths=[1, 4, 8.5, 3.5], size=9)
    P(doc, Y("Se trimite în SEAP, secțiunea „Întrebări”, până la 12.01.2027, semnat electronic și în format .docx (limita este de "
             "8 zile înainte de 21.01.2027)."), size=9)
    semnatura(doc)
    page_break(doc)
    P(doc, "Formular nr. 13", align="r", size=9)
    P(doc, B("CERERE ACCES HIDROELECTRICA"), align="c", size=13, after=8)
    P(doc, "Se trimite la claudiu.sima@hidroelectrica.ro și sharges@hidroelectrica.ro", size=9)
    P(doc, f"Subsemnatul {FIRMA['admin']}, reprezentant al {FIRMA['denumire']}, adresa e-mail {FIRMA['email']}, vă rog să aprobați "
           "accesul în spațiul Hidroelectrica – priza energetică baraj Râușor (CHE Lerești) următoarelor persoane:", align="j")
    table(doc, ["Nr.", "Nume și prenume", "Cetățenia", "Firma", "Funcția", "CI / Pașaport seria, nr."],
          [["1", FIRMA["admin"], None, FIRMA["denumire"], "Administrator", None], ["2", None, None, None, None, None]],
          widths=[1, 4, 2.5, 4, 2.5, 3], size=9)
    P(doc, "Pentru ziua: ", None, ", începând cu ora ", None)
    P(doc, f"Scopul accesului: vizitarea amplasamentului pentru întocmirea ofertei la procedura {L['nr_anunt']} – măsurarea "
           "ferestrelor și a terasei, verificarea accesului și a grilajelor.", align="j")
    semnatura(doc)
    path = OUT / f"Clarificari_F14_si_cerere_vizita_F13_{L['nr_anunt']}.docx"
    doc.save(path)
    compacteaza_docx(path)
    return path


LICITATII.update({
    "leresti": {
        "fisier": "SCN1183594_Hidroelectrica_Leresti_baraj_Rausor",
        "valabilitate": "90 (nouăzeci)",
        "titlu": "CHE Lerești – Refacere hidroizolație și reparații curente la priza energetică baraj Râușor",
        "autoritate": "S.P.E.E.H. HIDROELECTRICA S.A. – Sucursala Hidrocentrale Curtea de Argeș",
        "autoritate_scurt": "Hidroelectrica – SH Curtea de Argeș",
        "email_depunere": "depunere exclusiv online în SEAP (procedura simplificată SCN1183594, nr. referință 13267213/2026/197M)",
        "nr_anunt": "SCN1183594", "data_anunt": "30.12.2026", "termen": "21.01.2027", "ora": "15:00",
        "cpv": "45453000-7 – Lucrări de reparații generale și de renovare",
        "valoare": 61868.91,
        "amplasament": "Priza energetică baraj Râușor, CHE Lerești, județul Argeș (acces din DJ 734)",
        "procedura": "procedură simplificată (Legea nr. 99/2016)",
        "sectorial": True, "fara_gp": True, "catalog": False, "experienta": True, "acces": False,
        "durata": "40 (patruzeci) de zile calendaristice de la procesul-verbal de predare-primire a amplasamentului",
        "durata_scurt": "40 de zile calendaristice (6 săptămâni)",
        "garantie": "60", "saptamani": 6,
        "incepere": "Mobilizare în maximum 5 zile lucrătoare de la ordinul de începere",
        "distanta": "cca. 210 km (Buzău – baraj Râușor)",
        "decizie": "Iulius-Dan Plăveti – Președinte Directorat; Bogdan Nicolae Badea, Ianas Radoi, Radu Ioan Constantin, Florentina "
                   "Șușnea – membri Directorat; Marian Fetiță – Manager Departament Contabilitate; Ion Moncea – Manager "
                   "Departament Juridic; Silvia Achilina Sologiuc – Manager Departament Achiziții; Elena Bruma – Șef Serviciu "
                   "Mentenanță Construcții; Sorin Bogatoniu – Șef Serviciu Achiziții; Marius Vîlcescu – Manager SH Curtea de "
                   "Argeș; Gheorghe Boian – Șef Serviciu Construcții Hidrotehnice; Victor Bulancea, Georgiana Bucur, Remus "
                   "Cîmpeanu – ingineri Serviciul Construcții Hidrotehnice; Cristian Neacșu, Georgiana Diaconu – economiști, "
                   "Compartiment Achiziții (din fișa de date DF1288161)",
        "formular": "formular_hidro", "anexa_fn": "anexa_hidro",
        "documente_separate": ["docx_tehnic_hidro", "clarificari_hidro"],
        "norme": "Lucrările se execută cu respectarea Legii nr. 10/1995, a HG nr. 273/1994 actualizată prin HG nr. 343/2017, a "
                 "ghidului GP 114-2006 privind hidroizolațiile cu membrane bituminoase, a normativului C 3-76 și a SR EN 13300 "
                 "pentru zugrăveli și a celorlalte reglementări din caietul de sarcini.",
        "extra": [("pt_hidro", "Formularul PT – corespondența cu cerințele caietului de sarcini"),
                  ("decl_f8", "Formular 8 – calitate, mediu, securitate și sănătatea muncii"),
                  ("decl_f10", "Formular 10 – măsuri restrictive, Regulamentul (UE) 2022/576"),
                  ("decl_f12", "Formular 12 (PESC) – măsuri restrictive, Regulamentul (UE) 2025/903")],
        "opis_extra": ["Propunerea tehnică separată, fără valori (liste de cantități, consumuri, grafic) – .pdf și .docx",
                       "Fișe tehnice: membrane SBS 4 kg/mp și 5 kg/mp cu ardezie (-15 °C), ferestre PVC 5 camere, vopsea lavabilă"],
        "personal": [
            ["Șef de punct de lucru", "1", "Permanent pe șantier: execuție, calitate, SSM, legătura cu beneficiarul"],
            ["Hidroizolatori / tinichigii", Y("2"), "Membrane, guri de scurgere, șorț de atic, pervaze"],
            ["Zidar / zugrav / montator tâmplărie", Y("1"), "Șapă, tencuieli, ferestre, zugrăveli"],
            ["Muncitori necalificați", Y("1"), "Desfaceri, manipulare, curățenie"]],
        "utilaje": ["autoutilitară de 3,5 t și microbuz pentru echipă;", "scripete / elevator pentru ridicarea materialelor pe terasă;",
                    "ciocan demolator, polizor unghiular, suflantă cu aer comprimat;",
                    "arzătoare cu regulator de presiune, butelii, role; stingătoare la punctul de lucru cu flacără;",
                    "schelă metalică tubulară, linii de ancorare, hamuri, folii și prelate de protecție."],
        "lucrari": [
            "demontarea șorțului din tablă zincată de la atic (cca. 39 m) și predarea tablei către beneficiar;",
            "desfacerea hidroizolației vechi (95 mp) și a șapei de protecție (63 mp), curățarea cu aer comprimat;",
            "șapă de pantă din mortar de ciment de 1,5–2 cm (63 mp) și amorsarea integrală a suportului;",
            "hidroizolație în două straturi, SBS 4 kg/mp și SBS 5 kg/mp cu ardezie (95 mp), și 3 guri de scurgere Ø100 mm;",
            "șorț nou din tablă zincată la atic (39 m);",
            "înlocuirea a 6 ferestre metalice cu ferestre PVC (21,5 mp), spaleți (45 m) și pervaze exterioare (13 m);",
            "refacerea tencuielilor interioare (40 mp), degresare (200 mp) și zugrăveli lavabile în două straturi (385 mp);",
            "protejarea echipamentelor, transportul materialelor și evacuarea deșeurilor."],
        "etape": [
            "Săptămâna 1 – predarea amplasamentului, Convenția SSM/Mediu/SU, accesul personalului, măsurarea și comanda ferestrelor, "
            "aprovizionarea, începerea desfacerilor pe terasă.",
            "Săptămâna 2 – terminarea desfacerilor, curățarea suportului, șapa de pantă, pregătirea gurilor de scurgere. Zonele "
            "descoperite se protejează în fiecare zi cu prelate.",
            "Săptămâna 3 – amorsa pe suport uscat și primul strat de membrană; în paralel, la interior, protejarea echipamentelor, "
            "schela și desfacerea tencuielilor degradate.",
            "Săptămâna 4 – stratul final cu ardezie, racordurile pe atic, șorțul de tablă; montajul ferestrelor și al pervazelor.",
            "Săptămâna 5 – spaleți, tencuieli, degresare, primul strat de vopsea lavabilă.",
            "Săptămâna 6 – al doilea strat, verificarea etanșeității, curățenie, documentele de calitate și recepția.",
            "Lucrările cu flacără se fac numai la temperaturi de peste 5 °C, fără ploaie, cu permis de lucru cu foc."],
        "materiale": ["membrană bituminoasă elastomerică SBS, armătură poliester, 4 kg/mp, -15 °C; membrană SBS cu ardezie, armătură "
                      "poliester, 5 kg/mp, -15 °C; amorsă bituminoasă; guri de scurgere Ø100 mm; tablă zincată; ferestre PVC cu "
                      "5 camere, geam dublu 24 mm Low-E; mortar de ciment și ciment-var; vopsea lavabilă de interior/exterior."],
        "f3": [(analize_bilzi.CAP_LR1, [
            ("RPCT26A1", "Desfacerea învelitorilor din tablă zincată sau neagră de 0,4–0,5 mm grosime, cu recuperarea materialului "
                         "prin îndepărtarea și tunderea tablei", "mp", 12),
            ("RPCT41A1", "Desfacerea izolației hidrofuge vechi în vederea refacerii", "mp", 95),
            ("RPCT40A1", "Desfacerea șapei de protecție la izolații hidrofuge și termice, executate din mortar de ciment 2,5–3,5 cm "
                         "grosime", "mp", 63),
            ("H1B01B1(1)", "Pregătirea suprafeței rocii de fundație în vederea betonării în condiții de lucru normale, prin suflare "
                           "cu aer comprimat (asimilat)", "mp", 95),
            ("RPCE12A%", "Strat suport (de egalizare) sau șapă de protecție pentru hidroizolații executate la reparații de terase sau "
                         "balcoane, cu mortar de ciment în grosime de 1,5–2 cm", "mp", 63),
            ("RPCE29C1(1)", "Izolația gurilor de scurgere interioare sau exterioare executată la repararea teraselor (asimilat)",
             "buc", 3),
            ("IZF67B+(1)", "Hidroizolații pentru acoperișuri terasă necirculabilă sistem dublustrat, suport planșeu de beton, lucrare "
                           "complexitate medie pe suprafețe mari", "mp", 95),
            ("20043594", "7,2 Membrană bituminoasă cu elastoplastomeri Elastech 1000 PA 5, armare cu poliester, ardezie, 5,0 kg/mp, "
                         "compound SBS, flexibilitate la rece -15 °C (sau echivalent)", "mp", 104.5),
            ("20043606", "7,3 Membrană bituminoasă cu elastoplastomeri Elastech 1000 Plus P 4, armare cu poliester, 4,0 kg/mp, "
                         "compound SBS, flexibilitate la rece -15 °C (sau echivalent)", "mp", 109.25),
            ("20043630", "7,4 Guri de scurgere 100 mm", "buc", 3),
            ("RPCI31B1", "Glafuri și copertine din tablă zincată, pe elemente de beton, pe un strat de carton bitumat, la clădiri "
                         "existente, din tablă de 0,4 mm grosime, cu lățimea desfășurată între 30–50 cm", "m", 39),
            ("RPCU09E-12#", "Transport cu scripete, inclusiv montare și demontare schelet, încărcare, descărcare (următorii 10 m) "
                            "(corecție)", "t", 2.5),
            ("TRA01A08", "Transportul rutier al materialelor, semifabricatelor cu autobasculanta pe dist. = 8 km", "t", 2.5),
        ]), (analize_bilzi.CAP_LR2, [
            ("RCSP45A%(1)", "Demontări: ferestre metalice", "kg", 94),
            ("RPCT10A1", "Desfacerea tencuielilor interioare sau exterioare obișnuite la pereți, pe suprafețe care urmează a se tencui",
             "mp", 40),
            ("RPCJ34A#(1)", "Diverse lucrări: spălarea manuală a tencuielilor speciale la fațade (asimilat degresarea suprafețelor)",
             "mp", 200),
            ("CK03B+", "Montare ferestre din tâmplărie de PVC, cu un singur canat fix, având suprafața tocului peste 2,5 mp, izolarea "
                       "rosturilor cu spume poliuretanice, etanșarea cu spume siliconice, montată la pereți din cărămidă plină",
             "mp", 13.5),
            ("2,52315E+12 (4,8)", "4,8 Ferestre din profile PVC într-un canat", "mp", 13.5),
            ("CK02B+", "Montare ferestre din tâmplărie de PVC, cu un singur canat fix, având suprafața tocului între 1 mp și 2,5 mp "
                       "inclusiv, izolarea rosturilor cu spume poliuretanice, etanșarea cu spume siliconice", "mp", 8),
            ("2,52315E+12 (5,8)", "5,8 Ferestre din profile PVC într-un canat", "mp", 8),
            ("RCSJ06A%", "Reparații de tencuieli interioare, în jurul tocurilor și pervazurilor, la uși și ferestre, de 2 cm grosime, "
                         "drișcuite, spaleți drepți, până la 15 cm lățime", "m", 45),
            ("RPCJ11A1", "Reparații de tencuieli interioare, subțiri, la pereți și stâlpi din beton armat, drișcuite, 1 cm grosime",
             "mp", 40),
            ("RPCR08A#(1)", "Vopsit int/ext cu vopsea acetat polivinil (zugrăveli lavabile), 2 straturi, executat manual, pe tencuieli "
                            "existente", "mp", 385),
            ("6104349", "8,4 Vopsea lavabilă Casati Tecnopaint special pentru int/ext (sau echivalent)", "l", 173.25),
            ("6716912", "8,8 Folie PVC plastifiată tip C gr. = 0,5 mm S 9076", "kg", 9.9985),
            ("CE23A01%", "Glafuri și copertine de tablă zincată de 0,4 mm grosime, pe un strat de carton bitumat, montate pe o șapă de "
                         "egalizare din mortar de ciment-var M 100-T, cu lățimea desfășurată până la 15 cm", "m", 13),
            ("RPCH31A%", "Montarea și demontarea schelei pentru lucrări de construcții: schelă metalică tubulară pentru lucrări int. și "
                         "ext. până la h = 7 m", "mp", 50),
            ("TRB05B23", "Transportul materialelor prin purtat direct, materiale incomode peste 25 kg, distanța 30 m", "t", 5),
            ("TRA02B08", "Transportul rutier al materialelor ușoare cu autocamionul pe dist. = 8 km", "t", 5),
        ])],
        "note_f3": "Sursa: Listele cu cantități II.3 din Caietul de sarcini nr. 105967/04.11.2026 (pag. 19–20), cu aceleași simboluri și "
                   "cantități. Pozițiile 7,2–7,4, 4,8, 5,8, 8,4 și 8,8 sunt materialele articolelor de care țin. Amorsa, cazarea și "
                   "deplasarea echipei sunt incluse în articolul 7 (lista 1) și articolul 8 (lista 2); eliminarea deșeurilor, în "
                   "articolele de desfacere. Demontarea grilajelor de la ferestre, vizibile în fotografii, nu are articol și NU este "
                   "inclusă – de clarificat.",
    },
})


if __name__ == "__main__":
    LICITATII["dofteana"]["distanta"] = "cca. 190 km (Buzău – Focșani – Onești – Dofteana)"
    LICITATII["c4"]["distanta"] = "cca. 115 km (Buzău – București)"
    LICITATII["dofteana"]["saptamani"] = 9
    LICITATII["c4"]["saptamani"] = 7
    import oferta_financiara as ofin
    import analize_bilzi
    LICITATII["c4"]["analize"] = analize_bilzi.C4
    LICITATII["c4"]["indirecte"] = 0.03
    LICITATII["dofteana"]["analize"] = analize_bilzi.scaleaza_manopera(
        analize_bilzi.DOFTEANA, LICITATII["dofteana"]["f3"], analize_bilzi.TINTE_MANOPERA_DOFTEANA)
    LICITATII["c4"]["durata_scurt"] = "45 zile calendaristice (7 săptămâni)"
    LICITATII["dofteana"]["durata_scurt"] = "60 zile calendaristice (9 săptămâni)"
    # repartizarea procentuală pe săptămâni, pe capitole (în ordinea din F3)
    LICITATII["c4"]["grafic"] = [[0.15, 0.20, 0.20, 0.20, 0.15, 0.10, 0.0]]
    LICITATII["dofteana"]["grafic"] = [
        [0.40, 0.40, 0.20, 0, 0, 0, 0, 0, 0],          # demontări
        [0, 0.25, 0.35, 0.30, 0.10, 0, 0, 0, 0],       # reparații lemn
        [0, 0, 0.15, 0.20, 0.20, 0.20, 0.15, 0.10, 0],  # învelitoare
        [0, 0, 0, 0, 0, 0.30, 0.40, 0.30, 0],          # lambriu, pazii
        [0.20, 0, 0, 0, 0, 0, 0, 0.40, 0.40],          # paratrăsnet, firidă
        [0, 0, 0, 0, 0, 0, 0.40, 0.40, 0.20],          # tinichigerie, pluvial
        [0, 0, 0.20, 0.30, 0.30, 0.20, 0, 0, 0],       # coșuri
    ]
    # ADV1558636 – republicarea Dofteana (DSBC 2026 III, 20.11.2026): aceeași documentație (Deviz 8076/1/22.07.2026,
    # același F3, aceeași valoare estimată); caiet nr. 11858/16.11.2026, contract fără limita 31.12.2026.
    import copy
    D3 = copy.deepcopy(LICITATII["dofteana"])
    D3.update({
        "fisier": "ADV1558636_Parc_Dofteana_III",
        "titlu": "Înlocuire acoperiș clădire Parc Dofteana – DSBC 2026 III",
        "nr_anunt": "ADV1558636",
        "data_anunt": "20.11.2026",
        "termen": "26.11.2026",
        "ora": "08:00",
        "durata": "60 (șaizeci) de zile calendaristice – 2 (două) luni de la ordinul de începere (caietul de sarcini "
                  "nr. 11858/16.11.2026 și art. 5.1 din proiectul de contract); începerea lucrărilor în maximum 72 de "
                  "ore de la ordinul de începere (art. 8.1)",
        "depunere": ("e-mail anunturi.seap@bacau.rosilva.ro până la 26.11.2026 ora 08:00 + valoarea ofertei publicată "
                     "în catalogul SICAP (CPV 45261910-6, denumirea din anunț) până la aceeași oră"),
    })
    D3["note_f3"] = D3["note_f3"] + (" Republicare ADV1558636 (DSBC 2026 III): F3 identic cu cel din ADV1549806 "
                                     "(verificat pe pagina devizului 02 – 600 mp, 175,82 ml); garanție de bună "
                                     "execuție 5% (art. 6.1 din contract).")
    LICITATII["dofteana3"] = D3
    LICITATII["romeo"]["analize"] = analize_bilzi.ROMEO
    LICITATII["loto"]["analize"] = analize_bilzi.LOTO
    LICITATII["cfr_galati"]["analize"] = analize_bilzi.CFR_GALATI
    LICITATII["cfr_mangalia"]["analize"] = analize_bilzi.CFR_MANGALIA
    LICITATII["cfr_sibiu"]["analize"] = analize_bilzi.CFR_SIBIU
    LICITATII["salubris"]["analize"] = analize_bilzi.SALUBRIS
    LICITATII["cfr_sibiu_admin"]["analize"] = analize_bilzi.CFR_SIBIU_ADMIN
    LICITATII["cfr_sibiu_admin"]["depunere"] = ("online în SEAP (DUAE + ofertă + garanție de participare 3.000 lei); "
                                                "vizionare obligatorie")
    LICITATII["cfr_sibiu_admin"]["grafic"] = [[0.08, 0.14, 0.15, 0.15, 0.14, 0.12, 0.10, 0.07, 0.05]]
    LICITATII["cfr_sibiu"]["depunere"] = "online în SEAP (DUAE + ofertă + garanție de participare 600 lei); vizionare obligatorie"
    LICITATII["salubris"]["depunere"] = "ofertă postată în SEAP și, la aceeași oră, e-mail la office@salubris.ro"
    LICITATII["cfr_sibiu"]["grafic"] = [[0.20, 0.30, 0.25, 0.15, 0.10]]
    LICITATII["salubris"]["grafic"] = [[0.65, 0.35]]
    LICITATII["romeo"]["depunere"] = "e-mail anunturi.seap@bacau.rosilva.ro + prețul publicat în catalogul SICAP"
    LICITATII["loto"]["depunere"] = "e-mail achizitii.publice@loto.ro, cu referire la ADV1556660"
    LICITATII["cfr_galati"]["depunere"] = "online în SEAP (DUAE + ofertă + garanție de participare 1.049 lei)"
    LICITATII["cfr_mangalia"]["depunere"] = "online în SEAP (DUAE + ofertă + garanție de participare 1.720 lei); vizită obligatorie"
    LICITATII["romeo"]["grafic"] = [[0.15, 0.30, 0.30, 0.20, 0.05]]
    LICITATII["loto"]["grafic"] = [[0.30, 0.45, 0.25]]
    LICITATII["cfr_galati"]["grafic"] = [[0.10, 0.15, 0.15, 0.15, 0.15, 0.10, 0.10, 0.05, 0.05]]
    LICITATII["cfr_mangalia"]["grafic"] = [[0.10, 0.15, 0.15, 0.15, 0.15, 0.10, 0.10, 0.05, 0.05]]
    LICITATII["bjt_tulcea"]["analize"] = analize_bilzi.BJT_TULCEA
    LICITATII["bjt_tulcea"]["depunere"] = "e-mail bjt@tulcealibrary.ro (PDF semnat), vizită recomandată"
    LICITATII["bjt_tulcea"]["grafic"] = [[0.6, 0.4]]
    LICITATII["dgaspc_mangalia"]["analize"] = analize_bilzi.DGASPC_MANGALIA
    LICITATII["dgaspc_mangalia"]["depunere"] = "e-mail office@dgaspc-ct.ro / achizitii@dgaspc-ct.ro sau la sediul DGASPC Constanța"
    LICITATII["dgaspc_mangalia"]["grafic"] = [[0.12, 0.18, 0.20, 0.20, 0.18, 0.12]]
    LICITATII["tuiasi_t20"]["analize"] = analize_bilzi.TUIASI_T20
    LICITATII["tuiasi_t20"]["depunere"] = ("e-mail ionela.plescan@staff.tuiasi.ro (oferta tehnico-economică detaliată) + "
                                           "prețul Lotului 1 publicat în catalogul SICAP, până la 25.11.2026 ora 11:00")
    LICITATII["tuiasi_t20"]["grafic"] = [[0.6, 0.4, 0, 0, 0], [0, 0.15, 0.35, 0.35, 0.15]]
    LICITATII["campina"]["analize"] = analize_bilzi.CAMPINA
    LICITATII["campina"]["depunere"] = ("e-mail scoalacentralaph@gmail.com (formularele 1–9, propunerea tehnică, oferta "
                                        "financiară, certificat ONRC și certificat de atestare fiscală ANAF), până la "
                                        "02.12.2026 ora 16:00")
    LICITATII["campina"]["grafic"] = [[0.7, 0.3], [0.5, 0.5], [0.4, 0.6]]
    LICITATII["termocentrale"]["analize"] = analize_bilzi.TERMOCENTRALE
    LICITATII["termocentrale"]["depunere"] = ("e-mail achizitii@cetpalas.ro, oferta în format PDF (Formularele 1, 2, 3, 4, T + "
                                              "deviz), până la 27.11.2026 ora 23:30")
    LICITATII["termocentrale"]["grafic"] = [[0.30, 0.45, 0.25]]
    LICITATII["depabd"]["analize"] = analize_bilzi.DEPABD
    LICITATII["depabd"]["depunere"] = ("e-mail achizitii.depabd@mai.gov.ro (propunere tehnică + financiară cu formularul F1, "
                                       "PDF semnat), până la 11.12.2026 ora 11:00; vizită recomandată (programare la "
                                       "Serviciul Logistic, tel. 021 413 55 59, cu datele de identificare ale persoanelor)")
    LICITATII["depabd"]["grafic"] = [[0.55, 0.45]]
    LICITATII["cfr_rad"]["analize"] = analize_bilzi.CFR_RAD
    LICITATII["cfr_rad"]["indirecte"] = 0.05
    LICITATII["cfr_rad"]["depunere"] = ("online în SEAP (DUAE + propunere tehnică + propunere financiară + garanție de "
                                        "participare 8.812 lei, valabilă 4 luni), până la 04.01.2027 ora 15:00; "
                                        "vizitarea amplasamentului obligatorie (Tudor Botezatu, tel. 0372 711 378)")
    LICITATII["cfr_rad"]["grafic"] = [
        [0, 0, 0, 0, 0, .15, .20, .20, .20, .15, .10, 0, 0, 0, 0, 0, 0],      # C1
        [0, .05, .10, .15, .15, .15, .15, .15, .10, 0, 0, 0, 0, 0, 0, 0, 0],  # C2
        [0, 0, 0, 0, 0, 0, 0, 0, 0, .20, .25, .25, .20, .10, 0, 0, 0],        # C3
        [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, .20, .30, .30, .20, 0, 0, 0],          # C4
        [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, .20, .25, .25, .20, .10, 0],        # C5
        [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, .40, .40, .20],            # C6
        [.10, .10, .10, .10, .10, .10, .10, .08, .07, .05, .03, .02, .02, .01, .01, .005, .005],  # comune
    ]
    LICITATII["fantanele"]["analize"] = analize_bilzi.FANTANELE
    LICITATII["fantanele"]["depunere"] = ("e-mail anunturi.seap@bacau.rosilva.ro până la 23.12.2026 ora 15:00 + valoarea "
                                          "ofertei publicată în catalogul SICAP (CPV 45261910-6, denumirea din anunț) până "
                                          "la aceeași oră")
    LICITATII["fantanele"]["grafic"] = [[0.10, 0.15, 0.15, 0.15, 0.15, 0.12, 0.10, 0.08]]
    LICITATII["teatru_bacau"]["analize"] = analize_bilzi.TEATRU_BACAU
    LICITATII["teatru_bacau"]["indirecte"] = 0.10
    LICITATII["teatru_bacau"]["depunere"] = ("e-mail lacramioara.lita@primariabacau.ro sau plic sigilat la Primăria Bacău, "
                                             "str. Pictor Teodor Aman nr. 94 C, camera 11; clarificări până la 11.01.2027")
    LICITATII["teatru_bacau"]["grafic"] = [[0.08, 0.13, 0.13, 0.14, 0.16, 0.16, 0.14, 0.06]]
    LICITATII["cfr_admin"]["analize"] = analize_bilzi.CFR_ADMIN
    LICITATII["cfr_admin"]["indirecte"] = 0.10
    LICITATII["cfr_admin"]["depunere"] = ("online în SEAP (DUAE + propunere tehnică + propunere financiară + garanție de "
                                          "participare 4.922 lei, valabilă 3 luni); vizitarea amplasamentului obligatorie")
    LICITATII["cfr_admin"]["grafic"] = [[.04, .08, .10, .10, .10, .10, .10, .10, .09, .08, .05, .04, .02]]
    LICITATII["cfr_remiza"]["analize"] = analize_bilzi.CFR_REMIZA
    LICITATII["cfr_remiza"]["indirecte"] = 0.10
    LICITATII["cfr_remiza"]["depunere"] = ("online în SEAP (DUAE + propunere tehnică + propunere financiară + garanție de "
                                           "participare 2.491 lei, valabilă 2 luni); vizitarea amplasamentului obligatorie "
                                           "(Tudor Botezatu, tel. 0775 674 243)")
    LICITATII["cfr_remiza"]["grafic"] = [[.06, .12, .14, .15, .15, .14, .12, .08, .04]]
    LICITATII["cfr_grivita"]["analize"] = analize_bilzi.CFR_GRIVITA
    LICITATII["cfr_grivita"]["indirecte"] = 0.10
    LICITATII["cfr_grivita"]["depunere"] = ("online în SEAP (DUAE + propunere tehnică + propunere financiară + garanție de "
                                            "participare 8.711 lei, valabilă 3 luni); vizitarea amplasamentului obligatorie "
                                            "(Flaviu Anghel, tel. 0775 674 243)")
    LICITATII["cfr_grivita"]["grafic"] = [[.04, .06, .08, .10, .10, .10, .10, .10, .10, .09, .07, .04, .02]]
    LICITATII["leresti"]["analize"] = analize_bilzi.LERESTI
    LICITATII["leresti"]["indirecte"] = 0.05
    LICITATII["leresti"]["depunere"] = ("online în SEAP (DUAE + propunere tehnică + propunere financiară criptată), semnătură "
                                        "electronică extinsă; fără garanție de participare; vizită recomandată")
    LICITATII["leresti"]["grafic"] = [[0.15, 0.40, 0.35, 0.10, 0, 0], [0, 0.05, 0.20, 0.30, 0.30, 0.15]]
    resurse = ofin.citeste_resurse()
    OUT.mkdir(exist_ok=True)
    chei = sys.argv[1:] or list(LICITATII)
    for k in chei:
        L = LICITATII[k]
        adaos, calc = ofin.alege_adaos(L, resurse, indirecte=L.get("indirecte", 0.05))
        L["calc"] = calc
        p = ofin.genereaza(L, FIRMA, resurse, OUT / f"Propunere_financiara_BILZI_{L['fisier']}.xlsx", adaos,
                           L.get("indirecte", 0.05), calc)
        print(genereaza_docx(k))
        for f in L.get("documente_separate", []):
            print(globals()[f](L, resurse))
        print(p, f"adaos {adaos:.1%}", f"total {calc['total']:,.2f} / estimat {L['valoare']:,.2f}",
              f"= {calc['total'] / L['valoare']:.1%}", "directe", round(calc['directe']))
