"""Baut den Leistungsrechner (xlsm mit Makros, xlsx ohne).  Aufruf: python3 build.py"""
import datetime as dt, os, subprocess, sys, tempfile
from pathlib import Path
import xlsxwriter
from openpyxl import load_workbook
import vba_project

HIER = Path(__file__).parent
NP = 8                                    # Personenspalten
PC = [chr(ord("D") + i) for i in range(NP)]  # D..K
P1, PL, SUM, HINT = PC[0], PC[-1], "L", "M"
D = dt.date

# ------------------------------------------------------------------ Rechtsstände
STAND = [D(2026, 7, 1), D(2027, 1, 1)]
PARAM = [  # (Gruppe) oder (Name, Bezeichnung, 2026-II, 2027, Fundstelle, Status 2027)
    ("Regelbedarfe SGB II",),
    ("p_RB1", "Regelbedarfsstufe 1 (alleinstehend/alleinerziehend)", 563, 563, "§ 20 SGB II", "ok"),
    ("p_RB2", "Regelbedarfsstufe 2 (volljährige Partner)", 506, 506, "§ 20 SGB II", "ok"),
    ("p_RB3", "Regelbedarfsstufe 3 (18 bis 24 Jahre im Elternhaushalt)", 451, 451, "§ 20 SGB II", "ok"),
    ("p_RB4", "Regelbedarfsstufe 4 (14 bis 17 Jahre)", 471, 471, "§§ 20, 23 SGB II", "ok"),
    ("p_RB5", "Regelbedarfsstufe 5 (6 bis 13 Jahre)", 390, 390, "§ 23 SGB II", "ok"),
    ("p_RB6", "Regelbedarfsstufe 6 (0 bis 5 Jahre)", 357, 357, "§ 23 SGB II", "ok"),
    ("p_Sofort", "Sofortzuschlag je Kind", 25, 25, "§ 72 SGB II", "prüfen"),
    ("Mehrbedarfe SGB II",),
    ("p_MB_schwanger", "Schwangerschaft ab 13. Woche", .17, .17, "§ 21 Abs. 2 SGB II", "ok"),
    ("p_MB_AE_basis", "Alleinerziehend: 1 Kind unter 7 oder 2 bis 3 Kinder unter 16", .36, .36, "§ 21 Abs. 3 Nr. 1 SGB II", "ok"),
    ("p_MB_AE_jeKind", "Alleinerziehend: je minderjährigem Kind", .12, .12, "§ 21 Abs. 3 Nr. 2 SGB II", "ok"),
    ("p_MB_AE_max", "Alleinerziehend: Höchstwert", .60, .60, "§ 21 Abs. 3 Nr. 2 SGB II", "ok"),
    ("p_MB_beh", "Behinderung mit Teilhabeleistungen", .35, .35, "§ 21 Abs. 4 SGB II", "ok"),
    ("p_WW_erw", "Dezentrales Warmwasser: ab 18 Jahren", .023, .023, "§ 21 Abs. 7 SGB II", "ok"),
    ("p_WW_14", "Dezentrales Warmwasser: 14 bis 17 Jahre", .014, .014, "§ 21 Abs. 7 SGB II", "ok"),
    ("p_WW_6", "Dezentrales Warmwasser: 6 bis 13 Jahre", .012, .012, "§ 21 Abs. 7 SGB II", "ok"),
    ("p_WW_0", "Dezentrales Warmwasser: 0 bis 5 Jahre", .008, .008, "§ 21 Abs. 7 SGB II", "ok"),
    ("Unterkunft SGB II",),
    ("p_KdU_Deckel", "Deckel in der Karenzzeit (Faktor auf angemessene Unterkunftskosten)", 1.5, 1.5, "§ 22 Abs. 1 S. 6 SGB II", "ok"),
    ("Absetz- und Freibeträge SGB II",),
    ("p_Grundabsetz", "Grundabsetzbetrag Erwerbstätige", 100, 100, "§ 11b Abs. 2 SGB II", "ok"),
    ("p_VersPausch", "Versicherungspauschale (Volljährige)", 30, 30, "§ 6 Abs. 1 Nr. 1 Bürgergeld-V", "ok"),
    ("p_Minijob", "Geringfügigkeitsgrenze (zugleich Grundabsetzbetrag u25 in Schule/Ausbildung)", 603, 633, "§ 8 Abs. 1a SGB IV; § 11b Abs. 2b SGB II", "ok"),
    ("p_NachweisAb", "Höhere Aufwendungen absetzbar bei Brutto über", 400, 400, "§ 11b Abs. 2 S. 2 SGB II", "ok"),
    ("p_FB_G1", "Freibetrag Stufe 1 bis Brutto", 520, 520, "§ 11b Abs. 3 SGB II", "ok"),
    ("p_FB_G2", "Freibetrag Stufe 2 bis Brutto", 1000, 1000, "§ 11b Abs. 3 SGB II", "ok"),
    ("p_FB_G3", "Freibetrag Stufe 3 bis Brutto (ohne Kind)", 1200, 1200, "§ 11b Abs. 3 SGB II", "ok"),
    ("p_FB_G3K", "Freibetrag Stufe 3 bis Brutto (mit minderjährigem Kind)", 1500, 1500, "§ 11b Abs. 3 SGB II", "ok"),
    ("p_FB_S1", "Satz Stufe 1", .20, .20, "§ 11b Abs. 3 SGB II", "ok"),
    ("p_FB_S2", "Satz Stufe 2", .30, .30, "§ 11b Abs. 3 SGB II", "ok"),
    ("p_FB_S3", "Satz Stufe 3", .10, .10, "§ 11b Abs. 3 SGB II", "ok"),
    ("p_FB_2b_ab", "Beginn Stufe 2 bei u25 in Schule/Ausbildung", 520, 520, "§ 11b Abs. 3 SGB II (Fälle des Abs. 2b)", "prüfen"),
    ("Vermögen",),
    ("p_V_u30", "SGB II: Freibetrag unter 30 Jahre", 5000, 5000, "§ 12 Abs. 2 SGB II", "ok"),
    ("p_V_30", "SGB II: Freibetrag 30 bis 39 Jahre", 10000, 10000, "§ 12 Abs. 2 SGB II", "ok"),
    ("p_V_40", "SGB II: Freibetrag 40 bis 49 Jahre", 12500, 12500, "§ 12 Abs. 2 SGB II", "ok"),
    ("p_V_50", "SGB II: Freibetrag ab 50 Jahre", 20000, 20000, "§ 12 Abs. 2 SGB II", "ok"),
    ("p_V_KiZ1", "Kinderzuschlag: erste Person", 40000, 40000, "§ 6a Abs. 3 BKGG", "prüfen"),
    ("p_V_KiZ2", "Kinderzuschlag: jede weitere Person", 15000, 15000, "§ 6a Abs. 3 BKGG", "prüfen"),
    ("p_V_WG1", "Wohngeld: erste Person", 60000, 60000, "§ 21 WoGG; bis 2026 WoGVwV", "ok"),
    ("p_V_WG2", "Wohngeld: jede weitere Person", 30000, 30000, "§ 21 WoGG; bis 2026 WoGVwV", "ok"),
    ("p_V_WGmax", "Wohngeld: Obergrenze Haushalt (bis 2026 keine: 9.999.999)", 9999999, 120000, "§ 21 WoGG ab 01.01.2027", "ok"),
    ("Kindergeld und Unterhaltsvorschuss",),
    ("p_KG", "Kindergeld je Kind", 259, 259, "§ 6 BKGG / § 66 EStG", "vorläufig"),
    ("p_MU_0", "Mindestunterhalt 0 bis 5 Jahre", 486, 497, "MindestunterhaltsVO", "ok"),
    ("p_MU_6", "Mindestunterhalt 6 bis 11 Jahre", 558, 571, "MindestunterhaltsVO", "ok"),
    ("p_MU_12", "Mindestunterhalt 12 bis 17 Jahre", 653, 669, "MindestunterhaltsVO", "ok"),
    ("p_UVG_Mind", "Mindesteinkommen Elternteil (Kind ab 12, SGB II-Bezug)", 600, 600, "§ 1 Abs. 1a UVG", "prüfen"),
    ("p_UVG_WK", "Werbungskosten Ausbildungsvergütung", 102.5, 102.5, "§ 2 Abs. 4 UVG", "ok"),
    ("p_UVG_AB", "Ausbildungsbedingter Aufwand", 100, 100, "§ 2 Abs. 4 UVG", "ok"),
    ("p_UVG_Quote", "Anrechnungsquote Kindeseinkommen ohne Schulbesuch", .5, .5, "§ 2 Abs. 4 UVG", "ok"),
    ("Kinderzuschlag",),
    ("p_KiZ_max", "Höchstbetrag je Kind einschließlich Sofortzuschlag", 297, 297, "§ 6a Abs. 2 BKGG", "vorläufig"),
    ("p_KiZ_MinP", "Mindesteinkommen Paare (brutto)", 900, 900, "§ 6a Abs. 1 Nr. 2 BKGG", "ok"),
    ("p_KiZ_MinA", "Mindesteinkommen Alleinerziehende (brutto)", 600, 600, "§ 6a Abs. 1 Nr. 2 BKGG", "ok"),
    ("p_KiZ_Kind", "Minderungssatz Einkommen des Kindes", .45, .45, "§ 6a Abs. 3 BKGG", "ok"),
    ("p_KiZ_Elt", "Minderungssatz Erwerbseinkommen der Eltern", .45, .45, "§ 6a Abs. 6 BKGG", "ok"),
    ("p_KiZ_Luecke", "Erweiterter Zugang: zulässige Bedarfslücke", 100, 100, "§ 6a Abs. 1a BKGG", "ok"),
    ("p_EM_A", "Wohnanteil: Bedarf Alleinstehende (Monat)", 445, 445, "15. Existenzminimumbericht (2026)", "vorläufig"),
    ("p_EM_P", "Wohnanteil: Bedarf Elternpaar (Monat)", 654, 654, "15. Existenzminimumbericht (2026)", "vorläufig"),
    ("p_EM_K", "Wohnanteil: Bedarf je Kind (Monat)", 132, 132, "15. Existenzminimumbericht (2026)", "vorläufig"),
    ("Wohngeld",),
    ("p_WG_Faktor", "Faktor der Wohngeldformel", 1.15, 1.15, "§ 19 Abs. 1 WoGG", "ok"),
    ("p_WG_Min", "Mindestbetrag Wohngeld", 10, 15, "§ 21 WoGG", "ok"),
    ("p_WG_Abzug", "Abzug je Steuer / KV-PV / RV", .10, .10, "§ 16 WoGG", "ok"),
    ("p_WG_WK", "Arbeitnehmer-Pauschbetrag (Monat)", 102.5, 102.5, "§ 9a EStG", "ok"),
    ("p_WG_WKR", "Werbungskosten-Pauschbetrag Renten (Monat)", 8.5, 8.5, "§ 9a EStG", "ok"),
    ("p_WG_FB_beh", "Freibetrag Schwerbehinderung (Monat)", 150, 150, "§ 17 Nr. 1 WoGG", "ok"),
    ("p_WG_FB_AE", "Freibetrag Alleinerziehende (Monat)", 110, 110, "§ 17 Nr. 3 WoGG", "ok"),
    ("p_WG_FB_Kind", "Freibetrag Erwerbseinkommen Kind unter 25 (Monat)", 100, 100, "§ 17 Nr. 4 WoGG", "ok"),
    ("p_GR_Sockel", "Freibetrag Grundrentenzeiten: Sockel", 100, 100, "§ 17a WoGG; § 11b Abs. 2a SGB II", "ok"),
    ("p_GR_Satz", "Freibetrag Grundrentenzeiten: Satz darüber", .30, .30, "§ 17a WoGG; § 11b Abs. 2a SGB II", "ok"),
    ("Sonstiges",),
    ("p_AG", "Altersgrenze Erwerbsfähigkeit (Jahre, vereinfacht)", 67, 67, "§ 7a SGB II", "ok"),
]
MIETE = {1: [361, 408, 456, 511, 562, 615, 677], 2: [437, 493, 551, 619, 680, 745, 820], 3: [521, 587, 657, 737, 809, 887, 975],
         4: [608, 686, 766, 858, 946, 1035, 1139], 5: [694, 782, 875, 982, 1080, 1183, 1302]}
MIETE_W = [82, 94, 106, 119, 129, 149, 163]
KLIMA, KLIMA_W = [19.2, 24.8, 29.6, 34.4, 39.2], 4.8
HEIZ, HEIZ_W = [110.4, 142.6, 170.2, 197.8, 225.4], 27.6
ABC = [(.04, 4.797e-4, 4.08e-5, 54, 396), (.03, 3.571e-4, 3.04e-5, 67, 679), (.02, 2.917e-4, 2.45e-5, 79, 906),
       (.01, 2.163e-4, 1.76e-5, 92, 1132), (0, 1.907e-4, 1.72e-5, 103, 1358), (-.01, 1.722e-4, 1.66e-5, 103, 1585),
       (-.02, 1.592e-4, 1.65e-5, 115, 1811), (-.03, 1.583e-4, 1.65e-5, 128, 2037)]
# Einkommensarten: key, Bezeichnung, SGB II/KiZ, WoGG, Brutto-Mindesteinkommen (UVG/KiZ), Hinweis
ARTEN = [
    ("algi", "Arbeitslosengeld I", 1, 1, 1, "§ 11 SGB II; § 14 WoGG"),
    ("kg_krank", "Krankengeld, Übergangsgeld", 1, 1, 1, ""),
    ("elt_sockel", "Elterngeld: Sockel (bis 300 €)", 1, 0, 1, "Nur den anrechenbaren Teil eintragen (§ 10 Abs. 5 BEEG)"),
    ("elt_mehr", "Elterngeld: Betrag über Sockel", 1, 1, 1, ""),
    ("rente_b", "Rente brutto", 0, 1, 1, "Für Wohngeld; zusätzlich Zahlbetrag eintragen"),
    ("rente_n", "Rente Zahlbetrag", 1, 0, 0, "Für SGB II und Kinderzuschlag"),
    ("uh_kind", "Unterhalt für das Kind (tatsächlich gezahlt)", 1, 1, 0, "Beim Kind eintragen; mindert UVG"),
    ("waise", "Waisenrente", 1, 1, 0, "Beim Kind eintragen; mindert UVG"),
    ("uh_eltern", "Ehegatten-/Betreuungsunterhalt", 1, 1, 1, ""),
    ("bafoeg", "BAföG, BAB", 1, .5, 1, "Wohngeld: zur Hälfte (vereinfacht). Ausschlüsse prüfen"),
    ("kapital", "Vermietung, Kapitalerträge", 1, 1, 1, ""),
    ("sonst", "Sonstiges (alle Leistungen)", 1, 1, 1, ""),
    ("sonst_sgb", "Sonstiges (nur SGB II und Kinderzuschlag)", 1, 0, 1, ""),
]
# ------------------------------------------------------------------ Eingabeblatt
G, J, E, T = "group", "ja", "eur", "text"
EIN = [
    ("fall", G, "Falldaten", ""),
    ("az", "x_text", "Aktenzeichen / Kürzel", "Keine Klarnamen nötig"),
    ("monat", "x_date", "Berechnungsmonat (Monatserster)", "Steuert den Rechtsstand. Ab 01.07.2026"),
    ("nav_Personen", G, "1  Personen im Haushalt", ""),
    ("name", T, "Name / Kürzel", "Personen ohne Lücken von links nach rechts"),
    ("rolle", "rolle", "Rolle", "Person 1 = antragstellende Person und kindergeldberechtigt"),
    ("geb", "date", "Geburtsdatum", ""),
    ("alter", "calc", "Alter im Berechnungsmonat", "wird berechnet"),
    ("nichterw", J, "Nicht erwerbsfähig", "leer = erwerbsfähig (ab 15 Jahren)"),
    ("u25", J, "Unter 25 in Schule, Ausbildung oder Studium", "Höherer Grundabsetzbetrag, § 11b Abs. 2b SGB II"),
    ("keinkg", J, "Kein Kindergeld für dieses Kind", "leer = Kindergeld wird angesetzt"),
    ("uvg", J, "Kind: anderer Elternteil zahlt nicht oder zu wenig", "Löst die Prüfung des Unterhaltsvorschusses aus"),
    ("keineschule", J, "Kind: keine allgemeinbildende Schule mehr", "Eigenes Einkommen mindert UVG, § 2 Abs. 4 UVG"),
    ("verh", "x_ja", "Person 1 verheiratet / verpartnert, nicht getrennt", "Schließt Unterhaltsvorschuss aus"),
    ("keinwg", J, "Vom Wohngeld ausgeschlossen", "z. B. eigener Bezug nach SGB XII oder AsylbLG, §§ 7, 8 WoGG"),
    ("sub_mb", "sub", "Mehrbedarfe", ""),
    ("schwanger", J, "Schwanger ab 13. Woche", ""),
    ("beh", J, "Behinderung mit Teilhabeleistungen", "§ 21 Abs. 4 SGB II"),
    ("ernaehrung", E, "Kostenaufwändige Ernährung (€)", "§ 21 Abs. 5 SGB II"),
    ("haerte", E, "Unabweisbarer besonderer Bedarf (€)", "§ 21 Abs. 6 SGB II"),
    ("nav_Unterkunft", G, "2  Kosten der Unterkunft", ""),
    ("miete", "x_eur", "Bruttokaltmiete oder Belastung (€)", "Gesamte Wohnung: Kaltmiete und kalte Betriebskosten"),
    ("heiz", "x_eur", "Heizkosten (€)", "Einschließlich zentraler Warmwasserbereitung"),
    ("wwdez", "x_ja", "Warmwasser dezentral (Strom/Gastherme)", "Löst den Mehrbedarf nach § 21 Abs. 7 SGB II aus"),
    ("mst", "x_mst", "Mietenstufe (1 bis 7)", "Ab 01.01.2027 gelten neue Zuordnungen der Gemeinden"),
    ("weitere", "x_int", "Weitere Bewohner, die oben nicht erfasst sind", "Für den Kopfteil"),
    ("ang_miete", "x_eur", "Örtlich angemessene Bruttokaltmiete (€)", "Nach dem Konzept des kommunalen Trägers"),
    ("ang_heiz", "x_eur", "Angemessene Heizkosten (€)", "leer = tatsächliche Kosten anerkennen"),
    ("karenz", "x_ja", "Karenzzeit läuft", "Anerkennung bis zum 1,5-Fachen der Angemessenheit"),
    ("voll", "x_ja", "Volle Miete anerkennen (Einzelfall)", "z. B. Kostensenkungsfrist läuft, unabweisbar oder mit Kindern"),
    ("nav_Einkommen", G, "3  Einkommen (monatlich, in Euro)", ""),
    ("lohn_b", E, "Arbeitslohn brutto", "Ohne pauschal versteuerten Minijob"),
    ("lohn_n", E, "Arbeitslohn netto", ""),
    ("mini", E, "Minijob (pauschal versteuert)", ""),
    ("gew_b", E, "Selbstständig: Gewinn", "Vor Steuern und Vorsorge"),
    ("gew_n", E, "Selbstständig: Gewinn nach Steuern und Vorsorge", ""),
] + [(k, E, l, h) for k, l, _, _, _, h in ARTEN] + [
    ("nav_Abzuege", G, "4  Absetzbeträge, Freibeträge und Vermögen", ""),
    ("sub_sgb", "sub", "SGB II und Kinderzuschlag (monatlich, in Euro)", ""),
    ("a_wk", E, "Werbungskosten einschließlich Fahrkosten", "Wirkt nur bei Brutto über 400 €"),
    ("a_kfz", E, "Kfz-Haftpflicht", ""),
    ("a_vers", E, "Riester und weitere Pflichtversicherungen", "Pauschale von 30 € wird automatisch angesetzt"),
    ("a_uh", E, "Gezahlter titulierter Unterhalt", "§ 11b Abs. 1 Nr. 7 SGB II"),
    ("sub_wg", "sub", "Wohngeld", ""),
    ("w_st", J, "Zahlt Einkommensteuer", "je 10 % Abzug, § 16 WoGG"),
    ("w_kv", J, "Zahlt Kranken- und Pflegeversicherung", "je 10 % Abzug, § 16 WoGG"),
    ("w_rv", J, "Zahlt Rentenversicherung", "je 10 % Abzug, § 16 WoGG"),
    ("w_wk", E, "Höhere Werbungskosten (€ im Monat)", "leer = Pauschbetrag"),
    ("w_uh", E, "Abzug für Unterhaltsleistungen (€ im Monat)", "§ 18 WoGG, Höchstbeträge beachten"),
    ("w_beh", J, "Freibetrag bei Schwerbehinderung", "GdB 100 oder pflegebedürftig, § 17 Nr. 1 WoGG"),
    ("w_gr", J, "Mindestens 33 Jahre Grundrentenzeiten", "Freibetrag für SGB II und Wohngeld"),
    ("sub_v", "sub", "Vermögen", ""),
    ("verm", E, "Verwertbares Vermögen (€)", "Ohne geschütztes Vermögen (z. B. angemessenes Kfz, Wohneigentum)"),
]
KOPF = 6                                  # Zeile mit den Personennamen im Eingabeblatt
Z = {k: KOPF + 1 + i for i, (k, *_) in enumerate(EIN)}
AZ = {k: 5 + i for i, (k, *_) in enumerate(ARTEN)}   # Zeilen in "Tabellen"
MZ, KZ, HZ, FZ = 23, 29, 30, 34           # Startzeilen in "Tabellen"

BEISPIEL = {  # frei erfundener Musterfall
    "az": "MUSTER-001", "monat": D(2027, 1, 1), "miete": 780, "heiz": 120, "mst": 4, "ang_miete": 800, "karenz": "ja",
    "name": ["Person A", "Kind B", "Kind C"], "rolle": ["Antragsteller/in", "Kind", "Kind"],
    "geb": [D(1990, 5, 14), D(2013, 3, 2), D(2019, 9, 20)], "uvg": [None, "ja", "ja"],
    "lohn_b": [1950], "lohn_n": [1500], "a_wk": [60], "w_st": ["ja"], "w_kv": ["ja"], "w_rv": ["ja"], "verm": [2500],
}


def baue(pfad, werte=None, daten=None, makros=True):
    """werte: {(Blatt, Zelle): berechneter Wert} aus dem Rechenlauf; daten: Eingaben"""
    daten = BEISPIEL if daten is None else daten
    wb = xlsxwriter.Workbook(str(pfad), {"default_date_format": "dd.mm.yyyy"})
    wb.set_calc_mode("auto")
    wb.formats[0].set_font_name("Arial"); wb.formats[0].set_font_size(10)
    cache = {}

    def f(**k):
        key = tuple(sorted(k.items()))
        if key not in cache:
            cache[key] = wb.add_format({"font_name": "Arial", "font_size": 10, "valign": "vcenter", **k})
        return cache[key]
    BLAU, HELL, GRAU, LINIE = "#1F4E78", "#DDEBF7", "#595959", "#BFBFBF"
    EUR, IN = '#,##0.00;-#,##0.00;"-"', {"bg_color": "#FFF9DB", "font_color": "#0000FF", "border": 1, "border_color": LINIE, "locked": 0}
    titel, unter = f(bold=1, font_size=16, font_color=BLAU), f(font_color=GRAU)
    grp, sub = f(bold=1, font_color="white", bg_color=BLAU), f(bold=1, bg_color=HELL, font_color=BLAU)
    lab, hint = f(), f(font_color=GRAU, font_size=9, indent=1)
    head = f(bold=1, bg_color=HELL, font_color=BLAU, align="center", bottom=1)
    headl = f(bold=1, bg_color=HELL, font_color=BLAU, bottom=1, text_wrap=1)
    eur, eurb = f(num_format=EUR), f(num_format=EUR, bold=1, top=1)
    wrap = f(text_wrap=1, valign="top")

    namen = ["Start", "Eingabe", "Ergebnis", "Bedarf_Einkommen", "UVG", "WoGG", "KiZ", "SGB_II", "Parameter", "Tabellen", "Konzept"]
    code = ["wsStart", "wsEingabe", "wsErgebnis", "wsBedarf", "wsUVG", "wsWoGG", "wsKiZ", "wsSGB", "wsParameter", "wsTabellen", "wsKonzept"]
    S = {n: wb.add_worksheet(n) for n in namen}
    farbe = {"Eingabe": "#FFC000", "Ergebnis": "#70AD47", "Parameter": "#7F7F7F", "Tabellen": "#7F7F7F"}
    for n, w in S.items():
        w.hide_gridlines(2); w.set_tab_color(farbe.get(n, BLAU))
        w.set_landscape(); w.set_paper(9); w.fit_to_pages(1, 0); w.set_margins(.4, .4, .5, .5)
        w.set_footer("&L&F&C&A&RSeite &P von &N")

    def F(blatt, zelle, formel, fmt):
        v = (werte or {}).get((blatt, zelle), 0)
        S[blatt].write_formula(zelle, formel, fmt, "" if v is None else v)

    # ---------------------------------------------------------- Parameter
    w = S["Parameter"]
    w.set_column("A:A", 16); w.set_column("B:B", 74); w.set_column("C:F", 13); w.set_column("G:G", 40); w.set_column("H:H", 14)
    w.write("A1", "Parameter und Rechtsstände", titel)
    w.write("A2", "Neuer Rechtsstand: Datum und Werte in Spalte E eintragen. Spalte F wählt nach dem Berechnungsmonat aus; alle Formeln greifen auf Spalte F zu.", unter)
    for c, t in zip("ABFGH", ["Name", "Bezeichnung", "aktiv", "Fundstelle", "Status ab 2027"]):
        w.write(f"{c}4", t, headl)
    dh = f(bold=1, bg_color="#FFF9DB", font_color="#0000FF", num_format='"ab "dd.mm.yyyy', align="center", bottom=1, locked=0)
    w.write_datetime("C4", dt.datetime.combine(STAND[0], dt.time()), dh); w.write_datetime("D4", dt.datetime.combine(STAND[1], dt.time()), dh)
    w.write_blank("E4", None, dh)
    z = 5
    for p in PARAM:
        if len(p) == 1:
            w.merge_range(z - 1, 0, z - 1, 7, p[0], sub)
        else:
            name, bez, a, b, fund, st = p
            nf = "0.0%" if isinstance(a, float) and a < 1 else ("0.00" if name == "p_KdU_Deckel" or name == "p_WG_Faktor" else ("0" if name == "p_AG" else EUR))
            i = f(num_format=nf, **IN)
            w.write(f"A{z}", name, hint); w.write(f"B{z}", bez, lab)
            w.write_number(f"C{z}", a, i); w.write_number(f"D{z}", b, i); w.write_blank(f"E{z}", None, i)
            F("Parameter", f"F{z}", f"=INDEX(C{z}:E{z},p_Spalte)", f(num_format=nf, bold=1))
            w.write(f"G{z}", fund, hint)
            w.write(f"H{z}", st, f(bg_color={"ok": "#E2EFDA", "prüfen": "#FFF2CC", "vorläufig": "#F8CBAD"}[st], align="center"))
            wb.define_name(name, f"=Parameter!$F${z}")
        z += 1
    pend = z - 1
    w.write(f"A{z + 1}", "Aktive Spalte", hint)
    F("Parameter", f"F{z + 1}", f"=IFERROR(MATCH(in_Monat,$C$4:$E$4,1),1)", f(bold=1))
    wb.define_name("p_Spalte", f"=Parameter!$F${z + 1}")
    for i, t in enumerate(["ok = keine Änderung für 2027 bekannt oder Wert für 2027 aus Fachquelle übernommen.  prüfen = Regel oder Fortgeltung vor Echtbetrieb am Gesetzestext prüfen.",
                           "vorläufig = Wert für 2027 bei Erstellung (23.12.2026) nicht amtlich bekannt, Vorjahreswert angesetzt.",
                           "Kindergeld 2027: Erhöhung auf 267 € war geplant, aber noch nicht beschlossen. Unterhaltsvorschuss folgt automatisch (Mindestunterhalt abzüglich Kindergeld).",
                           "Quellen der Werte: gettsim 1.4.0 (Parameter mit BGBl.-Fundstellen) und Webrecherche vom 23.12.2026, siehe Blatt Konzept."]):
        w.write(f"A{z + 3 + i}", t, unter)
    w.freeze_panes(4, 2)

    # ---------------------------------------------------------- Tabellen
    w = S["Tabellen"]
    w.set_column("A:A", 44); w.set_column("B:I", 13); w.set_column("J:J", 4); w.set_column("K:M", 20)
    w.write("A1", "Tabellen", titel)
    w.write("A3", "Einkommensarten: Anrechnung je Leistung (1 = voll, 0 = nicht)", f(bold=1))
    for c, t in zip("ABCD", ["Art", "SGB II / KiZ", "Wohngeld", "Mindesteink."]):
        w.write(f"{c}4", t, headl)
    for k, l, s, g, m, _ in ARTEN:
        w.write(f"A{AZ[k]}", l, lab)
        for c, v in zip("BCD", (s, g, m)):
            w.write_number(f"{c}{AZ[k]}", v, f(num_format="0.0", **IN))
    a0, a1 = AZ[ARTEN[0][0]], AZ[ARTEN[-1][0]]
    w.write("A20", "Wohngeld: Höchstbeträge für Miete und Belastung (Anlage 1 WoGG, Werte seit 01.01.2025, 2027 unverändert)", f(bold=1))
    w.write(f"A{MZ - 1}", "Haushaltsmitglieder / Mietenstufe", headl)
    for i in range(7):
        w.write_number(MZ - 2, 1 + i, i + 1, head)
    i_ = f(num_format=EUR, **IN)
    for n in range(1, 6):
        w.write_number(f"A{MZ + n - 1}", n, f(align="left"))
        w.write_row(MZ + n - 2, 1, MIETE[n], i_)
    w.write(f"A{MZ + 5}", "je weiteres Mitglied", lab); w.write_row(MZ + 4, 1, MIETE_W, i_)
    w.write(f"A{KZ}", "Klimakomponente (1 bis 5 Mitglieder, je weiteres)", lab); w.write_row(KZ - 1, 1, KLIMA + [KLIMA_W], i_)
    w.write(f"A{HZ}", "Heizkostenentlastung (1 bis 5 Mitglieder, je weiteres)", lab); w.write_row(HZ - 1, 1, HEIZ + [HEIZ_W], i_)
    w.write("A32", "Wohngeld: Formelwerte (Anlagen 2 und 3 WoGG, Werte seit 01.01.2025, 2027 unverändert)", f(bold=1))
    for c, t in zip("ABCDEF", ["Haushaltsmitglieder", "a", "b", "c", "Mindestmiete", "Mindesteinkommen"]):
        w.write(f"{c}{FZ - 1}", t, headl)
    for n, (a, b, c, m, y) in enumerate(ABC, 1):
        r = FZ + n - 1
        w.write_number(f"A{r}", n, f(align="left")); w.write_number(f"B{r}", a, f(num_format="0.00", **IN))
        w.write_number(f"C{r}", b, f(num_format="0.0000000", **IN)); w.write_number(f"D{r}", c, f(num_format="0.0000000", **IN))
        w.write_number(f"E{r}", m, i_); w.write_number(f"F{r}", y, i_)
    w.write("K3", "Auswahllisten", f(bold=1))
    w.write_column("K5", ["ja", "nein"], lab); w.write_column("L5", ["Antragsteller/in", "Partner/in", "Kind", "Sonstige"], lab)
    wb.define_name("l_JaNein", "=Tabellen!$K$5:$K$6"); wb.define_name("l_Rolle", "=Tabellen!$L$5:$L$8")

    # ---------------------------------------------------------- Eingabe
    w = S["Eingabe"]
    w.set_column("A:A", 1.5); w.set_column("B:B", 48); w.set_column("C:C", 1.5); w.set_column(3, 2 + NP, 14); w.set_column("L:L", 12); w.set_column("M:M", 62)
    w.set_row(0, 27)
    w.write("B1", "Eingabe", titel)
    w.write("B5", "Gelbe Felder ausfüllen, Tab springt zum nächsten Feld. Leer = nein / 0. Ja/Nein: „ja“ tippen oder auswählen.", unter)
    if makros:
        for i, (t, m) in enumerate([("1 Personen", "GeheZuPersonen"), ("2 Unterkunft", "GeheZuUnterkunft"), ("3 Einkommen", "GeheZuEinkommen"),
                                    ("4 Abzüge", "GeheZuAbzuege"), ("Ergebnis", "GeheZuErgebnis"), ("Neuer Fall", "NeuerFall"), ("Als PDF", "ErgebnisAlsPDF")]):
            w.insert_button(0, 3 + i, {"macro": m, "caption": t, "width": 98, "height": 28, "x_offset": 2, "y_offset": 3})
    else:
        for i, (t, k) in enumerate([("1 Personen", "nav_Personen"), ("2 Unterkunft", "nav_Unterkunft"), ("3 Einkommen", "nav_Einkommen"),
                                    ("4 Abzüge", "nav_Abzuege"), ("Ergebnis", "nav_Ergebnis")]):
            w.write_url(0, 3 + i, f"internal:{k}", f(font_color=BLAU, underline=1, align="center", bg_color=HELL, border=1), t)
    w.merge_range("B2:B3", "Ergebnis (laufend, € im Monat)", f(bold=1, bg_color="#E2EFDA"))
    for c, t, q in zip("DEFGHI", ["Kindergeld", "UVG", "Wohngeld", "KiZ", "SGB II", "Summe"], ["e_KG", "e_UVG", "e_WG", "e_KiZ", "e_SGB", "e_Sum"]):
        w.write(f"{c}2", t, f(bold=1, bg_color="#E2EFDA", align="center"))
        F("Eingabe", f"{c}3", f"={q}", f(bold=1, bg_color="#E2EFDA", num_format=EUR, align="center"))
    w.merge_range("J2:M3", "", f(bold=1, bg_color="#E2EFDA", text_wrap=1)); F("Eingabe", "J2", "=e_Text", f(bold=1, bg_color="#E2EFDA", text_wrap=1))
    w.merge_range("B4:M4", "", f(font_color="#C00000", bold=1)); F("Eingabe", "B4", '=IF(e_Hinweise=0,"",e_Hinweise&" Prüfhinweis(e), siehe Blatt Ergebnis")', f(font_color="#C00000", bold=1))
    w.write("B6", "", head); w.write("C6", "", head)
    for i, c in enumerate(PC):
        F("Eingabe", f"{c}6", f'=IF({c}{Z["name"]}="","Person {i + 1}",{c}{Z["name"]})', head)
    w.write("L6", "Summe", head); w.write("M6", "Hinweis", headl)
    wb.define_name("in_Monat", f"=Eingabe!$D${Z['monat']}"); wb.define_name("in_Aktenzeichen", f"=Eingabe!$D${Z['az']}")
    wb.define_name("in_ErsteRolle", f"=Eingabe!$D${Z['rolle']}")
    jn = {"validate": "list", "source": "=l_JaNein", "error_title": "Eingabe", "error_message": "Bitte ja oder nein eingeben."}
    zahl = {"validate": "decimal", "criteria": ">=", "value": 0, "error_title": "Eingabe", "error_message": "Bitte einen Betrag ab 0 eingeben."}
    fdat = f(num_format="dd.mm.yyyy", align="center", **IN); feur = f(num_format=EUR, **IN); ftxt = f(align="center", **IN); fjn = ftxt
    for k, typ, l, h in EIN:
        r = Z[k]
        if typ == G:
            w.write(f"B{r}", l, grp)
            for c in "C" + "".join(PC) + "LM":
                w.write(f"{c}{r}", "", grp)
            if k.startswith("nav_"):
                nxt = EIN[[e[0] for e in EIN].index(k) + 1]
                ziel = Z[k] + (2 if nxt[1] == "sub" else 1)
                wb.define_name(k, f"=Eingabe!$D${ziel}")
            continue
        if typ == "sub":
            for c in "BC" + "".join(PC) + "LM":
                w.write(f"{c}{r}", l if c == "B" else "", sub)
            continue
        w.write(f"B{r}", l, lab); w.write(f"M{r}", h, hint)
        einzel = typ.startswith("x_"); t = typ[2:] if einzel else typ
        vals = daten.get(k)
        for i, c in enumerate(PC[:1] if einzel else PC):
            v = vals if einzel else (vals[i] if vals and i < len(vals) else None)
            zelle = f"{c}{r}"
            if t == "calc":
                F("Eingabe", zelle, f'=IF(OR({c}{Z["geb"]}="",in_Monat=""),"",IF({c}{Z["geb"]}>EOMONTH(in_Monat,0),0,DATEDIF({c}{Z["geb"]},MAX({c}{Z["geb"]},in_Monat),"y")))', f(align="center", num_format="0"))
                continue
            fm = {"date": fdat, E: feur, "eur": feur}.get(t, ftxt)
            if einzel and t == "text":
                w.merge_range(f"D{r}:F{r}", v or "", f(**IN))
            elif v is None:
                w.write_blank(zelle, None, fm)
            elif isinstance(v, D):
                w.write_datetime(zelle, dt.datetime.combine(v, dt.time()), fm)
            else:
                w.write(zelle, v, fm)
            if t == "date":
                w.data_validation(zelle, {"validate": "date", "criteria": ">=", "value": STAND[0] if k == "monat" else D(1920, 1, 1), "error_title": "Datum",
                                          "error_message": "Hinterlegt sind Rechtsstände ab 01.07.2026." if k == "monat" else "Bitte ein gültiges Datum eingeben."})
            elif t == "ja":
                w.data_validation(zelle, jn)
            elif t == "rolle":
                w.data_validation(zelle, {"validate": "list", "source": "=l_Rolle", "error_message": "Bitte eine Rolle aus der Liste wählen."})
            elif t == "mst":
                w.data_validation(zelle, {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 7, "error_message": "Mietenstufe 1 bis 7."})
            elif t in ("eur", "int"):
                w.data_validation(zelle, zahl)
        if not einzel and typ == E:
            F("Eingabe", f"L{r}", f"=SUM({P1}{r}:{PL}{r})", f(num_format=EUR, bold=1))
    w.freeze_panes(KOPF, 3); w.set_zoom(85)
    w.print_area(0, 0, max(Z.values()) - 1, 12); w.set_paper(8); w.fit_to_pages(1, 1)

    # ---------------------------------------------------------- Rechenblätter
    reg = {}

    class Blatt:
        """Zeilenweise Berechnung: p() je Person, x() Einzelwert in Spalte D."""
        def __init__(s, name, title, text):
            s.n, s.w, s.z = name, S[name], 6
            s.w.set_column("A:A", 1.5); s.w.set_column("B:B", 58); s.w.set_column("C:C", 1.5); s.w.set_column(3, 2 + NP, 13); s.w.set_column("L:L", 13); s.w.set_column("M:M", 70)
            s.w.write("B1", title, titel); s.w.write("B2", text, unter)
            for c in PC:
                F(name, f"{c}4", f"=Eingabe!{c}{KOPF}", head)
            s.w.write("B4", "", head); s.w.write("C4", "", head); s.w.write("L4", "Summe", head); s.w.write("M4", "Regel", headl); s.w.freeze_panes(4, 3)

        def g(s, t):
            s.z += 1
            for c in "BC" + "".join(PC) + "LM":
                s.w.write(f"{c}{s.z}", t if c == "B" else "", sub)
            s.z += 1

        def p(s, k, l, formel, regel="", summe=True, nf=EUR):
            reg[k] = (s.n, s.z); s.w.write(f"B{s.z}", l, lab); s.w.write(f"M{s.z}", regel, hint)
            for c in PC:
                F(s.n, f"{c}{s.z}", "=" + formel(c), f(num_format=nf))
            if summe:
                F(s.n, f"L{s.z}", f"=SUM({P1}{s.z}:{PL}{s.z})", f(num_format=nf, bold=1))
            s.z += 1

        def x(s, k, l, formel, regel="", nf=EUR, bold=False, name=None):
            reg[k] = (s.n, s.z); fm = f(num_format=nf, bold=1, bg_color="#E2EFDA") if bold else f(num_format=nf)
            s.w.write(f"B{s.z}", l, f(bold=1) if bold else lab); s.w.write(f"M{s.z}", regel, hint)
            F(s.n, f"D{s.z}", "=" + formel, fm)
            if name:
                wb.define_name(name, f"={s.n}!$D${s.z}")
            s.z += 1
    e = lambda k, c: f"Eingabe!{c}${Z[k]}"                       # Eingabe je Person
    ex = lambda k: f"Eingabe!$D${Z[k]}"                          # Einzeleingabe
    ez = lambda k: f"Eingabe!${P1}${Z[k]}:${PL}${Z[k]}"
    r = lambda k, c: f"{reg[k][0]}!{c}${reg[k][1]}"
    rx = lambda k: f"{reg[k][0]}!$D${reg[k][1]}"
    rs = lambda k: f"{reg[k][0]}!$L${reg[k][1]}"
    rz = lambda k: f"{reg[k][0]}!${P1}${reg[k][1]}:${PL}${reg[k][1]}"
    arten = lambda c, sp: f"SUMPRODUCT(Tabellen!${sp}${a0}:${sp}${a1},Eingabe!{c}${Z[ARTEN[0][0]]}:{c}${Z[ARTEN[-1][0]]})"
    INT = "0;-0;-"

    # --- Bedarf und Einkommen (gemeinsame Basis)
    b = Blatt("Bedarf_Einkommen", "Bedarf und Einkommen nach SGB II", "Gemeinsame Grundlage für SGB II, Kinderzuschlag und Vorrangprüfung. Keine Eingaben.")
    b.z = 5; b.g("Personenkreis")
    b.p("da", "Person vorhanden", lambda c: f'IF({e("rolle", c)}<>"",1,0)', nf=INT)
    b.p("alter", "Alter", lambda c: f'IF({e("alter", c)}="",0,{e("alter", c)})', summe=False, nf="0")
    b.p("elt", "Antragstellende Person / Partner", lambda c: f'IF(OR({e("rolle", c)}="Antragsteller/in",{e("rolle", c)}="Partner/in"),1,0)', nf=INT)
    b.p("kind", "Kind unter 25", lambda c: f'IF(AND({e("rolle", c)}="Kind",{r("alter", c)}<25),1,0)', "§ 7 Abs. 3 Nr. 4 SGB II", nf=INT)
    b.p("mj", "Kind unter 18", lambda c: f'IF(AND({r("kind", c)}=1,{r("alter", c)}<18),1,0)', nf=INT)
    b.p("bg", "Gehört grundsätzlich zur Bedarfsgemeinschaft", lambda c: f'{r("elt", c)}+{r("kind", c)}', "Rolle „Sonstige“ und Kinder ab 25 zählen nur beim Kopfteil und Wohngeld", nf=INT)
    b.p("erw", "Erwerbsfähig", lambda c: f'IF(AND({r("bg", c)}=1,{r("alter", c)}>=15,{r("alter", c)}<p_AG,{e("nichterw", c)}<>"ja"),1,0)', "§§ 7, 8 SGB II", nf=INT)
    b.x("paar", "Paar (1 = ja)", f'IF(COUNTIF({ez("rolle")},"Partner/in")>0,1,0)', nf=INT)
    b.x("ae", "Alleinerziehend (1 = ja)", f'IF(AND({rx("paar")}=0,{rs("mj")}>0),1,0)', nf=INT)
    b.x("koepfe", "Personen in der Wohnung", f'{rs("da")}+{ex("weitere")}', nf=INT)
    b.g("Bedarf")
    b.p("rb", "Regelbedarf", lambda c: f'IF({r("elt", c)}=1,IF({rx("paar")}=1,p_RB2,p_RB1),IF({r("kind", c)}=1,IF({r("alter", c)}>=18,p_RB3,IF({r("alter", c)}>=14,p_RB4,IF({r("alter", c)}>=6,p_RB5,p_RB6))),0))', "§§ 20, 23 SGB II; minderjährige Partner nicht abgebildet")
    b.x("mbae", "Satz Mehrbedarf Alleinerziehende", f'IF({rx("ae")}=1,MIN(p_MB_AE_max,MAX(p_MB_AE_jeKind*{rs("mj")},IF(OR(SUMPRODUCT({rz("mj")}*({rz("alter")}<7))>=1,SUMPRODUCT({rz("mj")}*({rz("alter")}<16))>=2),p_MB_AE_basis,0))),0)', "§ 21 Abs. 3 SGB II", nf="0%")
    b.p("mb1", "Mehrbedarfe Abs. 2 bis 5", lambda c: f'IF({r("bg", c)}=1,ROUND(MIN({r("rb", c)},{r("rb", c)}*(IF({e("schwanger", c)}="ja",p_MB_schwanger,0)+IF({e("rolle", c)}="Antragsteller/in",{rx("mbae")},0)+IF({e("beh", c)}="ja",p_MB_beh,0))+{e("ernaehrung", c)}),2),0)', "Summe höchstens Regelbedarf, § 21 Abs. 8 SGB II")
    b.p("mb2", "Mehrbedarfe Abs. 6 und 7", lambda c: f'IF({r("bg", c)}=1,{e("haerte", c)}+IF({ex("wwdez")}="ja",ROUND({r("rb", c)}*IF({r("alter", c)}>=18,p_WW_erw,IF({r("alter", c)}>=14,p_WW_14,IF({r("alter", c)}>=6,p_WW_6,p_WW_0))),2),0),0)')
    b.x("kdu_m", "Anerkannte Bruttokaltmiete", f'IF(OR({ex("voll")}="ja",{ex("ang_miete")}=""),{ex("miete")}+0,MIN({ex("miete")}+0,{ex("ang_miete")}*IF({ex("karenz")}="ja",p_KdU_Deckel,1)))', "§ 22 Abs. 1 SGB II; ohne Angemessenheitswert volle Anerkennung mit Prüfhinweis")
    b.x("kdu_h", "Anerkannte Heizkosten", f'IF({ex("ang_heiz")}="",{ex("heiz")}+0,MIN({ex("heiz")}+0,{ex("ang_heiz")}+0))')
    b.p("kdu", "Unterkunft und Heizung (Kopfteil)", lambda c: f'IF({r("bg", c)}=1,ROUND(({rx("kdu_m")}+{rx("kdu_h")})/MAX(1,{rx("koepfe")}),2),0)')
    b.p("bed", "Gesamtbedarf", lambda c: f'{r("rb", c)}+{r("mb1", c)}+{r("mb2", c)}+{r("kdu", c)}')
    b.g("Erwerbseinkommen")
    b.p("eb", "Brutto", lambda c: f'IF({r("bg", c)}=1,{e("lohn_b", c)}+{e("mini", c)}+{e("gew_b", c)},0)')
    b.p("en", "Netto", lambda c: f'IF({r("bg", c)}=1,{e("lohn_n", c)}+{e("mini", c)}+{e("gew_n", c)},0)')
    b.p("vers", "Pauschale, Kfz-Haftpflicht, Versicherungen", lambda c: f'IF({r("bg", c)}=1,IF({r("alter", c)}>=18,p_VersPausch,0)+{e("a_kfz", c)}+{e("a_vers", c)},0)', "§ 11b Abs. 1 SGB II, § 6 Bürgergeld-V")
    b.p("ist2b", "Unter 25 in Schule/Ausbildung", lambda c: f'IF(AND({e("u25", c)}="ja",{r("alter", c)}<25),1,0)', nf=INT)
    b.p("ga", "Grundabsetzbetrag oder höhere Aufwendungen", lambda c: f'MIN({r("eb", c)},MAX(IF({r("ist2b", c)}=1,p_Minijob,p_Grundabsetz),IF({r("eb", c)}>p_NachweisAb,{r("vers", c)}+{e("a_wk", c)},0)))', "§ 11b Abs. 2, 2b SGB II")
    b.p("fb", "Erwerbstätigenfreibetrag", lambda c: f'ROUND(IF({r("ist2b", c)}=1,0,p_FB_S1*MAX(0,MIN({r("eb", c)},p_FB_G1)-p_Grundabsetz))+p_FB_S2*MAX(0,MIN({r("eb", c)},p_FB_G2)-IF({r("ist2b", c)}=1,p_FB_2b_ab,p_FB_G1))+p_FB_S3*MAX(0,MIN({r("eb", c)},IF({rs("mj")}>0,p_FB_G3K,p_FB_G3))-p_FB_G2),2)', "§ 11b Abs. 3 SGB II")
    b.p("ea", "Anrechenbares Erwerbseinkommen", lambda c: f'MAX(0,{r("en", c)}-{r("ga", c)}-{r("fb", c)}-{e("a_uh", c)})', "Titulierter Unterhalt zuerst hier abgesetzt")
    b.g("Übriges Einkommen (ohne Kindergeld und Unterhaltsvorschuss)")
    b.p("gr", "Freibetrag bei Grundrentenzeiten", lambda c: f'IF({e("w_gr", c)}="ja",MIN({e("rente_b", c)}+0,p_RB1/2,p_GR_Sockel+p_GR_Satz*MAX(0,{e("rente_b", c)}-p_GR_Sockel)),0)', "§ 17a WoGG; § 11b Abs. 2a SGB II")
    b.p("so", "Übriges Einkommen", lambda c: f'IF({r("bg", c)}=1,MAX(0,{arten(c, "B")}-{r("gr", c)}-MAX(0,{e("a_uh", c)}-MAX(0,{r("en", c)}-{r("ga", c)}-{r("fb", c)}))),0)')
    b.p("ab", "Absetzung vom übrigen Einkommen möglich bis", lambda c: f'IF({r("eb", c)}>0,0,{r("vers", c)})', "Bei Erwerbseinkommen im Grundabsetzbetrag enthalten")
    b.p("kg", "Kindergeld", lambda c: f'IF(AND({r("kind", c)}=1,{e("keinkg", c)}<>"ja"),p_KG,0)')
    b.p("br", "Bruttoeinkommen für Mindesteinkommensgrenzen", lambda c: f'{r("eb", c)}+{arten(c, "D")}', "UVG § 1 Abs. 1a, BKGG § 6a Abs. 1 Nr. 2")
    b.g("Vermögen")
    b.p("vfb", "Freibetrag SGB II", lambda c: f'IF({r("bg", c)}=1,IF({r("alter", c)}<30,p_V_u30,IF({r("alter", c)}<40,p_V_30,IF({r("alter", c)}<50,p_V_40,p_V_50))),0)', "§ 12 Abs. 2 SGB II; nicht ausgeschöpfte Beträge übertragbar")
    b.x("v_bg", "Vermögen der Bedarfsgemeinschaft", f'SUMPRODUCT({rz("bg")},{ez("verm")})')
    b.x("v_ok", "Vermögen steht SGB II nicht entgegen (1 = ja)", f'IF({rx("v_bg")}<={rs("vfb")},1,0)', nf=INT)

    # --- UVG
    b = Blatt("UVG", "Unterhaltsvorschuss", "Zwei Werte: Weg A mit SGB II-Bezug des Kindes, Weg B ohne. Der Unterschied betrifft nur Kinder ab 12 Jahren.")
    b.z = 5; b.g("Anspruch je Kind")
    b.p("u_gr", "Grundvoraussetzungen erfüllt", lambda c: f'IF(AND({r("mj", c)}=1,{e("uvg", c)}="ja",{ex("verh")}<>"ja"),1,0)', "§ 1 Abs. 1 UVG", nf=INT)
    b.p("u_satz", "Satz: Mindestunterhalt abzüglich Kindergeld", lambda c: f'IF({r("u_gr", c)}=1,IF({r("alter", c)}<6,p_MU_0,IF({r("alter", c)}<12,p_MU_6,p_MU_12))-p_KG,0)', "§ 2 Abs. 1 und 2 UVG")
    b.p("u_min", "Unterhalt und Waisenbezüge", lambda c: f'IF({r("u_gr", c)}=1,{e("uh_kind", c)}+{e("waise", c)},0)', "§ 2 Abs. 3 UVG")
    b.p("u_eig", "Eigenes Einkommen ohne Schulbesuch", lambda c: f'IF(AND({r("u_gr", c)}=1,{e("keineschule", c)}="ja"),p_UVG_Quote*MAX(0,{r("en", c)}-p_UVG_WK-p_UVG_AB),0)', "§ 2 Abs. 4 UVG")
    b.p("uB", "Unterhaltsvorschuss Weg B (ohne SGB II)", lambda c: f'IF({r("u_satz", c)}-{r("u_min", c)}-{r("u_eig", c)}<5,0,ROUNDUP({r("u_satz", c)}-{r("u_min", c)}-{r("u_eig", c)},0))', "Aufgerundet auf volle Euro; unter 5 € keine Zahlung")
    b.x("u_mind", "Mindesteinkommen des Elternteils erreicht (1 = ja)", f'IF({r("br", "$D")}>=p_UVG_Mind,1,0)', "Bruttoeinkommen ohne Kindergeld", nf=INT)
    b.p("u_verm", "Hilfebedürftigkeit des Kindes wird vermieden", lambda c: f'IF(AND({r("uB", c)}>0,{r("ea", c)}+MAX(0,{r("so", c)}+{r("kg", c)}+{r("uB", c)}-{r("ab", c)})>={r("bed", c)}),1,0)', nf=INT)
    b.p("uA", "Unterhaltsvorschuss Weg A (mit SGB II)", lambda c: f'IF(OR({r("alter", c)}<12,{rx("u_mind")}=1,{r("u_verm", c)}=1),{r("uB", c)},0)', "§ 1 Abs. 1a UVG")

    # --- WoGG
    b = Blatt("WoGG", "Wohngeld", "Monatliche Berechnung. Jahreseinkommen nach § 14 WoGG vereinfacht als Monatswert mal zwölf.")
    b.z = 5; b.g("Einkommen je Haushaltsmitglied")
    b.p("w_m", "Zu berücksichtigendes Haushaltsmitglied", lambda c: f'IF(AND({r("da", c)}=1,{e("keinwg", c)}<>"ja"),1,0)', "§§ 5 bis 8 WoGG", nf=INT)
    b.p("w_lohn", "Arbeitslohn abzüglich Werbungskosten", lambda c: f'{r("w_m", c)}*MAX(0,{e("lohn_b", c)}-IF({e("lohn_b", c)}>0,MAX(p_WG_WK,{e("w_wk", c)}),0))')
    b.p("w_so", "Weitere Einnahmen", lambda c: f'{r("w_m", c)}*({e("mini", c)}+{e("gew_b", c)}+{arten(c, "C")}-MIN({e("rente_b", c)}+0,p_WG_WKR))', "Minijob ohne Werbungskostenabzug")
    b.p("w_uvg", "Unterhaltsvorschuss", lambda c: f'{r("w_m", c)}*{r("uB", c)}', "zählt als Einkommen, § 14 Abs. 2 WoGG")
    b.p("w_ab", "Abzugssatz", lambda c: f'p_WG_Abzug*(({e("w_st", c)}="ja")+({e("w_kv", c)}="ja")+({e("w_rv", c)}="ja"))', "§ 16 WoGG", summe=False, nf="0%")
    b.p("w_ek", "Einkommen nach Abzug", lambda c: f'({r("w_lohn", c)}+{r("w_so", c)}+{r("w_uvg", c)})*(1-{r("w_ab", c)})')
    b.x("w_allein", "Wohnt nur mit Kindern zusammen (1 = ja)", f'IF(AND({rx("ae")}=1,{rs("da")}=1+COUNTIF({ez("rolle")},"Kind"),{ex("weitere")}=0),1,0)', nf=INT)
    b.p("w_fb", "Frei- und Unterhaltsabzüge", lambda c: f'{r("w_m", c)}*(IF({e("w_beh", c)}="ja",p_WG_FB_beh,0)+IF({e("rolle", c)}="Antragsteller/in",{rx("w_allein")}*p_WG_FB_AE,0)+IF({r("kind", c)}=1,MIN(p_WG_FB_Kind,{r("eb", c)}),0)+{r("gr", c)}+{e("w_uh", c)})', "§§ 17, 17a, 18 WoGG")
    b.g("Wohngeldformel")
    b.x("w_n", "Zahl der Haushaltsmitglieder", rs("w_m"), nf=INT); n = rx("w_n")
    b.x("w_Y0", "Gesamteinkommen", f'MAX(0,{rs("w_ek")}-{rs("w_fb")})', "§ 13 WoGG")
    b.x("w_Y", "Y mit Mindestwert", f'IF({n}=0,0,MAX({rx("w_Y0")},INDEX(Tabellen!$F${FZ}:$F${FZ + 7},{n})))', "Anlage 3 WoGG")
    b.x("w_miete", "Miete (Anteil der Haushaltsmitglieder)", f'{ex("miete")}*{n}/MAX(1,{rx("koepfe")})', "§ 11 WoGG")
    tab = lambda z: f'INDEX(Tabellen!$B${z}:$F${z},MIN(5,{n}))+MAX(0,{n}-5)*Tabellen!$G${z}'
    b.x("w_hb", "Höchstbetrag", f'IF(OR({n}=0,{ex("mst")}=""),0,INDEX(Tabellen!$B${MZ}:$H${MZ + 4},MIN(5,{n}),{ex("mst")})+MAX(0,{n}-5)*INDEX(Tabellen!$B${MZ + 5}:$H${MZ + 5},{ex("mst")}))', "§ 12 Abs. 1 WoGG")
    b.x("w_kl", "Klimakomponente", f'IF({n}=0,0,{tab(KZ)})', "ab 2027 Teil des Höchstbetrags")
    b.x("w_he", "Heizkostenentlastung", f'IF({n}=0,0,{tab(HZ)})')
    b.x("w_M", "M: zu berücksichtigende Miete", f'IF(OR({n}=0,{ex("mst")}="",{ex("miete")}=0),0,MAX(MIN({rx("w_miete")},{rx("w_hb")}+{rx("w_kl")})+{rx("w_he")},INDEX(Tabellen!$E${FZ}:$E${FZ + 7},{n})))')
    ab = lambda sp: f'INDEX(Tabellen!${sp}${FZ}:${sp}${FZ + 7},{n})'
    b.x("w_roh", "Rechenwert 1,15 × (M − (a + b·M + c·Y) · Y)", f'IF({rx("w_M")}=0,0,p_WG_Faktor*({rx("w_M")}-({ab("B")}+{ab("C")}*{rx("w_M")}+{ab("D")}*{rx("w_Y")})*{rx("w_Y")}))', "§ 19 Abs. 1 WoGG")
    b.x("w_vfb", "Vermögensgrenze", f'IF({n}=0,0,MIN(p_V_WGmax,p_V_WG1+({n}-1)*p_V_WG2))', "§ 21 WoGG")
    b.x("w_vok", "Vermögen steht nicht entgegen (1 = ja)", f'IF(SUMPRODUCT({rz("w_m")},{ez("verm")})<={rx("w_vfb")},1,0)', nf=INT)
    b.x("wg", "Wohngeld (rechnerisch)", f'IF(OR({rx("w_vok")}=0,ROUND({rx("w_roh")},0)<p_WG_Min),0,ROUND({rx("w_roh")},0))', "Kaufmännisch auf volle Euro gerundet; Mindestbetrag beachten", bold=True)

    # --- KiZ
    b = Blatt("KiZ", "Kinderzuschlag", "Rechnerischer Betrag vor der Frage, ob Hilfebedürftigkeit vermieden wird (siehe Blatt SGB_II).")
    b.z = 5; b.g("Kinder")
    b.p("k_k", "Kind mit Kindergeldbezug", lambda c: f'IF(AND({r("kind", c)}=1,{r("kg", c)}>0),1,0)', "§ 6a Abs. 1 Nr. 1 BKGG", nf=INT)
    b.p("k_ek", "Einkommen des Kindes", lambda c: f'{r("k_k", c)}*({r("ea", c)}+MAX(0,{r("so", c)}+{r("uB", c)}-{r("ab", c)}))', "ohne Kindergeld und Wohngeld, mit UVG und Unterhalt")
    b.p("k_b", "Kinderzuschlag nach Kindeseinkommen", lambda c: f'{r("k_k", c)}*MAX(0,p_KiZ_max-p_KiZ_Kind*{r("k_ek", c)})', "§ 6a Abs. 3 BKGG")
    b.g("Eltern")
    b.x("k_br", "Bruttoeinkommen der Eltern", f'SUMPRODUCT({rz("elt")},{rz("br")})')
    b.x("k_mind", "Mindesteinkommen erreicht (1 = ja)", f'IF({rx("k_br")}>=IF({rx("paar")}=1,p_KiZ_MinP,p_KiZ_MinA),1,0)', "§ 6a Abs. 1 Nr. 2 BKGG", nf=INT)
    b.x("k_ant", "Wohnanteil der Eltern", f'IF({rx("paar")}=1,p_EM_P,p_EM_A)/(IF({rx("paar")}=1,p_EM_P,p_EM_A)+{rs("k_k")}*p_EM_K)', "§ 6a Abs. 5 S. 3 BKGG", nf="0.00%")
    b.x("k_bed", "Gesamtbedarf der Eltern", f'SUMPRODUCT({rz("elt")},{rz("rb")}+{rz("mb1")}+{rz("mb2")})+ROUND({rs("kdu")}*{rx("k_ant")},2)', "§ 6a Abs. 5 BKGG")
    b.x("k_so", "Übriges Einkommen der Eltern", f'SUMPRODUCT({rz("elt")}*({rz("so")}>{rz("ab")})*({rz("so")}-{rz("ab")}))')
    b.x("k_elt", "Anrechenbares Einkommen der Eltern gesamt", f'SUMPRODUCT({rz("elt")},{rz("ea")})+{rx("k_so")}')
    b.x("k_ueb", "Überschreitung des Bedarfs", f'MAX(0,{rx("k_elt")}-{rx("k_bed")})')
    b.x("k_uebs", "davon durch übriges Einkommen", f'MAX(0,{rx("k_so")}-{rx("k_bed")})', "voll anzurechnen, § 6a Abs. 6 BKGG")
    b.x("k_mdg", "Minderung durch Elterneinkommen", f'p_KiZ_Elt*({rx("k_ueb")}-{rx("k_uebs")})+{rx("k_uebs")}')
    b.x("k_v", "Minderung durch Vermögen", f'MAX(0,{rx("v_bg")}-p_V_KiZ1-p_V_KiZ2*MAX(0,{rs("bg")}-1))', "nur Vermögen über den Freibeträgen")
    b.x("kiz", "Kinderzuschlag (rechnerisch)", f'IF(AND({rx("k_mind")}=1,{rs("k_k")}>0),ROUND(MAX(0,{rs("k_b")}-{rx("k_mdg")}-{rx("k_v")}),0),0)', "gerundet auf volle Euro", bold=True)

    # --- SGB II
    b = Blatt("SGB_II", "Grundsicherungsgeld (SGB II) und Vorrangprüfung", "Weg A: SGB II mit UVG.  Weg B: Wohngeld, Kinderzuschlag und UVG ohne SGB II.")
    b.z = 5
    for x, u in (("A", "uA"), ("B", "uB")):
        b.g(f"Weg {x}: Bedarf und Einkommen je Person")
        b.p(f"s_k{x}", "Einkommen des Kindes", lambda c: f'{r("kind", c)}*({r("ea", c)}+MAX(0,{r("so", c)}+{r("kg", c)}+{r(u, c)}-{r("ab", c)}))', "einschließlich Kindergeld und UVG")
        b.p(f"s_u{x}", "Kindergeldüberhang zum Elternteil", lambda c: f'{r("kind", c)}*MIN({r("kg", c)},MAX(0,{r(f"s_k{x}", c)}-{r("bed", c)}))', "§ 11 Abs. 1 S. 5 SGB II")
        b.p(f"s_o{x}", "Ungedeckter Bedarf des Kindes", lambda c: f'{r("kind", c)}*MAX(0,{r("bed", c)}-{r(f"s_k{x}", c)})', "0 = Kind nicht Teil der Bedarfsgemeinschaft")
        b.p(f"s_e{x}", "Einkommen der Eltern", lambda c: f'{r("elt", c)}*({r("ea", c)}+MAX(0,{r("so", c)}+IF({e("rolle", c)}="Antragsteller/in",{rs(f"s_u{x}")},0)-{r("ab", c)}))')
        b.x(f"s_l{x}", "Ungedeckter Gesamtbedarf (negativ = Überschuss)", f'ROUND(SUMPRODUCT({rz("elt")},{rz("bed")})-{rs(f"s_e{x}")}+{rs(f"s_o{x}")},2)')
    b.g("Vorrangprüfung")
    b.x("s_grund", "Erwerbsfähige Person vorhanden, Vermögen in Ordnung (1 = ja)", f'IF(AND({rs("erw")}>0,{rx("v_ok")}=1),1,0)', "§§ 7, 9, 12 SGB II", nf=INT)
    b.x("s_nach", "Verbleibende Lücke nach Wohngeld und Kinderzuschlag", f'MAX(0,{rx("s_lB")}-{rx("wg")}-{rx("kiz")})')
    b.x("s_verm", "Weg B vermeidet Hilfebedürftigkeit (1 = ja)", f'IF({rx("s_nach")}<=0,1,0)', "§ 12a SGB II, § 8 WoGG", nf=INT)
    b.x("s_erw", "Erweiterter Zugang zum Kinderzuschlag möglich (1 = ja)", f'IF(AND({rx("s_verm")}=0,{rx("kiz")}>0,{rx("s_nach")}<=p_KiZ_Luecke,SUMPRODUCT({rz("elt")},{rz("ga")}+{rz("fb")})>=100),1,0)', "§ 6a Abs. 1a BKGG", nf=INT)
    b.x("s_weg", "Maßgeblicher Weg", f'IF({rs("bg")}=0,"-",IF(OR({rx("s_grund")}=0,{rx("s_verm")}=1),"B","A"))', nf="@", bold=True)
    b.g("Leistungen je Weg")
    b.x("s_sgb", "Weg A: Grundsicherungsgeld", f'IF(AND({rx("s_grund")}=1,{rx("s_lA")}>0),{rx("s_lA")},0)')
    b.x("s_sof", "Weg A: Sofortzuschlag", f'IF({rx("s_sgb")}>0,p_Sofort*SUMPRODUCT({rz("kind")}*({rz("s_oA")}>0)),0)', "§ 72 SGB II; nur Kinder mit ungedecktem Bedarf")
    b.x("s_sumA", "Weg A: Summe mit Kindergeld und UVG", f'{rx("s_sgb")}+{rx("s_sof")}+{rs("uA")}+{rs("kg")}', bold=True)
    b.x("s_kizB", "Weg B: Kinderzuschlag", f'IF(OR({rx("s_verm")}=1,{rx("s_erw")}=1,{rx("s_grund")}=0),{rx("kiz")},0)')
    b.x("s_sumB", "Weg B: Summe mit Kindergeld und UVG", f'{rx("wg")}+{rx("s_kizB")}+{rs("uB")}+{rs("kg")}', bold=True)

    # ---------------------------------------------------------- Ergebnis
    w = S["Ergebnis"]
    w.set_column("A:A", 1.5); w.set_column("B:B", 54); w.set_column("C:E", 19); w.set_column("F:F", 62)
    w.set_row(0, 26); w.write("B1", "Ergebnis", titel)
    F("Ergebnis", "B2", '="Aktenzeichen: "&IF(in_Aktenzeichen="","ohne",in_Aktenzeichen)', unter)
    w.write("C2", "Monat", f(font_color=GRAU, align="right")); F("Ergebnis", "D2", "=in_Monat", f(num_format="mm/yyyy", align="left", font_color=GRAU))
    gross = f(bold=1, font_size=12, bg_color="#E2EFDA", text_wrap=1, border=1, border_color=LINIE)
    w.set_row(3, 48); w.merge_range("B4:F4", "", gross)
    F("Ergebnis", "B4", f'=IF({rs("bg")}=0,"Bitte Personen eingeben.",IF(SUMPRODUCT(({ez("rolle")}<>"")*({ez("geb")}=""))>0,"Bitte alle Geburtsdaten eingeben.",IF({rx("s_grund")}=0,"SGB II ausgeschlossen (keine erwerbsfähige Person oder Vermögen über dem Freibetrag). Maßgeblich sind die übrigen Leistungen.",IF({rx("s_verm")}=1,IF({rx("s_lA")}<=0,"Kein ungedeckter Bedarf nach SGB II. Wohngeld und Kinderzuschlag können zusätzlich beansprucht werden.","Vorrang: Wohngeld und/oder Kinderzuschlag beseitigen die Hilfebedürftigkeit. Kein Anspruch nach SGB II (§ 12a SGB II)."),IF({rx("s_erw")}=1,"Grundsicherungsgeld (SGB II). Wahlrecht: Kinderzuschlag im erweiterten Zugang möglich, Lücke höchstens 100 €.","Grundsicherungsgeld (SGB II). Wohngeld und Kinderzuschlag beseitigen die Hilfebedürftigkeit nicht.")))))', gross)
    wb.define_name("e_Text", "=Ergebnis!$B$4")
    for c, t in zip("BCDEF", ["Leistung (€ im Monat)", "Weg A: mit SGB II", "Weg B: ohne SGB II", "Maßgeblich", "Erläuterung"]):
        w.write(f"{c}6", t, headl if c in "BF" else head)
    weg = rx("s_weg")
    zeilen = [("Kindergeld", rs("kg"), rs("kg"), "Bei Kindern als Einkommen berücksichtigt", "e_KG"),
              ("Unterhaltsvorschuss", rs("uA"), rs("uB"), "Vorrangig; Einkommen des Kindes bei allen anderen Leistungen", "e_UVG"),
              ("Wohngeld", "0", rx("wg"), "Bei SGB II-Bezug ausgeschlossen (§ 7 WoGG)", "e_WG"),
              ("Kinderzuschlag", "0", rx("s_kizB"), "Nur, wenn Hilfebedürftigkeit vermieden wird oder erweiterter Zugang besteht", "e_KiZ"),
              ("Grundsicherungsgeld (SGB II) mit Sofortzuschlag", f'{rx("s_sgb")}+{rx("s_sof")}', "0", "Nachrangig; Regelbedarf, Mehrbedarfe, Unterkunft und Heizung", "e_SGB")]
    for i, (l, a, bb, h, nm) in enumerate(zeilen):
        z = 7 + i
        w.write(f"B{z}", l, lab); F("Ergebnis", f"C{z}", "=" + a, eur); F("Ergebnis", f"D{z}", "=" + bb, eur)
        F("Ergebnis", f"E{z}", f'=IF({weg}="A",C{z},IF({weg}="B",D{z},0))', f(num_format=EUR, bold=1, bg_color="#E2EFDA")); w.write(f"F{z}", h, hint)
        wb.define_name(nm, f"=Ergebnis!$E${z}")
    w.write("B12", "Summe", f(bold=1, top=1))
    for c in "CDE":
        F("Ergebnis", f"{c}12", f"=SUM({c}7:{c}11)", eurb if c != "E" else f(num_format=EUR, bold=1, top=1, bg_color="#E2EFDA"))
    F("Ergebnis", "F12", '="Unterschied Weg B zu Weg A: "&FIXED(D12-C12,2)&" €"', f(font_color=GRAU, top=1))
    wb.define_name("e_Sum", "=Ergebnis!$E$12")
    w.write("B14", "Vorrangprüfung im Überblick", f(bold=1, font_color=BLAU))
    for i, (l, q) in enumerate([("Gesamtbedarf nach SGB II", rs("bed")), ("Ungedeckter Bedarf nach Einkommen, Kindergeld und UVG", f'MAX(0,{rx("s_lB")})'),
                                ("Wohngeld (rechnerisch)", rx("wg")), ("Kinderzuschlag (rechnerisch)", rx("kiz")), ("Verbleibende Lücke", rx("s_nach"))]):
        w.write(f"B{15 + i}", l, lab); F("Ergebnis", f"C{15 + i}", "=" + q, eur if i < 4 else eurb)
    w.write("B21", "Prüfhinweise", f(bold=1, font_color=BLAU))
    hin = [
        (f'OR(in_Monat="",in_Monat<Parameter!$C$4)', "Berechnungsmonat fehlt oder liegt vor dem ersten hinterlegten Rechtsstand."),
        (f'SUMPRODUCT(({ez("rolle")}<>"")*({ez("geb")}=""))>0', "Geburtsdatum fehlt: Alter und Regelbedarf sind nicht verlässlich."),
        (f'SUMPRODUCT(({ez("rolle")}="")*(({ez("name")}<>"")+({ez("geb")}<>"")>0))>0', "Rolle fehlt: Die Person wird nicht mitgerechnet."),
        (f'OR(COUNTIF({ez("rolle")},"Antragsteller/in")<>1,{ex("rolle")}<>"Antragsteller/in",COUNTIF({ez("rolle")},"Partner/in")>1)', "Genau eine antragstellende Person (Person 1) und höchstens eine Partnerin oder ein Partner sind vorgesehen."),
        (f'SUMPRODUCT(({ez("lohn_n")}>{ez("lohn_b")})+({ez("gew_n")}>{ez("gew_b")})+({ez("rente_n")}>{ez("rente_b")}))>0', "Netto ist höher als Brutto, oder ein Bruttowert fehlt."),
        (f'SUMPRODUCT((({ez("lohn_b")}>0)*({ez("lohn_n")}=0))+(({ez("gew_b")}>0)*({ez("gew_n")}=0))+(({ez("rente_b")}>0)*({ez("rente_n")}=0)))>0', "Brutto ist erfasst, aber der Netto- oder Zahlbetrag fehlt."),
        (f'SUMPRODUCT(({ez("lohn_b")}>p_Minijob)*({ez("w_kv")}<>"ja"))>0', "Versicherungspflichtiger Lohn ohne Angabe der Wohngeld-Abzüge (Steuer, KV/PV, RV)."),
        (f'AND({ex("miete")}>0,{ex("mst")}="")', "Mietenstufe fehlt: Wohngeld kann nicht berechnet werden."),
        (f'AND({ex("miete")}>0,{ex("ang_miete")}="",{ex("voll")}<>"ja")', "Örtliche Angemessenheitsgrenze fehlt: Die Miete wird in voller Höhe anerkannt."),
        (f'{rx("kdu_m")}<{ex("miete")}', "Die Miete wird nicht in voller Höhe anerkannt. Kostensenkungsverfahren und Ausnahmen (§ 22 Abs. 1 SGB II) prüfen."),
        (f'SUMPRODUCT({rz("mj")}*({rz("u_gr")}=0)*({ez("uh_kind")}=0))*{rx("ae")}*({ex("verh")}<>"ja")>0', "Alleinerziehend, Kind ohne Unterhalt und ohne UVG-Prüfung: Anspruch nach dem UVG klären."),
        (f'{rs("uA")}<{rs("uB")}', "Kind ab 12: Unterhaltsvorschuss besteht hier nur ohne SGB II-Bezug (Mindesteinkommen nicht erreicht)."),
        (f'AND({weg}="A",SUMPRODUCT({rz("kind")}*({rz("s_oA")}=0))>0)', "Mindestens ein Kind deckt seinen Bedarf selbst und gehört nicht zur Bedarfsgemeinschaft. Kinderwohngeld prüfen."),
        (f'AND({weg}="A",SUMPRODUCT({rz("kind")}*({rz("s_oA")}>0)*({rz("s_oA")}<={rx("wg")}/MAX(1,{rx("w_n")})))>0)', "Mindestens ein Kind könnte seinen Bedarf mit anteiligem Wohngeld decken. Kinderwohngeld prüfen."),
        (f'AND({rx("s_verm")}=1,{rx("s_lA")}>0)', "Vorrang gilt nur, wenn Hilfebedürftigkeit für mindestens drei zusammenhängende Monate entfällt (§ 12a SGB II)."),
        (f'{rx("v_ok")}=0', "Vermögen über dem Freibetrag nach § 12 SGB II."),
        (f'COUNTIF({ez("u25")},"ja")+{rs("ist2b")}>0', "Schule, Ausbildung oder Studium: Leistungsausschlüsse nach § 7 Abs. 5 SGB II und § 20 WoGG prüfen."),
        (f'in_Monat>=DATE(2027,1,1)', "Rechtsstand 2027: Kinderzuschlag, Kindergeld und Wohnanteile sind vorläufig (Blatt Parameter)."),
    ]
    rot = f(text_wrap=1, font_color="#C00000")
    w.set_column("G:G", 3); w.set_column("H:H", 8); w.set_column("I:I", 100)
    w.write("H20", "Prüfregeln (Hilfsbereich, wird nicht gedruckt)", unter); w.write("H21", "Nr.", headl); w.write("I21", "Hinweis", headl)
    for i, (bed, t) in enumerate(hin):    # H: laufende Nummer der ausgelösten Regel, B: lückenlose Anzeige
        z = 22 + i
        F("Ergebnis", f"H{z}", f'=IF({bed},MAX(H$21:H{z - 1})+1,"")', hint); w.write(f"I{z}", t, hint)
        w.merge_range(f"B{z}:F{z}", "", rot)
        F("Ergebnis", f"B{z}", f'=IFERROR("• "&INDEX($I$22:$I${21 + len(hin)},MATCH({i + 1},$H$22:$H${21 + len(hin)},0)),"")', rot)
    z = 22 + len(hin)
    w.write(f"B{z + 1}", "Orientierungsberechnung ohne Gewähr. Sie ersetzt weder die Fachverfahren noch die Prüfung des Einzelfalls.", unter)
    w.write("E2", "Zahl der Hinweise", f(font_color=GRAU, align="right")); F("Ergebnis", "F2", f'=MAX($H$22:$H${21 + len(hin)})', f(font_color=GRAU, align="left"))
    wb.define_name("e_Hinweise", "=Ergebnis!$F$2"); wb.define_name("nav_Ergebnis", "=Ergebnis!$B$4")
    w.print_area(0, 0, z, 5); w.fit_to_pages(1, 1)

    # ---------------------------------------------------------- Start
    w = S["Start"]
    w.set_column("A:A", 2); w.set_column("B:B", 24); w.set_column("C:C", 100)
    w.set_row(0, 30); w.write("B1", "Leistungsrechner SGB II, UVG, Wohngeld, Kinderzuschlag", titel)
    w.write("B2", "Konzeptfassung 0.1, Stand 23.12.2026. Für Beschäftigte der Sozialverwaltung. Orientierungsberechnung ohne Gewähr.", unter)
    if makros:
        w.insert_button("B4", {"macro": "GeheZuPersonen", "caption": "Zur Eingabe", "width": 150, "height": 32}); w.set_row(3, 30)
        w.write("C4", "     Der enthaltene Fall ist frei erfunden. „Neuer Fall“ im Blatt Eingabe leert alle Felder.", lab)
    else:
        w.write_url("B4", "internal:nav_Personen", f(font_color=BLAU, underline=1, bold=1), "Zur Eingabe")
        w.write("C4", "Der enthaltene Fall ist frei erfunden. Bitte überschreiben. Fassung ohne Makros.", lab)
    w.write("B6", "So geht es", sub); w.write("C6", "", sub)
    for i, (a, t) in enumerate([("1. Eingabe", "Alle Angaben auf einem Blatt, Personen als Spalten. Nur gelbe Felder ausfüllen; leer bedeutet nein oder 0. Tab springt zum nächsten Feld."),
                                ("2. Ergebnis", "Vergleicht den Weg mit SGB II und den Weg ohne SGB II, nennt den maßgeblichen Weg und Prüfhinweise."),
                                ("3. Rechenblätter", "Zeigen jeden Rechenschritt mit Rechtsgrundlage. Hier sind keine Eingaben nötig.")]):
        w.write(f"B{7 + i}", a, f(bold=1, valign="top")); w.write(f"C{7 + i}", t, wrap); w.set_row(6 + i, 28)
    w.write("B11", "Blätter", sub); w.write("C11", "", sub)
    for i, (a, t) in enumerate([("Eingabe", "Falldaten, Personen, Unterkunft, Einkommen, Abzüge und Vermögen"), ("Ergebnis", "Leistungsvergleich und Prüfhinweise, druckbar"),
                                ("Bedarf_Einkommen", "Gemeinsame Grundlage: Bedarf, Einkommensbereinigung, Vermögen nach SGB II"), ("UVG", "Unterhaltsvorschuss je Kind"),
                                ("WoGG", "Wohngeld für den Haushalt"), ("KiZ", "Kinderzuschlag"), ("SGB_II", "Grundsicherungsgeld und Vorrangprüfung"),
                                ("Parameter", "Alle Beträge und Sätze mit Gültigkeitsdatum, Fundstelle und Status"), ("Tabellen", "Wohngeldtabellen und Anrechnung der Einkommensarten"),
                                ("Konzept", "Aufbau, Rechenlogik, Vereinfachungen und Ausbauschritte")]):
        w.write_url(f"B{12 + i}", f"internal:'{a}'!A1", f(font_color=BLAU, underline=1), a); w.write(f"C{12 + i}", t, lab)
    w.write("B23", "Blattschutz ohne Kennwort: Überprüfen > Blattschutz aufheben.", unter)

    # ---------------------------------------------------------- Konzept
    w = S["Konzept"]; w.set_column("A:A", 2); w.set_column("B:B", 34); w.set_column("C:C", 112)
    w.write("B1", "Grundkonzept", titel)
    K = [
        ("Aufbau",),
        ("Drei Schichten", "Eingabe (ein Blatt) > Rechenblätter je Leistung > Ergebnis. Rechtliche Werte stehen nur in Parameter und Tabellen, nie in Formeln."),
        ("Schnelle Eingabe", "Jede Angabe wird einmal erfasst und in allen Leistungen verwendet. Vier Kategorien, Personen als Spalten, sinnvolle Vorgaben bei leeren Feldern, laufendes Ergebnis im Kopf."),
        ("Steuerelemente", "Schaltflächen (Formularsteuerelemente) für Navigation, neuen Fall und PDF. Ja/Nein-Felder sind Zellen mit Auswahlliste statt Kontrollkästchen: Sie lassen sich ohne Maus ausfüllen und mit Tab erreichen."),
        ("Makros", "Reine Bedienhilfen. Alle Berechnungen sind Formeln und laufen auch dort, wo Makros gesperrt sind. Keine ActiveX-Elemente."),
        ("Rechenreihenfolge",),
        ("1. Kindergeld, UVG", "Unterhaltsvorschuss zuerst: Er ist Einkommen des Kindes bei Wohngeld, Kinderzuschlag und SGB II."),
        ("2. Wohngeld", "Unabhängig vom Kinderzuschlag, weil dieser im Wohngeld nicht als Einkommen zählt."),
        ("3. Kinderzuschlag", "Bedarf und Einkommen der Eltern nach SGB II-Regeln; Wohngeld bleibt außer Betracht."),
        ("4. Vorrangprüfung", "Decken Einkommen, Kindergeld, UVG, Wohngeld und Kinderzuschlag den gesamten SGB II-Bedarf? Dann Weg B, SGB II = 0. Sonst Weg A: SGB II mit UVG, ohne Wohngeld und Kinderzuschlag."),
        ("5. Erweiterter Zugang", "Fehlen höchstens 100 €, weist das Ergebnis auf das Wahlrecht nach § 6a Abs. 1a BKGG hin. Maßgeblich bleibt Weg A."),
        ("Vereinfachungen dieser Fassung",),
        ("Personen", "Bis zu 8 Personen, eine Bedarfsgemeinschaft. Minderjährige Partner, temporäre Bedarfsgemeinschaft und Leistungsausschlüsse (§ 7 SGB II, § 20 WoGG) sind nicht abgebildet."),
        ("Mischhaushalte", "Kinderwohngeld wird nur als Prüfhinweis ausgegeben. SGB II wird für die Bedarfsgemeinschaft insgesamt ausgewiesen, nicht je Person."),
        ("Zeitraum", "Betrachtet wird ein Monat. Durchschnittseinkommen (Kinderzuschlag: sechs Monate, Wohngeld: Jahresprognose) sind vorab zu bilden."),
        ("Unterkunft", "Ob der 1,5-fache Deckel auch nach der Karenzzeit bedeutsam ist, ist umstritten. Einmalige Kosten (Heizstoffe, Nachzahlungen) sind nicht abgebildet."),
        ("UVG im Wohngeld", "Das Wohngeld wird stets für den Weg ohne SGB II gerechnet und verwendet deshalb den UVG-Betrag von Weg B."),
        ("Bildung und Teilhabe", "Nicht enthalten. Befreiungen (Kita-Beiträge, Rundfunkbeitrag) können den Vergleich zwischen den Wegen verändern."),
        ("Vor dem Echtbetrieb zu klären",),
        ("Werte 2027", "Höchstbetrag Kinderzuschlag, Kindergeld (Erhöhung auf 267 € geplant) und Wohnanteile nach dem 16. Existenzminimumbericht einsetzen. Neue Regelbedarfe sind ab 01.04.2027 geplant: als dritte Spalte in Parameter anlegen."),
        ("Regeln mit Status prüfen", "Sofortzuschlag 2027, Mindesteinkommen im UVG (Anhebung geplant), Vermögensfreibeträge im Kinderzuschlag nach dem 01.07.2026, Beginn der 30-%-Stufe bei Auszubildenden unter 25."),
        ("Fachliche Abnahme", "Echte, anonymisierte Bescheide aus allen vier Leistungen nachrechnen und Abweichungen dokumentieren."),
        ("Ausbauschritte",),
        ("Stufe 1", "Verbindliche Parameter 2027, fachliche Abnahme, Mietenstufe nach Gemeinde und örtliche Angemessenheitswerte nach Haushaltsgröße als Auswahltabellen."),
        ("Stufe 2", "Kinderwohngeld und Mischhaushalte, Verteilung des SGB II-Anspruchs auf Personen, Kinder mit eigenem Einkommen im Detail."),
        ("Stufe 3", "Fälle speichern und laden, Vergleich mehrerer Monate, Anlage mit Rechenweg für die Akte. Vorher Datenschutz und Ablage klären."),
        ("Quellen (abgerufen 23.12.2026)",),
        ("Beträge und Formeln", "gettsim 1.4.0 (pypi.org/project/gettsim): Parameterdateien mit BGBl.-Fundstellen für Wohngeld, Regelbedarfe, Kinderzuschlag, Mindestunterhalt 2026"),
        ("Unterhaltsvorschuss 2027", "finanz.de/news/unterhaltsvorschuss-2027-hoehere-betraege-10997"),
        ("Regelbedarfe 2027", "haufe.de: Regelbedarfe bleiben bis Mitte 2028 unverändert; bmas.de: Neuermittlung der Regelbedarfe"),
        ("Wohngeld 2027", "Bundestags-Drucksache 21/9694, Bundesrats-Drucksache 738/26; wohngeld.org, buerger-geld.org"),
        ("SGB II-Reform", "BGBl. 2026 I Nr. 107 (13. SGB II-Änderungsgesetz); jobcenter-portal.de, praxis-akademie-sgbii.de"),
        ("Einschränkung", "gesetze-im-internet.de war bei der Erstellung technisch nicht erreichbar. Ausgewertet wurden Suchauszüge dieser Seiten, nicht die Volltexte; einzelne Regeln und Rundungen beruhen auf Fachwissen. Alle Werte vor Echtbetrieb am Gesetzestext abgleichen."),
    ]
    z = 3
    for k in K:
        if len(k) == 1:
            z += 1; w.write(f"B{z}", k[0], sub); w.write(f"C{z}", "", sub)
        else:
            w.write(f"B{z}", k[0], f(bold=1, valign="top", text_wrap=1)); w.write(f"C{z}", k[1], wrap); w.set_row(z - 1, 14 * (1 + len(k[1]) // 112))
        z += 1

    for n in namen:
        S[n].protect("", {"format_columns": True, "format_rows": True})
    if makros:
        tmp = Path(tempfile.mkdtemp()) / "vbaProject.bin"
        tmp.write_bytes(vba_project.build(code, {"modBedienung": (HIER / "Makros.bas").read_text(encoding="utf8")}))
        wb.add_vba_project(str(tmp)); wb.set_vba_name("ThisWorkbook")
        for n, c in zip(namen, code):
            S[n].set_vba_name(c)
    S["Start"].activate()
    wb.set_properties({"title": "Leistungsrechner SGB II, UVG, Wohngeld, Kinderzuschlag", "comments": "Konzeptfassung 0.1"})
    wb.close()
    return reg


def rechne(dateien):
    """Berechnet Dateien mit LibreOffice und liefert {Dateistamm: {(Blatt, Zelle): Wert}}"""
    ziel, roh = tempfile.mkdtemp(), Path(tempfile.mkdtemp())
    for d in dateien:                     # openpyxl entfernt die Platzhalterwerte und erzwingt so die Neuberechnung
        load_workbook(d).save(roh / Path(d).name)
    dateien = [roh / Path(d).name for d in dateien]
    subprocess.run(["soffice", "--headless", f"-env:UserInstallation=file://{tempfile.mkdtemp()}", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                    "--outdir", ziel, *map(str, dateien)], check=True, capture_output=True, timeout=600)
    erg = {}
    for d in dateien:
        wb = load_workbook(Path(ziel) / (Path(d).stem + ".xlsx"), data_only=True)
        erg[Path(d).stem] = {(s.title, c.coordinate): c.value for s in wb for row in s.iter_rows() for c in row if c.value is not None}
    return erg


def datum(v):
    return (v - dt.datetime(1899, 12, 30)).days if isinstance(v, dt.datetime) else v


if __name__ == "__main__":
    tmp = Path(tempfile.mkdtemp()) / "roh.xlsx"
    baue(tmp, makros=False)
    w = {k: datum(v) for k, v in rechne([tmp])["roh"].items()}
    alle = {}
    class Leer(dict):
        def get(s, k, d=None): return s[k] if k in s else ""
    w = Leer(w)
    baue(HIER.parent / "Leistungsrechner.xlsm", w, makros=True)
    baue(HIER.parent / "Leistungsrechner_ohne_Makros.xlsx", w, makros=False)
    fehler = {k: v for k, v in w.items() if isinstance(v, str) and v.startswith("#")}
    print("Formelfehler:", fehler or "keine")
    for z in range(4, 40):
        print([w.get(("Ergebnis", f"{c}{z}")) for c in "BCDE"]) if w.get(("Ergebnis", f"B{z}")) else None
