"""Create the two Excel templates for goal tables (German and English). Needs openpyxl.

Every sheet is one goal table. The limits are examples from ClearPlan_StockConstraints2024.xlsx; none is released.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

FOLDER = Path(__file__).resolve().parents[2] / "ClearPlan.Script" / "Distribution" / "ConstraintTemplates"
SOURCE = {"de": "Beispiel aus der Zusammenstellung 2024; vor Gebrauch lokal prüfen", "en": "Example from the 2024 compilation; review locally before use"}
LABELS = {
    "de": (["Zieltabelle", "Verschreibung", "Fraktionen", "CT-Protokoll", "Summenplan", "Freigegeben", "Quelle"],
           ["Struktur", "Ziel", "Grenze", "Toleriert bis", "Priorität", "Bemerkung"], "nein", "ja"),
    "en": (["Goal table", "Prescription", "Fractions", "CT protocol", "Plan sum", "Released", "Source"],
           ["Structure", "Goal", "Limit", "Tolerated", "Priority", "Comment"], "no", "yes"),
}
GUIDE = {
    "de": ("Anleitung", [
        ("So geht es", ["Jedes Blatt ist eine Zieltabelle. Für eine neue Tabelle ein Blatt kopieren und anpassen.",
                        "Danach in ClearPlan unter Einstellungen importieren. Unklare Zellen nennt ClearPlan mit Blatt und Zelle."]),
        ("Zuordnung zum Plan", ["In den Einstellungen wählt die Klinik, was entscheidet: Name der Verschreibung, Zahl der Fraktionen oder CT-Protokoll.",
                                "Name der Verschreibung und CT-Protokoll: mehrere Namen mit ; trennen. * steht für beliebigen Text, z. B. Prostata*.",
                                "CT-Protokoll: Beschreibung der CT-Serie in Eclipse.",
                                "Fraktionen: eine Zahl (5) oder ein Bereich (30-35).",
                                "Passt keine oder mehr als eine Tabelle, fragt ClearPlan nach."]),
        ("Freigabe", ["Die Beispiele sind nicht freigegeben. ClearPlan schlägt sie nur vor.",
                      "Nach der Prüfung in der Klinik „Freigegeben“ auf „ja“ setzen. Dann gilt die Tabelle ohne Rückfrage."]),
        ("Ziele", ["Struktur: Name in Eclipse. Weitere Schreibweisen mit ; anhängen, z. B. Rectum; Rektum.",
                   "Ziel: Dmax, Dmean, Dmin, D98%, D0.03cc, V20Gy oder CV20Gy (verschontes Volumen). Dosis immer in Gy.",
                   "Grenze: Zeichen, Zahl und Einheit, z. B. <= 20 % oder >= 57 Gy.",
                   "Toleriert bis: zweite Grenze. Dazwischen gilt das Ziel als „Minor“, darüber hinaus als „Major“. Leer: jede Verfehlung ist „Major“.",
                   "Priorität und Bemerkung sind freiwillig."]),
    ]),
    "en": ("Guide", [
        ("How it works", ["Every sheet is one goal table. To add a table, copy a sheet and change it.",
                          "Then import the workbook in the ClearPlan settings. ClearPlan names unclear cells with sheet and cell."]),
        ("Assignment to the plan", ["In the settings, the clinic chooses what decides: prescription name, number of fractions or CT protocol.",
                                    "Prescription name and CT protocol: separate several names with ; and use * for any text, such as Prostate*.",
                                    "CT protocol: description of the CT series in Eclipse.",
                                    "Fractions: one number (5) or a range (30-35).",
                                    "If no table or more than one table matches, ClearPlan asks."]),
        ("Release", ["The examples are not released. ClearPlan only suggests them.",
                     "After review in the clinic, set \"Released\" to \"yes\". The table then applies without asking."]),
        ("Goals", ["Structure: name in Eclipse. Add other spellings with ; such as Rectum; Rektum.",
                   "Goal: Dmax, Dmean, Dmin, D98%, D0.03cc, V20Gy or CV20Gy (spared volume). Dose always in Gy.",
                   "Limit: sign, number and unit, such as <= 20 % or >= 57 Gy.",
                   "Tolerated: second limit. In between, the goal counts as \"Minor\", beyond it as \"Major\". Empty: every miss is \"Major\".",
                   "Priority and comment are optional."]),
    ]),
}
TABLES = [
    ({"de": "Lunge SBRT 5 Fx", "en": "Lung SBRT 5 fx"}, {"de": "Lunge SBRT*; Lung SBRT*", "en": "Lung SBRT*"}, "5", "*4D*", [
        ("SpinalCanal; Spinalkanal", "Dmax", "<= 29 Gy", "30 Gy", "1"), ("Lung_L; Lunge li", "V20Gy", "<= 10 %", "15 %", "2"),
        ("Lung_R; Lunge re", "V20Gy", "<= 10 %", "15 %", "2"), ("Esophagus; Ösophagus", "D5cc", "<= 31.5 Gy", "32.5 Gy", "2"),
        ("Heart; Herz", "D15cc", "<= 31 Gy", "32 Gy", "2"), ("GreatVes", "D10cc", "<= 46 Gy", "47 Gy", "2"), ("Rib; Rippe", "D5cc", "<= 44 Gy", "45 Gy", "3")]),
    ({"de": "Prostata 20 Fx", "en": "Prostate 20 fx"}, {"de": "Prostata*; Prostate*", "en": "Prostate*"}, "20", {"de": "*Becken*; *Pelvis*", "en": "*Pelvis*"}, [
        ("Rectum; Rektum", "D20cc", "<= 61 Gy", "62 Gy", "1"), ("Rectum; Rektum", "D40cc", "<= 53 Gy", "54 Gy", "2"),
        ("Bladder; Harnblase", "D90cc", "<= 59 Gy", "60 Gy", "2"), ("Bladder; Harnblase", "D0.035cc", "<= 65 Gy", "66 Gy", "2"),
        ("PenileBulb", "D3cc", "<= 43 Gy", "44 Gy", "3")]),
    ({"de": "Kopf-Hals 30-35 Fx", "en": "Head and neck 30-35 fx"}, {"de": "HNO*; Kopf-Hals*", "en": "Head and neck*; HN*"}, "30-35", {"de": "*Hals*; *Neck*", "en": "*Neck*"}, [
        ("SpinalCanal; Spinalkanal", "Dmax", "<= 45 Gy", "50 Gy", "1"), ("Brainstem; Hirnstamm", "D0.035cc", "<= 53 Gy", "54 Gy", "1"),
        ("Larynx", "Dmean", "<= 49 Gy", "50 Gy", "2"), ("Pharynx", "Dmean", "<= 49 Gy", "50 Gy", "2"),
        ("Bone_Mandible; Unterkiefer", "D0.035cc", "<= 69 Gy", "70 Gy", "2"), ("Bone_Mandible; Unterkiefer", "V55Gy", "<= 19 %", "20 %", "3")]),
]


def pick(value, language):
    return value[language] if isinstance(value, dict) else value


def create(language, name):
    head, columns, no, yes = LABELS[language]
    book, line = Workbook(), Side(style="thin", color="BFBFBF")
    bold, grey = Font(bold=True), PatternFill("solid", fgColor="EDE7F0")
    guide = book.active
    guide.title, sections = GUIDE[language]
    guide.column_dimensions["A"].width = 118
    guide.sheet_view.showGridLines = False
    for title, sentences in sections:
        guide.append([title])
        guide.cell(guide.max_row, 1).font = Font(bold=True, size=12)
        for sentence in sentences:
            guide.append([sentence])
            guide.cell(guide.max_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
        guide.append([None])
    for title, prescription, fractions, protocol, goals in TABLES:
        sheet = book.create_sheet(pick(title, language))
        values = [pick(title, language), pick(prescription, language), fractions, pick(protocol, language), no, no, SOURCE[language]]
        for row, (label, value) in enumerate(zip(head, values), 1):
            sheet.cell(row, 1, label).font = bold
            sheet.cell(row, 1).fill = grey
            sheet.cell(row, 2, value).number_format = "@"
        choice = DataValidation(type="list", formula1=f'"{yes},{no}"', allow_blank=False)
        sheet.add_data_validation(choice)
        choice.add("B5:B6")
        top = len(head) + 2
        for column, label in enumerate(columns, 1):
            cell = sheet.cell(top, column, label)
            cell.font, cell.fill, cell.border = bold, grey, Border(bottom=line)
        for offset, goal in enumerate(goals, 1):
            for column, value in enumerate(goal, 1):
                sheet.cell(top + offset, column, value)
        for row in range(top + 1, top + 61):  # text, so that Excel does not turn 5-8 into a date or 25 % into 0.25
            for column in range(1, len(columns) + 1):
                sheet.cell(row, column).number_format = "@"
        for column, width in zip("ABCDEF", (28, 34, 14, 14, 10, 40)):
            sheet.column_dimensions[column].width = width
        sheet.freeze_panes = sheet.cell(top + 1, 1)
    book.properties.creator = "ClearPlan"
    book.save(FOLDER / name)


create("en", "ClearPlan_GoalTables_Template.xlsx")
create("de", "ClearPlan_Zieltabellen_Vorlage.xlsx")
