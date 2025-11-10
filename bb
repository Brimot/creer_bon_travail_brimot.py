from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.drawing.image import Image

# === Création du classeur ===
wb = Workbook()
ws = wb.active
ws.title = "Bon de travail"

# === Styles ===
rouge = "C00000"
gris_clair = "EDEDED"
noir = "000000"

fill_gris = PatternFill("solid", fgColor=gris_clair)
border = Border(left=Side(style='thin', color='999999'),
                right=Side(style='thin', color='999999'),
                top=Side(style='thin', color='999999'),
                bottom=Side(style='thin', color='999999'))

# === Mise en page générale ===
for col in range(1, 9):
    ws.column_dimensions[chr(64 + col)].width = 22

for row in range(1, 40):
    for col in range(1, 9):
        ws.cell(row=row, column=col).fill = fill_gris
        ws.cell(row=row, column=col).border = border
        ws.cell(row=row, column=col).alignment = Alignment(vertical="center", wrap_text=True)

# === Logo ===
try:
    logo = Image("BRCOMP.png")
    logo.width, logo.height = 180, 80
    ws.add_image(logo, "A1")
except:
    pass

# === En-tête ===
ws.merge_cells("B1:H3")
ws["B1"] = "Brimot Nettoyage – Nettoyage professionnel et discret\nImpasse des Griottes 3, 1462 Yvonand\n📞 079 646 74 42  ✉️ info@brimot.ch  🌐 www.brimot-nettoyage.ch"
ws["B1"].font = Font(bold=True, size=11, color=noir)
ws["B1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# === Titre ===
ws.merge_cells("A5:H5")
ws["A5"] = "🧹 Bon de travail"
ws["A5"].font = Font(bold=True, size=14, color=rouge)
ws["A5"].alignment = Alignment(horizontal="center", vertical="center")

# === Infos générales ===
infos = [
    ("N° Bon de travail :", "BT-2025-001", "Date :", ""),
    ("Nom du client :", "", "Adresse du chantier :", ""),
    ("Type de prestation :", "", "Employés sur place :", ""),
    ("Heure début :", "", "Heure fin :", ""),
    ("Total heures :", "=D12-B12", "", "")
]

start_row = 7
for i, (c1, c2, c3, c4) in enumerate(infos):
    ws[f"A{start_row+i}"] = c1
    ws[f"B{start_row+i}"] = c2
    ws[f"C{start_row+i}"] = c3
    ws[f"D{start_row+i}"] = c4
    ws[f"A{start_row+i}"].font = Font(bold=True)

ws["D11"].number_format = "[h]:mm"

# === Tableau des tâches ===
ws["A14"], ws["B14"], ws["C14"], ws["D14"] = "Zone / Pièce", "Travaux à effectuer", "Produits / Matériel", "Terminé"
for col in "ABCD":
    ws[f"{col}14"].font = Font(bold=True, color=noir)

zones = ["Cuisine", "Salle de bain", "Salon", "Chambres", "Fenêtres / Balcon"]
for i, zone in enumerate(zones, start=15):
    ws[f"A{i}"] = zone
    ws[f"D{i}"] = "☐"

# === Observations et signatures ===
ws.merge_cells("A22:H22")
ws["A22"] = "Observations / remarques :"
ws["A22"].font = Font(bold=True)

ws.merge_cells("A23:H26")
ws["A23"] = ""

ws.merge_cells("A28:D28")
ws["A28"] = "Heure d’arrivée :"
ws.merge_cells("E28:H28")
ws["E28"] = "Heure de départ :"

ws.merge_cells("A30:D30")
ws["A30"] = "Signature agent :"
ws.merge_cells("E30:H30")
ws["E30"] = "Signature client :"

ws.merge_cells("A32:H32")
ws["A32"] = "État des lieux final : ☐ Satisfait    ☐ À revoir"

# === Pied de page ===
ws.merge_cells("A35:H36")
ws["A35"] = "Brimot Nettoyage – Entreprise déclarée, assurance RC incluse.\nMerci pour votre confiance.  www.brimot-nettoyage.ch"
ws["A35"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws["A35"].font = Font(size=10, color=noir)

# === Feuille Historique ===
hist = wb.create_sheet("Historique")
headers = ["N° Bon", "Date", "Client", "Adresse", "Type de prestation", "Durée", "Agent", "Commentaires"]
for col, header in enumerate(headers, start=1):
    cell = hist.cell(row=1, column=col, value=header)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=rouge)
    cell.alignment = Alignment(horizontal="center")

# Largeur colonnes
for col in range(1, 9):
    hist.column_dimensions[chr(64 + col)].width = 20

# === Sauvegarde ===
wb.save("Bon_de_travail_Brimot.xlsx")
print("✅ Fichier 'Bon_de_travail_Brimot.xlsx' créé avec succès !")
