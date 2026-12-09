"""Génère Gestion_Medicaments_COMPASSION_GoogleSheets.xlsx — à déposer sur
Google Drive puis ouvrir avec Google Sheets (conversion automatique), pour le
suivi du stock de médicaments de l'ONG COMPASSION avec un Google Form relié.

Le cahier papier reste la trace officielle : chaque personne y note la date,
son nom, le médicament, la forme prise (plaquette / comprimé / sachet /
paquet) et signe AVANT de prendre le médicament — rien ne change de ce
côté-là.

En plus de ça, elle scanne un QR code (affiché à l'accueil) qui ouvre un
Google Form et le remplit avec le ou les médicaments pris (plusieurs
médicaments possibles en une seule réponse). Les réponses arrivent dans un
onglet que Google crée lui-même quand on relie le formulaire à ce classeur
(voir l'onglet Guide, section 3) — ce script ne peut pas créer ce lien à
l'avance, c'est une étape manuelle, une seule fois.

Contrairement à la version Excel/SharePoint (build_excel.py), Google Sheets
n'a pas de "Tableaux" avec colonnes calculées qui s'étendent seules : les
formules de ce classeur sont donc pré-remplies sur un grand nombre de lignes
à l'avance (comme le ferait un tableur "à l'ancienne"), et Google Sheets ne
protège pas une feuille par mot de passe — la protection se fait par accès
de compte (voir le Guide, section 5).

Réexécuter ce script régénère un classeur VIERGE (avec seulement la ligne
d'exemple) — à ne faire que pour repartir de zéro.
"""
import datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

FICHIER = "Gestion_Medicaments_COMPASSION_GoogleSheets.xlsx"

NOM_ONGLET_REPONSES = "Sorties_brutes"   # nom à donner à l'onglet créé par Google Forms
FORMES = ["Plaquette", "Comprimé", "Sachet", "Paquet"]
SEUIL_ALERTE = 10
NB_MEDICAMENTS_PAR_DEMANDE = 4   # blocs Médicament/Forme/Quantité dans le formulaire
NB_LIGNES_STOCK = 300             # nb de médicaments possibles
NB_LIGNES_ENTREES = 1000          # nb de réapprovisionnements possibles
NB_LIGNES_SORTIES = 3000          # nb de réponses au formulaire possibles

VERT = "1F7A4D"
GRIS_NOTE = "F2F2F2"
GRIS_CALCULE = "EDEDED"
ORANGE = "FCE4D6"
ROUGE = "F8CBAD"
BORDURE_COULEUR = "D0D7D4"

POLICE = "Arial"
font_normal = Font(name=POLICE, size=11)
font_bleu = Font(name=POLICE, size=11, color="0000FF")
font_calcule = Font(name=POLICE, size=11, italic=True, color="7F7F7F")
font_entete = Font(name=POLICE, size=11, bold=True, color="FFFFFF")
font_note = Font(name=POLICE, size=9, italic=True, color="595959")
font_titre = Font(name=POLICE, size=16, bold=True, color=VERT)
font_section = Font(name=POLICE, size=12, bold=True, color=VERT)

fill_entete = PatternFill(start_color=VERT, end_color=VERT, fill_type="solid")
fill_note = PatternFill(start_color=GRIS_NOTE, end_color=GRIS_NOTE, fill_type="solid")
fill_calcule = PatternFill(start_color=GRIS_CALCULE, end_color=GRIS_CALCULE, fill_type="solid")
fill_orange = PatternFill(start_color=ORANGE, end_color=ORANGE, fill_type="solid")
fill_rouge = PatternFill(start_color=ROUGE, end_color=ROUGE, fill_type="solid")

bordure_fine = Border(*(Side(style="thin", color=BORDURE_COULEUR) for _ in range(4)))


def poser_note(ws, derniere_colonne, texte):
    ws.merge_cells(f"A1:{derniere_colonne}1")
    cell = ws["A1"]
    cell.value = texte
    cell.font = font_note
    cell.fill = fill_note
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28


def poser_entetes(ws, entetes):
    for idx, titre in enumerate(entetes, start=1):
        cell = ws.cell(row=2, column=idx, value=titre)
        cell.font = font_entete
        cell.fill = fill_entete
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = bordure_fine
    ws.row_dimensions[2].height = 32
    ws.freeze_panes = "A3"


def construire_feuille_guide(wb):
    ws = wb.active
    ws.title = "Guide"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 100

    lignes = [
        ("Gestion des médicaments — ONG COMPASSION (version Google Sheets)", font_titre),
        ("", font_normal),
        (
            "Le cahier papier ne change pas : avant de prendre un médicament, on note "
            "toujours la date, son nom, le médicament, la forme prise (plaquette, comprimé, "
            "sachet ou paquet) et on signe. Ce classeur ajoute juste un calcul automatique du "
            "stock restant, pour que personne n'ait plus besoin de compter les médicaments.",
            font_normal,
        ),
        ("", font_normal),
        ("1. Les onglets", font_section),
        (
            "Stock : la liste des médicaments et ce qu'il reste de chacun. Sorties_calc : "
            "calcule automatiquement la quantité sortie en unités de base, ne pas y toucher. "
            "Entrées : les réapprovisionnements, remplis par la personne responsable du "
            "stock. Un 4e onglet apparaîtra tout seul une fois le Google Form relié (voir "
            "section 3) : c'est lui qui reçoit les réponses brutes.",
            font_normal,
        ),
        (
            "Tant que le formulaire n'est pas encore relié (section 3 pas faite), les "
            "colonnes calculées de Stock et de Sorties_calc afficheront des erreurs ou des 0 "
            "— c'est normal, elles se corrigent dès que l'onglet de réponses existe.",
            font_normal,
        ),
        ("", font_normal),
        ("2. Ajouter un nouveau médicament (admin)", font_section),
        (
            "Dans l'onglet Stock, remplir une ligne vide (colonnes bleues) : Médicament, "
            "Unité de base, Comprimés/unités par plaquette, Unités par sachet, Unités par "
            "paquet, Stock initial. Les colonnes grises se calculent seules — ne pas les "
            "modifier. Si ce médicament n'existe pas sous une forme donnée, laisser vide ou "
            "mettre 0.",
            font_normal,
        ),
        ("", font_normal),
        ("3. Mettre en place le Google Form (une seule fois, à faire à la main)", font_section),
        (
            "Ce script ne peut pas créer le formulaire : ça se fait une fois, à la main, "
            "après avoir déposé ce fichier sur Google Drive.",
            font_normal,
        ),
        (
            "a) Sur forms.google.com, créer un nouveau formulaire avec EXACTEMENT ces "
            "questions, dans cet ordre (le nom de chaque question doit être identique, les "
            "formules de ce classeur s'appuient dessus) :",
            font_normal,
        ),
        (
            "Date (type Date, obligatoire) · Nom (texte court, obligatoire) · "
            "Médicament 1 (liste déroulante avec les médicaments de l'onglet Stock, "
            "obligatoire) · Forme 1 (liste déroulante : Plaquette, Comprimé, Sachet, Paquet, "
            "obligatoire) · Quantité 1 (nombre, obligatoire) · puis les mêmes 3 questions "
            f"répétées pour 2, 3 et 4 (Médicament 2/Forme 2/Quantité 2, etc. jusqu'à "
            f"{NB_MEDICAMENTS_PAR_DEMANDE}), toutes facultatives — pour qui n'a besoin que "
            "d'un seul médicament.",
            font_normal,
        ),
        (
            "b) Onglet Réponses du formulaire → cliquer sur l'icône Google Sheets verte → "
            "« Sélectionner une feuille de calcul existante » → choisir ce fichier "
            f"({FICHIER.replace('.xlsx', '')}). Google crée un nouvel onglet avec une "
            "colonne par question.",
            font_normal,
        ),
        (
            f"c) Renommer cet onglet en exactement « {NOM_ONGLET_REPONSES} » (clic droit sur "
            "l'onglet en bas → Renommer). C'est le nom que les formules de Sorties_calc "
            "attendent. Si vous le nommez différemment, il faudra remplacer "
            f"« {NOM_ONGLET_REPONSES} » par ce nouveau nom dans toutes les formules de "
            "l'onglet Sorties_calc (Édition → Rechercher et remplacer, cocher « Formules »).",
            font_normal,
        ),
        (
            "d) Bouton Envoyer du formulaire → icône QR code (ou raccourcir le lien puis le "
            "passer dans un générateur de QR code) → afficher ce QR code à l'accueil ou sur "
            "l'armoire à pharmacie. Comme le formulaire est en ligne, on peut le scanner et "
            "le remplir avec n'importe quelle connexion internet, sans être sur le même "
            "réseau que ce fichier.",
            font_normal,
        ),
        ("", font_normal),
        ("4. Réapprovisionner (entrée de stock)", font_section),
        (
            "Onglet Entrées : ajouter une ligne Date, Responsable, Médicament, Quantité "
            "ajoutée (en unités de base). Le stock disponible augmente automatiquement dans "
            "l'onglet Stock.",
            font_normal,
        ),
        ("", font_normal),
        ("5. Protéger les onglets Stock et Entrées", font_section),
        (
            "Google Sheets ne protège pas par mot de passe : Données → Feuilles et plages "
            "protégées → choisir l'onglet Stock (puis Entrées) → Définir les autorisations → "
            "n'autoriser que les comptes Google des personnes responsables du stock à "
            "modifier. Les autres pourront toujours les consulter mais pas les modifier.",
            font_normal,
        ),
        ("", font_normal),
        ("6. Comprendre la colonne Alerte de l'onglet Stock", font_section),
        (
            f"Quantité disponible = Stock initial + Total entrées − Total sorties "
            "(tout est converti en unités de base, même si la prise a été notée en "
            f"plaquette/sachet/paquet). La ligne se colore en orange si la quantité "
            f"disponible est ≤ {SEUIL_ALERTE} (il faut acheter), en rouge si elle est négative "
            "(on a enregistré plus de sorties qu'il n'en restait).",
            font_normal,
        ),
        (
            "Important : comme les réponses du Google Form arrivent directement dans "
            f"l'onglet « {NOM_ONGLET_REPONSES} » (sans passer par une saisie manuelle), "
            "personne ne peut bloquer une sortie qui dépasserait le stock disponible au "
            "moment où elle est faite — c'est la colonne Alerte qui signale le problème après "
            "coup, en rouge.",
            font_normal,
        ),
        (
            f"Les formules sont pré-remplies sur {NB_LIGNES_SORTIES} lignes dans Sorties_calc "
            f"et {NB_LIGNES_STOCK}/{NB_LIGNES_ENTREES} lignes dans Stock/Entrées. Si un jour "
            "ça ne suffit plus, sélectionner la dernière ligne de formules et étirer la "
            "poignée bleue en bas à droite vers le bas pour en ajouter.",
            font_normal,
        ),
    ]

    for i, (texte, police) in enumerate(lignes, start=1):
        cell = ws.cell(row=i, column=1, value=texte)
        cell.font = police
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if texte:
            ws.row_dimensions[i].height = 30 if police not in (font_titre, font_section) else 22


def construire_feuille_stock(wb):
    ws = wb.create_sheet("Stock")
    largeurs = {
        "A": 26, "B": 14, "C": 16, "D": 14, "E": 14, "F": 13,
        "G": 14, "H": 14, "I": 16, "J": 20,
    }
    for col, largeur in largeurs.items():
        ws.column_dimensions[col].width = largeur

    poser_note(
        ws, "J",
        "Remplissez uniquement les colonnes bleues. Les colonnes grises se calculent "
        "automatiquement, ne pas les modifier. Pour un médicament qui n'existe pas sous une "
        "forme donnée, laissez la case vide ou mettez 0.",
    )
    poser_entetes(
        ws,
        ["Médicament", "Unité de base", "Comprimés/unités par plaquette",
         "Unités par sachet", "Unités par paquet", "Stock initial",
         "Total entrées (unités de base)", "Total sorties (unités de base)",
         "Quantité disponible", "Alerte"],
    )

    # Ligne d'exemple (réelle donnée de départ : à conserver ou à adapter)
    ws["A3"] = "Paracétamol 500mg"
    ws["B3"] = "comprimé"
    ws["C3"] = 10
    ws["D3"] = 1
    ws["E3"] = 100
    ws["F3"] = 200

    derniere_ligne = 2 + NB_LIGNES_STOCK
    derniere_ligne_entrees = 2 + NB_LIGNES_ENTREES

    for i in range(3, derniere_ligne + 1):
        for col in ("A", "B", "C", "D", "E", "F"):
            ws[f"{col}{i}"].font = font_bleu
        ws[f"G{i}"] = (
            f'=SUMIFS(Entrées!$D$3:$D${derniere_ligne_entrees},'
            f'Entrées!$C$3:$C${derniere_ligne_entrees},$A{i})'
        )
        termes_sorties = []
        for s in range(1, NB_MEDICAMENTS_PAR_DEMANDE + 1):
            col_calc = get_column_letter(s)  # A..D dans Sorties_calc
            col_med = get_column_letter(4 + (s - 1) * 3)  # D,G,J,M dans Sorties_brutes
            termes_sorties.append(
                f"SUMIFS(Sorties_calc!${col_calc}$3:${col_calc}${2 + NB_LIGNES_SORTIES},"
                f"{NOM_ONGLET_REPONSES}!${col_med}$2:${col_med}${1 + NB_LIGNES_SORTIES},$A{i})"
            )
        ws[f"H{i}"] = "=" + "+".join(termes_sorties)
        ws[f"I{i}"] = f'=IF($A{i}="","",$F{i}+$G{i}-$H{i})'
        ws[f"J{i}"] = (
            f'=IF($A{i}="","",IF(I{i}<0,"Stock négatif — vérifier",'
            f'IF(I{i}<={SEUIL_ALERTE},"Stock faible — à acheter","OK")))'
        )
        for col in ("G", "H", "I", "J"):
            ws[f"{col}{i}"].font = font_calcule
            ws[f"{col}{i}"].fill = fill_calcule
        for col in "ABCDEFGHIJ":
            ws[f"{col}{i}"].border = bordure_fine
        for col in ("C", "D", "E", "F", "G", "H", "I"):
            ws[f"{col}{i}"].number_format = "0"

    plage = f"I3:J{derniere_ligne}"
    ws.conditional_formatting.add(
        plage, FormulaRule(formula=['AND($I3<>"",$I3<0)'], fill=fill_rouge, stopIfTrue=True),
    )
    ws.conditional_formatting.add(
        plage, FormulaRule(formula=[f'AND($I3<>"",$I3>=0,$I3<={SEUIL_ALERTE})'], fill=fill_orange),
    )

    ws.sheet_view.zoomScale = 100
    return ws, derniere_ligne


def construire_feuille_sorties_calc(wb):
    ws = wb.create_sheet("Sorties_calc")
    for s in range(1, NB_MEDICAMENTS_PAR_DEMANDE + 1):
        ws.column_dimensions[get_column_letter(s)].width = 20

    derniere_colonne = get_column_letter(NB_MEDICAMENTS_PAR_DEMANDE)
    poser_note(
        ws, derniere_colonne,
        f"Calculé automatiquement à partir de l'onglet « {NOM_ONGLET_REPONSES} » (créé par "
        "Google Forms, voir Guide section 3) : convertit chaque plaquette/sachet/paquet "
        "déclaré en unités de base. Ne pas modifier, ne pas remplir à la main.",
    )
    poser_entetes(ws, [f"Qté {s} (base)" for s in range(1, NB_MEDICAMENTS_PAR_DEMANDE + 1)])

    derniere_ligne = 2 + NB_LIGNES_SORTIES
    for i in range(3, derniere_ligne + 1):
        ligne_brute = i - 1  # Sorties_calc!3 <-> Sorties_brutes!2 (1ère réponse)
        for s in range(1, NB_MEDICAMENTS_PAR_DEMANDE + 1):
            col_calc = get_column_letter(s)
            col_med = get_column_letter(4 + (s - 1) * 3)
            col_forme = get_column_letter(5 + (s - 1) * 3)
            col_qte = get_column_letter(6 + (s - 1) * 3)
            ref = f"{NOM_ONGLET_REPONSES}!{{col}}{ligne_brute}"
            ws[f"{col_calc}{i}"] = (
                f'=IF({ref.format(col=col_med)}="","",'
                f'{ref.format(col=col_qte)}*IF({ref.format(col=col_forme)}="Comprimé",1,'
                f'IF({ref.format(col=col_forme)}="Plaquette",'
                f'IFERROR(VLOOKUP({ref.format(col=col_med)},Stock!$A:$E,3,FALSE),0),'
                f'IF({ref.format(col=col_forme)}="Sachet",'
                f'IFERROR(VLOOKUP({ref.format(col=col_med)},Stock!$A:$E,4,FALSE),0),'
                f'IFERROR(VLOOKUP({ref.format(col=col_med)},Stock!$A:$E,5,FALSE),0)))))'
            )
            ws[f"{col_calc}{i}"].font = font_calcule
            ws[f"{col_calc}{i}"].fill = fill_calcule
            ws[f"{col_calc}{i}"].border = bordure_fine
            ws[f"{col_calc}{i}"].number_format = "0"

    return ws


def construire_feuille_entrees(wb, derniere_ligne_stock):
    ws = wb.create_sheet("Entrées")
    largeurs = {"A": 14, "B": 22, "C": 26, "D": 24}
    for col, largeur in largeurs.items():
        ws.column_dimensions[col].width = largeur

    poser_note(
        ws, "D",
        "Réservé à la personne responsable du stock (voir Guide section 5 pour restreindre "
        "l'accès) : à chaque réapprovisionnement, ajouter une ligne ici, en unités de base. "
        "Le stock augmente automatiquement.",
    )
    poser_entetes(ws, ["Date", "Responsable", "Médicament", "Quantité ajoutée (unités de base)"])

    ws["A3"] = datetime.date(2026, 1, 10)
    ws["B3"] = "Admin"
    ws["C3"] = "Paracétamol 500mg"
    ws["D3"] = 50

    derniere_ligne = 2 + NB_LIGNES_ENTREES
    for i in range(3, derniere_ligne + 1):
        for col in "ABCD":
            ws[f"{col}{i}"].font = font_bleu
            ws[f"{col}{i}"].border = bordure_fine
        ws[f"A{i}"].number_format = "DD/MM/YYYY"
        ws[f"D{i}"].number_format = "0"

    dv_medicament = DataValidation(
        type="list", formula1=f"Stock!$A$3:$A${derniere_ligne_stock}", allow_blank=True,
        showErrorMessage=True, errorTitle="Médicament invalide",
        error="Ce médicament n'existe pas encore dans l'onglet Stock. Ajoutez-le d'abord là-bas.",
    )
    dv_medicament.add(f"C3:C{derniere_ligne}")
    ws.add_data_validation(dv_medicament)

    dv_quantite = DataValidation(
        type="whole", operator="greaterThan", formula1="0", allow_blank=True,
        showErrorMessage=True, errorTitle="Quantité invalide",
        error="La quantité ajoutée doit être un nombre entier positif.",
    )
    dv_quantite.add(f"D3:D{derniere_ligne}")
    ws.add_data_validation(dv_quantite)

    return ws


def main():
    wb = Workbook()
    construire_feuille_guide(wb)
    _, derniere_ligne_stock = construire_feuille_stock(wb)
    construire_feuille_sorties_calc(wb)
    construire_feuille_entrees(wb, derniere_ligne_stock)

    wb.active = 0  # ouvrir sur le Guide
    wb.save(FICHIER)

    print(f"Fichier cree : {FICHIER}")
    print(
        "\nProchaines etapes manuelles (voir l'onglet Guide, sections 3 et 5) :\n"
        "1. Deposer ce fichier sur Google Drive, l'ouvrir avec Google Sheets.\n"
        "2. Creer le Google Form avec les questions exactes listees dans le Guide.\n"
        f"3. Relier ses reponses a CE fichier, renommer l'onglet cree en '{NOM_ONGLET_REPONSES}'.\n"
        "4. Restreindre l'edition des onglets Stock et Entrees via Google Sheets."
    )


if __name__ == "__main__":
    main()
