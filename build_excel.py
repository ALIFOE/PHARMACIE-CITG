"""Génère Gestion_Medicaments_COMPASSION.xlsx — classeur Excel pour le suivi du
stock de médicaments de l'ONG COMPASSION, pensé pour être déposé sur
OneDrive/SharePoint et relié à un Microsoft Form.

Le cahier papier reste la trace officielle : chaque personne y note la date,
son nom, le médicament, la forme prise (plaquette / comprimé / sachet /
paquet) et signe AVANT de prendre le médicament — rien ne change de ce
côté-là.

En plus de ça, elle scanne un QR code (affiché à l'accueil) qui ouvre un
Microsoft Form — en ligne, donc utilisable même si son téléphone n'est pas
sur le même réseau que ce fichier — et le remplit avec le ou les médicaments
pris (plusieurs médicaments possibles en une seule réponse). Chaque réponse ajoute
automatiquement une ligne dans l'onglet Sorties de ce classeur. La
réceptionniste n'a plus besoin de vider la boîte et de compter ce qui
reste : la colonne Alerte de l'onglet Stock le fait à sa place, en
convertissant elle-même plaquettes/sachets/paquets en unités de base.

Ce script ne crée PAS le Microsoft Form lui-même (ça se fait une fois, à la
main, depuis Excel Online une fois le fichier déposé sur OneDrive/SharePoint
— voir l'onglet Guide du classeur généré pour la marche à suivre).

Réexécuter ce script régénère un classeur VIERGE (avec seulement la ligne
d'exemple) et un nouveau mot de passe admin — à ne faire que pour repartir de
zéro, pas pour mettre à jour un classeur déjà rempli de vraies données.
"""
import datetime
import secrets
import string

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

FICHIER = "Gestion_Medicaments_COMPASSION.xlsx"
FICHIER_MOT_DE_PASSE = "mot_de_passe_admin.txt"

FORMES = ["Plaquette", "Comprimé", "Sachet", "Paquet"]
SEUIL_ALERTE = 10
NB_MEDICAMENTS_PAR_DEMANDE = 4  # nb de blocs Médicament/Forme/Quantité dans le formulaire

VERT = "1F7A4D"
VERT_CLAIR = "E8F5EC"
GRIS_NOTE = "F2F2F2"
GRIS_CALCULE = "EDEDED"
ORANGE = "FCE4D6"
ROUGE = "F8CBAD"
BORDURE_COULEUR = "D0D7D4"

POLICE = "Arial"
font_normal = Font(name=POLICE, size=11)
font_bleu = Font(name=POLICE, size=11, color="0000FF")          # cellules à remplir à la main
font_calcule = Font(name=POLICE, size=11, italic=True, color="7F7F7F")  # cellules calculées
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

style_table = TableStyleInfo(
    name="TableStyleLight1", showFirstColumn=False, showLastColumn=False,
    showRowStripes=False, showColumnStripes=False,
)


def generer_mot_de_passe(longueur=10):
    alphabet = string.ascii_letters + string.digits
    return "".join(secrets.choice(alphabet) for _ in range(longueur))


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


def ajouter_table(ws, nom, ref):
    table = Table(displayName=nom, ref=ref)
    table.tableStyleInfo = style_table
    ws.add_table(table)


def construire_feuille_guide(wb):
    ws = wb.active
    ws.title = "Guide"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 100

    lignes = [
        ("Gestion des médicaments — ONG COMPASSION", font_titre),
        ("", font_normal),
        (
            "Le cahier papier ne change pas : avant de prendre un médicament, on note "
            "toujours la date, son nom, le médicament, la forme prise (plaquette, comprimé, "
            "sachet ou paquet) et on signe. Ce classeur ajoute juste un calcul automatique du "
            "stock restant, pour que personne n'ait plus besoin de compter les médicaments.",
            font_normal,
        ),
        ("", font_normal),
        ("1. Les 3 onglets", font_section),
        (
            "Stock : la liste des médicaments et ce qu'il reste de chacun (protégé par mot de "
            "passe). Sorties : une ligne par demande (jusqu'à plusieurs médicaments chacune) — "
            "c'est cet onglet que remplit le Microsoft Form (voir section 3). Entrées : les "
            "réapprovisionnements, "
            "remplis par la personne responsable du stock (protégé par mot de passe).",
            font_normal,
        ),
        ("", font_normal),
        ("2. Ajouter un nouveau médicament (admin)", font_section),
        (
            "Dans l'onglet Stock, cliquer juste sous le tableau et taper une nouvelle ligne : "
            "Médicament, Unité de base, Comprimés/unités par plaquette, Unités par sachet, "
            "Unités par paquet, Stock initial. Le tableau s'agrandit tout seul et les colonnes "
            "noires se calculent automatiquement — ne pas les modifier.",
            font_normal,
        ),
        (
            "Si ce médicament n'existe pas sous une forme donnée (ex. pas de version en "
            "sachet), laisser la case vide ou mettre 0.",
            font_normal,
        ),
        ("", font_normal),
        ("3. Mettre en place le Microsoft Form (une seule fois, à faire à la main)", font_section),
        (
            "Ce script ne peut pas créer le formulaire lui-même : il se crée une fois, "
            "directement depuis Excel Online, après avoir déposé ce fichier sur OneDrive ou "
            "SharePoint.",
            font_normal,
        ),
        (
            "a) Ouvrir le fichier dans Excel Online (pas Excel bureau). "
            "b) Sélectionner une cellule du tableau de l'onglet Sorties. "
            "c) Onglet Insertion → Formulaires → Nouveau formulaire. Excel crée un "
            "Microsoft Form avec une question par colonne et le relie à ce tableau.",
            font_normal,
        ),
        (
            f"d) Le tableau Sorties a {NB_MEDICAMENTS_PAR_DEMANDE} blocs Médicament/Forme/"
            "Quantité (une personne peut donc demander plusieurs médicaments en une seule "
            "réponse). Dans l'éditeur Microsoft Forms : supprimer les "
            f"{NB_MEDICAMENTS_PAR_DEMANDE} questions « Quantité n (unités de base) » (elles "
            "sont calculées automatiquement, personne ne doit les remplir). Passer toutes les "
            "questions « Médicament n » et « Forme n » en type Choix (mêmes options que la "
            "liste de l'onglet Stock, et Plaquette/Comprimé/Sachet/Paquet). Rendre "
            "obligatoires uniquement Date, Nom, Médicament 1, Forme 1 et Quantité 1 ; laisser "
            "les blocs 2, 3 et 4 facultatifs pour qui n'a besoin que d'un seul médicament.",
            font_normal,
        ),
        (
            "e) Dans Microsoft Forms, copier le lien de partage du formulaire et générer son "
            "QR code (bouton Partager → QR code). Afficher ce QR code à l'accueil ou sur "
            "l'armoire à pharmacie : comme le formulaire est en ligne, on peut le scanner et "
            "le remplir avec n'importe quelle connexion internet, sans être sur le même "
            "réseau que ce fichier. Chaque personne le remplit sur son téléphone, en plus de "
            "signer le cahier, juste avant de prendre ses médicaments.",
            font_normal,
        ),
        ("", font_normal),
        ("4. Réapprovisionner (entrée de stock)", font_section),
        (
            "Onglet Entrées (protégé par mot de passe) : ajouter une ligne Date, Responsable, "
            "Médicament, Quantité ajoutée (en unités de base). Le stock disponible augmente "
            "automatiquement dans l'onglet Stock.",
            font_normal,
        ),
        ("", font_normal),
        ("5. Mot de passe (onglets Stock et Entrées)", font_section),
        (
            "Pour modifier ces deux onglets protégés : clic droit sur l'onglet → "
            "Ôter la protection de la feuille → saisir le mot de passe.",
            font_normal,
        ),
        (
            "Le mot de passe n'est volontairement pas écrit dans ce classeur (que tout le "
            "monde peut ouvrir) : il se trouve dans le fichier séparé "
            f"« {FICHIER_MOT_DE_PASSE} », à ne transmettre qu'à la personne responsable du "
            "stock.",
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
            "Important : comme les réponses du Microsoft Form arrivent directement dans le "
            "tableau (sans passer par la saisie manuelle dans Excel), Excel ne peut pas "
            "bloquer une sortie qui dépasserait le stock disponible au moment où elle est "
            "faite — c'est la colonne Alerte qui signale le problème après coup, en rouge.",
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
        "Remplissez uniquement les colonnes bleues. Les colonnes grises/noires se calculent "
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

    for col in ("A", "B", "C", "D", "E", "F"):
        ws[f"{col}3"].font = font_bleu
    ws["G3"] = '=SUMIFS(TblEntrees[Quantité ajoutée (unités de base)],TblEntrees[Médicament],$A3)'
    termes_sorties = "+".join(
        f'SUMIFS(TblSorties[Quantité {s} (unités de base)],TblSorties[Médicament {s}],$A3)'
        for s in range(1, NB_MEDICAMENTS_PAR_DEMANDE + 1)
    )
    ws["H3"] = f"={termes_sorties}"
    ws["I3"] = '=IF($A3="","",$F3+$G3-$H3)'
    ws["J3"] = f'=IF($A3="","",IF(I3<0,"Stock négatif — vérifier",IF(I3<={SEUIL_ALERTE},"Stock faible — à acheter","OK")))'
    for col in ("G", "H", "I", "J"):
        ws[f"{col}3"].font = font_calcule
        ws[f"{col}3"].fill = fill_calcule
    for col in "ABCDEFGHIJ":
        ws[f"{col}3"].border = bordure_fine
    for col in ("C", "D", "E", "F", "G", "H", "I"):
        ws[f"{col}3"].number_format = "0"

    ajouter_table(ws, "TblStock", "A2:J3")

    ws.conditional_formatting.add(
        "I3:J1048576",
        FormulaRule(formula=['AND($I3<>"",$I3<0)'], fill=fill_rouge, stopIfTrue=True),
    )
    ws.conditional_formatting.add(
        "I3:J1048576",
        FormulaRule(formula=[f'AND($I3<>"",$I3>=0,$I3<={SEUIL_ALERTE})'], fill=fill_orange),
    )

    ws.sheet_view.zoomScale = 100
    return ws


def construire_feuille_sorties(wb):
    ws = wb.create_sheet("Sorties")
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 22

    entetes = ["Date", "Nom"]
    exemple = [datetime.date(2026, 1, 15), "Jean Dupont"]
    # Le 1er médicament d'une demande est l'exemple rempli ; les blocs suivants
    # (2, 3, 4...) restent vides : une personne qui n'a besoin que d'un seul
    # médicament les laisse simplement de côté.
    for s in range(1, NB_MEDICAMENTS_PAR_DEMANDE + 1):
        entetes += [f"Médicament {s}", f"Forme {s}", f"Quantité {s}", f"Quantité {s} (unités de base)"]
        exemple += [
            "Paracétamol 500mg" if s == 1 else "",
            "Plaquette" if s == 1 else "",
            1 if s == 1 else None,
            None,  # colonne calculée
        ]
        base = 3 + (s - 1) * 4  # colonne de "Médicament {s}" (1 = A)
        for decalage, largeur in enumerate((26, 14, 12, 24)):
            ws.column_dimensions[get_column_letter(base + decalage)].width = largeur

    derniere_colonne = get_column_letter(len(entetes))
    poser_note(
        ws, derniere_colonne,
        "Alimenté par le Microsoft Form (voir onglet Guide, section 3) : chaque réponse "
        "ajoute une ligne ici automatiquement, avec jusqu'à "
        f"{NB_MEDICAMENTS_PAR_DEMANDE} médicaments par personne. Ouvert à tous, sans mot de "
        "passe.",
    )
    poser_entetes(ws, entetes)

    for idx, valeur in enumerate(exemple, start=1):
        cell = ws.cell(row=3, column=idx, value=valeur)
        cell.border = bordure_fine

    ws["A3"].font = font_bleu
    ws["A3"].number_format = "DD/MM/YYYY"
    ws["B3"].font = font_bleu

    for s in range(1, NB_MEDICAMENTS_PAR_DEMANDE + 1):
        base = 3 + (s - 1) * 4
        col_medicament = get_column_letter(base)
        col_forme = get_column_letter(base + 1)
        col_quantite = get_column_letter(base + 2)
        col_calcule = get_column_letter(base + 3)

        for col in (col_medicament, col_forme, col_quantite):
            ws[f"{col}3"].font = font_bleu
        ws[f"{col_quantite}3"].number_format = "0"

        ws[f"{col_calcule}3"] = (
            f'=IF([@[Médicament {s}]]="","",[@[Quantité {s}]]*IF([@[Forme {s}]]="Comprimé",1,'
            f'IF([@[Forme {s}]]="Plaquette",IFERROR(VLOOKUP([@[Médicament {s}]],TblStock[#Data],3,FALSE),0),'
            f'IF([@[Forme {s}]]="Sachet",IFERROR(VLOOKUP([@[Médicament {s}]],TblStock[#Data],4,FALSE),0),'
            f'IFERROR(VLOOKUP([@[Médicament {s}]],TblStock[#Data],5,FALSE),0)))))'
        )
        ws[f"{col_calcule}3"].font = font_calcule
        ws[f"{col_calcule}3"].fill = fill_calcule
        ws[f"{col_calcule}3"].number_format = "0"

        dv_medicament = DataValidation(
            type="list", formula1="TblStock[Médicament]", allow_blank=True,
            showErrorMessage=True, errorTitle="Médicament invalide",
            error="Choisissez un médicament déjà présent dans l'onglet Stock.",
        )
        dv_medicament.add(f"{col_medicament}3")
        ws.add_data_validation(dv_medicament)

        dv_forme = DataValidation(
            type="list", formula1=f'"{",".join(FORMES)}"', allow_blank=True,
            showErrorMessage=True, errorTitle="Forme invalide",
            error="Choisissez une forme dans la liste déroulante.",
        )
        dv_forme.add(f"{col_forme}3")
        ws.add_data_validation(dv_forme)

    ajouter_table(ws, "TblSorties", f"A2:{derniere_colonne}3")
    return ws


def construire_feuille_entrees(wb):
    ws = wb.create_sheet("Entrées")
    largeurs = {"A": 14, "B": 22, "C": 26, "D": 24}
    for col, largeur in largeurs.items():
        ws.column_dimensions[col].width = largeur

    poser_note(
        ws, "D",
        "Réservé à la personne responsable du stock (onglet protégé par mot de passe) : à "
        "chaque réapprovisionnement, ajouter une ligne ici, en unités de base. Le stock "
        "augmente automatiquement.",
    )
    poser_entetes(ws, ["Date", "Responsable", "Médicament", "Quantité ajoutée (unités de base)"])

    ws["A3"] = datetime.date(2026, 1, 10)
    ws["B3"] = "Admin"
    ws["C3"] = "Paracétamol 500mg"
    ws["D3"] = 50

    for col in "ABCD":
        ws[f"{col}3"].font = font_bleu
        ws[f"{col}3"].border = bordure_fine
    ws["A3"].number_format = "DD/MM/YYYY"
    ws["D3"].number_format = "0"

    ajouter_table(ws, "TblEntrees", "A2:D3")

    dv_medicament = DataValidation(
        type="list", formula1="TblStock[Médicament]", allow_blank=True,
        showErrorMessage=True, errorTitle="Médicament invalide",
        error="Ce médicament n'existe pas encore dans l'onglet Stock. Ajoutez-le d'abord là-bas.",
    )
    dv_medicament.add("C3")
    ws.add_data_validation(dv_medicament)

    dv_quantite = DataValidation(
        type="whole", operator="greaterThan", formula1="0", allow_blank=True,
        showErrorMessage=True, errorTitle="Quantité invalide",
        error="La quantité ajoutée doit être un nombre entier positif.",
    )
    dv_quantite.add("D3")
    ws.add_data_validation(dv_quantite)

    return ws


def proteger_feuille(ws, mot_de_passe):
    ws.protection.sheet = True
    ws.protection.password = mot_de_passe
    ws.protection.formatCells = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.autoFilter = False
    ws.protection.sort = False


def main():
    mot_de_passe = generer_mot_de_passe()

    wb = Workbook()
    construire_feuille_guide(wb)
    ws_stock = construire_feuille_stock(wb)
    construire_feuille_sorties(wb)
    ws_entrees = construire_feuille_entrees(wb)

    proteger_feuille(ws_stock, mot_de_passe)
    proteger_feuille(ws_entrees, mot_de_passe)

    wb.active = 0  # ouvrir sur le Guide
    wb.save(FICHIER)

    with open(FICHIER_MOT_DE_PASSE, "w", encoding="utf-8") as f:
        f.write(
            "Mot de passe des onglets proteges 'Stock' et 'Entrees'\n"
            "(Gestion_Medicaments_COMPASSION.xlsx)\n\n"
            f"Mot de passe : {mot_de_passe}\n\n"
            "A ne transmettre qu'a la personne responsable du stock. Ne pas mettre ce\n"
            "fichier dans le meme dossier partage que le classeur si des visiteurs y ont acces.\n"
        )

    print(f"Fichier cree : {FICHIER}")
    print(f"Mot de passe (onglets Stock/Entrees) : {mot_de_passe}")
    print(f"(egalement enregistre dans {FICHIER_MOT_DE_PASSE})")
    print(
        "\nProchaine etape manuelle : deposer ce fichier sur OneDrive/SharePoint puis, "
        "dans Excel Online, onglet Sorties -> Insertion -> Formulaires -> Nouveau formulaire "
        "(voir l'onglet Guide, section 3, pour le detail)."
    )


if __name__ == "__main__":
    main()
