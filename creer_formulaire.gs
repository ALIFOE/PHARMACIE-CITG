/**
 * Scripts Apps Script pour le classeur Gestion_Medicaments_COMPASSION_GoogleSheets.
 *
 * Architecture actuelle :
 *   - Onglet "Tableau de bord" : vue d'ensemble 100% automatique (chiffres
 *     clés, alertes, dernières activités). Rien à saisir dedans.
 *   - Menu "💊 COMPASSION" en haut du classeur (s'ajoute tout seul à
 *     l'ouverture) : actions courantes en un clic, liens des formulaires.
 *   - Formulaire "Demande de médicaments" (sorties) : plusieurs pages, une
 *     question Oui/Non après chaque médicament décide si la page du
 *     médicament suivant s'affiche. Jusqu'à 4 médicaments par demande.
 *   - Formulaire "Ajouter un médicament" : liste déroulante de tous les
 *     médicaments existants (réapprovisionnement, zéro risque de doublon)
 *     + choix explicite "➕ Nouveau médicament" qui ouvre les champs complets
 *     (unité de base, conversions, stock initial). Les nouveaux médicaments
 *     apparaissent dans l'onglet A_verifier ; cocher "Validé — ajouter à
 *     Stock" (colonne J) sur leur ligne dans AjoutMedicament_brutes les
 *     ajoute AUTOMATIQUEMENT à l'onglet Stock (vérifié toutes les 5 minutes
 *     par un déclencheur périodique, plus fiable qu'un déclencheur sur
 *     édition pour les cases à cocher). Le résultat (succès/erreur/doublon)
 *     s'affiche directement en colonne L, à côté de la case.
 *   - Les colonnes calculées (formules) de Stock, Sorties_calc,
 *     AjoutMedicament_brutes, A_verifier et Tableau de bord sont protégées
 *     (avertissement en cas de modification manuelle accidentelle).
 *
 * Fonctions à exécuter depuis script.google.com (sélectionner dans le menu
 * déroulant en haut, cliquer Exécuter, autoriser si demandé) :
 *
 *   - "creerFormulaireDemandeSectionne" : crée le formulaire Demande (une
 *     seule fois). Crée un NOUVEAU formulaire à chaque exécution : ne pas
 *     relancer si un formulaire fonctionnel existe déjà.
 *   - "creerFormulaireAjoutMedicamentListe" : crée le formulaire Ajouter un
 *     médicament (une seule fois, même remarque).
 *   - "relierFormulaireAjoutMedicament" : à utiliser seulement si l'onglet
 *     de réponses de ce formulaire a été supprimé par erreur.
 *   - "synchroniserListesMedicaments" : met à jour les listes déroulantes
 *     des deux formulaires à partir du contenu actuel de l'onglet Stock
 *     (aussi disponible dans le menu "💊 COMPASSION").
 *   - "installerDeclencheurSynchro" : installe le déclencheur sur édition
 *     (synchronisation des listes quand on modifie Stock directement).
 *   - "installerDeclencheurPeriodique" : installe le déclencheur périodique
 *     (toutes les 5 minutes) qui traite les cases "Validé — ajouter à
 *     Stock" cochées et resynchronise les listes. **C'est celui-ci qui rend
 *     l'ajout de nouveaux médicaments vraiment fiable.**
 *   - "revenirListeDeroulanteMedicaments" : utilitaire de secours, au cas où
 *     les questions Médicament 1-4 se retrouveraient un jour en Choix
 *     multiples au lieu de liste déroulante.
 *
 * Les deux déclencheurs ("installerDeclencheurSynchro" et
 * "installerDeclencheurPeriodique") sont à exécuter une seule fois chacun,
 * et à nouveau après toute modification de ce fichier pour qu'ils utilisent
 * le code à jour.
 *
 * Après la création de chaque formulaire, le Journal d'exécution affiche le
 * lien d'édition, le lien à partager (QR code) et l'ID du formulaire : ce
 * dernier doit être transmis à Claude pour qu'il relie le nouvel onglet de
 * réponses au classeur et mette à jour les formules.
 */

const SPREADSHEET_ID = "1_gqG86em8I-O0CsrBRU1ZofRbTQAzf0p2d0IboekoX4";
const NB_MEDICAMENTS_PAR_DEMANDE = 4;
const FORMES = ["Plaquette", "Comprimé", "Sachet", "Paquet"];
const FORM_ID_DEMANDE = "1p5I_y9IxuaJyjSAgWNyEU_-vv4S0ImVSs24RddrFsug";
const FORM_ID_AJOUT_MEDICAMENT = "1HOcP1FF9fCxIL2Zf7clBxq2v_UcLyomEg8unA8Ag9No"; // version liste déroulante

function onOpen() {
  // Déclencheur simple : s'exécute tout seul à chaque ouverture du classeur,
  // pas besoin de l'installer manuellement. Ajoute un menu "COMPASSION" en
  // haut du classeur, pour que la personne qui l'utilise au quotidien n'ait
  // jamais besoin d'ouvrir Apps Script.
  SpreadsheetApp.getUi()
    .createMenu('💊 COMPASSION')
    .addItem('🔄 Synchroniser les listes des formulaires', 'synchroniserListesMedicamentsMenu')
    .addItem('✅ Traiter les médicaments à valider maintenant', 'traiterValidationsEnAttenteMenu')
    .addSeparator()
    .addItem('🔗 Liens des formulaires', 'afficherLiensFormulaires')
    .addToUi();
}

function synchroniserListesMedicamentsMenu() {
  try {
    synchroniserListesMedicaments();
    SpreadsheetApp.getUi().alert('✅ Synchronisation terminée.\n\nLes listes déroulantes des formulaires reflètent maintenant le contenu actuel de l\'onglet Stock.');
  } catch (erreur) {
    SpreadsheetApp.getUi().alert('❌ Erreur : ' + erreur.message);
  }
}

function traiterValidationsEnAttenteMenu() {
  try {
    traiterValidationsEnAttente();
    SpreadsheetApp.getUi().alert('✅ Traitement terminé.\n\nRegardez la colonne L de l\'onglet AjoutMedicament_brutes pour le détail de chaque ligne (ajouté, doublon, ou en attente).');
  } catch (erreur) {
    SpreadsheetApp.getUi().alert('❌ Erreur : ' + erreur.message);
  }
}

function afficherLiensFormulaires() {
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family: Arial, sans-serif; padding: 8px; font-size: 13px;">' +
    '<p><b>📋 Demande de médicaments (sorties)</b><br>' +
    '<a href="https://docs.google.com/forms/d/' + FORM_ID_DEMANDE + '/viewform" target="_blank">Ouvrir le formulaire</a></p>' +
    '<p><b>➕ Ajouter un médicament (nouveau ou réapprovisionnement)</b><br>' +
    '<a href="https://docs.google.com/forms/d/' + FORM_ID_AJOUT_MEDICAMENT + '/viewform" target="_blank">Ouvrir le formulaire</a></p>' +
    '</div>'
  ).setWidth(380).setHeight(180);
  SpreadsheetApp.getUi().showModalDialog(html, 'Liens des formulaires');
}

function relierFormulaireAjoutMedicament() {
  // À utiliser seulement si l'onglet de réponses du formulaire "Ajouter un
  // médicament" a été supprimé par erreur : recrée un lien vers une
  // nouvelle feuille de réponses dans ce classeur.
  const form = FormApp.openById(FORM_ID_AJOUT_MEDICAMENT);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, SPREADSHEET_ID);
  Logger.log("Formulaire 'Ajouter un médicament' re-relié. Un nouvel onglet de réponses a été créé dans le classeur — Claude va le renommer et remettre les formules à jour.");
}

const CHOIX_NOUVEAU_MEDICAMENT = "➕ Nouveau médicament (pas encore dans la liste)";

function creerFormulaireAjoutMedicamentListe() {
  // Nouvelle version du formulaire "Ajouter un médicament" : le champ
  // Médicament devient une liste déroulante de tous les médicaments déjà
  // dans Stock, + un choix "Nouveau médicament" explicite. Choisir un
  // médicament existant ouvre juste une case Quantité (réapprovisionnement,
  // aucun risque de faute de frappe) ; choisir "Nouveau médicament" ouvre
  // les champs complets (unité de base, conversions, stock initial). Crée
  // un NOUVEAU formulaire (nouveau lien/QR code) plutôt que de modifier
  // l'ancien, pour ne pas risquer de casser le lien avec le classeur.
  const classeur = SpreadsheetApp.openById(SPREADSHEET_ID);
  const feuilleStock = classeur.getSheetByName("Stock");
  if (!feuilleStock) {
    throw new Error("Onglet 'Stock' introuvable dans le classeur.");
  }
  const medicaments = lireMedicaments(feuilleStock);

  const form = FormApp.create("Ajouter un médicament — COMPASSION");
  form.setDescription(
    "Choisissez un médicament déjà existant pour ajouter une quantité reçue " +
    "à son stock, ou choisissez \"" + CHOIX_NOUVEAU_MEDICAMENT + "\" pour en " +
    "déclarer un tout nouveau."
  );

  // Page 2a : médicament déjà existant -> juste la quantité reçue, puis envoi direct.
  const pageExistant = form.addPageBreakItem().setTitle("Quantité reçue");
  pageExistant.setGoToPage(FormApp.PageNavigationType.SUBMIT);
  form.addTextItem()
    .setTitle("Quantité ajoutée")
    .setHelpText("En unités de base, comme dans l'onglet Stock.")
    .setValidation(FormApp.createTextValidation().requireNumberGreaterThan(0).build())
    .setRequired(true);

  // Page 2b : nouveau médicament -> tous les détails.
  const pageNouveau = form.addPageBreakItem().setTitle("Nouveau médicament");
  form.addTextItem().setTitle("Nom du nouveau médicament").setRequired(true);
  form.addTextItem()
    .setTitle("Unité de base")
    .setHelpText("Ex : comprimé, ml, sachet...")
    .setRequired(true);
  form.addTextItem()
    .setTitle("Comprimés/unités par plaquette")
    .setHelpText("Laisser vide ou mettre 0 si non applicable.")
    .setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build())
    .setRequired(false);
  form.addTextItem()
    .setTitle("Unités par sachet")
    .setHelpText("Laisser vide ou mettre 0 si non applicable.")
    .setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build())
    .setRequired(false);
  form.addTextItem()
    .setTitle("Unités par paquet")
    .setHelpText("Laisser vide ou mettre 0 si non applicable.")
    .setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build())
    .setRequired(false);
  form.addTextItem()
    .setTitle("Stock initial")
    .setHelpText("Quantité de départ, en unités de base.")
    .setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build())
    .setRequired(true);

  // Page 1 (créée en dernier pour pouvoir référencer pageExistant/pageNouveau
  // dans les choix, puis replacée en première position).
  const champMedicament = form.addListItem();
  champMedicament.setTitle("Médicament").setRequired(true);
  const choix = medicaments.map(function (nom) {
    return champMedicament.createChoice(nom, pageExistant);
  });
  choix.push(champMedicament.createChoice(CHOIX_NOUVEAU_MEDICAMENT, pageNouveau));
  champMedicament.setChoices(choix);
  form.moveItem(champMedicament.getIndex(), 0);

  form.setDestination(FormApp.DestinationType.SPREADSHEET, SPREADSHEET_ID);

  Logger.log("Nouveau formulaire 'Ajouter un médicament' (avec liste déroulante) créé.");
  Logger.log("Lien d'édition : " + form.getEditUrl());
  Logger.log("Lien à partager / QR code : " + form.getPublishedUrl());
  Logger.log("ID du formulaire (à transmettre à Claude) : " + form.getId());
  Logger.log("Claude va retrouver l'onglet de réponses et relier Stock + A_verifier.");
}

function creerFormulaireDemandeSectionne() {
  // Formulaire Demande, en plusieurs pages : après chaque médicament
  // (Médicament N / Forme N / Quantité N), une question Oui/Non décide si
  // la page du médicament suivant s'affiche.
  const classeur = SpreadsheetApp.openById(SPREADSHEET_ID);
  const feuilleStock = classeur.getSheetByName("Stock");
  if (!feuilleStock) {
    throw new Error("Onglet 'Stock' introuvable dans le classeur.");
  }
  const medicaments = lireMedicaments(feuilleStock);

  const form = FormApp.create("Demande de médicaments — COMPASSION");
  form.setDescription(
    "À remplir après avoir pris le médicament et rempli le cahier papier, " +
    "pour mettre à jour le stock automatiquement. Vous pourrez ajouter " +
    "jusqu'à " + NB_MEDICAMENTS_PAR_DEMANDE + " médicaments en une seule demande."
  );

  form.addDateItem().setTitle("Date").setRequired(true);
  form.addTextItem().setTitle("Nom").setRequired(true);

  form.addPageBreakItem().setTitle("Médicament 1");

  for (let s = 1; s <= NB_MEDICAMENTS_PAR_DEMANDE; s++) {
    form.addListItem().setTitle("Médicament " + s).setChoiceValues(medicaments).setRequired(true);
    form.addListItem().setTitle("Forme " + s).setChoiceValues(FORMES).setRequired(true);
    form.addTextItem()
      .setTitle("Quantité " + s)
      .setValidation(
        FormApp.createTextValidation()
          .requireNumberGreaterThan(0)
          .setHelpText("Entrez un nombre positif.")
          .build()
      )
      .setRequired(true);

    if (s < NB_MEDICAMENTS_PAR_DEMANDE) {
      // La question Oui/Non doit être ajoutée AVANT le saut de page suivant,
      // pour rester à la fin de la section actuelle (pas au début de la
      // suivante).
      const question = form.addMultipleChoiceItem();
      question.setTitle("Souhaitez-vous demander un autre médicament ?").setRequired(true);
      const pageBreakSuivant = form.addPageBreakItem().setTitle("Médicament " + (s + 1));
      question.setChoices([
        question.createChoice("Oui", pageBreakSuivant),
        question.createChoice("Non", FormApp.PageNavigationType.SUBMIT)
      ]);
    }
  }

  form.setDestination(FormApp.DestinationType.SPREADSHEET, SPREADSHEET_ID);

  Logger.log("Nouveau formulaire Demande (avec étapes) créé.");
  Logger.log("Lien d'édition : " + form.getEditUrl());
  Logger.log("Lien à partager / QR code : " + form.getPublishedUrl());
  Logger.log("ID du formulaire (à transmettre à Claude) : " + form.getId());
  Logger.log("Claude va retrouver et renommer l'onglet de réponses créé, puis adapter les formules.");
}

function creerFormulaireAjoutMedicament() {
  // Un seul formulaire pour déclarer un nouveau médicament OU réapprovisionner
  // un médicament déjà existant : si le nom tapé correspond exactement à un
  // médicament déjà dans Stock, la quantité s'additionne automatiquement
  // (pas de doublon) ; sinon Claude l'ajoute comme nouvelle ligne dans Stock.
  const form = FormApp.create("Ajouter un médicament — COMPASSION");
  form.setDescription(
    "À remplir par la personne responsable du stock : pour déclarer un " +
    "nouveau médicament, OU pour réapprovisionner un médicament déjà " +
    "existant (retaper exactement le même nom — la quantité s'ajoutera " +
    "automatiquement). Toujours en unités de base (comme dans l'onglet Stock)."
  );

  form.addTextItem().setTitle("Médicament").setRequired(true);
  form.addTextItem()
    .setTitle("Unité de base")
    .setHelpText("Ex : comprimé, ml, sachet... (pour un médicament déjà existant, laisser identique à l'onglet Stock)")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Comprimés/unités par plaquette")
    .setHelpText("Laisser vide ou mettre 0 si non applicable.")
    .setValidation(
      FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()
    )
    .setRequired(false);

  form.addTextItem()
    .setTitle("Unités par sachet")
    .setHelpText("Laisser vide ou mettre 0 si non applicable.")
    .setValidation(
      FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()
    )
    .setRequired(false);

  form.addTextItem()
    .setTitle("Unités par paquet")
    .setHelpText("Laisser vide ou mettre 0 si non applicable.")
    .setValidation(
      FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()
    )
    .setRequired(false);

  form.addTextItem()
    .setTitle("Stock initial")
    .setHelpText("Quantité : stock de départ pour un nouveau médicament, ou quantité reçue pour un réapprovisionnement.")
    .setValidation(
      FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()
    )
    .setRequired(true);

  form.setDestination(FormApp.DestinationType.SPREADSHEET, SPREADSHEET_ID);

  Logger.log("Formulaire créé. Lien d'édition : " + form.getEditUrl());
  Logger.log("Lien à partager / QR code : " + form.getPublishedUrl());
  Logger.log("ID du formulaire (à transmettre à Claude) : " + form.getId());
  Logger.log("Va dans le classeur : un nouvel onglet de réponses a été ajouté, Claude va le relier à Stock.");
}

function revenirListeDeroulanteMedicaments() {
  // Utilitaire de secours : reconvertit chaque "Médicament N" en liste
  // déroulante (ListItem) si jamais elles se retrouvaient en Choix multiples.
  const classeur = SpreadsheetApp.openById(SPREADSHEET_ID);
  const feuilleStock = classeur.getSheetByName("Stock");
  if (!feuilleStock) {
    throw new Error("Onglet 'Stock' introuvable dans le classeur.");
  }
  const medicaments = lireMedicaments(feuilleStock);

  const form = FormApp.openById(FORM_ID_DEMANDE);
  const items = form.getItems();
  let compte = 0;
  items.forEach(function (item) {
    if (/^Médicament \d$/.test(item.getTitle()) && item.getType() === FormApp.ItemType.MULTIPLE_CHOICE) {
      const titre = item.getTitle();
      const obligatoire = (titre === "Médicament 1");
      const index = item.getIndex();
      form.deleteItem(item);

      const nouvel = form.addListItem();
      nouvel.setTitle(titre)
        .setChoiceValues(medicaments)
        .setRequired(obligatoire);
      form.moveItem(nouvel.getIndex(), index);
      compte++;
    }
  });
  Logger.log(compte + " question(s) Médicament repassée(s) en liste déroulante.");
}

function synchroniserListesMedicaments() {
  const classeur = SpreadsheetApp.openById(SPREADSHEET_ID);
  const feuilleStock = classeur.getSheetByName("Stock");
  if (!feuilleStock) {
    throw new Error("Onglet 'Stock' introuvable dans le classeur.");
  }
  const medicaments = lireMedicaments(feuilleStock);

  const form = FormApp.openById(FORM_ID_DEMANDE);
  const items = form.getItems();
  items.forEach(function (item) {
    if (!/^Médicament \d$/.test(item.getTitle())) {
      return;
    }
    if (item.getType() === FormApp.ItemType.LIST) {
      item.asListItem().setChoiceValues(medicaments);
    } else if (item.getType() === FormApp.ItemType.MULTIPLE_CHOICE) {
      item.asMultipleChoiceItem().setChoiceValues(medicaments);
    }
  });

  synchroniserListeAjoutMedicament(medicaments);

  Logger.log("Synchronisation terminée : " + medicaments.length + " médicament(s) dans Stock.");
}

function synchroniserListeAjoutMedicament(medicaments) {
  const form = FormApp.openById(FORM_ID_AJOUT_MEDICAMENT);
  const items = form.getItems();

  const champMedicament = items.find(function (item) { return item.getTitle() === "Médicament"; });
  const pageExistant = items.find(function (item) {
    return item.getType() === FormApp.ItemType.PAGE_BREAK && item.getTitle() === "Quantité reçue";
  });
  const pageNouveau = items.find(function (item) {
    return item.getType() === FormApp.ItemType.PAGE_BREAK && item.getTitle() === "Nouveau médicament";
  });
  if (!champMedicament || !pageExistant || !pageNouveau) {
    return; // structure inattendue (ancienne version du formulaire) : on ne touche à rien.
  }

  const listeMedicament = champMedicament.asListItem();
  const choix = medicaments.map(function (nom) {
    return listeMedicament.createChoice(nom, pageExistant.asPageBreakItem());
  });
  choix.push(listeMedicament.createChoice(CHOIX_NOUVEAU_MEDICAMENT, pageNouveau.asPageBreakItem()));
  listeMedicament.setChoices(choix);
}

function onEditInstallable(e) {
  // Les déclencheurs onEdit ne se déclenchent pas toujours de façon fiable
  // pour les cases à cocher (limite connue de Google) : l'ajout automatique
  // à Stock est donc géré par un déclencheur périodique à la place (voir
  // "traiterValidationsEnAttente" / "installerDeclencheurPeriodique"
  // ci-dessous). Ce déclencheur-ci ne gère plus que la synchronisation des
  // listes déroulantes, en complément du périodique qui s'en charge aussi.
  try {
    const plage = e.range;
    const feuille = plage.getSheet();

    if (feuille.getName() === "Stock" && plage.getColumn() === 1 && plage.getRow() >= 3) {
      synchroniserListesMedicaments();
    }
  } catch (erreur) {
    // Pas grave si ça rate ici : le déclencheur périodique rattrape aussi
    // la synchronisation (voir traiterValidationsEnAttente).
  }
}

function traiterValidationsEnAttente() {
  // Parcourt AjoutMedicament_brutes et traite toute ligne cochée (colonne J)
  // qui n'a pas encore de statut (colonne L) : plus fiable qu'un
  // déclencheur onEdit pour les cases à cocher. Appelé automatiquement
  // toutes les 5 minutes par le déclencheur périodique, et fait aussi la
  // synchronisation des listes déroulantes à chaque passage.
  const classeur = SpreadsheetApp.openById(SPREADSHEET_ID);
  const feuilleAjout = classeur.getSheetByName("AjoutMedicament_brutes");
  const derniereLigne = feuilleAjout.getLastRow();

  if (derniereLigne >= 2) {
    const colonneJ = feuilleAjout.getRange(2, 10, derniereLigne - 1, 1).getValues();
    const colonneL = feuilleAjout.getRange(2, 12, derniereLigne - 1, 1).getValues();

    for (let i = 0; i < colonneJ.length; i++) {
      const coche = colonneJ[i][0];
      const estCoche = (coche === true || String(coche).toUpperCase() === "TRUE" || String(coche).toUpperCase() === "VRAI");
      const dejaTraite = colonneL[i][0] !== "" && colonneL[i][0] !== null;
      if (estCoche && !dejaTraite) {
        try {
          traiterValidationNouveauMedicament(i + 2);
        } catch (erreur) {
          feuilleAjout.getRange(i + 2, 12).setValue("Erreur : " + erreur.message);
        }
      }
    }
  }

  try {
    synchroniserListesMedicaments();
  } catch (erreur) {
    // Pas bloquant : on continue même si la synchro des listes échoue.
  }
}

function installerDeclencheurMenu() {
  // Nécessaire car ce script est un projet "autonome" (créé depuis
  // script.google.com), pas directement attaché au classeur : la fonction
  // onOpen() ne se déclenche donc pas toute seule à l'ouverture, il faut
  // l'enregistrer explicitement comme déclencheur, comme pour la synchro et
  // le traitement périodique. À exécuter une seule fois.
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "onOpen") {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger("onOpen")
    .forSpreadsheet(SPREADSHEET_ID)
    .onOpen()
    .create();
  Logger.log("Déclencheur installé : le menu 💊 COMPASSION apparaîtra désormais à chaque ouverture du classeur.");
}

function installerDeclencheurPeriodique() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "traiterValidationsEnAttente") {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger("traiterValidationsEnAttente")
    .timeBased()
    .everyMinutes(5)
    .create();
  Logger.log("Déclencheur périodique installé : vérifie toutes les 5 minutes s'il y a des médicaments " +
    "cochés (colonne J) à ajouter à Stock, et resynchronise les listes déroulantes à chaque passage.");
}

function traiterValidationNouveauMedicament(ligne) {
  const classeur = SpreadsheetApp.openById(SPREADSHEET_ID);
  const feuilleAjout = classeur.getSheetByName("AjoutMedicament_brutes");
  const celluleStatut = feuilleAjout.getRange(ligne, 12);
  celluleStatut.setValue(""); // efface un éventuel ancien message

  const valeurs = feuilleAjout.getRange(ligne, 2, 1, 8).getValues()[0];
  // Colonnes B à I : Médicament, Quantité ajoutée, Nom du nouveau médicament,
  // Unité de base, Comprimés/plaquette, Unités/sachet, Unités/paquet, Stock initial.
  const nom = String(valeurs[2]).trim();
  const uniteDeBase = valeurs[3];
  const compPlaquette = valeurs[4];
  const uniteSachet = valeurs[5];
  const unitePaquet = valeurs[6];
  const stockInitial = valeurs[7];

  // On se base sur "un nom de nouveau médicament est présent" plutôt que sur
  // une comparaison exacte du texte du choix "Médicament" (plus robuste :
  // évite tout souci si ce texte a été altéré entre-temps).
  if (!nom) {
    celluleStatut.setValue("⚠️ Pas de nom de nouveau médicament sur cette ligne : rien à ajouter (cocher " +
      "cette case ne sert qu'aux lignes \"Nouveau médicament\").");
    return;
  }

  const feuilleStock = classeur.getSheetByName("Stock");
  const medicamentsExistants = lireMedicaments(feuilleStock).map(function (m) { return m.toLowerCase(); });
  if (medicamentsExistants.indexOf(nom.toLowerCase()) !== -1) {
    celluleStatut.setValue("⚠️ « " + nom + " » existe déjà dans Stock : probable doublon, pas ajouté. " +
      "Corriger le nom ou utiliser la liste déroulante pour réapprovisionner.");
    return;
  }

  const ligneVide = premiereLigneVideStock(feuilleStock);
  feuilleStock.getRange(ligneVide, 1, 1, 6)
    .setValues([[nom, uniteDeBase, compPlaquette, uniteSachet, unitePaquet, stockInitial]]);

  celluleStatut.setValue("✅ Ajouté à Stock (ligne " + ligneVide + ").");
}

function premiereLigneVideStock(feuilleStock) {
  const derniereLigne = feuilleStock.getLastRow();
  const valeurs = feuilleStock.getRange(3, 1, derniereLigne - 2, 1).getValues();
  for (let i = 0; i < valeurs.length; i++) {
    if (!valeurs[i][0]) {
      return i + 3;
    }
  }
  return derniereLigne + 1;
}

function installerDeclencheurSynchro() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "onEditInstallable") {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger("onEditInstallable")
    .forSpreadsheet(SPREADSHEET_ID)
    .onEdit()
    .create();
  Logger.log("Déclencheur installé : toute modification de la colonne Médicament dans " +
    "Stock (à partir de la ligne 3) mettra désormais à jour automatiquement les listes " +
    "des formulaires Demande et Ajouter un médicament.");
}

function lireMedicaments(feuilleStock) {
  const derniereLigne = feuilleStock.getLastRow();
  if (derniereLigne < 3) {
    throw new Error("Aucun médicament trouvé dans l'onglet Stock (colonne A à partir de la ligne 3).");
  }
  const valeurs = feuilleStock.getRange(3, 1, derniereLigne - 2, 1).getValues();
  const medicaments = valeurs
    .map(function (ligne) { return String(ligne[0]).trim(); })
    .filter(function (nom) { return nom.length > 0; });
  if (medicaments.length === 0) {
    throw new Error("La colonne A de l'onglet Stock est vide : ajoutez au moins un médicament avant de créer le formulaire.");
  }
  return medicaments;
}
