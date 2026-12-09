/**
 * ============================================================================
 *  Gestion des médicaments — ONG COMPASSION
 *  Google Sheets + Google Forms + Apps Script (script lié au classeur)
 * ============================================================================
 *
 *  CE QUE FAIT CE SCRIPT
 *  • Formulaire « Demande de médicaments » : la liste déroulante ne propose QUE
 *    les médicaments dont la quantité disponible est > 0. Elle se met à jour
 *    toute seule après chaque demande, chaque réception et chaque modification
 *    du classeur (+ une vérification de sécurité toutes les 15 minutes).
 *  • Chaque demande ajoute une ligne par médicament dans l'onglet « Demandes ».
 *  • Formulaire « Réception de médicaments » : réapprovisionner un médicament
 *    existant (ligne dans « Entrées ») ou déclarer un nouveau médicament
 *    (nouvelle ligne dans « Stock » + sa quantité de départ dans « Entrées »).
 *  • Onglet « Stock » : Quantité disponible = Stock initial + Entrées − Demandes.
 *    Ce sont des formules reliées aux onglets Demandes et Entrées (tout est
 *    converti en unités de base) : le stock reste juste même après une
 *    correction faite à la main dans Demandes ou Entrées.
 *
 *  INSTALLATION (une seule fois) — détail dans README.md
 *  1. Créer un classeur Google Sheets vide.
 *  2. Extensions → Apps Script → remplacer le contenu de Code.gs par ce
 *     fichier → Enregistrer.
 *  3. En haut, choisir la fonction « installer » → Exécuter → autoriser.
 *  4. Si vous utilisiez l'ancienne version : exécuter
 *     « importerStockAncienneVersion » puis « fermerAnciensFormulaires ».
 *
 *  Relancer « installer » plus tard est sans danger : les données sont
 *  conservées ; formules, mise en forme et déclencheurs sont remis en état.
 *
 *  À NE PAS FAIRE : renommer les onglets ou les questions des formulaires
 *  (le script les reconnaît par leur nom).
 */

// ----------------------------------------------------------------------------
// Réglages
// ----------------------------------------------------------------------------

const NB_MEDICAMENTS_PAR_DEMANDE = 4;   // médicaments max dans une même demande
const SEUIL_ALERTE = 10;                // « stock faible » à partir de cette quantité (unités de base)
const MINUTES_VERIFICATION = 15;        // fréquence de la vérification de sécurité

const FORME_UNITE = 'Comprimé / unité';
const FORMES = [FORME_UNITE, 'Plaquette', 'Sachet', 'Paquet'];
const CHOIX_NOUVEAU = '➕ Nouveau médicament (pas encore dans la liste)';

const ONGLET = {
  TABLEAU: 'Tableau de bord',
  STOCK: 'Stock',
  DEMANDES: 'Demandes',
  ENTREES: 'Entrées',
  JOURNAL: '_Journal',
};

// Titres des questions : le script s'en sert pour lire les réponses.
const Q = {
  NOM: 'Nom',
  MEDICAMENT: 'Médicament',          // Demande : « Médicament 1 », « Médicament 2 »…
  FORME: 'Forme',                    // Demande : « Forme 1 »…
  QUANTITE: 'Quantité',              // Demande : « Quantité 1 »…
  AUTRE: 'Prenez-vous un autre médicament ?',
  RESPONSABLE: 'Responsable',
  FORME_RECUE: 'Forme reçue',
  QUANTITE_RECUE: 'Quantité reçue',
  NOM_NOUVEAU: 'Nom du nouveau médicament',
  UNITE: 'Unité de base',
  PAR_PLAQUETTE: 'Unités par plaquette',
  PAR_SACHET: 'Unités par sachet',
  PAR_PAQUET: 'Unités par paquet',
};
const PAGE_REAPPRO = 'Réapprovisionnement';
const PAGE_NOUVEAU = 'Nouveau médicament';

const PROP = {
  CLASSEUR: 'ID_CLASSEUR',
  FORM_DEMANDE: 'ID_FORMULAIRE_DEMANDE',
  FORM_RECEPTION: 'ID_FORMULAIRE_RECEPTION',
  DEMANDE_FERMEE_AUTO: 'DEMANDE_FERMEE_AUTO',
};

// Ancienne version (script autonome « creer_formulaire.gs ») — utilisé
// uniquement par importerStockAncienneVersion / fermerAnciensFormulaires.
const ANCIENNE_VERSION = {
  CLASSEUR: '1_gqG86em8I-O0CsrBRU1ZofRbTQAzf0p2d0IboekoX4',
  FORM_DEMANDE: '1p5I_y9IxuaJyjSAgWNyEU_-vv4S0ImVSs24RddrFsug',
  FORM_AJOUT: '1HOcP1FF9fCxIL2Zf7clBxq2v_UcLyomEg8unA8Ag9No',
};

const COULEUR = {
  ENTETE: '#1F7A4D',
  CALCULE: '#EDEDED',
  ORANGE: '#FCE4D6',
  ROUGE: '#F8CBAD',
  JAUNE: '#FFF2CC',
};
const PREFIXE_PROTECTION = 'COMPASSION — ';

// Colonnes de l'onglet Stock (1 = A)
const COL_STOCK = { NOM: 1, UNITE: 2, PAR_PLAQUETTE: 3, PAR_SACHET: 4, PAR_PAQUET: 5, INITIAL: 6, DISPO: 9 };
// Demandes et Entrées ont la même structure :
// A Date | B Personne | C Médicament | D Forme | E Quantité | F Qté (unités de base, formule) | G Remarque
const NB_COL_SAISIE_MOUVEMENT = 5;
const COL_REMARQUE = 7;

// ----------------------------------------------------------------------------
// Menu
// ----------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💊 Médicaments')
    .addItem('🔗 Liens des formulaires', 'afficherLiensFormulaires')
    .addItem('🔄 Mettre à jour les listes des formulaires', 'synchroniserFormulaires')
    .addItem('📥 Récupérer les réponses non enregistrées', 'recupererReponses')
    .addSeparator()
    .addItem('⚙️ Installer / réparer', 'installer')
    .addToUi();
}

function afficherLiensFormulaires() {
  const bloc = (titre, cle) => {
    const form = formulaireExistant_(cle);
    if (!form) return `<p><b>${titre}</b><br>Pas encore créé : lancez « Installer / réparer ».</p>`;
    const lien = lienCourt_(form);
    return `<p><b>${titre}</b><br>` +
      `À partager / QR code : <a href="${lien}" target="_blank">${lien}</a><br>` +
      `<a href="${form.getEditUrl()}" target="_blank">Modifier le formulaire</a></p>`;
  };
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:13px;line-height:1.5">' +
    bloc('📋 Demande de médicaments (pour tout le monde)', PROP.FORM_DEMANDE) +
    bloc('➕ Réception / nouveau médicament (responsable du stock)', PROP.FORM_RECEPTION) +
    '<p style="color:#666">QR code : ouvrez le lien dans Chrome → bouton Partager → « Créer un code QR ».</p>' +
    '</div>'
  ).setWidth(520).setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, 'Liens des formulaires');
}

function synchroniserFormulaires() {
  const res = avecVerrou_(() => synchroniserFormulaires_(classeur_()));
  informer_(`Listes mises à jour.\n\n• Formulaire de demande : ${res.disponibles} médicament(s) disponible(s)` +
    `${res.disponibles === 0 ? ' — formulaire fermé tant que le stock est vide' : ''}.\n` +
    `• Formulaire de réception : ${res.total} médicament(s).`);
}

function recupererReponses() {
  const n = avecVerrou_(() => {
    const ss = classeur_();
    const nb = rattraperReponses_(ss);
    synchroniserFormulaires_(ss);
    return nb;
  });
  informer_(n === 0
    ? 'Toutes les réponses des 7 derniers jours étaient déjà enregistrées.'
    : `${n} réponse(s) manquante(s) enregistrée(s) et stock mis à jour.`);
}

// ----------------------------------------------------------------------------
// Installation
// ----------------------------------------------------------------------------

function installer() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error("Ouvrez ce script depuis le classeur (Extensions → Apps Script), puis relancez « installer ».");
  }
  const props = PropertiesService.getScriptProperties();
  props.setProperty(PROP.CLASSEUR, ss.getId());

  preparerOnglets_(ss);

  const meds = lireStock_(ss);
  const disponibles = trier_(meds.filter(m => m.dispo > 0).map(m => m.nom));
  const tous = trier_(meds.map(m => m.nom));

  if (!formulaireExistant_(PROP.FORM_DEMANDE)) {
    props.setProperty(PROP.FORM_DEMANDE, creerFormulaireDemande_(disponibles).getId());
  }
  if (!formulaireExistant_(PROP.FORM_RECEPTION)) {
    props.setProperty(PROP.FORM_RECEPTION, creerFormulaireReception_(tous).getId());
  }

  installerDeclencheurs_(ss);
  synchroniserFormulaires_(ss);
  configurerTableau_(ss);
  verifierFormules_();
  ss.setActiveSheet(ss.getSheetByName(ONGLET.TABLEAU));

  const demande = FormApp.openById(props.getProperty(PROP.FORM_DEMANDE));
  const reception = FormApp.openById(props.getProperty(PROP.FORM_RECEPTION));
  informer_(
    '✅ Installation terminée.\n\n' +
    '📋 Formulaire de demande (à partager / QR code) :\n' + lienCourt_(demande) + '\n\n' +
    '➕ Formulaire de réception (responsable du stock) :\n' + lienCourt_(reception) + '\n\n' +
    (tous.length === 0
      ? "Le stock est vide : ajoutez vos médicaments avec le formulaire de réception (choix « Nouveau médicament ») " +
        "ou directement dans l'onglet Stock. Le formulaire de demande s'ouvrira dès qu'un médicament sera disponible."
      : `${disponibles.length} médicament(s) disponible(s) dans le formulaire de demande.`)
  );
}

function installerDeclencheurs_(ss) {
  const gestionnaires = ['surSoumissionDemande', 'surSoumissionReception', 'surModification', 'verificationPeriodique'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (gestionnaires.indexOf(t.getHandlerFunction()) !== -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('surSoumissionDemande').forForm(prop_(PROP.FORM_DEMANDE)).onFormSubmit().create();
  ScriptApp.newTrigger('surSoumissionReception').forForm(prop_(PROP.FORM_RECEPTION)).onFormSubmit().create();
  ScriptApp.newTrigger('surModification').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('verificationPeriodique').timeBased().everyMinutes(MINUTES_VERIFICATION).create();
}

// ----------------------------------------------------------------------------
// Déclencheurs
// ----------------------------------------------------------------------------

function surSoumissionDemande(e) {
  traiterSoumission_(e.response, 'DEMANDE');
}

function surSoumissionReception(e) {
  traiterSoumission_(e.response, 'RECEPTION');
}

function surModification(e) {
  const onglet = e && e.range ? e.range.getSheet().getName() : '';
  if ([ONGLET.STOCK, ONGLET.DEMANDES, ONGLET.ENTREES].indexOf(onglet) === -1) return;
  avecVerrou_(() => synchroniserFormulaires_(classeur_()));
}

function verificationPeriodique() {
  avecVerrou_(() => {
    const ss = classeur_();
    rattraperReponses_(ss);
    synchroniserFormulaires_(ss);
  });
}

function traiterSoumission_(reponse, type) {
  avecVerrou_(() => {
    const ss = classeur_();
    if (!idsTraitees_(ss).has(reponse.getId())) {
      traiterReponse_(ss, reponse, type);
    }
    synchroniserFormulaires_(ss);
  });
}

/**
 * Filet de sécurité : enregistre les réponses des 7 derniers jours qui
 * n'auraient pas été traitées (déclencheur en échec, verrou occupé…).
 * Le journal (_Journal) garantit qu'une réponse n'est jamais comptée deux
 * fois, même si une ligne a été supprimée à la main dans Demandes/Entrées.
 */
function rattraperReponses_(ss) {
  const deja = idsTraitees_(ss);
  const depuis = new Date(Date.now() - 7 * 24 * 3600 * 1000);
  let n = 0;
  [[PROP.FORM_DEMANDE, 'DEMANDE'], [PROP.FORM_RECEPTION, 'RECEPTION']].forEach(([cle, type]) => {
    const form = formulaireExistant_(cle);
    if (!form) return;
    form.getResponses(depuis).forEach(reponse => {
      if (deja.has(reponse.getId())) return;
      traiterReponse_(ss, reponse, type);
      deja.add(reponse.getId());
      n++;
    });
  });
  return n;
}

function traiterReponse_(ss, reponse, type) {
  if (type === 'DEMANDE') {
    traiterDemande_(ss, reponse);
  } else {
    traiterReception_(ss, reponse);
  }
  ss.getSheetByName(ONGLET.JOURNAL).appendRow([reponse.getId(), type, new Date()]);
}

// ----------------------------------------------------------------------------
// Traitement des réponses
// ----------------------------------------------------------------------------

function traiterDemande_(ss, reponse) {
  const r = reponsesParTitre_(reponse);
  const personne = String(r[Q.NOM] || '').trim() || '(nom non renseigné)';
  const date = reponse.getTimestamp();
  const stock = indexStock_(lireStock_(ss));

  const lignes = [];
  for (let i = 1; i <= NB_MEDICAMENTS_PAR_DEMANDE; i++) {
    const nom = r[`${Q.MEDICAMENT} ${i}`];
    if (!nom) continue;
    const forme = r[`${Q.FORME} ${i}`] || FORME_UNITE;
    const quantite = nombre_(r[`${Q.QUANTITE} ${i}`]);
    const med = stock.get(cle_(nom));
    const remarques = [];

    if (!med) {
      remarques.push("⚠️ Médicament absent de l'onglet Stock : non décompté");
    } else {
      const base = enUnitesDeBase_(med, forme, quantite);
      if (base === null) {
        remarques.push(`⚠️ Nombre d'unités par ${forme.toLowerCase()} non renseigné dans Stock : quantité comptée 0, à corriger`);
      } else {
        if (base > med.dispo) {
          remarques.push(`⚠️ Stock insuffisant : il restait ${arrondi_(med.dispo)} ${med.unite}`);
        }
        med.dispo -= base; // si le même médicament revient plus bas dans la demande
      }
    }
    lignes.push({ valeurs: [date, personne, med ? med.nom : nom, forme, quantite], remarque: remarques.join(' · ') });
  }
  ecrireMouvements_(ss.getSheetByName(ONGLET.DEMANDES), lignes);
}

function traiterReception_(ss, reponse) {
  const r = reponsesParTitre_(reponse);
  const responsable = String(r[Q.RESPONSABLE] || '').trim() || '(non renseigné)';
  const date = reponse.getTimestamp();
  const choix = r[Q.MEDICAMENT];
  const forme = r[Q.FORME_RECUE] || FORME_UNITE;
  const quantite = nombre_(r[Q.QUANTITE_RECUE]);
  const feuilleEntrees = ss.getSheetByName(ONGLET.ENTREES);
  const stock = indexStock_(lireStock_(ss));

  // 1) Réapprovisionnement d'un médicament existant
  if (choix && choix !== CHOIX_NOUVEAU) {
    const med = stock.get(cle_(choix));
    let remarque = '';
    if (!med) remarque = "⚠️ Médicament absent de l'onglet Stock : non compté";
    else if (enUnitesDeBase_(med, forme, quantite) === null) {
      remarque = `⚠️ Nombre d'unités par ${forme.toLowerCase()} non renseigné dans Stock : quantité comptée 0, à corriger`;
    }
    ecrireMouvements_(feuilleEntrees, [{ valeurs: [date, responsable, med ? med.nom : choix, forme, quantite], remarque }]);
    return;
  }

  // 2) Nouveau médicament
  const nom = String(r[Q.NOM_NOUVEAU] || '').trim();
  if (!nom) return;
  const existant = stock.get(cle_(nom));
  if (existant) {
    ecrireMouvements_(feuilleEntrees, [{
      valeurs: [date, responsable, existant.nom, forme, quantite],
      remarque: '⚠️ Déclaré comme nouveau mais existe déjà dans Stock : compté comme réapprovisionnement ' +
        '(unité et conversions de Stock non modifiées)',
    }]);
    return;
  }

  const facteur = titre => (nombre_(r[titre]) > 0 ? nombre_(r[titre]) : '');
  const nouveau = {
    nom,
    unite: String(r[Q.UNITE] || '').trim(),
    facteurs: { Plaquette: nombre_(r[Q.PAR_PLAQUETTE]), Sachet: nombre_(r[Q.PAR_SACHET]), Paquet: nombre_(r[Q.PAR_PAQUET]) },
  };
  ajouterAuStock_(ss, [[nouveau.nom, nouveau.unite, facteur(Q.PAR_PLAQUETTE), facteur(Q.PAR_SACHET), facteur(Q.PAR_PAQUET), 0]]);

  if (quantite > 0) {
    const remarque = enUnitesDeBase_(nouveau, forme, quantite) === null
      ? `⚠️ Nombre d'unités par ${forme.toLowerCase()} non renseigné dans Stock : quantité comptée 0, à corriger`
      : 'Stock de départ (nouveau médicament)';
    ecrireMouvements_(feuilleEntrees, [{ valeurs: [date, responsable, nom, forme, quantite], remarque }]);
  }
}

// ----------------------------------------------------------------------------
// Synchronisation des listes déroulantes
// ----------------------------------------------------------------------------

function synchroniserFormulaires_(ss) {
  const meds = lireStock_(ss);
  const tous = trier_(meds.map(m => m.nom));
  const disponibles = trier_(meds.filter(m => m.dispo > 0).map(m => m.nom));
  majFormulaireDemande_(disponibles);
  majFormulaireReception_(tous);
  return { disponibles: disponibles.length, total: tous.length };
}

function majFormulaireDemande_(disponibles) {
  const form = formulaireExistant_(PROP.FORM_DEMANDE);
  if (!form) return;
  const props = PropertiesService.getScriptProperties();

  if (disponibles.length === 0) {
    // Une liste déroulante ne peut pas être vide : on ferme le formulaire
    // avec un message, et on le rouvrira tout seul dès qu'un médicament
    // redevient disponible.
    if (form.isAcceptingResponses()) {
      form.setCustomClosedFormMessage(
        "Aucun médicament n'est disponible en stock pour le moment. Merci de prévenir la personne responsable du stock.");
      form.setAcceptingResponses(false);
      props.setProperty(PROP.DEMANDE_FERMEE_AUTO, '1');
    }
    return;
  }

  const regex = new RegExp(`^${Q.MEDICAMENT} \\d+$`);
  form.getItems(FormApp.ItemType.LIST).forEach(item => {
    if (!regex.test(item.getTitle())) return;
    const liste = item.asListItem();
    if (!memesValeurs_(liste.getChoices().map(c => c.getValue()), disponibles)) {
      liste.setChoiceValues(disponibles);
    }
  });

  if (!form.isAcceptingResponses() && props.getProperty(PROP.DEMANDE_FERMEE_AUTO) === '1') {
    form.setAcceptingResponses(true);
    props.deleteProperty(PROP.DEMANDE_FERMEE_AUTO);
  }
}

function majFormulaireReception_(tous) {
  const form = formulaireExistant_(PROP.FORM_RECEPTION);
  if (!form) return;
  const item = trouverItem_(form, FormApp.ItemType.LIST, Q.MEDICAMENT);
  const pageReappro = trouverItem_(form, FormApp.ItemType.PAGE_BREAK, PAGE_REAPPRO);
  const pageNouveau = trouverItem_(form, FormApp.ItemType.PAGE_BREAK, PAGE_NOUVEAU);
  if (!item || !pageReappro || !pageNouveau) {
    throw new Error(`Formulaire de réception modifié à la main : la question « ${Q.MEDICAMENT} » ou les sections ` +
      `« ${PAGE_REAPPRO} » / « ${PAGE_NOUVEAU} » sont introuvables.`);
  }
  const liste = item.asListItem();
  const voulu = tous.concat([CHOIX_NOUVEAU]);
  if (memesValeurs_(liste.getChoices().map(c => c.getValue()), voulu)) return;

  const versReappro = pageReappro.asPageBreakItem();
  const versNouveau = pageNouveau.asPageBreakItem();
  liste.setChoices(
    tous.map(nom => liste.createChoice(nom, versReappro))
      .concat([liste.createChoice(CHOIX_NOUVEAU, versNouveau)])
  );
}

// ----------------------------------------------------------------------------
// Création des formulaires
// ----------------------------------------------------------------------------

function creerFormulaireDemande_(disponibles) {
  const form = FormApp.create('Demande de médicaments — COMPASSION');
  form.setDescription(
    'À remplir chaque fois que vous prenez un médicament (en plus du cahier). ' +
    'Seuls les médicaments disponibles en stock apparaissent dans la liste. ' +
    `Vous pouvez déclarer jusqu'à ${NB_MEDICAMENTS_PAR_DEMANDE} médicaments en une seule fois.`)
    .setConfirmationMessage('Merci ! Votre demande est enregistrée et le stock est mis à jour.')
    .setShowLinkToRespondAgain(true)
    .setProgressBar(false);

  form.addTextItem().setTitle(Q.NOM).setHelpText('Votre nom et prénom').setRequired(true);

  const choix = disponibles.length ? disponibles : ['(aucun médicament en stock)'];
  for (let i = 1; i <= NB_MEDICAMENTS_PAR_DEMANDE; i++) {
    form.addListItem()
      .setTitle(`${Q.MEDICAMENT} ${i}`)
      .setChoiceValues(choix)
      .setRequired(true);
    form.addListItem()
      .setTitle(`${Q.FORME} ${i}`)
      .setChoiceValues(FORMES)
      .setRequired(true);
    form.addTextItem()
      .setTitle(`${Q.QUANTITE} ${i}`)
      .setHelpText('Nombre de comprimés, plaquettes, sachets ou paquets (selon la forme choisie).')
      .setValidation(validationNombre_(false))
      .setRequired(true);

    if (i < NB_MEDICAMENTS_PAR_DEMANDE) {
      // La question Oui/Non est ajoutée AVANT le saut de page suivant pour
      // rester à la fin de la section actuelle.
      const question = form.addMultipleChoiceItem().setTitle(Q.AUTRE).setRequired(true);
      const pageSuivante = form.addPageBreakItem().setTitle(`${Q.MEDICAMENT} ${i + 1}`);
      question.setChoices([
        question.createChoice('Oui', pageSuivante),
        question.createChoice('Non, envoyer', FormApp.PageNavigationType.SUBMIT),
      ]);
    }
  }
  return form;
}

function creerFormulaireReception_(tous) {
  const form = FormApp.create('Réception de médicaments — COMPASSION');
  form.setDescription(
    'Réservé à la personne responsable du stock. Choisissez un médicament existant pour enregistrer ' +
    `une quantité reçue, ou « ${CHOIX_NOUVEAU} » pour en ajouter un nouveau au stock.`)
    .setConfirmationMessage('Merci ! Le stock est mis à jour.')
    .setShowLinkToRespondAgain(true);

  // Section 1 : qui + quel médicament (la réponse choisit la section suivante)
  form.addTextItem().setTitle(Q.RESPONSABLE).setRequired(true);
  const liste = form.addListItem().setTitle(Q.MEDICAMENT).setRequired(true);

  // Section 2 : réapprovisionnement d'un médicament existant
  const pageReappro = form.addPageBreakItem().setTitle(PAGE_REAPPRO);
  form.addListItem().setTitle(Q.FORME_RECUE).setChoiceValues(FORMES).setRequired(true);
  form.addTextItem().setTitle(Q.QUANTITE_RECUE)
    .setHelpText('Nombre de comprimés, plaquettes, sachets ou paquets reçus (selon la forme choisie).')
    .setValidation(validationNombre_(false)).setRequired(true);

  // Section 3 : nouveau médicament. setGoToPage(SUBMIT) s'applique à la
  // section PRÉCÉDENTE : après « Réapprovisionnement », on envoie directement.
  const pageNouveau = form.addPageBreakItem().setTitle(PAGE_NOUVEAU)
    .setGoToPage(FormApp.PageNavigationType.SUBMIT);
  form.addTextItem().setTitle(Q.NOM_NOUVEAU).setHelpText('Ex : Paracétamol 500 mg').setRequired(true);
  form.addTextItem().setTitle(Q.UNITE)
    .setHelpText('La plus petite unité comptée : comprimé, gélule, sachet, flacon…').setRequired(true);
  [[Q.PAR_PLAQUETTE, 'plaquette'], [Q.PAR_SACHET, 'sachet'], [Q.PAR_PAQUET, 'paquet']].forEach(([titre, forme]) => {
    form.addTextItem().setTitle(titre)
      .setHelpText(`Combien d'unités de base dans un(e) ${forme} ? Laisser vide si ce médicament n'existe pas en ${forme}.`)
      .setValidation(validationNombre_(true)).setRequired(false);
  });
  form.addListItem().setTitle(Q.FORME_RECUE).setChoiceValues(FORMES).setRequired(true);
  form.addTextItem().setTitle(Q.QUANTITE_RECUE)
    .setHelpText("Quantité reçue maintenant (0 si aucune pour l'instant).")
    .setValidation(validationNombre_(true)).setRequired(true);

  liste.setChoices(
    tous.map(nom => liste.createChoice(nom, pageReappro))
      .concat([liste.createChoice(CHOIX_NOUVEAU, pageNouveau)])
  );
  return form;
}

function validationNombre_(zeroAutorise) {
  const v = FormApp.createTextValidation()
    .setHelpText(zeroAutorise ? 'Entrez un nombre (0 ou plus).' : 'Entrez un nombre supérieur à 0.');
  return (zeroAutorise ? v.requireNumberGreaterThanOrEqualTo(0) : v.requireNumberGreaterThan(0)).build();
}

// ----------------------------------------------------------------------------
// Onglets du classeur
// ----------------------------------------------------------------------------

function preparerOnglets_(ss) {
  // 1) Créer (ou récupérer) tous les onglets avant d'écrire les formules,
  //    pour que les références entre onglets soient valides.
  const tableau = obtenirOnglet_(ss, ONGLET.TABLEAU, null);
  const stock = obtenirOnglet_(ss, ONGLET.STOCK, 'Médicament');
  const demandes = obtenirOnglet_(ss, ONGLET.DEMANDES, 'Date');
  const entrees = obtenirOnglet_(ss, ONGLET.ENTREES, 'Date');
  const journal = obtenirOnglet_(ss, ONGLET.JOURNAL, 'ID réponse');

  // 2) Supprimer l'onglet vide créé par défaut avec le classeur.
  ss.getSheets().forEach(f => {
    if (/^(Feuille|Sheet) ?1$/.test(f.getName()) && f.getLastRow() === 0 && f.getLastColumn() === 0) ss.deleteSheet(f);
  });

  // 3) Ordre des onglets
  [tableau, stock, demandes, entrees, journal].forEach((f, i) => {
    ss.setActiveSheet(f);
    ss.moveActiveSheet(i + 1);
  });

  configurerStock_(stock);
  configurerMouvements_(demandes, 'Demandé par', 'Total sorties');
  configurerMouvements_(entrees, 'Responsable', 'Total entrées');
  configurerJournal_(journal);
}

/** Récupère un onglet ; s'il existe avec une autre structure, il est renommé (jamais supprimé). */
function obtenirOnglet_(ss, nom, enteteA1) {
  let f = ss.getSheetByName(nom);
  if (f && enteteA1 !== null && f.getLastRow() > 0 && f.getRange('A1').getDisplayValue() !== enteteA1) {
    f.setName(`${nom} (ancien ${Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH.mm')})`);
    f = null;
  }
  return f || ss.insertSheet(nom);
}

function configurerStock_(f) {
  retirerProtections_(f);
  f.getRange(1, 1, 1, 6).setValues([[
    'Médicament', 'Unité de base', 'Unités par plaquette', 'Unités par sachet', 'Unités par paquet', 'Stock initial',
  ]]);
  const entrees = ref_(ONGLET.ENTREES);
  const demandes = ref_(ONGLET.DEMANDES);
  f.getRange('G2:J').clearContent(); // laisse la place aux formules ARRAYFORMULA
  // Formule posée dans l'en-tête (ligne 1) : elle affiche le titre en ligne 1 et
  // calcule toutes les lignes en dessous, même celles ajoutées plus tard.
  const colonne = (titre, calcul) =>
    `=ARRAYFORMULA(IF(ROW(A1:A) = 1, "${titre}", IF(A1:A = "", "", ${calcul})))`;
  poserFormule_(f.getRange('G1'), colonne('Total entrées', `SUMIF(${entrees}!C1:C, A1:A, ${entrees}!F1:F)`));
  poserFormule_(f.getRange('H1'), colonne('Total sorties', `SUMIF(${demandes}!C1:C, A1:A, ${demandes}!F1:F)`));
  poserFormule_(f.getRange('I1'), colonne('Quantité disponible', 'F1:F + G1:G - H1:H'));
  poserFormule_(f.getRange('J1'), colonne('Statut',
    `IF(I1:I < 0, "🔴 Négatif — vérifier", IF(I1:I = 0, "⛔ Épuisé", ` +
    `IF(I1:I <= ${SEUIL_ALERTE}, "🟠 Faible — à racheter", "🟢 OK")))`));

  styliserEntete_(f, 10, [7, 8, 9, 10]);
  f.setColumnWidth(1, 220);
  f.setColumnWidths(2, 8, 115);
  f.setColumnWidth(10, 170);

  f.getRange('A1').setNote("Nom exact du médicament : c'est ce nom qui apparaît dans les formulaires.");
  f.getRange('B1').setNote('Plus petite unité comptée (comprimé, gélule, sachet, flacon…). Toutes les quantités sont converties dans cette unité.');
  f.getRange('C1').setNote("Combien d'unités de base dans une plaquette. Laisser vide si non applicable.");
  f.getRange('D1').setNote("Combien d'unités de base dans un sachet. Laisser vide si non applicable.");
  f.getRange('E1').setNote("Combien d'unités de base dans un paquet. Laisser vide si non applicable.");
  f.getRange('F1').setNote('Quantité déjà présente au démarrage, en unités de base. Les réceptions suivantes passent par le formulaire de réception (onglet Entrées).');
  f.getRange('G1:J1').setNote('Calculé automatiquement à partir des onglets Entrées et Demandes — ne pas modifier.');

  f.getRange('C2:F').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false)
    .setHelpText('Nombre (0 ou plus). Laisser vide si non applicable.').build());

  // (A non vide) × (condition) : évite AND(…;…) dont le séparateur dépend de la langue du classeur.
  const lignes = f.getRange('A2:J');
  f.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=($A2<>"")*($I2<=0)')
      .setBackground(COULEUR.ROUGE).setRanges([lignes]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=($A2<>"")*($I2<=${SEUIL_ALERTE})`)
      .setBackground(COULEUR.ORANGE).setRanges([lignes]).build(),
  ]);

  proteger_(f.getRange('G:J'), 'colonnes calculées du Stock');
}

function configurerMouvements_(f, libellePersonne, totalStock) {
  retirerProtections_(f);
  f.getRange(1, 1, 1, NB_COL_SAISIE_MOUVEMENT).setValues([['Date', libellePersonne, 'Médicament', 'Forme', 'Quantité']]);
  f.getRange(1, COL_REMARQUE).setValue('Remarque');
  f.getRange('F2:F').clearContent();
  const stock = ref_(ONGLET.STOCK);
  const facteur = col => `IFERROR(VLOOKUP(C1:C, ${stock}!A1:E, ${col}, 0), 0)`;
  const conversion = `IF(D1:D = "Plaquette", ${facteur(3)}, IF(D1:D = "Sachet", ${facteur(4)}, ` +
    `IF(D1:D = "Paquet", ${facteur(5)}, 1)))`;
  poserFormule_(f.getRange('F1'),
    `=ARRAYFORMULA(IF(ROW(C1:C) = 1, "Quantité (unités de base)", IF(C1:C = "", "", E1:E * ${conversion})))`);

  styliserEntete_(f, COL_REMARQUE, [6]);
  f.setColumnWidth(1, 130);
  f.setColumnWidth(2, 170);
  f.setColumnWidth(3, 220);
  f.setColumnWidths(4, 3, 120);
  f.setColumnWidth(7, 360);

  f.getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm');
  f.getRange('C1').setNote('Doit correspondre exactement à un nom de l\'onglet Stock.');
  f.getRange('F1').setNote(`Calculé automatiquement (conversion plaquette/sachet/paquet → unités de base) et additionné dans « ${totalStock} » de l'onglet Stock — ne pas modifier.`);
  f.getRange('G1').setNote('Rempli automatiquement quand quelque chose est à vérifier.');

  f.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(f.getParent().getSheetByName(ONGLET.STOCK).getRange('A2:A'), true)
    .setAllowInvalid(true).setHelpText("Choisir un médicament de l'onglet Stock.").build());
  f.getRange('D2:D').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(FORMES, true).setAllowInvalid(false).build());
  f.getRange('E2:E').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThan(0).setAllowInvalid(false).setHelpText('Nombre supérieur à 0.').build());

  f.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$G2<>""')
      .setBackground(COULEUR.JAUNE).setRanges([f.getRange('A2:G')]).build(),
  ]);

  proteger_(f.getRange('F:F'), `colonne calculée de ${f.getName()}`);
}

function configurerJournal_(f) {
  retirerProtections_(f);
  f.getRange(1, 1, 1, 3).setValues([['ID réponse', 'Formulaire', 'Traitée le']]);
  styliserEntete_(f, 3, []);
  f.getRange('C2:C').setNumberFormat('dd/mm/yyyy hh:mm:ss');
  proteger_(f.getRange('A:C'), 'journal technique (évite de compter deux fois une réponse)');
  f.hideSheet();
}

function configurerTableau_(ss) {
  const f = ss.getSheetByName(ONGLET.TABLEAU);
  retirerProtections_(f);
  f.clear();
  f.setConditionalFormatRules([]);
  f.setHiddenGridlines(true);

  const stock = ref_(ONGLET.STOCK);
  const demandes = ref_(ONGLET.DEMANDES);
  const lien = cle => {
    const form = formulaireExistant_(cle);
    return form ? `=HYPERLINK("${lienCourt_(form)}", "${lienCourt_(form)}")` : '="Pas encore créé"';
  };

  f.getRange('A1').setValue('💊 Gestion des médicaments — COMPASSION')
    .setFontSize(16).setFontWeight('bold').setFontColor(COULEUR.ENTETE);
  f.getRange('A2').setValue('Tout est calculé automatiquement — rien à saisir sur cet onglet.')
    .setFontStyle('italic').setFontColor('#777777');

  f.getRange('A4').setValue('📋 Formulaire de demande (à partager / QR code)');
  poserFormule_(f.getRange('B4'), lien(PROP.FORM_DEMANDE));
  f.getRange('A5').setValue('➕ Formulaire de réception (responsable du stock)');
  poserFormule_(f.getRange('B5'), lien(PROP.FORM_RECEPTION));

  const indicateurs = [
    ['Médicaments suivis', `=COUNTA(${stock}!A2:A)`],
    ['Disponibles (proposés dans le formulaire)', `=COUNTIF(${stock}!I2:I, ">0")`],
    [`Stock faible (1 à ${SEUIL_ALERTE})`, `=COUNTIFS(${stock}!I2:I, ">0", ${stock}!I2:I, "<=${SEUIL_ALERTE}")`],
    ['Épuisés ou négatifs', `=COUNTIFS(${stock}!A2:A, "<>", ${stock}!I2:I, "<=0")`],
    ['Lignes de demande ce mois-ci', `=COUNTIFS(${demandes}!A2:A, ">="&(EOMONTH(TODAY(), -1) + 1))`],
    ['Demandes à vérifier (remarque)', `=COUNTIF(${demandes}!G2:G, "?*")`],
  ];
  indicateurs.forEach(([libelle, formule], i) => {
    f.getRange(7 + i, 1).setValue(libelle);
    poserFormule_(f.getRange(7 + i, 2), formule);
    f.getRange(7 + i, 2).setFontWeight('bold').setHorizontalAlignment('left');
  });

  // Médicaments à racheter : colonnes Médicament (1), Disponible (9), Unité (2) de Stock, triés par quantité.
  f.getRange('A14').setValue('⚠️ À racheter').setFontWeight('bold').setFontColor(COULEUR.ENTETE).setFontSize(12);
  f.getRange('A15:C15').setValues([['Médicament', 'Disponible', 'Unité']]);
  poserFormule_(f.getRange('A16'),
    `=IFERROR(CHOOSECOLS(SORT(FILTER(${stock}!A2:I, ${stock}!A2:A <> "", ${stock}!I2:I <= ${SEUIL_ALERTE}), 9, 1), ` +
    `1, 9, 2), "Aucune alerte 🎉")`);

  f.getRange('E14').setValue('🕒 Dernières demandes').setFontWeight('bold').setFontColor(COULEUR.ENTETE).setFontSize(12);
  f.getRange('E15:I15').setValues([['Date', 'Demandé par', 'Médicament', 'Forme', 'Quantité']]);
  poserFormule_(f.getRange('E16'),
    `=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER(${demandes}!A2:E, ${demandes}!C2:C <> ""), 1, 0), 15, 5), ` +
    `"Aucune demande pour l'instant")`);
  f.getRange('E16:E30').setNumberFormat('dd/mm/yyyy hh:mm');

  [f.getRange('A15:C15'), f.getRange('E15:I15')].forEach(r =>
    r.setFontWeight('bold').setFontColor('#FFFFFF').setBackground(COULEUR.ENTETE));
  f.setColumnWidth(1, 330);
  f.setColumnWidth(2, 260);
  f.setColumnWidth(3, 110);
  f.setColumnWidth(4, 30);
  f.setColumnWidths(5, 5, 140);

  f.protect().setDescription(PREFIXE_PROTECTION + 'tableau de bord (calculé)').setWarningOnly(true);
}

function styliserEntete_(f, nbColonnes, colonnesCalculees) {
  f.setFrozenRows(1);
  f.getRange(1, 1, 1, nbColonnes)
    .setFontWeight('bold').setFontColor('#FFFFFF').setBackground(COULEUR.ENTETE)
    .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
  f.setRowHeight(1, 42);
  colonnesCalculees.forEach(c =>
    f.getRange(2, c, f.getMaxRows() - 1, 1).setBackground(COULEUR.CALCULE).setFontColor('#555555'));
}

// ----------------------------------------------------------------------------
// Formules : séparateur selon la langue du classeur
// ----------------------------------------------------------------------------
// Les formules de ce fichier sont écrites avec des virgules (syntaxe anglaise).
// Un classeur en français attend des points-virgules : sinon Google affiche
// #ERROR! (« Erreur d'analyse de formule »). On teste une fois ce que le
// classeur accepte, puis on adapte chaque formule. Les formules évitent aussi
// tout ce qui change selon la langue : tableaux {…}, TRUE/FALSE, décimales.

let SEPARATEUR_ = null;
const FORMULES_POSEES_ = [];

function poserFormule_(range, formule) {
  const sep = separateurArguments_(range.getSheet().getParent());
  range.setFormula(adapterSeparateur_(formule, sep));
  FORMULES_POSEES_.push(range);
}

function separateurArguments_(ss) {
  if (SEPARATEUR_) return SEPARATEUR_;
  const essai = ss.getSheetByName(ONGLET.JOURNAL).getRange('E1');
  essai.setFormula('=IF(1=1, "ok", "ko")');
  SpreadsheetApp.flush();
  SEPARATEUR_ = essai.getDisplayValue() === 'ok' ? ',' : ';';
  essai.clearContent();
  return SEPARATEUR_;
}

/** Remplace les virgules hors des textes "…" par le séparateur du classeur. */
function adapterSeparateur_(formule, sep) {
  if (sep === ',') return formule;
  let dansTexte = false;
  let resultat = '';
  for (const car of formule) {
    if (car === '"') dansTexte = !dansTexte;
    resultat += !dansTexte && car === ',' ? sep : car;
  }
  return resultat;
}

function verifierFormules_() {
  SpreadsheetApp.flush();
  const refusees = FORMULES_POSEES_
    .filter(r => r.getDisplayValue() === '#ERROR!')
    .map(r => `${r.getSheet().getName()}!${r.getA1Notation()}`);
  if (refusees.length) {
    throw new Error(`Google Sheets refuse ces formules (erreur d'analyse) : ${refusees.join(', ')}. ` +
      `Langue du classeur : ${SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetLocale()}, séparateur essayé : « ${SEPARATEUR_} ».`);
  }
}

function proteger_(range, description) {
  range.protect().setDescription(PREFIXE_PROTECTION + description).setWarningOnly(true);
}

function retirerProtections_(f) {
  [SpreadsheetApp.ProtectionType.RANGE, SpreadsheetApp.ProtectionType.SHEET].forEach(type => {
    f.getProtections(type).forEach(p => {
      if (String(p.getDescription()).indexOf(PREFIXE_PROTECTION) === 0) p.remove();
    });
  });
}

// ----------------------------------------------------------------------------
// Lecture / écriture dans le classeur
// ----------------------------------------------------------------------------

/** Liste des médicaments de Stock avec leur quantité disponible (recalculée). */
function lireStock_(ss) {
  SpreadsheetApp.flush();
  const f = ss.getSheetByName(ONGLET.STOCK);
  const n = derniereLigne_(f, COL_STOCK.NOM, 1);
  if (n < 2) return [];
  return f.getRange(2, 1, n - 1, COL_STOCK.DISPO).getValues()
    .filter(l => String(l[COL_STOCK.NOM - 1]).trim() !== '')
    .map(l => ({
      nom: String(l[COL_STOCK.NOM - 1]).trim(),
      unite: String(l[COL_STOCK.UNITE - 1]).trim(),
      facteurs: {
        Plaquette: nombre_(l[COL_STOCK.PAR_PLAQUETTE - 1]),
        Sachet: nombre_(l[COL_STOCK.PAR_SACHET - 1]),
        Paquet: nombre_(l[COL_STOCK.PAR_PAQUET - 1]),
      },
      dispo: nombre_(l[COL_STOCK.DISPO - 1]),
    }));
}

/** Ajoute des lignes Date/Personne/Médicament/Forme/Quantité (+ Remarque) sans toucher à la colonne formule F. */
function ecrireMouvements_(f, lignes) {
  if (lignes.length === 0) return;
  const premiere = prochaineLigneLibre_(f, NB_COL_SAISIE_MOUVEMENT, lignes.length);
  f.getRange(premiere, 1, lignes.length, NB_COL_SAISIE_MOUVEMENT).setValues(lignes.map(l => l.valeurs));
  f.getRange(premiere, COL_REMARQUE, lignes.length, 1).setValues(lignes.map(l => [l.remarque || '']));
}

/** Ajoute des lignes Médicament…Stock initial (colonnes A à F) dans Stock. */
function ajouterAuStock_(ss, lignes) {
  if (lignes.length === 0) return;
  const f = ss.getSheetByName(ONGLET.STOCK);
  const premiere = prochaineLigneLibre_(f, 1, lignes.length);
  f.getRange(premiere, 1, lignes.length, 6).setValues(lignes);
}

/**
 * Première ligne vide (d'après les nbColonnes premières colonnes) et ajoute
 * des lignes à la feuille si besoin. On n'utilise pas getLastRow()/appendRow :
 * les formules ARRAYFORMULA occupent toute la hauteur de la feuille.
 */
function prochaineLigneLibre_(f, nbColonnes, nbLignes) {
  const premiere = Math.max(derniereLigne_(f, 1, nbColonnes), 1) + 1;
  const manque = premiere + nbLignes - 1 - f.getMaxRows();
  if (manque > 0) f.insertRowsAfter(f.getMaxRows(), manque + 200);
  return premiere;
}

function derniereLigne_(f, colonneDebut, nbColonnes) {
  const valeurs = f.getRange(1, colonneDebut, f.getMaxRows(), nbColonnes).getValues();
  for (let i = valeurs.length - 1; i >= 0; i--) {
    if (valeurs[i].some(v => v !== '' && v !== null)) return i + 1;
  }
  return 0;
}

function idsTraitees_(ss) {
  const f = ss.getSheetByName(ONGLET.JOURNAL);
  const n = f.getLastRow();
  return new Set(n < 2 ? [] : f.getRange(2, 1, n - 1, 1).getValues().map(l => String(l[0])));
}

// ----------------------------------------------------------------------------
// Migration depuis l'ancienne version (à exécuter une seule fois, si besoin)
// ----------------------------------------------------------------------------

/**
 * Copie les médicaments de l'ancien classeur dans le nouvel onglet Stock.
 * Le « Stock initial » de chaque médicament = sa quantité disponible dans
 * l'ancien classeur au moment de l'import. Ne modifie pas l'ancien classeur.
 * Les médicaments déjà présents (même nom) sont ignorés : on peut relancer.
 */
function importerStockAncienneVersion() {
  const resultat = avecVerrou_(() => {
    const ss = classeur_();
    const ancienClasseur = SpreadsheetApp.openById(ANCIENNE_VERSION.CLASSEUR);
    // « Stock », ou « Stock (ancien …) » si « installer » a été lancé dans l'ancien classeur lui-même.
    const ancien = ancienClasseur.getSheets().find(f =>
      (f.getName() === 'Stock' || f.getName().indexOf('Stock (ancien') === 0) &&
      !(ancienClasseur.getId() === ss.getId() && f.getName() === ONGLET.STOCK));
    if (!ancien) throw new Error("Onglet « Stock » introuvable dans l'ancien classeur.");

    const valeurs = ancien.getDataRange().getValues();
    const ligneEntete = valeurs.findIndex(l => String(l[0]).trim() === 'Médicament');
    if (ligneEntete === -1) throw new Error("En-tête « Médicament » introuvable en colonne A de l'ancien Stock.");
    const entetes = valeurs[ligneEntete].map(v => String(v).toLowerCase());
    const col = mot => entetes.findIndex(h => h.indexOf(mot) !== -1);
    const c = {
      unite: col('unité de base'), plaquette: col('plaquette'), sachet: col('sachet'),
      paquet: col('paquet'), initial: col('stock initial'), dispo: col('disponible'),
    };
    const lire = (ligne, index) => (index === -1 ? '' : ligne[index]);

    const existants = new Set(lireStock_(ss).map(m => cle_(m.nom)));
    const aAjouter = [];
    valeurs.slice(ligneEntete + 1).forEach(l => {
      const nom = String(l[0]).trim();
      if (!nom || existants.has(cle_(nom))) return;
      existants.add(cle_(nom));
      const dispo = typeof lire(l, c.dispo) === 'number' ? lire(l, c.dispo) : nombre_(lire(l, c.initial));
      aAjouter.push([nom, lire(l, c.unite), lire(l, c.plaquette), lire(l, c.sachet), lire(l, c.paquet), dispo]);
    });
    ajouterAuStock_(ss, aAjouter);
    synchroniserFormulaires_(ss);
    return aAjouter.length;
  });
  informer_(`${resultat} médicament(s) importé(s) dans l'onglet Stock (stock initial = quantité disponible dans l'ancien classeur).`);
}

/** Ferme les formulaires de l'ancienne version avec un message renvoyant vers les nouveaux. */
function fermerAnciensFormulaires() {
  const nouveaux = {
    [ANCIENNE_VERSION.FORM_DEMANDE]: formulaireExistant_(PROP.FORM_DEMANDE),
    [ANCIENNE_VERSION.FORM_AJOUT]: formulaireExistant_(PROP.FORM_RECEPTION),
  };
  const bilan = Object.keys(nouveaux).map(id => {
    try {
      const ancien = FormApp.openById(id);
      const remplacant = nouveaux[id];
      ancien.setCustomClosedFormMessage('Ce formulaire a été remplacé.' +
        (remplacant ? ' Merci d\'utiliser le nouveau : ' + lienCourt_(remplacant) : ''));
      ancien.setAcceptingResponses(false);
      return `✅ « ${ancien.getTitle()} » fermé.`;
    } catch (err) {
      return `⚠️ Formulaire ${id} : ${err.message}`;
    }
  });
  informer_(bilan.join('\n') +
    "\n\nPensez aussi à supprimer les déclencheurs de l'ancien projet Apps Script (icône réveil « Déclencheurs »).");
}

// ----------------------------------------------------------------------------
// Utilitaires
// ----------------------------------------------------------------------------

function classeur_() {
  const id = prop_(PROP.CLASSEUR);
  if (id) return SpreadsheetApp.openById(id);
  const actif = SpreadsheetApp.getActiveSpreadsheet();
  if (actif) return actif;
  throw new Error("Classeur introuvable : exécutez d'abord la fonction « installer ».");
}

function prop_(cle) {
  return PropertiesService.getScriptProperties().getProperty(cle);
}

function formulaireExistant_(cle) {
  const id = prop_(cle);
  if (!id) return null;
  try {
    return FormApp.openById(id);
  } catch (err) {
    return null; // supprimé ou inaccessible : « installer » en recréera un
  }
}

function lienCourt_(form) {
  try {
    return form.shortenFormUrl(form.getPublishedUrl());
  } catch (err) {
    return form.getPublishedUrl();
  }
}

function trouverItem_(form, type, titre) {
  return form.getItems(type).find(item => item.getTitle() === titre) || null;
}

function reponsesParTitre_(reponse) {
  const r = {};
  reponse.getItemResponses().forEach(ir => {
    const valeur = ir.getResponse();
    if (valeur !== '' && valeur !== null) r[ir.getItem().getTitle().trim()] = valeur;
  });
  return r;
}

function indexStock_(meds) {
  const index = new Map();
  meds.forEach(m => {
    if (!index.has(cle_(m.nom))) index.set(cle_(m.nom), m);
  });
  return index;
}

/** Quantité en unités de base, ou null si la conversion n'est pas renseignée dans Stock. */
function enUnitesDeBase_(med, forme, quantite) {
  if (!(forme in med.facteurs)) return quantite; // « Comprimé / unité »
  const facteur = med.facteurs[forme];
  return facteur > 0 ? quantite * facteur : null;
}

function avecVerrou_(fn) {
  const verrou = LockService.getScriptLock();
  verrou.waitLock(60 * 1000);
  try {
    return fn();
  } finally {
    verrou.releaseLock();
  }
}

function informer_(message) {
  Logger.log(message);
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (err) {
    // Exécuté depuis l'éditeur Apps Script ou un déclencheur : le Journal suffit.
  }
}

function ref_(nomOnglet) {
  return `'${nomOnglet.replace(/'/g, "''")}'`;
}

function cle_(nom) {
  return String(nom).trim().toLowerCase();
}

function nombre_(valeur) {
  if (typeof valeur === 'number') return valeur;
  const n = parseFloat(String(valeur).replace(/\s/g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function arrondi_(n) {
  return Math.round(n * 100) / 100;
}

/** Trie (ordre alphabétique français) et supprime les doublons, sans tenir compte des majuscules. */
function trier_(noms) {
  const vus = new Set();
  return noms
    .filter(nom => {
      if (vus.has(cle_(nom))) return false;
      vus.add(cle_(nom));
      return true;
    })
    .sort((a, b) => a.localeCompare(b, 'fr', { sensitivity: 'base' }));
}

function memesValeurs_(a, b) {
  return a.length === b.length && a.every((v, i) => v === b[i]);
}
