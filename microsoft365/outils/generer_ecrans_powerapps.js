/**
 * Génère les écrans Power Apps (format YAML « Coller le code ») dans
 * ../2_ecrans_powerapps/. À relancer après toute modification :
 *     node microsoft365/outils/generer_ecrans_powerapps.js
 *
 * Les formules sont écrites en syntaxe Power Fx « invariante » (virgules,
 * « ; » pour enchaîner), c'est celle qu'attend le collage de code YAML.
 * Les noms de listes et de colonnes doivent correspondre exactement à ceux
 * créés par 1_creer_listes_sharepoint.js.
 */
const fs = require('fs');
const path = require('path');

// Types de contrôles (classiques). Si Power Apps refuse un nom au collage,
// le corriger ici (voir README, étape 3.4) puis relancer ce script.
const T = {
  LABEL: 'Label',
  BOUTON: 'Classic/Button',
  SAISIE: 'Classic/TextInput',
  LISTE: 'Classic/DropDown',
  RECT: 'Rectangle',
};

const SEUIL = 10;
const VERT = 'RGBA(31, 122, 77, 1)';
const FOND = 'RGBA(244, 246, 245, 1)';
const GRIS = 'RGBA(96, 96, 96, 1)';
const ORANGE = 'RGBA(176, 74, 0, 1)';
const BLANC = 'Color.White';
const FORME_UNITE = 'Comprimé / unité';

// Listes SharePoint et colonnes (noms affichés)
const L = { MED: "'Médicaments'", DEM: 'Demandes', ENT: "'Entrées'", ADM: 'Administrateurs' };
const C = {
  NOM: "'Médicament'", UNITE: "'Unité de base'", PLAQ: "'Unités par plaquette'", SACH: "'Unités par sachet'",
  PAQ: "'Unités par paquet'", INIT: "'Stock initial'", DISPO: "'Quantité disponible'",
  ID_MED: "'ID médicament'", DATE: "'Date et heure'", FORME: 'Forme', QTE: "'Quantité'",
  QTE_BASE: "'Quantité (unités de base)'", PAR: "'Demandé par'", RESP: 'Responsable', REM: 'Remarque',
  EMAIL: "'E-mail'",
};

// --------------------------------------------------------------------------
// Petits constructeurs
// --------------------------------------------------------------------------
const ctl = (nom, type, props) => ({ nom, type, props });
const txt = s => `"${s.replace(/"/g, '""')}"`; // texte Power Fx

function bandeau(p, titre, retour) {
  const liste = [
    ctl(`rect${p}Bandeau`, T.RECT, { X: '0', Y: '0', Width: 'Parent.Width', Height: '90', Fill: VERT }),
    ctl(`lbl${p}Titre`, T.LABEL, {
      X: retour ? '90' : '20', Y: '15', Width: `Parent.Width - ${retour ? 110 : 40}`, Height: '60',
      Text: txt(titre), Color: BLANC, Size: '20', FontWeight: 'FontWeight.Bold',
    }),
  ];
  if (retour) {
    liste.push(ctl(`btn${p}Retour`, T.BOUTON, {
      X: '15', Y: '20', Width: '60', Height: '50', Text: txt('←'), OnSelect: 'Back()',
      Fill: 'RGBA(255, 255, 255, 0.15)', Color: BLANC, Size: '20',
    }));
  }
  return liste;
}

const etiquette = (nom, texte, y, extra = {}) => ctl(nom, T.LABEL, {
  X: '20', Y: String(y), Width: 'Parent.Width - 40', Height: '30', Text: texte, Size: '14',
  FontWeight: 'FontWeight.Bold', Color: GRIS, ...extra,
});

const boutonPrincipal = (nom, texte, y, onSelect, extra = {}) => ctl(nom, T.BOUTON, {
  X: '20', Y: y, Width: 'Parent.Width - 40', Height: '65', Text: texte, OnSelect: onSelect,
  Fill: VERT, Color: BLANC, Size: '17', FontWeight: 'FontWeight.Bold', ...extra,
});

/** Formes proposées : uniquement celles dont la conversion est connue (F = unités de base). */
const tableFormes = (fPlaquette, fSachet, fPaquet) => `Filter(
    Table(
        {Value: "${FORME_UNITE}", F: 1},
        {Value: "Plaquette", F: ${fPlaquette}},
        {Value: "Sachet", F: ${fSachet}},
        {Value: "Paquet", F: ${fPaquet}}
    ),
    F > 0
)`;

const enregistrementCatalogue = `{
        Value: ThisRecord.${C.NOM},
        Id: ThisRecord.ID,
        Dispo: Coalesce(ThisRecord.${C.DISPO}, 0),
        Unite: ThisRecord.${C.UNITE},
        ParPlaquette: ThisRecord.${C.PLAQ},
        ParSachet: ThisRecord.${C.SACH},
        ParPaquet: ThisRecord.${C.PAQ}
    }`;

// --------------------------------------------------------------------------
// Écran d'accueil
// --------------------------------------------------------------------------
function ecranAccueil() {
  return {
    nom: 'EcranAccueil',
    props: {
      Fill: FOND,
      OnVisible: `Set(varAdmin, !IsBlank(LookUp(${L.ADM}, ${C.EMAIL} = User().Email)))`,
    },
    enfants: [
      ...bandeau('Acc', '💊 Pharmacie COMPASSION', false),
      ctl('lblAccBonjour', T.LABEL, {
        X: '20', Y: '120', Width: 'Parent.Width - 40', Height: '50',
        Text: '"Bonjour " & User().FullName', Size: '20', FontWeight: 'FontWeight.Semibold', Color: VERT,
      }),
      ctl('lblAccQuestion', T.LABEL, {
        X: '20', Y: '170', Width: 'Parent.Width - 40', Height: '40',
        Text: txt('Que voulez-vous faire ?'), Size: '15', Color: GRIS,
      }),
      boutonPrincipal('btnAccDemander', txt('📋  Demander un médicament'), '230',
        'Navigate(EcranDemande, ScreenTransition.Cover)', { Height: '90', Size: '19' }),
      boutonPrincipal('btnAccReception', txt('➕  Réception / nouveau médicament'), '340',
        'Navigate(EcranReception, ScreenTransition.Cover)',
        { Height: '90', Size: '17', Visible: 'varAdmin', Fill: BLANC, Color: VERT, BorderColor: VERT }),
      boutonPrincipal('btnAccStock', txt('📊  Stock et tableau de bord'), '450',
        'Navigate(EcranStock, ScreenTransition.Cover)',
        { Height: '90', Size: '17', Visible: 'varAdmin', Fill: BLANC, Color: VERT, BorderColor: VERT }),
      ctl('lblAccPied', T.LABEL, {
        X: '20', Y: 'Parent.Height - 80', Width: 'Parent.Width - 40', Height: '60',
        Text: txt('Le cahier papier reste obligatoire : remplissez-le avant de prendre un médicament.'),
        Size: '12', Color: GRIS, Align: 'Align.Center',
      }),
    ],
  };
}

// --------------------------------------------------------------------------
// Écran Demande (tout le monde)
// --------------------------------------------------------------------------
const NB_LIGNES = 4;
const HAUTEUR_LIGNE = 195;
const Y_LIGNES = 200;

function ecranDemande() {
  const resets = [];
  const lignes = [];
  const collecte = [];
  const retirer = [];

  for (let i = 1; i <= NB_LIGNES; i++) {
    const y = Y_LIGNES + (i - 1) * HAUTEUR_LIGNE;
    const visible = `varNbLignes >= ${i}`;
    const dd = `ddDemMed${i}`;
    const forme = `ddDemForme${i}`;
    const qte = `txtDemQte${i}`;
    resets.push(`Reset(${dd}); Reset(${forme}); Reset(${qte})`);
    if (i > 1) retirer.push(`${i}, Reset(${dd}); Reset(${forme}); Reset(${qte})`);

    lignes.push(
      etiquette(`lblDemMed${i}`, txt(`Médicament ${i}`), y, { Visible: visible }),
      ctl(dd, T.LISTE, {
        X: '20', Y: String(y + 32), Width: 'Parent.Width - 40', Height: '50', Size: '15',
        Items: 'colDispo', Default: '""', AllowEmptySelection: 'true', Visible: visible,
      }),
      ctl(forme, T.LISTE, {
        X: '20', Y: String(y + 90), Width: 'Parent.Width - 200', Height: '50', Size: '15',
        Items: tableFormes(`${dd}.Selected.ParPlaquette`, `${dd}.Selected.ParSachet`, `${dd}.Selected.ParPaquet`),
        Default: txt(FORME_UNITE), Visible: visible,
      }),
      ctl(qte, T.SAISIE, {
        X: 'Parent.Width - 170', Y: String(y + 90), Width: '150', Height: '50', Size: '15',
        Default: '""', HintText: txt('Quantité'), Format: 'TextFormat.Number', Visible: visible,
      }),
      ctl(`lblDemInfo${i}`, T.LABEL, {
        X: '20', Y: String(y + 145), Width: 'Parent.Width - 40', Height: '40', Size: '12', Visible: visible,
        Text: `If(
    IsBlank(${dd}.Selected.Value),
    "",
    "Disponible : " & ${dd}.Selected.Dispo & " " & ${dd}.Selected.Unite &
    If(
        Coalesce(Value(${qte}.Text), 0) * Coalesce(${forme}.Selected.F, 0) > ${dd}.Selected.Dispo,
        "   ⚠️ plus que le stock disponible",
        ""
    )
)`,
        Color: `If(Coalesce(Value(${qte}.Text), 0) * Coalesce(${forme}.Selected.F, 0) > Coalesce(${dd}.Selected.Dispo, 0), ${ORANGE}, ${GRIS})`,
      }),
    );
    collecte.push(`If(
    varNbLignes >= ${i} && !IsBlank(${dd}.Selected.Value),
    Collect(colLignes, {Id: ${dd}.Selected.Id, Nom: ${dd}.Selected.Value, Forme: ${forme}.Selected.Value, Facteur: ${forme}.Selected.F, Qte: Value(${qte}.Text)})
);`);
  }

  const yBoutons = `${Y_LIGNES} + varNbLignes * ${HAUTEUR_LIGNE}`;

  const envoyer = `Set(varEnvoiEnCours, true);
Clear(colLignes);
${collecte.join('\n')}
If(
    IsBlank(Trim(txtDemNom.Text)),
    Notify("Indiquez votre nom.", NotificationType.Error),
    IsEmpty(colLignes),
    Notify("Choisissez au moins un médicament.", NotificationType.Error),
    !IsEmpty(Filter(colLignes, Coalesce(Qte, 0) <= 0)),
    Notify("Indiquez une quantité supérieure à 0 pour chaque médicament.", NotificationType.Error),
    Refresh(${L.MED});
    IfError(
        // Étape 1 - une ligne par médicament dans Demandes, avec une remarque si le stock ne suffit pas
        ForAll(
            colLignes As Ligne,
            With(
                {
                    med: LookUp(${L.MED}, ID = Ligne.Id),
                    total: Sum(Filter(colLignes, Id = Ligne.Id), Qte * Facteur)
                },
                Patch(
                    ${L.DEM},
                    Defaults(${L.DEM}),
                    {
                        ${C.NOM}: Ligne.Nom,
                        ${C.ID_MED}: Ligne.Id,
                        ${C.DATE}: Now(),
                        ${C.FORME}: Ligne.Forme,
                        ${C.QTE}: Ligne.Qte,
                        ${C.QTE_BASE}: Ligne.Qte * Ligne.Facteur,
                        ${C.PAR}: Trim(txtDemNom.Text),
                        ${C.REM}: If(
                            total > Coalesce(med.${C.DISPO}, 0),
                            "⚠️ Stock insuffisant : il restait " & Coalesce(med.${C.DISPO}, 0) & " " & med.${C.UNITE},
                            ""
                        )
                    }
                )
            )
        );
        // Étape 2 - décompte du stock, une seule fois par médicament même s'il apparaît sur plusieurs lignes
        ForAll(
            Distinct(colLignes, Id) As Choix,
            With(
                {fiche: LookUp(${L.MED}, ID = Choix.Value)},
                Patch(
                    ${L.MED},
                    fiche,
                    {${C.DISPO}: Coalesce(fiche.${C.DISPO}, 0) - Sum(Filter(colLignes, Id = Choix.Value), Qte * Facteur)}
                )
            )
        ),
        Notify("Erreur lors de l'enregistrement : " & FirstError.Message, NotificationType.Error),
        Notify("✅ Demande enregistrée, le stock est mis à jour. Merci !", NotificationType.Success);
        Back()
    )
);
Set(varEnvoiEnCours, false)`;

  return {
    nom: 'EcranDemande',
    props: {
      Fill: FOND,
      OnVisible: `Refresh(${L.MED});
ClearCollect(
    colDispo,
    ForAll(
        Sort(Filter(${L.MED}, ${C.DISPO} > 0), ${C.NOM}),
        ${enregistrementCatalogue}
    )
);
Set(varNbLignes, 1);
Set(varEnvoiEnCours, false);
Reset(txtDemNom);
${resets.join(';\n')}`,
    },
    enfants: [
      ...bandeau('Dem', '📋 Demande de médicaments', true),
      etiquette('lblDemNom', txt('Votre nom'), 105),
      ctl('txtDemNom', T.SAISIE, {
        X: '20', Y: '138', Width: 'Parent.Width - 40', Height: '50', Size: '15', Default: 'User().FullName',
      }),
      ...lignes,
      ctl('btnDemAjouter', T.BOUTON, {
        X: '20', Y: yBoutons, Width: '(Parent.Width - 60) / 2', Height: '50', Size: '14',
        Text: txt('+ Ajouter un médicament'), OnSelect: 'Set(varNbLignes, varNbLignes + 1)',
        Visible: `varNbLignes < ${NB_LIGNES}`, Fill: BLANC, Color: VERT, BorderColor: VERT,
      }),
      ctl('btnDemRetirer', T.BOUTON, {
        X: '40 + (Parent.Width - 60) / 2', Y: yBoutons, Width: '(Parent.Width - 60) / 2', Height: '50', Size: '14',
        Text: txt('− Retirer le dernier'),
        OnSelect: `Switch(varNbLignes, ${retirer.join(', ')});\nSet(varNbLignes, varNbLignes - 1)`,
        Visible: 'varNbLignes > 1', Fill: BLANC, Color: GRIS, BorderColor: GRIS,
      }),
      boutonPrincipal('btnDemEnvoyer',
        `If(varEnvoiEnCours, "Envoi en cours…", "Envoyer la demande")`, `${yBoutons} + 65`, envoyer,
        { DisplayMode: 'If(varEnvoiEnCours, DisplayMode.Disabled, DisplayMode.Edit)' }),
    ],
  };
}

// --------------------------------------------------------------------------
// Écran Réception (administrateurs)
// --------------------------------------------------------------------------
function ecranReception() {
  const nouveau = 'ddRecMed.Selected.Id = 0';
  const choisi = '!IsBlank(ddRecMed.Selected.Value)';
  const yBloc = off => `If(${nouveau}, ${580 + off}, ${295 + off})`;

  const enregistrer = `Set(varEnvoiEnCours, true);
With(
    {
        estNouveau: ${nouveau},
        nomNouveau: Trim(txtRecNom.Text),
        qte: Value(txtRecQte.Text),
        facteur: Coalesce(ddRecForme.Selected.F, 0)
    },
    If(
        IsBlank(ddRecMed.Selected.Value),
        Notify("Choisissez un médicament.", NotificationType.Error),
        IsBlank(Trim(txtRecResp.Text)),
        Notify("Indiquez le nom du responsable.", NotificationType.Error),
        estNouveau && IsBlank(nomNouveau),
        Notify("Indiquez le nom du nouveau médicament.", NotificationType.Error),
        estNouveau && IsBlank(Trim(txtRecUnite.Text)),
        Notify("Indiquez l'unité de base (comprimé, gélule, sachet…).", NotificationType.Error),
        estNouveau && !IsBlank(LookUp(${L.MED}, ${C.NOM} = nomNouveau)),
        Notify("« " & nomNouveau & " » existe déjà : choisissez-le dans la liste.", NotificationType.Error),
        !estNouveau && Coalesce(qte, 0) <= 0,
        Notify("Indiquez une quantité reçue supérieure à 0.", NotificationType.Error),
        Coalesce(qte, 0) < 0,
        Notify("La quantité ne peut pas être négative.", NotificationType.Error),
        IfError(
            If(
                estNouveau,
                // Nouveau médicament : ligne dans Médicaments + quantité de départ dans Entrées
                With(
                    {
                        cree: Patch(
                            ${L.MED},
                            Defaults(${L.MED}),
                            {
                                ${C.NOM}: nomNouveau,
                                ${C.UNITE}: Trim(txtRecUnite.Text),
                                ${C.PLAQ}: Value(txtRecPlaquette.Text),
                                ${C.SACH}: Value(txtRecSachet.Text),
                                ${C.PAQ}: Value(txtRecPaquet.Text),
                                ${C.INIT}: 0,
                                ${C.DISPO}: Coalesce(qte, 0) * facteur
                            }
                        )
                    },
                    If(
                        Coalesce(qte, 0) > 0,
                        Patch(
                            ${L.ENT},
                            Defaults(${L.ENT}),
                            {
                                ${C.NOM}: cree.${C.NOM},
                                ${C.ID_MED}: cree.ID,
                                ${C.DATE}: Now(),
                                ${C.FORME}: ddRecForme.Selected.Value,
                                ${C.QTE}: qte,
                                ${C.QTE_BASE}: qte * facteur,
                                ${C.RESP}: Trim(txtRecResp.Text),
                                ${C.REM}: "Stock de départ (nouveau médicament)"
                            }
                        )
                    )
                ),
                // Réapprovisionnement d'un médicament existant
                With(
                    {med: LookUp(${L.MED}, ID = ddRecMed.Selected.Id)},
                    Patch(
                        ${L.ENT},
                        Defaults(${L.ENT}),
                        {
                            ${C.NOM}: med.${C.NOM},
                            ${C.ID_MED}: med.ID,
                            ${C.DATE}: Now(),
                            ${C.FORME}: ddRecForme.Selected.Value,
                            ${C.QTE}: qte,
                            ${C.QTE_BASE}: qte * facteur,
                            ${C.RESP}: Trim(txtRecResp.Text),
                            ${C.REM}: ""
                        }
                    );
                    Patch(${L.MED}, med, {${C.DISPO}: Coalesce(med.${C.DISPO}, 0) + qte * facteur})
                )
            ),
            Notify("Erreur lors de l'enregistrement : " & FirstError.Message, NotificationType.Error),
            Notify("✅ Réception enregistrée, le stock est mis à jour.", NotificationType.Success);
            Back()
        )
    )
);
Set(varEnvoiEnCours, false)`;

  const facteurSaisi = (nom, idx, indice) => ctl(nom, T.SAISIE, {
    X: `${20 + 10 * idx} + ${idx} * (Parent.Width - 60) / 3`, Y: '515', Width: '(Parent.Width - 60) / 3', Height: '50',
    Size: '15', Default: '""', HintText: txt(indice), Format: 'TextFormat.Number', Visible: nouveau,
  });

  return {
    nom: 'EcranReception',
    props: {
      Fill: FOND,
      OnVisible: `Refresh(${L.MED});
ClearCollect(
    colReception,
    {Value: "➕ Nouveau médicament", Id: 0, Dispo: 0, Unite: "", ParPlaquette: 0, ParSachet: 0, ParPaquet: 0}
);
Collect(
    colReception,
    ForAll(
        Sort(${L.MED}, ${C.NOM}),
        ${enregistrementCatalogue}
    )
);
Set(varEnvoiEnCours, false);
Reset(txtRecResp); Reset(ddRecMed); Reset(txtRecNom); Reset(txtRecUnite);
Reset(txtRecPlaquette); Reset(txtRecSachet); Reset(txtRecPaquet);
Reset(ddRecForme); Reset(txtRecQte)`,
    },
    enfants: [
      ...bandeau('Rec', '➕ Réception de médicaments', true),
      etiquette('lblRecResp', txt('Responsable'), 105),
      ctl('txtRecResp', T.SAISIE, {
        X: '20', Y: '138', Width: 'Parent.Width - 40', Height: '50', Size: '15', Default: 'User().FullName',
      }),
      etiquette('lblRecMed', txt('Médicament reçu'), 200),
      ctl('ddRecMed', T.LISTE, {
        X: '20', Y: '232', Width: 'Parent.Width - 40', Height: '50', Size: '15',
        Items: 'colReception', Default: '""', AllowEmptySelection: 'true',
      }),
      etiquette('lblRecNom', txt('Nom du nouveau médicament'), 295, { Visible: nouveau }),
      ctl('txtRecNom', T.SAISIE, {
        X: '20', Y: '327', Width: 'Parent.Width - 40', Height: '50', Size: '15', Default: '""',
        HintText: txt('Ex. Paracétamol 500 mg'), Visible: nouveau,
      }),
      etiquette('lblRecUnite', txt('Unité de base (la plus petite unité comptée)'), 385, { Visible: nouveau }),
      ctl('txtRecUnite', T.SAISIE, {
        X: '20', Y: '417', Width: 'Parent.Width - 40', Height: '50', Size: '15', Default: '""',
        HintText: txt('comprimé, gélule, sachet, flacon…'), Visible: nouveau,
      }),
      etiquette('lblRecFacteurs', txt('Unités de base par plaquette / sachet / paquet (vide si non applicable)'), 475,
        { Visible: nouveau, Size: '12', Height: '35' }),
      facteurSaisi('txtRecPlaquette', 0, 'par plaquette'),
      facteurSaisi('txtRecSachet', 1, 'par sachet'),
      facteurSaisi('txtRecPaquet', 2, 'par paquet'),
      etiquette('lblRecFormeQte', txt('Forme et quantité reçues'), 0, { Y: yBloc(0), Visible: choisi }),
      ctl('ddRecForme', T.LISTE, {
        X: '20', Y: yBloc(32), Width: 'Parent.Width - 200', Height: '50', Size: '15',
        Items: tableFormes(
          `If(${nouveau}, Value(txtRecPlaquette.Text), ddRecMed.Selected.ParPlaquette)`,
          `If(${nouveau}, Value(txtRecSachet.Text), ddRecMed.Selected.ParSachet)`,
          `If(${nouveau}, Value(txtRecPaquet.Text), ddRecMed.Selected.ParPaquet)`),
        Default: txt(FORME_UNITE), Visible: choisi,
      }),
      ctl('txtRecQte', T.SAISIE, {
        X: 'Parent.Width - 170', Y: yBloc(32), Width: '150', Height: '50', Size: '15', Default: '""',
        HintText: txt('Quantité'), Format: 'TextFormat.Number', Visible: choisi,
      }),
      ctl('lblRecInfo', T.LABEL, {
        X: '20', Y: yBloc(90), Width: 'Parent.Width - 40', Height: '45', Size: '12', Color: GRIS, Visible: choisi,
        Text: `If(
    ${nouveau},
    "Le médicament sera ajouté au stock avec cette quantité de départ.",
    "Stock actuel : " & ddRecMed.Selected.Dispo & " " & ddRecMed.Selected.Unite &
    "   →   après réception : " &
    (ddRecMed.Selected.Dispo + Coalesce(Value(txtRecQte.Text), 0) * Coalesce(ddRecForme.Selected.F, 0)) &
    " " & ddRecMed.Selected.Unite
)`,
      }),
      boutonPrincipal('btnRecEnregistrer',
        `If(varEnvoiEnCours, "Enregistrement…", "Enregistrer la réception")`, yBloc(145), enregistrer,
        { Visible: choisi, DisplayMode: 'If(varEnvoiEnCours, DisplayMode.Disabled, DisplayMode.Edit)' }),
    ],
  };
}

// --------------------------------------------------------------------------
// Écran Stock / tableau de bord (administrateurs)
// --------------------------------------------------------------------------
function ecranStock() {
  const tuile = (nom, idx, valeur, libelle, couleur) => ctl(nom, T.LABEL, {
    X: `${20 + (idx % 2) * 10} + ${idx % 2} * (Parent.Width - 50) / 2`,
    Y: String(105 + Math.floor(idx / 2) * 85), Width: '(Parent.Width - 50) / 2', Height: '75',
    Text: `${valeur} & Char(10) & "${libelle}"`, Size: '14', FontWeight: 'FontWeight.Semibold',
    Align: 'Align.Center', Fill: BLANC, Color: couleur,
  });
  const zone = (nom, y, hauteur, texte) => ctl(nom, T.LABEL, {
    X: '20', Y: String(y), Width: 'Parent.Width - 40', Height: String(hauteur), Text: texte, Size: '12',
    Fill: BLANC, Color: 'RGBA(40, 40, 40, 1)', VerticalAlign: 'VerticalAlign.Top', Overflow: 'Overflow.Scroll',
    PaddingLeft: '10', PaddingTop: '8',
  });
  const titre = (nom, texte, y) => etiquette(nom, txt(texte), y, { Color: VERT, Size: '15' });

  const recalculer = `ClearCollect(colRecalcul, ${L.MED});
IfError(
    ForAll(
        colRecalcul As Med,
        Patch(
            ${L.MED},
            LookUp(${L.MED}, ID = Med.ID),
            {
                ${C.DISPO}:
                    Coalesce(Med.${C.INIT}, 0) +
                    Sum(Filter(${L.ENT}, ${C.ID_MED} = Med.ID), ${C.QTE_BASE}) -
                    Sum(Filter(${L.DEM}, ${C.ID_MED} = Med.ID), ${C.QTE_BASE})
            }
        )
    ),
    Notify("Erreur pendant le recalcul : " & FirstError.Message, NotificationType.Error),
    Notify("✅ Stock recalculé à partir de l'historique (Stock initial + Entrées − Demandes).", NotificationType.Success)
);
Refresh(${L.MED})`;

  return {
    nom: 'EcranStock',
    props: { Fill: FOND, OnVisible: `Refresh(${L.MED}); Refresh(${L.DEM})` },
    enfants: [
      ...bandeau('Stk', '📊 Stock et tableau de bord', true),
      tuile('lblStkSuivis', 0, `CountRows(${L.MED})`, 'médicaments suivis', VERT),
      tuile('lblStkDispo', 1, `CountRows(Filter(${L.MED}, ${C.DISPO} > 0))`, 'disponibles', VERT),
      tuile('lblStkFaible', 2, `CountRows(Filter(${L.MED}, ${C.DISPO} > 0 && ${C.DISPO} <= ${SEUIL}))`,
        `stock faible (≤ ${SEUIL})`, ORANGE),
      tuile('lblStkEpuise', 3, `CountRows(Filter(${L.MED}, ${C.DISPO} <= 0))`, 'épuisés ou négatifs',
        'RGBA(168, 0, 0, 1)'),
      ctl('btnStkRecalculer', T.BOUTON, {
        X: '20', Y: '280', Width: 'Parent.Width - 40', Height: '45', Size: '13',
        Text: txt('🔄 Recalculer le stock depuis l\'historique'), OnSelect: recalculer,
        Fill: BLANC, Color: VERT, BorderColor: VERT,
      }),
      titre('lblStkTitreAlertes', '⚠️ À racheter', 335),
      zone('lblStkAlertes', 368, 200, `If(
    IsEmpty(Filter(${L.MED}, ${C.DISPO} <= ${SEUIL})),
    "Aucune alerte 🎉",
    Concat(
        Sort(Filter(${L.MED}, ${C.DISPO} <= ${SEUIL}), ${C.DISPO}),
        If(${C.DISPO} < 0, "🔴 ", ${C.DISPO} = 0, "⛔ ", "🟠 ") &
        ${C.NOM} & " — " & ${C.DISPO} & " " & ${C.UNITE},
        Char(10)
    )
)`),
      titre('lblStkTitreStock', '📦 Tout le stock', 578),
      zone('lblStkStock', 611, 220, `Concat(
    Sort(${L.MED}, ${C.NOM}),
    ${C.NOM} & " — " & Coalesce(${C.DISPO}, 0) & " " & ${C.UNITE},
    Char(10)
)`),
      titre('lblStkTitreDemandes', '🕒 Dernières demandes', 841),
      zone('lblStkDemandes', 874, 240, `Concat(
    FirstN(Sort(${L.DEM}, ${C.DATE}, SortOrder.Descending), 20),
    Text(${C.DATE}, "dd/mm hh:mm") & " · " & ${C.PAR} & " · " & ${C.NOM} &
    " × " & ${C.QTE} & " " & Lower(${C.FORME}) & If(IsBlank(${C.REM}), "", "  ⚠️"),
    Char(10)
)`),
    ],
  };
}

// --------------------------------------------------------------------------
// Écran de test (vérifie que le collage et les noms de contrôles fonctionnent)
// --------------------------------------------------------------------------
function ecranTest() {
  return {
    nom: 'EcranTest',
    props: { Fill: FOND },
    enfants: [
      ctl('lblTestCollage', T.LABEL, { X: '20', Y: '20', Width: '500', Height: '40', Text: txt('Le collage fonctionne ✔') }),
      ctl('btnTestCollage', T.BOUTON, { X: '20', Y: '80', Width: '300', Height: '50', Text: txt('Bouton') }),
      ctl('txtTestCollage', T.SAISIE, { X: '20', Y: '150', Width: '300', Height: '50', Default: '""' }),
      ctl('ddTestCollage', T.LISTE, { X: '20', Y: '220', Width: '300', Height: '50', Items: '["A", "B"]' }),
    ],
  };
}

// --------------------------------------------------------------------------
// Sérialisation YAML
// --------------------------------------------------------------------------
function formule(cle, valeur, indent) {
  const f = '=' + valeur;
  // La grammaire YAML de Power Fx interdit « : » et « # » dans une formule sur une ligne.
  if (/[:#\n]/.test(f) || f.length > 70) {
    const lignes = f.split('\n').map(l => `${indent}  ${l}`.replace(/\s+$/, ''));
    return `${indent}${cle}: |-\n${lignes.join('\n')}`;
  }
  return `${indent}${cle}: ${f}`;
}

function controleYaml(c, indent) {
  const lignes = [`${indent}- ${c.nom}:`, `${indent}    Control: ${c.type}`, `${indent}    Properties:`];
  for (const [cle, valeur] of Object.entries(c.props)) lignes.push(formule(cle, valeur, `${indent}      `));
  return lignes.join('\n');
}

function ecranYaml(e) {
  const lignes = ['Screens:', `  ${e.nom}:`, '    Properties:'];
  for (const [cle, valeur] of Object.entries(e.props)) lignes.push(formule(cle, valeur, '      '));
  lignes.push('    Children:');
  for (const c of e.enfants) lignes.push(controleYaml(c, '      '));
  return lignes.join('\n') + '\n';
}

const sortie = path.join(__dirname, '..', '2_ecrans_powerapps');
fs.mkdirSync(sortie, { recursive: true });
const fichiers = [
  ['0_EcranTest.yaml', ecranTest()],
  ['1_EcranDemande.yaml', ecranDemande()],
  ['2_EcranReception.yaml', ecranReception()],
  ['3_EcranStock.yaml', ecranStock()],
  ['4_EcranAccueil.yaml', ecranAccueil()],
];
const noms = new Set();
for (const [fichier, ecran] of fichiers) {
  for (const c of ecran.enfants) {
    if (noms.has(c.nom)) throw new Error(`Nom de contrôle en double : ${c.nom}`);
    noms.add(c.nom);
  }
  fs.writeFileSync(path.join(sortie, fichier), ecranYaml(ecran), 'utf8');
  console.log(`${fichier} : ${ecran.enfants.length} contrôles`);
}
