/**
 * ============================================================================
 *  Pharmacie COMPASSION — version Microsoft 365
 *  ÉTAPE 1 : création des listes SharePoint (relançable sans danger)
 * ============================================================================
 *
 *  COMMENT L'EXÉCUTER
 *  1. Ouvrir la page d'accueil du site SharePoint dédié, par exemple
 *     https://<organisation>.sharepoint.com/sites/PharmacieCOMPASSION
 *  2. Appuyer sur F12 → onglet « Console ».
 *  3. Coller TOUT ce fichier, puis Entrée. (La première fois, Edge/Chrome
 *     demandent de taper « allow pasting » ou « autoriser le collage ».)
 *
 *  CE QUE FAIT LE SCRIPT — avec VOS droits sur le site, sans application à
 *  enregistrer et sans rien envoyer ailleurs que sur ce site :
 *  • crée les listes Médicaments, Demandes, Entrées et Administrateurs et
 *    leurs colonnes (les noms affichés sont ceux qu'utilise l'application
 *    Power Apps : ne pas les renommer) ;
 *  • Médicaments : nom unique (pas de doublon), historique des versions
 *    (on voit qui a modifié une quantité), quantité colorée ;
 *  • Demandes : chaque personne ne voit et ne modifie que ses propres
 *    demandes (les Propriétaires du site voient tout) ;
 *  • Entrées et Administrateurs : lecture seule pour les Membres du site,
 *    seuls les Propriétaires peuvent y écrire ;
 *  • vous ajoute comme premier administrateur de l'application.
 *
 *  Si une étape échoue, le message rouge dans la console indique laquelle ;
 *  corrigez puis relancez le script : ce qui existe déjà n'est pas recréé.
 */
(async () => {
  const SEUIL_ALERTE = 10; // même valeur que dans l'application Power Apps

  const FORMAT_STOCK = JSON.stringify({
    $schema: 'https://developer.microsoft.com/json-schemas/sp/v2/column-formatting.schema.json',
    elmType: 'div',
    txtContent: '@currentField',
    style: {
      'font-weight': '600',
      padding: '0 8px',
      'border-radius': '4px',
      color: `=if(@currentField <= 0, '#a80000', if(@currentField <= ${SEUIL_ALERTE}, '#8a3b00', '#1f7a4d'))`,
      'background-color': `=if(@currentField <= 0, '#fde7e9', if(@currentField <= ${SEUIL_ALERTE}, '#fff4ce', '#dff6dd'))`,
    },
  });

  // [type SharePoint, nom interne, nom affiché, attributs XML supplémentaires]
  const MOUVEMENT = (personneInterne, personneAffiche) => [
    ['Number', 'MedicamentID', 'ID médicament', 'Indexed="TRUE"'],
    ['DateTime', 'DateMouvement', 'Date et heure', 'Format="DateTime" Indexed="TRUE"'],
    ['Text', 'Forme', 'Forme', 'MaxLength="50"'],
    ['Number', 'Quantite', 'Quantité', ''],
    ['Number', 'QuantiteBase', 'Quantité (unités de base)', ''],
    ['Text', personneInterne, personneAffiche, 'MaxLength="255"'],
    ['Text', 'Remarque', 'Remarque', 'MaxLength="255"'],
  ];

  const LISTES = [
    {
      url: 'Medicaments',
      titre: 'Médicaments',
      description: "Stock de la pharmacie. La quantité disponible est mise à jour par l'application Power Apps.",
      titreColonne: 'Médicament',
      unique: true,
      versions: true,
      champs: [
        ['Text', 'UniteBase', 'Unité de base', 'MaxLength="100"'],
        ['Number', 'ParPlaquette', 'Unités par plaquette', 'Min="0"'],
        ['Number', 'ParSachet', 'Unités par sachet', 'Min="0"'],
        ['Number', 'ParPaquet', 'Unités par paquet', 'Min="0"'],
        ['Number', 'StockInitial', 'Stock initial', ''],
        ['Number', 'StockActuel', 'Quantité disponible', ''],
      ],
      formatage: { StockActuel: FORMAT_STOCK },
    },
    {
      url: 'Demandes',
      titre: 'Demandes',
      description: "Une ligne par médicament demandé (rempli par l'application).",
      titreColonne: 'Médicament',
      elementsPersonnels: true,
      champs: MOUVEMENT('DemandePar', 'Demandé par'),
      tri: 'DateMouvement',
    },
    {
      url: 'Entrees',
      titre: 'Entrées',
      description: "Réceptions de médicaments (rempli par l'application, réservé aux administrateurs).",
      titreColonne: 'Médicament',
      lectureSeuleMembres: true,
      champs: MOUVEMENT('Responsable', 'Responsable'),
      tri: 'DateMouvement',
    },
    {
      url: 'Administrateurs',
      titre: 'Administrateurs',
      description: "Adresses e-mail (UPN) des personnes qui voient les écrans Réception et Stock dans l'application.",
      titreColonne: 'E-mail',
      lectureSeuleMembres: true,
      champs: [],
    },
  ];

  // --------------------------------------------------------------------------
  const log = (...m) => console.log('%c[Pharmacie]', 'color:#1f7a4d;font-weight:bold', ...m);
  const avertir = (...m) => console.warn('[Pharmacie]', ...m);
  const xml = s => String(s).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const odata = s => String(s).replace(/'/g, "''");

  const ctx = window._spPageContextInfo;
  let web = ctx && ctx.webAbsoluteUrl;
  if (!web) {
    const m = location.pathname.match(/^\/(sites|teams)\/[^/]+/i);
    web = location.origin + (m ? m[0] : '');
  }
  web = web.replace(/\/$/, '');

  let digest = '';
  async function sp(methode, chemin, corps) {
    const entetes = { Accept: 'application/json;odata=verbose', 'X-RequestDigest': digest };
    if (corps !== undefined) entetes['Content-Type'] = 'application/json;odata=verbose';
    if (methode === 'MERGE' || methode === 'DELETE') {
      entetes['X-HTTP-Method'] = methode;
      entetes['IF-MATCH'] = '*';
    }
    const reponse = await fetch(web + chemin, {
      method: methode === 'GET' ? 'GET' : 'POST',
      headers: entetes,
      body: corps === undefined ? undefined : JSON.stringify(corps),
      credentials: 'same-origin',
    });
    if (!reponse.ok) {
      const texte = await reponse.text();
      const erreur = new Error(`${methode} ${chemin} → ${reponse.status} ${texte.slice(0, 400)}`);
      erreur.status = reponse.status;
      throw erreur;
    }
    const texte = await reponse.text();
    return texte ? JSON.parse(texte).d : null;
  }

  async function trouverListe(url) {
    const r = await sp('GET', '/_api/web/lists?$select=Id,Title,HasUniqueRoleAssignments,ListItemEntityTypeFullName,' +
      'RootFolder/ServerRelativeUrl&$expand=RootFolder&$top=5000');
    const fin = '/lists/' + url.toLowerCase();
    return r.results.find(l => l.RootFolder.ServerRelativeUrl.toLowerCase().endsWith(fin)) || null;
  }

  async function preparerListe(def, membres, lecteur) {
    let liste = await trouverListe(def.url);
    if (!liste) {
      await sp('POST', '/_api/web/lists', {
        __metadata: { type: 'SP.List' }, BaseTemplate: 100, Title: def.url,
        Description: def.description, AllowContentTypes: true, ContentTypesEnabled: false,
      });
      liste = await trouverListe(def.url);
      log(`✅ Liste créée : ${def.titre}`);
    } else {
      log(`ℹ️ Liste déjà présente : ${def.titre} (on complète ce qui manque)`);
    }
    const base = `/_api/web/lists(guid'${liste.Id}')`;

    const proprietes = { __metadata: { type: 'SP.List' }, Title: def.titre, Description: def.description };
    if (def.versions) proprietes.EnableVersioning = true;
    await sp('MERGE', base, proprietes);

    // Colonne Titre → nom affiché connu de l'application
    const titre = `${base}/fields/getbyinternalnameortitle('Title')`;
    await sp('MERGE', titre, { __metadata: { type: 'SP.FieldText' }, Title: def.titreColonne });
    if (def.unique) {
      try {
        await sp('MERGE', titre, { __metadata: { type: 'SP.FieldText' }, Indexed: true });
        await sp('MERGE', titre, { __metadata: { type: 'SP.FieldText' }, EnforceUniqueValues: true });
      } catch (e) {
        avertir(`Unicité du nom non activée sur ${def.titre} (doublons déjà présents ?) :`, e.message);
      }
    }

    // Colonnes
    const existants = new Set((await sp('GET', `${base}/fields?$select=InternalName&$top=500`)).results.map(f => f.InternalName));
    for (const [type, nom, affiche, extra] of def.champs) {
      if (existants.has(nom)) continue;
      const schema = `<Field Type="${type}" Name="${nom}" StaticName="${nom}" DisplayName="${xml(affiche)}" ${extra} />`;
      // Options 24 = nom interne imposé (8) + ajout à la vue par défaut (16)
      await sp('POST', `${base}/fields/createfieldasxml`, {
        parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: schema, Options: 24 },
      });
      log(`   + colonne « ${affiche} »`);
    }

    for (const [nom, json] of Object.entries(def.formatage || {})) {
      try {
        await sp('MERGE', `${base}/fields/getbyinternalnameortitle('${nom}')`,
          { __metadata: { type: 'SP.FieldNumber' }, CustomFormatter: json });
      } catch (e) {
        avertir('Mise en couleur de la quantité non appliquée (cosmétique) :', e.message);
      }
    }

    if (def.tri) {
      try {
        await sp('MERGE', `${base}/DefaultView`, {
          __metadata: { type: 'SP.View' },
          ViewQuery: `<OrderBy><FieldRef Name="${def.tri}" Ascending="FALSE" /></OrderBy>`,
        });
      } catch (e) {
        avertir(`Tri par date de la vue ${def.titre} non appliqué (cosmétique) :`, e.message);
      }
    }

    if (def.elementsPersonnels) {
      try {
        await sp('MERGE', base, { __metadata: { type: 'SP.List' }, ReadSecurity: 2, WriteSecurity: 2 });
        log('   🔒 chacun ne voit et ne modifie que ses propres éléments');
      } catch (e) {
        avertir(`À FAIRE À LA MAIN sur ${def.titre} : Paramètres de la liste → Paramètres avancés → ` +
          '« Autorisations au niveau élément » : Lire = « Éléments créés par l\'utilisateur », ' +
          'Créer et modifier = « Éléments créés par l\'utilisateur ».', e.message);
      }
    }

    if (def.lectureSeuleMembres) {
      if (!membres || !lecteur) {
        avertir(`À FAIRE À LA MAIN sur ${def.titre} : groupe Membres introuvable → mettre les Membres en Lecture seule.`);
      } else {
        if (!liste.HasUniqueRoleAssignments) {
          await sp('POST', `${base}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`);
        }
        try {
          await sp('DELETE', `${base}/roleassignments/getbyprincipalid(${membres.Id})`);
        } catch (e) {
          if (e.status !== 404) throw e;
        }
        await sp('POST', `${base}/roleassignments/addroleassignment(principalid=${membres.Id},roledefid=${lecteur.Id})`);
        log(`   🔒 « ${membres.Title} » en lecture seule`);
      }
    }
    return liste;
  }

  try {
    const info = await fetch(web + '/_api/contextinfo', {
      method: 'POST', headers: { Accept: 'application/json;odata=verbose' }, credentials: 'same-origin',
    });
    if (!info.ok) throw new Error(`Impossible de contacter le site ${web} (${info.status}). Êtes-vous bien sur la page du site ?`);
    digest = (await info.json()).d.GetContextWebInformation.FormDigestValue;
    log(`Site : ${web}`);

    let membres = null;
    try {
      membres = await sp('GET', '/_api/web/AssociatedMemberGroup?$select=Id,Title');
    } catch (e) {
      avertir('Groupe « Membres » du site introuvable :', e.message);
    }
    const lecteur = await sp('GET', '/_api/web/roledefinitions/getbytype(2)?$select=Id,Name');

    const listes = {};
    for (const def of LISTES) listes[def.url] = await preparerListe(def, membres, lecteur);

    // Premier administrateur : vous (adresse de connexion = User().Email dans Power Apps)
    const moi = await sp('GET', '/_api/web/currentuser?$select=LoginName,Email,Title');
    const upn = String(moi.LoginName).split('|').pop() || moi.Email;
    const admins = listes.Administrateurs;
    const deja = await sp('GET', `/_api/web/lists(guid'${admins.Id}')/items?$select=Id&$filter=Title eq '${odata(upn)}'`);
    if (deja.results.length === 0) {
      await sp('POST', `/_api/web/lists(guid'${admins.Id}')/items`, {
        __metadata: { type: admins.ListItemEntityTypeFullName }, Title: upn,
      });
      log(`👤 ${moi.Title} (${upn}) ajouté(e) aux administrateurs de l'application`);
    } else {
      log(`👤 ${upn} est déjà administrateur de l'application`);
    }

    log('🎉 Terminé. Listes :');
    console.table(LISTES.map(d => ({ liste: d.titre, adresse: `${web}/Lists/${d.url}` })));
    log("Étape suivante : créer l'application Power Apps (voir README, étape 3). Adresse du site à utiliser : " + web);
  } catch (e) {
    console.error('[Pharmacie] ❌ Arrêt :', e.message);
    console.error('[Pharmacie] Corrigez le problème puis relancez le script (ce qui existe déjà est conservé).');
  }
})();
