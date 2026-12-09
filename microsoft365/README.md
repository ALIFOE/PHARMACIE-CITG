# Pharmacie COMPASSION — version Microsoft 365

C'est la même application que la version Google, mais **les données restent
dans le Microsoft 365 de l'organisation** (SharePoint). Chacun se connecte
avec son compte professionnel (Active Directory), et l'accès est coupé
automatiquement quand un compte est désactivé.

| Rôle | Version Google | Version Microsoft 365 |
|---|---|---|
| Demander un médicament | Google Forms | Application **Power Apps**, écran Demande |
| Réception / nouveau médicament | Google Forms | Application Power Apps, écran Réception (admins) |
| Stock, demandes, entrées | Onglets Google Sheets | **Listes SharePoint** Médicaments, Demandes, Entrées |
| Tableau de bord | Onglet Tableau de bord | Écran Stock de l'application + listes SharePoint |
| Automatisation | Apps Script | Formules de l'application (aucun script serveur) |

**Fonctions identiques à la version Google**

- **La liste déroulante ne propose que les médicaments en stock.** Elle est
  lue en direct à chaque ouverture de l'écran : il n'y a pas de délai de
  synchronisation.
- **On peut demander jusqu'à 4 médicaments à la fois.** Les formes possibles
  sont comprimé/unité, plaquette, sachet et paquet. La conversion en unités de
  base est automatique, et l'application ne propose que les formes dont la
  conversion est connue.
- **Chaque demande décompte le stock immédiatement.** Si la demande dépasse le
  stock, l'application affiche un avertissement avant l'envoi. La demande est
  quand même enregistrée, avec la remarque « Stock insuffisant ».
- **Réception** : on réapprovisionne un médicament existant ou on en déclare un
  nouveau. Les doublons sont refusés.
- **Tableau de bord** : chiffres clés, médicaments à racheter, tout le stock et
  dernières demandes.
- **Bouton « Recalculer le stock »** : il recalcule chaque stock à partir de
  l'historique (Stock initial + Entrées − Demandes). C'est l'équivalent des
  formules de la version Google : après une correction faite à la main dans
  une liste, un clic remet tout d'aplomb.

**Ce qui est en plus par rapport à Google**

- **Le nom est connu automatiquement.** Il est pré-rempli à partir du compte
  professionnel.
- **Le bouton d'envoi se bloque pendant l'enregistrement.** Un double clic ne
  crée donc pas de double demande.
- **Chacun ne voit que ses propres demandes.** Les administrateurs voient tout.
- **Les modifications du stock sont tracées.** L'historique des versions de
  SharePoint indique qui a changé quoi, et quand.

---

## Avant de commencer : à vérifier avec l'IT

1. **Licence Microsoft 365 incluant Power Apps.** C'est le cas des offres
   E1, E3, E5, Business Basic, Standard et Premium. L'application n'utilise
   que les connecteurs standard (SharePoint) : aucune licence Power Apps
   payante n'est nécessaire.
2. **Droit de créer un site SharePoint.** Sinon, l'IT le crée pour vous
   (étape 1).
3. **Power Apps est autorisé** et le connecteur SharePoint n'est pas bloqué
   par une stratégie de données (DLP).

## Installation (environ 45 minutes, une seule fois)

### Étape 1 — Créer le site SharePoint

1. Sur la page d'accueil SharePoint, cliquez sur **+ Créer un site**, puis
   **Site de communication**. Nommez-le par exemple « Pharmacie COMPASSION ».
   Un site de communication évite de créer une équipe Teams et une boîte
   mail de groupe.
2. Ouvrez **⚙️ Paramètres → Autorisations de site** et répartissez les
   personnes en deux groupes :
   - **Propriétaires** : les responsables du stock (les administrateurs) ;
   - **Membres** : tout le personnel qui peut demander des médicaments.
     Ajoutez « Tout le monde sauf les utilisateurs externes », ou le groupe
     AD du personnel.

   Ne mettez pas le personnel dans **Visiteurs** : ce groupe ne peut rien
   enregistrer.

### Étape 2 — Créer les listes (2 minutes)

1. Ouvrez la page d'accueil du nouveau site.
2. Appuyez sur **F12** et ouvrez l'onglet **Console**.
3. Ouvrez [1_creer_listes_sharepoint.js](1_creer_listes_sharepoint.js),
   copiez **tout** son contenu, collez-le dans la console et appuyez sur
   Entrée. La première fois, le navigateur demande de taper
   `allow pasting` (ou « autoriser le collage »).
4. Attendez le message **🎉 Terminé**.

Le script crée 4 listes : **Médicaments**, **Demandes**, **Entrées** et
**Administrateurs**. Il règle aussi les droits et vous inscrit comme premier
administrateur de l'application. Il travaille avec vos propres droits et
n'envoie rien en dehors du site. On peut le relancer sans danger : ce qui
existe déjà n'est pas recréé.

> ⚠️ Ne renommez pas les listes ni leurs colonnes : l'application les
> reconnaît par leur nom.

### Étape 3 — Créer l'application Power Apps

**3.1 Créer l'application vide**

Sur [make.powerapps.com](https://make.powerapps.com), cliquez sur **Créer →
Application canevas vide**. Nommez-la « Pharmacie COMPASSION » et choisissez
le format **Téléphone**.

**3.2 Régler la limite de lignes**

Ouvrez **Paramètres → Général** et passez la **Limite de lignes de données**
à **2000**.

**3.3 Ajouter les données**

Dans le menu de gauche, ouvrez **Données → Ajouter des données →
SharePoint**. Saisissez l'adresse du site (le script l'affiche à la fin),
puis cochez **Médicaments, Demandes, Entrées et Administrateurs**.

**3.4 Tester le collage (1 minute)**

1. Ouvrez [2_ecrans_powerapps/0_EcranTest.yaml](2_ecrans_powerapps/0_EcranTest.yaml)
   et copiez **tout** son contenu.
2. Dans l'**arborescence**, à gauche, cliquez sur **…** à côté de
   **Screen1**, puis sur **Coller** (ou Ctrl+V).
3. Lisez le résultat :
   - **Un écran « EcranTest » apparaît avec 4 contrôles** : tout va bien.
     Supprimez-le (clic droit → Supprimer).
   - **Power Apps refuse un type de contrôle** (souvent la liste
     déroulante) : insérez une **Liste déroulante classique** sur Screen1.
     Faites un clic droit dessus → **Afficher le code**, puis notez la ligne
     `Control:`, par exemple `Classic/Dropdown`. Remplacez
     `Classic/DropDown` par ce texte dans les fichiers `.yaml` du dossier
     `2_ecrans_powerapps` (Ctrl+H dans l'éditeur), puis recommencez le test.
     Faites de même pour tout autre type refusé.

**3.5 Coller les 4 écrans, dans cet ordre**

Pour chaque fichier, copiez tout son contenu puis faites **… → Coller**,
comme au test :

1. [1_EcranDemande.yaml](2_ecrans_powerapps/1_EcranDemande.yaml)
2. [2_EcranReception.yaml](2_ecrans_powerapps/2_EcranReception.yaml)
3. [3_EcranStock.yaml](2_ecrans_powerapps/3_EcranStock.yaml)
4. [4_EcranAccueil.yaml](2_ecrans_powerapps/4_EcranAccueil.yaml)

**3.6 Définir l'écran de démarrage**

Supprimez **Screen1**. Faites glisser **EcranAccueil** tout en haut de
l'arborescence : le premier écran est celui qui s'ouvre au démarrage.

**3.7 Vérifier les formules**

Ouvrez le **Vérificateur d'application** (icône stéthoscope).

- **Erreurs rouges** : à corriger avant de publier. Voir le
  [Dépannage](#dépannage).
- **Triangles jaunes de « délégation »** : c'est normal. Ils concernent les
  comptages du tableau de bord, qui restent justes jusqu'à 2000 médicaments.

**3.8 Publier**

Cliquez sur **Enregistrer**, puis **Publier**.

> Les fichiers YAML sont écrits avec la syntaxe Power Fx « anglaise »
> (virgules) : c'est le format attendu par le collage de code. Power Apps
> l'affiche ensuite dans votre langue.

### Étape 4 — Partager l'application et créer le QR code

1. Sur make.powerapps.com, ouvrez **Applications**, puis **… → Partager** sur
   l'application. Ajoutez les mêmes personnes que les Membres et Propriétaires
   du site. Partager l'application donne le droit de l'utiliser ; les droits
   sur les données viennent du site (étape 1).
2. Ouvrez **… → Détails** et copiez le **Lien web**.
3. Créez le QR code : ouvrez ce lien dans Edge, faites un clic droit sur la
   page, puis **Créer un code QR pour cette page**. Imprimez-le et
   affichez-le près de l'armoire à pharmacie.

Sur téléphone, le lien s'ouvre dans le navigateur, ou dans l'application
**Power Apps** (App Store / Play Store) avec le compte professionnel.

### Étape 5 — Saisir les médicaments

Deux façons de faire :

- **Un par un, depuis l'application** : écran Réception, choix
  « ➕ Nouveau médicament ».
- **En une fois depuis un tableau** (Excel ou l'ancien Google Sheets) :
  1. Ouvrez la liste **Médicaments** dans SharePoint, puis **Modifier en mode
     Grille**.
  2. Collez les colonnes dans cet ordre : Médicament, Unité de base, Unités
     par plaquette, Unités par sachet, Unités par paquet, Stock initial,
     Quantité disponible.
  3. Pour le départ, mettez **la même valeur** dans « Stock initial » et
     « Quantité disponible » : la quantité réellement présente aujourd'hui.

### Étape 6 — Arrêter la version Google

1. Fermez les deux formulaires Google : onglet **Réponses**, désactivez
   « Accepter les réponses ».
2. Dans Apps Script, ouvrez **Déclencheurs** et supprimez-les.
3. Gardez ou supprimez le classeur Google selon la décision de l'IT. S'il
   contient l'historique, téléchargez-le d'abord en .xlsx (**Fichier →
   Télécharger**).

---

## Utilisation au quotidien

**Pour tout le monde**

1. Remplir le cahier.
2. Scanner le QR code et ouvrir **Demander un médicament**.
3. Choisir le médicament, la forme et la quantité. « + Ajouter un
   médicament » permet d'en demander jusqu'à 4.
4. Appuyer sur **Envoyer**.

**Pour les administrateurs**

- **Réception** : enregistrer une livraison ou un nouveau médicament.
- **Stock et tableau de bord** : voir les alertes, tout le stock et les
  dernières demandes.
- **Recalculer le stock** : à utiliser après une correction faite à la main
  dans une liste.
- **Tableau complet** : les listes SharePoint s'utilisent comme un tableur
  (tri, filtres, **Exporter → Excel**).

## Administration

- **Ajouter un administrateur** : deux actions sont nécessaires.
  1. Ajoutez la personne aux **Propriétaires** du site, pour qu'elle ait le
     droit d'écrire dans Entrées.
  2. Ajoutez une ligne avec son adresse de connexion dans la liste
     **Administrateurs**, pour qu'elle voie les écrans Réception et Stock.
- **Corriger une erreur** :
  1. Corrigez ou supprimez la ligne dans **Demandes** ou **Entrées** (dans
     SharePoint).
  2. Dans l'application, ouvrez **Stock**, puis **🔄 Recalculer le stock**.
- **Retirer un médicament** : supprimez sa ligne dans **Médicaments**.
  L'historique des demandes est conservé.
- **Changer le seuil d'alerte (10)** : modifiez `SEUIL` dans
  [outils/generer_ecrans_powerapps.js](outils/generer_ecrans_powerapps.js)
  et `SEUIL_ALERTE` dans le script des listes. Lancez ensuite
  `node microsoft365/outils/generer_ecrans_powerapps.js` et recollez l'écran
  Stock.

## Sécurité : qui peut faire quoi

| | Personnel (Membres) | Administrateurs (Propriétaires) |
|---|---|---|
| Médicaments | Lire, et modifier la quantité (via l'application) | Tout |
| Demandes | Créer ; ne voit que les siennes | Tout voir, tout corriger |
| Entrées, Administrateurs | Lire seulement | Tout |

**Le personnel peut modifier la liste Médicaments.** Ce droit est nécessaire
pour que l'application décompte le stock en son nom. Il permettrait aussi de
changer une quantité directement dans SharePoint. Chaque modification est
cependant tracée dans l'**historique des versions** de la liste (qui a
changé quoi, et quand), et « Recalculer le stock » rétablit la valeur
juste. Si l'IT veut fermer complètement ce droit, on peut ajouter un flux
Power Automate qui fait le décompte avec le compte d'un administrateur : je
peux le préparer.

## Limites connues

- **Le personnel doit avoir un compte de l'organisation.** Une personne
  extérieure sans compte ne peut pas faire de demande.
- **Le recalcul a une limite.** Il additionne au plus 2000 entrées et 2000
  demandes par médicament, ce qui représente plusieurs années d'utilisation.
  Le décompte normal, lui, n'a pas de limite.
- **Deux demandes du même médicament à la même seconde** peuvent fausser le
  stock d'une unité. « Recalculer le stock » le corrige.

## Dépannage

| Problème | Solution |
|---|---|
| Le collage refuse un type de contrôle | Étape 3.4 |
| Formules en rouge sur un nom de colonne (par ex. `'Médicament'` inconnu) | Dans **Données**, regardez le nom affiché de la colonne. Si c'est « Titre », relancez le script de l'étape 2 (il renomme les colonnes), puis **Actualiser** la source de données. |
| Formules en rouge partout après le collage | Vérifiez que les 4 listes ont été ajoutées (étape 3.3), puis recollez l'écran. |
| « Accès refusé » à l'envoi d'une demande | La personne n'est pas dans les **Membres** du site. |
| Le bouton Réception n'apparaît pas pour un administrateur | Son adresse de connexion n'est pas dans la liste **Administrateurs**. |
| « Accès refusé » à l'enregistrement d'une réception | L'administrateur n'est pas **Propriétaire** du site. |
| Un médicament n'apparaît pas dans la demande | Sa quantité disponible est 0 ou vide. Faites une réception, ou corrigez-la dans la liste. |

## Fichiers

| Fichier | Rôle |
|---|---|
| `1_creer_listes_sharepoint.js` | Crée les listes et règle les droits (étape 2) |
| `2_ecrans_powerapps/*.yaml` | Écrans de l'application, à coller dans Power Apps (étape 3) |
| `outils/generer_ecrans_powerapps.js` | Source des écrans : modifier ce fichier, puis le relancer pour régénérer les `.yaml` |
