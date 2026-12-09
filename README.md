# Gestion des médicaments — ONG COMPASSION

> **Deux versions existent :**
> - **Microsoft 365** (SharePoint + Power Apps, données dans l'organisation) :
>   voir **[microsoft365/README.md](microsoft365/README.md)**.
> - **Google** (Sheets + Forms + Apps Script) : décrite ci-dessous.

Application **Google Sheets + Google Forms + Apps Script** : tout le code est
dans **[Code.gs](Code.gs)**. Elle sert à faire les demandes de médicaments, à
suivre l'inventaire et à ajouter des médicaments. Le cahier papier reste la
trace officielle et ne change pas.

## Fonctionnement

```
 Formulaire « Demande »  ──►  onglet Demandes ──┐
 (liste = médicaments                           ├──►  onglet Stock (formules)  ──►  Tableau de bord
  disponibles uniquement)                       │     Disponible = Stock initial
 Formulaire « Réception » ──►  onglet Entrées ──┘                + Entrées − Demandes
  (réappro. ou nouveau médicament → Stock)
          ▲                                           │
          └──── listes déroulantes mises à jour ◄─────┘  (après chaque réponse / modification)
```

| Onglet | Rôle | Qui le remplit |
|---|---|---|
| **Tableau de bord** | Liens des formulaires, chiffres clés, médicaments à racheter, dernières demandes | Automatique |
| **Stock** | Un médicament par ligne : unité de base, conversions (unités par plaquette/sachet/paquet), stock initial. Colonnes grises = total entrées, total sorties, **quantité disponible**, statut | Responsable (colonnes A–F) / automatique (G–J) |
| **Demandes** | Une ligne par médicament demandé (date, nom, médicament, forme, quantité, quantité en unités de base, remarque) | Formulaire de demande |
| **Entrées** | Une ligne par réception (même structure) | Formulaire de réception |
| *_Journal* (masqué) | Réponses déjà traitées, pour qu'aucune ne soit comptée deux fois | Automatique |

**Les onglets sont reliés par des formules.** Quand une demande arrive, elle
est ajoutée dans Demandes. La quantité est convertie en unités de base
(1 plaquette = 10 comprimés, par exemple), puis retirée du stock disponible
dans Stock. Si on corrige ou supprime une ligne à la main dans Demandes ou
Entrées, le stock se recalcule tout seul.

**La liste déroulante du formulaire de demande ne montre que les médicaments
dont la quantité disponible est supérieure à 0.** Elle est mise à jour :
- après chaque demande et chaque réception ;
- après chaque modification des onglets Stock, Demandes ou Entrées ;
- toutes les 15 minutes, par une vérification de sécurité qui enregistre
  aussi les réponses qu'un incident aurait fait manquer.

Quand plus aucun médicament n'est disponible, le formulaire de demande se
ferme et affiche un message. Il se rouvre tout seul à la réception suivante.

Une demande qui dépasse le stock est quand même enregistrée, puisque le
médicament a déjà été pris. La ligne apparaît alors en jaune avec une
remarque « Stock insuffisant », et le médicament passe en rouge dans Stock.

## Installation (une seule fois, environ 5 minutes)

1. Sur [sheets.google.com](https://sheets.google.com), créez un **classeur
   vide**, par exemple « Gestion Médicaments COMPASSION ».
2. Menu **Extensions → Apps Script**. Effacez le contenu de `Code.gs`,
   collez tout le contenu de [Code.gs](Code.gs), puis cliquez sur 💾
   Enregistrer.
3. Dans la liste en haut, choisissez **`installer`**, puis cliquez sur
   **Exécuter**. Autorisez l'accès quand Google le demande : « Paramètres
   avancés → Accéder au projet » si un avertissement s'affiche.
4. Revenez au classeur et rechargez la page. Le menu **💊 Médicaments**
   apparaît, et les liens des deux formulaires sont sur le Tableau de bord.
5. Ajoutez les médicaments, au choix :
   - avec le **formulaire de réception**, choix « ➕ Nouveau médicament » ;
   - directement dans l'onglet **Stock**, colonnes A à F ;
   - ou en important l'ancienne version (voir plus bas).
6. Pour créer le QR code, ouvrez le lien du formulaire de demande dans
   Chrome, puis cliquez sur **Partager → Créer un code QR**. Imprimez-le et
   affichez-le près de l'armoire à pharmacie.
7. *(Recommandé)* Protégez les colonnes A–F de Stock pour que seuls les
   responsables puissent les modifier : **Données → Feuilles et plages
   protégées**.

L'installation crée deux formulaires dans votre Google Drive, un onglet
pour chaque rôle et quatre déclencheurs automatiques. On peut relancer
**💊 Médicaments → Installer / réparer** quand on veut : les données sont
gardées, et seuls les formules, la mise en forme et les déclencheurs sont
remis en état.

### Venir de l'ancienne version (`creer_formulaire.gs`)

Ces étapes se font dans l'éditeur Apps Script du **nouveau** classeur, une
seule fois :

1. Exécutez **`importerStockAncienneVersion`**. Les médicaments de l'ancien
   classeur sont copiés dans Stock, avec comme stock initial leur quantité
   disponible actuelle. L'ancien classeur n'est pas modifié.
2. Exécutez **`fermerAnciensFormulaires`**. Les anciens formulaires se
   ferment et affichent un message avec le lien du nouveau.
3. Dans l'**ancien** projet Apps Script, ouvrez **Déclencheurs** (icône
   réveil) et supprimez tous les déclencheurs. Ils tourneraient sinon
   toutes les 5 minutes pour rien.

Il faut ensuite remplacer l'ancien QR code par le nouveau.

## Utilisation au quotidien

- **Prendre un médicament** : remplir le cahier, puis le formulaire de
  demande (nom, médicament, forme, quantité). On peut demander jusqu'à 4
  médicaments à la fois avec « Prenez-vous un autre médicament ? → Oui ».
- **Réception d'une livraison** : formulaire de réception → choisir le
  médicament → forme reçue (comprimé, plaquette, sachet, paquet) →
  quantité.
- **Nouveau médicament** : formulaire de réception → « ➕ Nouveau
  médicament ». Il faut indiquer le nom, l'unité de base et le nombre
  d'unités par plaquette, sachet et paquet (laisser vide si la forme
  n'existe pas). Le médicament est ajouté dans Stock et devient disponible
  dans le formulaire de demande. Si le nom existe déjà (même avec d'autres
  majuscules), la quantité est simplement ajoutée au médicament existant,
  sans créer de doublon.
- **À surveiller** : sur le Tableau de bord, regardez « À racheter » et
  « Demandes à vérifier ». Dans Demandes et Entrées, les lignes en jaune
  ont une remarque : stock insuffisant, ou conversion manquante dans Stock.

## Règles à respecter

- Ne renommez **ni les onglets, ni les questions des formulaires** : le
  script les reconnaît par leur nom. Vous pouvez en revanche changer le
  titre, la description et la couleur des formulaires.
- Ne tapez rien dans les **colonnes grises** : elles contiennent des
  formules, et Google affiche un avertissement si on essaie.
- Ne supprimez pas l'onglet masqué **_Journal**.
- Pour renommer un médicament, il faut aussi corriger son nom dans les
  lignes existantes de Demandes et Entrées. Le plus simple est
  **Rechercher et remplacer** (Ctrl+H).

## Réglages (en haut de Code.gs)

| Constante | Défaut | Rôle |
|---|---|---|
| `NB_MEDICAMENTS_PAR_DEMANDE` | 4 | Médicaments maximum par demande. Ne s'applique qu'aux formulaires créés ensuite : supprimez la propriété `ID_FORMULAIRE_DEMANDE` (Paramètres du projet → Propriétés du script) puis relancez `installer` |
| `SEUIL_ALERTE` | 10 | « Stock faible » à partir de cette quantité (unités de base). Relancez `installer` après modification |
| `MINUTES_VERIFICATION` | 15 | Fréquence de la vérification de sécurité (1, 5, 10, 15 ou 30) |

## Limites connues

- Google Forms ne peut pas **bloquer** une quantité supérieure au stock :
  elle est signalée après coup (remarque + statut rouge).
- Une demande ne fait disparaître un médicament de la liste qu'une fois
  traitée, ce qui prend quelques secondes. Si deux personnes remplissent le
  formulaire exactement en même temps, les deux demandes sont enregistrées
  et signalées si le stock ne suffit pas.
- Les déclencheurs utilisent le compte Google de la personne qui a lancé
  `installer`. Si ce compte perd l'accès au classeur ou aux formulaires,
  plus rien n'est mis à jour.

## Anciennes versions (conservées pour référence)

| Fichier | Version |
|---|---|
| `creer_formulaire.gs` | Ancien script Apps Script autonome : formulaires créés séparément, formules décalées ligne à ligne, validation des nouveaux médicaments par case à cocher. **Remplacé par Code.gs.** |
| `build_google_sheet.py` → `Gestion_Medicaments_COMPASSION_GoogleSheets.xlsx` | Classeur à importer dans Google Sheets. Inutile maintenant, car `installer` crée tout. |
| `build_excel.py` → `Gestion_Medicaments_COMPASSION.xlsx` | Toute première version, 100 % Excel hors ligne, protégée par mot de passe. Le script écrit aussi le mot de passe dans `mot_de_passe_admin.txt` : ce fichier est exclu du dépôt (`.gitignore`) et ne doit être remis qu'au responsable du stock. |
