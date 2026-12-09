# Référence du plan JSON (`construire_pptx.py`)

Champs communs à toutes les diapositives : `type`, `titre` (sauf `titre`, `section`, `citation`), `notes` (notes orateur).
Texte : `**gras**` accepté partout. Chemins : relatifs au fichier plan.

| Type | Champs | Usage conseillé |
|---|---|---|
| `titre` | (reprend `titre`, `sous_titre`, `auteur`, `date` du plan, ou les siens) | Couverture. Fond couleur primaire, logo si `charte.logo`. |
| `section` | `titre`, `numero` (optionnel), `sous_titre` | Séparateur de partie (decks de plus de 10 diapos). |
| `sommaire` | `elements` : liste de 3 à 7 chaînes | Technicien et apprenants. Inutile pour le patron. |
| `puces` | `puces` : liste ; une sous-liste = sous-puces du point précédent ; `chapeau` (phrase d'introduction en gras) ; `image` (affichée à droite) | Le type par défaut. |
| `deux_colonnes` | `gauche` / `droite` : `{"titre": "…", "puces": [...]}` | Avant / après, avantages / inconvénients, théorie / pratique. |
| `chiffres` | `chiffres` : 1 à 4 × `{"valeur": "−40 %", "libelle": "de coût mensuel"}` ; `commentaire` | Patron : les 3 chiffres qui comptent. |
| `tableau` | `colonnes` : liste ; `lignes` : liste de listes ; `largeurs` (poids relatifs, optionnel) ; `note` (source) | Maximum 8 à 10 lignes ; au-delà, scinder ou mettre en annexe. Les nombres sont alignés à droite automatiquement. |
| `graphique` | `graphique` : `{"type": "colonnes / barres / lignes / camembert / anneau / colonnes_empilees", "categories": [...], "series": [{"nom": "…", "valeurs": [...]}], "format": "0\"%\"", "etiquettes": true, "titre": "…"}` ; `message` (encadré à droite : la conclusion à lire) ; `commentaire` (source) | Graphique PowerPoint natif, modifiable. Camembert : valeurs en pourcentage par défaut (`"pourcentages": false` sinon). |
| `image` | `image`, `legende` | Schéma, capture, photo. L'image est ajustée sans déformation. |
| `etapes` | `etapes` : 3 à 6 × `{"titre": "…", "texte": "…"}` ; `commentaire` | Procédure (technicien), déroulé (patron), notion pas à pas (apprenants). |
| `code` | `code` (texte multiligne), `legende` | Technicien : extrait court (15 lignes max). Les lignes commençant par `#` ou `//` sont grisées. |
| `citation` | `texte`, `auteur` | Témoignage client, phrase clé. |
| `decision` | `recommandation` ; `options` : liste d'objets `{"nom": "…", "coût": "…", "délai": "…", "risque": "…"}` (colonnes libres, mêmes clés pour toutes les options) ; `option_retenue` (nom, surlignée) ; `demande` | Patron : deuxième diapo du deck, juste après la couverture. |
| `objectifs` | `objectifs` : 2 à 5 phrases commençant par un verbe d'action (expliquer, identifier, réaliser…) ; `titre` (défaut : « À la fin de cette séance, vous saurez… ») | Apprenants : deuxième diapo. |
| `quiz` | `question`, `choix` (2 à 4), `reponse` (index à partir de 0), `explication`, `reveler` (défaut `true` : ajoute la diapo réponse), `notes_reponse` | Apprenants : une question toutes les 3 à 5 notions. |
| `conclusion` | `points` (puces), `appel` (bandeau final : action attendue, exercice, demande) ; `titre` (défaut « À retenir ») | Dernière diapo de contenu pour les trois tons. |

## Palettes par défaut
- technicien : primaire `#1F3A5F`, accent `#2A9D8F` (sobre, froid)
- patron : primaire `#14213D`, accent `#E85D04` (contraste fort, sérieux)
- apprenants : primaire `#3D348B`, accent `#F18701`, fond crème, formes arrondies (chaleureux)

Une `charte` fournie remplace ces couleurs. `charte.logo` (version pour fond clair) s'affiche en pied de page ; `charte.logo_clair` (version blanche) s'affiche sur la couverture foncée. Vérifier le contraste : texte foncé sur fond clair, ou l'inverse ; l'accent ne sert jamais pour du texte long.

## Squelettes de départ

**Technicien (≈10 diapos)** : titre → sommaire → contexte (puces) → architecture (image ou deux_colonnes) → prérequis (puces) → procédure (etapes) → commandes (code) → contrôles (tableau) → dépannage (tableau) → retour arrière (conclusion + appel).

**Patron (≈6 diapos)** : titre (sous-titre = la décision attendue) → decision → chiffres → graphique avec message (preuve) → deux_colonnes (risques / parades) → conclusion (prochaines étapes + appel = la demande et sa date).

**Apprenants (≈12 diapos)** : titre → objectifs → « ce que vous savez déjà » (puces) → notion 1 (puces + image) → notion 2 (etapes) → quiz → notion 3 → exemple concret (deux_colonnes) → quiz → à retenir (conclusion) → exercice (conclusion + appel).
