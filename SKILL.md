---
name: markdown-vers-powerpoint
description: Transforme un fichier Markdown (.md) d'information en présentation PowerPoint (.pptx) prête à envoyer, avec trois tons au choix — technicien (précis, procédures, commandes, chiffres exacts), patron (décision d'abord, chiffres clés, coûts, risques, demande claire) ou élèves/stagiaires (objectifs, étapes simples, exemples, quiz, à retenir). Écrit un plan de diapositives adapté au public, construit le .pptx dans la charte demandée, puis le vérifie visuellement diapositive par diapositive.
when_to_use: Déclencheurs typiques — faire un PowerPoint, une présentation, des slides ou un diaporama à partir d'un .md, d'un compte rendu, d'une note, d'un rapport ou d'une documentation ; présentation pour un technicien, pour le patron, la direction, un client décideur ; support de cours, de formation, pour des élèves ou des stagiaires
---

# Markdown → PowerPoint en trois tons

Un même contenu ne se présente pas de la même façon à un technicien, à un patron et à des apprenants. Ce skill choisit **ce qu'on garde, dans quel ordre et avec quels mots** selon le public, puis construit un fichier `.pptx` propre (vrais titres, notes orateur, graphiques modifiables) et le contrôle en images.

## 0. Avant de commencer
- Lire **tout** le `.md` source. Si la source est un PDF, la convertir d'abord avec le skill `pdf-vers-markdown`.
- Le ton est-il précisé ? Sinon, **demander** : « technicien », « patron » ou « élèves / stagiaires » (ou les trois versions). Demander aussi, si rien n'est dit : la charte (couleurs, police, logo) et la durée de passage. Valeurs par défaut sinon : palette du ton, police Calibri, sans logo.
- Dépendances (une fois) : `pip install python-pptx pillow pymupdf`. Aperçu : LibreOffice (gratuit) ou PowerPoint installé.

## 1. Les trois tons

| | **Technicien** | **Patron** | **Élèves / stagiaires** |
|---|---|---|---|
| Question à laquelle répondre | Comment ça marche, comment le faire, comment le vérifier ? | Que dois-je décider, combien ça coûte, quel risque ? | Qu'est-ce que je dois comprendre et savoir refaire ? |
| Ordre | Contexte bref → architecture / prérequis → procédure → contrôles → dépannage / retour arrière → annexes | **Décision ou conclusion d'abord** → 3 chiffres clés → options comparées → risques → prochaines étapes et demande | Objectifs → ce qu'on sait déjà → notions une par une avec exemple → activité / quiz → à retenir → exercice |
| Titres | Descriptifs et précis (« Synchronisation des boîtes avec imapsync ») | **Des phrases-messages** qui disent la conclusion (« Migrer le 18/10 réduit nos coûts de 40 % ») | Simples, parfois des questions (« Comment voyage un e-mail ? ») |
| Densité | Jusqu'à 7–8 puces, tableaux, commandes, valeurs exactes avec unités | 3 à 5 éléments par diapo maximum, beaucoup d'air, un message par diapo | 3 à 6 puces courtes, une notion par diapo, police grande |
| Vocabulaire | Technique, sigles acceptés (définis une fois) | Sans jargon : traduire chaque terme technique en impact (temps, argent, risque, image) | Chaque mot nouveau défini, analogies de la vie courante |
| Chiffres | Tous les chiffres utiles, précis (`TTL 300 s`, `93 %`) | Peu de chiffres, arrondis, comparés (« −40 % », « 2 fois moins ») | Ordres de grandeur parlants |
| Types de diapos privilégiés | `puces`, `code`, `tableau`, `etapes`, `deux_colonnes`, `image` (schéma) | `decision`, `chiffres`, `graphique`, `deux_colonnes` (avant / après), `conclusion` avec `appel` | `objectifs`, `etapes`, `puces` + `image`, `quiz`, `conclusion` (« À retenir ») |
| Nombre de diapos | 8 à 15 (+ annexes) | **5 à 8** | 10 à 20 (environ 1 diapo / 2 min) |
| Notes orateur | Détails, commandes complètes, liens | Ce qu'on dit si on pose une question ; sources des chiffres | Consignes d'animation : questions à poser, temps, réponses attendues |

Règles communes : une idée par diapositive ; pas de phrase de plus de 2 lignes dans une puce ; aucune information inventée — tout vient du `.md` (si une donnée manque pour le ton choisi, par ex. un coût pour le patron, la signaler à l'utilisateur au lieu de l'inventer) ; garder les noms, chiffres et termes exacts de la source.

## 2. Écrire le plan JSON
Le plan décrit le deck ; le script se charge de la mise en page. Partir d'un exemple :
```
python scripts/construire_pptx.py --exemple patron > plan.json
```
Structure :
```json
{
  "titre": "…", "sous_titre": "…", "auteur": "…", "date": "…",
  "ton": "technicien | patron | apprenants",
  "charte": {"primaire": "#2D3E76", "accent": "#FB6E05", "fond": "#FFFFFF", "texte": "#1A1A1A",
             "police_titres": "Calibri", "police_texte": "Calibri",
             "logo": "logo.png", "logo_clair": "logo-blanc.png"},
  "pied": "texte du pied de page (défaut : titre ; false pour aucun)",
  "diapos": [ {"type": "titre"}, {"type": "puces", "titre": "…", "puces": ["…", ["sous-puce"]], "notes": "…"} ]
}
```
Types disponibles (tous acceptent `"notes"`) — détail des champs dans `reference-plan.md` :
`titre`, `section`, `sommaire`, `puces` (option `chapeau`, `image`), `deux_colonnes`, `chiffres` (1 à 4), `tableau`, `graphique` (colonnes, barres, lignes, camembert, anneau, colonnes_empilees ; option `message`), `image`, `etapes` (3 à 6), `code`, `citation`, `decision` (recommandation + options + demande), `objectifs`, `quiz` (crée automatiquement la diapo réponse), `conclusion` (option `appel`).

Dans les textes, `**gras**` est accepté. Les chemins d'images et de logo sont relatifs au fichier `plan.json`. Les images du `.md` (`![…](…)`) peuvent être reprises telles quelles.

## 3. Construire et vérifier
```
python scripts/construire_pptx.py plan.json -o presentation.pptx --apercu
```
Le script affiche un rapport JSON : nombre de diapositives, **alertes** (texte réduit pour tenir, débordement probable, trop de puces pour le ton, notes orateur manquantes, image introuvable) et le chemin de la **planche d'aperçu** (`presentation_planche.png`) et des images par diapositive (`presentation_apercu/`).

Boucle obligatoire :
1. Traiter chaque alerte : raccourcir le texte, scinder la diapo, ou changer de type (une liste de chiffres → `chiffres` ; une comparaison → `deux_colonnes` ou `tableau`).
2. **Regarder** la planche puis chaque diapo douteuse (outil Read sur les PNG) : texte qui déborde ou se chevauche, diapo vide ou surchargée, contraste insuffisant, image déformée, graphique illisible.
3. Reconstruire jusqu'à zéro alerte de débordement et une planche propre.
4. Relire le ton : un patron doit pouvoir décider en lisant **seulement les titres** ; un stagiaire doit pouvoir refaire l'exercice final avec ce qui a été montré ; un technicien doit pouvoir exécuter la procédure sans autre document.

## 4. Livrer
- Le fichier `.pptx` (nommé `titre-court_ton.pptx`), et si demandé les trois versions côte à côte.
- En 2 ou 3 lignes : le ton, le nombre de diapositives, les informations absentes du `.md` qu'il faudrait ajouter (ex. le coût pour la version patron).
- Si l'aperçu n'a pas pu être rendu (ni LibreOffice ni PowerPoint), le dire : la vérification visuelle n'a pas été faite.

## Sans le script
Si `construire_pptx.py` n'est pas disponible, construire le `.pptx` avec `python-pptx` (ou le skill PowerPoint de l'environnement) en appliquant **les mêmes règles de ton** (section 1), un vrai titre par diapositive, des notes orateur, une charte cohérente, puis rendre en images (LibreOffice → PDF → PNG) pour vérifier.
