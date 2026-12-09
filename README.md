# Markdown vers PowerPoint — skill pour Claude Code

> Un fichier Markdown devient une présentation PowerPoint en trois tons au choix : technicien, patron ou élèves/stagiaires, vérifiée diapositive par diapositive.

Transforme un fichier Markdown (.md) d'information en présentation PowerPoint (.pptx) prête à envoyer, avec trois tons au choix — technicien (précis, procédures, commandes, chiffres exacts), patron (décision d'abord, chiffres clés, coûts, risques, demande claire) ou élèves/stagiaires (objectifs, étapes simples, exemples, quiz, à retenir). Écrit un plan de diapositives adapté au public, construit le .pptx dans la charte demandée, puis le vérifie visuellement diapositive par diapositive.

Une skill est un dossier avec un fichier `SKILL.md` que Claude Code charge tout seul quand votre demande correspond à sa description (ou quand vous tapez `/markdown-vers-powerpoint`). Celle-ci fait partie des skills que j'utilise tous les jours ; elles sont présentées dans mon manuel gratuit **« Claude Code, l'atelier bien réglé »**, dans la [Bibliothèque de mon portfolio](https://gillesportefolio.vercel.app/bibliotheques).

## Installer

Le dossier de la skill doit s'appeler `markdown-vers-powerpoint` :

```powershell
# Windows (PowerShell)
git clone https://github.com/Gillesto66/skill-markdown-vers-powerpoint "$env:USERPROFILE\.claude\skills\markdown-vers-powerpoint"
```

```bash
# macOS / Linux
git clone https://github.com/Gillesto66/skill-markdown-vers-powerpoint ~/.claude/skills/markdown-vers-powerpoint
```

Dans une session déjà ouverte, tapez `/reload-skills` ; sinon redémarrez Claude Code. `/skills` doit maintenant lister `markdown-vers-powerpoint`.

Pour un seul projet, clonez-la plutôt dans `.claude/skills/markdown-vers-powerpoint` à la racine du projet (et versionnez-la avec lui).

## Dépendances

`pip install python-pptx pillow pymupdf` ; aperçu : LibreOffice ou PowerPoint installé.

## Exemple de demande

```
Fais une présentation pour le patron à partir de compte-rendu.md : décision d'abord, 6 diapositives.
```

## Contenu

```
  SKILL.md
  reference-plan.md
  scripts/construire_pptx.py
  README.md
  LICENSE
```

## Licence

MIT, © 2026 Gilles MEDENOU. Signalez un problème ou proposez une amélioration dans les *issues* du dépôt.
