# Rapport de revue de sécurité

## Portée

Revue défensive du code source de l’application. Aucun test d’intrusion contre le site déployé ni vérification des paramètres Render ou Neon n’a été effectué.

## Constats

| # | Severity | File | Lines | Vulnerability | Confidence |
|---|----------|------|-------|---------------|------------|
| 1 | 🟡 MEDIUM | `templates/live_call.html` | 52 | XSS stockée possible : les initiales d’un nom importé étaient insérées dans `innerHTML` sans échappement. Corrigé en appliquant `escapeHtml` aux initiales. | 9/10 |
| 2 | 🟡 MEDIUM | `app.py` | 542, 797, 883, 1100 | Les codes de vérification pouvaient être trop courts et faciles à deviner. Le serveur impose maintenant 16 à 200 caractères pour l’import, l’ajout manuel et la liaison publique ; un enseignant peut remplacer un ancien code. | 9/10 |
| 3 | 🟡 MEDIUM | `app.py` | 263-286, 702 | Une session existante restait valide après une réinitialisation de mot de passe. La session est désormais liée au hash du mot de passe et les anciennes sessions sont rejetées après sa modification. | 8/10 |

## Vérification

Les tests automatisés passent : `python -m unittest discover -s tests -v` (12 tests).

Les corrections sont présentes dans le dépôt local. Elles ne sont pas automatiquement déployées sur Render.
