# Site « Mon horaire »

Fichiers à mettre en ligne ensemble : `index.html` (employés), `admin.html` (gérant), `horaires.js`, `style.css`, et `horaires.json` (créé par la page admin).

## Fonctionnement
- `admin.html` lit le fichier Excel (onglets nommés 1 à 52, 3 lignes par personne, rayon d'après la couleur du texte, codes CP/F/MA/CSS) directement dans le navigateur. L'Excel n'est envoyé nulle part.
- Chaque employé reçoit un code de 8 caractères, calculé à partir de la clé du gérant et de son nom (le même chaque semaine tant que la clé et l'orthographe du nom ne changent pas).
- L'horaire de chaque personne est chiffré (AES-256, clé dérivée de son code). `horaires.json` ne contient aucun nom en clair : sans le bon code, on ne lit rien.
- `index.html` : l'employé tape son code une fois, il reste mémorisé sur son téléphone. Un lien `index.html#code-XXXXXXXX` ouvre directement son horaire.

## Limites connues
- Un code envoyé à la mauvaise personne donne accès à cet horaire. Pour couper tous les accès : nouvelle clé, puis renvoyer les codes.
- Le solde d'heures et les heures de contrat ne sont pas montrés aux employés.

## Logo
Déposer le logo du magasin sous le nom `logo.png` à la racine du dépôt : il s'affiche en haut de la page employés. Sans ce fichier, seul le titre « Mon horaire » s'affiche.
