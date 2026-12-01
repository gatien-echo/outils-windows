# Outils Windows

Petits scripts pour dépanner un poste Windows sans rien installer.

## compresser-docx.ps1

Réduit le poids d'un fichier Word en réencodant ses images : redimensionnement à
1600 px de large et qualité JPEG 82, sans toucher au texte ni à la mise en page.

Le poids d'un `.docx` vient presque toujours des photos, stockées en pleine
résolution. Un document de 26 Mo retombe généralement entre 1 et 3 Mo.

### Utilisation

```
powershell -ExecutionPolicy Bypass -File .\compresser-docx.ps1 -Chemin "C:\dossier\carte.docx"
```

Le fichier compressé est écrit à côté, sous le nom `carte.compresse.docx`.
L'original n'est pas modifié.

Options :

| Option | Rôle | Défaut |
| --- | --- | --- |
| `-Sortie` | fichier de sortie | `<nom>.compresse.docx` |
| `-LargeurMax` | largeur maximale des images, en pixels | `1600` |
| `-Qualite` | qualité JPEG, 1 à 100 | `82` |

Pour un envoi vraiment léger : `-LargeurMax 1200 -Qualite 70`.

### Ce qu'il ne fait pas

- Il ne compresse pas les images déjà petites (le redimensionnement ne les
  agrandit jamais).
- Il ne touche pas aux PDF : pour un PDF, il faut imprimer en PDF depuis Word
  avec une qualité « Standard », ou passer par un outil dédié.
- Il garde les noms de fichiers internes, parce que le document y fait référence.

### Vérification

Ouvre le fichier produit dans Word avant de l'envoyer. Si un logo paraît flou,
relance avec `-LargeurMax 2200 -Qualite 90`.
