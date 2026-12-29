# Dossier des téléchargements compilés

Ce dossier accueille les binaires générés pour distribution sur le site catalogue.

## Modula-Metre-BTP.xlam

Pour générer le complément Excel binaire `Modula-Metre-BTP.xlam` (nécessite Windows + Microsoft Excel + `pywin32`) :

```bash
pip install pywin32
python plugins-source/modula-metre-btp/build_xlam.py
```

Le script injecte automatiquement `plugins-source/modula-metre-btp/ModulaMetreBTP.bas` et enregistre le complément ici sous `resources/downloads/Modula-Metre-BTP.xlam`.
