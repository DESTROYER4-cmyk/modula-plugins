# Modula — Catalogue de plugins & extensions

Site web vitrine moderne et responsive (HTML / CSS / JS sans dépendance) permettant de présenter, filtrer et télécharger des plugins logiciels.

## Structure du projet

```text
modula-plugins/
├── index.html       # Structure HTML5 sémantique en français
├── styles.css       # Design system (Mode Sombre par défaut + Mode Clair)
├── plugins.js       # Données du catalogue (à modifier pour ajouter/éditer vos plugins)
├── app.js           # Recherche temps réel, filtres, modale, téléchargement, formulaire
├── assets/              # Images d'aperçu des plugins (format 16:9)
├── plugins-source/
│   └── modula-metre-btp/  # Source VBA (.bas), script build_xlam.py et guide d'installation
└── resources/
    └── downloads/         # Dossier cible des binaires compilés (.xlam)
```

## Modifier ou ajouter un plugin

Ouvrez [`plugins.js`](plugins.js) et modifiez le tableau `PLUGINS_DATA` :

- **`downloadUrl`** : renseignez une URL réelle (`https://...`) pour déclencher un téléchargement direct ou laissez `""` pour utiliser le téléchargement factice de démonstration.
- **`isPro` / `pricing`** : mettez `false` / `"Gratuit"` ou `true` / `"Bientôt Pro"`.
- **`category`** : `"Productivité"`, `"Design / 3D"` ou `"Utilitaires"`.
- **`SITE_CONFIG`** : changez le nom de la marque, l'e-mail de contact ou le thème par défaut (`"dark"` ou `"light"`).

## Lancer en local

```bash
python3 -m http.server 8080
```

Puis ouvrez `http://localhost:8080` dans votre navigateur.
