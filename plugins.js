/**
 * Modula — Fichier de configuration et catalogue des plugins
 * ==========================================================
 * Modifiez simplement ce fichier pour ajouter, mettre à jour ou supprimer
 * des plugins sans toucher au HTML ou à la logique JavaScript.
 *
 * Guide rapide pour ajouter un plugin :
 * 1. Ajoutez votre image d'aperçu dans le dossier ./assets/ (format 16:9 recommandé).
 * 2. Dupliquez un bloc dans PLUGINS_DATA ci-dessous.
 * 3. Renseignez downloadUrl avec un vrai lien (https://...) pour un téléchargement direct,
 *    ou laissez vide ("") pour déclencher un paquet de démonstration généré côté client.
 */

const SITE_CONFIG = {
  brandName: "Modula",
  brandTagline: "Studio d'extensions sur mesure",
  contactEmail: "contact@modula-plugins.fr",
  copyrightYear: 2026,
  // Mode d'affichage par défaut : "dark" ou "light"
  defaultTheme: "dark"
};

const FILTER_OPTIONS = [
  { id: "all", label: "Tous", type: "all" },
  { id: "Génie Civil / BTP", label: "Génie Civil / BTP", type: "category" },
  { id: "Productivité", label: "Productivité", type: "category" },
  { id: "Design / 3D", label: "Design / 3D", type: "category" },
  { id: "Utilitaires", label: "Utilitaires", type: "category" },
  { id: "free", label: "Gratuit", type: "pricing" },
  { id: "pro", label: "Bientôt Pro", type: "pricing" }
];

const PLUGINS_DATA = [
  {
    id: "modula-metre-btp",
    name: "Modula Métré BTP",
    tagline: "Avant-métré chaîné HO/DO/AXE en 6 onglets Excel & 5 UDF métier",
    category: "Génie Civil / BTP",
    pricing: "Gratuit",
    isPro: false,
    version: "v1.0",
    updatedAt: "Décembre 2026",
    fileSize: "93 Ko (source VBA)",
    downloads: "Nouveau",
    compatibility: "Microsoft Excel 2010–365 (.xlam / VBA)",
    image: "assets/metre-btp.jpg",
    imageAlt: "Aperçu Modula Métré BTP illustrant un plan d'élévation structurelle et un tableau de quantités Excel",
    shortDescription:
      "Complément Excel complet pour l'avant-métré BTP : calcul du linéaire général HO/DO/AXE, 6 onglets chaînés automatiquement (linéaires, infrastructure, superstructure, aciers, synthèse, DQE FCFA) et 5 formules personnalisées.",
    fullDescription:
      "Modula Métré BTP v1.0 transforme Microsoft Excel en véritable station d'avant-métré chaîné conforme à la chronologie BTP (Grand I à Grand V.2). Saisissez une seule fois vos paramètres et votre périmètre en Hors-Œuvre (HO), Dans-Œuvre (DO) ou à l'Axe (AXE) dans 1_Lineaires : la macro Generer_Classeur_Metre_BTP (ainsi que 6 sous-macros individuelles accessibles via Alt + F8) génère et relie automatiquement les terrassements, fondations, murs de soubassement, longrines, dallage, élévation, linteaux, poutres, dalle pleine, escalier, bordereau des aciers HA6–HA25, bon de commande matériaux et Devis Quantitatif et Estimatif (DQE) prêt pour vos prix unitaires en FCFA.",
    features: [
      "5 fonctions Excel (UDF) : LONGUEUR_DEVELOPPEE, NB_PARPAINGS, DOSAGE_BETON, MORTIER_HOURDAGE et POIDS_ACIER",
      "Onglet maître 1_Lineaires : choix HO / DO / AXE + nb angles et déduction automatique des nœuds (L_fouille, L_sem, L_fond, L_longrine, L_élév)",
      "Chaînage intégral 2_Infrastructure (terrassements, semelles, soubassement, longrines, remblais, évacuation ×1,25, dallage) & 3_Superstructure",
      "Bordereau 4_Aciers complet de HA6 à HA25 avec totaux par diamètre (kg, tonnes et nombre de barres de 12 m)",
      "Bon de commande global 5_Synthese_Materiaux et devis 6_DQE_FCFA prêt pour vos Prix Unitaires en FCFA (+ TVA 18 % modifiable)"
    ],
    requirements: {
      os: "Windows 10 / 11 (compilation .xlam ANSI cp1252 via build_xlam.py) ou macOS (import manuel .bas)",
      host: "Microsoft Excel 2010, 2013, 2016, 2019, 2021 ou Microsoft 365",
      memory: "Empreinte négligeable (< 10 Mo)",
      dependencies: "Python 3.9+ et pywin32 uniquement pour la compilation automatique build_xlam.py"
    },
    // Une fois compilé sous Windows avec build_xlam.py, remplacez par : "resources/downloads/Modula-Metre-BTP.xlam"
    downloadUrl: "https://github.com/DESTROYER4-cmyk/modula-plugins/tree/main/plugins-source/modula-metre-btp",
    downloadFilename: "Modula-Metre-BTP.xlam"
  },
  {
    id: "chronoflow",
    name: "ChronoFlow",
    tagline: "Rythme de focus et timeline contextuelle intégrés",
    category: "Productivité",
    pricing: "Gratuit",
    isPro: false,
    version: "v2.4.0",
    updatedAt: "Décembre 2026",
    fileSize: "1,8 Mo",
    downloads: "14,2 k",
    compatibility: "VS Code, JetBrains, Chrome",
    image: "assets/chronoflow.jpg",
    imageAlt: "Aperçu de l'interface ChronoFlow affichant un minuteur de focus circulaire et une timeline de tâches",
    shortDescription:
      "Planifiez vos sessions de travail profond directement dans votre éditeur grâce à un minuteur adaptatif et au blocage doux des distractions.",
    fullDescription:
      "ChronoFlow s'intègre discrètement à votre environnement de développement pour structurer vos journées sans multiplier les onglets. Il détecte automatiquement la branche Git active, journalise le temps réellement passé par tâche et adapte les pauses en fonction de votre intensité de frappe.",
    features: [
      "Sessions de travail profond configurables (Pomodoro, 50/10 ou libre)",
      "Synchronisation automatique avec le contexte de projet et la branche Git",
      "Timeline journalière légère sans connexion cloud obligatoire",
      "Mode Ne Pas Déranger intelligent pendant les phases critiques",
      "Export hebdomadaire des statistiques en JSON ou Markdown"
    ],
    requirements: {
      os: "Windows 10+, macOS 13+, Linux (x64 / ARM64)",
      host: "VS Code 1.85+ ou navigateur Chromium 120+",
      memory: "50 Mo de RAM libre",
      dependencies: "Aucune dépendance externe requise"
    },
    downloadUrl: "", // Remplacez par votre URL réelle (ex: "https://exemple.fr/chronoflow.zip")
    downloadFilename: "ChronoFlow-v2.4.0-demo.txt"
  },
  {
    id: "meshcraft-studio",
    name: "MeshCraft Studio",
    tagline: "Génération procédurale de maillages et topologie propre",
    category: "Design / 3D",
    pricing: "Bientôt Pro",
    isPro: true,
    version: "v1.8.2",
    updatedAt: "Décembre 2026",
    fileSize: "6,4 Mo",
    downloads: "8,7 k",
    compatibility: "Blender 4.x, Cinema 4D",
    image: "assets/meshcraft.jpg",
    imageAlt: "Aperçu 3D MeshCraft Studio montrant un tore torsadé en maillage bleu électrique et violet",
    shortDescription:
      "Créez des géométries complexes, des courbes organiques et des dépliages UV équilibrés en quelques clics sans retouche manuelle fastidieuse.",
    fullDescription:
      "Pensé pour les artistes 3D et directeurs artistiques, MeshCraft Studio automatise la création de maillages quad-dominant prêts pour le rendu temps réel et l'animation. Son moteur procédural non destructif vous permet d'ajuster la densité, la torsion et les biseaux en direct dans le viewport.",
    features: [
      "Remeshing quad-dominant haute précision avec préservation des arêtes vives",
      "Générateur paramétrique de torsades, rubans et surfaces architecturales",
      "Dépliage UV automatique orienté minimisation de distorsion",
      "Préréglages instantanés optimisés pour WebGL, Unreal et Unity",
      "Pile de modificateurs non destructifs exportable entre projets"
    ],
    requirements: {
      os: "Windows 11, macOS 13+ (Apple Silicon recommandé), Linux",
      host: "Blender 4.0+ ou Cinema 4D 2024+",
      memory: "4 Go de RAM libre (GPU compatible OpenGL 4.5 / Metal)",
      dependencies: "Python 3.11 inclus avec l'application hôte"
    },
    downloadUrl: "",
    downloadFilename: "MeshCraft-Studio-v1.8.2-beta.txt"
  },
  {
    id: "snapaudit",
    name: "SnapAudit",
    tagline: "Diagnostics performance et accessibilité en un clic",
    category: "Utilitaires",
    pricing: "Gratuit",
    isPro: false,
    version: "v2.4.0",
    updatedAt: "Novembre 2026",
    fileSize: "2,1 Mo",
    downloads: "19,5 k",
    compatibility: "Chrome, Edge, Firefox, CLI",
    image: "assets/snapaudit.jpg",
    imageAlt: "Aperçu SnapAudit montrant une jauge de score de performance à 99 et des indicateurs Web Vitals",
    shortDescription:
      "Mesurez les Core Web Vitals, détectez les problèmes d'accessibilité WCAG et exportez un plan d'action clair avant chaque mise en ligne.",
    fullDescription:
      "SnapAudit exécute des contrôles complets directement depuis votre navigateur ou en ligne de commande dans votre pipeline CI/CD. En moins de 3 secondes, il identifie les goulots d'étranglement LCP/CLS/TBT, les contrastes insuffisants et les ressources surdimensionnées.",
    features: [
      "Mesure en temps réel des Core Web Vitals (LCP, TBT, CLS, FCP)",
      "Vérification automatisée des contrastes et attributs ARIA (WCAG 2.2)",
      "Comparaison avant/après entre deux builds ou deux branches",
      "Rapports HTML, PDF et JSON prêts à partager avec votre équipe",
      "Fonctionnement 100 % local sans envoi de données tierces"
    ],
    requirements: {
      os: "Multiplateforme (Windows, macOS, Linux)",
      host: "Chrome 118+, Firefox 122+ ou Node.js 18+ (mode CLI)",
      memory: "100 Mo de RAM libre",
      dependencies: "Aucune pour l'extension navigateur"
    },
    downloadUrl: "",
    downloadFilename: "SnapAudit-v2.4.0-demo.txt"
  },
  {
    id: "palettesync",
    name: "PaletteSync",
    tagline: "Synchronisation fluide entre design tokens et code CSS",
    category: "Design / 3D",
    pricing: "Gratuit",
    isPro: false,
    version: "v1.3.5",
    updatedAt: "Décembre 2026",
    fileSize: "1,4 Mo",
    downloads: "11,8 k",
    compatibility: "Figma, VS Code, Penpot",
    image: "assets/palettesync.jpg",
    imageAlt: "Aperçu PaletteSync affichant des cartes de nuances bleu cobalt, indigo, violet et cyan synchronisées",
    shortDescription:
      "Reliez vos nuanciers Figma directement à vos variables CSS, Tailwind ou JSON et garantissez des contrastes lisibles sur les thèmes clair et sombre.",
    fullDescription:
      "Fini les copier-coller de codes hexadécimaux qui désynchronisent le design et le développement. PaletteSync maintient une source de vérité unique entre vos maquettes et votre dépôt Git, tout en générant automatiquement les déclinaisons sémantiques Dark / Light.",
    features: [
      "Export bidirectionnel vers variables CSS, SCSS, JSON et Style Dictionary",
      "Génération automatique de variantes Mode Sombre et Mode Clair",
      "Contrôle en direct des ratios de contraste AA et AAA",
      "Détection des couleurs orphelines ou dupliquées dans vos fichiers",
      "Raccourci rapide pour copier les tokens sous forme de snippets"
    ],
    requirements: {
      os: "Windows 10+, macOS 12+, Linux",
      host: "Figma Desktop / Web ou VS Code 1.82+",
      memory: "40 Mo de RAM libre",
      dependencies: "Compte Figma gratuit pour la synchronisation API"
    },
    downloadUrl: "",
    downloadFilename: "PaletteSync-v1.3.5-demo.txt"
  },
  {
    id: "macrodeck-ai",
    name: "MacroDeck Studio",
    tagline: "Workflows visuels et automatisations multi-étapes",
    category: "Productivité",
    pricing: "Bientôt Pro",
    isPro: true,
    version: "v1.1.0",
    updatedAt: "Décembre 2026",
    fileSize: "3,9 Mo",
    downloads: "6,4 k",
    compatibility: "Windows, macOS, VS Code",
    image: "assets/macrodeck.jpg",
    imageAlt: "Aperçu MacroDeck Studio montrant un graphe de nœuds d'automatisation reliés par des courbes lumineuses",
    shortDescription:
      "Assemblez des séquences d'actions visuelles reliant raccourcis clavier, scripts locaux, presse-papiers et notifications en un seul déclencheur.",
    fullDescription:
      "MacroDeck Studio remplace les scripts dispersés par un éditeur de nœuds intuitif et ultra rapide. Enchaînez conditions logiques, transformations de texte, appels webhook et actions système pour automatiser vos tâches répétitives en toute maîtrise.",
    features: [
      "Éditeur visuel drag-and-drop avec branches conditionnelles et boucles",
      "Déclencheurs clavier, horaires, dossiers surveillés ou webhooks locaux",
      "Bibliothèque de 40+ nœuds prêts à l'emploi (fichiers, JSON, Git, HTTP)",
      "Historique d'exécution détaillé et mode simulation pas-à-pas",
      "Partage de scénarios via un fichier .macrodeck chiffrable"
    ],
    requirements: {
      os: "Windows 10+, macOS 13+, Ubuntu 22.04+",
      host: "Application autonome ou extension VS Code 1.85+",
      memory: "128 Mo de RAM libre",
      dependencies: "Droits d'accessibilité OS requis pour les raccourcis globaux"
    },
    downloadUrl: "",
    downloadFilename: "MacroDeck-Studio-v1.1.0-beta.txt"
  },
  {
    id: "netguard-bridge",
    name: "NetGuard Bridge",
    tagline: "Inspection réseau locale et simulation de latence",
    category: "Utilitaires",
    pricing: "Bientôt Pro",
    isPro: true,
    version: "v1.5.0",
    updatedAt: "Décembre 2026",
    fileSize: "4,7 Mo",
    downloads: "9,1 k",
    compatibility: "VS Code, macOS, Windows, Linux",
    image: "assets/netguard.jpg",
    imageAlt: "Aperçu NetGuard Bridge illustrant des panneaux de surveillance de latence réseau et des courbes bleu et violet",
    shortDescription:
      "Observez vos appels API locaux, visualisez la latence en courbes fluides et simulez des coupures réseau pour fiabiliser vos applications.",
    fullDescription:
      "NetGuard Bridge agit comme un proxy d'inspection léger et confidentiel pour les développeurs web et mobile. Testez facilement la résilience de vos interfaces face à une connexion 3G lente, des erreurs HTTP 500 ou des délais d'attente sans modifier une ligne de code serveur.",
    features: [
      "Graphiques de latence et débit en temps réel par endpoint",
      "Simulation de profils réseau (3G lente, gigue, perte de paquets, hors-ligne)",
      "Réécriture à la volée de statuts HTTP et payloads JSON de test",
      "Filtrage instantané WebSocket, REST et GraphQL",
      "Journalisation chiffrée stockée exclusivement sur votre machine"
    ],
    requirements: {
      os: "Windows 10+, macOS 12+, Linux (noyau 5.15+)",
      host: "Bridge autonome avec intégration VS Code optionnelle",
      memory: "150 Mo de RAM libre",
      dependencies: "Certificat racine local généré automatiquement au premier lancement"
    },
    downloadUrl: "",
    downloadFilename: "NetGuard-Bridge-v1.5.0-beta.txt"
  }
];

const UPCOMING_ROADMAP = [
  {
    name: "ShaderForge Lite",
    category: "Design / 3D",
    eta: "T1 2027",
    summary: "Éditeur nodal GLSL temps réel avec export direct vers Three.js et Blender."
  },
  {
    name: "DocuPulse Pro",
    category: "Productivité",
    eta: "T1 2027",
    summary: "Génération assistée de notes de version et documentation technique à partir de vos commits."
  },
  {
    name: "AssetVault Local",
    category: "Utilitaires",
    eta: "T2 2027",
    summary: "Indexation ultra-rapide et compression sans perte de vos bibliothèques SVG, PNG et 3D."
  }
];
