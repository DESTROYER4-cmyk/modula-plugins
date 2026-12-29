# Guide d'installation et d'utilisation — Modula Métré BTP v1.0

**Modula Métré BTP v1.0** est un complément Excel (`.xlam`) conçu pour les métreurs, ingénieurs génie civil, techniciens BTP et bureaux d'études. Il ajoute **5 fonctions Excel personnalisées** et génère automatiquement un **classeur d'avant-métré complet en 6 onglets chaînés** (du Linéaire Général $L_g$ jusqu'au Devis Quantitatif et Estimatif en FCFA).

---

## 1. Obtenir ou compiler `Modula-Metre-BTP.xlam`

### Option A — Compilation automatique sous Windows (recommandée)

Prérequis : Microsoft Excel (2016, 2019, 2021 ou 365) et Python 3.9+.

1. Dans Excel, activez une seule fois l'accès au projet VBA :
   - **Fichier → Options → Centre de gestion de la confidentialité → Paramètres du Centre… → Paramètres des macros**
   - Cochez **Accès approuvé au modèle d'objet du projet VBA** puis validez.
2. Installez `pywin32` et lancez le script de build :
   ```bash
   pip install pywin32
   python plugins-source/modula-metre-btp/build_xlam.py
   ```
3. Le fichier compilé est créé automatiquement dans :
   `resources/downloads/Modula-Metre-BTP.xlam`.

### Option B — Import manuel sans Python (Windows ou macOS)

1. Ouvrez un nouveau classeur Excel vierge.
2. Appuyez sur **`Alt + F11`** (ou **`Fn + Option + F11`** sur macOS) pour ouvrir l'éditeur VBA.
3. Cliquez sur **Fichier → Importer un fichier…** et sélectionnez [`ModulaMetreBTP.bas`](ModulaMetreBTP.bas).
4. Fermez l'éditeur VBA, puis enregistrez le classeur au format **Complément Excel (`*.xlam`)** sous le nom `Modula-Metre-BTP.xlam`.

---

## 2. Activer le complément dans Excel

1. Ouvrez Excel puis allez dans **Fichier → Options → Compléments**.
2. En bas de la fenêtre, à côté de *Gérer*, sélectionnez **Compléments Excel** puis cliquez sur **Atteindre…**.
3. Cliquez sur **Parcourir…** et sélectionnez `Modula-Metre-BTP.xlam`.
4. Assurez-vous que **Modula-Metre-BTP** est bien coché puis cliquez sur **OK**.

> **Sécurité macros** : si Windows affiche une bannière *Blocage de sécurité* sur un fichier téléchargé, faites un clic droit sur le fichier `.xlam` → **Propriétés** → cochez **Débloquer** → **Appliquer**.

---

## 3. Générer automatiquement le classeur d'avant-métré (6 onglets)

1. Ouvrez Excel (même sur un classeur vide).
2. Appuyez sur **`Alt + F8`** pour ouvrir la fenêtre des macros.
3. Sélectionnez **`Generer_Classeur_Metre_BTP`** puis cliquez sur **Exécuter**.
4. Un nouveau classeur structuré est immédiatement généré avec les **6 onglets chaînés** :

| Onglet | Contenu | Liaison automatique |
| :--- | :--- | :--- |
| **`1_Lineaires`** | Grand I — Paramètres projet, $L_g$ (`HO` / `DO` / `AXE`), linéaires dérivés (`L_fouille`, `L_sem`, `L_fond`, `L_longrine`, `L_elev`) | Bloc maître centralisé |
| **`2_Infrastructure`** | Grand II — Terrassements, béton de propreté (150), semelles (300), amorces (350), soubassement parpaings pleins, longrines (350), remblais, évacuation (×1,25), dallage (250) | Lié aux linéaires de `1_Lineaires` |
| **`3_Superstructure`** | Grand III — Poteaux (350), murs creux 15 cm & cloisons 10 cm (déduction ouvertures/raidisseurs), linteaux & raidisseurs, poutres & chaînage haut, dalle pleine (déduc. trémies), escalier | Lié à `1_Lineaires` |
| **`4_Aciers`** | Grand IV — Bordereau de ferraillage (`HA6` à `HA25`) + récapitulatif par diamètre, total kg/tonnes et nombre de barres de 12 m | Utilise `=POIDS_ACIER(...)` & `1_Lineaires!B13` |
| **`5_Synthese_Materiaux`** | Grand V.1 — Bon de commande global : ciment ventilé par lot (sacs 50 kg), sable (m³), gravier (m³), eau (L), parpaings pleins/creux, aciers (kg / t) | Consolide les onglets 2, 3 et 4 |
| **`6_DQE_FCFA`** | Grand V.2 — Devis Quantitatif et Estimatif en **FCFA** (Lots I à IV, Total HT, TVA 18 % modifiable, Total TTC) | Quantités liées aux onglets 2 à 4 |

**Code couleur des cellules :**
- **Bleu clair** : cellules modifiables (dimensions, méthode `HO`/`DO`/`AXE`, taux de perte, prix unitaires FCFA).
- **Blanc / Gris** : formules automatiques (ne pas écraser).
- **Violet doux** : totaux généraux et résultats clés.

---

## 4. Référence des 5 fonctions personnalisées (UDF)

Une fois le complément activé, les formules suivantes sont disponibles dans n'importe quel classeur Excel *(en Excel français, utilisez le point-virgule `;` comme séparateur d'arguments)* :

### `LONGUEUR_DEVELOPPEE`
Calcule le linéaire développé à l'axe depuis une mesure Hors-Œuvre (`HO`), Dans-Œuvre (`DO`) ou à l'Axe (`AXE`).
```excel
=LONGUEUR_DEVELOPPEE(longueur_saisie; methode; epaisseur_mur_m; [nb_angles])
```
- Exemple : `=LONGUEUR_DEVELOPPEE(44; "HO"; 0,20; 4)` → `43,20 m`
- Exemple : `=LONGUEUR_DEVELOPPEE(42,4; "DO"; 0,20; 4)` → `43,20 m`

### `NB_PARPAINGS`
Retourne le nombre entier supérieur de blocs en incluant les joints (2 cm par défaut) et le taux de casse (5 % par défaut).
```excel
=NB_PARPAINGS(surface_nette_m2; [longueur_bloc_cm]; [hauteur_bloc_cm]; [joint_cm]; [perte_pct])
```
- Exemple : `=NB_PARPAINGS(100; 40; 20; 2; 5)` → `1 137` blocs

### `DOSAGE_BETON`
Retourne la quantité d'un composant béton selon le dosage (`150`, `250`, `300`, `350` ou `400` kg/m³).
```excel
=DOSAGE_BETON(volume_m3; dosage_kg; materiau)
```
Valeurs de `materiau` : `"ciment_sacs"` (sacs de 50 kg), `"sable_m3"`, `"gravier_m3"`, `"eau_litres"`.
- Exemple : `=DOSAGE_BETON(10; 350; "ciment_sacs")` → `70` sacs

### `MORTIER_HOURDAGE`
Calcule les quantités de mortier (dosage **250 kg/m³**) pour monter les parpaings.
```excel
=MORTIER_HOURDAGE(surface_nette_m2; epaisseur_mur_cm; materiau)
```
Valeurs de `materiau` : `"ciment_sacs"` (sacs de 50 kg), `"sable_m3"`.
- Exemple : `=MORTIER_HOURDAGE(100; 15; "ciment_sacs")` → `12,08` sacs

### `POIDS_ACIER`
Calcule le poids théorique en kg selon la formule $(d^2 / 162) \times L \times (1 + \text{perte}/100)$.
```excel
=POIDS_ACIER(diametre_mm; longueur_m; [perte_pct])
```
- Exemple : `=POIDS_ACIER(12; 100; 5)` → `93,33` kg

---

## 5. Table de référence des dosages béton (pour 1 m³)

| Dosage | Usage courant BTP | Ciment (50 kg) | Sable | Gravier | Eau |
| :---: | :--- | :---: | :---: | :---: | :---: |
| **150 kg/m³** | Béton de propreté | 3,0 sacs | 0,45 m³ | 0,85 m³ | 90 L |
| **250 kg/m³** | Dallage / béton courant | 5,0 sacs | 0,45 m³ | 0,85 m³ | 135 L |
| **300 kg/m³** | Semelles & fondations | 6,0 sacs | 0,43 m³ | 0,83 m³ | 155 L |
| **350 kg/m³** | Béton armé (poteaux, poutres, dalle) | 7,0 sacs | 0,40 m³ | 0,80 m³ | 175 L |
| **400 kg/m³** | Béton armé haute résistance | 8,0 sacs | 0,40 m³ | 0,80 m³ | 200 L |
