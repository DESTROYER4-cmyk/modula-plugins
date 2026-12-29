# Guide d'installation et d'utilisation — Modula Métré BTP v1.0

**Modula Métré BTP v1.0** est un complément Excel (`.xlam`) complet en français dédié à l'avant-métré bâtiment et génie civil. Il fournit **5 fonctions Excel personnalisées (UDF)** ainsi qu'un **générateur automatique de classeur chaîné sur 6 onglets** suivant la chronologie réelle d'un avant-métré BTP (de la saisie HO / DO / AXE jusqu'au bon de commande matériaux et au DQE en FCFA).

---

## 1. Prérequis

- **Microsoft Excel** (Windows) : Excel 2010, 2013, 2016, 2019, 2021 ou Microsoft 365.
- Macros activées pour les compléments de confiance.
- *(Optionnel, uniquement pour recompiler le `.xlam` depuis le `.bas`)* : Python 3.9+ et `pywin32` (`pip install pywin32`).

---

## 2. Générer le fichier `.xlam` (si vous partez du source `.bas`)

Si vous ne disposez pas encore de `resources/downloads/Modula-Metre-BTP.xlam` :

1. Dans Excel, activez une seule fois l'accès programmatique au projet VBA :
   - **Fichier → Options → Centre de gestion de la confidentialité → Paramètres du Centre de gestion de la confidentialité → Paramètres des macros**
   - Cochez **« Accès approuvé au modèle d'objet du projet VBA »** puis validez.
2. Ouvrez un terminal à la racine du projet et exécutez :
   ```bash
   pip install pywin32
   python plugins-source/modula-metre-btp/build_xlam.py
   ```
3. Le script convertit automatiquement `ModulaMetreBTP.bas` en ANSI `cp1252` (pour préserver les accents français) et génère le fichier binaire :
   ```text
   resources/downloads/Modula-Metre-BTP.xlam
   ```

---

## 3. Installer et activer `Modula-Metre-BTP.xlam` dans Excel

### Étape A — Débloquer le fichier téléchargé (important sous Windows)
1. Faites un clic droit sur `Modula-Metre-BTP.xlam` → **Propriétés**.
2. En bas de l'onglet **Général**, si une case **Débloquer** apparaît, cochez-la puis cliquez sur **OK**.

### Étape B — Copier le complément dans le dossier AddIns d'Excel (recommandé)
Copiez `Modula-Metre-BTP.xlam` dans le dossier des compléments Excel :
```text
%APPDATA%\Microsoft\AddIns\
```
*(Collez cette ligne dans la barre d'adresse de l'Explorateur Windows pour ouvrir directement le dossier.)*

### Étape C — Activer le complément dans Excel
1. Ouvrez **Excel**.
2. Allez dans **Fichier → Options → Compléments**.
3. En bas, en face de **Gérer**, sélectionnez **Compléments Excel**, puis cliquez sur **Atteindre...**.
4. Cochez **Modula-Metre-BTP** (ou cliquez sur **Parcourir...** pour pointer vers votre fichier `Modula-Metre-BTP.xlam`).
5. Cliquez sur **OK**.

> [!TIP]
> Une fois activé, le complément est chargé automatiquement à chaque ouverture d'Excel. Ses formules et macros sont disponibles dans **tous** vos classeurs.

---

## 4. Lancer la génération automatique des 6 onglets (`Alt + F8`)

1. Ouvrez un nouveau classeur vierge Excel (ou le classeur de votre projet).
2. Appuyez sur **`Alt + F8`** pour ouvrir la boîte de dialogue **Macro**.
3. Sélectionnez **`Generer_Classeur_Metre_BTP`** puis cliquez sur **Exécuter**.

> [!NOTE]
> Les macros d'un complément `.xlam` n'apparaissent parfois pas directement dans la liste filtrée `Alt + F8`. Si la liste est vide, saisissez exactement `Generer_Classeur_Metre_BTP` dans le champ **Nom de la macro** puis cliquez sur **Exécuter**.

### Sous-macros individuelles (régénération d'un seul onglet)
Vous pouvez également relancer un onglet isolément via `Alt + F8` :

| Macro | Onglet généré / réinitialisé |
| :--- | :--- |
| `Generer_Onglet_1_Lineaires` | `1_Lineaires` |
| `Generer_Onglet_2_Infrastructure` | `2_Infrastructure` |
| `Generer_Onglet_3_Superstructure` | `3_Superstructure` |
| `Generer_Onglet_4_Aciers` | `4_Aciers` |
| `Generer_Onglet_5_Synthese_Materiaux` | `5_Synthese_Materiaux` |
| `Generer_Onglet_6_DQE_FCFA` | `6_DQE_FCFA` |

---

## 5. Architecture des 6 onglets chaînés

1. **`1_Lineaires` (Grand I — Bloc maître centralisé)**
   - Paramètres du projet (épaisseurs murs, format parpaings `40×20 cm`, joint `2 cm`, casse `5 %`, pertes aciers `5 %`, foisonnement `1,25`).
   - Calcul du linéaire général ($L_g$) via `=LONGUEUR_DEVELOPPEE(...)` avec menu déroulant **`HO` / `DO` / `AXE`** et nombre d'angles.
   - Calcul automatique des linéaires dérivés avec déduction des nœuds : $L_{\text{fouille}}$, $L_{\text{sem}}$, $L_{\text{fond}}$, $L_{\text{longrine}}$, $L_{\text{élév}}$.
2. **`2_Infrastructure` (Grand II — Fondations & Terrassements)**
   - Décapage terre végétale, fouilles en rigole ($L_{\text{fouille}}$) et fouilles en puits.
   - Béton de propreté (`150 kg/m³` avec débord), semelles filantes & isolées (`300 kg/m³`), amorces de poteaux (`350 kg/m³`).
   - Murs de soubassement en parpaings pleins ($L_{\text{fond}}$ → nombre de blocs + mortier).
   - Longrines / chaînage bas (`350 kg/m³`, $L_{\text{longrine}}$).
   - Remblais autour des fondations ($V_{\text{fouilles}} - V_{\text{enterrés}}$), remblai sous dallage, évacuation terres excédentaires (foisonnement `1,25`) et dallage (`250 kg/m³`).
3. **`3_Superstructure` (Grand III — Élévation & Planchers)**
   - Poteaux en élévation (`350 kg/m³`).
   - Maçonnerie en parpaings creux 20 cm, 15 cm et 10 cm (option) avec déduction des ouvertures et raidisseurs.
   - Linteaux (avec appuis) & raidisseurs (`350 kg/m³`), poutres & chaînage haut (`350 kg/m³`), dalle pleine (déduction trémies) et escalier (paillasse + marches + palier).
4. **`4_Aciers` (Grand IV — Ferraillage)**
   - Bordereau détaillé par élément et diamètre (`HA6` à `HA25`) utilisant `=POIDS_ACIER(...)`.
   - Récapitulatif automatique par diamètre (longueur totale, poids en kg et tonnes, nombre estimatif de barres de 12 m).
5. **`5_Synthese_Materiaux` (Grand V.1 — Bon de commande global)**
   - Ventilation du **ciment** (sacs de 50 kg et tonnes) par lot et ouvrage.
   - Totaux consolidés de **sable** (m³), **gravier** (m³), **eau** (litres/m³), **parpaings** pleins & creux par épaisseur et **aciers HA** (kg / tonnes).
6. **`6_DQE_FCFA` (Grand V.2 — Devis Quantitatif et Estimatif)**
   - Lots I à IV reliés automatiquement aux onglets précédents.
   - Saisie des **Prix Unitaires (FCFA)** dans les cellules crème (texte bleu) → sous-totaux par lot, Total HT, TVA paramétrable (`18 %` par défaut) et Total TTC en FCFA.

> [!IMPORTANT]
> **Code couleur du classeur :** ne modifiez que les **cellules sur fond crème (texte bleu)**. Toutes les autres cellules contiennent des formules chaînées automatiquement.

---

## 6. Référence des 5 fonctions Excel personnalisées (UDF)

> **Rappel Excel en français :** lorsque vous saisissez une formule manuellement dans Excel en français, utilisez le **point-virgule `;`** comme séparateur d'arguments (et la virgule pour les décimales).

### 1. `LONGUEUR_DEVELOPPEE`
Calcule la longueur développée à l'axe depuis une mesure HO, DO ou AXE.
```excel
=LONGUEUR_DEVELOPPEE(longueur_saisie; methode; epaisseur_mur_m; [nb_angles])
```
- `methode` : `"AXE"`, `"HO"` (Hors-Œuvre : `L - n×e`) ou `"DO"` (Dans-Œuvre : `L + n×e`).
- `nb_angles` : optionnel, défaut `4`.
- Exemple : `=LONGUEUR_DEVELOPPEE(44; "HO"; 0,20; 4)` → **`43,20`** m.

### 2. `NB_PARPAINGS`
Calcule le nombre de blocs arrondi à l'entier supérieur (joints et casse inclus).
```excel
=NB_PARPAINGS(surface_nette_m2; [longueur_bloc_cm]; [hauteur_bloc_cm]; [joint_cm]; [perte_pct])
```
- Valeurs par défaut : `40` cm, `20` cm, joint `2` cm, perte `5` %.
- Exemple : `=NB_PARPAINGS(100)` → **`1 137`** parpaings.

### 3. `DOSAGE_BETON`
Retourne le besoin en constituant pour un volume de béton et un dosage donnés.
```excel
=DOSAGE_BETON(volume_m3; dosage_kg; materiau)
```
- `materiau` : `"ciment_sacs"` (sacs 50 kg), `"sable_m3"`, `"gravier_m3"`, `"eau_litres"`.
- Dosages standards : `150`, `250`, `300`, `350`, `400` kg/m³.
- Exemple : `=DOSAGE_BETON(10; 350; "ciment_sacs")` → **`70`** sacs.

### 4. `MORTIER_HOURDAGE`
Calcule le mortier de hourdage (dosage `250 kg/m³`) pour monter les parpaings.
```excel
=MORTIER_HOURDAGE(surface_nette_m2; epaisseur_mur_cm; materiau)
```
- `materiau` : `"ciment_sacs"` (sacs 50 kg) ou `"sable_m3"` *(+ `"eau_litres"`, `"volume_m3"` en bonus)*.
- Exemple : `=MORTIER_HOURDAGE(100; 20; "ciment_sacs")` → **`15`** sacs.

### 5. `POIDS_ACIER`
Calcule le poids théorique d'une barre HA en kilogrammes selon la formule $(d^2 / 162) \times L \times (1 + \text{perte}/100)$.
```excel
=POIDS_ACIER(diametre_mm; longueur_m; [perte_pct])
```
- `perte_pct` : optionnel, défaut `5` %.
- Exemple : `=POIDS_ACIER(12; 100; 5)` → **`93,33`** kg.

---

## 7. Dépannage rapide

| Symptôme | Solution |
| :--- | :--- |
| `#NOM?` (`#NAME?`) dans les formules | Vérifiez que le complément `Modula-Metre-BTP.xlam` est bien coché dans **Options → Compléments Excel** et que les macros sont activées. |
| Avertissement de sécurité « Macros bloquées » | Clic droit sur le `.xlam` → **Propriétés** → cocher **Débloquer**. |
| `Alt + F8` n'affiche pas la macro | Tapez `Generer_Classeur_Metre_BTP` directement dans le champ **Nom de la macro** puis cliquez sur **Exécuter**. |
| Erreur d'accès `VBProject` dans `build_xlam.py` | Activez **« Accès approuvé au modèle d'objet du projet VBA »** dans le Centre de gestion de la confidentialité d'Excel. |
| Caractères accentués corrompus après import manuel dans VBE | Utilisez `build_xlam.py` qui convertit automatiquement `ModulaMetreBTP.bas` en ANSI `cp1252` avant l'import. |

---

*Modula Métré BTP v1.0 — Modula Plugins (Génie Civil / BTP)*
