Attribute VB_Name = "ModulaMetreBTP"
Option Explicit

' =============================================================================
' MODULE VBA : ModulaMetreBTP
' COMPLEMENT : Modula Metre BTP v1.0 (.xlam)
' AUTEUR     : Modula Plugins (Génie Civil / BTP)
' DESCRIPTION:
'   Suite complète d'avant-métré bâtiment chaîné en français :
'     - 5 fonctions Excel personnalisées (UDF) :
'         * LONGUEUR_DEVELOPPEE
'         * NB_PARPAINGS
'         * DOSAGE_BETON
'         * MORTIER_HOURDAGE
'         * POIDS_ACIER
'     - Générateur automatique de classeur chaîné sur 6 onglets :
'         1. 1_Lineaires          (Grand I   - Bloc maître centralisé)
'         2. 2_Infrastructure     (Grand II  - Fondations & Terrassements)
'         3. 3_Superstructure     (Grand III - Élévation & Planchers)
'         4. 4_Aciers             (Grand IV  - Ferraillage HA6 à HA25)
'         5. 5_Synthese_Materiaux (Grand V.1 - Bon de commande global)
'         6. 6_DQE_FCFA           (Grand V.2 - Devis Quantitatif et Estimatif)
'
' COMPATIBILITE : Excel 2010 / 2013 / 2016 / 2019 / 2021 / Microsoft 365
' NOTE          : Toutes les formules injectées utilisent les noms anglais
'                 standards avec la virgule (Excel les traduit en français).
' =============================================================================

' --- Noms des 6 onglets ---
Private Const NOM_S1 As String = "1_Lineaires"
Private Const NOM_S2 As String = "2_Infrastructure"
Private Const NOM_S3 As String = "3_Superstructure"
Private Const NOM_S4 As String = "4_Aciers"
Private Const NOM_S5 As String = "5_Synthese_Materiaux"
Private Const NOM_S6 As String = "6_DQE_FCFA"

' --- Coordonnées maîtres : 1_Lineaires ---
Private Const S1_EP_MUR_EXT As String = "C11"
Private Const S1_EP_CLOISON As String = "C12"
Private Const S1_EP_SOUB As String = "C13"
Private Const S1_BLOC_L As String = "C14"
Private Const S1_BLOC_H As String = "C15"
Private Const S1_JOINT As String = "C16"
Private Const S1_PERTE_BLOC As String = "C17"
Private Const S1_PERTE_ACIER As String = "C18"
Private Const S1_FOISON As String = "C19"
Private Const S1_EMP_POTEAU As String = "C20"

Private Const S1_LG_PORTEURS As String = "F27"
Private Const S1_LG_CLOISONS As String = "F28"

Private Const S1_NB_PUITS As String = "C32"
Private Const S1_DED_PUITS As String = "F32"
Private Const S1_NB_AMORCES As String = "C33"
Private Const S1_DED_AMORCES As String = "F33"
Private Const S1_NB_POTEAUX As String = "C34"
Private Const S1_DED_POTEAUX As String = "F34"

Private Const S1_L_FOUILLE As String = "E37"
Private Const S1_L_SEM As String = "E38"
Private Const S1_L_FOND As String = "E39"
Private Const S1_L_LONGRINE As String = "E40"
Private Const S1_L_ELEV_EXT As String = "E41"
Private Const S1_L_ELEV_CL As String = "E42"
Private Const S1_L_ELEV As String = "E43"

' --- Coordonnées clés : 2_Infrastructure ---
Private Const S2_DECAPAGE As Long = 6
Private Const S2_FOUILLE_RIG As Long = 7
Private Const S2_FOUILLE_PUITS As Long = 8
Private Const S2_SOUS_TOT_FOUILLE As Long = 9

Private Const S2_BP_FIL As Long = 13
Private Const S2_BP_ISO As Long = 14
Private Const S2_SEM_FIL As Long = 15
Private Const S2_SEM_ISO As Long = 16
Private Const S2_AMORCES As Long = 17
Private Const S2_SOUS_TOT_BET_FOND As Long = 18

Private Const S2_MUR_SOUB As Long = 22
Private Const S2_LONGRINE As Long = 26

Private Const S2_VOL_ENTERRES As Long = 30
Private Const S2_REMBLAI_FOND As Long = 31
Private Const S2_REMBLAI_DALL As Long = 32
Private Const S2_EVAC_TERRES As Long = 33
Private Const S2_DALLAGE As Long = 34

' --- Coordonnées clés : 3_Superstructure ---
Private Const S3_POTEAUX As Long = 6
Private Const S3_MUR_EXT_20 As Long = 10
Private Const S3_CLOISON_15 As Long = 11
Private Const S3_CLOISON_10 As Long = 12
Private Const S3_SOUS_TOT_MAC As Long = 13

Private Const S3_LINTEAUX As Long = 17
Private Const S3_RAIDISSEURS As Long = 18
Private Const S3_SOUS_TOT_LINT As Long = 19

Private Const S3_CHAINAGE_HAUT As Long = 23
Private Const S3_POUTRES As Long = 24
Private Const S3_SOUS_TOT_POUTRES As Long = 25

Private Const S3_DALLE As Long = 29

Private Const S3_ESC_PAILLASSE As Long = 33
Private Const S3_ESC_MARCHES As Long = 34
Private Const S3_ESC_PALIER As Long = 35
Private Const S3_SOUS_TOT_ESC As Long = 36

' --- Coordonnées clés : 4_Aciers ---
Private Const S4_DATA_DEBUT As Long = 6
Private Const S4_DATA_FIN As Long = 25
Private Const S4_RECAP_DEBUT As Long = 29
Private Const S4_RECAP_FIN As Long = 36
Private Const S4_RECAP_TOTAL As Long = 37

' --- Palette graphique Modula BTP ---
Private Function CouleurMarine() As Long
    CouleurMarine = RGB(26, 54, 93)       ' #1A365D - Titres principaux / Totaux
End Function

Private Function CouleurBleuAcier() As Long
    CouleurBleuAcier = RGB(43, 108, 176)  ' #2B6CB0 - En-têtes de section
End Function

Private Function CouleurAmbre() As Long
    CouleurAmbre = RGB(214, 158, 46)      ' #D69E2E - Accent chantier BTP
End Function

Private Function CouleurFondSaisie() As Long
    CouleurFondSaisie = RGB(255, 251, 235) ' #FFFBEB - Cellules éditables
End Function

Private Function CouleurTexteSaisie() As Long
    CouleurTexteSaisie = RGB(0, 61, 153)   ' Bleu technique lisible
End Function

Private Function CouleurFondSousTotal() As Long
    CouleurFondSousTotal = RGB(226, 232, 240) ' #E2E8F0 - Sous-totaux
End Function

Private Function CouleurFondZebra() As Long
    CouleurFondZebra = RGB(247, 250, 252)  ' #F7FAFC - Lignes alternées
End Function

Private Function CouleurBordure() As Long
    CouleurBordure = RGB(203, 213, 224)    ' #CBD5E0 - Bordures fines
End Function

Private Function CouleurFondNote() As Long
    CouleurFondNote = RGB(235, 248, 255)   ' #EBF8FF - Encadrés d'aide
End Function

Private Function CouleurFondTotalDoux() As Long
    CouleurFondTotalDoux = RGB(254, 243, 199) ' #FEF3C7 - Mise en avant douce
End Function

' =============================================================================
' SECTION 1 : FONCTIONS EXCEL PERSONNALISEES (UDF)
' =============================================================================

Public Function LONGUEUR_DEVELOPPEE( _
    ByVal longueur_saisie As Double, _
    ByVal methode As String, _
    ByVal epaisseur_mur_m As Double, _
    Optional ByVal nb_angles As Integer = 4) As Variant
    ' -------------------------------------------------------------------------
    ' Calcule la longueur développée à l'axe d'un ensemble de murs à partir
    ' d'une mesure Hors-Œuvre (HO), Dans-Œuvre (DO) ou déjà à l'AXE.
    '
    ' Paramètres :
    '   longueur_saisie : longueur mesurée en mètres (m)
    '   methode         : "AXE", "HO" (Hors-Œuvre) ou "DO" (Dans-Œuvre)
    '   epaisseur_mur_m : épaisseur du mur en mètres (m)
    '   nb_angles       : nombre d'angles droits (défaut : 4)
    '
    ' Formules :
    '   AXE : L = longueur_saisie
    '   HO  : L = longueur_saisie - nb_angles * epaisseur_mur_m
    '   DO  : L = longueur_saisie + nb_angles * epaisseur_mur_m
    ' -------------------------------------------------------------------------
    Dim m As String
    Dim res As Double

    If longueur_saisie < 0 Or epaisseur_mur_m < 0 Or nb_angles < 0 Then
        LONGUEUR_DEVELOPPEE = CVErr(xlErrNum)
        Exit Function
    End If

    If longueur_saisie = 0 Then
        LONGUEUR_DEVELOPPEE = 0#
        Exit Function
    End If

    m = UCase$(Trim$(methode))
    m = Replace$(m, Chr$(140), "OE")  ' Œ -> OE (ANSI)
    m = Replace$(m, ChrW(338), "OE")  ' Œ -> OE (Unicode)
    m = Replace$(m, ChrW(339), "OE")  ' œ -> OE (Unicode)
    m = Replace$(m, " ", "-")

    Select Case m
        Case "AXE"
            res = longueur_saisie
        Case "HO", "HORS-OEUVRE"
            res = longueur_saisie - (CDbl(nb_angles) * epaisseur_mur_m)
        Case "DO", "DANS-OEUVRE"
            res = longueur_saisie + (CDbl(nb_angles) * epaisseur_mur_m)
        Case Else
            LONGUEUR_DEVELOPPEE = CVErr(xlErrValue)
            Exit Function
    End Select

    If res < 0# Then res = 0#
    LONGUEUR_DEVELOPPEE = Round(res, 4)
End Function

Public Function NB_PARPAINGS( _
    ByVal surface_nette_m2 As Double, _
    Optional ByVal longueur_bloc_cm As Double = 40#, _
    Optional ByVal hauteur_bloc_cm As Double = 20#, _
    Optional ByVal joint_cm As Double = 2#, _
    Optional ByVal perte_pct As Double = 5#) As Variant
    ' -------------------------------------------------------------------------
    ' Calcule le nombre de parpaings nécessaire (arrondi à l'entier supérieur)
    ' en intégrant l'épaisseur des joints de mortier et le taux de casse/perte.
    '
    ' Formule :
    '   Surface effective d'un bloc = ((L_bloc + joint)/100) * ((H_bloc + joint)/100)
    '   Nb = ARRONDI.SUP( (surface_nette_m2 / surface_bloc) * (1 + perte_pct/100) )
    ' -------------------------------------------------------------------------
    Dim lEffM As Double
    Dim hEffM As Double
    Dim surfBloc As Double
    Dim nbBrut As Double

    If surface_nette_m2 < 0 Or longueur_bloc_cm <= 0 Or hauteur_bloc_cm <= 0 _
       Or joint_cm < 0 Or perte_pct < 0 Then
        NB_PARPAINGS = CVErr(xlErrNum)
        Exit Function
    End If

    If surface_nette_m2 = 0 Then
        NB_PARPAINGS = 0&
        Exit Function
    End If

    lEffM = (longueur_bloc_cm + joint_cm) / 100#
    hEffM = (hauteur_bloc_cm + joint_cm) / 100#
    surfBloc = lEffM * hEffM

    If surfBloc <= 0# Then
        NB_PARPAINGS = CVErr(xlErrDiv0)
        Exit Function
    End If

    nbBrut = (surface_nette_m2 / surfBloc) * (1# + perte_pct / 100#)
    NB_PARPAINGS = ArrondirSupStrict(nbBrut)
End Function

Public Function DOSAGE_BETON( _
    ByVal volume_m3 As Double, _
    ByVal dosage_kg As Double, _
    ByVal materiau As String) As Variant
    ' -------------------------------------------------------------------------
    ' Retourne la quantité d'un constituant du béton pour un volume donné (m³)
    ' et un dosage en ciment (kg/m³) selon les formulations BTP standards.
    '
    ' Valeurs reconnues pour "materiau" :
    '   "ciment_sacs" : nombre de sacs de 50 kg
    '   "sable_m3"    : volume de sable en m³
    '   "gravier_m3"  : volume de gravier en m³
    '   "eau_litres"  : volume d'eau de gâchage en litres
    '
    ' Dosages standards intégrés (par m³ de béton en place) :
    '   150 kg/m³ (propreté)  : 3 sacs | 0,45 m³ sable | 0,80 m³ gravier |  90 L eau
    '   250 kg/m³ (dallage)   : 5 sacs | 0,45 m³ sable | 0,80 m³ gravier | 135 L eau
    '   300 kg/m³ (semelles)  : 6 sacs | 0,42 m³ sable | 0,80 m³ gravier | 155 L eau
    '   350 kg/m³ (BA courant): 7 sacs | 0,40 m³ sable | 0,80 m³ gravier | 175 L eau
    '   400 kg/m³ (BA fort)   : 8 sacs | 0,38 m³ sable | 0,80 m³ gravier | 195 L eau
    ' -------------------------------------------------------------------------
    Dim mat As String
    Dim sableParM3 As Double
    Dim gravierParM3 As Double
    Dim eauParM3 As Double
    Dim dArr As Long

    If volume_m3 < 0 Or dosage_kg <= 0 Then
        DOSAGE_BETON = CVErr(xlErrNum)
        Exit Function
    End If

    If volume_m3 = 0 Then
        DOSAGE_BETON = 0#
        Exit Function
    End If

    dArr = CLng(Round(dosage_kg, 0))
    Select Case dArr
        Case 150
            sableParM3 = 0.45: gravierParM3 = 0.8: eauParM3 = 90#
        Case 250
            sableParM3 = 0.45: gravierParM3 = 0.8: eauParM3 = 135#
        Case 300
            sableParM3 = 0.42: gravierParM3 = 0.8: eauParM3 = 155#
        Case 350
            sableParM3 = 0.4:  gravierParM3 = 0.8: eauParM3 = 175#
        Case 400
            sableParM3 = 0.38: gravierParM3 = 0.8: eauParM3 = 195#
        Case Else
            ' Interpolation pragmatique pour dosage intermédiaire/personnalisé
            sableParM3 = 0.4
            gravierParM3 = 0.8
            eauParM3 = dosage_kg * 0.5
    End Select

    mat = LCase$(Trim$(materiau))
    Select Case mat
        Case "ciment_sacs", "ciment"
            DOSAGE_BETON = Round(volume_m3 * (dosage_kg / 50#), 2)
        Case "ciment_kg"
            DOSAGE_BETON = Round(volume_m3 * dosage_kg, 2)
        Case "sable_m3", "sable"
            DOSAGE_BETON = Round(volume_m3 * sableParM3, 3)
        Case "gravier_m3", "gravier"
            DOSAGE_BETON = Round(volume_m3 * gravierParM3, 3)
        Case "eau_litres", "eau"
            DOSAGE_BETON = Round(volume_m3 * eauParM3, 1)
        Case Else
            DOSAGE_BETON = CVErr(xlErrValue)
    End Select
End Function

Public Function MORTIER_HOURDAGE( _
    ByVal surface_nette_m2 As Double, _
    ByVal epaisseur_mur_cm As Double, _
    ByVal materiau As String) As Variant
    ' -------------------------------------------------------------------------
    ' Calcule les quantités de mortier de hourdage (dosage standard 250 kg/m³)
    ' pour monter un mur en parpaings 40x20 cm avec joints de 2 cm.
    '
    ' Ratio de volume de mortier (incluant ~10 % de pertes/chutes de pose) :
    '   V_mortier (m³) = surface_nette_m2 * (epaisseur_mur_cm / 100) * 0,15
    '   Soit : ~0,030 m³/m² (mur 20 cm), ~0,0225 m³/m² (15 cm), ~0,015 m³/m² (10 cm)
    '
    ' Dosage mortier 250 kg/m³ :
    '   Ciment : 250 kg/m³ = 5 sacs de 50 kg par m³ de mortier
    '   Sable  : 1,05 m³ de sable par m³ de mortier (tassement inclus)
    '   Eau    : ~180 L par m³ de mortier
    ' -------------------------------------------------------------------------
    Dim volMortier As Double
    Dim mat As String

    If surface_nette_m2 < 0 Or epaisseur_mur_cm <= 0 Then
        MORTIER_HOURDAGE = CVErr(xlErrNum)
        Exit Function
    End If

    If surface_nette_m2 = 0 Then
        MORTIER_HOURDAGE = 0#
        Exit Function
    End If

    volMortier = surface_nette_m2 * (epaisseur_mur_cm / 100#) * 0.15

    mat = LCase$(Trim$(materiau))
    Select Case mat
        Case "ciment_sacs", "ciment"
            MORTIER_HOURDAGE = Round(volMortier * (250# / 50#), 2)
        Case "sable_m3", "sable"
            MORTIER_HOURDAGE = Round(volMortier * 1.05, 3)
        Case "eau_litres", "eau"
            MORTIER_HOURDAGE = Round(volMortier * 180#, 1)
        Case "volume_m3"
            MORTIER_HOURDAGE = Round(volMortier, 3)
        Case Else
            MORTIER_HOURDAGE = CVErr(xlErrValue)
    End Select
End Function

Public Function POIDS_ACIER( _
    ByVal diametre_mm As Double, _
    ByVal longueur_m As Double, _
    Optional ByVal perte_pct As Double = 5#) As Variant
    ' -------------------------------------------------------------------------
    ' Calcule le poids théorique des armatures HA en kg :
    '   Poids (kg) = (d² / 162) * L * (1 + perte_pct / 100)
    ' -------------------------------------------------------------------------
    If diametre_mm < 0 Or longueur_m < 0 Or perte_pct < 0 Then
        POIDS_ACIER = CVErr(xlErrNum)
        Exit Function
    End If

    If diametre_mm = 0 Or longueur_m = 0 Then
        POIDS_ACIER = 0#
        Exit Function
    End If

    POIDS_ACIER = Round(((diametre_mm * diametre_mm) / 162#) * longueur_m * (1# + perte_pct / 100#), 2)
End Function

' =============================================================================
' SECTION 2 : MACRO PRINCIPALE & SOUS-MACROS INDIVIDUELLES (ALT + F8)
' =============================================================================

Public Sub Generer_Classeur_Metre_BTP()
    ' -------------------------------------------------------------------------
    ' Crée ou régénère intégralement les 6 onglets chaînés d'avant-métré BTP
    ' dans le classeur actif (ou en crée un nouveau s'il n'y en a aucun).
    ' -------------------------------------------------------------------------
    Dim wb As Workbook
    Dim ancienCalc As XlCalculation
    Dim ancienScreen As Boolean
    Dim ancienAlerts As Boolean
    Dim ancienEvents As Boolean
    Dim rep As VbMsgBoxResult

    On Error GoTo GestionErreur

    If Workbooks.Count = 0 Then
        Set wb = Workbooks.Add
    Else
        Set wb = ActiveWorkbook
    End If

    ' Sécurité si l'un des onglets existe déjà
    If FeuilleExiste(wb, NOM_S1) Or FeuilleExiste(wb, NOM_S2) Or _
       FeuilleExiste(wb, NOM_S3) Or FeuilleExiste(wb, NOM_S4) Or _
       FeuilleExiste(wb, NOM_S5) Or FeuilleExiste(wb, NOM_S6) Then
        rep = MsgBox("Des onglets Modula Métré BTP existent déjà dans ce classeur." & vbCrLf & _
                     "Voulez-vous les réinitialiser avec la structure type v1.0 ?" & vbCrLf & _
                     "(Les saisies actuelles sur ces onglets seront écrasées.)", _
                     vbYesNo + vbQuestion + vbDefaultButton2, _
                     "Modula Métré BTP v1.0")
        If rep <> vbYes Then Exit Sub
    End If

    ancienCalc = Application.Calculation
    ancienScreen = Application.ScreenUpdating
    ancienAlerts = Application.DisplayAlerts
    ancienEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Création et chaînage chronologique des 6 onglets
    Construire_1_Lineaires wb
    Construire_2_Infrastructure wb
    Construire_3_Superstructure wb
    Construire_4_Aciers wb
    Construire_5_Synthese_Materiaux wb
    Construire_6_DQE_FCFA wb

    ' Positionner les 6 onglets dans l'ordre exact
    wb.Worksheets(NOM_S1).Move Before:=wb.Worksheets(1)
    wb.Worksheets(NOM_S2).Move After:=wb.Worksheets(NOM_S1)
    wb.Worksheets(NOM_S3).Move After:=wb.Worksheets(NOM_S2)
    wb.Worksheets(NOM_S4).Move After:=wb.Worksheets(NOM_S3)
    wb.Worksheets(NOM_S5).Move After:=wb.Worksheets(NOM_S4)
    wb.Worksheets(NOM_S6).Move After:=wb.Worksheets(NOM_S5)

    Application.Calculation = xlCalculationAutomatic
    Application.CalculateFullRebuild

    wb.Worksheets(NOM_S1).Activate
    wb.Worksheets(NOM_S1).Range("C4").Select

    Application.EnableEvents = ancienEvents
    Application.DisplayAlerts = ancienAlerts
    Application.ScreenUpdating = ancienScreen

    MsgBox "Classeur Modula Métré BTP v1.0 généré avec succès !" & vbCrLf & vbCrLf & _
           "Onglets créés et chaînés :" & vbCrLf & _
           "  1. 1_Lineaires (Grand I - Paramètres & HO/DO/AXE)" & vbCrLf & _
           "  2. 2_Infrastructure (Grand II - Fondations)" & vbCrLf & _
           "  3. 3_Superstructure (Grand III - Élévation)" & vbCrLf & _
           "  4. 4_Aciers (Grand IV - Ferraillage HA6 à HA25)" & vbCrLf & _
           "  5. 5_Synthese_Materiaux (Grand V.1 - Bon de commande)" & vbCrLf & _
           "  6. 6_DQE_FCFA (Grand V.2 - Devis Estimatif FCFA)" & vbCrLf & vbCrLf & _
           "Astuce : modifiez uniquement les cellules sur fond crème (texte bleu).", _
           vbInformation, "Modula Métré BTP v1.0"
    Exit Sub

GestionErreur:
    On Error Resume Next
    Application.Calculation = ancienCalc
    Application.EnableEvents = ancienEvents
    Application.DisplayAlerts = ancienAlerts
    Application.ScreenUpdating = ancienScreen
    MsgBox "Erreur lors de la génération : " & Err.Description & " (n°" & Err.Number & ")", _
           vbCritical, "Modula Métré BTP v1.0"
End Sub

Public Sub Generer_Onglet_1_Lineaires()
    ExecuterSousMacroIndividuelle 1
End Sub

Public Sub Generer_Onglet_2_Infrastructure()
    ExecuterSousMacroIndividuelle 2
End Sub

Public Sub Generer_Onglet_3_Superstructure()
    ExecuterSousMacroIndividuelle 3
End Sub

Public Sub Generer_Onglet_4_Aciers()
    ExecuterSousMacroIndividuelle 4
End Sub

Public Sub Generer_Onglet_5_Synthese_Materiaux()
    ExecuterSousMacroIndividuelle 5
End Sub

Public Sub Generer_Onglet_6_DQE_FCFA()
    ExecuterSousMacroIndividuelle 6
End Sub

Private Sub ExecuterSousMacroIndividuelle(ByVal numOnglet As Integer)
    Dim wb As Workbook
    Dim ancienCalc As XlCalculation
    Dim ancienScreen As Boolean

    On Error GoTo ErrSub
    If Workbooks.Count = 0 Then
        Set wb = Workbooks.Add
    Else
        Set wb = ActiveWorkbook
    End If

    ancienCalc = Application.Calculation
    ancienScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Select Case numOnglet
        Case 1: Construire_1_Lineaires wb
        Case 2: Construire_2_Infrastructure wb
        Case 3: Construire_3_Superstructure wb
        Case 4: Construire_4_Aciers wb
        Case 5: Construire_5_Synthese_Materiaux wb
        Case 6: Construire_6_DQE_FCFA wb
    End Select

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    Application.ScreenUpdating = ancienScreen
    Exit Sub

ErrSub:
    On Error Resume Next
    Application.Calculation = ancienCalc
    Application.ScreenUpdating = ancienScreen
    MsgBox "Erreur sur l'onglet " & numOnglet & " : " & Err.Description, vbCritical, "Modula Métré BTP v1.0"
End Sub

' =============================================================================
' SECTION 3 : CONSTRUCTION DES 6 ONGLETS
' =============================================================================

Private Sub Construire_1_Lineaires(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim r As Long

    Set ws = ObtenirEtReinitialiserFeuille(wb, NOM_S1, RGB(26, 54, 93))
    ConfigurerStyleBase ws

    BanniereTitre ws, "A1:G2", _
        "MODULA MÉTRÉ BTP v1.0 — I. LINÉAIRES & PARAMÈTRES MAÎTRES", _
        "Bloc centralisé : tous les métrés d'infrastructure et superstructure sont chaînés automatiquement à cet onglet."

    ' --- A. Identification du projet ---
    EnTeteSection ws, "A4:G4", "I.1 — IDENTIFICATION DU PROJET"
    EcrireParametre ws, 5, "Nom du projet", "Construction Villa R+1 — Modèle Type", "", True, ""
    EcrireParametre ws, 6, "Localisation / Chantier", "Lomé, Togo", "", True, ""
    EcrireParametre ws, 7, "Date d'étude / Auteur", Date, "", True, "dd/mm/yyyy"
    EcrireParametre ws, 8, "Indice / Révision", "Avant-Métré v1.0 — Modula BTP", "", True, ""

    ' --- B. Paramètres techniques du projet ---
    EnTeteSection ws, "A10:G10", "I.2 — PARAMÈTRES TECHNIQUES DU PROJET (SAISIE CENTRALISÉE)"
    EcrireParametre ws, 11, "Épaisseur mur extérieur / élévation", 0.2, "m", True, "0.00"
    EcrireParametre ws, 12, "Épaisseur cloison intérieure", 0.15, "m", True, "0.00"
    EcrireParametre ws, 13, "Épaisseur mur de soubassement / fondation", 0.2, "m", True, "0.00"
    EcrireParametre ws, 14, "Longueur nominale parpaing (bloc standard)", 40, "cm", True, "0.0"
    EcrireParametre ws, 15, "Hauteur nominale parpaing (bloc standard)", 20, "cm", True, "0.0"
    EcrireParametre ws, 16, "Épaisseur joint de mortier", 2, "cm", True, "0.0"
    EcrireParametre ws, 17, "Taux de casse / perte parpaings", 5, "%", True, "0.0"
    EcrireParametre ws, 18, "Taux de perte / chutes aciers HA", 5, "%", True, "0.0"
    EcrireParametre ws, 19, "Coefficient de foisonnement des terres", 1.25, "coeff.", True, "0.00"
    EcrireParametre ws, 20, "Largeur / emprise moyenne poteau sur axe", 0.2, "m", True, "0.00"

    ' Fusion des libellés et observations sur lignes 5..8 et 11..20
    For r = 5 To 8
        ws.Range("A" & r & ":B" & r).Merge
        ws.Range("C" & r & ":F" & r).Merge
        ws.Range("G" & r).Value = "Information"
        ws.Range("G" & r).Font.Italic = True
        ws.Range("G" & r).Font.Color = RGB(113, 128, 150)
    Next r
    For r = 11 To 20
        ws.Range("A" & r & ":B" & r).Merge
        ws.Range("E" & r & ":G" & r).Merge
    Next r
    ws.Range("E11").Value = "Parpaings creux 20x20x40 (murs porteurs ext. et refends)"
    ws.Range("E12").Value = "Parpaings creux 15x20x40 (cloisons intérieures)"
    ws.Range("E13").Value = "Parpaings pleins 20x20x40 (soubassement enterré)"
    ws.Range("E14").Value = "Dimension fabrication standard (utilisée par NB_PARPAINGS)"
    ws.Range("E15").Value = "Dimension fabrication standard (utilisée par NB_PARPAINGS)"
    ws.Range("E16").Value = "Joint horizontal et vertical de hourdage"
    ws.Range("E17").Value = "Majoration casse transport et découpe"
    ws.Range("E18").Value = "Majoration chutes et recouvrements courants"
    ws.Range("E19").Value = "Terre foisonnée = terre en place x coefficient"
    ws.Range("E20").Value = "Déduite automatiquement aux nœuds (poteaux / amorces)"
    ws.Range("E11:E20").Font.Italic = True
    ws.Range("E11:E20").Font.Color = RGB(90, 103, 120)
    AppliquerBordures ws.Range("A5:G8")
    AppliquerBordures ws.Range("A11:G20")

    ' --- C. Calcul du Linéaire Général (Lg) via LONGUEUR_DEVELOPPEE ---
    EnTeteSection ws, "A22:G22", "I.3 — CALCUL DU LINÉAIRE GÉNÉRAL (Lg) — MÉTHODE HO / DO / AXE"
    EnTeteTableau ws, 23, Array("Désignation des ensembles", "Méthode", "Longueur saisie (m)", _
                                "Épaisseur mur (m)", "Nb angles", "Linéaire développé (m)", "Observations")

    ' Ligne 24 : Murs extérieurs (HO)
    ws.Cells(24, 1).Value = "Murs extérieurs (périphérie bâtiment)"
    ws.Cells(24, 2).Value = "HO"
    ws.Cells(24, 3).Value = 44#
    ws.Cells(24, 4).Formula = "=$" & Left$(S1_EP_MUR_EXT, 1) & "$" & Mid$(S1_EP_MUR_EXT, 2)
    ws.Cells(24, 5).Value = 4
    ws.Cells(24, 6).Formula = "=LONGUEUR_DEVELOPPEE(C24,B24,D24,E24)"
    ws.Cells(24, 7).Value = "Ex. villa 12,00 x 10,00 m (HO = 44 m)"

    ' Ligne 25 : Refend intérieur porteur (DO)
    ws.Cells(25, 1).Value = "Refends intérieurs porteurs (20 cm)"
    ws.Cells(25, 2).Value = "DO"
    ws.Cells(25, 3).Value = 9.6
    ws.Cells(25, 4).Formula = "=$C$11"
    ws.Cells(25, 5).Value = 0
    ws.Cells(25, 6).Formula = "=LONGUEUR_DEVELOPPEE(C25,B25,D25,E25)"
    ws.Cells(25, 7).Value = "Mur porteur transversal entre façades"

    ' Ligne 26 : Cloisons intérieures (AXE)
    ws.Cells(26, 1).Value = "Cloisons intérieures (15 cm)"
    ws.Cells(26, 2).Value = "AXE"
    ws.Cells(26, 3).Value = 14#
    ws.Cells(26, 4).Formula = "=$C$12"
    ws.Cells(26, 5).Value = 0
    ws.Cells(26, 6).Formula = "=LONGUEUR_DEVELOPPEE(C26,B26,D26,E26)"
    ws.Cells(26, 7).Value = "Cloisons de distribution (sans semelles)"

    ' Formats & validation HO/DO/AXE
    ConfigurerCelluleSaisie ws.Range("B24:C26"), ""
    ConfigurerCelluleSaisie ws.Range("E24:E26"), "0"
    ws.Range("C24:C26").NumberFormat = "0.00"
    ws.Range("B24:B26").HorizontalAlignment = xlCenter
    ws.Range("E24:E26").HorizontalAlignment = xlCenter
    AjouterValidationListe ws.Range("B24:B26"), "HO,DO,AXE", _
        "Choisissez HO (Hors-Œuvre), DO (Dans-Œuvre) ou AXE."
    ConfigurerCelluleFormule ws.Range("D24:D26"), "0.00"
    ConfigurerCelluleFormule ws.Range("F24:F26"), "0.00"
    ws.Range("F24:F26").Font.Bold = True

    ' Lignes totaux Lg porteurs & Lc cloisons
    ws.Cells(27, 1).Value = "LINÉAIRE GÉNÉRAL PORTEURS (Lg = Ext. + Refends)"
    ws.Range("A27:E27").Merge
    ws.Cells(27, 6).Formula = "=F24+F25"
    ws.Cells(27, 7).Value = "Base de calcul fouilles, semelles, fond., élév."
    ConfigurerCelluleTotal ws.Range("A27:G27"), False
    ws.Cells(27, 6).NumberFormat = "0.00 ""m"""

    ws.Cells(28, 1).Value = "LINÉAIRE GÉNÉRAL CLOISONS (Lc)"
    ws.Range("A28:E28").Merge
    ws.Cells(28, 6).Formula = "=F26"
    ws.Cells(28, 7).Value = "Base de calcul cloisons élévation"
    ConfigurerCelluleTotal ws.Range("A28:G28"), False
    ws.Cells(28, 6).NumberFormat = "0.00 ""m"""
    AppliquerBordures ws.Range("A23:G28")

    ' --- D. Déductions des nœuds & Linéaires dérivés ---
    EnTeteSection ws, "A30:G30", "I.4 — DÉDUCTIONS DES NŒUDS & LINÉAIRES DÉRIVÉS (CHAÎNAGE AUTOMATIQUE)"
    EnTeteTableau ws, 31, Array("Type de nœud à déduire", "Unité", "Nombre", _
                                "Mode déduction", "Emprise unit. (m)", "Total déduit (m)", "Usage")

    ws.Cells(32, 1).Value = "Puits / semelles isolées sur alignement"
    ws.Cells(32, 2).Value = "u": ws.Cells(32, 3).Value = 4
    ws.Cells(32, 4).Value = "Largeur fouille"
    ws.Cells(32, 5).Value = 1.2
    ws.Cells(32, 6).Formula = "=C32*E32"
    ws.Cells(32, 7).Value = "Déduit de L_fouille & L_sem"

    ws.Cells(33, 1).Value = "Amorces de poteaux (en soubassement)"
    ws.Cells(33, 2).Value = "u": ws.Cells(33, 3).Value = 12
    ws.Cells(33, 4).Value = "Paramètre C20"
    ws.Cells(33, 5).Formula = "=$C$20"
    ws.Cells(33, 6).Formula = "=C33*E33"
    ws.Cells(33, 7).Value = "Déduit de L_fond"

    ws.Cells(34, 1).Value = "Poteaux / raidisseurs (en élévation)"
    ws.Cells(34, 2).Value = "u": ws.Cells(34, 3).Value = 12
    ws.Cells(34, 4).Value = "Paramètre C20"
    ws.Cells(34, 5).Formula = "=$C$20"
    ws.Cells(34, 6).Formula = "=C34*E34"
    ws.Cells(34, 7).Value = "Déduit de L_elev (murs ext./ref.)"

    ConfigurerCelluleSaisie ws.Range("C32:C34"), "0"
    ConfigurerCelluleSaisie ws.Range("E32"), "0.00"
    ConfigurerCelluleFormule ws.Range("E33:E34"), "0.00"
    ConfigurerCelluleFormule ws.Range("F32:F34"), "0.00"
    ws.Range("B32:B34").HorizontalAlignment = xlCenter
    ws.Range("D32:D34").HorizontalAlignment = xlCenter
    AppliquerBordures ws.Range("A31:G34")

    ' Tableau final des linéaires dérivés (lignes 36..43)
    EnTeteTableau ws, 36, Array("Code Linéaire", "Désignation dérivée", "Formule / Règle", _
                                "Origine", "Valeur retenue", "Unité", "Onglet consommateur")
    ws.Range("A37:G43").Font.Size = 10

    EcrireLineaireDerive ws, 37, "L_fouille", "Fouilles en rigole", "Lg - Emprise puits isolés", "F27 - F32", "=MAX(0,F27-F32)", "2_Infrastructure"
    EcrireLineaireDerive ws, 38, "L_sem", "Béton de propreté & semelles filantes", "Lg - Emprise puits isolés", "F27 - F32", "=MAX(0,F27-F32)", "2_Infrastructure"
    EcrireLineaireDerive ws, 39, "L_fond", "Murs soubassement (parpaings pleins)", "Lg - Emprise amorces poteaux", "F27 - F33", "=MAX(0,F27-F33)", "2_Infrastructure"
    EcrireLineaireDerive ws, 40, "L_longrine", "Longrines / Chaînage bas & haut", "Linéaire général continu", "F27", "=F27", "2_Infra & 3_Super"
    EcrireLineaireDerive ws, 41, "L_elev_ext", "Murs élévation extérieurs & refends", "Lg - Emprise poteaux élév.", "F27 - F34", "=MAX(0,F27-F34)", "3_Superstructure"
    EcrireLineaireDerive ws, 42, "L_elev_cl", "Cloisons intérieures (15 cm)", "Linéaire général cloisons", "F28", "=F28", "3_Superstructure"

    ws.Cells(43, 1).Value = "L_elev"
    ws.Cells(43, 2).Value = "TOTAL Murs élévation + cloisons"
    ws.Cells(43, 3).Value = "L_elev_ext + L_elev_cl"
    ws.Cells(43, 4).Value = "E41 + E42"
    ws.Cells(43, 5).Formula = "=E41+E42"
    ws.Cells(43, 6).Value = "m"
    ws.Cells(43, 7).Value = "Synthèse linéaire élévation"
    ConfigurerCelluleTotal ws.Range("A43:G43"), True
    ws.Cells(43, 5).NumberFormat = "0.00"
    ws.Cells(43, 6).HorizontalAlignment = xlCenter
    AppliquerBordures ws.Range("A36:G43")

    ' Encadré légende couleurs
    ws.Range("A45:G46").Merge
    ws.Range("A45").Value = "LÉGENDE :  Cellules crème (texte bleu) = saisie utilisateur modifiable   |   " & _
                            "Cellules blanches/grises = formules automatiques protégées logiquement   |   " & _
                            "HO : Hors-Œuvre (L - n×e)   |   DO : Dans-Œuvre (L + n×e)   |   AXE : Déjà à l'axe"
    ws.Range("A45:G46").Interior.Color = CouleurFondNote()
    ws.Range("A45:G46").Font.Color = CouleurMarine()
    ws.Range("A45:G46").Font.Size = 9.5
    ws.Range("A45:G46").WrapText = True
    ws.Range("A45:G46").VerticalAlignment = xlCenter
    ws.Range("A45:G46").HorizontalAlignment = xlCenter
    ws.Range("A45:G46").Borders.Color = CouleurBleuAcier()

    ' Largeurs de colonnes
    ws.Columns("A").ColumnWidth = 28
    ws.Columns("B").ColumnWidth = 28
    ws.Columns("C").ColumnWidth = 20
    ws.Columns("D").ColumnWidth = 18
    ws.Columns("E").ColumnWidth = 16
    ws.Columns("F").ColumnWidth = 18
    ws.Columns("G").ColumnWidth = 34
    AjusterHauteurs ws, 1, 46, 20
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 20
    ws.Rows(45).RowHeight = 18
    ws.Rows(46).RowHeight = 18

    ws.Activate
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
    ConfigurerMiseEnPage ws, xlLandscape
End Sub

Private Sub Construire_2_Infrastructure(ByVal wb As Workbook)
    Dim ws As Worksheet

    Set ws = ObtenirEtReinitialiserFeuille(wb, NOM_S2, RGB(43, 108, 176))
    ConfigurerStyleBase ws

    BanniereTitre ws, "A1:L2", _
        "MODULA MÉTRÉ BTP v1.0 — II. INFRASTRUCTURE (TERRASSEMENTS & FONDATIONS)", _
        "Onglet relié automatiquement aux linéaires et paramètres maîtres de l'onglet 1_Lineaires."

    ' --- II.1 TERRASSEMENTS ---
    EnTeteSection ws, "A4:L4", "II.1 — TERRASSEMENTS"
    EnTeteTableau ws, 5, Array("Code", "Désignation des travaux", "Nb", "Longueur (m)", _
                               "Largeur (m)", "Prof. / Ép. (m)", "Volume (m³)", "Observations / Lien", _
                               "", "", "", "")
    ws.Range("H5:L5").Merge

    ' Décapage terre végétale
    ws.Cells(S2_DECAPAGE, 1).Value = "II.1.1"
    ws.Cells(S2_DECAPAGE, 2).Value = "Décapage terre végétale (emprise + 1,00 m débord)"
    ws.Cells(S2_DECAPAGE, 3).Value = 1
    ws.Cells(S2_DECAPAGE, 4).Value = 14#
    ws.Cells(S2_DECAPAGE, 5).Value = 12#
    ws.Cells(S2_DECAPAGE, 6).Value = 0.2
    ws.Cells(S2_DECAPAGE, 7).Formula = "=C6*D6*E6*F6"
    ws.Cells(S2_DECAPAGE, 8).Value = "À évacuer avec foisonnement (voir II.5)"

    ' Fouilles en rigole (reliées à L_fouille)
    ws.Cells(S2_FOUILLE_RIG, 1).Value = "II.1.2"
    ws.Cells(S2_FOUILLE_RIG, 2).Value = "Fouilles en rigole (semelles filantes)"
    ws.Cells(S2_FOUILLE_RIG, 3).Value = 1
    ws.Cells(S2_FOUILLE_RIG, 4).Formula = "='" & NOM_S1 & "'!" & S1_L_FOUILLE
    ws.Cells(S2_FOUILLE_RIG, 5).Value = 0.6
    ws.Cells(S2_FOUILLE_RIG, 6).Value = 0.8
    ws.Cells(S2_FOUILLE_RIG, 7).Formula = "=C7*D7*E7*F7"
    ws.Cells(S2_FOUILLE_RIG, 8).Value = "Chaîné à 1_Lineaires!E37 (L_fouille)"

    ' Fouilles en puits isolés
    ws.Cells(S2_FOUILLE_PUITS, 1).Value = "II.1.3"
    ws.Cells(S2_FOUILLE_PUITS, 2).Value = "Fouilles en puits (semelles isolées)"
    ws.Cells(S2_FOUILLE_PUITS, 3).Formula = "='" & NOM_S1 & "'!" & S1_NB_PUITS
    ws.Cells(S2_FOUILLE_PUITS, 4).Value = 1.2
    ws.Cells(S2_FOUILLE_PUITS, 5).Value = 1.2
    ws.Cells(S2_FOUILLE_PUITS, 6).Value = 1.2
    ws.Cells(S2_FOUILLE_PUITS, 7).Formula = "=C8*D8*E8*F8"
    ws.Cells(S2_FOUILLE_PUITS, 8).Value = "Nb lié à 1_Lineaires!C32"

    ws.Range("H6:L6").Merge: ws.Range("H7:L7").Merge: ws.Range("H8:L8").Merge: ws.Range("H9:L9").Merge
    ConfigurerCelluleSaisie ws.Range("C6:F6"), "0.00"
    ConfigurerCelluleSaisie ws.Range("C7"), "0"
    ConfigurerCelluleSaisie ws.Range("E7:F7"), "0.00"
    ConfigurerCelluleSaisie ws.Range("D8:F8"), "0.00"
    ws.Cells(6, 3).NumberFormat = "0"
    ConfigurerCelluleFormule ws.Range("D7"), "0.00"
    ConfigurerCelluleFormule ws.Range("C8"), "0"
    ConfigurerCelluleFormule ws.Range("G6:G8"), "0.00"

    ' Sous-total fouilles (hors décapage)
    ws.Cells(S2_SOUS_TOT_FOUILLE, 1).Value = "ST"
    ws.Cells(S2_SOUS_TOT_FOUILLE, 2).Value = "Sous-total Fouilles (rigole + puits)"
    ws.Cells(S2_SOUS_TOT_FOUILLE, 7).Formula = "=G7+G8"
    ws.Cells(S2_SOUS_TOT_FOUILLE, 8).Value = "Hors décapage de surface"
    ConfigurerCelluleTotal ws.Range("A9:L9"), False
    ws.Cells(9, 7).NumberFormat = "0.00"
    AppliquerBordures ws.Range("A5:L9")

    ' --- II.2 BETONS DE FONDATION ---
    EnTeteSection ws, "A11:L11", "II.2 — BÉTON DE PROPRETÉ (150 kg/m³), SEMELLES (300 kg/m³) & AMORCES (350 kg/m³)"
    EnTeteTableau ws, 12, Array("Code", "Ouvrage béton", "Nb", "Longueur (m)", "Largeur (m)", _
                                "Haut. / Ép. (m)", "Volume (m³)", "Dosage (kg/m³)", _
                                "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")

    ' BP semelles filantes (débord 0,05 m de chaque côté => +0,10 m)
    EcrireLigneBeton ws, S2_BP_FIL, "II.2.1", "Béton de propreté sous semelles filantes (+débord)", _
        "1", "='" & NOM_S1 & "'!" & S1_L_SEM, 0.7, 0.05, 150, True, False
    ' BP semelles isolées
    EcrireLigneBeton ws, S2_BP_ISO, "II.2.2", "Béton de propreté sous semelles isolées (+débord)", _
        "='" & NOM_S1 & "'!" & S1_NB_PUITS, 1.3, 1.3, 0.05, 150, False, False
    ' Semelles filantes
    EcrireLigneBeton ws, S2_SEM_FIL, "II.2.3", "Semelles filantes en béton armé", _
        "1", "='" & NOM_S1 & "'!" & S1_L_SEM, 0.6, 0.25, 300, True, False
    ' Semelles isolées
    EcrireLigneBeton ws, S2_SEM_ISO, "II.2.4", "Semelles isolées en béton armé", _
        "='" & NOM_S1 & "'!" & S1_NB_PUITS, 1.2, 1.2, 0.35, 300, False, False
    ' Amorces poteaux
    EcrireLigneBeton ws, S2_AMORCES, "II.2.5", "Amorces de poteaux en fondation", _
        "='" & NOM_S1 & "'!" & S1_NB_AMORCES, 0.2, 0.2, 0.8, 350, False, False

    ws.Cells(S2_SOUS_TOT_BET_FOND, 1).Value = "ST"
    ws.Cells(S2_SOUS_TOT_BET_FOND, 2).Value = "Sous-total Bétons de fondation (propreté + semelles + amorces)"
    ws.Cells(S2_SOUS_TOT_BET_FOND, 7).Formula = "=SUM(G13:G17)"
    ws.Cells(S2_SOUS_TOT_BET_FOND, 9).Formula = "=SUM(I13:I17)"
    ws.Cells(S2_SOUS_TOT_BET_FOND, 10).Formula = "=SUM(J13:J17)"
    ws.Cells(S2_SOUS_TOT_BET_FOND, 11).Formula = "=SUM(K13:K17)"
    ws.Cells(S2_SOUS_TOT_BET_FOND, 12).Formula = "=SUM(L13:L17)"
    ConfigurerCelluleTotal ws.Range("A18:L18"), False
    ws.Range("G18,I18").NumberFormat = "0.00"
    ws.Range("J18:K18").NumberFormat = "0.000"
    ws.Cells(18, 12).NumberFormat = "#,##0"
    AppliquerBordures ws.Range("A12:L18")

    ' --- II.3 MURS DE SOUBASSEMENT ---
    EnTeteSection ws, "A20:L20", "II.3 — MURS DE SOUBASSEMENT / FONDATION (PARPAINGS PLEINS)"
    EnTeteTableau ws, 21, Array("Code", "Ouvrage maçonnerie", "Nb", "Longueur (m)", "Hauteur (m)", _
                                "Surf. brute (m²)", "Déductions (m²)", "Surf. nette (m²)", _
                                "Ép. mur (cm)", "Nb parpaings (u)", "Mortier Cim. (sacs)", "Mortier Sable (m³)")

    ws.Cells(S2_MUR_SOUB, 1).Value = "II.3.1"
    ws.Cells(S2_MUR_SOUB, 2).Value = "Mur soubassement en parpaings pleins 20x20x40"
    ws.Cells(S2_MUR_SOUB, 3).Value = 1
    ws.Cells(S2_MUR_SOUB, 4).Formula = "='" & NOM_S1 & "'!" & S1_L_FOND
    ws.Cells(S2_MUR_SOUB, 5).Value = 0.8
    ws.Cells(S2_MUR_SOUB, 6).Formula = "=C22*D22*E22"
    ws.Cells(S2_MUR_SOUB, 7).Value = 0#
    ws.Cells(S2_MUR_SOUB, 8).Formula = "=MAX(0,F22-G22)"
    ws.Cells(S2_MUR_SOUB, 9).Formula = "='" & NOM_S1 & "'!" & S1_EP_SOUB & "*100"
    ws.Cells(S2_MUR_SOUB, 10).Formula = "=NB_PARPAINGS(H22,'" & NOM_S1 & "'!$" & S1_BLOC_L & _
                                        ",'" & NOM_S1 & "'!$" & S1_BLOC_H & _
                                        ",'" & NOM_S1 & "'!$" & S1_JOINT & _
                                        ",'" & NOM_S1 & "'!$" & S1_PERTE_BLOC & ")"
    ws.Cells(S2_MUR_SOUB, 11).Formula = "=MORTIER_HOURDAGE(H22,I22,""ciment_sacs"")"
    ws.Cells(S2_MUR_SOUB, 12).Formula = "=MORTIER_HOURDAGE(H22,I22,""sable_m3"")"

    ConfigurerCelluleSaisie ws.Cells(S2_MUR_SOUB, 3), "0"
    ConfigurerCelluleSaisie ws.Cells(S2_MUR_SOUB, 5), "0.00"
    ConfigurerCelluleSaisie ws.Cells(S2_MUR_SOUB, 7), "0.00"
    ConfigurerCelluleFormule ws.Cells(S2_MUR_SOUB, 4), "0.00"
    ConfigurerCelluleFormule ws.Range("F22,H22,K22"), "0.00"
    ConfigurerCelluleFormule ws.Cells(S2_MUR_SOUB, 9), "0"
    ConfigurerCelluleFormule ws.Cells(S2_MUR_SOUB, 10), "#,##0"
    ConfigurerCelluleFormule ws.Cells(S2_MUR_SOUB, 12), "0.000"
    AppliquerBordures ws.Range("A21:L22")

    ' --- II.4 LONGRINES / CHAINAGE BAS ---
    EnTeteSection ws, "A24:L24", "II.4 — LONGRINES / CHAÎNAGE BAS (350 kg/m³)"
    EnTeteTableau ws, 25, Array("Code", "Ouvrage béton armé", "Nb", "Longueur (m)", "Largeur (m)", _
                                "Hauteur (m)", "Volume (m³)", "Dosage (kg/m³)", _
                                "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")
    EcrireLigneBeton ws, S2_LONGRINE, "II.4.1", "Longrines / Chaînage bas (lié à L_longrine)", _
        "1", "='" & NOM_S1 & "'!" & S1_L_LONGRINE, 0.2, 0.25, 350, True, False
    AppliquerBordures ws.Range("A25:L26")

    ' --- II.5 REMBLAIS, EVACUATION & DALLAGE ---
    EnTeteSection ws, "A28:L28", "II.5 — REMBLAIS, ÉVACUATION TERRES EXCÉDENTAIRES & DALLAGE (250 kg/m³)"
    EnTeteTableau ws, 29, Array("Code", "Désignation des travaux", "Nb", "Longueur (m)", "Largeur (m)", _
                                "Ép. / Haut. (m)", "Volume (m³)", "Dosage (kg/m³)", _
                                "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")

    ' Volume ouvrages enterrés (rappel)
    ws.Cells(S2_VOL_ENTERRES, 1).Value = "RAPPEL"
    ws.Cells(S2_VOL_ENTERRES, 2).Value = "Volume total ouvrages enterrés (bétons + mur soub.)"
    ws.Cells(S2_VOL_ENTERRES, 7).Formula = "=G18+H22*'" & NOM_S1 & "'!" & S1_EP_SOUB
    ws.Range("H30:L30").Merge
    ws.Cells(S2_VOL_ENTERRES, 8).Value = "Déduit des fouilles pour remblai"
    ws.Range("A30:L30").Interior.Color = CouleurFondZebra()
    ws.Cells(S2_VOL_ENTERRES, 7).NumberFormat = "0.00"
    ws.Cells(S2_VOL_ENTERRES, 7).Font.Bold = True
    ws.Cells(S2_VOL_ENTERRES, 8).Font.Italic = True

    ' Remblai autour des fondations
    ws.Cells(S2_REMBLAI_FOND, 1).Value = "II.5.1"
    ws.Cells(S2_REMBLAI_FOND, 2).Value = "Remblai autour des fondations (V_fouilles - V_enterrés)"
    ws.Cells(S2_REMBLAI_FOND, 7).Formula = "=MAX(0,G9-G30)"
    ws.Range("H31:L31").Merge
    ws.Cells(S2_REMBLAI_FOND, 8).Value = "Terre sélectionnée réutilisée sur site"
    ConfigurerCelluleFormule ws.Cells(S2_REMBLAI_FOND, 7), "0.00"
    ws.Cells(S2_REMBLAI_FOND, 8).Font.Italic = True

    ' Remblai sous dallage
    ws.Cells(S2_REMBLAI_DALL, 1).Value = "II.5.2"
    ws.Cells(S2_REMBLAI_DALL, 2).Value = "Remblai / tout-venant compacté sous dallage"
    ws.Cells(S2_REMBLAI_DALL, 3).Value = 1
    ws.Cells(S2_REMBLAI_DALL, 4).Value = 12#
    ws.Cells(S2_REMBLAI_DALL, 5).Value = 9#
    ws.Cells(S2_REMBLAI_DALL, 6).Value = 0.2
    ws.Cells(S2_REMBLAI_DALL, 7).Formula = "=C32*D32*E32*F32"
    ws.Range("H32:L32").Merge
    ws.Cells(S2_REMBLAI_DALL, 8).Value = "Remblai d'apport sous forme de dallage"
    ConfigurerCelluleSaisie ws.Cells(S2_REMBLAI_DALL, 3), "0"
    ConfigurerCelluleSaisie ws.Range("D32:F32"), "0.00"
    ConfigurerCelluleFormule ws.Cells(S2_REMBLAI_DALL, 7), "0.00"
    ws.Cells(S2_REMBLAI_DALL, 8).Font.Italic = True

    ' Évacuation terres excédentaires (avec foisonnement)
    ws.Cells(S2_EVAC_TERRES, 1).Value = "II.5.3"
    ws.Cells(S2_EVAC_TERRES, 2).Value = "Évacuation terres excédentaires (foisonnement inclus)"
    ws.Cells(S2_EVAC_TERRES, 7).Formula = "=(G6+MAX(0,G9-G31))*'" & NOM_S1 & "'!" & S1_FOISON
    ws.Range("H33:L33").Merge
    ws.Cells(S2_EVAC_TERRES, 8).Formula = "=""(Décapage + Excédent fouilles) x ""&ROUND('" & NOM_S1 & "'!" & S1_FOISON & ",2)"
    ConfigurerCelluleFormule ws.Cells(S2_EVAC_TERRES, 7), "0.00"
    ws.Cells(S2_EVAC_TERRES, 8).Font.Italic = True

    ' Dallage béton 250 kg/m³
    EcrireLigneBeton ws, S2_DALLAGE, "II.5.4", "Dallage au sol (béton dosé à 250 kg/m³)", _
        "1", 12#, 9#, 0.1, 250, False, True
    AppliquerBordures ws.Range("A29:L34")

    ' Largeurs colonnes
    ws.Columns("A").ColumnWidth = 10
    ws.Columns("B").ColumnWidth = 42
    ws.Columns("C").ColumnWidth = 8
    ws.Columns("D").ColumnWidth = 13
    ws.Columns("E").ColumnWidth = 13
    ws.Columns("F").ColumnWidth = 13
    ws.Columns("G").ColumnWidth = 13
    ws.Columns("H").ColumnWidth = 14
    ws.Columns("I").ColumnWidth = 13
    ws.Columns("J").ColumnWidth = 13
    ws.Columns("K").ColumnWidth = 13
    ws.Columns("L").ColumnWidth = 13
    AjusterHauteurs ws, 1, 34, 20
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 20

    ws.Activate
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
    ConfigurerMiseEnPage ws, xlLandscape
End Sub

Private Sub Construire_3_Superstructure(ByVal wb As Workbook)
    Dim ws As Worksheet

    Set ws = ObtenirEtReinitialiserFeuille(wb, NOM_S3, RGB(56, 161, 105))
    ConfigurerStyleBase ws

    BanniereTitre ws, "A1:L2", _
        "MODULA MÉTRÉ BTP v1.0 — III. SUPERSTRUCTURE (ÉLÉVATION, PLANCHERS & ESCALIER)", _
        "Onglet chaîné aux linéaires d'élévation de 1_Lineaires avec déduction des ouvertures, raidisseurs et trémies."

    ' --- III.1 POTEAUX EN ELEVATION ---
    EnTeteSection ws, "A4:L4", "III.1 — POTEAUX EN ÉLÉVATION (350 kg/m³)"
    EnTeteTableau ws, 5, Array("Code", "Ouvrage béton armé", "Nb", "Long. / Sect. a (m)", _
                               "Larg. / Sect. b (m)", "Hauteur (m)", "Volume (m³)", "Dosage (kg/m³)", _
                               "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")
    EcrireLigneBeton ws, S3_POTEAUX, "III.1.1", "Poteaux en élévation (Nb lié à 1_Lineaires!C34)", _
        "='" & NOM_S1 & "'!" & S1_NB_POTEAUX, 0.2, 0.2, 3#, 350, False, False
    AppliquerBordures ws.Range("A5:L6")

    ' --- III.2 MACONNERIE EN ELEVATION ---
    EnTeteSection ws, "A8:L8", "III.2 — MAÇONNERIE EN ÉLÉVATION (PARPAINGS CREUX — DÉDUCTION OUVERTURES & RAIDISSEURS)"
    EnTeteTableau ws, 9, Array("Code", "Ouvrage maçonnerie", "Longueur (m)", "Hauteur (m)", _
                               "Surf. brute (m²)", "Déd. ouvert. (m²)", "Déd. raidiss. (m²)", "Surf. nette (m²)", _
                               "Ép. mur (cm)", "Nb parpaings (u)", "Mortier Cim. (sacs)", "Mortier Sable (m³)")

    EcrireLigneMaconnerieElev ws, S3_MUR_EXT_20, "III.2.1", "Murs extérieurs & refends (parpaings creux 20x20x40)", _
        "='" & NOM_S1 & "'!" & S1_L_ELEV_EXT, 2.8, 18.5, 1.8, "='" & NOM_S1 & "'!" & S1_EP_MUR_EXT & "*100", False
    EcrireLigneMaconnerieElev ws, S3_CLOISON_15, "III.2.2", "Cloisons intérieures (parpaings creux 15x20x40)", _
        "='" & NOM_S1 & "'!" & S1_L_ELEV_CL, 2.8, 6.72, 0.6, "='" & NOM_S1 & "'!" & S1_EP_CLOISON & "*100", False
    EcrireLigneMaconnerieElev ws, S3_CLOISON_10, "III.2.3", "Cloisons légères (parpaings creux 10x20x40 — option)", _
        0, 2.8, 0, 0, 10, True

    ws.Cells(S3_SOUS_TOT_MAC, 1).Value = "ST"
    ws.Cells(S3_SOUS_TOT_MAC, 2).Value = "Sous-total Maçonnerie en élévation"
    ws.Cells(S3_SOUS_TOT_MAC, 5).Formula = "=SUM(E10:E12)"
    ws.Cells(S3_SOUS_TOT_MAC, 6).Formula = "=SUM(F10:F12)"
    ws.Cells(S3_SOUS_TOT_MAC, 7).Formula = "=SUM(G10:G12)"
    ws.Cells(S3_SOUS_TOT_MAC, 8).Formula = "=SUM(H10:H12)"
    ws.Cells(S3_SOUS_TOT_MAC, 10).Formula = "=SUM(J10:J12)"
    ws.Cells(S3_SOUS_TOT_MAC, 11).Formula = "=SUM(K10:K12)"
    ws.Cells(S3_SOUS_TOT_MAC, 12).Formula = "=SUM(L10:L12)"
    ConfigurerCelluleTotal ws.Range("A13:L13"), False
    ws.Range("E13:H13,K13").NumberFormat = "0.00"
    ws.Cells(13, 10).NumberFormat = "#,##0"
    ws.Cells(13, 12).NumberFormat = "0.000"
    AppliquerBordures ws.Range("A9:L13")

    ' --- III.3 LINTEAUX & RAIDISSEURS ---
    EnTeteSection ws, "A15:L15", "III.3 — LINTEAUX (AVEC APPUIS) & RAIDISSEURS (350 kg/m³)"
    EnTeteTableau ws, 16, Array("Code", "Ouvrage béton armé", "Nb", "Long. / Sect. a (m)", _
                                "Largeur (m)", "Hauteur (m)", "Volume (m³)", "Dosage (kg/m³)", _
                                "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")
    EcrireLigneBeton ws, S3_LINTEAUX, "III.3.1", "Linteaux portes & fenêtres (appuis 2x0,20 m inclus)", _
        "10", 1.6, 0.2, 0.2, 350, False, True
    EcrireLigneBeton ws, S3_RAIDISSEURS, "III.3.2", "Raidisseurs verticaux en béton armé", _
        "6", 0.15, 0.15, 2.8, 350, False, True

    ws.Cells(S3_SOUS_TOT_LINT, 1).Value = "ST"
    ws.Cells(S3_SOUS_TOT_LINT, 2).Value = "Sous-total Linteaux & Raidisseurs"
    ws.Cells(S3_SOUS_TOT_LINT, 7).Formula = "=SUM(G17:G18)"
    ws.Cells(S3_SOUS_TOT_LINT, 9).Formula = "=SUM(I17:I18)"
    ws.Cells(S3_SOUS_TOT_LINT, 10).Formula = "=SUM(J17:J18)"
    ws.Cells(S3_SOUS_TOT_LINT, 11).Formula = "=SUM(K17:K18)"
    ws.Cells(S3_SOUS_TOT_LINT, 12).Formula = "=SUM(L17:L18)"
    ConfigurerCelluleTotal ws.Range("A19:L19"), False
    ws.Range("G19,I19").NumberFormat = "0.00"
    ws.Range("J19:K19").NumberFormat = "0.000"
    ws.Cells(19, 12).NumberFormat = "#,##0"
    AppliquerBordures ws.Range("A16:L19")

    ' --- III.4 POUTRES & CHAINAGE HAUT ---
    EnTeteSection ws, "A21:L21", "III.4 — POUTRES & CHAÎNAGE HAUT (350 kg/m³)"
    EnTeteTableau ws, 22, Array("Code", "Ouvrage béton armé", "Nb", "Longueur (m)", _
                                "Largeur (m)", "Hauteur (m)", "Volume (m³)", "Dosage (kg/m³)", _
                                "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")
    EcrireLigneBeton ws, S3_CHAINAGE_HAUT, "III.4.1", "Chaînage haut périphérique & refends (L_longrine)", _
        "1", "='" & NOM_S1 & "'!" & S1_L_LONGRINE, 0.2, 0.25, 350, True, False
    EcrireLigneBeton ws, S3_POUTRES, "III.4.2", "Poutres porteuses intérieures", _
        "2", 9.6, 0.2, 0.4, 350, False, True

    ws.Cells(S3_SOUS_TOT_POUTRES, 1).Value = "ST"
    ws.Cells(S3_SOUS_TOT_POUTRES, 2).Value = "Sous-total Poutres & Chaînage haut"
    ws.Cells(S3_SOUS_TOT_POUTRES, 7).Formula = "=SUM(G23:G24)"
    ws.Cells(S3_SOUS_TOT_POUTRES, 9).Formula = "=SUM(I23:I24)"
    ws.Cells(S3_SOUS_TOT_POUTRES, 10).Formula = "=SUM(J23:J24)"
    ws.Cells(S3_SOUS_TOT_POUTRES, 11).Formula = "=SUM(K23:K24)"
    ws.Cells(S3_SOUS_TOT_POUTRES, 12).Formula = "=SUM(L23:L24)"
    ConfigurerCelluleTotal ws.Range("A25:L25"), False
    ws.Range("G25,I25").NumberFormat = "0.00"
    ws.Range("J25:K25").NumberFormat = "0.000"
    ws.Cells(25, 12).NumberFormat = "#,##0"
    AppliquerBordures ws.Range("A22:L25")

    ' --- III.5 DALLE PLEINE / PLANCHER ---
    EnTeteSection ws, "A27:L27", "III.5 — DALLE PLEINE / PLANCHER (350 kg/m³ — DÉDUCTION TRÉMIES)"
    EnTeteTableau ws, 28, Array("Code", "Ouvrage plancher", "Longueur (m)", "Largeur (m)", _
                                "Déd. trémies (m²)", "Épaisseur (m)", "Volume (m³)", "Dosage (kg/m³)", _
                                "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")

    ws.Cells(S3_DALLE, 1).Value = "III.5.1"
    ws.Cells(S3_DALLE, 2).Value = "Dalle pleine béton armé (trémie escalier déduite)"
    ws.Cells(S3_DALLE, 3).Value = 12#
    ws.Cells(S3_DALLE, 4).Value = 10#
    ws.Cells(S3_DALLE, 5).Value = 6#
    ws.Cells(S3_DALLE, 6).Value = 0.16
    ws.Cells(S3_DALLE, 7).Formula = "=MAX(0,C29*D29-E29)*F29"
    ws.Cells(S3_DALLE, 8).Value = 350
    ws.Cells(S3_DALLE, 9).Formula = "=DOSAGE_BETON(G29,H29,""ciment_sacs"")"
    ws.Cells(S3_DALLE, 10).Formula = "=DOSAGE_BETON(G29,H29,""sable_m3"")"
    ws.Cells(S3_DALLE, 11).Formula = "=DOSAGE_BETON(G29,H29,""gravier_m3"")"
    ws.Cells(S3_DALLE, 12).Formula = "=DOSAGE_BETON(G29,H29,""eau_litres"")"

    ConfigurerCelluleSaisie ws.Range("C29:F29"), "0.00"
    ConfigurerCelluleSaisie ws.Cells(S3_DALLE, 8), "0"
    ConfigurerCelluleFormule ws.Range("G29,I29"), "0.00"
    ConfigurerCelluleFormule ws.Range("J29:K29"), "0.000"
    ConfigurerCelluleFormule ws.Cells(S3_DALLE, 12), "#,##0"
    AppliquerBordures ws.Range("A28:L29")

    ' --- III.6 ESCALIER ---
    EnTeteSection ws, "A31:L31", "III.6 — ESCALIER EN BÉTON ARMÉ (350 kg/m³ : PAILLASSE + MARCHES + PALIER)"
    EnTeteTableau ws, 32, Array("Code", "Élément d'escalier", "Nb", "Long. / Emmarch. (m)", _
                                "Larg. / Giron (m)", "Ép. / Contrem. (m)", "Volume (m³)", "Dosage (kg/m³)", _
                                "Ciment (sacs)", "Sable (m³)", "Gravier (m³)", "Eau (L)")

    EcrireLigneBeton ws, S3_ESC_PAILLASSE, "III.6.1", "Paillasse inclinée", _
        "1", 4.2, 1.1, 0.15, 350, False, True

    ' Marches : volume triangulaire = Nb * emmarchement * (giron * contremarche / 2)
    ws.Cells(S3_ESC_MARCHES, 1).Value = "III.6.2"
    ws.Cells(S3_ESC_MARCHES, 2).Value = "Marches triangulaires (giron x contremarche / 2)"
    ws.Cells(S3_ESC_MARCHES, 3).Value = 16
    ws.Cells(S3_ESC_MARCHES, 4).Value = 1.1
    ws.Cells(S3_ESC_MARCHES, 5).Value = 0.28
    ws.Cells(S3_ESC_MARCHES, 6).Value = 0.175
    ws.Cells(S3_ESC_MARCHES, 7).Formula = "=C34*D34*(E34*F34/2)"
    ws.Cells(S3_ESC_MARCHES, 8).Value = 350
    ws.Cells(S3_ESC_MARCHES, 9).Formula = "=DOSAGE_BETON(G34,H34,""ciment_sacs"")"
    ws.Cells(S3_ESC_MARCHES, 10).Formula = "=DOSAGE_BETON(G34,H34,""sable_m3"")"
    ws.Cells(S3_ESC_MARCHES, 11).Formula = "=DOSAGE_BETON(G34,H34,""gravier_m3"")"
    ws.Cells(S3_ESC_MARCHES, 12).Formula = "=DOSAGE_BETON(G34,H34,""eau_litres"")"
    ConfigurerCelluleSaisie ws.Cells(S3_ESC_MARCHES, 3), "0"
    ConfigurerCelluleSaisie ws.Range("D34:E34"), "0.00"
    ConfigurerCelluleSaisie ws.Cells(S3_ESC_MARCHES, 6), "0.000"
    ConfigurerCelluleSaisie ws.Cells(S3_ESC_MARCHES, 8), "0"
    ConfigurerCelluleFormule ws.Range("G34,I34"), "0.00"
    ConfigurerCelluleFormule ws.Range("J34:K34"), "0.000"
    ConfigurerCelluleFormule ws.Cells(S3_ESC_MARCHES, 12), "#,##0"

    EcrireLigneBeton ws, S3_ESC_PALIER, "III.6.3", "Palier de repos", _
        "1", 2.4, 1.1, 0.15, 350, False, True

    ws.Cells(S3_SOUS_TOT_ESC, 1).Value = "ST"
    ws.Cells(S3_SOUS_TOT_ESC, 2).Value = "Sous-total Escalier béton armé"
    ws.Cells(S3_SOUS_TOT_ESC, 7).Formula = "=SUM(G33:G35)"
    ws.Cells(S3_SOUS_TOT_ESC, 9).Formula = "=SUM(I33:I35)"
    ws.Cells(S3_SOUS_TOT_ESC, 10).Formula = "=SUM(J33:J35)"
    ws.Cells(S3_SOUS_TOT_ESC, 11).Formula = "=SUM(K33:K35)"
    ws.Cells(S3_SOUS_TOT_ESC, 12).Formula = "=SUM(L33:L35)"
    ConfigurerCelluleTotal ws.Range("A36:L36"), False
    ws.Range("G36,I36").NumberFormat = "0.00"
    ws.Range("J36:K36").NumberFormat = "0.000"
    ws.Cells(36, 12).NumberFormat = "#,##0"
    AppliquerBordures ws.Range("A32:L36")

    ws.Columns("A").ColumnWidth = 10
    ws.Columns("B").ColumnWidth = 42
    ws.Columns("C").ColumnWidth = 12
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 13
    ws.Columns("F").ColumnWidth = 13
    ws.Columns("G").ColumnWidth = 13
    ws.Columns("H").ColumnWidth = 13
    ws.Columns("I").ColumnWidth = 13
    ws.Columns("J").ColumnWidth = 13
    ws.Columns("K").ColumnWidth = 13
    ws.Columns("L").ColumnWidth = 13
    AjusterHauteurs ws, 1, 36, 20
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 20

    ws.Activate
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
    ConfigurerMiseEnPage ws, xlLandscape
End Sub

Private Sub Construire_4_Aciers(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim r As Long
    Dim donnees As Variant
    Dim diams As Variant
    Dim i As Long

    Set ws = ObtenirEtReinitialiserFeuille(wb, NOM_S4, RGB(197, 48, 48))
    ConfigurerStyleBase ws

    BanniereTitre ws, "A1:J2", _
        "MODULA MÉTRÉ BTP v1.0 — IV. ACIERS & FERRAILLAGE (HA6 À HA25)", _
        "Bordereau calculé automatiquement via =POIDS_ACIER(d, L, perte%) — Taux de perte lié à 1_Lineaires!C18."

    EnTeteSection ws, "A4:J4", "IV.1 — BORDEREAU DÉTAILLÉ DE FERRAILLAGE PAR ÉLÉMENT"
    EnTeteTableau ws, 5, Array("Élément / Ouvrage", "Repère / Rôle", "Diamètre (mm)", _
                               "Nb élém.", "Nb barres/élt", "Long. unit. (m)", _
                               "Long. totale (m)", "Perte (%)", "Poids total (kg)", "Observations")

    ' Tableau d'exemples réalistes couvrant HA6 à HA25
    donnees = Array( _
        Array("Semelles isolées", "Nappe X & Y", 12, 4, 14, 1.4, "Quadrillage HA12"), _
        Array("Semelles filantes", "Filants longitudinaux", 10, 1, 4, 48#, "4 HA10 continus"), _
        Array("Semelles filantes", "Armatures transversales", 8, 1, 240, 0.7, "Esp. 20 cm"), _
        Array("Amorces de poteaux", "Barres longitudinales", 12, 12, 4, 1.45, "Attentes incluses"), _
        Array("Amorces de poteaux", "Cadres transversaux", 6, 12, 6, 0.72, "Esp. 15 cm"), _
        Array("Longrines / Chaînage bas", "Filants longitudinaux", 12, 1, 6, 52.8, "3 sup. + 3 inf."), _
        Array("Longrines / Chaînage bas", "Cadres transversaux", 6, 1, 264, 0.86, "Esp. 20 cm"), _
        Array("Poteaux en élévation", "Barres longitudinales", 14, 12, 4, 3.6, "Avec recouvrement 40d"), _
        Array("Poteaux en élévation", "Cadres & épingles", 6, 12, 20, 0.76, "Zones cour./critiques"), _
        Array("Linteaux & Raidisseurs", "Filants longitudinaux", 10, 16, 4, 1.8, "10 linteaux + 6 raid."), _
        Array("Linteaux & Raidisseurs", "Cadres transversaux", 6, 16, 10, 0.72, "Esp. 18 cm"), _
        Array("Poutres porteuses", "Armatures inf. tendues", 16, 2, 4, 10.2, "Ancrages appuis"), _
        Array("Poutres porteuses", "Armatures sup. / montage", 14, 2, 3, 10.2, "Appuis & travée"), _
        Array("Poutres porteuses", "Cadres & étriers", 8, 2, 55, 1.16, "HA8 esp. variable"), _
        Array("Chaînage haut", "Filants longitudinaux", 12, 1, 4, 52.8, "4 HA12 continus"), _
        Array("Chaînage haut", "Cadres transversaux", 6, 1, 264, 0.86, "Esp. 20 cm"), _
        Array("Dalle pleine RDC", "Nappe principale X/Y", 10, 1, 130, 11.6, "Nappe inférieure"), _
        Array("Escalier béton armé", "Aciers paillasse/palier", 12, 1, 18, 5.2, "Distribution HA8 ci-dessous"), _
        Array("Réserve / Barres HA20", "À compléter si besoin", 20, 0, 0, 0#, "Ligne libre"), _
        Array("Réserve / Barres HA25", "À compléter si besoin", 25, 0, 0, 0#, "Ligne libre") _
    )

    For i = 0 To UBound(donnees)
        r = S4_DATA_DEBUT + i
        ws.Cells(r, 1).Value = donnees(i)(0)
        ws.Cells(r, 2).Value = donnees(i)(1)
        ws.Cells(r, 3).Value = donnees(i)(2)
        ws.Cells(r, 4).Value = donnees(i)(3)
        ws.Cells(r, 5).Value = donnees(i)(4)
        ws.Cells(r, 6).Value = donnees(i)(5)
        ws.Cells(r, 7).Formula = "=D" & r & "*E" & r & "*F" & r
        ws.Cells(r, 8).Formula = "='" & NOM_S1 & "'!$" & S1_PERTE_ACIER
        ws.Cells(r, 9).Formula = "=POIDS_ACIER(C" & r & ",G" & r & ",H" & r & ")"
        ws.Cells(r, 10).Value = donnees(i)(6)
        If i Mod 2 = 1 Then ws.Range("A" & r & ":B" & r).Interior.Color = CouleurFondZebra()
    Next i

    ConfigurerCelluleSaisie ws.Range("C6:F25"), ""
    ws.Range("C6:E25").NumberFormat = "0"
    ws.Range("C6:E25").HorizontalAlignment = xlCenter
    ws.Range("F6:F25").NumberFormat = "0.00"
    ws.Range("A6:B25").Font.Color = RGB(26, 32, 44)
    AjouterValidationListe ws.Range("C6:C25"), "6,8,10,12,14,16,20,25", _
        "Diamètre normalisé HA en mm : 6, 8, 10, 12, 14, 16, 20 ou 25."
    ConfigurerCelluleFormule ws.Range("G6:G25"), "#,##0.00"
    ConfigurerCelluleFormule ws.Range("H6:H25"), "0.0"
    ConfigurerCelluleFormule ws.Range("I6:I25"), "#,##0.00"
    ws.Range("J6:J25").Font.Italic = True
    ws.Range("J6:J25").Font.Color = RGB(100, 116, 139)
    AppliquerBordures ws.Range("A5:J25")

    ' --- IV.2 RECAPITULATIF PAR DIAMETRE ---
    EnTeteSection ws, "A27:J27", "IV.2 — RÉCAPITULATIF DES ACIERS PAR DIAMÈTRE (HA6 À HA25)"
    EnTeteTableau ws, 28, Array("Diamètre (mm)", "Désignation", "Long. totale (m)", _
                                "Poids théor. (kg)", "Poids (tonnes)", "Barres 12 m (env.)", _
                                "Part du total (%)", "Observations", "", "")
    ws.Range("H28:J28").Merge

    diams = Array(6, 8, 10, 12, 14, 16, 20, 25)
    For i = 0 To UBound(diams)
        r = S4_RECAP_DEBUT + i
        ws.Cells(r, 1).Value = diams(i)
        ws.Cells(r, 2).Value = "HA" & diams(i)
        ws.Cells(r, 3).Formula = "=SUMIF($C$6:$C$25,A" & r & ",$G$6:$G$25)"
        ws.Cells(r, 4).Formula = "=SUMIF($C$6:$C$25,A" & r & ",$I$6:$I$25)"
        ws.Cells(r, 5).Formula = "=D" & r & "/1000"
        ws.Cells(r, 6).Formula = "=IF(C" & r & ">0,ROUNDUP(C" & r & "*(1+'" & NOM_S1 & "'!$" & S1_PERTE_ACIER & "/100)/12,0),0)"
        ws.Cells(r, 7).Formula = "=IFERROR(D" & r & "/$D$37,0)"
        ws.Range("H" & r & ":J" & r).Merge
        ws.Cells(r, 8).Value = IIf(diams(i) <= 8, "Armatures transversales / cadres", "Armatures longitudinales / principales")
        If i Mod 2 = 1 Then ws.Range("A" & r & ":J" & r).Interior.Color = CouleurFondZebra()
    Next i

    ws.Range("A29:B36").HorizontalAlignment = xlCenter
    ws.Range("A29:A36").NumberFormat = "0"
    ws.Range("B29:B36").Font.Bold = True
    ws.Range("C29:D36").NumberFormat = "#,##0.00"
    ws.Range("E29:E36").NumberFormat = "0.000"
    ws.Range("F29:F36").NumberFormat = "#,##0"
    ws.Range("G29:G36").NumberFormat = "0.0%"
    ws.Range("H29:J36").Font.Italic = True
    ws.Range("H29:J36").Font.Color = RGB(100, 116, 139)

    ' Total général aciers
    ws.Cells(S4_RECAP_TOTAL, 1).Value = "TOTAL"
    ws.Cells(S4_RECAP_TOTAL, 2).Value = "TOUS HA"
    ws.Cells(S4_RECAP_TOTAL, 3).Formula = "=SUM(C29:C36)"
    ws.Cells(S4_RECAP_TOTAL, 4).Formula = "=SUM(D29:D36)"
    ws.Cells(S4_RECAP_TOTAL, 5).Formula = "=SUM(E29:E36)"
    ws.Cells(S4_RECAP_TOTAL, 6).Formula = "=SUM(F29:F36)"
    ws.Cells(S4_RECAP_TOTAL, 7).Formula = "=SUM(G29:G36)"
    ws.Range("H37:J37").Merge
    ws.Cells(S4_RECAP_TOTAL, 8).Value = "Poids total acier avec chutes (relié à 5_Synthese et 6_DQE)"
    ConfigurerCelluleTotal ws.Range("A37:J37"), True
    ws.Range("A37:B37").HorizontalAlignment = xlCenter
    ws.Range("C37:D37").NumberFormat = "#,##0.00"
    ws.Cells(37, 5).NumberFormat = "0.000"
    ws.Cells(37, 6).NumberFormat = "#,##0"
    ws.Cells(37, 7).NumberFormat = "0.0%"
    AppliquerBordures ws.Range("A28:J37")

    ws.Columns("A").ColumnWidth = 24
    ws.Columns("B").ColumnWidth = 24
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 12
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 15
    ws.Columns("G").ColumnWidth = 16
    ws.Columns("H").ColumnWidth = 11
    ws.Columns("I").ColumnWidth = 16
    ws.Columns("J").ColumnWidth = 28
    AjusterHauteurs ws, 1, 37, 19
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 20

    ws.Activate
    ws.Range("A6").Select
    ActiveWindow.FreezePanes = True
    ConfigurerMiseEnPage ws, xlLandscape
End Sub

Private Sub Construire_5_Synthese_Materiaux(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim r As Long
    Dim i As Long
    Dim diams As Variant

    Set ws = ObtenirEtReinitialiserFeuille(wb, NOM_S5, RGB(214, 158, 46))
    ConfigurerStyleBase ws

    BanniereTitre ws, "A1:G2", _
        "MODULA MÉTRÉ BTP v1.0 — V.1. SYNTHÈSE MATÉRIAUX (BON DE COMMANDE GLOBAL)", _
        "Consolidation automatique de tous les besoins : ciment (sacs 50 kg), sable, gravier, eau, parpaings et aciers HA."

    ' --- V.1.1 VENTILATION CIMENT PAR LOT ---
    EnTeteSection ws, "A4:G4", "V.1.1 — CIMENT (SACS DE 50 kg) VENTILÉ PAR LOT & OUVRAGE"
    EnTeteTableau ws, 5, Array("Lot", "Ouvrage / Poste", "Dosage (kg/m³)", "Quantité ciment (sacs)", _
                               "Part (%)", "Équiv. (tonnes)", "Source")

    EcrireLigneCiment ws, 6, "Infra", "Béton de propreté (filantes + isolées)", 150, _
        "='" & NOM_S2 & "'!I13+'" & NOM_S2 & "'!I14", "2_Infrastructure"
    EcrireLigneCiment ws, 7, "Infra", "Semelles filantes & isolées", 300, _
        "='" & NOM_S2 & "'!I15+'" & NOM_S2 & "'!I16", "2_Infrastructure"
    EcrireLigneCiment ws, 8, "Infra", "Amorces de poteaux", 350, _
        "='" & NOM_S2 & "'!I17", "2_Infrastructure"
    EcrireLigneCiment ws, 9, "Infra", "Mortier hourdage — Murs soubassement", 250, _
        "='" & NOM_S2 & "'!K22", "2_Infrastructure"
    EcrireLigneCiment ws, 10, "Infra", "Longrines / Chaînage bas", 350, _
        "='" & NOM_S2 & "'!I26", "2_Infrastructure"
    EcrireLigneCiment ws, 11, "Infra", "Dallage au sol", 250, _
        "='" & NOM_S2 & "'!I34", "2_Infrastructure"
    EcrireLigneCiment ws, 12, "Super", "Poteaux en élévation", 350, _
        "='" & NOM_S3 & "'!I6", "3_Superstructure"
    EcrireLigneCiment ws, 13, "Super", "Mortier hourdage — Élévation & cloisons", 250, _
        "='" & NOM_S3 & "'!K13", "3_Superstructure"
    EcrireLigneCiment ws, 14, "Super", "Linteaux & Raidisseurs", 350, _
        "='" & NOM_S3 & "'!I19", "3_Superstructure"
    EcrireLigneCiment ws, 15, "Super", "Poutres & Chaînage haut", 350, _
        "='" & NOM_S3 & "'!I25", "3_Superstructure"
    EcrireLigneCiment ws, 16, "Super", "Dalle pleine / Plancher", 350, _
        "='" & NOM_S3 & "'!I29", "3_Superstructure"
    EcrireLigneCiment ws, 17, "Super", "Escalier béton armé", 350, _
        "='" & NOM_S3 & "'!I36", "3_Superstructure"

    ws.Cells(18, 1).Value = "TOTAL"
    ws.Cells(18, 2).Value = "TOTAL CIMENT GLOBAL (arrondi sup. à commander)"
    ws.Cells(18, 3).Value = "-"
    ws.Cells(18, 4).Formula = "=SUM(D6:D17)"
    ws.Cells(18, 5).Formula = "=SUM(E6:E17)"
    ws.Cells(18, 6).Formula = "=D18/20"
    ws.Cells(18, 7).Formula = "=""À commander : ""&ROUNDUP(D18,0)&"" sacs"""
    ConfigurerCelluleTotal ws.Range("A18:G18"), True
    ws.Range("A18,C18").HorizontalAlignment = xlCenter
    ws.Cells(18, 4).NumberFormat = "#,##0.00"
    ws.Cells(18, 5).NumberFormat = "0.0%"
    ws.Cells(18, 6).NumberFormat = "0.00"
    AppliquerBordures ws.Range("A5:G18")

    ' --- V.1.2 GRANULATS (SABLE, GRAVIER) & EAU ---
    EnTeteSection ws, "A20:G20", "V.1.2 — GRANULATS (SABLE & GRAVIER) & EAU DE GÂCHAGE"
    EnTeteTableau ws, 21, Array("Matériau", "Détail provenance", "Infrastructure", "Superstructure", _
                                "Total calculé", "Unité", "Arrondi commande")

    ' Sable
    ws.Cells(22, 1).Value = "Sable"
    ws.Cells(22, 2).Value = "Sable bétons + mortiers de hourdage"
    ws.Cells(22, 3).Formula = "='" & NOM_S2 & "'!J18+'" & NOM_S2 & "'!L22+'" & NOM_S2 & "'!J26+'" & NOM_S2 & "'!J34"
    ws.Cells(22, 4).Formula = "='" & NOM_S3 & "'!J6+'" & NOM_S3 & "'!L13+'" & NOM_S3 & "'!J19+'" & NOM_S3 & "'!J25+'" & NOM_S3 & "'!J29+'" & NOM_S3 & "'!J36"
    ws.Cells(22, 5).Formula = "=C22+D22"
    ws.Cells(22, 6).Value = "m³"
    ws.Cells(22, 7).Formula = "=ROUNDUP(E22,0)&"" m³"""

    ' Gravier
    ws.Cells(23, 1).Value = "Gravier"
    ws.Cells(23, 2).Value = "Gravier concassé 5/15 - 15/25 (bétons)"
    ws.Cells(23, 3).Formula = "='" & NOM_S2 & "'!K18+'" & NOM_S2 & "'!K26+'" & NOM_S2 & "'!K34"
    ws.Cells(23, 4).Formula = "='" & NOM_S3 & "'!K6+'" & NOM_S3 & "'!K19+'" & NOM_S3 & "'!K25+'" & NOM_S3 & "'!K29+'" & NOM_S3 & "'!K36"
    ws.Cells(23, 5).Formula = "=C23+D23"
    ws.Cells(23, 6).Value = "m³"
    ws.Cells(23, 7).Formula = "=ROUNDUP(E23,0)&"" m³"""

    ' Eau
    ws.Cells(24, 1).Value = "Eau (bétons)"
    ws.Cells(24, 2).Value = "Eau de gâchage estimée (hors arrosage/cure)"
    ws.Cells(24, 3).Formula = "='" & NOM_S2 & "'!L18+'" & NOM_S2 & "'!L26+'" & NOM_S2 & "'!L34"
    ws.Cells(24, 4).Formula = "='" & NOM_S3 & "'!L6+'" & NOM_S3 & "'!L19+'" & NOM_S3 & "'!L25+'" & NOM_S3 & "'!L29+'" & NOM_S3 & "'!L36"
    ws.Cells(24, 5).Formula = "=C24+D24"
    ws.Cells(24, 6).Value = "Litres"
    ws.Cells(24, 7).Formula = "=ROUND(E24/1000,1)&"" m³"""

    ws.Range("C22:E23").NumberFormat = "#,##0.000"
    ws.Range("C24:E24").NumberFormat = "#,##0"
    ws.Range("F22:G24").HorizontalAlignment = xlCenter
    ws.Range("E22:E24").Font.Bold = True
    AppliquerBordures ws.Range("A21:G24")

    ' --- V.1.3 PARPAINGS ---
    EnTeteSection ws, "A26:G26", "V.1.3 — PARPAINGS PLEINS & CREUX PAR ÉPAISSEUR (AVEC CASSE)"
    EnTeteTableau ws, 27, Array("Type", "Désignation commerciale", "Épaisseur (cm)", "Surface nette (m²)", _
                                "Quantité (unités)", "Unité", "Source")

    ws.Cells(28, 1).Value = "Plein"
    ws.Cells(28, 2).Value = "Parpaing plein 20x20x40 (soubassement)"
    ws.Cells(28, 3).Formula = "='" & NOM_S2 & "'!I22"
    ws.Cells(28, 4).Formula = "='" & NOM_S2 & "'!H22"
    ws.Cells(28, 5).Formula = "='" & NOM_S2 & "'!J22"
    ws.Cells(28, 6).Value = "u"
    ws.Cells(28, 7).Value = "2_Infrastructure"

    ws.Cells(29, 1).Value = "Creux"
    ws.Cells(29, 2).Value = "Parpaing creux 20x20x40 (élévation ext. / refends)"
    ws.Cells(29, 3).Formula = "='" & NOM_S3 & "'!I10"
    ws.Cells(29, 4).Formula = "='" & NOM_S3 & "'!H10"
    ws.Cells(29, 5).Formula = "='" & NOM_S3 & "'!J10"
    ws.Cells(29, 6).Value = "u"
    ws.Cells(29, 7).Value = "3_Superstructure"

    ws.Cells(30, 1).Value = "Creux"
    ws.Cells(30, 2).Value = "Parpaing creux 15x20x40 (cloisons intérieures)"
    ws.Cells(30, 3).Formula = "='" & NOM_S3 & "'!I11"
    ws.Cells(30, 4).Formula = "='" & NOM_S3 & "'!H11"
    ws.Cells(30, 5).Formula = "='" & NOM_S3 & "'!J11"
    ws.Cells(30, 6).Value = "u"
    ws.Cells(30, 7).Value = "3_Superstructure"

    ws.Cells(31, 1).Value = "Creux"
    ws.Cells(31, 2).Value = "Parpaing creux 10x20x40 (cloisons légères)"
    ws.Cells(31, 3).Formula = "='" & NOM_S3 & "'!I12"
    ws.Cells(31, 4).Formula = "='" & NOM_S3 & "'!H12"
    ws.Cells(31, 5).Formula = "='" & NOM_S3 & "'!J12"
    ws.Cells(31, 6).Value = "u"
    ws.Cells(31, 7).Value = "3_Superstructure"

    ws.Cells(32, 1).Value = "TOTAL"
    ws.Cells(32, 2).Value = "TOTAL TOUS PARPAINGS (toutes épaisseurs)"
    ws.Cells(32, 3).Value = "-"
    ws.Cells(32, 4).Formula = "=SUM(D28:D31)"
    ws.Cells(32, 5).Formula = "=SUM(E28:E31)"
    ws.Cells(32, 6).Value = "u"
    ws.Cells(32, 7).Value = "Casse incluse"
    ConfigurerCelluleTotal ws.Range("A32:G32"), True
    ws.Range("A28:A32,C28:C32,F28:F32").HorizontalAlignment = xlCenter
    ws.Range("D28:D32").NumberFormat = "0.00"
    ws.Range("E28:E32").NumberFormat = "#,##0"
    AppliquerBordures ws.Range("A27:G32")

    ' --- V.1.4 ACIERS HA ---
    EnTeteSection ws, "A34:G34", "V.1.4 — ACIERS HAUTE ADHÉRENCE (CONSOLIDÉS DEPUIS 4_Aciers)"
    EnTeteTableau ws, 35, Array("Diamètre", "Désignation", "Long. totale (m)", "Poids (kg)", _
                                "Poids (tonnes)", "Barres 12 m (env.)", "Source")

    diams = Array(6, 8, 10, 12, 14, 16, 20, 25)
    For i = 0 To UBound(diams)
        r = 36 + i
        ws.Cells(r, 1).Formula = "='" & NOM_S4 & "'!A" & (S4_RECAP_DEBUT + i)
        ws.Cells(r, 2).Formula = "='" & NOM_S4 & "'!B" & (S4_RECAP_DEBUT + i)
        ws.Cells(r, 3).Formula = "='" & NOM_S4 & "'!C" & (S4_RECAP_DEBUT + i)
        ws.Cells(r, 4).Formula = "='" & NOM_S4 & "'!D" & (S4_RECAP_DEBUT + i)
        ws.Cells(r, 5).Formula = "='" & NOM_S4 & "'!E" & (S4_RECAP_DEBUT + i)
        ws.Cells(r, 6).Formula = "='" & NOM_S4 & "'!F" & (S4_RECAP_DEBUT + i)
        ws.Cells(r, 7).Value = "4_Aciers"
        If i Mod 2 = 1 Then ws.Range("A" & r & ":G" & r).Interior.Color = CouleurFondZebra()
    Next i

    ws.Cells(44, 1).Value = "TOTAL"
    ws.Cells(44, 2).Value = "TOUS HA"
    ws.Cells(44, 3).Formula = "=SUM(C36:C43)"
    ws.Cells(44, 4).Formula = "=SUM(D36:D43)"
    ws.Cells(44, 5).Formula = "=SUM(E36:E43)"
    ws.Cells(44, 6).Formula = "=SUM(F36:F43)"
    ws.Cells(44, 7).Value = "Poids global"
    ConfigurerCelluleTotal ws.Range("A44:G44"), True
    ws.Range("A36:B44,G36:G44").HorizontalAlignment = xlCenter
    ws.Range("C36:D44").NumberFormat = "#,##0.00"
    ws.Range("E36:E44").NumberFormat = "0.000"
    ws.Range("F36:F44").NumberFormat = "#,##0"
    AppliquerBordures ws.Range("A35:G44")

    ' --- V.1.5 RECAPITULATIF BON DE COMMANDE ---
    EnTeteSection ws, "A46:G46", "V.1.5 — RÉSUMÉ EXÉCUTIF — BON DE COMMANDE GLOBAL"
    ws.Range("A47:B47").Merge: ws.Range("A47").Value = "Ciment (sacs de 50 kg)"
    ws.Range("C47").Formula = "=ROUNDUP(D18,0)": ws.Range("D47").Value = "sacs"
    ws.Range("E47:G47").Merge: ws.Range("E47").Formula = "=""Soit ""&ROUND(F18,2)&"" tonnes de ciment"""

    ws.Range("A48:B48").Merge: ws.Range("A48").Value = "Sable (bétons & mortiers)"
    ws.Range("C48").Formula = "=ROUNDUP(E22,0)": ws.Range("D48").Value = "m³"
    ws.Range("E48:G48").Merge: ws.Range("E48").Value = "Arrondi au m³ supérieur"

    ws.Range("A49:B49").Merge: ws.Range("A49").Value = "Gravier (tous bétons)"
    ws.Range("C49").Formula = "=ROUNDUP(E23,0)": ws.Range("D49").Value = "m³"
    ws.Range("E49:G49").Merge: ws.Range("E49").Value = "Arrondi au m³ supérieur"

    ws.Range("A50:B50").Merge: ws.Range("A50").Value = "Parpaings (pleins + creux)"
    ws.Range("C50").Formula = "=E32": ws.Range("D50").Value = "unités"
    ws.Range("E50:G50").Merge: ws.Range("E50").Formula = "=""Pleins 20: ""&E28&"" | Creux 20: ""&E29&"" | Creux 15: ""&E30&"" | Creux 10: ""&E31"

    ws.Range("A51:B51").Merge: ws.Range("A51").Value = "Aciers HA (tous diamètres)"
    ws.Range("C51").Formula = "=D44": ws.Range("D51").Value = "kg"
    ws.Range("E51:G51").Merge: ws.Range("E51").Formula = "=""Soit ""&ROUND(E44,3)&"" tonnes (~""&F44&"" barres de 12 m)"""

    ws.Range("A47:G51").Interior.Color = CouleurFondTotalDoux()
    ws.Range("A47:D51").Font.Bold = True
    ws.Range("C47:C50").NumberFormat = "#,##0"
    ws.Range("C51").NumberFormat = "#,##0.00"
    ws.Range("D47:D51").HorizontalAlignment = xlCenter
    AppliquerBordures ws.Range("A47:G51")

    ws.Columns("A").ColumnWidth = 14
    ws.Columns("B").ColumnWidth = 40
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 18
    ws.Columns("E").ColumnWidth = 16
    ws.Columns("F").ColumnWidth = 16
    ws.Columns("G").ColumnWidth = 28
    AjusterHauteurs ws, 1, 51, 19
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 20

    ws.Activate
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
    ConfigurerMiseEnPage ws, xlLandscape
End Sub

Private Sub Construire_6_DQE_FCFA(ByVal wb As Workbook)
    Dim ws As Worksheet

    Set ws = ObtenirEtReinitialiserFeuille(wb, NOM_S6, RGB(128, 90, 213))
    ConfigurerStyleBase ws

    BanniereTitre ws, "A1:F2", _
        "MODULA MÉTRÉ BTP v1.0 — V.2. DEVIS QUANTITATIF ET ESTIMATIF (DQE — FCFA)", _
        "Quantités liées automatiquement aux lots I à IV. Saisissez vos Prix Unitaires (cellules crème) pour obtenir le Total Général."

    EnTeteTableau ws, 4, Array("Code", "Désignation des ouvrages", "Unité", _
                               "Quantité", "Prix Unitaire (FCFA)", "Montant Total (FCFA)")

    ' --- LOT I : TERRASSEMENTS ---
    EnTeteSection ws, "A5:F5", "LOT I — TERRASSEMENTS"
    EcrireLigneDQE ws, 6, "I.1", "Décapage de terre végétale", "m³", "='" & NOM_S2 & "'!G6"
    EcrireLigneDQE ws, 7, "I.2", "Fouilles en rigole (semelles filantes)", "m³", "='" & NOM_S2 & "'!G7"
    EcrireLigneDQE ws, 8, "I.3", "Fouilles en puits (semelles isolées)", "m³", "='" & NOM_S2 & "'!G8"
    EcrireLigneDQE ws, 9, "I.4", "Remblai compacté autour des fondations", "m³", "='" & NOM_S2 & "'!G31"
    EcrireLigneDQE ws, 10, "I.5", "Remblai d'apport / tout-venant sous dallage", "m³", "='" & NOM_S2 & "'!G32"
    EcrireLigneDQE ws, 11, "I.6", "Évacuation terres excédentaires (foisonnées)", "m³", "='" & NOM_S2 & "'!G33"
    EcrireSousTotalDQE ws, 12, "SOUS-TOTAL LOT I — TERRASSEMENTS", 6, 11

    ' --- LOT II : INFRASTRUCTURE ---
    EnTeteSection ws, "A14:F14", "LOT II — INFRASTRUCTURE (FONDATIONS)"
    EcrireLigneDQE ws, 15, "II.1", "Béton de propreté dosé à 150 kg/m³", "m³", "='" & NOM_S2 & "'!G13+'" & NOM_S2 & "'!G14"
    EcrireLigneDQE ws, 16, "II.2", "Béton armé pour semelles filantes (300 kg/m³)", "m³", "='" & NOM_S2 & "'!G15"
    EcrireLigneDQE ws, 17, "II.3", "Béton armé pour semelles isolées (300 kg/m³)", "m³", "='" & NOM_S2 & "'!G16"
    EcrireLigneDQE ws, 18, "II.4", "Béton armé pour amorces de poteaux (350 kg/m³)", "m³", "='" & NOM_S2 & "'!G17"
    EcrireLigneDQE ws, 19, "II.5", "Murs soubassement en parpaings pleins 20 cm", "m²", "='" & NOM_S2 & "'!H22"
    EcrireLigneDQE ws, 20, "II.6", "Béton armé pour longrines / chaînage bas (350 kg/m³)", "m³", "='" & NOM_S2 & "'!G26"
    EcrireLigneDQE ws, 21, "II.7", "Dallage au sol dosé à 250 kg/m³", "m³", "='" & NOM_S2 & "'!G34"
    EcrireSousTotalDQE ws, 22, "SOUS-TOTAL LOT II — INFRASTRUCTURE", 15, 21

    ' --- LOT III : SUPERSTRUCTURE ---
    EnTeteSection ws, "A24:F24", "LOT III — SUPERSTRUCTURE (ÉLÉVATION & PLANCHERS)"
    EcrireLigneDQE ws, 25, "III.1", "Béton armé pour poteaux en élévation (350 kg/m³)", "m³", "='" & NOM_S3 & "'!G6"
    EcrireLigneDQE ws, 26, "III.2", "Maçonnerie en parpaings creux 20 cm (ext. & refends)", "m²", "='" & NOM_S3 & "'!H10"
    EcrireLigneDQE ws, 27, "III.3", "Maçonnerie en parpaings creux 15 cm (cloisons)", "m²", "='" & NOM_S3 & "'!H11"
    EcrireLigneDQE ws, 28, "III.4", "Maçonnerie en parpaings creux 10 cm (cloisons légères)", "m²", "='" & NOM_S3 & "'!H12"
    EcrireLigneDQE ws, 29, "III.5", "Béton armé pour linteaux & raidisseurs (350 kg/m³)", "m³", "='" & NOM_S3 & "'!G19"
    EcrireLigneDQE ws, 30, "III.6", "Béton armé pour poutres & chaînage haut (350 kg/m³)", "m³", "='" & NOM_S3 & "'!G25"
    EcrireLigneDQE ws, 31, "III.7", "Béton armé pour dalle pleine / plancher (350 kg/m³)", "m³", "='" & NOM_S3 & "'!G29"
    EcrireLigneDQE ws, 32, "III.8", "Béton armé pour escalier (paillasse, marches, palier)", "m³", "='" & NOM_S3 & "'!G36"
    EcrireSousTotalDQE ws, 33, "SOUS-TOTAL LOT III — SUPERSTRUCTURE", 25, 32

    ' --- LOT IV : ACIERS ---
    EnTeteSection ws, "A35:F35", "LOT IV — ACIERS / FERRAILLAGE (FOURNIS, FAÇONNÉS & POSÉS)"
    EcrireLigneDQE ws, 36, "IV.1", "Aciers HA6 (cadres, étriers, épingles)", "kg", "='" & NOM_S4 & "'!D29"
    EcrireLigneDQE ws, 37, "IV.2", "Aciers HA8 (cadres, répartition)", "kg", "='" & NOM_S4 & "'!D30"
    EcrireLigneDQE ws, 38, "IV.3", "Aciers HA10 (semelles, linteaux, dalle)", "kg", "='" & NOM_S4 & "'!D31"
    EcrireLigneDQE ws, 39, "IV.4", "Aciers HA12 (semelles, longrines, chaînage, escalier)", "kg", "='" & NOM_S4 & "'!D32"
    EcrireLigneDQE ws, 40, "IV.5", "Aciers HA14 (poteaux, poutres)", "kg", "='" & NOM_S4 & "'!D33"
    EcrireLigneDQE ws, 41, "IV.6", "Aciers HA16 (poutres principales)", "kg", "='" & NOM_S4 & "'!D34"
    EcrireLigneDQE ws, 42, "IV.7", "Aciers HA20 (armatures spéciales)", "kg", "='" & NOM_S4 & "'!D35"
    EcrireLigneDQE ws, 43, "IV.8", "Aciers HA25 (armatures lourdes)", "kg", "='" & NOM_S4 & "'!D36"
    EcrireSousTotalDQE ws, 44, "SOUS-TOTAL LOT IV — ACIERS / FERRAILLAGE", 36, 43

    ' --- RECAPITULATIF GENERAL DQE ---
    EnTeteSection ws, "A46:F46", "RÉCAPITULATIF GÉNÉRAL DU DEVIS ESTIMATIF (FCFA)"
    ws.Range("A47:E47").Merge: ws.Range("A47").Value = "Total Lot I — Terrassements"
    ws.Cells(47, 6).Formula = "=F12"
    ws.Range("A48:E48").Merge: ws.Range("A48").Value = "Total Lot II — Infrastructure (Fondations)"
    ws.Cells(48, 6).Formula = "=F22"
    ws.Range("A49:E49").Merge: ws.Range("A49").Value = "Total Lot III — Superstructure (Élévation)"
    ws.Cells(49, 6).Formula = "=F33"
    ws.Range("A50:E50").Merge: ws.Range("A50").Value = "Total Lot IV — Aciers / Ferraillage"
    ws.Cells(50, 6).Formula = "=F44"
    ws.Range("F47:F50").NumberFormat = "#,##0 ""FCFA"""
    ws.Range("A47:F50").Interior.Color = CouleurFondZebra()

    ' Total HT
    ws.Range("A51:E51").Merge: ws.Range("A51").Value = "TOTAL GÉNÉRAL HORS TAXES (HT)"
    ws.Cells(51, 6).Formula = "=SUM(F47:F50)"
    ConfigurerCelluleTotal ws.Range("A51:F51"), False
    ws.Cells(51, 6).NumberFormat = "#,##0 ""FCFA"""

    ' TVA editable (18% standard Togo / UEMOA)
    ws.Range("A52:D52").Merge: ws.Range("A52").Value = "TVA indicative (modifiable — ex. 18 % au Togo, mettre 0 si exonéré)"
    ws.Cells(52, 5).Value = 0.18
    ConfigurerCelluleSaisie ws.Cells(52, 5), "0.0%"
    ws.Cells(52, 6).Formula = "=F51*E52"
    ws.Cells(52, 6).NumberFormat = "#,##0 ""FCFA"""

    ' Total TTC
    ws.Range("A53:E53").Merge: ws.Range("A53").Value = "TOTAL GÉNÉRAL TOUTES TAXES COMPRISES (TTC)"
    ws.Cells(53, 6).Formula = "=F51+F52"
    ConfigurerCelluleTotal ws.Range("A53:F53"), True
    ws.Cells(53, 6).NumberFormat = "#,##0 ""FCFA"""
    ws.Rows(53).RowHeight = 26

    AppliquerBordures ws.Range("A4:F53")

    ' Note bas de page
    ws.Range("A55:F55").Merge
    ws.Cells(55, 1).Value = "Note : Les Prix Unitaires (PU) sont initialisés à 0 FCFA afin que vous puissiez saisir vos propres prix marché / bordereau. " & _
                            "Pour les fournitures matériaux (sacs de ciment, sable, gravier, parpaings), référez-vous à l'onglet 5_Synthese_Materiaux."
    ws.Range("A55:F55").Interior.Color = CouleurFondNote()
    ws.Range("A55:F55").Font.Italic = True
    ws.Range("A55:F55").Font.Size = 9.5
    ws.Range("A55:F55").WrapText = True
    ws.Rows(55).RowHeight = 30

    ws.Columns("A").ColumnWidth = 10
    ws.Columns("B").ColumnWidth = 48
    ws.Columns("C").ColumnWidth = 10
    ws.Columns("D").ColumnWidth = 15
    ws.Columns("E").ColumnWidth = 22
    ws.Columns("F").ColumnWidth = 24
    AjusterHauteurs ws, 1, 52, 20
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 20
    ws.Rows(53).RowHeight = 26

    ws.Activate
    ws.Range("E6").Select
    ActiveWindow.FreezePanes = True
    ConfigurerMiseEnPage ws, xlPortrait
End Sub

' =============================================================================
' SECTION 4 : OUTILS INTERNES DE MISE EN FORME & UTILITAIRES
' =============================================================================

Private Function ArrondirSupStrict(ByVal valeur As Double) As Long
    Dim entier As Double
    entier = Int(valeur)
    If Abs(valeur - entier) < 0.000000001 Then
        ArrondirSupStrict = CLng(entier)
    Else
        ArrondirSupStrict = CLng(entier + 1#)
    End If
End Function

Private Function FeuilleExiste(ByVal wb As Workbook, ByVal nom As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(nom)
    FeuilleExiste = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Function ObtenirEtReinitialiserFeuille(ByVal wb As Workbook, ByVal nom As String, ByVal couleurOnglet As Long) As Worksheet
    Dim ws As Worksheet
    If FeuilleExiste(wb, nom) Then
        Set ws = wb.Worksheets(nom)
        ws.Cells.Clear
        ws.Cells.Validation.Delete
    Else
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = nom
    End If
    ws.Tab.Color = couleurOnglet
    Set ObtenirEtReinitialiserFeuille = ws
End Function

Private Sub ConfigurerStyleBase(ByVal ws As Worksheet)
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Cells.VerticalAlignment = xlCenter
    ws.Activate
    ActiveWindow.DisplayGridlines = False
End Sub

Private Sub BanniereTitre(ByVal ws As Worksheet, ByVal plage As String, ByVal titre As String, ByVal sousTitre As String)
    Dim rng As Range
    Dim l1 As Long, l2 As Long
    Dim c1 As String, c2 As String
    Set rng = ws.Range(plage)
    l1 = rng.Row
    l2 = l1 + 1
    c1 = Split(rng.Cells(1, 1).Address(False, False), CStr(l1))(0)
    c2 = Split(rng.Cells(1, rng.Columns.Count).Address(False, False), CStr(l1))(0)

    ws.Range(c1 & l1 & ":" & c2 & l1).Merge
    ws.Range(c1 & l1).Value = titre
    With ws.Range(c1 & l1 & ":" & c2 & l1)
        .Interior.Color = CouleurMarine()
        .Font.Color = RGB(255, 255, 255)
        .Font.Size = 14
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With

    ws.Range(c1 & l2 & ":" & c2 & l2).Merge
    ws.Range(c1 & l2).Value = sousTitre
    With ws.Range(c1 & l2 & ":" & c2 & l2)
        .Interior.Color = RGB(237, 242, 247)
        .Font.Color = CouleurMarine()
        .Font.Size = 9.5
        .Font.Italic = True
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = CouleurAmbre()
    End With
End Sub

Private Sub EnTeteSection(ByVal ws As Worksheet, ByVal plage As String, ByVal texte As String)
    With ws.Range(plage)
        .Merge
        .Value = texte
        .Interior.Color = CouleurBleuAcier()
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 10.5
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With
End Sub

Private Sub EnTeteTableau(ByVal ws As Worksheet, ByVal ligne As Long, ByVal entetes As Variant)
    Dim i As Long
    For i = 0 To UBound(entetes)
        With ws.Cells(ligne, i + 1)
            .Value = entetes(i)
            .Interior.Color = RGB(226, 232, 240)
            .Font.Color = CouleurMarine()
            .Font.Bold = True
            .Font.Size = 9.5
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
    Next i
    ws.Rows(ligne).RowHeight = 28
End Sub

Private Sub AppliquerBordures(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = CouleurBordure()
    End With
End Sub

Private Sub ConfigurerCelluleSaisie(ByVal rng As Range, ByVal numFmt As String)
    rng.Interior.Color = CouleurFondSaisie()
    rng.Font.Color = CouleurTexteSaisie()
    rng.Font.Bold = False
    If numFmt <> "" Then rng.NumberFormat = numFmt
End Sub

Private Sub ConfigurerCelluleFormule(ByVal rng As Range, ByVal numFmt As String)
    rng.Interior.Color = RGB(255, 255, 255)
    rng.Font.Color = RGB(26, 32, 44)
    If numFmt <> "" Then rng.NumberFormat = numFmt
End Sub

Private Sub ConfigurerCelluleTotal(ByVal rng As Range, ByVal estPrincipal As Boolean)
    If estPrincipal Then
        rng.Interior.Color = CouleurMarine()
        rng.Font.Color = RGB(255, 255, 255)
        rng.Font.Bold = True
    Else
        rng.Interior.Color = CouleurFondSousTotal()
        rng.Font.Color = CouleurMarine()
        rng.Font.Bold = True
    End If
End Sub

Private Sub AjouterValidationListe(ByVal rng As Range, ByVal listeVirgule As String, ByVal messageAide As String)
    Dim sep As String
    Dim listeLocale As String
    sep = CStr(Application.International(xlListSeparator))
    listeLocale = Replace$(listeVirgule, ",", sep)

    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:=listeLocale
        .IgnoreBlank = True
        .InCellDropdown = True
        .InputTitle = "Choix autorisé"
        .InputMessage = messageAide
        .ErrorTitle = "Valeur invalide"
        .ErrorMessage = messageAide
    End With
End Sub

Private Sub AjusterHauteurs(ByVal ws As Worksheet, ByVal lDeb As Long, ByVal lFin As Long, ByVal hMin As Double)
    Dim r As Long
    For r = lDeb To lFin
        If ws.Rows(r).RowHeight < hMin Then ws.Rows(r).RowHeight = hMin
    Next r
End Sub

Private Sub ConfigurerMiseEnPage(ByVal ws As Worksheet, ByVal orientation As XlPageOrientation)
    With ws.PageSetup
        .Orientation = orientation
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .LeftFooter = "Modula Métré BTP v1.0"
        .RightFooter = "Page &P / &N"
    End With
End Sub

Private Sub EcrireParametre(ByVal ws As Worksheet, ByVal r As Long, ByVal libelle As String, _
                            ByVal valeur As Variant, ByVal unite As String, _
                            ByVal estSaisie As Boolean, ByVal numFmt As String)
    ws.Cells(r, 1).Value = libelle
    ws.Cells(r, 3).Value = valeur
    ws.Cells(r, 4).Value = unite
    ws.Cells(r, 4).HorizontalAlignment = xlCenter
    If estSaisie Then
        ConfigurerCelluleSaisie ws.Cells(r, 3), numFmt
    Else
        ConfigurerCelluleFormule ws.Cells(r, 3), numFmt
    End If
End Sub

Private Sub EcrireLineaireDerive(ByVal ws As Worksheet, ByVal r As Long, ByVal code As String, _
                                 ByVal desig As String, ByVal regle As String, _
                                 ByVal origine As String, ByVal formule As String, _
                                 ByVal conso As String)
    ws.Cells(r, 1).Value = code
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Color = CouleurMarine()
    ws.Cells(r, 2).Value = desig
    ws.Cells(r, 3).Value = regle
    ws.Cells(r, 4).Value = origine
    ws.Cells(r, 4).HorizontalAlignment = xlCenter
    ws.Cells(r, 5).Formula = formule
    ws.Cells(r, 5).NumberFormat = "0.00"
    ws.Cells(r, 5).Font.Bold = True
    ws.Cells(r, 6).Value = "m"
    ws.Cells(r, 6).HorizontalAlignment = xlCenter
    ws.Cells(r, 7).Value = conso
    If r Mod 2 = 0 Then ws.Range("A" & r & ":G" & r).Interior.Color = CouleurFondZebra()
End Sub

Private Sub EcrireLigneBeton(ByVal ws As Worksheet, ByVal r As Long, ByVal code As String, _
                             ByVal desig As String, ByVal nbExpr As String, _
                             ByVal longVal As Variant, ByVal largVal As Variant, _
                             ByVal hautVal As Variant, ByVal dosage As Double, _
                             ByVal longEstFormule As Boolean, ByVal nbEstSaisie As Boolean)
    ws.Cells(r, 1).Value = code
    ws.Cells(r, 2).Value = desig

    If Left$(nbExpr, 1) = "=" Then
        ws.Cells(r, 3).Formula = nbExpr
        ConfigurerCelluleFormule ws.Cells(r, 3), "0"
    Else
        ws.Cells(r, 3).Value = CDbl(nbExpr)
        If nbEstSaisie Then
            ConfigurerCelluleSaisie ws.Cells(r, 3), "0"
        Else
            ConfigurerCelluleSaisie ws.Cells(r, 3), "0"
        End If
    End If

    If longEstFormule Then
        ws.Cells(r, 4).Formula = CStr(longVal)
        ConfigurerCelluleFormule ws.Cells(r, 4), "0.00"
    Else
        ws.Cells(r, 4).Value = CDbl(longVal)
        ConfigurerCelluleSaisie ws.Cells(r, 4), "0.00"
    End If

    ws.Cells(r, 5).Value = CDbl(largVal)
    ws.Cells(r, 6).Value = CDbl(hautVal)
    ConfigurerCelluleSaisie ws.Range("E" & r & ":F" & r), "0.00"

    ws.Cells(r, 7).Formula = "=C" & r & "*D" & r & "*E" & r & "*F" & r
    ws.Cells(r, 8).Value = dosage
    ConfigurerCelluleSaisie ws.Cells(r, 8), "0"

    ws.Cells(r, 9).Formula = "=DOSAGE_BETON(G" & r & ",H" & r & ",""ciment_sacs"")"
    ws.Cells(r, 10).Formula = "=DOSAGE_BETON(G" & r & ",H" & r & ",""sable_m3"")"
    ws.Cells(r, 11).Formula = "=DOSAGE_BETON(G" & r & ",H" & r & ",""gravier_m3"")"
    ws.Cells(r, 12).Formula = "=DOSAGE_BETON(G" & r & ",H" & r & ",""eau_litres"")"

    ConfigurerCelluleFormule ws.Range("G" & r & ",I" & r), "0.00"
    ConfigurerCelluleFormule ws.Range("J" & r & ":K" & r), "0.000"
    ConfigurerCelluleFormule ws.Cells(r, 12), "#,##0"
End Sub

Private Sub EcrireLigneMaconnerieElev(ByVal ws As Worksheet, ByVal r As Long, ByVal code As String, _
                                      ByVal desig As String, ByVal longVal As Variant, _
                                      ByVal haut As Double, ByVal dedOuv As Double, _
                                      ByVal dedRaid As Double, ByVal epCmVal As Variant, _
                                      ByVal longEstSaisie As Boolean)
    ws.Cells(r, 1).Value = code
    ws.Cells(r, 2).Value = desig
    If longEstSaisie Then
        ws.Cells(r, 3).Value = CDbl(longVal)
        ConfigurerCelluleSaisie ws.Cells(r, 3), "0.00"
    Else
        ws.Cells(r, 3).Formula = CStr(longVal)
        ConfigurerCelluleFormule ws.Cells(r, 3), "0.00"
    End If

    ws.Cells(r, 4).Value = haut
    ws.Cells(r, 5).Formula = "=C" & r & "*D" & r
    ws.Cells(r, 6).Value = dedOuv
    ws.Cells(r, 7).Value = dedRaid
    ws.Cells(r, 8).Formula = "=MAX(0,E" & r & "-F" & r & "-G" & r & ")"

    If VarType(epCmVal) = vbString Then
        ws.Cells(r, 9).Formula = CStr(epCmVal)
        ConfigurerCelluleFormule ws.Cells(r, 9), "0"
    Else
        ws.Cells(r, 9).Value = CDbl(epCmVal)
        ConfigurerCelluleSaisie ws.Cells(r, 9), "0"
    End If

    ws.Cells(r, 10).Formula = "=NB_PARPAINGS(H" & r & ",'" & NOM_S1 & "'!$" & S1_BLOC_L & _
                              ",'" & NOM_S1 & "'!$" & S1_BLOC_H & _
                              ",'" & NOM_S1 & "'!$" & S1_JOINT & _
                              ",'" & NOM_S1 & "'!$" & S1_PERTE_BLOC & ")"
    ws.Cells(r, 11).Formula = "=MORTIER_HOURDAGE(H" & r & ",I" & r & ",""ciment_sacs"")"
    ws.Cells(r, 12).Formula = "=MORTIER_HOURDAGE(H" & r & ",I" & r & ",""sable_m3"")"

    ConfigurerCelluleSaisie ws.Cells(r, 4), "0.00"
    ConfigurerCelluleSaisie ws.Range("F" & r & ":G" & r), "0.00"
    ConfigurerCelluleFormule ws.Range("E" & r & ",H" & r & ",K" & r), "0.00"
    ConfigurerCelluleFormule ws.Cells(r, 10), "#,##0"
    ConfigurerCelluleFormule ws.Cells(r, 12), "0.000"
End Sub

Private Sub EcrireLigneCiment(ByVal ws As Worksheet, ByVal r As Long, ByVal lot As String, _
                              ByVal ouvrage As String, ByVal dosage As Double, _
                              ByVal formuleSacs As String, ByVal source As String)
    ws.Cells(r, 1).Value = lot
    ws.Cells(r, 1).HorizontalAlignment = xlCenter
    ws.Cells(r, 2).Value = ouvrage
    ws.Cells(r, 3).Value = dosage
    ws.Cells(r, 3).HorizontalAlignment = xlCenter
    ws.Cells(r, 4).Formula = formuleSacs
    ws.Cells(r, 4).NumberFormat = "#,##0.00"
    ws.Cells(r, 5).Formula = "=IFERROR(D" & r & "/$D$18,0)"
    ws.Cells(r, 5).NumberFormat = "0.0%"
    ws.Cells(r, 6).Formula = "=D" & r & "/20"
    ws.Cells(r, 6).NumberFormat = "0.00"
    ws.Cells(r, 7).Value = source
    If r Mod 2 = 1 Then ws.Range("A" & r & ":G" & r).Interior.Color = CouleurFondZebra()
End Sub

Private Sub EcrireLigneDQE(ByVal ws As Worksheet, ByVal r As Long, ByVal code As String, _
                           ByVal desig As String, ByVal unite As String, ByVal formuleQte As String)
    ws.Cells(r, 1).Value = code
    ws.Cells(r, 1).HorizontalAlignment = xlCenter
    ws.Cells(r, 2).Value = desig
    ws.Cells(r, 3).Value = unite
    ws.Cells(r, 3).HorizontalAlignment = xlCenter
    ws.Cells(r, 4).Formula = formuleQte
    ws.Cells(r, 4).NumberFormat = "#,##0.00"
    ws.Cells(r, 5).Value = 0#
    ConfigurerCelluleSaisie ws.Cells(r, 5), "#,##0 ""FCFA"""
    ws.Cells(r, 6).Formula = "=D" & r & "*E" & r
    ConfigurerCelluleFormule ws.Cells(r, 6), "#,##0 ""FCFA"""
End Sub

Private Sub EcrireSousTotalDQE(ByVal ws As Worksheet, ByVal r As Long, ByVal libelle As String, _
                               ByVal lDeb As Long, ByVal lFin As Long)
    ws.Range("A" & r & ":E" & r).Merge
    ws.Cells(r, 1).Value = libelle
    ws.Cells(r, 6).Formula = "=SUM(F" & lDeb & ":F" & lFin & ")"
    ConfigurerCelluleTotal ws.Range("A" & r & ":F" & r), False
    ws.Cells(r, 6).NumberFormat = "#,##0 ""FCFA"""
End Sub
