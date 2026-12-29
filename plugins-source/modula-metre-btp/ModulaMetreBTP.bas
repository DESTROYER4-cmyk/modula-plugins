Attribute VB_Name = "ModulaMetreBTP"
' =============================================================================
' MODULA METRE BTP v1.0 - Complement Excel VBA (.xlam)
' =============================================================================
' Description : Suite complete d'avant-metre BTP automatise en 6 onglets
'               chaines (Grand I a Grand V.2) + 5 fonctions personnalisees (UDF).
' Auteur      : Modula Plugins (https://github.com/DESTROYER4-cmyk/modula-plugins)
' Langue      : Francais (compatible Excel FR et EN via .Formula universel)
' Encodage    : Windows-1252 / UTF-8 compatible (caracteres ASCII + accents CP1252)
' =============================================================================
Option Explicit

' =============================================================================
' 1. FONCTIONS PERSONNALISEES EXCEL (UDF)
' =============================================================================

' -----------------------------------------------------------------------------
' LONGUEUR_DEVELOPPEE
' Calcule le lineaire developpe a l'axe a partir d'un perimetre saisi en
' Hors-Oeuvre ("HO"), Dans-Oeuvre ("DO") ou a l'Axe ("AXE").
'
' Parametres :
'   - longueur_saisie : perimetre mesure sur plan (m)
'   - methode         : "AXE", "HO" (Hors-Oeuvre) ou "DO" (Dans-Oeuvre)
'   - epaisseur_mur_m : epaisseur du mur de reference (m)
'   - nb_angles       : nombre d'angles (par defaut 4 pour un rectangle)
' -----------------------------------------------------------------------------
Public Function LONGUEUR_DEVELOPPEE( _
    ByVal longueur_saisie As Double, _
    ByVal methode As String, _
    ByVal epaisseur_mur_m As Double, _
    Optional ByVal nb_angles As Integer = 4) As Variant

    Dim m As String
    Dim resultat As Double

    If longueur_saisie < 0 Or epaisseur_mur_m < 0 Then
        LONGUEUR_DEVELOPPEE = CVErr(xlErrNum)
        Exit Function
    End If

    m = UCase$(Trim$(methode))

    Select Case m
        Case "AXE"
            resultat = longueur_saisie
        Case "HO", "HORS-OEUVRE", "HORS OEUVRE"
            resultat = longueur_saisie - (CDbl(nb_angles) * epaisseur_mur_m)
        Case "DO", "DANS-OEUVRE", "DANS OEUVRE"
            resultat = longueur_saisie + (CDbl(nb_angles) * epaisseur_mur_m)
        Case Else
            LONGUEUR_DEVELOPPEE = CVErr(xlErrValue)
            Exit Function
    End Select

    If resultat < 0 Then resultat = 0
    LONGUEUR_DEVELOPPEE = Round(resultat, 4)
End Function

' -----------------------------------------------------------------------------
' NB_PARPAINGS
' Calcule le nombre de parpaings (arrondi a l'entier superieur) en integrant
' l'epaisseur des joints (horizontal et vertical) et le pourcentage de casse.
'
' Parametres :
'   - surface_nette_m2 : surface nette du mur (m2)
'   - longueur_bloc_cm : longueur d'un bloc (defaut 40 cm)
'   - hauteur_bloc_cm  : hauteur d'un bloc (defaut 20 cm)
'   - joint_cm         : epaisseur du joint (defaut 2 cm)
'   - perte_pct        : taux de casse / perte en % (defaut 5 %)
' -----------------------------------------------------------------------------
Public Function NB_PARPAINGS( _
    ByVal surface_nette_m2 As Double, _
    Optional ByVal longueur_bloc_cm As Double = 40, _
    Optional ByVal hauteur_bloc_cm As Double = 20, _
    Optional ByVal joint_cm As Double = 2, _
    Optional ByVal perte_pct As Double = 5) As Variant

    Dim pas_L_m As Double
    Dim pas_H_m As Double
    Dim surface_bloc_m2 As Double
    Dim nb_brut As Double
    Dim nb_avec_perte As Double

    If surface_nette_m2 < 0 Or longueur_bloc_cm <= 0 Or hauteur_bloc_cm <= 0 Or joint_cm < 0 Or perte_pct < 0 Then
        NB_PARPAINGS = CVErr(xlErrNum)
        Exit Function
    End If

    If surface_nette_m2 = 0 Then
        NB_PARPAINGS = CLng(0)
        Exit Function
    End If

    pas_L_m = (longueur_bloc_cm + joint_cm) / 100#
    pas_H_m = (hauteur_bloc_cm + joint_cm) / 100#
    surface_bloc_m2 = pas_L_m * pas_H_m

    nb_brut = surface_nette_m2 / surface_bloc_m2
    nb_avec_perte = nb_brut * (1# + perte_pct / 100#)

    NB_PARPAINGS = ArrondiSupEntier(nb_avec_perte)
End Function

' -----------------------------------------------------------------------------
' DOSAGE_BETON
' Retourne la quantite de materiau pour un volume de beton donne selon les
' dosages standards BTP (150, 250, 300, 350, 400 kg/m3).
'
' Parametres :
'   - volume_m3 : volume de beton (m3)
'   - dosage_kg : dosage en ciment (150, 250, 300, 350 ou 400 kg/m3)
'   - materiau  : "ciment_sacs", "sable_m3", "gravier_m3" ou "eau_litres"
'
' Table de formulation de reference (pour 1 m3 de beton en place) :
'   150 kg/m3 (proprete) : 3 sacs (50 kg) | 0,45 m3 sable | 0,85 m3 gravier |  90 L eau
'   250 kg/m3 (dallage)  : 5 sacs (50 kg) | 0,45 m3 sable | 0,85 m3 gravier | 135 L eau
'   300 kg/m3 (semelles) : 6 sacs (50 kg) | 0,43 m3 sable | 0,83 m3 gravier | 155 L eau
'   350 kg/m3 (BA std)   : 7 sacs (50 kg) | 0,40 m3 sable | 0,80 m3 gravier | 175 L eau
'   400 kg/m3 (BA HR)    : 8 sacs (50 kg) | 0,40 m3 sable | 0,80 m3 gravier | 200 L eau
' -----------------------------------------------------------------------------
Public Function DOSAGE_BETON( _
    ByVal volume_m3 As Double, _
    ByVal dosage_kg As Double, _
    ByVal materiau As String) As Variant

    Dim sable_par_m3 As Double
    Dim gravier_par_m3 As Double
    Dim eau_par_m3 As Double
    Dim mat As String

    If volume_m3 < 0 Then
        DOSAGE_BETON = CVErr(xlErrNum)
        Exit Function
    End If

    If volume_m3 = 0 Then
        DOSAGE_BETON = 0#
        Exit Function
    End If

    Select Case CLng(Round(dosage_kg, 0))
        Case 150
            sable_par_m3 = 0.45
            gravier_par_m3 = 0.85
            eau_par_m3 = 90#
        Case 250
            sable_par_m3 = 0.45
            gravier_par_m3 = 0.85
            eau_par_m3 = 135#
        Case 300
            sable_par_m3 = 0.43
            gravier_par_m3 = 0.83
            eau_par_m3 = 155#
        Case 350
            sable_par_m3 = 0.4
            gravier_par_m3 = 0.8
            eau_par_m3 = 175#
        Case 400
            sable_par_m3 = 0.4
            gravier_par_m3 = 0.8
            eau_par_m3 = 200#
        Case Else
            DOSAGE_BETON = CVErr(xlErrValue)
            Exit Function
    End Select

    mat = LCase$(Trim$(materiau))

    Select Case mat
        Case "ciment_sacs", "ciment", "sacs"
            DOSAGE_BETON = Round((volume_m3 * dosage_kg) / 50#, 3)
        Case "sable_m3", "sable"
            DOSAGE_BETON = Round(volume_m3 * sable_par_m3, 3)
        Case "gravier_m3", "gravier", "gravillon"
            DOSAGE_BETON = Round(volume_m3 * gravier_par_m3, 3)
        Case "eau_litres", "eau_l", "eau"
            DOSAGE_BETON = Round(volume_m3 * eau_par_m3, 1)
        Case Else
            DOSAGE_BETON = CVErr(xlErrValue)
    End Select
End Function

' -----------------------------------------------------------------------------
' MORTIER_HOURDAGE
' Calcule la quantite de ciment (sacs de 50 kg) et de sable (m3) pour le
' montage de parpaings (dosage mortier standard 250 kg/m3, joints 2 cm).
'
' Parametres :
'   - surface_nette_m2 : surface nette de maconnerie (m2)
'   - epaisseur_mur_cm : epaisseur du mur en cm (ex: 10, 15, 20)
'   - materiau         : "ciment_sacs" ou "sable_m3"
'
' Base de calcul : ~7,0 m de joints/m2 x 0,02 m x epaisseur_m x 1,15 (pertes)
'                  = 0,161 x epaisseur_m (m3 de mortier par m2 de mur).
' -----------------------------------------------------------------------------
Public Function MORTIER_HOURDAGE( _
    ByVal surface_nette_m2 As Double, _
    ByVal epaisseur_mur_cm As Double, _
    ByVal materiau As String) As Variant

    Dim epaisseur_m As Double
    Dim vol_mortier_m3 As Double
    Dim mat As String

    If surface_nette_m2 < 0 Or epaisseur_mur_cm <= 0 Then
        MORTIER_HOURDAGE = CVErr(xlErrNum)
        Exit Function
    End If

    If surface_nette_m2 = 0 Then
        MORTIER_HOURDAGE = 0#
        Exit Function
    End If

    epaisseur_m = epaisseur_mur_cm / 100#
    vol_mortier_m3 = surface_nette_m2 * 7# * 0.02 * epaisseur_m * 1.15

    mat = LCase$(Trim$(materiau))

    Select Case mat
        Case "ciment_sacs", "ciment", "sacs"
            MORTIER_HOURDAGE = Round((vol_mortier_m3 * 250#) / 50#, 3)
        Case "sable_m3", "sable"
            MORTIER_HOURDAGE = Round(vol_mortier_m3 * 1.05, 3)
        Case Else
            MORTIER_HOURDAGE = CVErr(xlErrValue)
    End Select
End Function

' -----------------------------------------------------------------------------
' POIDS_ACIER
' Calcule le poids theorique (kg) d'une barre ou d'un lot d'acier HA :
'   Poids = (d^2 / 162) * L * (1 + perte_pct / 100)
'
' Parametres :
'   - diametre_mm : diametre nominal en mm (ex: 6, 8, 10, 12, 14, 16, 20, 25)
'   - longueur_m  : longueur totale developpee (m)
'   - perte_pct   : taux de perte / recouvrement en % (defaut 5 %)
' -----------------------------------------------------------------------------
Public Function POIDS_ACIER( _
    ByVal diametre_mm As Double, _
    ByVal longueur_m As Double, _
    Optional ByVal perte_pct As Double = 5) As Variant

    If diametre_mm <= 0 Or longueur_m < 0 Or perte_pct < 0 Then
        POIDS_ACIER = CVErr(xlErrNum)
        Exit Function
    End If

    POIDS_ACIER = Round(((diametre_mm * diametre_mm) / 162#) * longueur_m * (1# + perte_pct / 100#), 3)
End Function

' Utilitaire prive : arrondi entier superieur sans dependance de langue
Private Function ArrondiSupEntier(ByVal valeur As Double) As Long
    Dim partie_entiere As Long
    partie_entiere = Int(valeur)
    If valeur > CDbl(partie_entiere) + 0.0000001 Then
        ArrondiSupEntier = partie_entiere + 1
    Else
        ArrondiSupEntier = partie_entiere
    End If
End Function

' =============================================================================
' 2. MACRO PRINCIPALE DE GENERATION DU CLASSEUR D'AVANT-METRE BTP
' =============================================================================
Public Sub Generer_Classeur_Metre_BTP()
    Dim wb As Workbook
    Dim prevCalc As XlCalculation
    Dim prevScreen As Boolean
    Dim prevAlerts As Boolean

    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevCalc = Application.Calculation

    On Error GoTo GestionErreur

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    ' Cree un nouveau classeur vierge dedie au projet
    Set wb = Workbooks.Add(xlWBATWorksheet)

    ' Renomme la feuille initiale avant de creer les autres onglets
    wb.Worksheets(1).Name = "1_Lineaires"

    ' Cree et structure les 6 onglets dans l'ordre chronologique BTP
    Call Creer_Onglet_1_Lineaires(wb)
    Call Creer_Onglet_2_Infrastructure(wb)
    Call Creer_Onglet_3_Superstructure(wb)
    Call Creer_Onglet_4_Aciers(wb)
    Call Creer_Onglet_5_Synthese_Materiaux(wb)
    Call Creer_Onglet_6_DQE_FCFA(wb)

    ' Retourne sur l'onglet maitre 1_Lineaires
    wb.Worksheets("1_Lineaires").Activate

    Application.Calculation = xlCalculationAutomatic
    Application.CalculateFullRebuild
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen

    MsgBox "Le classeur Modula Metre BTP v1.0 a ete genere avec succes !" & vbCrLf & vbCrLf & _
           "Onglets crees et chaines automatiquement :" & vbCrLf & _
           "  1. 1_Lineaires (Parametres & Lg HO/DO/AXE)" & vbCrLf & _
           "  2. 2_Infrastructure (Terrassements, Fondations, Dallage)" & vbCrLf & _
           "  3. 3_Superstructure (Poteaux, Murs, Poutres, Dalle, Escalier)" & vbCrLf & _
           "  4. 4_Aciers (Bordereau ferraillage HA6 a HA25)" & vbCrLf & _
           "  5. 5_Synthese_Materiaux (Bon de commande global)" & vbCrLf & _
           "  6. 6_DQE_FCFA (Devis Quantitatif et Estimatif en FCFA)" & vbCrLf & vbCrLf & _
           "Les cellules bleu clair sont modifiables. Les autres sont calculees automatiquement.", _
           vbInformation, "Modula Metre BTP v1.0"
    Exit Sub

GestionErreur:
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    MsgBox "Erreur lors de la generation du classeur : " & Err.Description & _
           " (Code " & Err.Number & ")", vbCritical, "Modula Metre BTP - Erreur"
End Sub

' =============================================================================
' 3. SOUS-MACROS INDIVIDUELLES PAR ONGLET
' =============================================================================

' -----------------------------------------------------------------------------
' ONGLET 1 : 1_Lineaires (Grand I - Bloc maitre centralise)
' -----------------------------------------------------------------------------
Public Sub Creer_Onglet_1_Lineaires(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = ObtenirOuCreerFeuille(wb, "1_Lineaires", 1)
    ws.Tab.Color = RGB(37, 99, 235) ' Bleu electrique

    Appliquer_Banniere ws, "A1:G2", _
        "I. LINEAIRES & PARAMETRES DU PROJET", _
        "Modula Metre BTP v1.0  |  Bloc maitre centralise (methode HO / DO / AXE et deduction des noeuds)"

    ' --- BLOC A : Parametres generaux ---
    Appliquer_Titre_Section ws, "A4:G4", "A. PARAMETRES GENERAUX DU PROJET"
    ws.Range("A5:D5").Value = Array("Designation du parametre", "Valeur", "Unite", "Remarque / Utilisation")
    ws.Range("E5:G5").Merge
    ws.Range("E5").Value = "Note technique"
    Style_EnTete_Tableau ws.Range("A5:G5")

    Dim params As Variant
    params = Array( _
        Array("Epaisseur murs exterieurs / soubassement", 0.2, "m", "Mur porteur / parpaing plein 20 cm", "Utilise pour Lg et soubassement"), _
        Array("Epaisseur murs elevation (facades & refends)", 0.15, "m", "Parpaing creux 15 cm", "Utilise dans 3_Superstructure"), _
        Array("Epaisseur cloisons interieures", 0.1, "m", "Parpaing creux 10 cm", "Cloisons de distribution"), _
        Array("Longueur d'un parpaing", 40, "cm", "Format standard 40 cm", "Parametre NB_PARPAINGS"), _
        Array("Hauteur d'un parpaing", 20, "cm", "Format standard 20 cm", "Parametre NB_PARPAINGS"), _
        Array("Epaisseur du joint mortier", 2, "cm", "Horizontal et vertical", "Parametre NB_PARPAINGS"), _
        Array("Taux de casse / perte parpaings", 5, "%", "Chutes et coupes", "Parametre NB_PARPAINGS"), _
        Array("Taux de perte / recouvrement aciers", 5, "%", "Longueurs d'ancrage", "Parametre POIDS_ACIER"), _
        Array("Coefficient de foisonnement des terres", 1.25, "coeff", "Deplacement en camion", "Evacuation des deblais"))

    Dim r As Long, i As Long
    For i = LBound(params) To UBound(params)
        r = 6 + i
        ws.Cells(r, 1).Value = params(i)(0)
        ws.Cells(r, 2).Value = params(i)(1)
        ws.Cells(r, 3).Value = params(i)(2)
        ws.Cells(r, 4).Value = params(i)(3)
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).Merge
        ws.Cells(r, 5).Value = params(i)(4)

        Style_Ligne_Standard ws.Range("A" & r & ":G" & r)
        Style_Cellule_Saisie ws.Cells(r, 2)
        ws.Cells(r, 3).HorizontalAlignment = xlCenter
    Next i

    ws.Range("B6:B8").NumberFormat = "0.00"
    ws.Range("B9:B13").NumberFormat = "0"
    ws.Range("B14").NumberFormat = "0.00"

    ' --- BLOC B : Calcul du Lineaire General (Lg) ---
    Appliquer_Titre_Section ws, "A16:G16", "B. CALCUL DU LINEAIRE GENERAL (Lg) - METHODE HO / DO / AXE"
    ws.Range("A17:D17").Value = Array("Parametre de calcul", "Valeur", "Unite", "Regle de calcul")
    ws.Range("E17:G17").Merge
    ws.Range("E17").Value = "Detail"
    Style_EnTete_Tableau ws.Range("A17:G17")

    ws.Cells(18, 1).Value = "Methode de saisie du perimetre"
    ws.Cells(18, 2).Value = "HO"
    ws.Cells(18, 3).Value = "choix"
    ws.Cells(18, 4).Value = "Liste : AXE, HO ou DO"
    ws.Range("E18:G18").Merge
    ws.Range("E18").Value = "HO = Hors-Oeuvre | DO = Dans-Oeuvre | AXE = a l'axe"

    ws.Cells(19, 1).Value = "Perimetre brut saisi (selon methode)"
    ws.Cells(19, 2).Value = 44#
    ws.Cells(19, 3).Value = "m"
    ws.Cells(19, 4).Value = "Mesure globale relevee sur plan"
    ws.Range("E19:G19").Merge
    ws.Range("E19").Value = "Exemple : batiment 12,00 m x 10,00 m"

    ws.Cells(20, 1).Value = "Nombre d'angles (somme algebrique)"
    ws.Cells(20, 2).Value = 4
    ws.Cells(20, 3).Value = "u"
    ws.Cells(20, 4).Value = "4 angles pour un rectangle simple"
    ws.Range("E20:G20").Merge
    ws.Range("E20").Value = "HO: L - n*e  |  DO: L + n*e  |  AXE: L"

    ws.Cells(21, 1).Value = "Epaisseur mur de reference (calcul Lg)"
    ws.Cells(21, 2).Formula = "=B6"
    ws.Cells(21, 3).Value = "m"
    ws.Cells(21, 4).Value = "Lien automatique vers epaisseur B6"
    ws.Range("E21:G21").Merge
    ws.Range("E21").Value = "Modifiable dans le bloc A ci-dessus"

    ws.Cells(22, 1).Value = "LINEAIRE GENERAL DEVELOPPE A L'AXE (Lg)"
    ws.Cells(22, 2).Formula = "=LONGUEUR_DEVELOPPEE(B19,B18,B21,B20)"
    ws.Cells(22, 3).Value = "m"
    ws.Cells(22, 4).Value = "Fonction LONGUEUR_DEVELOPPEE()"
    ws.Range("E22:G22").Merge
    ws.Range("E22").Value = "Reference maitre pour tous les onglets"

    For r = 18 To 21
        Style_Ligne_Standard ws.Range("A" & r & ":G" & r)
        ws.Cells(r, 3).HorizontalAlignment = xlCenter
    Next r
    Style_Cellule_Saisie ws.Range("B18:B20")
    ws.Range("B18").HorizontalAlignment = xlCenter
    ws.Range("B19").NumberFormat = "0.00"
    ws.Range("B20").NumberFormat = "0"
    ws.Range("B21").NumberFormat = "0.00"
    Style_Total_General ws.Range("A22:G22")
    ws.Range("B22").NumberFormat = "0.00"
    ws.Range("C22").HorizontalAlignment = xlCenter

    ' Validation de donnees (liste deroulante AXE,HO,DO)
    With ws.Range("B18").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="AXE,HO,DO"
        .IgnoreBlank = False
        .InCellDropdown = True
        .InputTitle = "Methode de mesure"
        .InputMessage = "Choisissez AXE, HO (Hors-Oeuvre) ou DO (Dans-Oeuvre)."
        .ErrorTitle = "Valeur invalide"
        .ErrorMessage = "Selectionnez AXE, HO ou DO dans la liste."
    End With

    ' --- BLOC C : Lineaires derives automatiquement ---
    Appliquer_Titre_Section ws, "A24:G24", "C. LINEAIRES DERIVES AUTOMATIQUEMENT (DEDUCTION DES NOEUDS)"
    ws.Range("A25:G25").Value = Array("Code", "Designation du lineaire", "Base (m)", "Deduction (m)", "Lineaire net (m)", "Unite", "Regle appliquee / Usage")
    Style_EnTete_Tableau ws.Range("A25:G25")

    ws.Range("A26:G26").Formula = Array("Lg_ref", "Lineaire general facades (a l'axe)", "=B22", 0, "=C26-D26", "m", "Repris directement du bloc B")
    ws.Range("A27:G27").Formula = Array("L_refend", "Murs de refend / porteurs interieurs (axe)", 18#, 0, "=C27-D27", "m", "Saisie directe des refends")
    ws.Range("A28:G28").Formula = Array("L_cloison", "Cloisons interieures legeres (10 cm)", 12#, 0, "=C28-D28", "m", "Utilise dans 3_Superstructure")
    ws.Range("A29:G29").Formula = Array("L_fouille", "Fouilles en rigole (deduc. emprise puits)", "=E26+E27", 6#, "=MAX(0,C29-D29)", "m", "Ex: 6 puits isoles x 1,00 m")
    ws.Range("A30:G30").Formula = Array("L_sem", "Beton de proprete & semelles filantes", "=E29", 0#, "=MAX(0,C30-D30)", "m", "Aligne sur L_fouille")
    ws.Range("A31:G31").Formula = Array("L_fond", "Murs de soubassement (deduc. amorces)", "=E26+E27", 2.4, "=MAX(0,C31-D31)", "m", "Ex: 12 amorces x 0,20 m")
    ws.Range("A32:G32").Formula = Array("L_longrine", "Longrines / chainage bas (deduc. poteaux)", "=E26+E27", 2.4, "=MAX(0,C32-D32)", "m", "Ex: 12 poteaux x 0,20 m")
    ws.Range("A33:G33").Formula = Array("L_elev", "Murs elevation facades & refends", "=E26+E27", 2.4, "=MAX(0,C33-D33)", "m", "Ex: 12 poteaux x 0,20 m")

    For r = 26 To 33
        Style_Ligne_Standard ws.Range("A" & r & ":G" & r)
        ws.Cells(r, 1).Font.Bold = True
        ws.Cells(r, 1).HorizontalAlignment = xlCenter
        ws.Cells(r, 5).Font.Bold = True
        ws.Cells(r, 6).HorizontalAlignment = xlCenter
        ws.Range("C" & r & ":E" & r).NumberFormat = "0.00"
    Next r

    ' Cellules modifiables en bleu clair
    Style_Cellule_Saisie ws.Range("C27:C28")
    Style_Cellule_Saisie ws.Range("D29:D33")
    ' Mise en valeur des lineaires nets
    ws.Range("E29:E33").Interior.Color = RGB(238, 242, 255)
    ws.Range("E29:E33").Font.Color = RGB(30, 58, 138)

    ' Legende rapide
    ws.Range("A35:G35").Merge
    ws.Range("A35").Value = "LEGENDE :  Cellules bleu clair = donnees modifiables par le metreur  |  Cellules blanches/grises = formules automatiques chainees vers les onglets 2 a 6."
    ws.Range("A35:G35").Font.Size = 9
    ws.Range("A35:G35").Font.Italic = True
    ws.Range("A35:G35").Interior.Color = RGB(241, 245, 249)
    ws.Range("A35:G35").Font.Color = RGB(71, 85, 105)
    ws.Range("A35:G35").Borders.LineStyle = xlContinuous
    ws.Range("A35:G35").Borders.Color = RGB(203, 213, 225)
    ws.Rows(35).RowHeight = 24

    ' Largeurs colonnes & mise en page
    ws.Columns("A").ColumnWidth = 34
    ws.Columns("B").ColumnWidth = 38
    ws.Columns("C").ColumnWidth = 13
    ws.Columns("D").ColumnWidth = 18
    ws.Columns("E").ColumnWidth = 17
    ws.Columns("F").ColumnWidth = 10
    ws.Columns("G").ColumnWidth = 32

    Configurer_Impression ws, xlLandscape, "A1:G35"
End Sub

' -----------------------------------------------------------------------------
' ONGLET 2 : 2_Infrastructure (Grand II - Fondations, remblais & dallage)
' -----------------------------------------------------------------------------
Public Sub Creer_Onglet_2_Infrastructure(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = ObtenirOuCreerFeuille(wb, "2_Infrastructure", 2)
    ws.Tab.Color = RGB(79, 70, 229) ' Indigo

    Appliquer_Banniere ws, "A1:N2", _
        "II. INFRASTRUCTURE & FONDATIONS", _
        "Terrassements, beton de proprete, semelles, amorces, soubassement, longrines, remblais et dallage  |  Relie a 1_Lineaires"

    ws.Range("A4:N4").Value = Array("Ref.", "Designation de l'ouvrage", "U", "Nb", "Long. (m)", "Larg./Ep. (m)", "Haut./Prof. (m)", _
                                    "Quantite", "Dosage (kg/m3)", "Ciment (sacs)", "Sable (m3)", "Gravier (m3)", "Parpaings (u)", "Eau (L)")
    Style_EnTete_Tableau ws.Range("A4:N4")

    ' --- II.1 TERRASSEMENTS ---
    Appliquer_Titre_Section ws, "A5:N5", "II.1  TERRASSEMENTS"
    ws.Range("A6:N6").Formula = Array("II.1.1", "Decapage terre vegetale (debord 0,50 m)", "m3", 1, 13#, 11#, 0.2, "=D6*E6*F6*G6", "-", 0, 0, 0, 0, 0)
    ws.Range("A7:N7").Formula = Array("II.1.2", "Fouilles en rigole (lie a L_fouille)", "m3", 1, "='1_Lineaires'!E29", 0.6, 1#, "=D7*E7*F7*G7", "-", 0, 0, 0, 0, 0)
    ws.Range("A8:N8").Formula = Array("II.1.3", "Fouilles en puits isoles", "m3", 6, 1#, 1#, 1.2, "=D8*E8*F8*G8", "-", 0, 0, 0, 0, 0)
    ws.Range("A9:N9").Formula = Array("", "Sous-total Fouilles (rigole + puits)", "m3", "", "", "", "", "=SUM(H7:H8)", "", 0, 0, 0, 0, 0)

    ' --- II.2 BETON DE PROPRETE & FONDATIONS ---
    Appliquer_Titre_Section ws, "A11:N11", "II.2  BETON DE PROPRETE, SEMELLES & AMORCES DE POTEAUX"
    ws.Range("A12:N12").Formula = Array("II.2.1", "Beton de proprete sous semelles filantes (+ debord)", "m3", 1, "='1_Lineaires'!E30", 0.7, 0.05, "=D12*E12*F12*G12", 150, "=DOSAGE_BETON(H12,I12,""ciment_sacs"")", "=DOSAGE_BETON(H12,I12,""sable_m3"")", "=DOSAGE_BETON(H12,I12,""gravier_m3"")", 0, "=DOSAGE_BETON(H12,I12,""eau_litres"")")
    ws.Range("A13:N13").Formula = Array("II.2.2", "Beton de proprete sous semelles isolees (+ debord)", "m3", 6, 1.1, 1.1, 0.05, "=D13*E13*F13*G13", 150, "=DOSAGE_BETON(H13,I13,""ciment_sacs"")", "=DOSAGE_BETON(H13,I13,""sable_m3"")", "=DOSAGE_BETON(H13,I13,""gravier_m3"")", 0, "=DOSAGE_BETON(H13,I13,""eau_litres"")")
    ws.Range("A14:N14").Formula = Array("II.2.3", "Semelles filantes en beton arme", "m3", 1, "='1_Lineaires'!E30", 0.6, 0.25, "=D14*E14*F14*G14", 300, "=DOSAGE_BETON(H14,I14,""ciment_sacs"")", "=DOSAGE_BETON(H14,I14,""sable_m3"")", "=DOSAGE_BETON(H14,I14,""gravier_m3"")", 0, "=DOSAGE_BETON(H14,I14,""eau_litres"")")
    ws.Range("A15:N15").Formula = Array("II.2.4", "Semelles isolees en beton arme", "m3", 6, 1#, 1#, 0.3, "=D15*E15*F15*G15", 300, "=DOSAGE_BETON(H15,I15,""ciment_sacs"")", "=DOSAGE_BETON(H15,I15,""sable_m3"")", "=DOSAGE_BETON(H15,I15,""gravier_m3"")", 0, "=DOSAGE_BETON(H15,I15,""eau_litres"")")
    ws.Range("A16:N16").Formula = Array("II.2.5", "Amorces de poteaux en beton arme", "m3", 12, 0.2, 0.2, 0.9, "=D16*E16*F16*G16", 350, "=DOSAGE_BETON(H16,I16,""ciment_sacs"")", "=DOSAGE_BETON(H16,I16,""sable_m3"")", "=DOSAGE_BETON(H16,I16,""gravier_m3"")", 0, "=DOSAGE_BETON(H16,I16,""eau_litres"")")
    ws.Range("A17:N17").Formula = Array("", "Sous-total Betons de fondation (enterres)", "m3", "", "", "", "", "=SUM(H12:H16)", "", "=SUM(J12:J16)", "=SUM(K12:K16)", "=SUM(L12:L16)", 0, "=SUM(N12:N16)")

    ' --- II.3 MURS DE SOUBASSEMENT ---
    Appliquer_Titre_Section ws, "A19:N19", "II.3  MURS DE SOUBASSEMENT / FONDATION (PARPAINGS PLEINS)"
    ws.Range("A20:N20").Formula = Array("II.3.1", "Soubassement en parpaings pleins ep. 20 cm (L_fond)", "m2", 1, "='1_Lineaires'!E31", "='1_Lineaires'!B6", 0.8, "=D20*E20*G20", 250, "=MORTIER_HOURDAGE(H20,F20*100,""ciment_sacs"")", "=MORTIER_HOURDAGE(H20,F20*100,""sable_m3"")", 0, "=NB_PARPAINGS(H20,'1_Lineaires'!B9,'1_Lineaires'!B10,'1_Lineaires'!B11,'1_Lineaires'!B12)", 0)
    ws.Range("A21:N21").Formula = Array("", "Volume geometrique soubassement (pour remblai)", "m3", "", "", "", "", "=H20*F20", "", 0, 0, 0, 0, 0)

    ' --- II.4 LONGRINES / CHAINAGE BAS ---
    Appliquer_Titre_Section ws, "A23:N23", "II.4  LONGRINES & CHAINAGE BAS"
    ws.Range("A24:N24").Formula = Array("II.4.1", "Longrines / chainage bas beton arme (L_longrine)", "m3", 1, "='1_Lineaires'!E32", 0.2, 0.25, "=D24*E24*F24*G24", 350, "=DOSAGE_BETON(H24,I24,""ciment_sacs"")", "=DOSAGE_BETON(H24,I24,""sable_m3"")", "=DOSAGE_BETON(H24,I24,""gravier_m3"")", 0, "=DOSAGE_BETON(H24,I24,""eau_litres"")")

    ' --- II.5 REMBLAIS, EVACUATION & DALLAGE ---
    Appliquer_Titre_Section ws, "A26:N26", "II.5  REMBLAIS, EVACUATION DES TERRES & DALLAGE"
    ws.Range("A27:N27").Formula = Array("II.5.1", "Remblai autour des fondations (V_fouilles - V_enterres)", "m3", 1, "-", "-", "-", "=MAX(0,H9-(H17+H21))", "-", 0, 0, 0, 0, 0)
    ws.Range("A28:N28").Formula = Array("II.5.2", "Remblai d'apport compacte sous dallage", "m3", 1, 11.6, 9.6, 0.25, "=D28*E28*F28*G28", "-", 0, 0, 0, 0, 0)
    ws.Range("A29:N29").Formula = Array("II.5.3", "Evacuation terres excedentaires (foisonnement x1,25)", "m3", 1, "-", "-", "-", "=(H6+MAX(0,H9-H27))*'1_Lineaires'!B14", "-", 0, 0, 0, 0, 0)
    ws.Range("A30:N30").Formula = Array("II.5.4", "Dallage beton sur terre-plein (ep. 10 cm)", "m3", 1, 11.6, 9.6, 0.1, "=D30*E30*F30*G30", 250, "=DOSAGE_BETON(H30,I30,""ciment_sacs"")", "=DOSAGE_BETON(H30,I30,""sable_m3"")", "=DOSAGE_BETON(H30,I30,""gravier_m3"")", 0, "=DOSAGE_BETON(H30,I30,""eau_litres"")")

    ' --- TOTAL INFRASTRUCTURE ---
    ws.Range("A32:N32").Formula = Array("", "TOTAL INFRASTRUCTURE (Betons + Materiaux)", "m3", "", "", "", "", "=H17+H24+H30", "", "=J17+J20+J24+J30", "=K17+K20+K24+K30", "=L17+L24+L30", "=M20", "=N17+N24+N30")

    ' Mise en forme des lignes
    Dim dataRows As Variant
    dataRows = Array(6, 7, 8, 12, 13, 14, 15, 16, 20, 24, 27, 28, 29, 30)
    Dim v As Variant
    For Each v In dataRows
        Style_Ligne_Standard ws.Range("A" & v & ":N" & v)
        ws.Cells(v, 1).HorizontalAlignment = xlCenter
        ws.Cells(v, 3).HorizontalAlignment = xlCenter
        ws.Cells(v, 9).HorizontalAlignment = xlCenter
    Next v

    Style_SousTotal ws.Range("A9:N9")
    Style_SousTotal ws.Range("A17:N17")
    Style_SousTotal ws.Range("A21:N21")
    Style_Total_General ws.Range("A32:N32")

    ' Cellules de saisie colorees
    Style_Cellule_Saisie ws.Range("D6:G6")
    Style_Cellule_Saisie ws.Range("D7:D7,F7:G7")
    Style_Cellule_Saisie ws.Range("D8:G8")
    Style_Cellule_Saisie ws.Range("D12:D12,F12:G12,I12:I12")
    Style_Cellule_Saisie ws.Range("D13:G13,I13:I13")
    Style_Cellule_Saisie ws.Range("D14:D14,F14:G14,I14:I14")
    Style_Cellule_Saisie ws.Range("D15:G15,I15:I15")
    Style_Cellule_Saisie ws.Range("D16:G16,I16:I16")
    Style_Cellule_Saisie ws.Range("D20:D20,G20:G20")
    Style_Cellule_Saisie ws.Range("D24:D24,F24:G24,I24:I24")
    Style_Cellule_Saisie ws.Range("D28:G28")
    Style_Cellule_Saisie ws.Range("D30:G30,I30:I30")

    ' Formats numeriques
    ws.Range("D6:D32").NumberFormat = "0"
    ws.Range("E6:H32").NumberFormat = "0.00"
    ws.Range("J6:L32").NumberFormat = "0.00"
    ws.Range("M6:M32").NumberFormat = "#,##0"
    ws.Range("N6:N32").NumberFormat = "#,##0"

    Dimensionner_Colonnes_Metre ws
    Configurer_Impression ws, xlLandscape, "A1:N32"
End Sub

' -----------------------------------------------------------------------------
' ONGLET 3 : 3_Superstructure (Grand III - Elevation)
' -----------------------------------------------------------------------------
Public Sub Creer_Onglet_3_Superstructure(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = ObtenirOuCreerFeuille(wb, "3_Superstructure", 3)
    ws.Tab.Color = RGB(139, 92, 246) ' Violet

    Appliquer_Banniere ws, "A1:N2", _
        "III. SUPERSTRUCTURE & ELEVATION", _
        "Poteaux, maconnerie parpaings creux, linteaux, raidisseurs, poutres, dalle pleine et escalier  |  Relie a 1_Lineaires"

    ws.Range("A4:N4").Value = Array("Ref.", "Designation de l'ouvrage", "U", "Nb", "Long. (m)", "Larg./Ep. (m)", "Haut./Ep. (m)", _
                                    "Quantite", "Dosage (kg/m3)", "Ciment (sacs)", "Sable (m3)", "Gravier (m3)", "Parpaings (u)", "Eau (L)")
    Style_EnTete_Tableau ws.Range("A4:N4")

    ' --- III.1 POTEAUX EN ELEVATION ---
    Appliquer_Titre_Section ws, "A5:N5", "III.1  POTEAUX EN ELEVATION"
    ws.Range("A6:N6").Formula = Array("III.1.1", "Poteaux en elevation beton arme (20x20 cm)", "m3", 12, 0.2, 0.2, 3#, "=D6*E6*F6*G6", 350, "=DOSAGE_BETON(H6,I6,""ciment_sacs"")", "=DOSAGE_BETON(H6,I6,""sable_m3"")", "=DOSAGE_BETON(H6,I6,""gravier_m3"")", 0, "=DOSAGE_BETON(H6,I6,""eau_litres"")")

    ' --- III.2 MACONNERIE EN ELEVATION ---
    Appliquer_Titre_Section ws, "A8:N8", "III.2  MACONNERIE EN ELEVATION (PARPAINGS CREUX 15 CM & CLOISONS 10 CM)"
    ws.Range("A9:N9").Formula = Array("III.2.1", "Surface brute murs facades & refends 15 cm (L_elev)", "m2", 1, "='1_Lineaires'!E33", "='1_Lineaires'!B7", 3#, "=D9*E9*G9", "-", 0, 0, 0, 0, 0)
    ws.Range("A10:N10").Formula = Array("III.2.2", "Deduction ouvertures facades (portes & fenetres)", "m2", -1, 18.5, "='1_Lineaires'!B7", 1#, "=D10*E10*G10", "-", 0, 0, 0, 0, 0)
    ws.Range("A11:N11").Formula = Array("III.2.3", "Deduction linteaux et raidisseurs incorpores", "m2", -1, 4.2, "='1_Lineaires'!B7", 1#, "=D11*E11*G11", "-", 0, 0, 0, 0, 0)
    ws.Range("A12:N12").Formula = Array("III.2.4", "SURFACE NETTE MURS 15 CM (parpaings creux)", "m2", "", "", "='1_Lineaires'!B7", "", "=MAX(0,SUM(H9:H11))", 250, "=MORTIER_HOURDAGE(H12,F12*100,""ciment_sacs"")", "=MORTIER_HOURDAGE(H12,F12*100,""sable_m3"")", 0, "=NB_PARPAINGS(H12,'1_Lineaires'!B9,'1_Lineaires'!B10,'1_Lineaires'!B11,'1_Lineaires'!B12)", 0)

    ws.Range("A13:N13").Formula = Array("III.2.5", "Surface brute cloisons interieures 10 cm (L_cloison)", "m2", 1, "='1_Lineaires'!E28", "='1_Lineaires'!B8", 3#, "=D13*E13*G13", "-", 0, 0, 0, 0, 0)
    ws.Range("A14:N14").Formula = Array("III.2.6", "Deduction portes interieures (cloisons)", "m2", -1, 5.04, "='1_Lineaires'!B8", 1#, "=D14*E14*G14", "-", 0, 0, 0, 0, 0)
    ws.Range("A15:N15").Formula = Array("III.2.7", "SURFACE NETTE CLOISONS 10 CM (parpaings creux)", "m2", "", "", "='1_Lineaires'!B8", "", "=MAX(0,SUM(H13:H14))", 250, "=MORTIER_HOURDAGE(H15,F15*100,""ciment_sacs"")", "=MORTIER_HOURDAGE(H15,F15*100,""sable_m3"")", 0, "=NB_PARPAINGS(H15,'1_Lineaires'!B9,'1_Lineaires'!B10,'1_Lineaires'!B11,'1_Lineaires'!B12)", 0)

    ' --- III.3 LINTEAUX & RAIDISSEURS ---
    Appliquer_Titre_Section ws, "A17:N17", "III.3  LINTEAUX (AVEC APPUIS) & RAIDISSEURS"
    ws.Range("A18:N18").Formula = Array("III.3.1", "Linteaux beton arme (ouverture + 2 x 0,20 m appuis)", "m3", 8, 1.8, 0.15, 0.2, "=D18*E18*F18*G18", 350, "=DOSAGE_BETON(H18,I18,""ciment_sacs"")", "=DOSAGE_BETON(H18,I18,""sable_m3"")", "=DOSAGE_BETON(H18,I18,""gravier_m3"")", 0, "=DOSAGE_BETON(H18,I18,""eau_litres"")")
    ws.Range("A19:N19").Formula = Array("III.3.2", "Raidisseurs verticaux beton arme (15x15 cm)", "m3", 4, 0.15, 0.15, 3#, "=D19*E19*F19*G19", 350, "=DOSAGE_BETON(H19,I19,""ciment_sacs"")", "=DOSAGE_BETON(H19,I19,""sable_m3"")", "=DOSAGE_BETON(H19,I19,""gravier_m3"")", 0, "=DOSAGE_BETON(H19,I19,""eau_litres"")")

    ' --- III.4 POUTRES & CHAINAGE HAUT ---
    Appliquer_Titre_Section ws, "A21:N21", "III.4  POUTRES & CHAINAGE HAUT"
    ws.Range("A22:N22").Formula = Array("III.4.1", "Chainage haut peripherique & refends (L_elev)", "m3", 1, "='1_Lineaires'!E33", 0.15, 0.25, "=D22*E22*F22*G22", 350, "=DOSAGE_BETON(H22,I22,""ciment_sacs"")", "=DOSAGE_BETON(H22,I22,""sable_m3"")", "=DOSAGE_BETON(H22,I22,""gravier_m3"")", 0, "=DOSAGE_BETON(H22,I22,""eau_litres"")")
    ws.Range("A23:N23").Formula = Array("III.4.2", "Poutres principales porteuses (20x40 cm)", "m3", 3, 5#, 0.2, 0.4, "=D23*E23*F23*G23", 350, "=DOSAGE_BETON(H23,I23,""ciment_sacs"")", "=DOSAGE_BETON(H23,I23,""sable_m3"")", "=DOSAGE_BETON(H23,I23,""gravier_m3"")", 0, "=DOSAGE_BETON(H23,I23,""eau_litres"")")

    ' --- III.5 DALLE PLEINE / PLANCHER ---
    Appliquer_Titre_Section ws, "A25:N25", "III.5  DALLE PLEINE / PLANCHER (DEDUCTION TREMIES)"
    ws.Range("A26:N26").Formula = Array("III.5.1", "Dalle pleine brute (ep. 15 cm)", "m3", 1, 12#, 10#, 0.15, "=D26*E26*F26*G26", "-", 0, 0, 0, 0, 0)
    ws.Range("A27:N27").Formula = Array("III.5.2", "Deduction tremie escalier / gaine technique", "m3", -1, 3#, 2.2, 0.15, "=D27*E27*F27*G27", "-", 0, 0, 0, 0, 0)
    ws.Range("A28:N28").Formula = Array("III.5.3", "VOLUME NET DALLE PLEINE / PLANCHER", "m3", "", "", "", "", "=MAX(0,SUM(H26:H27))", 350, "=DOSAGE_BETON(H28,I28,""ciment_sacs"")", "=DOSAGE_BETON(H28,I28,""sable_m3"")", "=DOSAGE_BETON(H28,I28,""gravier_m3"")", 0, "=DOSAGE_BETON(H28,I28,""eau_litres"")")

    ' --- III.6 ESCALIER ---
    Appliquer_Titre_Section ws, "A30:N30", "III.6  ESCALIER EN BETON ARME (PAILLASSE + MARCHES + PALIER)"
    ws.Range("A31:N31").Formula = Array("III.6.1", "Paillasse inclinee (longueur rampante)", "m3", 1, 3.8, 1.1, 0.15, "=D31*E31*F31*G31", 350, "=DOSAGE_BETON(H31,I31,""ciment_sacs"")", "=DOSAGE_BETON(H31,I31,""sable_m3"")", "=DOSAGE_BETON(H31,I31,""gravier_m3"")", 0, "=DOSAGE_BETON(H31,I31,""eau_litres"")")
    ws.Range("A32:N32").Formula = Array("III.6.2", "Marches (prisme triangulaire : 0,5 x g x h x larg.)", "m3", 16, 0.28, 1.1, 0.175, "=D32*0.5*E32*F32*G32", 350, "=DOSAGE_BETON(H32,I32,""ciment_sacs"")", "=DOSAGE_BETON(H32,I32,""sable_m3"")", "=DOSAGE_BETON(H32,I32,""gravier_m3"")", 0, "=DOSAGE_BETON(H32,I32,""eau_litres"")")
    ws.Range("A33:N33").Formula = Array("III.6.3", "Palier intermediaire / de repos", "m3", 1, 2.2, 1.1, 0.15, "=D33*E33*F33*G33", 350, "=DOSAGE_BETON(H33,I33,""ciment_sacs"")", "=DOSAGE_BETON(H33,I33,""sable_m3"")", "=DOSAGE_BETON(H33,I33,""gravier_m3"")", 0, "=DOSAGE_BETON(H33,I33,""eau_litres"")")

    ' --- TOTAL SUPERSTRUCTURE ---
    ws.Range("A35:N35").Formula = Array("", "TOTAL SUPERSTRUCTURE (Betons + Materiaux)", "m3", "", "", "", "", "=H6+H18+H19+H22+H23+H28+H31+H32+H33", "", "=SUM(J6,J12,J15,J18:J19,J22:J23,J28,J31:J33)", "=SUM(K6,K12,K15,K18:K19,K22:K23,K28,K31:K33)", "=SUM(L6,L18:L19,L22:L23,L28,L31:L33)", "=M12+M15", "=SUM(N6,N18:N19,N22:N23,N28,N31:N33)")

    Dim rowsStd As Variant
    rowsStd = Array(6, 9, 10, 11, 13, 14, 18, 19, 22, 23, 26, 27, 31, 32, 33)
    Dim v As Variant
    For Each v In rowsStd
        Style_Ligne_Standard ws.Range("A" & v & ":N" & v)
        ws.Cells(v, 1).HorizontalAlignment = xlCenter
        ws.Cells(v, 3).HorizontalAlignment = xlCenter
        ws.Cells(v, 9).HorizontalAlignment = xlCenter
    Next v

    Style_SousTotal ws.Range("A12:N12")
    Style_SousTotal ws.Range("A15:N15")
    Style_SousTotal ws.Range("A28:N28")
    Style_Total_General ws.Range("A35:N35")

    Style_Cellule_Saisie ws.Range("D6:G6,I6:I6")
    Style_Cellule_Saisie ws.Range("D9:D9,G9:G9")
    Style_Cellule_Saisie ws.Range("E10:E11")
    Style_Cellule_Saisie ws.Range("D13:D13,G13:G13")
    Style_Cellule_Saisie ws.Range("E14:E14")
    Style_Cellule_Saisie ws.Range("D18:G19,I18:I19")
    Style_Cellule_Saisie ws.Range("D22:D22,F22:G22,I22:I22")
    Style_Cellule_Saisie ws.Range("D23:G23,I23:I23")
    Style_Cellule_Saisie ws.Range("D26:G27")
    Style_Cellule_Saisie ws.Range("D31:G33,I31:I33")

    ws.Range("D6:D35").NumberFormat = "0"
    ws.Range("E6:H35").NumberFormat = "0.00"
    ws.Range("J6:L35").NumberFormat = "0.00"
    ws.Range("M6:M35").NumberFormat = "#,##0"
    ws.Range("N6:N35").NumberFormat = "#,##0"

    Dimensionner_Colonnes_Metre ws
    Configurer_Impression ws, xlLandscape, "A1:N35"
End Sub

' -----------------------------------------------------------------------------
' ONGLET 4 : 4_Aciers (Grand IV - Ferraillage HA6 a HA25)
' -----------------------------------------------------------------------------
Public Sub Creer_Onglet_4_Aciers(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = ObtenirOuCreerFeuille(wb, "4_Aciers", 4)
    ws.Tab.Color = RGB(14, 165, 233) ' Cyan / bleu acier

    Appliquer_Banniere ws, "A1:H2", _
        "IV. BORDEREAU DES ACIERS / FERRAILLAGE", _
        "Calcul automatique avec =POIDS_ACIER(d, L, perte%)  |  Taux de perte repris depuis 1_Lineaires!B13"

    ws.Range("A4:H4").Value = Array("Ref.", "Element / Ouvrage", "Position / Role", "Diametre (mm)", "Nb barres", "Long. unit. (m)", "Long. totale (m)", "Poids incl. perte (kg)")
    Style_EnTete_Tableau ws.Range("A4:H4")

    Dim aciers As Variant
    aciers = Array( _
        Array("IV.1", "Semelles filantes", "Aciers principaux (file)", 10, 4, 48.2), _
        Array("IV.2", "Semelles filantes", "Epingles de repartition", 8, 120, 0.75), _
        Array("IV.3", "Semelles isolees (6 u)", "Nappe inferieure X et Y", 12, 72, 1.15), _
        Array("IV.4", "Amorces poteaux (12 u)", "Fils verticaux", 12, 48, 1.6), _
        Array("IV.5", "Amorces poteaux (12 u)", "Cadres et etriers", 6, 72, 0.78), _
        Array("IV.6", "Longrines / Chainage bas", "Aciers longitudinaux", 10, 4, 58.8), _
        Array("IV.7", "Longrines / Chainage bas", "Cadres esp. 20 cm", 6, 294, 0.85), _
        Array("IV.8", "Dallage (treillis/barres)", "Quadrillage HA8 esp. 20 cm", 8, 108, 10.6), _
        Array("IV.9", "Poteaux elevation (12 u)", "Aciers porteurs verticaux", 14, 48, 3.6), _
        Array("IV.10", "Poteaux elevation (12 u)", "Cadres esp. 15 cm", 6, 240, 0.78), _
        Array("IV.11", "Linteaux & Raidisseurs", "Filants longitudinaux", 10, 24, 2.1), _
        Array("IV.12", "Poutres principales (3 u)", "Aciers inferieurs / chapeaux", 16, 15, 5.6), _
        Array("IV.13", "Chainage haut peripherique", "Aciers longitudinaux", 10, 4, 58.8), _
        Array("IV.14", "Dalle pleine / plancher", "Nappe porteuse principale", 20, 12, 6.2), _
        Array("IV.15", "Escalier (paillasse + palier)", "Aciers renforces appuis", 25, 4, 4.4))

    Dim i As Long, r As Long
    For i = LBound(aciers) To UBound(aciers)
        r = 5 + i
        ws.Cells(r, 1).Value = aciers(i)(0)
        ws.Cells(r, 2).Value = aciers(i)(1)
        ws.Cells(r, 3).Value = aciers(i)(2)
        ws.Cells(r, 4).Value = aciers(i)(3)
        ws.Cells(r, 5).Value = aciers(i)(4)
        ws.Cells(r, 6).Value = aciers(i)(5)
        ws.Cells(r, 7).Formula = "=E" & r & "*F" & r
        ws.Cells(r, 8).Formula = "=POIDS_ACIER(D" & r & ",G" & r & ",'1_Lineaires'!$B$13)"

        Style_Ligne_Standard ws.Range("A" & r & ":H" & r)
        ws.Cells(r, 1).HorizontalAlignment = xlCenter
        ws.Cells(r, 4).HorizontalAlignment = xlCenter
        Style_Cellule_Saisie ws.Range("D" & r & ":F" & r)
        ws.Cells(r, 4).NumberFormat = """HA""0"
        ws.Cells(r, 5).NumberFormat = "#,##0"
        ws.Cells(r, 6).NumberFormat = "0.00"
        ws.Cells(r, 7).NumberFormat = "#,##0.00"
        ws.Cells(r, 8).NumberFormat = "#,##0.00"
    Next i

    ' Totaux generaux du bordereau
    ws.Range("A20:F20").Merge
    ws.Range("A20").Value = "TOTAL GENERAL ACIERS (kg)"
    ws.Cells(20, 7).Formula = "=SUM(G5:G19)"
    ws.Cells(20, 8).Formula = "=SUM(H5:H19)"
    Style_Total_General ws.Range("A20:H20")
    ws.Cells(20, 7).NumberFormat = "#,##0.00"
    ws.Cells(20, 8).NumberFormat = "#,##0.00"

    ws.Range("A21:G21").Merge
    ws.Range("A21").Value = "TOTAL GENERAL ACIERS (tonnes)"
    ws.Cells(21, 8).Formula = "=H20/1000"
    Style_SousTotal ws.Range("A21:H21")
    ws.Cells(21, 8).NumberFormat = "0.000 ""t"""

    ' --- Recapitulatif par diametre (HA6 a HA25) ---
    Appliquer_Titre_Section ws, "A23:F23", "RECAPITULATIF DES ACIERS PAR DIAMETRE (HA6 A HA25)"
    ws.Range("A24:F24").Value = Array("Diametre", "Designation commerciale", "Long. totale (m)", "Poids (kg)", "Poids (t)", "Nb barres 12 m")
    Style_EnTete_Tableau ws.Range("A24:F24")

    Dim diams As Variant
    diams = Array(6, 8, 10, 12, 14, 16, 20, 25)
    For i = LBound(diams) To UBound(diams)
        r = 25 + i
        ws.Cells(r, 1).Value = diams(i)
        ws.Cells(r, 2).Value = "Fer haute adherence HA" & diams(i) & " (barre 12 m)"
        ws.Cells(r, 3).Formula = "=SUMIF($D$5:$D$19,A" & r & ",$G$5:$G$19)"
        ws.Cells(r, 4).Formula = "=SUMIF($D$5:$D$19,A" & r & ",$H$5:$H$19)"
        ws.Cells(r, 5).Formula = "=D" & r & "/1000"
        ws.Cells(r, 6).Formula = "=ROUNDUP(C" & r & "/12,0)"

        Style_Ligne_Standard ws.Range("A" & r & ":F" & r)
        ws.Cells(r, 1).HorizontalAlignment = xlCenter
        ws.Cells(r, 1).Font.Bold = True
        ws.Cells(r, 1).NumberFormat = """HA""0"
        ws.Cells(r, 3).NumberFormat = "#,##0.00"
        ws.Cells(r, 4).NumberFormat = "#,##0.00"
        ws.Cells(r, 5).NumberFormat = "0.000"
        ws.Cells(r, 6).NumberFormat = "#,##0"
    Next i

    ws.Range("A33:B33").Merge
    ws.Range("A33").Value = "TOTAL CONTROLE PAR DIAMETRE"
    ws.Cells(33, 3).Formula = "=SUM(C25:C32)"
    ws.Cells(33, 4).Formula = "=SUM(D25:D32)"
    ws.Cells(33, 5).Formula = "=SUM(E25:E32)"
    ws.Cells(33, 6).Formula = "=SUM(F25:F32)"
    Style_Total_General ws.Range("A33:F33")
    ws.Cells(33, 3).NumberFormat = "#,##0.00"
    ws.Cells(33, 4).NumberFormat = "#,##0.00"
    ws.Cells(33, 5).NumberFormat = "0.000"
    ws.Cells(33, 6).NumberFormat = "#,##0"

    ws.Columns("A").ColumnWidth = 11
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 28
    ws.Columns("D").ColumnWidth = 15
    ws.Columns("E").ColumnWidth = 13
    ws.Columns("F").ColumnWidth = 16
    ws.Columns("G").ColumnWidth = 17
    ws.Columns("H").ColumnWidth = 21

    Configurer_Impression ws, xlLandscape, "A1:H33"
End Sub

' -----------------------------------------------------------------------------
' ONGLET 5 : 5_Synthese_Materiaux (Grand V.1 - Bon de commande global)
' -----------------------------------------------------------------------------
Public Sub Creer_Onglet_5_Synthese_Materiaux(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = ObtenirOuCreerFeuille(wb, "5_Synthese_Materiaux", 5)
    ws.Tab.Color = RGB(16, 185, 129) ' Emeraude

    Appliquer_Banniere ws, "A1:E2", _
        "V.1  SYNTHESE DES MATERIAUX - BON DE COMMANDE GLOBAL", _
        "Consolidation automatique des quantites de ciment, sable, gravier, eau, parpaings et aciers"

    ' --- A. Ciment ---
    Appliquer_Titre_Section ws, "A4:E4", "A. CIMENT (SACS DE 50 KG) - VENTILE PAR LOT"
    ws.Range("A5:E5").Value = Array("Lot / Poste", "Origine onglet", "Quantite exacte", "Unite", "A commander (arr. sup.)")
    Style_EnTete_Tableau ws.Range("A5:E5")

    ws.Range("A6:E6").Formula = Array("Beton de proprete, semelles & amorces", "2_Infrastructure (II.2)", "='2_Infrastructure'!J17", "sacs 50 kg", "=ROUNDUP(C6,0)")
    ws.Range("A7:E7").Formula = Array("Mortier hourdage soubassement (20 cm)", "2_Infrastructure (II.3)", "='2_Infrastructure'!J20", "sacs 50 kg", "=ROUNDUP(C7,0)")
    ws.Range("A8:E8").Formula = Array("Longrines & dallage sur terre-plein", "2_Infrastructure (II.4-II.5)", "='2_Infrastructure'!J24+'2_Infrastructure'!J30", "sacs 50 kg", "=ROUNDUP(C8,0)")
    ws.Range("A9:E9").Formula = Array("Betons superstructure (poteaux, poutres, dalle, escalier)", "3_Superstructure (III.1-III.6)", "='3_Superstructure'!J35-('3_Superstructure'!J12+'3_Superstructure'!J15)", "sacs 50 kg", "=ROUNDUP(C9,0)")
    ws.Range("A10:E10").Formula = Array("Mortier hourdage elevation & cloisons (15 & 10 cm)", "3_Superstructure (III.2)", "='3_Superstructure'!J12+'3_Superstructure'!J15", "sacs 50 kg", "=ROUNDUP(C10,0)")
    ws.Range("A11:E11").Formula = Array("TOTAL CIMENT (SACS DE 50 KG)", "Tous lots", "=SUM(C6:C10)", "sacs 50 kg", "=ROUNDUP(C11,0)")

    Dim r As Long
    For r = 6 To 10
        Style_Ligne_Standard ws.Range("A" & r & ":E" & r)
        ws.Cells(r, 4).HorizontalAlignment = xlCenter
        ws.Cells(r, 3).NumberFormat = "#,##0.00"
        ws.Cells(r, 5).NumberFormat = "#,##0"
    Next r
    Style_Total_General ws.Range("A11:E11")
    ws.Cells(11, 3).NumberFormat = "#,##0.00"
    ws.Cells(11, 4).HorizontalAlignment = xlCenter
    ws.Cells(11, 5).NumberFormat = "#,##0"

    ' --- B. Granulats & Eau ---
    Appliquer_Titre_Section ws, "A13:E13", "B. GRANULATS (SABLE, GRAVIER) & EAU DE GACHAGE"
    ws.Range("A14:E14").Value = Array("Materiau", "Origine", "Quantite exacte", "Unite", "Observation")
    Style_EnTete_Tableau ws.Range("A14:E14")

    ws.Range("A15:E15").Formula = Array("Sable propre (betons + mortiers)", "Infra + Superstructure", "='2_Infrastructure'!K32+'3_Superstructure'!K35", "m3", "Prevoir +5% marge livraison")
    ws.Range("A16:E16").Formula = Array("Gravier concasse (betons)", "Infra + Superstructure", "='2_Infrastructure'!L32+'3_Superstructure'!L35", "m3", "Granularite 5/15 ou 15/25")
    ws.Range("A17:E17").Formula = Array("Eau de gachage propre", "Infra + Superstructure", "='2_Infrastructure'!N32+'3_Superstructure'!N35", "L", "=ROUND(C17/1000,2)&"" m3 environ""")
    For r = 15 To 17
        Style_Ligne_Standard ws.Range("A" & r & ":E" & r)
        ws.Cells(r, 4).HorizontalAlignment = xlCenter
    Next r
    ws.Range("C15:C16").NumberFormat = "#,##0.00"
    ws.Cells(17, 3).NumberFormat = "#,##0"

    ' --- C. Parpaings ---
    Appliquer_Titre_Section ws, "A19:E19", "C. PARPAINGS (JOINTS 2 CM & PERTE 5% INCLUS)"
    ws.Range("A20:E20").Value = Array("Type de parpaing", "Usage / Epaisseur", "Quantite", "Unite", "Origine")
    Style_EnTete_Tableau ws.Range("A20:E20")

    ws.Range("A21:E21").Formula = Array("Parpaings pleins 20 x 20 x 40 cm", "Soubassement / Fondation", "='2_Infrastructure'!M20", "blocs", "2_Infrastructure (II.3.1)")
    ws.Range("A22:E22").Formula = Array("Parpaings creux 15 x 20 x 40 cm", "Facades & Refends", "='3_Superstructure'!M12", "blocs", "3_Superstructure (III.2.4)")
    ws.Range("A23:E23").Formula = Array("Parpaings creux 10 x 20 x 40 cm", "Cloisons interieures", "='3_Superstructure'!M15", "blocs", "3_Superstructure (III.2.7)")
    ws.Range("A24:E24").Formula = Array("TOTAL GENERAL PARPAINGS", "Tous types confondus", "=SUM(C21:C23)", "blocs", "Bon de commande global")
    For r = 21 To 23
        Style_Ligne_Standard ws.Range("A" & r & ":E" & r)
        ws.Cells(r, 3).NumberFormat = "#,##0"
        ws.Cells(r, 4).HorizontalAlignment = xlCenter
    Next r
    Style_Total_General ws.Range("A24:E24")
    ws.Cells(24, 3).NumberFormat = "#,##0"
    ws.Cells(24, 4).HorizontalAlignment = xlCenter

    ' --- D. Aciers ---
    Appliquer_Titre_Section ws, "A26:E26", "D. ACIERS POUR BETON ARME (HA6 A HA25)"
    ws.Range("A27:E27").Value = Array("Designation", "Detail", "Quantite", "Unite", "Equivalent barres 12 m")
    Style_EnTete_Tableau ws.Range("A27:E27")

    ws.Range("A28:E28").Formula = Array("Aciers haute adherence (total)", "Incl. perte / recouvrement", "='4_Aciers'!H20", "kg", "='4_Aciers'!F33")
    ws.Range("A29:E29").Formula = Array("Aciers haute adherence (tonnes)", "Equivalent tonnage", "='4_Aciers'!H21", "t", "='4_Aciers'!F33")
    Style_Total_General ws.Range("A28:E28")
    Style_SousTotal ws.Range("A29:E29")
    ws.Cells(28, 3).NumberFormat = "#,##0.00"
    ws.Cells(28, 4).HorizontalAlignment = xlCenter
    ws.Cells(28, 5).NumberFormat = "#,##0 ""barres"""
    ws.Cells(29, 3).NumberFormat = "0.000"
    ws.Cells(29, 4).HorizontalAlignment = xlCenter
    ws.Cells(29, 5).NumberFormat = "#,##0 ""barres"""

    ws.Columns("A").ColumnWidth = 44
    ws.Columns("B").ColumnWidth = 28
    ws.Columns("C").ColumnWidth = 18
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 26

    Configurer_Impression ws, xlLandscape, "A1:E29"
End Sub

' -----------------------------------------------------------------------------
' ONGLET 6 : 6_DQE_FCFA (Grand V.2 - Devis Quantitatif et Estimatif en FCFA)
' -----------------------------------------------------------------------------
Public Sub Creer_Onglet_6_DQE_FCFA(ByVal wb As Workbook)
    Dim ws As Worksheet
    Set ws = ObtenirOuCreerFeuille(wb, "6_DQE_FCFA", 6)
    ws.Tab.Color = RGB(245, 158, 11) ' Ambre

    Appliquer_Banniere ws, "A1:F2", _
        "V.2  DEVIS QUANTITATIF ET ESTIMATIF (DQE - FCFA)", _
        "Quantites liees automatiquement aux onglets 2 a 4  |  Saisissez vos Prix Unitaires en FCFA dans la colonne bleue E"

    ws.Range("A4:F4").Value = Array("N°", "Designation des travaux", "Unite", "Quantite", "Prix Unitaire (FCFA)", "Montant HT (FCFA)")
    Style_EnTete_Tableau ws.Range("A4:F4")

    ' --- LOT I : TERRASSEMENT ---
    Appliquer_Titre_Section ws, "A5:F5", "LOT I  -  TERRASSEMENT"
    ws.Range("A6:F6").Formula = Array("1.1", "Decapage de la terre vegetale", "m3", "='2_Infrastructure'!H6", "", "=D6*N(E6)")
    ws.Range("A7:F7").Formula = Array("1.2", "Fouilles en rigole", "m3", "='2_Infrastructure'!H7", "", "=D7*N(E7)")
    ws.Range("A8:F8").Formula = Array("1.3", "Fouilles en puits isoles", "m3", "='2_Infrastructure'!H8", "", "=D8*N(E8)")
    ws.Range("A9:F9").Formula = Array("1.4", "Remblai compacte autour des fondations", "m3", "='2_Infrastructure'!H27", "", "=D9*N(E9)")
    ws.Range("A10:F10").Formula = Array("1.5", "Remblai d'apport sous dallage", "m3", "='2_Infrastructure'!H28", "", "=D10*N(E10)")
    ws.Range("A11:F11").Formula = Array("1.6", "Evacuation des terres excedentaires (foisonnees)", "m3", "='2_Infrastructure'!H29", "", "=D11*N(E11)")
    ws.Range("A12:F12").Formula = Array("", "SOUS-TOTAL LOT I - TERRASSEMENT", "", "", "", "=SUM(F6:F11)")

    ' --- LOT II : INFRASTRUCTURE ---
    Appliquer_Titre_Section ws, "A14:F14", "LOT II  -  INFRASTRUCTURE & FONDATIONS"
    ws.Range("A15:F15").Formula = Array("2.1", "Beton de proprete dose a 150 kg/m3", "m3", "='2_Infrastructure'!H12+'2_Infrastructure'!H13", "", "=D15*N(E15)")
    ws.Range("A16:F16").Formula = Array("2.2", "Semelles filantes en beton arme (300 kg/m3)", "m3", "='2_Infrastructure'!H14", "", "=D16*N(E16)")
    ws.Range("A17:F17").Formula = Array("2.3", "Semelles isolees en beton arme (300 kg/m3)", "m3", "='2_Infrastructure'!H15", "", "=D17*N(E17)")
    ws.Range("A18:F18").Formula = Array("2.4", "Amorces de poteaux en beton arme (350 kg/m3)", "m3", "='2_Infrastructure'!H16", "", "=D18*N(E18)")
    ws.Range("A19:F19").Formula = Array("2.5", "Murs de soubassement parpaings pleins 20 cm", "m2", "='2_Infrastructure'!H20", "", "=D19*N(E19)")
    ws.Range("A20:F20").Formula = Array("2.6", "Longrines / chainage bas en BA (350 kg/m3)", "m3", "='2_Infrastructure'!H24", "", "=D20*N(E20)")
    ws.Range("A21:F21").Formula = Array("2.7", "Dallage beton ep. 10 cm (250 kg/m3)", "m3", "='2_Infrastructure'!H30", "", "=D21*N(E21)")
    ws.Range("A22:F22").Formula = Array("", "SOUS-TOTAL LOT II - INFRASTRUCTURE", "", "", "", "=SUM(F15:F21)")

    ' --- LOT III : SUPERSTRUCTURE ---
    Appliquer_Titre_Section ws, "A24:F24", "LOT III  -  SUPERSTRUCTURE & ELEVATION"
    ws.Range("A25:F25").Formula = Array("3.1", "Poteaux en elevation en BA (350 kg/m3)", "m3", "='3_Superstructure'!H6", "", "=D25*N(E25)")
    ws.Range("A26:F26").Formula = Array("3.2", "Maconnerie elevation parpaings creux 15 cm", "m2", "='3_Superstructure'!H12", "", "=D26*N(E26)")
    ws.Range("A27:F27").Formula = Array("3.3", "Cloisons interieures parpaings creux 10 cm", "m2", "='3_Superstructure'!H15", "", "=D27*N(E27)")
    ws.Range("A28:F28").Formula = Array("3.4", "Linteaux et raidisseurs en BA (350 kg/m3)", "m3", "='3_Superstructure'!H18+'3_Superstructure'!H19", "", "=D28*N(E28)")
    ws.Range("A29:F29").Formula = Array("3.5", "Chainage haut et poutres en BA (350 kg/m3)", "m3", "='3_Superstructure'!H22+'3_Superstructure'!H23", "", "=D29*N(E29)")
    ws.Range("A30:F30").Formula = Array("3.6", "Dalle pleine / plancher en BA (350 kg/m3)", "m3", "='3_Superstructure'!H28", "", "=D30*N(E30)")
    ws.Range("A31:F31").Formula = Array("3.7", "Escalier complet (paillasse, marches, palier)", "m3", "='3_Superstructure'!H31+'3_Superstructure'!H32+'3_Superstructure'!H33", "", "=D31*N(E31)")
    ws.Range("A32:F32").Formula = Array("", "SOUS-TOTAL LOT III - SUPERSTRUCTURE", "", "", "", "=SUM(F25:F31)")

    ' --- LOT IV : ACIERS ---
    Appliquer_Titre_Section ws, "A34:F34", "LOT IV  -  ACIERS / FERRAILLAGE"
    ws.Range("A35:F35").Formula = Array("4.1", "Aciers haute adherence HA6 et HA8", "kg", "='4_Aciers'!D25+'4_Aciers'!D26", "", "=D35*N(E35)")
    ws.Range("A36:F36").Formula = Array("4.2", "Aciers haute adherence HA10 et HA12", "kg", "='4_Aciers'!D27+'4_Aciers'!D28", "", "=D36*N(E36)")
    ws.Range("A37:F37").Formula = Array("4.3", "Aciers haute adherence HA14 et HA16", "kg", "='4_Aciers'!D29+'4_Aciers'!D30", "", "=D37*N(E37)")
    ws.Range("A38:F38").Formula = Array("4.4", "Aciers haute adherence HA20 et HA25", "kg", "='4_Aciers'!D31+'4_Aciers'!D32", "", "=D38*N(E38)")
    ws.Range("A39:F39").Formula = Array("", "SOUS-TOTAL LOT IV - ACIERS", "", "", "", "=SUM(F35:F38)")

    ' --- RECAPITULATIF FINANCIER ---
    ws.Range("A41:E41").Merge
    ws.Range("A41").Value = "TOTAL GENERAL HORS TAXES (FCFA)"
    ws.Cells(41, 6).Formula = "=F12+F22+F32+F39"

    ws.Range("A42:D42").Merge
    ws.Range("A42").Value = "TVA applicable (taux modifiable, ex: 18% UEMOA)"
    ws.Cells(42, 5).Value = 0.18
    ws.Cells(42, 6).Formula = "=F41*E42"

    ws.Range("A43:E43").Merge
    ws.Range("A43").Value = "TOTAL GENERAL T.T.C. (FCFA)"
    ws.Cells(43, 6).Formula = "=F41+F42"

    ' Style lignes articles
    Dim lotRows As Variant
    lotRows = Array(6, 7, 8, 9, 10, 11, 15, 16, 17, 18, 19, 20, 21, 25, 26, 27, 28, 29, 30, 31, 35, 36, 37, 38)
    Dim v As Variant
    For Each v In lotRows
        Style_Ligne_Standard ws.Range("A" & v & ":F" & v)
        ws.Cells(v, 1).HorizontalAlignment = xlCenter
        ws.Cells(v, 3).HorizontalAlignment = xlCenter
        Style_Cellule_Saisie ws.Cells(v, 5)
        ws.Cells(v, 4).NumberFormat = "#,##0.00"
        ws.Cells(v, 5).NumberFormat = "#,##0"
        ws.Cells(v, 6).NumberFormat = "#,##0"
    Next v

    Style_SousTotal ws.Range("A12:F12")
    Style_SousTotal ws.Range("A22:F22")
    Style_SousTotal ws.Range("A32:F32")
    Style_SousTotal ws.Range("A39:F39")
    ws.Range("F12,F22,F32,F39").NumberFormat = "#,##0 ""FCFA"""

    Style_SousTotal ws.Range("A41:F41")
    ws.Cells(41, 6).NumberFormat = "#,##0 ""FCFA"""

    Style_Ligne_Standard ws.Range("A42:F42")
    Style_Cellule_Saisie ws.Cells(42, 5)
    ws.Cells(42, 5).NumberFormat = "0%"
    ws.Cells(42, 6).NumberFormat = "#,##0 ""FCFA"""

    Style_Total_General ws.Range("A43:F43")
    ws.Cells(43, 6).NumberFormat = "#,##0 ""FCFA"""

    ws.Columns("A").ColumnWidth = 8
    ws.Columns("B").ColumnWidth = 48
    ws.Columns("C").ColumnWidth = 10
    ws.Columns("D").ColumnWidth = 15
    ws.Columns("E").ColumnWidth = 20
    ws.Columns("F").ColumnWidth = 24

    Configurer_Impression ws, xlPortrait, "A1:F43"
End Sub

' =============================================================================
' 4. UTILITAIRES DE MISE EN FORME & GESTION DES FEUILLES
' =============================================================================
Private Function ObtenirOuCreerFeuille(ByVal wb As Workbook, ByVal nomFeuille As String, ByVal position As Long) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(nomFeuille)
    On Error GoTo 0

    If ws Is Nothing Then
        If wb.Worksheets.Count >= position Then
            Set ws = wb.Worksheets.Add(After:=wb.Worksheets(position - 1))
        Else
            Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        End If
        ws.Name = nomFeuille
    End If

    ws.Cells.Clear
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    Set ObtenirOuCreerFeuille = ws
End Function

Private Sub Appliquer_Banniere(ByVal ws As Worksheet, ByVal plage As String, ByVal titre As String, ByVal sousTitre As String)
    Dim rng As Range
    Set rng = ws.Range(plage)
    Dim premiereCol As Long, derniereCol As Long
    premiereCol = rng.Column
    derniereCol = rng.Column + rng.Columns.Count - 1

    ws.Range(ws.Cells(1, premiereCol), ws.Cells(1, derniereCol)).Merge
    ws.Range(ws.Cells(2, premiereCol), ws.Cells(2, derniereCol)).Merge

    With ws.Cells(1, premiereCol)
        .Value = titre
        .Font.Name = "Calibri"
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With

    With ws.Cells(2, premiereCol)
        .Value = sousTitre
        .Font.Name = "Calibri"
        .Font.Size = 9.5
        .Font.Italic = True
        .Font.Color = RGB(199, 210, 254)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With

    rng.Interior.Color = RGB(15, 23, 42) ' Bleu nuit elegant
    ws.Rows(1).RowHeight = 30
    ws.Rows(2).RowHeight = 20
    ws.Rows(3).RowHeight = 10
End Sub

Private Sub Appliquer_Titre_Section(ByVal ws As Worksheet, ByVal plage As String, ByVal texte As String)
    Dim rng As Range
    Set rng = ws.Range(plage)
    rng.Merge
    With rng
        .Value = texte
        .Font.Bold = True
        .Font.Size = 10.5
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(37, 99, 235) ' Bleu electrique
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    rng.RowHeight = 22
End Sub

Private Sub Style_EnTete_Tableau(ByVal rng As Range)
    With rng
        .Font.Bold = True
        .Font.Size = 9.5
        .Font.Color = RGB(226, 232, 240)
        .Interior.Color = RGB(30, 41, 59)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(71, 85, 105)
    End With
    rng.RowHeight = 26
End Sub

Private Sub Style_Ligne_Standard(ByVal rng As Range)
    With rng
        .Interior.Color = RGB(255, 255, 255)
        .Font.Color = RGB(15, 23, 42)
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(226, 232, 240)
    End With
    rng.RowHeight = 20
End Sub

Private Sub Style_Cellule_Saisie(ByVal rng As Range)
    With rng
        .Interior.Color = RGB(219, 234, 254) ' Bleu tres clair = saisie utilisateur
        .Font.Color = RGB(30, 64, 175)
        .Font.Bold = True
    End With
End Sub

Private Sub Style_SousTotal(ByVal rng As Range)
    With rng
        .Interior.Color = RGB(241, 245, 249)
        .Font.Color = RGB(15, 23, 42)
        .Font.Bold = True
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(148, 163, 184)
        .Borders(xlEdgeTop).Weight = xlMedium
    End With
    rng.RowHeight = 22
End Sub

Private Sub Style_Total_General(ByVal rng As Range)
    With rng
        .Interior.Color = RGB(237, 233, 254) ' Violet doux Modula
        .Font.Color = RGB(76, 29, 149)
        .Font.Bold = True
        .Font.Size = 10.5
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(139, 92, 246)
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With
    rng.RowHeight = 25
End Sub

Private Sub Dimensionner_Colonnes_Metre(ByVal ws As Worksheet)
    ws.Columns("A").ColumnWidth = 9
    ws.Columns("B").ColumnWidth = 44
    ws.Columns("C").ColumnWidth = 7
    ws.Columns("D").ColumnWidth = 7
    ws.Columns("E").ColumnWidth = 11
    ws.Columns("F").ColumnWidth = 11
    ws.Columns("G").ColumnWidth = 11
    ws.Columns("H").ColumnWidth = 12
    ws.Columns("I").ColumnWidth = 11
    ws.Columns("J").ColumnWidth = 12
    ws.Columns("K").ColumnWidth = 11
    ws.Columns("L").ColumnWidth = 11
    ws.Columns("M").ColumnWidth = 12
    ws.Columns("N").ColumnWidth = 10
End Sub

Private Sub Configurer_Impression(ByVal ws As Worksheet, ByVal orientation As XlPageOrientation, ByVal zoneImpression As String)
    On Error Resume Next
    With ws.PageSetup
        .Orientation = orientation
        .PaperSize = xlPaperA4
        .PrintArea = zoneImpression
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .LeftMargin = Application.CentimetersToPoints(1)
        .RightMargin = Application.CentimetersToPoints(1)
        .TopMargin = Application.CentimetersToPoints(1.2)
        .BottomMargin = Application.CentimetersToPoints(1.2)
    End With
    ActiveWindow.DisplayGridlines = True
    On Error GoTo 0
End Sub
