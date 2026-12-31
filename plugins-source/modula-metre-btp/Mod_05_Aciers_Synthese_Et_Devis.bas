Attribute VB_Name = "Mod_05_Aciers_Synthese_Et_Devis"
Option Explicit

' ==============================================================================
' MODULA METRE BTP v2.0 — MODULE 5 : ACIERS, SYNTHESE ET DEVIS ADAPTATIFS
' Regle absolue : Aucune abreviation et liaison dynamique aux postes actifs.
' ==============================================================================

Public Sub LancerGenerationCompleteDepuisAssistant()
    Application.ScreenUpdating = False
    
    LireConfigurationDepuisAssistant
    GenererFeuilleLineairesEtNoeuds
    
    ' Masque la ligne de voiles en elevation si l'utilisateur a choisi Non
    If Not ConfigurationActive.PresenceVoilesBetonArme Then
        ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds").Rows(32).Hidden = True
        ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds").Rows(51).Hidden = True
    End If
    ' Masque la ligne de voiles sous-sol s'il n'y a aucun sous-sol
    If ConfigurationActive.NombreNiveauxSousSolEnterres = 0 Then
        ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds").Rows(52).Hidden = True
    End If
    
    GenererFeuillesOuvrages
    GenererFeuilleAciers
    GenererFeuilleSyntheseMateriaux
    GenererFeuilleDevisQuantitatif
    
    AppliquerThemeArchitecteSansBleu

    
    ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds").Activate
    Application.ScreenUpdating = True
    
    MsgBox "Generation terminee avec succes ! Les tableaux ont ete construits sur mesure selon le nombre d'etages superieurs, de sous-sols et la mezzanine.", vbInformation, "Modula Metre BTP v2.0"
End Sub

Private Sub SupprimerOnglet(ByVal nom As String)
    Dim f As Worksheet
    Application.DisplayAlerts = False
    For Each f In ThisWorkbook.Worksheets
        If f.Name = nom Then
            f.Delete
            Exit For
        End If
    Next f
    Application.DisplayAlerts = True
End Sub

Public Sub GenererFeuilleAciers()
    SupprimerOnglet "4_Aciers_Ferraillage"
    Dim fAcier As Worksheet
    Set fAcier = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("3_Superstructure"))
    fAcier.Name = "4_Aciers_Ferraillage"
    
    With fAcier
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 11
        
        .Range("B2:J2").Merge
        .Range("B2").Value = "IV. ACIERS ET FERRAILLAGE — BORDEREAU DETAILLE AVEC RECOUVREMENTS AUTOMATIQUES"
        .Range("B2").Font.Size = 14
        .Range("B2").Font.Bold = True
        .Range("B2").Font.Color = RGB(255, 255, 255)
        .Range("B2:J2").Interior.Color = RGB(24, 58, 90)
        .Rows(2).RowHeight = 30
        
        Dim ligne As Long
        ligne = 4
        
        .Range("B" & ligne).Value = "Ouvrage en beton arme"
        .Range("C" & ligne).Value = "Role et position des armatures"
        .Range("D" & ligne).Value = "Diametre (mm)"
        .Range("E" & ligne).Value = "Nombre d'elements"
        .Range("F" & ligne).Value = "Barres par element"
        .Range("G" & ligne).Value = "Longueur unitaire (m)"
        .Range("H" & ligne).Value = "Recouvrement auto"
        .Range("I" & ligne).Value = "Poids total avec chutes (kg)"
        .Range("J" & ligne).Value = "Observations techniques"
        
        With .Range("B" & ligne & ":J" & ligne)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(47, 85, 151)
            .RowHeight = 26
        End With
        ligne = ligne + 1
        
        Dim lDeb As Long, lFin As Long
        lDeb = ligne
        
        If LigneSemelleIso > 0 Then
            AjouterLigneAcier fAcier, ligne, "Semelles isolees", "Quadrillage inferieur deux sens", 12, "='2_Infrastructure'!D" & LigneSemelleIso, 14, 1.4, "Oui", "Chainage automatique avec les semelles isolees"
        End If
        
        If LigneSemelleFil > 0 Then
            AjouterLigneAcier fAcier, ligne, "Semelles filantes", "Aciers longitudinaux continus", 10, 1, 4, "='1_Lineaires_Et_Noeuds'!E46", "Oui", "Recouvrement 40 diametres calcule tous les 12 m"
            AjouterLigneAcier fAcier, ligne, "Semelles filantes", "Epingles et armatures transversales", 8, 1, "=ROUND('1_Lineaires_Et_Noeuds'!E46/0.20, 0)", 0.7, "Non", "Espacement courant 20 centimetres"
        End If
        
        If LigneRadier > 0 Then
            AjouterLigneAcier fAcier, ligne, "Radier general", "Double nappe inferieure et superieure", 12, 1, 110, 12#, "Oui", "Double quadrillage du radier general"
        End If
        
        AjouterLigneAcier fAcier, ligne, "Amorces de poteaux", "Barres longitudinales avec attentes", 12, "='2_Infrastructure'!D" & LigneAmorce, 4, 1.45, "Non", "Attentes de recouvrement incluses"
        AjouterLigneAcier fAcier, ligne, "Amorces de poteaux", "Cadres transversaux", 6, "='2_Infrastructure'!D" & LigneAmorce, 6, 0.72, "Non", "Espacement 15 centimetres"
        
        If LigneVoileSousSol > 0 Then
            AjouterLigneAcier fAcier, ligne, "Voiles de sous-sol", "Double treillis de soutenement contre terre", 12, "='2_Infrastructure'!D" & LigneVoileSousSol, 140, 3.1, "Non", "Armatures verticales et horizontales de soutenement"
        End If
        
        If LignePoteauSousSol > 0 Then
            AjouterLigneAcier fAcier, ligne, "Poteaux de sous-sol", "Barres longitudinales et cadres", 14, "='2_Infrastructure'!D" & LignePoteauSousSol, 4, 3.2, "Non", "Poteaux des niveaux enterres"
        End If
        
        If LignePlancherSousSol > 0 Then
            AjouterLigneAcier fAcier, ligne, "Planchers de sous-sol", "Double nappe de dalle haute sous-sol", 10, "='2_Infrastructure'!D" & LignePlancherSousSol, 180, 11.6, "Non", "Dalle pleine portee"
        End If
        
        AjouterLigneAcier fAcier, ligne, "Longrines et chainage bas", "Aciers longitudinaux superieurs et inferieurs", 12, 1, 6, "='1_Lineaires_Et_Noeuds'!E48", "Oui", "3 aciers superieurs + 3 aciers inferieurs"
        AjouterLigneAcier fAcier, ligne, "Longrines et chainage bas", "Cadres transversaux", 6, 1, "=ROUND('1_Lineaires_Et_Noeuds'!E48/0.20, 0)", 0.86, "Non", "Espacement 20 centimetres"
        
        If ConfigurationActive.FerraillageDallage = "Dallage arme par quadrillage acier haute adherence" Then
            AjouterLigneAcier fAcier, ligne, "Dallage au sol", "Quadrillage acier haute adherence", 8, 1, 110, 11.6, "Non", "Ferraillage du dallage au sol"
        End If
        
        AjouterLigneAcier fAcier, ligne, "Poteaux en elevation", "Barres longitudinales principales", 14, "='3_Superstructure'!D" & LignePoteauxSup, 4, 3.6, "Non", "Inclut longueur de recouvrement entre niveaux"
        AjouterLigneAcier fAcier, ligne, "Poteaux en elevation", "Cadres et epingles transversaux", 6, "='3_Superstructure'!D" & LignePoteauxSup, 20, 0.76, "Non", "Zones courantes et zones critiques"
        
        If LigneVoilesSup > 0 Then
            AjouterLigneAcier fAcier, ligne, "Voiles en beton arme", "Double treillis vertical et horizontal", 10, "='3_Superstructure'!D" & LigneVoilesSup, 35, 3.2, "Non", "Armatures des voiles en elevation"
        End If
        
        AjouterLigneAcier fAcier, ligne, "Linteaux et chainages", "Aciers longitudinaux", 10, "='3_Superstructure'!D" & LigneLinteauxSup, 4, "='3_Superstructure'!E" & LigneLinteauxSup, "Oui", "Adapte au mode d'execution choisi"
        AjouterLigneAcier fAcier, ligne, "Linteaux et chainages", "Cadres transversaux", 6, "='3_Superstructure'!D" & LigneLinteauxSup, "=ROUND('3_Superstructure'!E" & LigneLinteauxSup & "/0.18, 0)", 0.72, "Non", "Espacement 18 centimetres"
        
        AjouterLigneAcier fAcier, ligne, "Poutres et chainages hauts", "Armatures inferieures tendues", 16, "='3_Superstructure'!D" & LignePoutresSup, 4, "='3_Superstructure'!E" & LignePoutresSup, "Oui", "Ancrages aux appuis inclus"
        AjouterLigneAcier fAcier, ligne, "Poutres et chainages hauts", "Armatures superieures de montage", 12, "='3_Superstructure'!D" & LignePoutresSup, 3, "='3_Superstructure'!E" & LignePoutresSup, "Oui", "Chapeaux et montage"
        AjouterLigneAcier fAcier, ligne, "Poutres et chainages hauts", "Cadres et etriers transversaux", 8, "='3_Superstructure'!D" & LignePoutresSup, "=ROUND('3_Superstructure'!E" & LignePoutresSup & "/0.15, 0)", 1.16, "Non", "Espacement moyen 15 centimetres"
        
        If LignePlancherSup > 0 Then
            AjouterLigneAcier fAcier, ligne, "Planchers d'etages superieurs", "Nappe inferieure et chapeaux d'appuis", 10, "='3_Superstructure'!D" & LignePlancherSup, "=IF(LEFT(CFG_Plancher,5)=""Dalle"", 180, 40)", 11.6, "Non", "Double nappe si dalle pleine, chapeaux si hourdis"
        End If
        
        If LignePlancherMezzanine > 0 Then
            AjouterLigneAcier fAcier, ligne, "Mezzanine interieure", "Armatures du plancher partiel et poutre de rive", 12, 1, 45, 6#, "Non", "Ferraillage specifique de la mezzanine"
        End If
        
        If LigneEscalierSup > 0 Then
            AjouterLigneAcier fAcier, ligne, "Escaliers en beton arme", "Aciers principaux de paillasse et palier", 12, "='3_Superstructure'!D" & LigneEscalierSup, 18, 5.2, "Non", "Aciers porteurs longitudinaux"
            AjouterLigneAcier fAcier, ligne, "Escaliers en beton arme", "Aciers de repartition et marches", 8, "='3_Superstructure'!D" & LigneEscalierSup, 25, 1.1, "Non", "Repartition transversale"
        End If
        
        lFin = ligne - 1
        LigneTotalAciers = ligne
        
        .Range("B" & ligne).Value = "TOTAL GENERAL DES ACIERS HAUTE ADHERENCE (CHUTES ET RECOUVREMENTS INCLUS)"
        .Range("B" & ligne & ":H" & ligne).Merge
        .Range("I" & ligne).Formula = "=SUM(I" & lDeb & ":I" & lFin & ")"
        .Range("J" & ligne).Formula = "=""Soit "" & ROUND(I" & ligne & "/1000, 3) & "" tonnes d'acier"""
        With .Range("B" & ligne & ":J" & ligne)
.Font.Bold = True
.Interior.Color = RGB(230, 238, 248)
.Borders.LineStyle = xlContinuous
.RowHeight = 25
End With
ligne = ligne + 2
' Recapitulatif par diametre
.Range("B" & ligne & ":J" & ligne).Merge
.Range("B" & ligne).Value = "RECAPITULATIF DES COMMANDES D'ACIERS PAR DIAMETRE COMMERCIAL (BARRES DE 12 METRES)"
.Range("B" & ligne).Font.Bold = True
.Range("B" & ligne & ":J" & ligne).Interior.Color = RGB(217, 225, 242)
.Rows(ligne).RowHeight = 24
ligne = ligne + 1
.Range("B" & ligne).Value = "Diametre (mm)"
.Range("C" & ligne).Value = "Designation commerciale"
.Range("D" & ligne).Value = "Poids total (kg)"
.Range("E" & ligne).Value = "Poids total (tonnes)"
.Range("F" & ligne).Value = "Nombre de barres de 12 metres"
.Range("B" & ligne & ":F" & ligne).Font.Bold = True
.Range("B" & ligne & ":F" & ligne).Interior.Color = RGB(47, 85, 151)
.Range("B" & ligne & ":F" & ligne).Font.Color = RGB(255, 255, 255)
ligne = ligne + 1
Dim diametres As Variant, d As Variant
diametres = Array(6, 8, 10, 12, 14, 16)
For Each d In diametres
.Range("B" & ligne).Value = d
.Range("C" & ligne).Value = "Acier haute adherence diametre " & d & " millimetres"
.Range("D" & ligne).Formula = "=SUMIF($D$" & lDeb & ":$D$" & lFin & ", B" & ligne & ", $I$" & lDeb & ":$I$" & lFin & ")"
.Range("E" & ligne).Formula = "=ROUND(D" & ligne & "/1000, 3)"
.Range("F" & ligne).Formula = "=ROUNDUP(D" & ligne & "/((B" & ligne & "^2/162.162)*12), 0)"
.Range("B" & ligne & ":F" & ligne).Borders.LineStyle = xlContinuous
.Rows(ligne).RowHeight = 22
ligne = ligne + 1
Next d
.Columns("A").ColumnWidth = 3
.Columns("B").ColumnWidth = 28
.Columns("C").ColumnWidth = 42
.Columns("D:I").ColumnWidth = 18
.Columns("J").ColumnWidth = 38
.Range("B4:J" & ligne).WrapText = True
End With
End Sub
Private Sub AjouterLigneAcier(ByVal f As Worksheet, ByRef ligne As Long, ByVal ouvrage As String, ByVal role As String, ByVal diam As Double, ByVal nbEl As Variant, ByVal nbBarres As Variant, ByVal longUnit As Variant, ByVal recouv As String, ByVal obs As String)
f.Range("B" & ligne).Value = ouvrage
f.Range("C" & ligne).Value = role
f.Range("D" & ligne).Value = diam
If Left(CStr(nbEl), 1) = "=" Then f.Range("E" & ligne).Formula = nbEl Else f.Range("E" & ligne).Value = nbEl
If Left(CStr(nbBarres), 1) = "=" Then f.Range("F" & ligne).Formula = nbBarres Else f.Range("F" & ligne).Value = nbBarres
If Left(CStr(longUnit), 1) = "=" Then f.Range("G" & ligne).Formula = longUnit Else f.Range("G" & ligne).Value = longUnit
f.Range("H" & ligne).Value = recouv
f.Range("I" & ligne).Formula = "=POIDS_ACIER_COMPLET(D" & ligne & ", G" & ligne & ", E" & ligne & "*F" & ligne & ", CFG_PerteAcier, H" & ligne & "=""Oui"")"
f.Range("J" & ligne).Value = obs
f.Range("B" & ligne & ":J" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":J" & ligne).Borders.Color = RGB(200, 200, 200)
f.Rows(ligne).RowHeight = 22
ligne = ligne + 1
End Sub
Public Sub GenererFeuilleSyntheseMateriaux()
SupprimerOnglet "5_Synthese_Materiaux"
Dim fSyn As Worksheet
Set fSyn = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("4_Aciers_Ferraillage"))
fSyn.Name = "5_Synthese_Materiaux"
With fSyn
.Cells.Font.Name = "Calibri"
.Cells.Font.Size = 11
.Range("B2:G2").Merge
.Range("B2").Value = "V. SYNTHESE DES MATERIAUX ET BON DE COMMANDE GLOBAL DU CHANTIER"
.Range("B2").Font.Size = 14
.Range("B2").Font.Bold = True
.Range("B2").Font.Color = RGB(255, 255, 255)
.Range("B2:G2").Interior.Color = RGB(24, 58, 90)
.Rows(2).RowHeight = 30
Dim ligne As Long
ligne = 4
.Range("B" & ligne).Value = "Famille de materiaux"
.Range("C" & ligne).Value = "Designation exacte de la fourniture a commander"
.Range("D" & ligne).Value = "Quantite calculee"
.Range("E" & ligne).Value = "Quantite arrondie a commander"
.Range("F" & ligne).Value = "Unite de commande"
.Range("G" & ligne).Value = "Observations et regles de calcul"
With .Range("B" & ligne & ":G" & ligne)
.Font.Bold = True
.Font.Color = RGB(255, 255, 255)
.Interior.Color = RGB(47, 85, 151)
.RowHeight = 26
End With
ligne = ligne + 1
AjouterLigneSynthese fSyn, ligne, "Liants hydrauliques", "Ciment gris CPJ 35 ou CEM II 42.5 (sacs de 50 kilogrammes)", _
"='2_Infrastructure'!J" & LigneTotalBetonInfra & "+'2_Infrastructure'!J" & LigneSoubassement & "+'2_Infrastructure'!J" & LigneLongrine & "+'2_Infrastructure'!J" & LigneDallage & "+'3_Superstructure'!J" & LigneTotalBetonSuper & "+'3_Superstructure'!J" & LigneMaconPorteur & "+'3_Superstructure'!J" & LigneMaconCloison, _
"=ROUNDUP(D" & ligne & ", 0)", "Sacs de 50 kilogrammes", "Cumul tous betons et mortiers"
AjouterLigneSynthese fSyn, ligne, "Granulats", "Sable propre de riviere ou carriere pour betons et mortiers", _
"='2_Infrastructure'!K" & LigneTotalBetonInfra & "+'2_Infrastructure'!K" & LigneSoubassement & "+'2_Infrastructure'!K" & LigneLongrine & "+'2_Infrastructure'!K" & LigneDallage & "+'3_Superstructure'!K" & LigneTotalBetonSuper & "+'3_Superstructure'!K" & LigneMaconPorteur & "+'3_Superstructure'!K" & LigneMaconCloison, _
"=ROUNDUP(D" & ligne & ", 0)", "Metres cubes", "Arrondi au metre cube superieur"
AjouterLigneSynthese fSyn, ligne, "Granulats", "Gravier concasse 5/15 et 15/25 pour betons armes", _
"='2_Infrastructure'!L" & LigneTotalBetonInfra & "+'2_Infrastructure'!L" & LigneLongrine & "+'2_Infrastructure'!L" & LigneDallage & "+'3_Superstructure'!L" & LigneTotalBetonSuper, _
"=ROUNDUP(D" & ligne & ", 0)", "Metres cubes", "Arrondi au metre cube superieur"
AjouterLigneSynthese fSyn, ligne, "Maconnerie", "Parpaings pleins de dimensions 20x20x40 centimetres (soubassement)", _
"='2_Infrastructure'!I" & LigneSoubassement, "=D" & ligne, "Unites", "Taux de casse inclus"
AjouterLigneSynthese fSyn, ligne, "Maconnerie", "Parpaings creux de dimensions 20x20x40 centimetres (murs porteurs)", _
"='3_Superstructure'!I" & LigneMaconPorteur, "=D" & ligne, "Unites", "Taux de casse inclus"
AjouterLigneSynthese fSyn, ligne, "Maconnerie", "Parpaings creux de dimensions 15x20x40 centimetres (cloisons)", _
"='3_Superstructure'!I" & LigneMaconCloison, "=D" & ligne, "Unites", "Taux de casse inclus"
AjouterLigneSynthese fSyn, ligne, "Armatures", "Aciers haute adherence tous diametres confondus", _
"='4_Aciers_Ferraillage'!I" & LigneTotalAciers, "=ROUND(D" & ligne & "/1000, 3)", "Tonnes", "Recouvrements 12 m et pertes inclus"
AjouterLigneSynthese fSyn, ligne, "Armatures", "Fil d'attache recuit pour ligature des armatures", _
"='4_Aciers_Ferraillage'!I" & LigneTotalAciers & "*0.012", "=ROUNDUP(D" & ligne & ", 0)", "Kilogrammes", "Ratio chantier 12 kg par tonne d'acier"
If ConfigurationActive.FerraillageDallage = "Dallage arme par treillis soude" Then
AjouterLigneSynthese fSyn, ligne, "Armatures", "Panneaux de treillis soude pour dallage au sol (recouvrement 15%)", _
"=('2_Infrastructure'!E" & LigneDallage & "*'2_Infrastructure'!F" & LigneDallage & ")*1.15", "=ROUNDUP(D" & ligne & ", 0)", "Metres carres", "Ferraillage du dallage au sol"
End If
If ConfigurationActive.CalculerCoffrageEtBois Then
LigneSurfCoffrageTotale = ligne
AjouterLigneSynthese fSyn, ligne, "Coffrage", "Surface totale de coffrage de l'ensemble du projet", _
"='2_Infrastructure'!M" & LigneTotalBetonInfra & "+'2_Infrastructure'!M" & LigneLongrine & "+'3_Superstructure'!M" & LigneTotalBetonSuper, "=ROUND(D" & ligne & ", 2)", "Metres carres", "Cumul fondations, sous-sols, poteaux, voiles, poutres et dalles"
AjouterLigneSynthese fSyn, ligne, "Coffrage", "Planches de bois de coffrage (dimensions et reemplois selon assistant)", _
"=NOMBRE_PLANCHES_COFFRAGE(D" & LigneSurfCoffrageTotale & ", CFG_LargBois, CFG_LongBois, CFG_ReemploiBois, CFG_PerteBois)", _
"=D" & ligne, "Planches de bois", "Nombre exact de planches a acheter"
End If
If ConfigurationActive.PresenceFilmPolyane Then
AjouterLigneSynthese fSyn, ligne, "Etancheite", "Film polyethylene (polyane) sous dallage au sol", _
"=('2_Infrastructure'!E" & LigneDallage & "*'2_Infrastructure'!F" & LigneDallage & ")*1.10", "=ROUNDUP(D" & ligne & ", 0)", "Metres carres", "Inclut 10 pour cent de recouvrement"
End If
.Columns("A").ColumnWidth = 3
.Columns("B").ColumnWidth = 24
.Columns("C").ColumnWidth = 52
.Columns("D:E").ColumnWidth = 22
.Columns("F").ColumnWidth = 24
.Columns("G").ColumnWidth = 42
.Range("B4:G" & ligne).WrapText = True
End With
End Sub
Private Sub AjouterLigneSynthese(ByVal f As Worksheet, ByRef ligne As Long, ByVal fam As String, ByVal des As String, ByVal formCalc As String, ByVal formArr As String, ByVal unite As String, ByVal obs As String)
f.Range("B" & ligne).Value = fam
f.Range("C" & ligne).Value = des
f.Range("D" & ligne).Formula = formCalc
f.Range("E" & ligne).Formula = formArr
f.Range("E" & ligne).Font.Bold = True
f.Range("E" & ligne).Font.Color = RGB(0, 51, 153)
f.Range("F" & ligne).Value = unite
f.Range("G" & ligne).Value = obs
f.Range("B" & ligne & ":G" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":G" & ligne).Borders.Color = RGB(200, 200, 200)
f.Rows(ligne).RowHeight = 24
ligne = ligne + 1
End Sub
Public Sub GenererFeuilleDevisQuantitatif()
SupprimerOnglet "6_Devis_Quantitatif"
Dim fDevis As Worksheet
Set fDevis = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("5_Synthese_Materiaux"))
fDevis.Name = "6_Devis_Quantitatif"
With fDevis
.Cells.Font.Name = "Calibri"
.Cells.Font.Size = 11
.Range("B2:G2").Merge
.Range("B2").Value = "VI. DEVIS QUANTITATIF ET ESTIMATIF DETAILLE (MONNAIE : FRANCS CFA)"
.Range("B2").Font.Size = 14
.Range("B2").Font.Bold = True
.Range("B2").Font.Color = RGB(255, 255, 255)
.Range("B2:G2").Interior.Color = RGB(24, 58, 90)
.Rows(2).RowHeight = 30
.Range("B3:G3").Merge
.Range("B3").Value = "Saisissez vos prix unitaires dans les cellules creme (colonne F) : seuls les ouvrages retenus pour ce projet figurent ci-dessous."
.Range("B3").Font.Italic = True
.Rows(3).RowHeight = 20
Dim ligne As Long
ligne = 5
.Range("B" & ligne).Value = "Code"
.Range("C" & ligne).Value = "Designation des ouvrages"
.Range("D" & ligne).Value = "Unite"
.Range("E" & ligne).Value = "Quantite"
.Range("F" & ligne).Value = "Prix unitaire (FCFA)"
.Range("G" & ligne).Value = "Montant total (FCFA)"
With .Range("B" & ligne & ":G" & ligne)
.Font.Bold = True
.Font.Color = RGB(255, 255, 255)
.Interior.Color = RGB(47, 85, 151)
.RowHeight = 26
End With
ligne = ligne + 1
Dim stLot1 As Long, stLot2 As Long, stLot3 As Long, stLot4 As Long, stLot5 As Long
' LOT 1 : TERRASSEMENTS
TitreLotDevis fDevis, ligne, "LOT 1 — TERRASSEMENTS GENERAUX, FOUILLES ET SOUS-SOLS"
Dim d1 As Long: d1 = ligne
AjouterPosteDevis fDevis, ligne, "1.1", "Decapage de la terre vegetale", "Metre cube", "='2_Infrastructure'!H" & LigneDecapage
If LigneNbRigoles > 0 Then AjouterPosteDevis fDevis, ligne, "1.2", "Fouilles en rigole pour semelles filantes", "Metre cube", "='2_Infrastructure'!H" & LigneNbRigoles
If LigneNbPuits > 0 Then AjouterPosteDevis fDevis, ligne, "1.3", "Fouilles en puits pour semelles isolees ou puits", "Metre cube", "='2_Infrastructure'!H" & LigneNbPuits
AjouterPosteDevis fDevis, ligne, "1.4", "Remblai compacte autour des fondations", "Metre cube", "='2_Infrastructure'!H" & LigneRemblaiFond
AjouterPosteDevis fDevis, ligne, "1.5", "Remblai d'apport en tout-venant compacte sous dallage", "Metre cube", "='2_Infrastructure'!H" & LigneRemblaiDallage
AjouterPosteDevis fDevis, ligne, "1.6", "Evacuation des terres excedentaires foisonnees", "Metre cube", "='2_Infrastructure'!H" & LigneEvacuation
stLot1 = ligne
SousTotalLotDevis fDevis, ligne, "SOUS-TOTAL LOT 1 — TERRASSEMENTS", d1, ligne - 1
' LOT 2 : INFRASTRUCTURE ET SOUS-SOLS
TitreLotDevis fDevis, ligne, "LOT 2 — INFRASTRUCTURE, FONDATIONS ET OUVRAGES DE SOUS-SOL"
Dim d2 As Long: d2 = ligne
If LignePropreteFil > 0 Or LignePropreteIso > 0 Then
Dim formProp As String: formProp = "="
If LignePropreteFil > 0 Then formProp = formProp & "'2_Infrastructure'!H" & LignePropreteFil & "+"
If LignePropreteIso > 0 Then formProp = formProp & "'2_Infrastructure'!H" & LignePropreteIso & "+"
formProp = Left(formProp, Len(formProp) - 1)
AjouterPosteDevis fDevis, ligne, "2.1", "Beton de proprete dose a 150 kg/m3", "Metre cube", formProp
End If
Dim formSem As String: formSem = "="
If LigneSemelleFil > 0 Then formSem = formSem & "'2_Infrastructure'!H" & LigneSemelleFil & "+"
If LigneSemelleIso > 0 Then formSem = formSem & "'2_Infrastructure'!H" & LigneSemelleIso & "+"
If LigneRadier > 0 Then formSem = formSem & "'2_Infrastructure'!H" & LigneRadier & "+"
If Len(formSem) > 1 Then
formSem = Left(formSem, Len(formSem) - 1)
AjouterPosteDevis fDevis, ligne, "2.2", "Beton arme pour fondations (" & LCase(ConfigurationActive.SystemeFondation) & ")", "Metre cube", formSem
End If
AjouterPosteDevis fDevis, ligne, "2.3", "Beton arme pour amorces de poteaux en fondation", "Metre cube", "='2_Infrastructure'!H" & LigneAmorce
If LigneVoileSousSol > 0 Then AjouterPosteDevis fDevis, ligne, "2.4", "Voiles peripheriques de soutenement, poteaux et dalles de sous-sol", "Metre cube", "='2_Infrastructure'!H" & LigneVoileSousSol & "+'2_Infrastructure'!H" & LignePoteauSousSol & "+'2_Infrastructure'!H" & LignePlancherSousSol
AjouterPosteDevis fDevis, ligne, "2.5", "Murs de soubassement en parpaings pleins 20 cm", "Metre carre", "='2_Infrastructure'!H" & LigneSoubassement
AjouterPosteDevis fDevis, ligne, "2.6", "Beton arme pour longrines et chainage bas", "Metre cube", "='2_Infrastructure'!H" & LigneLongrine
AjouterPosteDevis fDevis, ligne, "2.7", "Dallage au sol en beton dose a 250 kg/m3", "Metre cube", "='2_Infrastructure'!H" & LigneDallage
stLot2 = ligne
SousTotalLotDevis fDevis, ligne, "SOUS-TOTAL LOT 2 — INFRASTRUCTURE", d2, ligne - 1
' LOT 3 : SUPERSTRUCTURE ET MEZZANINE
TitreLotDevis fDevis, ligne, "LOT 3 — SUPERSTRUCTURE, ETAGES SUPERIEURS ET MEZZANINE"
Dim d3 As Long: d3 = ligne
AjouterPosteDevis fDevis, ligne, "3.1", "Beton arme pour poteaux en elevation", "Metre cube", "='3_Superstructure'!H" & LignePoteauxSup
If LigneVoilesSup > 0 Then AjouterPosteDevis fDevis, ligne, "3.2", "Beton arme pour voiles en elevation", "Metre cube", "='3_Superstructure'!H" & LigneVoilesSup
AjouterPosteDevis fDevis, ligne, "3.3", "Maconnerie en parpaings creux 20 cm (murs porteurs)", "Metre carre", "='3_Superstructure'!H" & LigneMaconPorteur
AjouterPosteDevis fDevis, ligne, "3.4", "Maconnerie en parpaings creux 15 cm (cloisons)", "Metre carre", "='3_Superstructure'!H" & LigneMaconCloison
AjouterPosteDevis fDevis, ligne, "3.5", "Beton arme pour linteaux, poutres et chainages hauts", "Metre cube", "='3_Superstructure'!H" & LigneLinteauxSup & "+'3_Superstructure'!H" & LignePoutresSup
If LignePlancherSup > 0 Then AjouterPosteDevis fDevis, ligne, "3.6", "Planchers d'etages superieurs et toiture-terrasse", "Metre cube", "='3_Superstructure'!H" & LignePlancherSup
If LignePlancherMezzanine > 0 Then
AjouterPosteDevis fDevis, ligne, "3.7", "Plancher et poutre de rive de la mezzanine interieure", "Metre cube", "='3_Superstructure'!H" & LignePlancherMezzanine & "+'3_Superstructure'!H" & LignePoutreMezzanine
AjouterPosteDevis fDevis, ligne, "3.8", "Garde-corps de securite en bordure de la mezzanine", "Metre lineaire", "=CFG_GardeCorpsMezz"
End If
If LigneEscalierSup > 0 Then AjouterPosteDevis fDevis, ligne, "3.9", "Escaliers en beton arme (etages, sous-sols et mezzanine)", "Metre cube", "='3_Superstructure'!H" & LigneEscalierSup
stLot3 = ligne
SousTotalLotDevis fDevis, ligne, "SOUS-TOTAL LOT 3 — SUPERSTRUCTURE", d3, ligne - 1
' LOT 4 : COFFRAGES
If ConfigurationActive.CalculerCoffrageEtBois Then
TitreLotDevis fDevis, ligne, "LOT 4 — COFFRAGES DES OUVRAGES EN BETON ARME"
Dim d4 As Long: d4 = ligne
AjouterPosteDevis fDevis, ligne, "4.1", "Coffrage soigne pour l'ensemble des ouvrages en beton arme", "Metre carre", "='5_Synthese_Materiaux'!D" & LigneSurfCoffrageTotale
stLot4 = ligne
SousTotalLotDevis fDevis, ligne, "SOUS-TOTAL LOT 4 — COFFRAGES", d4, ligne - 1
End If
' LOT 5 : ACIERS ET FERRAILLAGE
Dim numLotAcier As String
numLotAcier = IIf(ConfigurationActive.CalculerCoffrageEtBois, "LOT 5", "LOT 4")
TitreLotDevis fDevis, ligne, numLotAcier & " — ACIERS HAUTE ADHERENCE (FOURNIS, FACONNES ET POSES)"
Dim d5 As Long: d5 = ligne
AjouterPosteDevis fDevis, ligne, "5.1", "Aciers haute adherence tous diametres confondus", "Kilogramme", "='4_Aciers_Ferraillage'!I" & LigneTotalAciers
stLot5 = ligne
SousTotalLotDevis fDevis, ligne, "SOUS-TOTAL " & numLotAcier & " — ACIERS ET FERRAILLAGE", d5, ligne - 1
ligne = ligne + 1
' RECAPITULATIF GENERAL
Dim lHT As Long, lTVA As Long
lHT = ligne
.Range("B" & ligne & ":F" & ligne).Merge
.Range("B" & ligne).Value = "TOTAL GENERAL HORS TAXES (HT)"
If stLot4 > 0 Then
.Range("G" & ligne).Formula = "=G" & stLot1 & "+G" & stLot2 & "+G" & stLot3 & "+G" & stLot4 & "+G" & stLot5
Else
.Range("G" & ligne).Formula = "=G" & stLot1 & "+G" & stLot2 & "+G" & stLot3 & "+G" & stLot5
End If
StyliserRecapDevis fDevis, ligne
ligne = ligne + 1
lTVA = ligne
.Range("B" & ligne & ":E" & ligne).Merge
.Range("B" & ligne).Value = "TAXE SUR LA VALEUR AJOUTEE (TVA)"
.Range("F" & ligne).Formula = "=CFG_TVA/100"
.Range("F" & ligne).NumberFormat = "0.0%"
.Range("G" & ligne).Formula = "=ROUND(G" & lHT & "*F" & ligne & ", 0)"
StyliserRecapDevis fDevis, ligne
ligne = ligne + 1
.Range("B" & ligne & ":F" & ligne).Merge
.Range("B" & ligne).Value = "TOTAL GENERAL TOUTES TAXES COMPRISES (TTC — FRANCS CFA)"
.Range("G" & ligne).Formula = "=G" & lHT & "+G" & lTVA
With .Range("B" & ligne & ":G" & ligne)
.Font.Bold = True
.Font.Size = 12
.Font.Color = RGB(255, 255, 255)
.Interior.Color = RGB(24, 58, 90)
.RowHeight = 28
End With
.Range("G" & ligne).NumberFormat = "#,##0 ""FCFA"""
.Columns("A").ColumnWidth = 3
.Columns("B").ColumnWidth = 12
.Columns("C").ColumnWidth = 54
.Columns("D").ColumnWidth = 18
.Columns("E").ColumnWidth = 18
.Columns("F").ColumnWidth = 22
.Columns("G").ColumnWidth = 24
.Range("B5:G" & ligne).WrapText = True
End With
End Sub
Private Sub TitreLotDevis(ByVal f As Worksheet, ByRef ligne As Long, ByVal titre As String)
f.Range("B" & ligne & ":G" & ligne).Merge
f.Range("B" & ligne).Value = titre
f.Range("B" & ligne).Font.Bold = True
f.Range("B" & ligne).Font.Color = RGB(24, 58, 90)
f.Range("B" & ligne & ":G" & ligne).Interior.Color = RGB(217, 225, 242)
f.Rows(ligne).RowHeight = 24
ligne = ligne + 1
End Sub
Private Sub AjouterPosteDevis(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal des As String, ByVal unite As String, ByVal formQte As String)
f.Range("B" & ligne).Value = code
f.Range("C" & ligne).Value = des
f.Range("D" & ligne).Value = unite
f.Range("E" & ligne).Formula = formQte
f.Range("E" & ligne).NumberFormat = "#,##0.000"
f.Range("F" & ligne).Value = 0
f.Range("F" & ligne).Interior.Color = RGB(255, 250, 220)
f.Range("F" & ligne).Font.Color = RGB(0, 51, 153)
f.Range("F" & ligne).NumberFormat = "#,##0"
f.Range("G" & ligne).Formula = "=ROUND(E" & ligne & "*F" & ligne & ", 0)"
f.Range("G" & ligne).NumberFormat = "#,##0"
f.Range("B" & ligne & ":G" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":G" & ligne).Borders.Color = RGB(200, 200, 200)
f.Rows(ligne).RowHeight = 22
ligne = ligne + 1
End Sub
Private Sub SousTotalLotDevis(ByVal f As Worksheet, ByRef ligne As Long, ByVal libelle As String, ByVal lDeb As Long, ByVal lFin As Long)
f.Range("B" & ligne & ":F" & ligne).Merge
f.Range("B" & ligne).Value = libelle
f.Range("G" & ligne).Formula = "=SUM(G" & lDeb & ":G" & lFin & ")"
f.Range("G" & ligne).NumberFormat = "#,##0 ""FCFA"""
With f.Range("B" & ligne & ":G" & ligne)
.Font.Bold = True
.Interior.Color = RGB(230, 238, 248)
.Borders.LineStyle = xlContinuous
.RowHeight = 24
End With
ligne = ligne + 1
End Sub
Private Sub StyliserRecapDevis(ByVal f As Worksheet, ByVal ligne As Long)
With f.Range("B" & ligne & ":G" & ligne)
.Font.Bold = True
.Interior.Color = RGB(230, 238, 248)
.Borders.LineStyle = xlContinuous
.RowHeight = 24
End With
f.Range("G" & ligne).NumberFormat = "#,##0 ""FCFA"""
End Sub

