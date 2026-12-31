Attribute VB_Name = "Mod_03_Lineaires_Et_Noeuds"
Option Explicit

' ==============================================================================
' MODULA METRE BTP v2.0 — MODULE 3 : FEUILLE MAITRESSE DES LINEAIRES ET NOEUDS
' Regle absolue : Aucune abreviation et chainage par plages nommees (CFG_...).
' ==============================================================================

Public Sub GenererFeuilleLineairesEtNoeuds()
    Dim feuilleLineaires As Worksheet
    Dim f As Worksheet
    
    Application.DisplayAlerts = False
    For Each f In ThisWorkbook.Worksheets
        If f.Name = "1_Lineaires_Et_Noeuds" Then
            f.Delete
            Exit For
        End If
    Next f
    Application.DisplayAlerts = True
    
    Set feuilleLineaires = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("0_Assistant_Projet"))
    feuilleLineaires.Name = "1_Lineaires_Et_Noeuds"
    
    With feuilleLineaires
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 11
        .Activate
        ActiveWindow.DisplayGridlines = True
        
        .Range("B2:H2").Merge
        .Range("B2").Value = "I. LINEAIRES GENERAUX, PARAMETRES TECHNIQUES ET MATRICE DES NOEUDS"
        .Range("B2").Font.Size = 14
        .Range("B2").Font.Bold = True
        .Range("B2").Font.Color = RGB(255, 255, 255)
        .Range("B2:H2").Interior.Color = RGB(24, 58, 90)
        .Rows(2).RowHeight = 30
        
        .Range("B3:H3").Merge
        .Range("B3").Value = "Onglet maitre : tous les calculs d'infrastructure, de sous-sols, d'etages superieurs, de mezzanine, de coffrage et de ferraillage sont chaines a ces donnees."
        .Range("B3").Font.Italic = True
        .Rows(3).RowHeight = 20
        
        Dim ligne As Long
        ligne = 5
        
        ' ----------------------------------------------------------------------
        ' SECTION 1.1 : SYNTHESE DES CHOIX CONSTRUCTIFS RETENUS
        ' ----------------------------------------------------------------------
        TitreBlocLineaires feuilleLineaires, ligne, "1.1 — SYNTHESE DES CHOIX CONSTRUCTIFS ISSUS DE L'ASSISTANT"
        
        LigneInfoChainee feuilleLineaires, ligne, "Nom du projet", "=CFG_NomProjet", "Localisation du chantier", "=CFG_Localisation"
        LigneInfoChainee feuilleLineaires, ligne, "Etages superieurs (au-dessus RDC)", "=CFG_NbEtagesSup", "Niveaux de sous-sol enterres", "=CFG_NbSousSols"
        LigneInfoChainee feuilleLineaires, ligne, "Presence d'une mezzanine interieure", "=CFG_Mezzanine", "Topographie du terrain naturel", "=CFG_Topographie"
        LigneInfoChainee feuilleLineaires, ligne, "Systeme de fondation retenu", "=CFG_Fondation", "Coulage du dallage au sol", "=CFG_CoulageDallage"
        LigneInfoChainee feuilleLineaires, ligne, "Voiles en beton arme en elevation", "=CFG_Voiles", "Type de plancher intermediaire", "=CFG_Plancher"
        LigneInfoChainee feuilleLineaires, ligne, "Mode d'execution des linteaux", "=CFG_Linteaux", "Methode de releve des lineaires", "=CFG_MethodeLineaire"
        
        ligne = ligne + 1
        
        ' ----------------------------------------------------------------------
        ' SECTION 1.2 : GUIDE PEDAGOGIQUE DES METHODES DE CALCUL ET REGLES DE NOEUDS
        ' ----------------------------------------------------------------------
        TitreBlocLineaires feuilleLineaires, ligne, "1.2 — GUIDE PEDAGOGIQUE : METHODES DE RELEVE DES LINEAIRES ET REGLES DE DEDUCTION DES NOEUDS"
        
        AjouterExplicationMethode feuilleLineaires, ligne, "Methode Hors-oeuvre (exterieur des murs)", _
            "Les longueurs sont mesurees a l'exterieur des facades. Pour obtenir la longueur a l'axe (milieu du mur), le logiciel soustrait l'epaisseur du mur a chaque angle saillant et l'ajoute a chaque angle rentrant. Formule : Longueur_Axe = Longueur_Saisie - ((Angles_Saillants - Angles_Rentrants) x Epaisseur)."
            
        AjouterExplicationMethode feuilleLineaires, ligne, "Methode Dans-oeuvre (interieur des murs)", _
            "Les longueurs sont mesurees a l'interieur des pieces. Pour obtenir la longueur a l'axe (milieu du mur), le logiciel ajoute l'epaisseur du mur a chaque angle saillant et la soustrait a chaque angle rentrant. Formule : Longueur_Axe = Longueur_Saisie + ((Angles_Saillants - Angles_Rentrants) x Epaisseur)."
            
        AjouterExplicationMethode feuilleLineaires, ligne, "Methode Axe (milieu des murs)", _
            "Les longueurs sont relevees directement d'axe en axe sur les plans d'execution. Aucune correction d'angle n'est appliquee (Longueur_Axe = Longueur_Saisie)."
            
        AjouterExplicationMethode feuilleLineaires, ligne, "Regle de deduction des noeuds d'angle versus noeuds intermediaires", _
            "Un poteau ou une semelle situe dans un angle (coin du batiment) est deja partiellement absorbe par le calcul a l'axe : on deduit uniquement la MOITIE de son emprise (largeur / 2). A l'inverse, un poteau ou une semelle intermediaire (traverse de part en part par le mur ou la rigole) est deduit sur la TOTALITE de son emprise (largeur entiere)."
            
        AjouterExplicationMethode feuilleLineaires, ligne, "Regle de deduction des jonctions en T (rencontre refend / mur exterieur)", _
            "Lorsqu'un mur de refend interieur rejoint perpendiculairement un mur exterieur mesure a l'axe, il existe un chevauchement egal a la moitie de l'epaisseur du mur porteur (epaisseur / 2) a chaque jonction en T."
            
        ligne = ligne + 1
        
        ' ----------------------------------------------------------------------
        ' SECTION 1.3 : PARAMETRES DIMENSIONNELS CENTRALISES (Lignes 19 a 27)
        ' ----------------------------------------------------------------------
        TitreBlocLineaires feuilleLineaires, ligne, "1.3 — PARAMETRES DIMENSIONNELS DES OUVRAGES (SAISIE CENTRALISEE)"
        
        EnteteTableau feuilleLineaires, ligne, Array("Code", "Designation du parametre dimensionnel", "Valeur retenue", "Unite", "Observations techniques et usage dans le classeur", "", "")
        
        LigneParametre feuilleLineaires, ligne, "PARAM_01", "Epaisseur des murs porteurs exterieurs et murs de refend", 0.2, "Metres", "Parpaings creux 20x20x40 centimetres en elevation"
        LigneParametre feuilleLineaires, ligne, "PARAM_02", "Epaisseur des cloisons interieures de distribution", 0.15, "Metres", "Parpaings creux 15x20x40 centimetres (sans semelles de fondation)"
        LigneParametre feuilleLineaires, ligne, "PARAM_03", "Epaisseur des murs de soubassement en fondation", 0.2, "Metres", "Parpaings pleins 20x20x40 centimetres enterres"
        LigneParametre feuilleLineaires, ligne, "PARAM_04", "Epaisseur des voiles en beton arme (sous-sol ou elevation)", 0.2, "Metres", "Voiles peripheriques de soutenement sous-sol ou contreventement"
        LigneParametre feuilleLineaires, ligne, "PARAM_05", "Longueur nominale d'un parpaing standard", 40, "Centimetres", "Dimension de fabrication utilisee par la fonction NOMBRE_PARPAINGS"
        LigneParametre feuilleLineaires, ligne, "PARAM_06", "Hauteur nominale d'un parpaing standard", 20, "Centimetres", "Dimension de fabrication utilisee par la fonction NOMBRE_PARPAINGS"
        LigneParametre feuilleLineaires, ligne, "PARAM_07", "Epaisseur des joints de mortier de hourdage", 2, "Centimetres", "Joints horizontaux et verticaux entre parpaings"
        LigneParametre feuilleLineaires, ligne, "PARAM_08", "Largeur standard d'un poteau ou raidisseur sur l'axe", 0.2, "Metres", "Emprise deduite aux emplacements des poteaux en soubassement et elevation"
        LigneParametre feuilleLineaires, ligne, "PARAM_09", "Largeur d'une fouille en puits pour semelle isolee", 1.2, "Metres", "Emprise deduite du lineaire des fouilles en rigole"
        
        ligne = ligne + 1
        
        ' ----------------------------------------------------------------------
        ' SECTION 1.4 : CALCUL DES LINEAIRES GENERAUX (Lignes 30 a 34)
        ' ----------------------------------------------------------------------
        TitreBlocLineaires feuilleLineaires, ligne, "1.4 — CALCUL DES LINEAIRES GENERAUX (CONVERSION AUTOMATIQUE VERS L'AXE)"
        
        EnteteTableau feuilleLineaires, ligne, Array("Code", "Designation de l'ensemble de murs", "Longueur saisie (metres)", "Epaisseur mur (metres)", "Angles saillants", "Angles rentrants", "Lineaire developpe a l'axe (metres)")
        
        Dim lExt As Long, lRef As Long, lVoile As Long, lCloi As Long, lTotPorteur As Long
        
        lExt = ligne
        AjouterLigneCalculLineaire feuilleLineaires, ligne, "LIN_EXT", "Murs exterieurs peripheriques du batiment", 44, "=D19", 4, 0
        
        lRef = ligne
        AjouterLigneCalculLineaire feuilleLineaires, ligne, "LIN_REF", "Murs de refend interieurs porteurs", 9.6, "=D19", 0, 0
        
        lVoile = ligne
        AjouterLigneCalculLineaire feuilleLineaires, ligne, "LIN_VOILE", "Voiles en beton arme en elevation (hors sous-sol)", 0, "=D22", 0, 0
        
        lCloi = ligne
        AjouterLigneCalculLineaire feuilleLineaires, ligne, "LIN_CLOI", "Cloisons interieures de distribution (non porteuses)", 14, "=D20", 0, 0
        
        lTotPorteur = ligne
        .Range("B" & ligne).Value = "LIN_PORTEUR_TOTAL"
        .Range("C" & ligne).Value = "LINEAIRE GENERAL DES MURS PORTEURS (Exterieurs + Refends)"
        .Range("H" & ligne).Formula = "=H" & lExt & "+H" & lRef
        With .Range("B" & ligne & ":H" & ligne)
            .Font.Bold = True
            .Interior.Color = RGB(230, 238, 248)
            .Borders.LineStyle = xlContinuous
        End With
        .Range("H" & ligne).NumberFormat = "0.000 ""m"""
        .Rows(ligne).RowHeight = 24
        ligne = ligne + 2
        
        ' ----------------------------------------------------------------------
        ' SECTION 1.5 : MATRICE DETAILLEE DES NOEUDS (Lignes 38 a 42)
        ' ----------------------------------------------------------------------
TitreBlocLineaires feuilleLineaires, ligne, "1.5 — MATRICE DETAILLEE DES DEDUCTIONS AUX NOEUDS (POUR EXACTITUDE GEOMETRIQUE)"
EnteteTableau feuilleLineaires, ligne, Array("Code", "Type de noeud a deduire", "Nombre d'unites", "Regle geometrique appliquee", "Emprise unitaire deduite (metres)", "Total deduit (metres)", "Ouvrages impactes par cette deduction")
Dim nPuitsAngle As Long, nPuitsInter As Long, nPotAngle As Long, nPotInter As Long, nJonctionT As Long
nPuitsAngle = ligne
AjouterLigneNoeud feuilleLineaires, ligne, "NOEUD_01", "Fouilles en puits / semelles isolees situees aux angles", 4, "Moitie largeur puits (angle)", "=D27/2", "Deduit des fouilles en rigole et semelles filantes"
nPuitsInter = ligne
AjouterLigneNoeud feuilleLineaires, ligne, "NOEUD_02", "Fouilles en puits / semelles isolees intermediaires", 2, "Largeur entiere puits (traverse)", "=D27", "Deduit des fouilles en rigole et semelles filantes"
nPotAngle = ligne
AjouterLigneNoeud feuilleLineaires, ligne, "NOEUD_03", "Poteaux d'angle (en soubassement et en elevation)", 4, "Moitie largeur poteau (angle)", "=D26/2", "Deduit des murs de soubassement et murs en elevation"
nPotInter = ligne
AjouterLigneNoeud feuilleLineaires, ligne, "NOEUD_04", "Poteaux intermediaires (en soubassement et en elevation)", 8, "Largeur entiere poteau (traverse)", "=D26", "Deduit des murs de soubassement et murs en elevation"
nJonctionT = ligne
AjouterLigneNoeud feuilleLineaires, ligne, "NOEUD_05", "Jonctions en T (rencontre mur de refend sur mur exterieur)", 2, "Moitie epaisseur mur exterieur", "=D19/2", "Evite le double comptage aux intersections de murs"
ligne = ligne + 1
' ----------------------------------------------------------------------
' SECTION 1.6 : LINEAIRES NETS DERIVES (Lignes 46 a 52)
' ----------------------------------------------------------------------
TitreBlocLineaires feuilleLineaires, ligne, "1.6 — LINEAIRES NETS DERIVES (TRANSMIS AUTOMATIQUEMENT AUX LOTS INFRASTRUCTURE ET SUPERSTRUCTURE)"
EnteteTableau feuilleLineaires, ligne, Array("Code Lineaire", "Designation de l'ouvrage destinataire", "Regle de calcul appliquee", "Valeur nette retenue", "Unite", "Onglet consommateur", "Statut")
AjouterLigneDerivee feuilleLineaires, ligne, "L_FOUILLE_RIGOLE", "Lineaire net des fouilles en rigole", "Lineaire porteur - Puits d'angle - Puits intermediaires - Jonctions T", "=MAX(0, H" & lTotPorteur & "-G" & nPuitsAngle & "-G" & nPuitsInter & "-G" & nJonctionT & ")", "Infrastructure"
AjouterLigneDerivee feuilleLineaires, ligne, "L_SOUBASSEMENT", "Lineaire net des murs de soubassement", "Lineaire porteur - Poteaux d'angle - Poteaux intermediaires - Jonctions T", "=MAX(0, H" & lTotPorteur & "-G" & nPotAngle & "-G" & nPotInter & "-G" & nJonctionT & ")", "Infrastructure"
AjouterLigneDerivee feuilleLineaires, ligne, "L_LONGRINE_CHAINAGE", "Lineaire continu des longrines et chainages", "Lineaire porteur total continu (sans deduction de poteaux)", "=H" & lTotPorteur, "Infrastructure et Superstructure"
AjouterLigneDerivee feuilleLineaires, ligne, "L_MURS_ELEVATION", "Lineaire net des murs porteurs en elevation", "Lineaire porteur - Poteaux d'angle - Poteaux intermediaires - Jonctions T", "=MAX(0, H" & lTotPorteur & "-G" & nPotAngle & "-G" & nPotInter & "-G" & nJonctionT & ")", "Superstructure"
AjouterLigneDerivee feuilleLineaires, ligne, "L_CLOISONS", "Lineaire net des cloisons interieures", "Lineaire developpe des cloisons", "=H" & lCloi, "Superstructure"
AjouterLigneDerivee feuilleLineaires, ligne, "L_VOILES_ELEVATION", "Lineaire des voiles en beton arme en elevation", "Lineaire developpe des voiles en elevation", "=H" & lVoile, "Superstructure"
AjouterLigneDerivee feuilleLineaires, ligne, "L_VOILES_SOUS_SOL", "Lineaire peripherique des voiles de soutenement sous-sol", "Perimetre exterieur a l'axe des murs peripheriques", "=H" & lExt, "Infrastructure (Sous-sol)"
.Columns("A").ColumnWidth = 3
.Columns("B").ColumnWidth = 24
.Columns("C").ColumnWidth = 44
.Columns("D").ColumnWidth = 20
.Columns("E").ColumnWidth = 22
.Columns("F").ColumnWidth = 22
.Columns("G").ColumnWidth = 22
.Columns("H").ColumnWidth = 32
.Range("B5:H" & ligne).WrapText = True
End With
End Sub
Private Sub TitreBlocLineaires(ByVal f As Worksheet, ByRef ligne As Long, ByVal titre As String)
f.Range("B" & ligne & ":H" & ligne).Merge
With f.Range("B" & ligne)
.Value = titre
.Font.Bold = True
.Font.Color = RGB(24, 58, 90)
End With
f.Range("B" & ligne & ":H" & ligne).Interior.Color = RGB(217, 225, 242)
f.Rows(ligne).RowHeight = 24
ligne = ligne + 1
End Sub
Private Sub LigneInfoChainee(ByVal f As Worksheet, ByRef ligne As Long, ByVal lib1 As String, ByVal form1 As String, ByVal lib2 As String, ByVal form2 As String)
f.Range("B" & ligne & ":C" & ligne).Merge
f.Range("B" & ligne).Value = lib1
f.Range("B" & ligne).Font.Bold = True
f.Range("D" & ligne & ":E" & ligne).Merge
f.Range("D" & ligne).Formula = form1
f.Range("D" & ligne).Font.Color = RGB(0, 51, 153)
f.Range("F" & ligne).Value = lib2
f.Range("F" & ligne).Font.Bold = True
f.Range("G" & ligne & ":H" & ligne).Merge
f.Range("G" & ligne).Formula = form2
f.Range("G" & ligne).Font.Color = RGB(0, 51, 153)
f.Range("B" & ligne & ":H" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":H" & ligne).Borders.Color = RGB(210, 210, 210)
f.Rows(ligne).RowHeight = 22
ligne = ligne + 1
End Sub
Private Sub AjouterExplicationMethode(ByVal f As Worksheet, ByRef ligne As Long, ByVal titreMethode As String, ByVal texteExplication As String)
f.Range("B" & ligne & ":C" & ligne).Merge
f.Range("B" & ligne).Value = titreMethode
f.Range("B" & ligne).Font.Bold = True
f.Range("B" & ligne).Interior.Color = RGB(245, 247, 250)
f.Range("D" & ligne & ":H" & ligne).Merge
f.Range("D" & ligne).Value = texteExplication
f.Range("D" & ligne).Font.Size = 10
f.Range("B" & ligne & ":H" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":H" & ligne).Borders.Color = RGB(210, 210, 210)
f.Rows(ligne).RowHeight = 36
ligne = ligne + 1
End Sub
Private Sub EnteteTableau(ByVal f As Worksheet, ByRef ligne As Long, ByVal titres As Variant)
Dim i As Integer
For i = 0 To 6
f.Cells(ligne, i + 2).Value = titres(i)
Next i
With f.Range("B" & ligne & ":H" & ligne)
.Font.Bold = True
.Font.Color = RGB(255, 255, 255)
.Interior.Color = RGB(47, 85, 151)
.RowHeight = 26
End With
ligne = ligne + 1
End Sub
Private Sub LigneParametre(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal libelle As String, ByVal valDefaut As Double, ByVal unite As String, ByVal obs As String)
f.Range("B" & ligne).Value = code
f.Range("C" & ligne).Value = libelle
f.Range("D" & ligne).Value = valDefaut
f.Range("D" & ligne).Interior.Color = RGB(255, 250, 220)
f.Range("D" & ligne).Font.Color = RGB(0, 51, 153)
f.Range("D" & ligne).Font.Bold = True
f.Range("E" & ligne).Value = unite
f.Range("F" & ligne & ":H" & ligne).Merge
f.Range("F" & ligne).Value = obs
f.Range("B" & ligne & ":H" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":H" & ligne).Borders.Color = RGB(200, 200, 200)
f.Rows(ligne).RowHeight = 22
ligne = ligne + 1
End Sub
Private Sub AjouterLigneCalculLineaire(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal designation As String, ByVal longSaisie As Double, ByVal formEpaisseur As String, ByVal angSaillants As Integer, ByVal angRentrants As Integer)
f.Range("B" & ligne).Value = code
f.Range("C" & ligne).Value = designation
f.Range("D" & ligne).Value = longSaisie
f.Range("D" & ligne).Interior.Color = RGB(255, 250, 220)
f.Range("D" & ligne).Font.Color = RGB(0, 51, 153)
f.Range("D" & ligne).Font.Bold = True
f.Range("E" & ligne).Formula = formEpaisseur
f.Range("F" & ligne).Value = angSaillants
f.Range("F" & ligne).Interior.Color = RGB(255, 250, 220)
f.Range("G" & ligne).Value = angRentrants
f.Range("G" & ligne).Interior.Color = RGB(255, 250, 220)
f.Range("H" & ligne).Formula = "=CALCUL_LINEAIRE_AXE(CFG_MethodeLineaire, D" & ligne & ", E" & ligne & ", F" & ligne & ", G" & ligne & ")"
f.Range("H" & ligne).Font.Bold = True
f.Range("H" & ligne).NumberFormat = "0.000 ""m"""
f.Range("B" & ligne & ":H" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":H" & ligne).Borders.Color = RGB(200, 200, 200)
f.Rows(ligne).RowHeight = 22
ligne = ligne + 1
End Sub
Private Sub AjouterLigneNoeud(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal typeNoeud As String, ByVal nbUnites As Integer, ByVal regle As String, ByVal formEmprise As String, ByVal impact As String)
f.Range("B" & ligne).Value = code
f.Range("C" & ligne).Value = typeNoeud
f.Range("D" & ligne).Value = nbUnites
f.Range("D" & ligne).Interior.Color = RGB(255, 250, 220)
f.Range("D" & ligne).Font.Color = RGB(0, 51, 153)
f.Range("D" & ligne).Font.Bold = True
f.Range("E" & ligne).Value = regle
f.Range("F" & ligne).Formula = formEmprise
f.Range("F" & ligne).NumberFormat = "0.000"
f.Range("G" & ligne).Formula = "=D" & ligne & "*F" & ligne
f.Range("G" & ligne).Font.Bold = True
f.Range("G" & ligne).NumberFormat = "0.000"
f.Range("H" & ligne).Value = impact
f.Range("B" & ligne & ":H" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":H" & ligne).Borders.Color = RGB(200, 200, 200)
f.Rows(ligne).RowHeight = 24
ligne = ligne + 1
End Sub
Private Sub AjouterLigneDerivee(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal designation As String, ByVal regle As String, ByVal formuleVal As String, ByVal ongletDest As String)
f.Range("B" & ligne).Value = code
f.Range("B" & ligne).Font.Bold = True
f.Range("C" & ligne).Value = designation
f.Range("D" & ligne).Value = regle
f.Range("E" & ligne).Formula = formuleVal
f.Range("E" & ligne).Font.Bold = True
f.Range("E" & ligne).NumberFormat = "0.000"
f.Range("F" & ligne).Value = "Metres"
f.Range("G" & ligne).Value = ongletDest
f.Range("H" & ligne).Value = "Chaine automatiquement"
f.Range("B" & ligne & ":H" & ligne).Borders.LineStyle = xlContinuous
f.Range("B" & ligne & ":H" & ligne).Borders.Color = RGB(200, 200, 200)
f.Rows(ligne).RowHeight = 24
ligne = ligne + 1
End Sub

