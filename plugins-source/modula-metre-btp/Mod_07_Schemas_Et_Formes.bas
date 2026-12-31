Attribute VB_Name = "Mod_07_Schemas_Et_Formes"
Option Explicit

' ==============================================================================
' MODULA METRE BTP v2.0 — MODULE 7 : INTERFACE FLUENT DESIGN (STYLE WINDOWS 11)
' Regle absolue : Aucune abreviation et rendu graphique haute finition.
' ==============================================================================

Public Sub SublimerInterfaceFluentDesign()
    Application.ScreenUpdating = False
    
    Dim f As Worksheet
    For Each f In ThisWorkbook.Worksheets
        NettoyerFormesExistantes f
    Next f
    
    ' 1. Banniere Fluent Design + Logo 3D sur chaque feuille avec couleur metier
    CreerBanniereFluent ThisWorkbook.Worksheets("0_Assistant_Projet"), RGB(217, 119, 6), RGB(245, 158, 11), "CONFIGURATION"
    
    If FeuilleExiste("1_Lineaires_Et_Noeuds") Then
        CreerBanniereFluent ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds"), RGB(37, 99, 235), RGB(96, 165, 250), "GEOMETRIE"
        DessinerSchemaArchitectureMulticolore ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds")
    End If
    
    If FeuilleExiste("2_Infrastructure") Then
        CreerBanniereFluent ThisWorkbook.Worksheets("2_Infrastructure"), RGB(71, 85, 105), RGB(148, 163, 184), "FONDATIONS"
    End If
    
    If FeuilleExiste("3_Superstructure") Then
        CreerBanniereFluent ThisWorkbook.Worksheets("3_Superstructure"), RGB(13, 148, 136), RGB(45, 212, 191), "ELEVATION"
    End If
    
    If FeuilleExiste("4_Aciers_Ferraillage") Then
        CreerBanniereFluent ThisWorkbook.Worksheets("4_Aciers_Ferraillage"), RGB(220, 38, 38), RGB(248, 113, 113), "ARMATURES"
    End If
    
    If FeuilleExiste("5_Synthese_Materiaux") Then
        CreerBanniereFluent ThisWorkbook.Worksheets("5_Synthese_Materiaux"), RGB(29, 78, 216), RGB(96, 165, 250), "COMMANDE"
        CreerCartesSyntheseMateriaux ThisWorkbook.Worksheets("5_Synthese_Materiaux")
    End If
    
    If FeuilleExiste("6_Devis_Quantitatif") Then
        CreerBanniereFluent ThisWorkbook.Worksheets("6_Devis_Quantitatif"), RGB(21, 128, 61), RGB(74, 222, 128), "BUDGET"
        CreerCartesTableauDeBordDevis ThisWorkbook.Worksheets("6_Devis_Quantitatif")
    End If
    
    ' 2. Bouton principal Fluent Design sur l'assistant
    CreerBoutonPrincipalAssistant ThisWorkbook.Worksheets("0_Assistant_Projet")
    
    ThisWorkbook.Worksheets("0_Assistant_Projet").Activate
    Application.ScreenUpdating = True
    MsgBox "Interface Fluent Design Windows 11 appliquee sur l'ensemble du classeur !", vbInformation, "Modula Metre BTP v2.0"
End Sub

Private Function FeuilleExiste(ByVal nom As String) As Boolean
    Dim f As Worksheet
    On Error Resume Next
    Set f = ThisWorkbook.Worksheets(nom)
    FeuilleExiste = Not (f Is Nothing)
    On Error GoTo 0
End Function

Private Sub NettoyerFormesExistantes(ByVal f As Worksheet)
    Dim i As Long
    On Error Resume Next
    f.Buttons.Delete
    For i = f.Shapes.Count To 1 Step -1
        If Left(f.Shapes(i).Name, 4) = "UI3D" Then f.Shapes(i).Delete
    Next i
    On Error GoTo 0
End Sub

' ==============================================================================
' 1. BANNIERE DEGRADEE + LOGO 3D FLUENT DESIGN + BADGE METIER
' ==============================================================================
Private Sub CreerBanniereFluent(ByVal f As Worksheet, ByVal couleurPrincipale As Long, ByVal couleurClaire As Long, ByVal texteBadge As String)
    Dim derniereCol As Long
    derniereCol = f.Cells(2, f.Columns.Count).End(xlToLeft).Column
    If derniereCol < 5 Then derniereCol = 5
    
    f.Rows(2).RowHeight = 54
    With f.Range(f.Cells(2, 2), f.Cells(2, derniereCol))
        .Interior.Color = RGB(15, 23, 42)
        .Font.Name = "Calibri"
        .Font.Size = 14
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft
        .IndentLevel = 7
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = couleurPrincipale
    End With
    
    Dim x As Double, y As Double
    x = f.Range("B2").Left + 12
    y = f.Range("B2").Top + 5
    
    ' Calque 1 : Tuile de fond degradee
    Dim tuile As Shape
    Set tuile = f.Shapes.AddShape(msoShapeRoundedRectangle, x, y, 44, 44)
    With tuile
        .Name = "UI3D_Tuile"
        .Adjustments(1) = 0.24
        .Fill.TwoColorGradient msoGradientDiagonalUp, 1
        .Fill.ForeColor.RGB = RGB(15, 23, 42)
        .Fill.BackColor.RGB = couleurPrincipale
        .Line.ForeColor.RGB = couleurClaire
        .Line.Weight = 1
        With .Shadow
            .Type = msoShadow21
            .Blur = 8
            .OffsetX = 2
            .OffsetY = 3
            .Transparency = 0.5
        End With
    End With
    
    ' Calque 2 : Effet verre acrylique translucide
    Dim verre As Shape
    Set verre = f.Shapes.AddShape(msoShapeRoundedRectangle, x + 6, y + 6, 22, 32)
    With verre
        .Name = "UI3D_Verre"
        .Adjustments(1) = 0.2
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Transparency = 0.8
        .Line.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Transparency = 0.45
        .Line.Weight = 0.75
    End With
    
    ' Calque 3 : Volume architectural en relief
    Dim bloc As Shape
    Set bloc = f.Shapes.AddShape(msoShapeRoundedRectangle, x + 17, y + 13, 21, 24)
    With bloc
        .Name = "UI3D_Bloc"
        .Adjustments(1) = 0.22
        .Fill.TwoColorGradient msoGradientDiagonalDown, 1
        .Fill.ForeColor.RGB = couleurClaire
        .Fill.BackColor.RGB = couleurPrincipale
        .Line.Visible = msoFalse
        With .Shadow
            .Type = msoShadow21
            .Blur = 5
            .OffsetX = -2
            .OffsetY = 2
            .Transparency = 0.4
        End With
    End With
    
    ' Calque 4 : Regle blanche de precision
    Dim regle As Shape
    Set regle = f.Shapes.AddShape(msoShapeRectangle, x + 11, y + 22, 22, 5)
    With regle
        .Name = "UI3D_Regle"
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoFalse
    End With
    
    ' Badge pilule a droite de la banniere
    Dim droiteMax As Double
    droiteMax = f.Cells(2, derniereCol).Left + f.Cells(2, derniereCol).Width - 135
    Dim badge As Shape
    Set badge = f.Shapes.AddShape(msoShapeRoundedRectangle, droiteMax, y + 9, 120, 26)
    With badge
        .Name = "UI3D_Badge"
        .Adjustments(1) = 0.5
        .Fill.TwoColorGradient msoGradientHorizontal, 1
        .Fill.ForeColor.RGB = couleurPrincipale
        .Fill.BackColor.RGB = couleurClaire
        .Line.Visible = msoFalse
        With .TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .TextRange.Text = texteBadge
            .TextRange.Font.Name = "Calibri"
            .TextRange.Font.Size = 9.5
            .TextRange.Font.Bold = True
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
    End With
End Sub

' ==============================================================================
' 2. BOUTON PILULE FLUENT DESIGN SUR L'ASSISTANT
' ==============================================================================
Private Sub CreerBoutonPrincipalAssistant(ByVal f As Worksheet)
    Dim derniereLigne As Long
    derniereLigne = f.Cells(f.Rows.Count, "B").End(xlUp).Row + 1
    f.Rows(derniereLigne).RowHeight = 56
    
    Dim btn As Shape
    Set btn = f.Shapes.AddShape(msoShapeRoundedRectangle, f.Range("C" & derniereLigne).Left, f.Range("C" & derniereLigne).Top + 6, 410, 44)
    With btn
        .Name = "UI3D_BoutonGenerer"
        .Adjustments(1) = 0.5
        .Fill.TwoColorGradient msoGradientHorizontal, 1
        .Fill.ForeColor.RGB = RGB(217, 119, 6)
        .Fill.BackColor.RGB = RGB(245, 158, 11)
        .Line.ForeColor.RGB = RGB(253, 230, 138)
        .Line.Weight = 1.25
        .OnAction = "LancerGenerationCompleteDepuisAssistant"
        With .Shadow
            .Type = msoShadow21
            .Blur = 10
            .OffsetX = 0
            .OffsetY = 4
            .Transparency = 0.45
        End With
        With .TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .TextRange.Text = "GENERER LE CLASSEUR DE METRE SUR MESURE"
            .TextRange.Font.Name = "Calibri"
            .TextRange.Font.Size = 12
            .TextRange.Font.Bold = True
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
    End With
End Sub

' ==============================================================================
' 3. CARTES KPI LUMINEUSES EN HAUT DU DEVIS QUANTITATIF
' ==============================================================================
Private Sub CreerCartesTableauDeBordDevis(ByVal f As Worksheet)
    Dim derniereLigne As Long
    derniereLigne = f.Cells(f.Rows.Count, "B").End(xlUp).Row
    If derniereLigne < 10 Then Exit Sub
    
    f.Rows(4).RowHeight = 76
    Dim xBase As Double, yBase As Double
    xBase = f.Range("B4").Left
    yBase = f.Range("B4").Top + 6
    
    ' Carte 1 : Total Hors Taxes
    DessinerUneCarteKPI f, "UI3D_KPI_HT", xBase, yBase, 260, 62, "MONTANT TOTAL HORS TAXES", "=TEXT(G" & derniereLigne - 2 & ",""#,##0"") & "" FCFA""", RGB(30, 41, 59), RGB(71, 85, 105)
    ' Carte 2 : Montant TVA
    DessinerUneCarteKPI f, "UI3D_KPI_TVA", xBase + 275, yBase, 240, 62, "TAXE SUR LA VALEUR AJOUTEE", "=TEXT(G" & derniereLigne - 1 & ",""#,##0"") & "" FCFA""", RGB(217, 119, 6), RGB(245, 158, 11)
    ' Carte 3 : Total TTC
    DessinerUneCarteKPI f, "UI3D_KPI_TTC", xBase + 530, yBase, 280, 62, "BUDGET GLOBAL TTC", "=TEXT(G" & derniereLigne & ",""#,##0"") & "" FCFA""", RGB(21, 128, 61), RGB(34, 197, 94)
End Sub

' ==============================================================================
' 4. CARTES KPI LUMINEUSES EN HAUT DE LA SYNTHESE MATERIAUX
' ==============================================================================
Private Sub CreerCartesSyntheseMateriaux(ByVal f As Worksheet)
f.Rows(3).RowHeight = 76
Dim xBase As Double, yBase As Double
xBase = f.Range("B3").Left
yBase = f.Range("B3").Top + 6
DessinerUneCarteKPI f, "UI3D_MAT_CIM", xBase, yBase, 220, 62, "CIMENT A COMMANDER", "=E5 & "" sacs (50 kg)""", RGB(30, 41, 59), RGB(71, 85, 105)
DessinerUneCarteKPI f, "UI3D_MAT_ACI", xBase + 235, yBase, 220, 62, "ACIERS HAUTE ADHERENCE", "=E11 & "" tonnes""", RGB(185, 28, 28), RGB(239, 68, 68)
DessinerUneCarteKPI f, "UI3D_MAT_PAR", xBase + 470, yBase, 240, 62, "PARPAINGS (PLEINS + CREUX)", "=(E8+E9+E10) & "" blocs""", RGB(29, 78, 216), RGB(59, 130, 246)
End Sub
Private Sub DessinerUneCarteKPI(ByVal f As Worksheet, ByVal nomCarte As String, ByVal x As Double, ByVal y As Double, ByVal larg As Double, ByVal haut As Double, ByVal titreKPI As String, ByVal formuleValeur As String, ByVal c1 As Long, ByVal c2 As Long)
Dim fond As Shape
Set fond = f.Shapes.AddShape(msoShapeRoundedRectangle, x, y, larg, haut)
With fond
.Name = nomCarte & "_Fond"
.Adjustments(1) = 0.2
.Fill.TwoColorGradient msoGradientDiagonalUp, 1
.Fill.ForeColor.RGB = c1
.Fill.BackColor.RGB = c2
.Line.ForeColor.RGB = RGB(255, 255, 255)
.Line.Transparency = 0.6
.Line.Weight = 1
With .Shadow
.Type = msoShadow21
.Blur = 8
.OffsetX = 0
.OffsetY = 3
.Transparency = 0.5
End With
End With
Dim txtTitre As Shape
Set txtTitre = f.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 12, y + 6, larg - 24, 20)
With txtTitre
.Name = nomCarte & "_Titre"
.Line.Visible = msoFalse
.Fill.Visible = msoFalse
.TextFrame2.TextRange.Text = titreKPI
.TextFrame2.TextRange.Font.Name = "Calibri"
.TextFrame2.TextRange.Font.Size = 8.5
.TextFrame2.TextRange.Font.Bold = True
.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(241, 245, 249)
End With
Dim txtVal As Shape
Set txtVal = f.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 12, y + 26, larg - 24, 28)
With txtVal
.Name = nomCarte & "_Val"
.Line.Visible = msoFalse
.Fill.Visible = msoFalse
.TextFrame.Characters.Formula = formuleValeur
.TextFrame2.TextRange.Font.Name = "Calibri"
.TextFrame2.TextRange.Font.Size = 14
.TextFrame2.TextRange.Font.Bold = True
.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
End With
End Sub
' ==============================================================================
' 5. SCHEMA D'ARCHITECTURE MULTICOLORE DANS L'ONGLET LINEAIRES
' ==============================================================================
Private Sub DessinerSchemaArchitectureMulticolore(ByVal f As Worksheet)
Dim gaucheBase As Double, hautBase As Double
gaucheBase = f.Range("J5").Left
hautBase = f.Range("J5").Top
Dim cadre As Shape
Set cadre = f.Shapes.AddShape(msoShapeRoundedRectangle, gaucheBase, hautBase, 360, 260)
With cadre
.Name = "UI3D_SCH_Cadre"
.Adjustments(1) = 0.08
.Fill.TwoColorGradient msoGradientVertical, 1
.Fill.ForeColor.RGB = RGB(255, 255, 255)
.Fill.BackColor.RGB = RGB(241, 245, 249)
.Line.ForeColor.RGB = RGB(148, 163, 184)
.Line.Weight = 1.25
With .Shadow
.Type = msoShadow21
.Blur = 10
.OffsetX = 2
.OffsetY = 4
.Transparency = 0.65
End With
End With
Dim bandeauSchema As Shape
Set bandeauSchema = f.Shapes.AddShape(msoShapeRoundedRectangle, gaucheBase + 10, hautBase + 10, 340, 28)
With bandeauSchema
.Name = "UI3D_SCH_Bandeau"
.Adjustments(1) = 0.3
.Fill.TwoColorGradient msoGradientHorizontal, 1
.Fill.ForeColor.RGB = RGB(15, 23, 42)
.Fill.BackColor.RGB = RGB(37, 99, 235)
.Line.Visible = msoFalse
With .TextFrame2
.VerticalAnchor = msoAnchorMiddle
.TextRange.ParagraphFormat.Alignment = msoAlignCenter
.TextRange.Text = "ILLUSTRATION TECHNIQUE : AXE ET DEDUCTION DES NOEUDS"
.TextRange.Font.Name = "Calibri"
.TextRange.Font.Size = 9.5
.TextRange.Font.Bold = True
.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
End With
End With
' Murs beton en relief
Dim murH As Shape, murV As Shape
Set murH = f.Shapes.AddShape(msoShapeRectangle, gaucheBase + 35, hautBase + 58, 280, 30)
murH.Name = "UI3D_SCH_MurH"
murH.Fill.ForeColor.RGB = RGB(203, 213, 225)
murH.Line.ForeColor.RGB = RGB(71, 85, 105)
Set murV = f.Shapes.AddShape(msoShapeRectangle, gaucheBase + 35, hautBase + 58, 30, 175)
murV.Name = "UI3D_SCH_MurV"
murV.Fill.ForeColor.RGB = RGB(203, 213, 225)
murV.Line.ForeColor.RGB = RGB(71, 85, 105)
' Ligne d'axe rouge
Dim axeH As Shape, axeV As Shape
Set axeH = f.Shapes.AddConnector(msoConnectorStraight, gaucheBase + 50, hautBase + 73, gaucheBase + 315, hautBase + 73)
axeH.Name = "UI3D_SCH_AxeH"
axeH.Line.ForeColor.RGB = RGB(220, 38, 38)
axeH.Line.Weight = 2.25
axeH.Line.DashStyle = msoLineDash
Set axeV = f.Shapes.AddConnector(msoConnectorStraight, gaucheBase + 50, hautBase + 73, gaucheBase + 50, hautBase + 233)
axeV.Name = "UI3D_SCH_AxeV"
axeV.Line.ForeColor.RGB = RGB(220, 38, 38)
axeV.Line.Weight = 2.25
axeV.Line.DashStyle = msoLineDash
' Poteau d'angle bleu electrique
Dim potAngle As Shape
Set potAngle = f.Shapes.AddShape(msoShapeRectangle, gaucheBase + 35, hautBase + 58, 30, 30)
potAngle.Name = "UI3D_SCH_PotAngle"
potAngle.Fill.ForeColor.RGB = RGB(37, 99, 235)
potAngle.Line.ForeColor.RGB = RGB(15, 23, 42)
potAngle.Line.Weight = 1.5
' Poteau intermediaire ambre cuivre
Dim potInter As Shape
Set potInter = f.Shapes.AddShape(msoShapeRectangle, gaucheBase + 165, hautBase + 58, 30, 30)
potInter.Name = "UI3D_SCH_PotInter"
potInter.Fill.ForeColor.RGB = RGB(217, 119, 6)
potInter.Line.ForeColor.RGB = RGB(15, 23, 42)
potInter.Line.Weight = 1.5
' Jonction en T vert emeraude
Dim jonctionT As Shape
Set jonctionT = f.Shapes.AddShape(msoShapeRectangle, gaucheBase + 250, hautBase + 73, 26, 65)
jonctionT.Name = "UI3D_SCH_JonctionT"
jonctionT.Fill.ForeColor.RGB = RGB(13, 148, 136)
jonctionT.Line.ForeColor.RGB = RGB(15, 23, 42)
jonctionT.Line.Weight = 1.5
' Legende detaillee
Dim legende As Shape
Set legende = f.Shapes.AddTextbox(msoTextOrientationHorizontal, gaucheBase + 75, hautBase + 138, 275, 115)
With legende
.Name = "UI3D_SCH_Legende"
.Line.Visible = msoFalse
.Fill.Visible = msoFalse
.TextFrame2.WordWrap = msoTrue
.TextFrame2.TextRange.Text = "• Pointilles rouges : Ligne d'axe (milieu du mur)" & vbCrLf & _
"• Carre bleu (Angle) : Deduction = Largeur / 2" & vbCrLf & _
"• Carre cuivre (Intermediaire) : Deduction = Largeur entiere" & vbCrLf & _
"• Mur vert (Jonction T) : Deduction = Epaisseur / 2"
.TextFrame2.TextRange.Font.Name = "Calibri"
.TextFrame2.TextRange.Font.Size = 9.5
.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(30, 41, 59)
End With
End Sub
