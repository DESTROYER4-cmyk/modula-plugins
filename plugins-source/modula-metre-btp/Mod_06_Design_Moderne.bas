Attribute VB_Name = "Mod_06_Design_Moderne"
Option Explicit

' ==============================================================================
' MODULA METRE BTP v2.0 — THEME ARCHITECTE : NOIR CARBONE, TERRACOTTA & OR
' Regle metier : Distances/Surfaces = 2 decimales, Volumes/Poids = 3 decimales.
' ==============================================================================

Public Sub AppliquerThemeArchitecteSansBleu()
    Dim f As Worksheet
    Application.ScreenUpdating = False
    
    For Each f In ThisWorkbook.Worksheets
        StyliserFeuilleArchitecte f
    Next f
    
    On Error Resume Next
    ThisWorkbook.Worksheets("0_Assistant_Projet").Tab.Color = RGB(194, 65, 12)
    ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds").Tab.Color = RGB(28, 25, 23)
    ThisWorkbook.Worksheets("2_Infrastructure").Tab.Color = RGB(87, 83, 78)
    ThisWorkbook.Worksheets("3_Superstructure").Tab.Color = RGB(63, 98, 18)
    ThisWorkbook.Worksheets("4_Aciers_Ferraillage").Tab.Color = RGB(153, 27, 27)
    ThisWorkbook.Worksheets("5_Synthese_Materiaux").Tab.Color = RGB(180, 83, 9)
    ThisWorkbook.Worksheets("6_Devis_Quantitatif").Tab.Color = RGB(161, 98, 7)
    On Error GoTo 0
    
    Application.ScreenUpdating = True
    MsgBox "Theme Architecte et formatage des decimales (2 pour distances, 3 pour volumes/poids) appliques !", vbInformation, "Modula Metre BTP v2.0"
End Sub

Private Sub StyliserFeuilleArchitecte(ByVal f As Worksheet)
    Dim derniereLigne As Long, derniereColonne As Long
    Dim r As Long, c As Long
    Dim cel As Range
    
    f.Activate
    ActiveWindow.DisplayGridlines = False
    
    f.Cells.Font.Name = "Calibri"
    f.Cells.Font.Size = 11
    f.Cells.Font.Color = RGB(28, 25, 23)
    f.Cells.VerticalAlignment = xlCenter
    
    derniereLigne = f.Cells(f.Rows.Count, "B").End(xlUp).Row
    derniereColonne = f.Cells(2, f.Columns.Count).End(xlToLeft).Column
    If derniereLigne < 5 Or derniereColonne < 4 Then Exit Sub
    
    ' 1. Banniere principale
    With f.Range(f.Cells(2, 2), f.Cells(2, derniereColonne))
        .Interior.Color = RGB(24, 24, 27)
        .Font.Size = 14
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(194, 65, 12)
    End With
    f.Rows(2).RowHeight = 40
    
    ' Sous-titre
    If f.Range("B3").Value <> "" Then
        With f.Range(f.Cells(3, 2), f.Cells(3, derniereColonne))
            .Interior.Color = RGB(245, 245, 244)
            .Font.Size = 10
            .Font.Italic = True
            .Font.Color = RGB(87, 83, 78)
            .HorizontalAlignment = xlCenter
        End With
        f.Rows(3).RowHeight = 24
    End If
    
    ' 2. Parcours des lignes
    Dim compteur As Long
    compteur = 0
    
    For r = 4 To derniereLigne
        Dim plage As Range
        Set plage = f.Range(f.Cells(r, 2), f.Cells(r, derniereColonne))
        Dim valB As String
        valB = Trim(CStr(f.Cells(r, 2).Value))
        
        If IsTitreSection(valB) Then
            compteur = 0
            With plage
                .Interior.Color = RGB(231, 229, 228)
                .Font.Bold = True
                .Font.Size = 11
                .Font.Color = RGB(28, 25, 23)
                .HorizontalAlignment = xlLeft
                .IndentLevel = 1
                .Borders.LineStyle = xlNone
                .Borders(xlEdgeLeft).LineStyle = xlContinuous
                .Borders(xlEdgeLeft).Weight = xlThick
                .Borders(xlEdgeLeft).Color = RGB(194, 65, 12)
            End With
            f.Rows(r).RowHeight = 28
            
        ElseIf valB = "Code" Or valB = "Code Lineaire" Or Left(valB, 8) = "Rubrique" Or Left(valB, 11) = "Designation" Or Left(valB, 7) = "Famille" Or Left(valB, 7) = "Ouvrage" Or Left(valB, 8) = "Diametre" Then
            compteur = 0
            With plage
                .Interior.Color = RGB(41, 37, 36)
                .Font.Bold = True
                .Font.Size = 10.5
                .Font.Color = RGB(254, 243, 199)
                .HorizontalAlignment = xlCenter
                .WrapText = True
                .Borders.LineStyle = xlContinuous
                .Borders.Color = RGB(87, 83, 78)
            End With
            f.Rows(r).RowHeight = 32
            
        ElseIf InStr(1, valB, "TOTAL", vbTextCompare) > 0 Or InStr(1, valB, "TAXE", vbTextCompare) > 0 Then
            compteur = 0
            With plage
                .Interior.Color = RGB(254, 243, 199)
                .Font.Bold = True
                .Font.Color = RGB(28, 25, 23)
                .Borders.LineStyle = xlContinuous
                .Borders.Color = RGB(217, 119, 6)
            End With
            f.Rows(r).RowHeight = 28
            
        ElseIf valB <> "" Or CStr(f.Cells(r, 3).Value) <> "" Then
            compteur = compteur + 1
            Dim fond As Long
            fond = IIf(compteur Mod 2 = 0, RGB(250, 250, 249), RGB(255, 255, 255))
            
            With plage
                .WrapText = True
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = RGB(214, 211, 209)
            End With
            
            For c = 2 To derniereColonne
                Set cel = f.Cells(r, c)
                Dim enteteCol As String
                enteteCol = LCase(Trim(CStr(f.Cells(4, c).Value) & " " & CStr(f.Cells(5, c).Value)))
                
                If EstCelluleSaisie(cel.Interior.Color) Then
                    cel.Interior.Color = RGB(255, 237, 213)
                    cel.Font.Color = RGB(154, 52, 18)
                    cel.Font.Bold = True
                    cel.HorizontalAlignment = xlCenter
                Else
                    cel.Interior.Color = fond
                    If c = 2 Or IsNumeric(cel.Value) Then
                        cel.HorizontalAlignment = xlCenter
                    Else
                        cel.HorizontalAlignment = xlLeft
                        cel.IndentLevel = 1
                    End If
                End If
                
                ' Application des decimales selon la grandeur physique
                If IsNumeric(cel.Value) And cel.Value <> "" And c > 2 Then
                    If InStr(enteteCol, "volume") > 0 Or InStr(enteteCol, "m3") > 0 Or InStr(enteteCol, "sable") > 0 Or InStr(enteteCol, "gravier") > 0 Or InStr(enteteCol, "tonnes") > 0 Or InStr(enteteCol, "poids") > 0 Then
                        cel.NumberFormat = "#,##0.000"
                    ElseIf InStr(enteteCol, "longueur") > 0 Or InStr(enteteCol, "largeur") > 0 Or InStr(enteteCol, "hauteur") > 0 Or InStr(enteteCol, "profondeur") > 0 Or InStr(enteteCol, "epaisseur") > 0 Or InStr(enteteCol, "surface") > 0 Or InStr(enteteCol, "surf.") > 0 Or InStr(enteteCol, "coffrage") > 0 Or InStr(enteteCol, "m2") > 0 Or InStr(enteteCol, "lineaire") > 0 Then
                        cel.NumberFormat = "#,##0.00"
                    ElseIf InStr(enteteCol, "fcfa") > 0 Or InStr(enteteCol, "prix") > 0 Or InStr(enteteCol, "montant") > 0 Or InStr(enteteCol, "nombre") > 0 Or InStr(enteteCol, "parpaings") > 0 Or InStr(enteteCol, "diametre") > 0 Then
                        cel.NumberFormat = "#,##0"
                    ElseIf Int(cel.Value) = cel.Value Then
                        cel.NumberFormat = "#,##0"
                    Else
                        cel.NumberFormat = "#,##0.00"
                    End If
                End If
            Next c
            
            If Not f.Rows(r).Hidden Then
                f.Rows(r).EntireRow.AutoFit
                f.Rows(r).RowHeight = f.Rows(r).RowHeight + 8
            End If
        End If
    Next r
    
    ActiveWindow.FreezePanes = False
    f.Range("B6").Select
    ActiveWindow.FreezePanes = True
    f.Range("B2").Select
End Sub

Private Function IsTitreSection(ByVal texte As String) As Boolean
    If Len(texte) < 3 Then Exit Function
    If Left(texte, 4) = "LOT " Or Left(texte, 6) = "RECAP " Then IsTitreSection = True: Exit Function
    If IsNumeric(Left(texte, 1)) And Mid(texte, 2, 1) = "." Then IsTitreSection = True: Exit Function
    If Left(texte, 2) = "I." Or Left(texte, 3) = "II." Or Left(texte, 4) = "III." Or Left(texte, 3) = "IV." Or Left(texte, 2) = "V." Then IsTitreSection = True
End Function

Private Function EstCelluleSaisie(ByVal couleur As Long) As Boolean
    EstCelluleSaisie = (couleur = RGB(255, 250, 220) Or couleur = RGB(254, 249, 231) Or couleur = RGB(254, 243, 199) Or couleur = RGB(255, 237, 213))
End Function

Public Sub ExporterCodePourGitHub()
    Dim dossierExport As String
    dossierExport = ThisWorkbook.Path & "\src\"
    
    If Dir(dossierExport, vbDirectory) = "" Then MkDir dossierExport
    
    Dim composant As Object
    For Each composant In ThisWorkbook.VBProject.VBComponents
        If composant.Type = 1 Then ' Modules standards (.bas)
            composant.Export dossierExport & composant.Name & ".bas"
        ElseIf composant.Name = "ThisWorkbook" Then
            composant.Export dossierExport & "ThisWorkbook.cls"
        End If
    Next composant
    
    MsgBox "Tous les fichiers sources ont ete exportes dans le dossier : " & dossierExport, vbInformation, "Export GitHub"
End Sub

