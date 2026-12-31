VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Sh.Name = "0_Assistant_Projet" Then
        ' Masquer/Afficher les details de la mezzanine (lignes 14 et 15)
        If Not Intersect(Target, Sh.Range("C13")) Is Nothing Then
            Sh.Rows("14:15").Hidden = (Sh.Range("C13").Value = "Non")
        End If
        ' Masquer/Afficher les parametres de pente du terrain (lignes 19 et 20)
        If Not Intersect(Target, Sh.Range("C18")) Is Nothing Then
            Sh.Rows("19:20").Hidden = (Sh.Range("C18").Value = "Terrain plat")
        End If
        ' Masquer/Afficher les parametres du bois de coffrage (lignes 31 a 35)
        If Not Intersect(Target, Sh.Range("C30")) Is Nothing Then
            Sh.Rows("31:35").Hidden = (Sh.Range("C30").Value = "Non")
        End If
    End If
End Sub

