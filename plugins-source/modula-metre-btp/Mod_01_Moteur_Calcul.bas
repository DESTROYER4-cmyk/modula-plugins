Attribute VB_Name = "Mod_01_Moteur_Calcul"
Option Explicit

' ==============================================================================
' MODULA METRE BTP v2.0 — MODULE 1 : MOTEUR DE CALCUL ET STRUCTURES DE DONNEES
' Regle absolue : Aucune abreviation dans les noms, libelles et explications.
' ==============================================================================

Public Type ParametresProjetBTP
    ' 1. Identification generale
    NomDuProjet As String
    LocalisationChantier As String
    NomAuteurEtude As String
    DateEtude As String
    
    ' 2. Morphologie verticale du batiment (etages superieurs, sous-sols et mezzanine)
    NombreEtagesSuperieursElevation As Integer  ' 0 = Rez-de-chaussee seul, 1 = R+1, 2 = R+2...
    NombreNiveauxSousSolEnterres As Integer     ' 0 = Aucun sous-sol, 1 = 1 niveau de sous-sol, 2 = 2 niveaux...
    PresenceMezzanineInterieure As Boolean      ' Vrai = Plancher partiel interieur en surplomb
    SurfaceMezzanineMetresCarres As Double      ' Surface du plancher de la mezzanine (en metres carres)
    LineaireGardeCorpsMezzanineMetres As Double ' Longueur du garde-corps en bordure de vide (en metres)
    TypeToiture As String                       ' "Toiture-terrasse en beton arme" ou "Toiture inclinee (charpente et couverture)"
    
    ' 3. Topographie du terrain et fondations
    TopographieTerrain As String
    DeniveleTerrainMetres As Double
    ModeAdaptationPente As String
    SystemeFondation As String
    
    ' 4. Dallage au sol
    MomentCoulageDallage As String
    FerraillageDallage As String
    PresenceFilmPolyane As Boolean
    
    ' 5. Structure en elevation, voiles et coffrages
    PresenceVoilesBetonArme As Boolean
    TypePlancherIntermediaire As String
    ModeExecutionLinteaux As String
    CalculerCoffrageEtBois As Boolean
    
    ' 6. Dimensions du bois de coffrage
    LargeurPlancheBoisCentimetres As Double
    LongueurPlancheBoisMetres As Double
    NombreReemploisBois As Integer
    TauxPerteBoisPourcent As Double
    
    ' 7. Regles de metre et majorations
    MethodeReleveLineaire As String
    TauxCasseParpaingsPourcent As Double
    TauxPerteAciersPourcent As Double
    CoefficientFoisonnementTerres As Double
    TauxTaxeValeurAjouteePourcent As Double
End Type

Public ConfigurationActive As ParametresProjetBTP

' ==============================================================================
' FONCTION 1 : CONVERSION DES LINEAIRES VERS L AXE SELON LA METHODE DE RELEVE
' ==============================================================================
Public Function CALCUL_LINEAIRE_AXE(ByVal MethodeReleve As String, _
                                    ByVal LongueurSaisieMetres As Double, _
                                    ByVal EpaisseurMurMetres As Double, _
                                    ByVal NombreAnglesSaillants As Integer, _
                                    Optional ByVal NombreAnglesRentrants As Integer = 0) As Double
    Application.Volatile
    Dim differenceAngles As Integer
    differenceAngles = NombreAnglesSaillants - NombreAnglesRentrants
    
    If InStr(1, MethodeReleve, "Hors-oeuvre", vbTextCompare) > 0 Then
        CALCUL_LINEAIRE_AXE = LongueurSaisieMetres - (differenceAngles * EpaisseurMurMetres)
    ElseIf InStr(1, MethodeReleve, "Dans-oeuvre", vbTextCompare) > 0 Then
        CALCUL_LINEAIRE_AXE = LongueurSaisieMetres + (differenceAngles * EpaisseurMurMetres)
    Else
        CALCUL_LINEAIRE_AXE = LongueurSaisieMetres
    End If
    
    If CALCUL_LINEAIRE_AXE < 0 Then CALCUL_LINEAIRE_AXE = 0
    CALCUL_LINEAIRE_AXE = Round(CALCUL_LINEAIRE_AXE, 3)
End Function

' ==============================================================================
' FONCTION 2 : NOMBRE DE PARPAINGS (JOINTS DE MORTIER ET CASSE INCLUS)
' ==============================================================================
Public Function NOMBRE_PARPAINGS(ByVal SurfaceNetteMetresCarres As Double, _
                                 ByVal LongueurBlocCentimetres As Double, _
                                 ByVal HauteurBlocCentimetres As Double, _
                                 ByVal EpaisseurJointCentimetres As Double, _
                                 ByVal TauxCassePourcent As Double) As Long
    Application.Volatile
    If SurfaceNetteMetresCarres <= 0 Or LongueurBlocCentimetres <= 0 Or HauteurBlocCentimetres <= 0 Then
        NOMBRE_PARPAINGS = 0
        Exit Function
    End If
    
    Dim surfaceUnitaireMetresCarres As Double
    surfaceUnitaireMetresCarres = ((LongueurBlocCentimetres + EpaisseurJointCentimetres) / 100#) * _
                                  ((HauteurBlocCentimetres + EpaisseurJointCentimetres) / 100#)
    
    Dim nombreBrut As Double
    nombreBrut = (SurfaceNetteMetresCarres / surfaceUnitaireMetresCarres) * (1# + (TauxCassePourcent / 100#))
    
    NOMBRE_PARPAINGS = Application.WorksheetFunction.RoundUp(nombreBrut, 0)
End Function

' ==============================================================================
' FONCTION 3 : POIDS DES ACIERS HAUTE ADHERENCE (RECOUVREMENTS 12m + CHUTES)
' ==============================================================================
Public Function POIDS_ACIER_COMPLET(ByVal DiametreMillimetres As Double, _
                                    ByVal LongueurUnitaireMetres As Double, _
                                    ByVal NombreTotalBarres As Double, _
                                    ByVal TauxPertePourcent As Double, _
                                    Optional ByVal InclureRecouvrementAutomatique As Boolean = True) As Double
    Application.Volatile
    If DiametreMillimetres <= 0 Or LongueurUnitaireMetres <= 0 Or NombreTotalBarres <= 0 Then
        POIDS_ACIER_COMPLET = 0
        Exit Function
    End If
    
    Dim longueurReelleBarreMetres As Double
    Dim nombreRecouvrements As Long
    Dim longueurUnRecouvrementMetres As Double
    
    longueurReelleBarreMetres = LongueurUnitaireMetres
    
    If InclureRecouvrementAutomatique And LongueurUnitaireMetres > 12# Then
        nombreRecouvrements = Int((LongueurUnitaireMetres - 0.001) / 12#)
        longueurUnRecouvrementMetres = 40# * (DiametreMillimetres / 1000#)
        longueurReelleBarreMetres = LongueurUnitaireMetres + (nombreRecouvrements * longueurUnRecouvrementMetres)
    End If
    
    Dim longueurTotaleMetres As Double
    longueurTotaleMetres = longueurReelleBarreMetres * NombreTotalBarres * (1# + (TauxPertePourcent / 100#))
    
    Dim poidsLineiqueKilogrammesParMetre As Double
    poidsLineiqueKilogrammesParMetre = (DiametreMillimetres ^ 2) / 162.162
    
    POIDS_ACIER_COMPLET = Round(longueurTotaleMetres * poidsLineiqueKilogrammesParMetre, 2)
End Function

' ==============================================================================
' FONCTION 4 : COMPOSANTS DU BETON SELON LE DOSAGE EN CIMENT
' ==============================================================================
Public Function COMPOSANT_BETON(ByVal VolumeBetonMetresCubes As Double, _
                                ByVal DosageCimentKilogrammesParMetreCube As Double, _
                                ByVal TypeComposant As String) As Double
    Application.Volatile
    If VolumeBetonMetresCubes <= 0 Then
        COMPOSANT_BETON = 0
        Exit Function
    End If
    
    Dim ratioSable As Double, ratioGravier As Double, ratioEau As Double
    
    Select Case DosageCimentKilogrammesParMetreCube
        Case Is <= 150
            ratioSable = 0.45: ratioGravier = 0.8: ratioEau = 90
        Case 151 To 250
            ratioSable = 0.45: ratioGravier = 0.8: ratioEau = 135
        Case 251 To 300
            ratioSable = 0.42: ratioGravier = 0.8: ratioEau = 155
        Case Else
            ratioSable = 0.4: ratioGravier = 0.8: ratioEau = 175
    End Select
    
    Select Case UCase(Trim(TypeComposant))
        Case "CIMENT_SACS_50KG"
            COMPOSANT_BETON = Round((VolumeBetonMetresCubes * DosageCimentKilogrammesParMetreCube) / 50#, 2)
        Case "SABLE_METRES_CUBES"
            COMPOSANT_BETON = Round(VolumeBetonMetresCubes * ratioSable, 3)
        Case "GRAVIER_METRES_CUBES"
            COMPOSANT_BETON = Round(VolumeBetonMetresCubes * ratioGravier, 3)
        Case "EAU_LITRES"
            COMPOSANT_BETON = Round(VolumeBetonMetresCubes * ratioEau, 1)
        Case Else
            COMPOSANT_BETON = 0
    End Select
End Function

' ==============================================================================
' FONCTION 5 : SURFACE DE COFFRAGE EN METRES CARRES SELON LA NATURE DE L OUVRAGE
' ==============================================================================
Public Function SURFACE_COFFRAGE(ByVal TypeOuvrage As String, _
                                 ByVal NombreElements As Double, _
                                 ByVal DimensionLongueurMetres As Double, _
                                 ByVal DimensionLargeurMetres As Double, _
                                 ByVal DimensionHauteurOuEpaisseurMetres As Double) As Double
    Application.Volatile
    If NombreElements <= 0 Then
        SURFACE_COFFRAGE = 0
        Exit Function
    End If
    
    Dim surfaceUnitaire As Double
    
    Select Case UCase(Trim(TypeOuvrage))
        Case "SEMELLES_ISOLEES"
            surfaceUnitaire = 2# * (DimensionLongueurMetres + DimensionLargeurMetres) * DimensionHauteurOuEpaisseurMetres
        Case "SEMELLES_FILANTES", "LONGRINES"
            surfaceUnitaire = 2# * DimensionLongueurMetres * DimensionHauteurOuEpaisseurMetres
        Case "POTEAUX", "AMORCES_POTEAUX", "RAIDISSEURS"
            surfaceUnitaire = 2# * (DimensionLongueurMetres + DimensionLargeurMetres) * DimensionHauteurOuEpaisseurMetres
        Case "VOILES_BETON_ARME"
            surfaceUnitaire = 2# * DimensionLongueurMetres * DimensionHauteurOuEpaisseurMetres
        Case "POUTRES", "LINTEAUX", "CHAINAGE"
            surfaceUnitaire = (2# * DimensionHauteurOuEpaisseurMetres + DimensionLargeurMetres) * DimensionLongueurMetres
        Case "DALLE_PLEINE", "PALIER_ESCALIER"
            surfaceUnitaire = DimensionLongueurMetres * DimensionLargeurMetres
        Case "PAILLASSE_ESCALIER"
            surfaceUnitaire = (DimensionLongueurMetres * DimensionLargeurMetres) + (2# * DimensionLongueurMetres * DimensionHauteurOuEpaisseurMetres)
        Case "CONTREMARCHES_ESCALIER"
            surfaceUnitaire = DimensionLongueurMetres * DimensionHauteurOuEpaisseurMetres
        Case Else
            surfaceUnitaire = 0
    End Select
    
    SURFACE_COFFRAGE = Round(NombreElements * surfaceUnitaire, 2)
End Function

' ==============================================================================
' FONCTION 6 : NOMBRE DE PLANCHES DE BOIS DE COFFRAGE A COMMANDER
' ==============================================================================
Public Function NOMBRE_PLANCHES_COFFRAGE(ByVal SurfaceTotaleCoffrageMetresCarres As Double, _
                                         ByVal LargeurPlancheCentimetres As Double, _
                                         ByVal LongueurPlancheMetres As Double, _
                                         ByVal NombreReemplois As Integer, _
                                         ByVal TauxPerteDecoupePourcent As Double) As Long
    Application.Volatile
    If SurfaceTotaleCoffrageMetresCarres <= 0 Or LargeurPlancheCentimetres <= 0 Or LongueurPlancheMetres <= 0 Then
        NOMBRE_PLANCHES_COFFRAGE = 0
        Exit Function
    End If
    
    If NombreReemplois < 1 Then NombreReemplois = 1
    
    Dim surfaceUnePlancheMetresCarres As Double
    surfaceUnePlancheMetresCarres = (LargeurPlancheCentimetres / 100#) * LongueurPlancheMetres
    
    Dim surfaceApprovisionnement As Double
    surfaceApprovisionnement = (SurfaceTotaleCoffrageMetresCarres / NombreReemplois) * (1# + (TauxPerteDecoupePourcent / 100#))
    
    NOMBRE_PLANCHES_COFFRAGE = Application.WorksheetFunction.RoundUp(surfaceApprovisionnement / surfaceUnePlancheMetresCarres, 0)
End Function

' ==============================================================================
' FONCTION 7 : HAUTEUR MOYENNE DE SOUBASSEMENT SELON LA PENTE DU TERRAIN
' ==============================================================================
Public Function HAUTEUR_SOUBASSEMENT_MOYENNE(ByVal TopographieTerrain As String, _
                                             ByVal HauteurBasePointHautMetres As Double, _
                                             ByVal DeniveleTerrainMetres As Double, _
                                             ByVal ModeAdaptationPente As String) As Double
    Application.Volatile
    If InStr(1, TopographieTerrain, "plat", vbTextCompare) > 0 Or DeniveleTerrainMetres <= 0 Then
        HAUTEUR_SOUBASSEMENT_MOYENNE = HauteurBasePointHautMetres
        Exit Function
    End If
    
    If InStr(1, ModeAdaptationPente, "soubassement", vbTextCompare) > 0 Then
        HAUTEUR_SOUBASSEMENT_MOYENNE = Round(HauteurBasePointHautMetres + (DeniveleTerrainMetres / 2#), 3)
    Else
        HAUTEUR_SOUBASSEMENT_MOYENNE = HauteurBasePointHautMetres
    End If
End Function

' ==============================================================================
' FONCTION 8 : VOLUME DE TERRASSEMENT COMPLEMENTAIRE POUR MISE A NIVEAU (PENTE)
' ==============================================================================
Public Function VOLUME_TERRASSEMENT_PENTE(ByVal TopographieTerrain As String, _
                                          ByVal SurfaceEmpriseMetresCarres As Double, _
                                          ByVal DeniveleTerrainMetres As Double) As Double
    Application.Volatile
    If InStr(1, TopographieTerrain, "plat", vbTextCompare) > 0 Or DeniveleTerrainMetres <= 0 Or SurfaceEmpriseMetresCarres <= 0 Then
        VOLUME_TERRASSEMENT_PENTE = 0
        Exit Function
    End If
    
    VOLUME_TERRASSEMENT_PENTE = Round(SurfaceEmpriseMetresCarres * (DeniveleTerrainMetres / 2#), 3)
End Function


