Attribute VB_Name = "Mod_02_Assistant_Projet"
Option Explicit

' ==============================================================================
' MODULA METRE BTP v2.0 — MODULE 2 : ASSISTANT INTERACTIF COMPLET
' Regle absolue : Aucune abreviation et questions explicites par niveau.
' ==============================================================================

Public Sub InitialiserAssistantProjet()
    Dim feuilleAssistant As Worksheet
    Dim feuilleTemp As Worksheet
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Set feuilleTemp = ThisWorkbook.Worksheets.Add
    feuilleTemp.Name = "Temp_Initialisation"
    
    Dim f As Worksheet
    For Each f In ThisWorkbook.Worksheets
        If f.Name <> "Temp_Initialisation" Then f.Delete
    Next f
    
    Set feuilleAssistant = ThisWorkbook.Worksheets.Add
    feuilleAssistant.Name = "0_Assistant_Projet"
    feuilleTemp.Delete
    
    With feuilleAssistant
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 11
        .Activate
        ActiveWindow.DisplayGridlines = True
        
        .Range("B2:E2").Merge
        .Range("B2").Value = "MODULA METRE BTP v2.0 — ASSISTANT DE CONFIGURATION DU PROJET"
        .Range("B2").Font.Size = 15
        .Range("B2").Font.Bold = True
        .Range("B2").Font.Color = RGB(255, 255, 255)
        .Range("B2:E2").Interior.Color = RGB(24, 58, 90)
        .Rows(2).RowHeight = 32
        
        .Range("B3:E3").Merge
        .Range("B3").Value = "Distinguez clairement les etages superieurs en elevation, les niveaux de sous-sol enterres et la mezzanine. Seuls les ouvrages retenus seront generes."
        .Range("B3").Font.Italic = True
        .Range("B3").Font.Color = RGB(60, 60, 60)
        .Rows(3).RowHeight = 22
        
        .Range("B5").Value = "Rubrique / Parametre constructif"
        .Range("C5").Value = "Valeur ou choix retenu (saisie)"
        .Range("D5").Value = "Unite / Format"
        .Range("E5").Value = "Impact technique sur la generation des tableaux de metre"
        
        With .Range("B5:E5")
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(47, 85, 151)
            .RowHeight = 26
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With
        
        Dim ligne As Long
        ligne = 6
        
        ' SECTION 1 : IDENTIFICATION
        AjouterTitreSection feuilleAssistant, ligne, "1. IDENTIFICATION GENERALE DU PROJET"
        AjouterLigneSaisie feuilleAssistant, ligne, "Nom complet du projet", "Construction Villa R+1 — Modele Type", "Texte libre", "Titre reporte sur tous les onglets de metre et le devis quantitatif.", "CFG_NomProjet"
        AjouterLigneSaisie feuilleAssistant, ligne, "Localisation du chantier", "Lome, Togo", "Texte libre", "Lieu d execution des travaux.", "CFG_Localisation"
        AjouterLigneSaisie feuilleAssistant, ligne, "Nom de l auteur de l etude", "Bureau d Etudes Techniques", "Texte libre", "Responsable de l avant-metre.", "CFG_Auteur"
        
        ' SECTION 2 : MORPHOLOGIE VERTICALE (ETAGES SUPERIEURS, SOUS-SOLS, MEZZANINE)
        AjouterTitreSection feuilleAssistant, ligne, "2. MORPHOLOGIE VERTICALE : ETAGES SUPERIEURS, SOUS-SOLS ET MEZZANINE"
        AjouterLigneSaisie feuilleAssistant, ligne, "Nombre d etages superieurs en elevation (au-dessus du rez-de-chaussee)", 1, "Nombre entier (0 = Rez-de-chaussee seul, 1 = R+1, 2 = R+2...)", "Multiplie les poteaux, murs exterieurs, cloisons, planchers superieurs et escaliers d etage.", "CFG_NbEtagesSup"
        AjouterLigneSaisie feuilleAssistant, ligne, "Nombre de niveaux de sous-sol enterres (en dessous du rez-de-chaussee)", 0, "Nombre entier (0 = Aucun sous-sol, 1 = 1 sous-sol, 2 = 2 sous-sols...)", "Genere l excavation en pleine masse, les voiles peripheriques de soutenement, poteaux, dalles et escaliers de sous-sol.", "CFG_NbSousSols"
        AjouterLigneListe feuilleAssistant, ligne, "Presence d une mezzanine interieure (plancher partiel en surplomb)", "Non", "Oui,Non", "Cree un plancher interieur partiel, ses poutres/poteaux, son garde-corps et son escalier d acces.", "CFG_Mezzanine"
        AjouterLigneSaisie feuilleAssistant, ligne, "Surface du plancher de la mezzanine interieure", 35, "Metres carres", "Surface nette du plancher en surplomb (prise en compte uniquement si mezzanine = Oui).", "CFG_SurfMezzanine"
        AjouterLigneSaisie feuilleAssistant, ligne, "Lineaire de garde-corps en bordure de vide de la mezzanine", 8.5, "Metres lineaires", "Longueur de protection le long du vide de la mezzanine.", "CFG_GardeCorpsMezz"
        AjouterLigneListe feuilleAssistant, ligne, "Type de toiture retenu au dernier niveau", "Toiture-terrasse en beton arme", "Toiture-terrasse en beton arme,Toiture inclinee (charpente et couverture)", "Determine la creation d une dalle haute en beton arme ou d une charpente avec couverture.", "CFG_Toiture"
        
        ' SECTION 3 : TOPOGRAPHIE DU TERRAIN ET FONDATIONS
        AjouterTitreSection feuilleAssistant, ligne, "3. TOPOGRAPHIE DU TERRAIN ET SYSTEME DE FONDATION"
        AjouterLigneListe feuilleAssistant, ligne, "Topographie du terrain naturel", "Terrain plat", "Terrain plat,Terrain en pente (denivele)", "Masque les parametres de pente si le terrain est plat.", "CFG_Topographie"
        AjouterLigneSaisie feuilleAssistant, ligne, "Denivele total du terrain sur l emprise du batiment", 0, "Metres", "Difference d altitude entre le point haut et le point bas.", "CFG_Denivele"
        AjouterLigneListe feuilleAssistant, ligne, "Mode d adaptation a la pente du terrain", "Rattrapage par hauteur de soubassement", "Rattrapage par hauteur de soubassement,Terrassement en deblai de mise a niveau", "Adapte la hauteur de soubassement ou cree un poste de terrassement de mise a niveau.", "CFG_AdaptPente"
        AjouterLigneListe feuilleAssistant, ligne, "Systeme de fondation principal", "Mixte (semelles isolees et filantes)", "Semelles isolees uniquement,Semelles filantes uniquement,Mixte (semelles isolees et filantes),Radier general en beton arme,Fondations profondes (puits ou pieux)", "Ne cree dans l onglet Infrastructure que les fouilles, betons et aciers du systeme choisi.", "CFG_Fondation"
        
        ' SECTION 4 : DALLAGE AU SOL
        AjouterTitreSection feuilleAssistant, ligne, "4. EXECUTION ET FERRAILLAGE DU DALLAGE AU SOL"
        AjouterLigneListe feuilleAssistant, ligne, "Moment de coulage du dallage au sol", "Apres elevation des murs (surface dans-oeuvre deduite)", "Apres elevation des murs (surface dans-oeuvre deduite),Avant elevation des murs (surface totale)", "Ajuste la surface du dallage en deduisant les murs, poteaux et voiles si coule apres.", "CFG_CoulageDallage"
        AjouterLigneListe feuilleAssistant, ligne, "Mode de ferraillage du dallage au sol", "Dallage arme par treillis soude", "Dallage non arme,Dallage arme par treillis soude,Dallage arme par quadrillage acier haute adherence", "Cree uniquement les armatures correspondantes dans le bordereau de ferraillage.", "CFG_AcierDallage"
        AjouterLigneListe feuilleAssistant, ligne, "Pose d un film polyane d etancheite sous dallage", "Oui", "Oui,Non", "Ajoute ou retire le film polyethylene dans la synthese materiaux.", "CFG_Polyane"
        
        ' SECTION 5 : STRUCTURE EN ELEVATION, VOILES ET COFFRAGES
        AjouterTitreSection feuilleAssistant, ligne, "5. STRUCTURE EN ELEVATION, VOILES EN BETON ARME ET COFFRAGES"
        AjouterLigneListe feuilleAssistant, ligne, "Presence de voiles en beton arme (hors sous-sol)", "Non", "Oui,Non", "Ajoute les voiles de contreventement ou cage d ascenseur en elevation.", "CFG_Voiles"
        AjouterLigneListe feuilleAssistant, ligne, "Type de planchers intermediaires et mezzanine", "Plancher a corps creux (hourdis et poutrelles)", "Plancher a corps creux (hourdis et poutrelles),Dalle pleine en beton arme", "Adapte le metre des planchers et armatures.", "CFG_Plancher"
        AjouterLigneListe feuilleAssistant, ligne, "Mode d execution des linteaux", "Linteaux isoles au-dessus de chaque ouverture", "Linteaux isoles au-dessus de chaque ouverture,Chainage linteau filant continu", "Calcule les linteaux sur les ouvertures ou en chainage continu.", "CFG_Linteaux"
        AjouterLigneListe feuilleAssistant, ligne, "Calculer les surfaces de coffrage et le bois", "Oui", "Oui,Non", "Si Non : masque les parametres bois et retire la colonne coffrage des tableaux.", "CFG_Coffrage"
        
        ' SECTION 6 : BOIS DE COFFRAGE (Lignes 31 a 35)
        AjouterTitreSection feuilleAssistant, ligne, "6. PARAMETRES DU BOIS DE COFFRAGE"
        AjouterLigneSaisie feuilleAssistant, ligne, "Largeur commerciale d une planche de coffrage", 25, "Centimetres", "Largeur standard des planches utilisees sur le chantier.", "CFG_LargBois"
        AjouterLigneSaisie feuilleAssistant, ligne, "Longueur commerciale d une planche de coffrage", 4, "Metres", "Longueur commerciale d une planche achetee.", "CFG_LongBois"
        AjouterLigneSaisie feuilleAssistant, ligne, "Nombre de reemplois prevus pour le bois", 3, "Nombre entier", "Nombre d utilisations successives des memes planches.", "CFG_ReemploiBois"
        AjouterLigneSaisie feuilleAssistant, ligne, "Taux de perte et decoupe du bois de coffrage", 10, "Pour cent (%)", "Majoration pour chutes de sciage et casse au decoffrage.", "CFG_PerteBois"
        
        ' SECTION 7 : REGLES DE RELEVE ET PERTES (Ligne 36)
        AjouterTitreSection feuilleAssistant, ligne, "7. REGLES DE RELEVE DES LINEAIRES ET MAJORATIONS DE PERTES"
        .Range("B" & ligne - 1).Formula = "=IF($C$30=""Oui"", ""7. REGLES DE RELEVE DES LINEAIRES ET MAJORATIONS DE PERTES"", ""6. REGLES DE RELEVE DES LINEAIRES ET MAJORATIONS DE PERTES"")"
        
AjouterLigneListe feuilleAssistant, ligne, "Methode de releve des lineaires de murs", "Hors-oeuvre (exterieur murs)", "Hors-oeuvre (exterieur murs),Dans-oeuvre (interieur murs),Axe (milieu des murs)", "Definit la conversion automatique vers l axe des murs.", "CFG_MethodeLineaire"
AjouterLigneSaisie feuilleAssistant, ligne, "Taux de casse et perte sur les parpaings", 5, "Pour cent (%)", "Majoration appliquee au nombre brut de blocs.", "CFG_CasseParpaing"
AjouterLigneSaisie feuilleAssistant, ligne, "Taux de perte et chutes sur les aciers haute adherence", 5, "Pour cent (%)", "Majoration appliquee en plus des recouvrements tous les 12 metres.", "CFG_PerteAcier"
AjouterLigneSaisie feuilleAssistant, ligne, "Coefficient de foisonnement des terres", 1.25, "Coefficient", "Multiplicateur applique au volume en place pour l evacuation des terres.", "CFG_Foisonnement"
AjouterLigneSaisie feuilleAssistant, ligne, "Taux de taxe sur la valeur ajoutee (TVA)", 18, "Pour cent (%)", "Taux applicable au devis estimatif (saisir 0 si exonere).", "CFG_TVA"
ligne = ligne + 1
Dim boutonGenerer As Button
Set boutonGenerer = .Buttons.Add(.Range("C" & ligne).Left, .Range("C" & ligne).Top, 360, 38)
With boutonGenerer
.Caption = "GENERER LE CLASSEUR DE METRE SUR MESURE"
.OnAction = "LancerGenerationCompleteDepuisAssistant"
.Font.Name = "Calibri"
.Font.Size = 12
.Font.Bold = True
End With
.Columns("A").ColumnWidth = 3
.Columns("B").ColumnWidth = 56
.Columns("C").ColumnWidth = 48
.Columns("D").ColumnWidth = 36
.Columns("E").ColumnWidth = 68
.Range("B6:E" & ligne - 2).WrapText = True
' Masquage initial des options non actives par defaut (Mezzanine = Non, Terrain = plat)
.Rows("14:15").Hidden = True
.Rows("19:20").Hidden = True
End With
AppliquerThemeArchitecteSansBleu
Application.DisplayAlerts = True
Application.ScreenUpdating = True
MsgBox "Assistant mis a jour avec distinction etages superieurs, sous-sols et mezzanine !", vbInformation, "Modula Metre BTP v2.0"
End Sub
Private Sub AjouterTitreSection(ByVal feuille As Worksheet, ByRef ligne As Long, ByVal titre As String)
feuille.Range("B" & ligne & ":E" & ligne).Merge
With feuille.Range("B" & ligne)
.Value = titre
.Font.Bold = True
.Font.Size = 11
.Font.Color = RGB(24, 58, 90)
End With
feuille.Range("B" & ligne & ":E" & ligne).Interior.Color = RGB(217, 225, 242)
feuille.Rows(ligne).RowHeight = 24
ligne = ligne + 1
End Sub
Private Sub AjouterLigneSaisie(ByVal feuille As Worksheet, ByRef ligne As Long, ByVal libelle As String, ByVal valeurDefaut As Variant, ByVal unite As String, ByVal description As String, ByVal nomPlage As String)
feuille.Range("B" & ligne).Value = libelle
feuille.Range("C" & ligne).Value = valeurDefaut
feuille.Range("D" & ligne).Value = unite
feuille.Range("E" & ligne).Value = description
With feuille.Range("C" & ligne)
.Interior.Color = RGB(255, 250, 220)
.Font.Color = RGB(0, 51, 153)
.Font.Bold = True
.HorizontalAlignment = xlLeft
.Name = nomPlage
End With
feuille.Range("B" & ligne & ":E" & ligne).Borders.LineStyle = xlContinuous
feuille.Range("B" & ligne & ":E" & ligne).Borders.Color = RGB(200, 200, 200)
feuille.Rows(ligne).RowHeight = 26
ligne = ligne + 1
End Sub
Private Sub AjouterLigneListe(ByVal feuille As Worksheet, ByRef ligne As Long, ByVal libelle As String, ByVal valeurDefaut As String, ByVal listeChoix As String, ByVal description As String, ByVal nomPlage As String)
AjouterLigneSaisie feuille, ligne, libelle, valeurDefaut, "Liste deroulante", description, nomPlage
With feuille.Range("C" & ligne - 1).Validation
.Delete
.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=listeChoix
End With
End Sub
Public Sub LireConfigurationDepuisAssistant()
Dim f As Worksheet
Set f = ThisWorkbook.Worksheets("0_Assistant_Projet")
With ConfigurationActive
.NomDuProjet = CStr(f.Range("CFG_NomProjet").Value)
.LocalisationChantier = CStr(f.Range("CFG_Localisation").Value)
.NomAuteurEtude = CStr(f.Range("CFG_Auteur").Value)
.DateEtude = Format(Date, "yyyy-mm-dd")
.NombreEtagesSuperieursElevation = CInt(f.Range("CFG_NbEtagesSup").Value)
.NombreNiveauxSousSolEnterres = CInt(f.Range("CFG_NbSousSols").Value)
.PresenceMezzanineInterieure = (f.Range("CFG_Mezzanine").Value = "Oui")
.SurfaceMezzanineMetresCarres = CDbl(f.Range("CFG_SurfMezzanine").Value)
.LineaireGardeCorpsMezzanineMetres = CDbl(f.Range("CFG_GardeCorpsMezz").Value)
.TypeToiture = CStr(f.Range("CFG_Toiture").Value)
.TopographieTerrain = CStr(f.Range("CFG_Topographie").Value)
.DeniveleTerrainMetres = CDbl(f.Range("CFG_Denivele").Value)
.ModeAdaptationPente = CStr(f.Range("CFG_AdaptPente").Value)
.SystemeFondation = CStr(f.Range("CFG_Fondation").Value)
.MomentCoulageDallage = CStr(f.Range("CFG_CoulageDallage").Value)
.FerraillageDallage = CStr(f.Range("CFG_AcierDallage").Value)
.PresenceFilmPolyane = (f.Range("CFG_Polyane").Value = "Oui")
.PresenceVoilesBetonArme = (f.Range("CFG_Voiles").Value = "Oui")
.TypePlancherIntermediaire = CStr(f.Range("CFG_Plancher").Value)
.ModeExecutionLinteaux = CStr(f.Range("CFG_Linteaux").Value)
.CalculerCoffrageEtBois = (f.Range("CFG_Coffrage").Value = "Oui")
.LargeurPlancheBoisCentimetres = CDbl(f.Range("CFG_LargBois").Value)
.LongueurPlancheBoisMetres = CDbl(f.Range("CFG_LongBois").Value)
.NombreReemploisBois = CInt(f.Range("CFG_ReemploiBois").Value)
.TauxPerteBoisPourcent = CDbl(f.Range("CFG_PerteBois").Value)
.MethodeReleveLineaire = CStr(f.Range("CFG_MethodeLineaire").Value)
.TauxCasseParpaingsPourcent = CDbl(f.Range("CFG_CasseParpaing").Value)
.TauxPerteAciersPourcent = CDbl(f.Range("CFG_PerteAcier").Value)
.CoefficientFoisonnementTerres = CDbl(f.Range("CFG_Foisonnement").Value)
.TauxTaxeValeurAjouteePourcent = CDbl(f.Range("CFG_TVA").Value)
End With
End Sub

Public Sub Genere_Tableau_De_Metre()
    InitialiserAssistantProjet
End Sub

