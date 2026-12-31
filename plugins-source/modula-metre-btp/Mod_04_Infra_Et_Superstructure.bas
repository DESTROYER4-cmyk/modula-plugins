Attribute VB_Name = "Mod_04_Infra_Et_Superstructure"
Option Explicit

' ==============================================================================
' MODULA METRE BTP v2.0 — MODULE 4 : INFRASTRUCTURE, SOUS-SOLS, SUPERSTRUCTURE ET MEZZANINE
' ==============================================================================

Public LigneTotalFouilles As Long, LigneDecapage As Long, LigneRemblaiFond As Long, LigneRemblaiDallage As Long, LigneEvacuation As Long
Public LigneTotalBetonInfra As Long, LignePropreteFil As Long, LignePropreteIso As Long, LigneSemelleFil As Long, LigneSemelleIso As Long, LigneRadier As Long, LigneAmorce As Long
Public LigneVoileSousSol As Long, LignePlancherSousSol As Long, LignePoteauSousSol As Long
Public LigneSoubassement As Long, LigneLongrine As Long, LigneDallage As Long
Public LigneNbPuits As Long, LigneNbRigoles As Long

Public LigneTotalBetonSuper As Long, LignePoteauxSup As Long, LigneVoilesSup As Long, LigneLinteauxSup As Long, LignePoutresSup As Long, LignePlancherSup As Long, LigneEscalierSup As Long
Public LignePlancherMezzanine As Long, LignePoutreMezzanine As Long, LigneGardeCorpsMezzanine As Long
Public LigneMaconPorteur As Long, LigneMaconCloison As Long
Public LigneTotalAciers As Long, LigneSurfCoffrageTotale As Long

Public Sub GenererFeuillesOuvrages()
    GenererFeuilleInfrastructure
    GenererFeuilleSuperstructure
End Sub

Private Sub SupprimerFeuilleSiExiste(ByVal nomFeuille As String)
    Dim f As Worksheet
    Application.DisplayAlerts = False
    For Each f In ThisWorkbook.Worksheets
        If f.Name = nomFeuille Then
            f.Delete
            Exit For
        End If
    Next f
    Application.DisplayAlerts = True
End Sub

Public Sub GenererFeuilleInfrastructure()
    SupprimerFeuilleSiExiste "2_Infrastructure"
    
    LigneDecapage = 0: LigneTotalFouilles = 0: LigneRemblaiFond = 0: LigneRemblaiDallage = 0: LigneEvacuation = 0
    LignePropreteFil = 0: LignePropreteIso = 0: LigneSemelleFil = 0: LigneSemelleIso = 0: LigneRadier = 0: LigneAmorce = 0
    LigneVoileSousSol = 0: LignePlancherSousSol = 0: LignePoteauSousSol = 0
    LigneSoubassement = 0: LigneLongrine = 0: LigneDallage = 0: LigneTotalBetonInfra = 0
    LigneNbPuits = 0: LigneNbRigoles = 0
    
    Dim fInfra As Worksheet
    Set fInfra = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("1_Lineaires_Et_Noeuds"))
    fInfra.Name = "2_Infrastructure"
    
    Dim avecFilantes As Boolean, avecIsolees As Boolean, avecRadier As Boolean, avecSousSol As Boolean
    avecFilantes = (ConfigurationActive.SystemeFondation = "Semelles filantes uniquement" Or ConfigurationActive.SystemeFondation = "Mixte (semelles isolees et filantes)")
    avecIsolees = (ConfigurationActive.SystemeFondation = "Semelles isolees uniquement" Or ConfigurationActive.SystemeFondation = "Mixte (semelles isolees et filantes)" Or ConfigurationActive.SystemeFondation = "Fondations profondes (puits ou pieux)")
    avecRadier = (ConfigurationActive.SystemeFondation = "Radier general en beton arme")
    avecSousSol = (ConfigurationActive.NombreNiveauxSousSolEnterres > 0)
    
    With fInfra
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 11
        
        .Range("B2:M2").Merge
        .Range("B2").Value = "II. INFRASTRUCTURE — TERRASSEMENTS, FONDATIONS, SOUS-SOLS ENTERRES ET DALLAGE AU SOL"
        .Range("B2").Font.Size = 14
        .Range("B2").Font.Bold = True
        .Range("B2").Font.Color = RGB(255, 255, 255)
        .Range("B2:M2").Interior.Color = RGB(24, 58, 90)
        .Rows(2).RowHeight = 30
        
        Dim ligne As Long
        ligne = 4
        
        TitreSectionOuvrage fInfra, ligne, "II.1 — TERRASSEMENTS GENERAUX, FOUILLES ET EXCAVATION DES SOUS-SOLS"
        EnteteOuvrageTerre fInfra, ligne
        
        Dim lFouilleDeb As Long
        LigneDecapage = ligne
        AjouterLigneTerre fInfra, ligne, "TER_01", "Decapage de la terre vegetale (emprise batiment + debord 1,00 metre)", 1, 14, 12, 0.2, "A evacuer avec coefficient de foisonnement"
        
        lFouilleDeb = ligne
        
        If ConfigurationActive.TopographieTerrain = "Terrain en pente (denivele)" And ConfigurationActive.DeniveleTerrainMetres > 0 Then
            .Range("B" & ligne).Value = "TER_PENTE"
            .Range("C" & ligne).Value = "Terrassement complementaire de mise a niveau (terrain en pente)"
            .Range("D" & ligne).Value = 1
            .Range("E" & ligne).Value = 12
            .Range("F" & ligne).Value = 10
            .Range("G" & ligne).Formula = "=CFG_Denivele"
            .Range("H" & ligne).Formula = "=VOLUME_TERRASSEMENT_PENTE(CFG_Topographie, E" & ligne & "*F" & ligne & ", G" & ligne & ")"
            .Range("M" & ligne).Value = "Calcul automatique selon denivele du terrain"
            StyliserLigne fInfra, ligne
            ligne = ligne + 1
        End If
        
        If avecSousSol Then
            .Range("B" & ligne).Value = "TER_SSOL"
            .Range("C" & ligne).Value = "Excavation en pleine masse pour niveaux de sous-sol enterres (2,80 m par niveau)"
            .Range("D" & ligne).Formula = "=CFG_NbSousSols"
            .Range("E" & ligne).Value = 12.6
            .Range("F" & ligne).Value = 10.6
            .Range("G" & ligne).Value = 2.8
            .Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
            .Range("M" & ligne).Value = "Multiplie par le nombre de sous-sols enterres"
            StyliserLigne fInfra, ligne
            ligne = ligne + 1
        End If
        
        If avecFilantes Then
            LigneNbRigoles = ligne
            .Range("B" & ligne).Value = "TER_RIG"
            .Range("C" & ligne).Value = "Fouilles en rigole pour semelles filantes (chainees a L_FOUILLE_RIGOLE)"
            .Range("D" & ligne).Value = 1
            .Range("E" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!E46"
            .Range("F" & ligne).Value = 0.6
            .Range("G" & ligne).Value = 0.8
            .Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
            .Range("M" & ligne).Value = "Emprise des puits deja deduite dans l'onglet 1"
            StyliserLigne fInfra, ligne
            ligne = ligne + 1
        End If
        
        If avecIsolees Then
            LigneNbPuits = ligne
            .Range("B" & ligne).Value = "TER_PUITS"
            .Range("C" & ligne).Value = "Fouilles en puits pour semelles isolees ou puits de fondation"
            .Range("D" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!D38+'1_Lineaires_Et_Noeuds'!D39"
            .Range("E" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!D27"
            .Range("F" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!D27"
            .Range("G" & ligne).Value = 1.2
            .Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
            .Range("M" & ligne).Value = "Puits d'angle + puits intermediaires"
            StyliserLigne fInfra, ligne
            ligne = ligne + 1
        End If
        
        If avecRadier Then
            .Range("B" & ligne).Value = "TER_RAD"
            .Range("C" & ligne).Value = "Excavation en pleine masse pour radier general de fondation"
            .Range("D" & ligne).Value = 1
            .Range("E" & ligne).Value = 12.6
            .Range("F" & ligne).Value = 10.6
            .Range("G" & ligne).Value = 0.6
            .Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
            .Range("M" & ligne).Value = "Assise du radier general"
            StyliserLigne fInfra, ligne
            ligne = ligne + 1
        End If
        
        LigneTotalFouilles = ligne
        .Range("B" & ligne).Value = "SOUS_TOTAL_FOUILLES"
        .Range("C" & ligne).Value = "Volume total des fouilles de fondation et sous-sols (hors decapage)"
        If ligne > lFouilleDeb Then .Range("H" & ligne).Formula = "=SUM(H" & lFouilleDeb & ":H" & (ligne - 1) & ")" Else .Range("H" & ligne).Value = 0
        StyliserTotal fInfra, ligne
        ligne = ligne + 2
        TitreSectionOuvrage fInfra, ligne, "II.2 — BETONS DE FONDATION, AMORCES ET STRUCTURE DES SOUS-SOLS ENTERRES"
        EnteteOuvrageBeton fInfra, ligne
        
        Dim lBetDeb As Long
        lBetDeb = ligne
        
        If avecFilantes Then
            LignePropreteFil = ligne
            AjouterLigneBeton fInfra, ligne, "FOND_PF", "Beton de proprete sous semelles filantes (dosage 150 kg/m3)", _
                1, "='1_Lineaires_Et_Noeuds'!E46", "=F" & LigneNbRigoles & "+0.10", 0.05, 150, "AUCUN"
                
            LigneSemelleFil = ligne
            AjouterLigneBeton fInfra, ligne, "FOND_SF", "Beton arme pour semelles filantes (dosage 300 kg/m3)", _
                1, "='1_Lineaires_Et_Noeuds'!E46", "=F" & LigneNbRigoles, 0.25, 300, "SEMELLES_FILANTES"
        End If
        
        If avecIsolees Then
            LignePropreteIso = ligne
            AjouterLigneBeton fInfra, ligne, "FOND_PI", "Beton de proprete sous semelles isolees (dosage 150 kg/m3)", _
                "=D" & LigneNbPuits, "=E" & LigneNbPuits & "+0.10", "=F" & LigneNbPuits & "+0.10", 0.05, 150, "AUCUN"
                
            LigneSemelleIso = ligne
            AjouterLigneBeton fInfra, ligne, "FOND_SI", "Beton arme pour semelles isolees (dosage 300 kg/m3)", _
                "=D" & LigneNbPuits, "=E" & LigneNbPuits, "=F" & LigneNbPuits, 0.35, 300, "SEMELLES_ISOLEES"
        End If
        
        If avecRadier Then
            LigneRadier = ligne
            AjouterLigneBeton fInfra, ligne, "FOND_RAD", "Beton arme pour radier general de fondation (dosage 350 kg/m3)", _
                1, 12.2, 10.2, 0.35, 350, "SEMELLES_FILANTES"
        End If
        
        LigneAmorce = ligne
        AjouterLigneBeton fInfra, ligne, "FOND_AMO", "Beton arme pour amorces de poteaux en fondation (dosage 350 kg/m3)", _
            "='1_Lineaires_Et_Noeuds'!D40+'1_Lineaires_Et_Noeuds'!D41", "='1_Lineaires_Et_Noeuds'!D26", "='1_Lineaires_Et_Noeuds'!D26", 0.8, 350, "AMORCES_POTEAUX"
            
        If avecSousSol Then
            LigneVoileSousSol = ligne
            AjouterLigneBeton fInfra, ligne, "SSOL_VOI", "Voiles peripheriques de soutenement en beton arme (tous sous-sols)", _
                "=CFG_NbSousSols", "='1_Lineaires_Et_Noeuds'!E52", "='1_Lineaires_Et_Noeuds'!D22", 2.6, 350, "VOILES_BETON_ARME"
                
            LignePoteauSousSol = ligne
            AjouterLigneBeton fInfra, ligne, "SSOL_POT", "Poteaux interieurs en beton arme dans les niveaux de sous-sol", _
                "=('1_Lineaires_Et_Noeuds'!D40+'1_Lineaires_Et_Noeuds'!D41)*CFG_NbSousSols", "='1_Lineaires_Et_Noeuds'!D26", "='1_Lineaires_Et_Noeuds'!D26", 2.6, 350, "POTEAUX"
                
            LignePlancherSousSol = ligne
            AjouterLigneBeton fInfra, ligne, "SSOL_PLA", "Planchers intermediaires et dalle haute de sous-sol en beton arme", _
                "=CFG_NbSousSols", 12, 10, 0.18, 350, "DALLE_PLEINE"
        End If
        
        LigneTotalBetonInfra = ligne
        .Range("B" & ligne).Value = "SOUS_TOTAL_BETONS_INFRASTRUCTURE"
        .Range("C" & ligne).Value = "Total betons de fondation et niveaux de sous-sol"
        .Range("H" & ligne).Formula = "=SUM(H" & lBetDeb & ":H" & (ligne - 1) & ")"
        .Range("J" & ligne).Formula = "=SUM(J" & lBetDeb & ":J" & (ligne - 1) & ")"
        .Range("K" & ligne).Formula = "=SUM(K" & lBetDeb & ":K" & (ligne - 1) & ")"
        .Range("L" & ligne).Formula = "=SUM(L" & lBetDeb & ":L" & (ligne - 1) & ")"
        .Range("M" & ligne).Formula = "=SUM(M" & lBetDeb & ":M" & (ligne - 1) & ")"
        StyliserTotal fInfra, ligne
        ligne = ligne + 2
        
        TitreSectionOuvrage fInfra, ligne, "II.3 — MURS DE SOUBASSEMENT EN PARPAINGS PLEINS"
        EnteteOuvrageMaconnerie fInfra, ligne
        
        LigneSoubassement = ligne
        .Range("B" & ligne).Value = "SOUB_01"
        .Range("C" & ligne).Value = "Mur de soubassement en parpaings pleins 20x20x40"
        .Range("D" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!E47"
        .Range("E" & ligne).Formula = "=HAUTEUR_SOUBASSEMENT_MOYENNE(CFG_Topographie, 0.80, CFG_Denivele, CFG_AdaptPente)"
        .Range("F" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & ", 2)"
        .Range("G" & ligne).Value = 0
        .Range("H" & ligne).Formula = "=MAX(0, F" & ligne & "-G" & ligne & ")"
        .Range("I" & ligne).Formula = "=NOMBRE_PARPAINGS(H" & ligne & ", '1_Lineaires_Et_Noeuds'!D23, '1_Lineaires_Et_Noeuds'!D24, '1_Lineaires_Et_Noeuds'!D25, CFG_CasseParpaing)"
        .Range("J" & ligne).Formula = "=ROUND(H" & ligne & "*0.025*250/50, 2)"
        .Range("K" & ligne).Formula = "=ROUND(H" & ligne & "*0.025*1.05, 3)"
        .Range("M" & ligne).Value = "Hauteur ajustee selon topographie"
        StyliserLigne fInfra, ligne
        ligne = ligne + 2
        
        TitreSectionOuvrage fInfra, ligne, "II.4 — LONGRINES, DALLAGE AU SOL, REMBLAIS ET EVACUATION DES TERRES"
        EnteteOuvrageBeton fInfra, ligne
        
        LigneLongrine = ligne
        AjouterLigneBeton fInfra, ligne, "LONG_01", "Beton arme pour longrines et chainage bas (dosage 350 kg/m3)", _
            1, "='1_Lineaires_Et_Noeuds'!E48", "='1_Lineaires_Et_Noeuds'!D19", 0.25, 350, "LONGRINES"
            
        LigneDallage = ligne
        .Range("B" & ligne).Value = "DALL_01"
        .Range("C" & ligne).Value = "Dallage au sol en beton dose a 250 kg/m3 (rez-de-chaussee ou fond de sous-sol)"
        .Range("D" & ligne).Value = 1
        .Range("E" & ligne).Formula = "=IF(LEFT(CFG_CoulageDallage,5)=""Apres"", 11.4, 12.0)"
        .Range("F" & ligne).Formula = "=IF(LEFT(CFG_CoulageDallage,5)=""Apres"", 9.4, 10.0)"
        .Range("G" & ligne).Value = 0.12
        .Range("H" & ligne).Formula = "=ROUND(MAX(0, (D" & ligne & "*E" & ligne & "*F" & ligne & _
            " - IF(LEFT(CFG_CoulageDallage,5)=""Apres"", ('1_Lineaires_Et_Noeuds'!H33*'1_Lineaires_Et_Noeuds'!D20)+('1_Lineaires_Et_Noeuds'!D41*'1_Lineaires_Et_Noeuds'!D26^2), 0))*G" & ligne & "), 3)"
        .Range("I" & ligne).Value = 250
        .Range("J" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""CIMENT_SACS_50KG"")"
        .Range("K" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""SABLE_METRES_CUBES"")"
        .Range("L" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""GRAVIER_METRES_CUBES"")"
        .Range("M" & ligne).Value = 0
        StyliserLigne fInfra, ligne
        ligne = ligne + 1
        
        LigneRemblaiFond = ligne
        .Range("B" & ligne).Value = "REM_01"
        .Range("C" & ligne).Value = "Remblai compacte autour des fondations (terre reutilisee sur site)"
        .Range("H" & ligne).Formula = "=ROUND(MAX(0, H" & LigneTotalFouilles & " - H" & LigneTotalBetonInfra & " - (H" & LigneSoubassement & "*0.20*0.6)), 3)"
        .Range("M" & ligne).Value = "Volume des fouilles moins ouvrages enterres"
        StyliserLigne fInfra, ligne
        ligne = ligne + 1
        
        LigneRemblaiDallage = ligne
        .Range("B" & ligne).Value = "REM_02"
        .Range("C" & ligne).Value = "Remblai d'apport en tout-venant compacte sous dallage"
        .Range("H" & ligne).Formula = "=ROUND((E" & LigneDallage & "*F" & LigneDallage & ")*(0.20 + IF(CFG_Topographie=""Terrain en pente (denivele)"", CFG_Denivele/2, 0)), 3)"
        .Range("M" & ligne).Value = "Tout-venant compacte sous forme de dallage"
        StyliserLigne fInfra, ligne
        ligne = ligne + 1
        
        LigneEvacuation = ligne
        .Range("B" & ligne).Value = "EVAC_01"
        .Range("C" & ligne).Value = "Evacuation des terres excedentaires a la decharge (foisonnement inclus)"
        .Range("H" & ligne).Formula = "=ROUND((H" & LigneDecapage & " + MAX(0, H" & LigneTotalFouilles & " - H" & LigneRemblaiFond & ")) * CFG_Foisonnement, 3)"
        .Range("M" & ligne).Value = "Volume foisonne a evacuer"
        StyliserTotal fInfra, ligne
        
        AjusterColonnesOuvrage fInfra
    End With
End Sub
Public Sub GenererFeuilleSuperstructure()
    SupprimerFeuilleSiExiste "3_Superstructure"
    
    LigneTotalBetonSuper = 0: LignePoteauxSup = 0: LigneVoilesSup = 0: LigneLinteauxSup = 0: LignePoutresSup = 0: LignePlancherSup = 0: LigneEscalierSup = 0
    LignePlancherMezzanine = 0: LignePoutreMezzanine = 0: LigneGardeCorpsMezzanine = 0
    LigneMaconPorteur = 0: LigneMaconCloison = 0
    
    Dim fSuper As Worksheet
    Set fSuper = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("2_Infrastructure"))
    fSuper.Name = "3_Superstructure"
    
    With fSuper
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 11
        
        .Range("B2:M2").Merge
        .Range("B2").Value = "III. SUPERSTRUCTURE — BAIES, ETAGES SUPERIEURS, VOILES, MEZZANINE, PLANCHERS ET ESCALIERS"
        .Range("B2").Font.Size = 14
        .Range("B2").Font.Bold = True
        .Range("B2").Font.Color = RGB(255, 255, 255)
        .Range("B2:M2").Interior.Color = RGB(24, 58, 90)
        .Rows(2).RowHeight = 30
        
        Dim ligne As Long
        ligne = 4
        
        TitreSectionOuvrage fSuper, ligne, "III.1 — NOMENCLATURE DETAILLEE DES BAIES (PORTES ET FENETRES)"
        EnteteOuvrageTerre fSuper, ligne
        .Range("C" & ligne - 1).Value = "Designation de la baie"
        .Range("D" & ligne - 1).Value = "Nombre"
        .Range("E" & ligne - 1).Value = "Largeur (m)"
        .Range("F" & ligne - 1).Value = "Hauteur (m)"
        .Range("G" & ligne - 1).Value = "Appui (m)"
        .Range("H" & ligne - 1).Value = "Surface (m2)"
        .Range("I" & ligne - 1).Value = "Long. linteau (m)"
        .Range("M" & ligne - 1).Value = "Localisation"
        
        Dim lBaieDeb As Long, lBaieTot As Long
        lBaieDeb = ligne
        AjouterLigneBaie fSuper, ligne, "BAIE_01", "Porte d'entree principale (P1)", 1, 1.4, 2.2, 0.2, "Murs porteurs exterieurs"
        AjouterLigneBaie fSuper, ligne, "BAIE_02", "Portes interieures chambres et salles d'eau (P2)", 6, 0.9, 2.15, 0.2, "Cloisons interieures"
        AjouterLigneBaie fSuper, ligne, "BAIE_03", "Grandes fenetres sejour et chambres (F1)", 6, 1.5, 1.4, 0.2, "Murs porteurs exterieurs"
        AjouterLigneBaie fSuper, ligne, "BAIE_04", "Fenetres cuisine et salles d'eau (F2)", 3, 0.8, 0.8, 0.2, "Murs porteurs exterieurs"
        
        lBaieTot = ligne
        .Range("B" & ligne).Value = "TOTAL_BAIES"
        .Range("C" & ligne).Value = "Total surfaces d'ouvertures et lineaire des linteaux isoles"
        .Range("D" & ligne).Formula = "=SUM(D" & lBaieDeb & ":D" & (ligne - 1) & ")"
        .Range("H" & ligne).Formula = "=SUM(H" & lBaieDeb & ":H" & (ligne - 1) & ")"
        .Range("I" & ligne).Formula = "=SUM(I" & lBaieDeb & ":I" & (ligne - 1) & ")"
        StyliserTotal fSuper, ligne
        ligne = ligne + 2
        
        TitreSectionOuvrage fSuper, ligne, "III.2 — OUVRAGES EN BETON ARME EN ELEVATION (REZ-DE-CHAUSSEE, ETAGES SUPERIEURS ET MEZZANINE)"
        EnteteOuvrageBeton fSuper, ligne
        
        Dim lSupDeb As Long
        lSupDeb = ligne
        
        LignePoteauxSup = ligne
        AjouterLigneBeton fSuper, ligne, "SUP_POT", "Poteaux en beton arme en elevation (rez-de-chaussee + etages superieurs)", _
            "=('1_Lineaires_Et_Noeuds'!D40+'1_Lineaires_Et_Noeuds'!D41)*(1+CFG_NbEtagesSup)", "='1_Lineaires_Et_Noeuds'!D26", "='1_Lineaires_Et_Noeuds'!D26", 3#, 350, "POTEAUX"
            
        If ConfigurationActive.PresenceVoilesBetonArme Then
            LigneVoilesSup = ligne
            AjouterLigneBeton fSuper, ligne, "SUP_VOI", "Voiles en beton arme en elevation (contreventement ou ascenseur)", _
                "=1+CFG_NbEtagesSup", "='1_Lineaires_Et_Noeuds'!E51", "='1_Lineaires_Et_Noeuds'!D22", 3#, 350, "VOILES_BETON_ARME"
        End If
        
        LigneLinteauxSup = ligne
        .Range("B" & ligne).Value = "SUP_LIN"
        .Range("C" & ligne).Value = "Linteaux en beton arme (" & LCase(ConfigurationActive.ModeExecutionLinteaux) & ")"
        .Range("D" & ligne).Formula = "=1+CFG_NbEtagesSup"
        .Range("E" & ligne).Formula = "=IF(LEFT(CFG_Linteaux,8)=""Linteaux"", I" & lBaieTot & ", '1_Lineaires_Et_Noeuds'!E48)"
        .Range("F" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!D19"
        .Range("G" & ligne).Value = 0.2
        .Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
        .Range("I" & ligne).Value = 350
        .Range("J" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""CIMENT_SACS_50KG"")"
        .Range("K" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""SABLE_METRES_CUBES"")"
        .Range("L" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""GRAVIER_METRES_CUBES"")"
        .Range("M" & ligne).Formula = "=SURFACE_COFFRAGE(""LINTEAUX"", D" & ligne & ", E" & ligne & ", F" & ligne & ", G" & ligne & ")"
        StyliserLigne fSuper, ligne
        ligne = ligne + 1
        
        LignePoutresSup = ligne
        AjouterLigneBeton fSuper, ligne, "SUP_POU", "Poutres porteuses et chainages hauts (rez-de-chaussee + etages superieurs)", _
            "=1+CFG_NbEtagesSup", "='1_Lineaires_Et_Noeuds'!E48", "='1_Lineaires_Et_Noeuds'!D19", 0.35, 350, "POUTRES"
            
        If ConfigurationActive.NombreEtagesSuperieursElevation > 0 Or ConfigurationActive.TypeToiture = "Toiture-terrasse en beton arme" Then
            LignePlancherSup = ligne
            .Range("B" & ligne).Value = "SUP_PLA"
            .Range("C" & ligne).Value = "Planchers d'etages superieurs et toiture-terrasse (" & LCase(ConfigurationActive.TypePlancherIntermediaire) & ")"
            .Range("D" & ligne).Formula = "=CFG_NbEtagesSup + IF(CFG_Toiture=""Toiture-terrasse en beton arme"", 1, 0)"
            .Range("E" & ligne).Value = 12
            .Range("F" & ligne).Value = 10
            .Range("G" & ligne).Formula = "=IF(LEFT(CFG_Plancher,5)=""Dalle"", 0.16, 0.05)"
            .Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*((E" & ligne & "*F" & ligne & ")-6)*G" & ligne & ", 3)"
            .Range("I" & ligne).Value = 350
            .Range("J" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""CIMENT_SACS_50KG"")"
            .Range("K" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""SABLE_METRES_CUBES"")"
            .Range("L" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""GRAVIER_METRES_CUBES"")"
            .Range("M" & ligne).Formula = "=SURFACE_COFFRAGE(""DALLE_PLEINE"", D" & ligne & ", E" & ligne & ", F" & ligne & ", G" & ligne & ")"
            StyliserLigne fSuper, ligne
            ligne = ligne + 1
        End If
        
        If ConfigurationActive.PresenceMezzanineInterieure Then
            LignePlancherMezzanine = ligne
            .Range("B" & ligne).Value = "MEZ_PLA"
            .Range("C" & ligne).Value = "Plancher partiel de la mezzanine interieure en surplomb"
            .Range("D" & ligne).Value = 1
            .Range("E" & ligne).Formula = "=CFG_SurfMezzanine"
            .Range("F" & ligne).Value = 1
            .Range("G" & ligne).Formula = "=IF(LEFT(CFG_Plancher,5)=""Dalle"", 0.15, 0.05)"
            .Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
            .Range("I" & ligne).Value = 350
            .Range("J" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""CIMENT_SACS_50KG"")"
            .Range("K" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""SABLE_METRES_CUBES"")"
            .Range("L" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""GRAVIER_METRES_CUBES"")"
            .Range("M" & ligne).Formula = "=SURFACE_COFFRAGE(""DALLE_PLEINE"", D" & ligne & ", E" & ligne & ", F" & ligne & ", G" & ligne & ")"
            StyliserLigne fSuper, ligne
            ligne = ligne + 1
            
            LignePoutreMezzanine = ligne
            AjouterLigneBeton fSuper, ligne, "MEZ_POU", "Poutre de rive (chevetre) en bordure du vide de la mezzanine", _
                1, "=CFG_GardeCorpsMezz", 0.2, 0.35, 350, "POUTRES"
        End If
        
        If ConfigurationActive.NombreEtagesSuperieursElevation > 0 Or ConfigurationActive.NombreNiveauxSousSolEnterres > 0 Or ConfigurationActive.PresenceMezzanineInterieure Then
            LigneEscalierSup = ligne
            AjouterLigneBeton fSuper, ligne, "SUP_ESC", "Escaliers en beton arme (etages superieurs, sous-sols et acces mezzanine)", _
                "=CFG_NbEtagesSup + CFG_NbSousSols + IF(CFG_Mezzanine=""Oui"", 1, 0)", 4.2, 1.1, 0.25, 350, "PAILLASSE_ESCALIER"
        End If
        
        LigneTotalBetonSuper = ligne
        .Range("B" & ligne).Value = "SOUS_TOTAL_BETON_SUPERSTRUCTURE"
        .Range("C" & ligne).Value = "Total betons de superstructure et mezzanine"
        .Range("H" & ligne).Formula = "=SUM(H" & lSupDeb & ":H" & (ligne - 1) & ")"
        .Range("J" & ligne).Formula = "=SUM(J" & lSupDeb & ":J" & (ligne - 1) & ")"
        .Range("K" & ligne).Formula = "=SUM(K" & lSupDeb & ":K" & (ligne - 1) & ")"
        .Range("L" & ligne).Formula = "=SUM(L" & lSupDeb & ":L" & (ligne - 1) & ")"
        .Range("M" & ligne).Formula = "=SUM(M" & lSupDeb & ":M" & (ligne - 1) & ")"
        StyliserTotal fSuper, ligne
        ligne = ligne + 2
        
        TitreSectionOuvrage fSuper, ligne, "III.3 — MACONNERIE EN ELEVATION EN PARPAINGS CREUX"
        EnteteOuvrageMaconnerie fSuper, ligne
        
        LigneMaconPorteur = ligne
        .Range("B" & ligne).Value = "MAC_01"
        .Range("C" & ligne).Value = "Murs porteurs exterieurs et refends en parpaings creux 20x20x40"
        .Range("D" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!E49*(1+CFG_NbEtagesSup)"
        .Range("E" & ligne).Value = 2.8
.Range("F" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & ", 2)"
.Range("G" & ligne).Formula = "=(H" & lBaieDeb & "+H" & (lBaieDeb + 2) & "+H" & (lBaieDeb + 3) & ")*(1+CFG_NbEtagesSup)"
.Range("H" & ligne).Formula = "=MAX(0, F" & ligne & "-G" & ligne & ")"
.Range("I" & ligne).Formula = "=NOMBRE_PARPAINGS(H" & ligne & ", '1_Lineaires_Et_Noeuds'!D23, '1_Lineaires_Et_Noeuds'!D24, '1_Lineaires_Et_Noeuds'!D25, CFG_CasseParpaing)"
.Range("J" & ligne).Formula = "=ROUND(H" & ligne & "0.022250/50, 2)"
.Range("K" & ligne).Formula = "=ROUND(H" & ligne & "0.0221.05, 3)"
.Range("M" & ligne).Value = "Deduction automatique des ouvertures exterieures"
StyliserLigne fSuper, ligne
ligne = ligne + 1
LigneMaconCloison = ligne
.Range("B" & ligne).Value = "MAC_02"
.Range("C" & ligne).Value = "Cloisons interieures de distribution en parpaings creux 15x20x40"
.Range("D" & ligne).Formula = "='1_Lineaires_Et_Noeuds'!E50*(1+CFG_NbEtagesSup)"
.Range("E" & ligne).Value = 2.8
.Range("F" & ligne).Formula = "=ROUND(D" & ligne & "E" & ligne & ", 2)"
.Range("G" & ligne).Formula = "=H" & (lBaieDeb + 1) & "(1+CFG_NbEtagesSup)"
.Range("H" & ligne).Formula = "=MAX(0, F" & ligne & "-G" & ligne & ")"
.Range("I" & ligne).Formula = "=NOMBRE_PARPAINGS(H" & ligne & ", '1_Lineaires_Et_Noeuds'!D23, '1_Lineaires_Et_Noeuds'!D24, '1_Lineaires_Et_Noeuds'!D25, CFG_CasseParpaing)"
.Range("J" & ligne).Formula = "=ROUND(H" & ligne & "0.018250/50, 2)"
.Range("K" & ligne).Formula = "=ROUND(H" & ligne & "0.0181.05, 3)"
.Range("M" & ligne).Value = "Deduction automatique des portes interieures"
StyliserLigne fSuper, ligne
AjusterColonnesOuvrage fSuper
End With
End Sub


Private Sub TitreSectionOuvrage(ByVal f As Worksheet, ByRef ligne As Long, ByVal titre As String)
    f.Range("B" & ligne & ":M" & ligne).Merge
    f.Range("B" & ligne).Value = titre
    f.Range("B" & ligne).Font.Bold = True
    f.Range("B" & ligne).Font.Color = RGB(24, 58, 90)
    f.Range("B" & ligne & ":M" & ligne).Interior.Color = RGB(217, 225, 242)
    f.Rows(ligne).RowHeight = 24
    ligne = ligne + 1
End Sub

Private Sub EnteteOuvrageTerre(ByVal f As Worksheet, ByRef ligne As Long)
    f.Range("B" & ligne).Value = "Code"
    f.Range("C" & ligne).Value = "Designation des travaux"
    f.Range("D" & ligne).Value = "Nombre"
    f.Range("E" & ligne).Value = "Longueur (m)"
    f.Range("F" & ligne).Value = "Largeur (m)"
    f.Range("G" & ligne).Value = "Profondeur (m)"
    f.Range("H" & ligne).Value = "Volume (m3)"
    f.Range("M" & ligne).Value = "Observations techniques"
    StyliserEntete f, ligne
    ligne = ligne + 1
End Sub

Private Sub EnteteOuvrageBeton(ByVal f As Worksheet, ByRef ligne As Long)
    f.Range("B" & ligne).Value = "Code"
    f.Range("C" & ligne).Value = "Designation de l'ouvrage en beton"
    f.Range("D" & ligne).Value = "Nombre"
    f.Range("E" & ligne).Value = "Longueur (m)"
    f.Range("F" & ligne).Value = "Largeur (m)"
    f.Range("G" & ligne).Value = "Hauteur / Ep. (m)"
    f.Range("H" & ligne).Value = "Volume (m3)"
    f.Range("I" & ligne).Value = "Dosage (kg/m3)"
    f.Range("J" & ligne).Value = "Ciment (sacs)"
    f.Range("K" & ligne).Value = "Sable (m3)"
    f.Range("L" & ligne).Value = "Gravier (m3)"
    f.Range("M" & ligne).Value = "Coffrage (m2)"
    StyliserEntete f, ligne
    ligne = ligne + 1
End Sub

Private Sub EnteteOuvrageMaconnerie(ByVal f As Worksheet, ByRef ligne As Long)
    f.Range("B" & ligne).Value = "Code"
    f.Range("C" & ligne).Value = "Designation de l'ouvrage en maconnerie"
    f.Range("D" & ligne).Value = "Longueur (m)"
    f.Range("E" & ligne).Value = "Hauteur (m)"
    f.Range("F" & ligne).Value = "Surf. brute (m2)"
    f.Range("G" & ligne).Value = "Deductions (m2)"
    f.Range("H" & ligne).Value = "Surf. nette (m2)"
    f.Range("I" & ligne).Value = "Parpaings (unites)"
    f.Range("J" & ligne).Value = "Ciment mortier (sacs)"
    f.Range("K" & ligne).Value = "Sable mortier (m3)"
    f.Range("M" & ligne).Value = "Observations techniques"
    StyliserEntete f, ligne
    ligne = ligne + 1
End Sub

Private Sub StyliserEntete(ByVal f As Worksheet, ByVal ligne As Long)
    With f.Range("B" & ligne & ":M" & ligne)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(47, 85, 151)
        .RowHeight = 26
    End With
End Sub

Private Sub AjouterLigneTerre(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal des As String, ByVal nb As Double, ByVal l As Double, ByVal larg As Double, ByVal prof As Double, ByVal obs As String)
    f.Range("B" & ligne).Value = code
    f.Range("C" & ligne).Value = des
    f.Range("D" & ligne).Value = nb
    f.Range("E" & ligne).Value = l
    f.Range("F" & ligne).Value = larg
    f.Range("G" & ligne).Value = prof
    f.Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
    f.Range("M" & ligne).Value = obs
    StyliserLigne f, ligne
    ligne = ligne + 1
End Sub

Private Sub AjouterLigneBeton(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal des As String, ByVal nbForm As Variant, ByVal lForm As Variant, ByVal largForm As Variant, ByVal hForm As Variant, ByVal dosage As Double, ByVal typeCoffrage As String)
    f.Range("B" & ligne).Value = code
    f.Range("C" & ligne).Value = des
    If Left(CStr(nbForm), 1) = "=" Then f.Range("D" & ligne).Formula = nbForm Else f.Range("D" & ligne).Value = nbForm
    If Left(CStr(lForm), 1) = "=" Then f.Range("E" & ligne).Formula = lForm Else f.Range("E" & ligne).Value = lForm
    If Left(CStr(largForm), 1) = "=" Then f.Range("F" & ligne).Formula = largForm Else f.Range("F" & ligne).Value = largForm
    If Left(CStr(hForm), 1) = "=" Then f.Range("G" & ligne).Formula = hForm Else f.Range("G" & ligne).Value = hForm
    
    f.Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & "*G" & ligne & ", 3)"
    f.Range("I" & ligne).Value = dosage
    f.Range("J" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""CIMENT_SACS_50KG"")"
    f.Range("K" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""SABLE_METRES_CUBES"")"
    f.Range("L" & ligne).Formula = "=COMPOSANT_BETON(H" & ligne & ", I" & ligne & ", ""GRAVIER_METRES_CUBES"")"
    
    If typeCoffrage = "AUCUN" Then
        f.Range("M" & ligne).Value = 0
    Else
        f.Range("M" & ligne).Formula = "=SURFACE_COFFRAGE(""" & typeCoffrage & """, D" & ligne & ", E" & ligne & ", F" & ligne & ", G" & ligne & ")"
    End If
    
    StyliserLigne f, ligne
    ligne = ligne + 1
End Sub

Private Sub AjouterLigneBaie(ByVal f As Worksheet, ByRef ligne As Long, ByVal code As String, ByVal des As String, ByVal nb As Integer, ByVal larg As Double, ByVal haut As Double, ByVal appui As Double, ByVal loc As String)
    f.Range("B" & ligne).Value = code
    f.Range("C" & ligne).Value = des
    f.Range("D" & ligne).Value = nb
    f.Range("D" & ligne).Interior.Color = RGB(255, 250, 220)
    f.Range("E" & ligne).Value = larg
    f.Range("E" & ligne).Interior.Color = RGB(255, 250, 220)
    f.Range("F" & ligne).Value = haut
    f.Range("F" & ligne).Interior.Color = RGB(255, 250, 220)
    f.Range("G" & ligne).Value = appui
    f.Range("H" & ligne).Formula = "=ROUND(D" & ligne & "*E" & ligne & "*F" & ligne & ", 2)"
    f.Range("I" & ligne).Formula = "=ROUND(D" & ligne & "*(E" & ligne & "+2*G" & ligne & "), 2)"
    f.Range("M" & ligne).Value = loc
    StyliserLigne f, ligne
    ligne = ligne + 1
End Sub

Private Sub StyliserLigne(ByVal f As Worksheet, ByVal ligne As Long)
    f.Range("B" & ligne & ":M" & ligne).Borders.LineStyle = xlContinuous
    f.Range("B" & ligne & ":M" & ligne).Borders.Color = RGB(200, 200, 200)
    f.Rows(ligne).RowHeight = 22
End Sub

Private Sub StyliserTotal(ByVal f As Worksheet, ByVal ligne As Long)
    With f.Range("B" & ligne & ":M" & ligne)
        .Font.Bold = True
        .Interior.Color = RGB(230, 238, 248)
        .Borders.LineStyle = xlContinuous
        .RowHeight = 24
    End With
End Sub

Private Sub AjusterColonnesOuvrage(ByVal f As Worksheet)
    f.Columns("A").ColumnWidth = 3
    f.Columns("B").ColumnWidth = 18
    f.Columns("C").ColumnWidth = 46
    f.Columns("D:L").ColumnWidth = 14
    f.Columns("M").ColumnWidth = 34
    f.Range("B4:M60").WrapText = True
    If Not ConfigurationActive.CalculerCoffrageEtBois Then f.Columns("M").Hidden = True
End Sub
