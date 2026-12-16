Option Explicit
'==============================================================================
' frmSuivi - Suivi de l'atelier : faire passer un véhicule à l'étape suivante
' ou le restituer au client. Relié à frmEntree (bouton "Nouvelle entrée").
'==============================================================================

Private mCodesEtapes As Collection      ' codes des étapes (ordre du flux)
Private mLibellesEtapes As Collection   ' libellés affichés

'------------------------------------------------------------------ événements
Private Sub UserForm_Initialize()
    ' Listes chargées depuis la feuille Referentiel (Excel -> VBA)
    Set mCodesEtapes = LireColonne(FEUIL_REF, COL_REF_ETAPE_CODE)
    Set mLibellesEtapes = LireColonne(FEUIL_REF, COL_REF_ETAPE_LIB)
    RemplirListe cboEtape, mLibellesEtapes
    RemplirListe cboMecanicien, LireColonne(FEUIL_REF, COL_REF_MECA)
    txtHeure.Value = Format$(Now, "dd/mm/yyyy hh:nn")
    ChargerVehiculesPresents ""
End Sub

Private Sub txtRecherche_Change()
    ' Filtre la liste des véhicules pendant la frappe (immatriculation ou n° OR)
    If txtRecherche.Value <> UCase$(txtRecherche.Value) Then
        txtRecherche.Value = UCase$(txtRecherche.Value)
        Exit Sub                     ' le changement relance cet événement
    End If
    ChargerVehiculesPresents ""
    If cboOR.ListCount = 1 Then cboOR.ListIndex = 0       ' un seul résultat : sélectionné
End Sub

Private Sub cboOR_Change()
    ' Affiche la fiche du véhicule et propose l'étape suivante
    Dim suivante As String
    AfficherInfos
    If NumeroChoisi() = "" Then Exit Sub
    suivante = EtapeSuivante(EtapeActuelle())
    If suivante <> "" Then cboEtape.ListIndex = RangEtape(suivante) - 1
End Sub

Private Sub cboEtape_Change()
    ' Avertit en direct des saisies anormales (saut, retour, pas de contrôle)
    lblAlerte.Caption = AlerteEtape()
    If InStr(1, lblAlerte.Caption, "BLOQU") = 1 Then
        btnAvancer.Enabled = False
    Else
        btnAvancer.Enabled = True
    End If
End Sub

Private Sub cboMecanicien_AfterUpdate()
    lblAlerte.Caption = AlerteEtape()
End Sub

Private Sub txtHeure_AfterUpdate()
    ' Contrôle immédiat de la date/heure saisie
    Dim message As String
    message = ErreurHeure()
    If Len(message) > 0 Then lblAlerte.Caption = message Else lblAlerte.Caption = AlerteEtape()
End Sub

Private Sub btnAvancer_Click()
    Dim message As String, numOR As String
    numOR = NumeroChoisi()
    If numOR = "" Or cboEtape.ListIndex < 0 Then
        MsgBox "Choisir un véhicule et une étape.", vbExclamation
        Exit Sub
    End If
    message = ErreurHeure()
    If Len(message) = 0 And EtapeAvecMecanicien() And cboMecanicien.ListIndex < 0 Then
        message = "Choisir le mécanicien responsable de l'étape."
    End If
    If Len(message) > 0 Then
        MsgBox message, vbExclamation, "Saisie incorrecte"
        Exit Sub
    End If
    If InStr(1, AlerteEtape(), "BLOQU") = 1 Then
        MsgBox AlerteEtape(), vbExclamation
        Exit Sub
    End If
    If InStr(1, AlerteEtape(), "ATTENTION") = 1 Then
        If MsgBox(AlerteEtape() & vbCrLf & vbCrLf & "Enregistrer quand même ?", _
                  vbYesNo + vbQuestion, "Confirmation") = vbNo Then Exit Sub
    End If
    If EtapeChoisie() = Parametre("EtapeFacturation") Then
        If Not FactureValidee(numOR) Then Exit Sub      ' facture annulée : rien n'est enregistré
    End If
    EnregistrerMouvement numOR, EtapeChoisie(), CDate(txtHeure.Value), TexteOuVide(cboMecanicien.Value), _
                         txtCommentaire.Value
    MsgBox numOR & " -> " & cboEtape.Value, vbInformation, "Passage enregistré"
    txtCommentaire.Value = ""
    ChargerVehiculesPresents ""
End Sub

Private Function FactureValidee(ByVal numOR As String) As Boolean
    ' Ouvre frmFacture ; si la facture est validée, elle est écrite dans la feuille OR
    frmFacture.Preparer numOR
    frmFacture.Show
    FactureValidee = frmFacture.Valide
    If FactureValidee Then
        EnregistrerFacture numOR, frmFacture.PiecesHT, frmFacture.HeuresFacturees, frmFacture.TotalTTC
        If frmFacture.AvecPDF Then ExporterFacturePDF numOR
    End If
    Unload frmFacture
End Function

Private Sub btnNouvelle_Click()
    ' Ouvre frmEntree, puis sélectionne le véhicule qui vient d'être créé
    Dim nouvelOR As String
    frmEntree.Show
    nouvelOR = frmEntree.DernierOR
    Unload frmEntree
    ChargerVehiculesPresents nouvelOR
End Sub

Private Sub btnFermer_Click()
    Unload Me
End Sub

'------------------------------------------------------------------ outils privés
Private Sub ChargerVehiculesPresents(ByVal aSelectionner As String)
    ' Liste des OR non restitués : "numéro | immatriculation | véhicule"
    Dim ws As Worksheet, ligne As Long
    Set ws = ThisWorkbook.Worksheets(FEUIL_OR)
    cboOR.Clear
    ligne = 2
    Do While Len(CStr(ws.Cells(ligne, COL_OR_NUM).Value)) > 0
        If ws.Cells(ligne, COL_OR_ETAPE).Value <> Parametre("EtapeFinale") And _
           CorrespondRecherche(CStr(ws.Cells(ligne, COL_OR_NUM).Value), CStr(ws.Cells(ligne, COL_OR_IMMAT).Value)) Then
            cboOR.AddItem ws.Cells(ligne, COL_OR_NUM).Value & " | " & ws.Cells(ligne, COL_OR_IMMAT).Value & _
                          " | " & ws.Cells(ligne, COL_OR_MARQUE).Value & " " & ws.Cells(ligne, COL_OR_MODELE).Value
            If ws.Cells(ligne, COL_OR_NUM).Value = aSelectionner Then cboOR.ListIndex = cboOR.ListCount - 1
        End If
        ligne = ligne + 1
    Loop
    If cboOR.ListIndex < 0 Then AfficherInfos
End Sub

Private Function CorrespondRecherche(ByVal numOR As String, ByVal immat As String) As Boolean
    ' Vrai si le texte recherché est vide ou contenu dans le n° d'OR ou l'immatriculation
    Dim cherche As String
    cherche = Trim$(txtRecherche.Value)
    CorrespondRecherche = (Len(cherche) = 0 Or InStr(1, immat, cherche, vbTextCompare) > 0 _
                           Or InStr(1, numOR, cherche, vbTextCompare) > 0)
End Function

Private Function TexteOuVide(ByVal valeur As Variant) As String
    ' Une liste sans sélection renvoie Null : on le remplace par ""
    If IsNull(valeur) Then TexteOuVide = "" Else TexteOuVide = CStr(valeur)
End Function

Private Function NumeroChoisi() As String
    If cboOR.ListIndex < 0 Then
        NumeroChoisi = ""
    Else
        NumeroChoisi = Trim$(Split(cboOR.Value, "|")(0))
    End If
End Function

Private Function EtapeActuelle() As String
    Dim ligne As Long
    ligne = LigneOR(NumeroChoisi())
    If ligne = 0 Then Exit Function
    EtapeActuelle = CStr(ThisWorkbook.Worksheets(FEUIL_OR).Cells(ligne, COL_OR_ETAPE).Value)
End Function

Private Function EtapeChoisie() As String
    If cboEtape.ListIndex < 0 Then Exit Function
    EtapeChoisie = mCodesEtapes(cboEtape.ListIndex + 1)
End Function

Private Function EtapeAvecMecanicien() As Boolean
    ' Pas de mécanicien pour la réception et la restitution
    EtapeAvecMecanicien = (EtapeChoisie() <> Parametre("EtapeInitiale") And _
                           EtapeChoisie() <> Parametre("EtapeFinale"))
End Function

Private Sub AfficherInfos()
    ' Fiche du véhicule sélectionné (lecture Excel -> VBA)
    Dim ws As Worksheet, ligne As Long, enCours As Long, texte As String, promise As Date
    ligne = LigneOR(NumeroChoisi())
    If ligne = 0 Then
        lblInfos.Caption = "Aucun véhicule sélectionné."
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets(FEUIL_OR)
    promise = ws.Cells(ligne, COL_OR_PROMISE).Value
    texte = "Client : " & ws.Cells(ligne, COL_OR_CLIENT).Value & vbCrLf & _
            "Intervention : " & ws.Cells(ligne, COL_OR_INTERV).Value & vbCrLf & _
            "Entrée : " & Format$(ws.Cells(ligne, COL_OR_ENTREE).Value, "dd/mm hh:nn") & _
            "   Promis : " & Format$(promise, "dd/mm hh:nn") & vbCrLf & _
            "Étape actuelle : " & LibelleEtape(EtapeActuelle())
    enCours = LigneMouvementEnCours(NumeroChoisi())
    If enCours > 0 Then
        texte = texte & " depuis " & DureeHeures(ThisWorkbook.Worksheets(FEUIL_MVT).Cells(enCours, COL_MVT_DEBUT).Value, Now) & " h"
    End If
    If Len(CStr(ws.Cells(ligne, COL_OR_TTC).Value)) > 0 Then
        texte = texte & vbCrLf & "Facturé : " & TexteEuros(ws.Cells(ligne, COL_OR_TTC).Value) & " TTC"
    ElseIf Len(CStr(ws.Cells(ligne, COL_OR_ESTIME).Value)) > 0 Then
        texte = texte & vbCrLf & "Prix estimé : " & TexteEuros(ws.Cells(ligne, COL_OR_ESTIME).Value) & " TTC"
    End If
    If DelaiDepasse(promise, Now) Then texte = texte & vbCrLf & "DÉLAI DÉPASSÉ : prévenir le client !"
    lblInfos.Caption = texte
End Sub

Private Function LibelleEtape(ByVal code As String) As String
    Dim rang As Long
    rang = RangEtape(code)
    If rang = 0 Then LibelleEtape = code Else LibelleEtape = mLibellesEtapes(rang)
End Function

Private Function AlerteEtape() As String
    ' Message d'alerte selon l'étape choisie par rapport à l'étape actuelle
    Dim actuelle As Long, choisie As Long, numOR As String
    numOR = NumeroChoisi()
    If numOR = "" Or cboEtape.ListIndex < 0 Then Exit Function
    actuelle = RangEtape(EtapeActuelle())
    choisie = cboEtape.ListIndex + 1
    If choisie = actuelle Then
        AlerteEtape = "BLOQUÉ : le véhicule est déjà dans cette étape."
    ElseIf EtapeChoisie() = Parametre("EtapeFinale") And Not EtapeVisitee(numOR, Parametre("EtapeControle")) Then
        AlerteEtape = "ATTENTION : restitution sans contrôle qualité."
    ElseIf EtapeChoisie() = Parametre("EtapeFinale") And Not EtapeVisitee(numOR, Parametre("EtapeFacturation")) Then
        AlerteEtape = "ATTENTION : restitution sans facturation."
    ElseIf choisie < actuelle Then
        AlerteEtape = "ATTENTION : retour en arrière (reprise de travail)."
    ElseIf choisie > actuelle + 1 And EtapeChoisie() <> Parametre("EtapeFinale") Then
        AlerteEtape = "Info : une ou plusieurs étapes sont sautées (normal si l'intervention n'en a pas besoin)."
    Else
        AlerteEtape = ""
    End If
End Function

Private Function ErreurHeure() As String
    ' La date/heure doit être valide, pas dans le futur, et après le début de l'étape en cours
    Dim enCours As Long, debutEnCours As Date
    If Not IsDate(txtHeure.Value) Then
        ErreurHeure = "Date/heure invalide (jj/mm/aaaa hh:mm)."
        Exit Function
    End If
    If CDate(txtHeure.Value) > Now + 1 / 24 Then
        ErreurHeure = "La date/heure est dans le futur."
        Exit Function
    End If
    enCours = LigneMouvementEnCours(NumeroChoisi())
    If enCours = 0 Then Exit Function
    debutEnCours = ThisWorkbook.Worksheets(FEUIL_MVT).Cells(enCours, COL_MVT_DEBUT).Value
    If CDate(txtHeure.Value) < debutEnCours Then
        ErreurHeure = "L'heure est avant le début de l'étape en cours (" & Format$(debutEnCours, "dd/mm hh:nn") & ")."
    End If
End Function
