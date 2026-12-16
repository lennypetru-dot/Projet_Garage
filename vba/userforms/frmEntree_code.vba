Option Explicit
'==============================================================================
' frmEntree - Entrée d'un véhicule au garage (création d'un ordre de réparation)
' Ouvert depuis la feuille Accueil ou depuis frmSuivi (bouton "Nouvelle entrée").
' Après validation, le numéro créé est disponible dans la propriété DernierOR.
'==============================================================================

Public DernierOR As String          ' numéro de l'OR créé (vide si annulé)

Private mCodes As Collection        ' codes des interventions (Referentiel)
Private mLibelles As Collection     ' libellés des interventions
Private mCategories As Collection   ' catégorie de chaque intervention

'------------------------------------------------------------------ événements
Private Sub UserForm_Initialize()
    ' Chargement des listes depuis la feuille Referentiel (Excel -> VBA)
    Set mCodes = LireColonne(FEUIL_REF, COL_REF_INT_CODE)
    Set mLibelles = LireColonne(FEUIL_REF, COL_REF_INT_LIB)
    Set mCategories = LireColonne(FEUIL_REF, COL_REF_INT_CAT)
    RemplirListe cboCategorie, CategoriesUniques()
    cboCategorie.AddItem "(toutes)", 0
    cboCategorie.ListIndex = 0

    lblNumOR.Caption = "N° OR prévu : " & ProchainNumeroOR(Year(Date))
    txtEntree.Value = Format$(Now, "dd/mm/yyyy hh:nn")
    txtPromise.Value = Format$(Now + Val(Parametre("DelaiPromisDefautH")) / 24, "dd/mm/yyyy hh:nn")
    lblAlerte.Caption = ""
    lblPrix.Caption = ""
    DernierOR = ""
End Sub

Private Sub cboCategorie_Change()
    ' Filtre la liste des interventions selon la catégorie choisie
    FiltrerInterventions cboCategorie.Value
End Sub

Private Sub cboIntervention_Change()
    ' Affiche le prix estimé dès que l'intervention est choisie (feuille Tarifs)
    If CodeInterventionChoisie() = "" Then
        lblPrix.Caption = ""
    Else
        lblPrix.Caption = "Prix estimé : " & TexteEuros(PrixEstimeTTC(CodeInterventionChoisie())) & " TTC"
    End If
End Sub

Private Sub txtImmat_Change()
    ' Majuscules automatiques et couleur rouge tant que le format est faux
    If txtImmat.Value <> UCase$(txtImmat.Value) Then
        txtImmat.Value = UCase$(txtImmat.Value)
        Exit Sub                     ' le changement relance cet événement
    End If
    If ImmatriculationValide(txtImmat.Value) Then
        txtImmat.ForeColor = RGB(0, 110, 0)
    Else
        txtImmat.ForeColor = RGB(200, 0, 0)
    End If
End Sub

Private Sub txtImmat_AfterUpdate()
    ' Signale un véhicule déjà présent à l'atelier
    If DejaPresent(txtImmat.Value) Then
        lblAlerte.Caption = "Attention : ce véhicule a déjà un OR en cours."
    Else
        lblAlerte.Caption = ""
    End If
End Sub

Private Sub txtEntree_AfterUpdate()
    VerifierDates
End Sub

Private Sub txtPromise_AfterUpdate()
    VerifierDates
End Sub

Private Sub btnValider_Click()
    Dim erreurs As String, numOR As String
    erreurs = ErreursDeSaisie()
    If Len(erreurs) > 0 Then
        MsgBox "OR non créé :" & vbCrLf & vbCrLf & erreurs, vbExclamation, "Saisie incorrecte"
        Exit Sub
    End If
    If DejaPresent(txtImmat.Value) Then
        If MsgBox("Ce véhicule a déjà un OR en cours. Créer quand même un nouvel OR ?", _
                  vbYesNo + vbQuestion, "Doublon") = vbNo Then Exit Sub
    End If

    ' Écriture dans Excel (VBA -> Excel) puis premier mouvement : Réception
    numOR = ProchainNumeroOR(Year(CDate(txtEntree.Value)))
    EnregistrerOR numOR, txtImmat.Value, txtMarque.Value, txtModele.Value, txtClient.Value, _
                  CodeInterventionChoisie(), CDate(txtEntree.Value), CDate(txtPromise.Value), txtCommentaire.Value, _
                  PrixEstimeTTC(CodeInterventionChoisie())
    EnregistrerMouvement numOR, Parametre("EtapeInitiale"), CDate(txtEntree.Value), "", "Entrée au garage"

    DernierOR = numOR
    MsgBox "Véhicule enregistré : " & numOR, vbInformation, "Entrée au garage"
    Me.Hide
End Sub

Private Sub btnAnnuler_Click()
    DernierOR = ""
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' La croix agit comme "Annuler" : on masque pour que l'appelant lise DernierOR
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        btnAnnuler_Click
    End If
End Sub

'------------------------------------------------------------------ outils privés
Private Function CategoriesUniques() As Collection
    Dim resultat As New Collection, categorie As Variant
    On Error Resume Next                ' Add avec une clé existante -> ignoré
    For Each categorie In mCategories
        resultat.Add CStr(categorie), CStr(categorie)
    Next categorie
    On Error GoTo 0
    Set CategoriesUniques = resultat
End Function

Private Sub FiltrerInterventions(ByVal categorie As String)
    Dim i As Long
    cboIntervention.Clear
    For i = 1 To mCodes.Count
        If categorie = "(toutes)" Or categorie = "" Or mCategories(i) = categorie Then
            cboIntervention.AddItem mCodes(i)
            cboIntervention.List(cboIntervention.ListCount - 1, 1) = mLibelles(i)
        End If
    Next i
End Sub

Private Function CodeInterventionChoisie() As String
    If cboIntervention.ListIndex < 0 Then
        CodeInterventionChoisie = ""
    Else
        CodeInterventionChoisie = cboIntervention.List(cboIntervention.ListIndex, 0)
    End If
End Function

Private Sub VerifierDates()
    If Not IsDate(txtEntree.Value) Or Not IsDate(txtPromise.Value) Then
        lblAlerte.Caption = "Date invalide (format jj/mm/aaaa hh:mm)."
    ElseIf CDate(txtPromise.Value) <= CDate(txtEntree.Value) Then
        lblAlerte.Caption = "La restitution promise doit être après l'entrée."
    Else
        lblAlerte.Caption = "Délai promis : " & DureeHeures(CDate(txtEntree.Value), CDate(txtPromise.Value)) & " h"
    End If
End Sub

Private Function DejaPresent(ByVal immat As String) As Boolean
    Dim ws As Worksheet, ligne As Long
    Set ws = ThisWorkbook.Worksheets(FEUIL_OR)
    ligne = 2
    Do While Len(CStr(ws.Cells(ligne, COL_OR_NUM).Value)) > 0
        If ws.Cells(ligne, COL_OR_IMMAT).Value = UCase$(Trim$(immat)) And _
           ws.Cells(ligne, COL_OR_ETAPE).Value <> Parametre("EtapeFinale") Then
            DejaPresent = True
            Exit Function
        End If
        ligne = ligne + 1
    Loop
End Function

Private Function ErreursDeSaisie() As String
    Dim e As String
    If Not ImmatriculationValide(txtImmat.Value) Then e = e & "- Immatriculation au format AA-123-AA." & vbCrLf
    If Len(Trim$(txtMarque.Value)) = 0 Then e = e & "- Marque obligatoire." & vbCrLf
    If Len(Trim$(txtModele.Value)) = 0 Then e = e & "- Modèle obligatoire." & vbCrLf
    If Len(Trim$(txtClient.Value)) = 0 Then e = e & "- Client obligatoire." & vbCrLf
    If CodeInterventionChoisie() = "" Then e = e & "- Choisir une intervention." & vbCrLf
    If Not IsDate(txtEntree.Value) Then
        e = e & "- Date d'entrée invalide." & vbCrLf
    ElseIf CDate(txtEntree.Value) > Now + 1 / 24 Then
        e = e & "- La date d'entrée est dans le futur." & vbCrLf
    End If
    If Not IsDate(txtPromise.Value) Then
        e = e & "- Date promise invalide." & vbCrLf
    ElseIf IsDate(txtEntree.Value) Then
        If CDate(txtPromise.Value) <= CDate(txtEntree.Value) Then e = e & "- Date promise avant l'entrée." & vbCrLf
    End If
    ErreursDeSaisie = e
End Function
