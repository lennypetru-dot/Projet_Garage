Option Explicit
'==============================================================================
' frmFacture - Facture d'un véhicule à l'étape Facturation.
' Ouvert par frmSuivi : Preparer(numOR) remplit les valeurs proposées par la
' feuille Tarifs ; l'utilisateur peut les corriger, le total se recalcule en direct.
' Après fermeture, frmSuivi lit Valide, PiecesHT, HeuresFacturees et TotalTTC.
'==============================================================================

Public Valide As Boolean            ' Vrai si la facture a été validée
Public PiecesHT As Double           ' montant des pièces HT
Public HeuresFacturees As Double    ' heures de main d'oeuvre facturées
Public TotalTTC As Double           ' total TTC
Public AvecPDF As Boolean           ' Vrai si la facture doit être enregistrée en PDF

Private mTaux As Double             ' taux horaire HT (Referentiel)
Private mTVA As Double              ' taux de TVA (Referentiel)

'------------------------------------------------------------------ préparation
Public Sub Preparer(ByVal numOR As String)
    Dim ws As Worksheet, ligne As Long, code As String, estime As Double
    Set ws = ThisWorkbook.Worksheets(FEUIL_OR)
    ligne = LigneOR(numOR)
    code = CStr(ws.Cells(ligne, COL_OR_INTERV).Value)
    mTaux = Val(Parametre("TauxHoraireHT"))
    mTVA = Val(Parametre("TauxTVA"))
    If IsNumeric(ws.Cells(ligne, COL_OR_ESTIME).Value) Then estime = ws.Cells(ligne, COL_OR_ESTIME).Value
    lblOR.Caption = numOR & " - " & ws.Cells(ligne, COL_OR_IMMAT).Value & " - " & _
                    ws.Cells(ligne, COL_OR_MARQUE).Value & " " & ws.Cells(ligne, COL_OR_MODELE).Value & _
                    vbCrLf & "Intervention : " & code & "   (estimé : " & _
                    TexteEuros(estime) & " TTC)"
    lblTaux.Caption = "Taux horaire : " & TexteEuros(mTaux) & " HT   -   TVA : " & Format$(mTVA * 100, "0.0") & " %"
    txtPieces.Value = Format$(PrixPiecesHT(code), "0.00")
    txtHeures.Value = Format$(HeuresMO(code), "0.00")
    Valide = False
    chkPDF.Value = True
    Recalculer
End Sub

'------------------------------------------------------------------ événements
Private Sub txtPieces_Change()
    Recalculer
End Sub

Private Sub txtHeures_Change()
    Recalculer
End Sub

Private Sub btnValider_Click()
    If Not ValeursCorrectes() Then
        MsgBox "Montant des pièces et heures : nombres positifs ou nuls.", vbExclamation, "Facture"
        Exit Sub
    End If
    Valide = True
    AvecPDF = chkPDF.Value
    Me.Hide
End Sub

Private Sub btnAnnuler_Click()
    Valide = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' La croix agit comme "Annuler"
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        btnAnnuler_Click
    End If
End Sub

'------------------------------------------------------------------ calcul
Private Function ValeursCorrectes() As Boolean
    ValeursCorrectes = False
    If Not IsNumeric(txtPieces.Value) Or Not IsNumeric(txtHeures.Value) Then Exit Function
    If CDbl(txtPieces.Value) < 0 Or CDbl(txtHeures.Value) < 0 Then Exit Function
    ValeursCorrectes = True
End Function

Private Sub Recalculer()
    ' Total recalculé à chaque frappe (événements Change)
    Dim mainOeuvre As Double, totalHT As Double
    If Not ValeursCorrectes() Then
        lblHT.Caption = "Valeurs invalides"
        lblTVA.Caption = ""
        lblTTC.Caption = ""
        btnValider.Enabled = False
        Exit Sub
    End If
    PiecesHT = CDbl(txtPieces.Value)
    HeuresFacturees = CDbl(txtHeures.Value)
    mainOeuvre = HeuresFacturees * mTaux
    totalHT = PiecesHT + mainOeuvre
    TotalTTC = MontantTTC(PiecesHT, HeuresFacturees, mTaux, mTVA)
    lblHT.Caption = "Main d'oeuvre : " & TexteEuros(mainOeuvre) & " HT   -   Total HT : " & TexteEuros(totalHT)
    lblTVA.Caption = "TVA : " & TexteEuros(TotalTTC - totalHT)
    lblTTC.Caption = "TOTAL TTC : " & TexteEuros(TotalTTC)
    btnValider.Enabled = True
End Sub
