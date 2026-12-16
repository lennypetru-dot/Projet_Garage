Attribute VB_Name = "ModInstallation"
'==============================================================================
' ModInstallation - Reconstruit la partie VBA du classeur à partir du dossier vba/
'
'   - réimporte le module ModAtelier (vba/modules/ModAtelier.bas)
'   - crée les UserForms frmEntree, frmSuivi et frmFacture (contrôles + code des fichiers
'     vba/userforms/*_code.vba)
'   - crée les boutons de la feuille Accueil
'
' Prérequis (une seule fois) : Fichier > Options > Centre de gestion de la
' confidentialité > Paramètres > Paramètres des macros > cocher
' « Accès approuvé au modèle d'objet du projet VBA ». (À décocher ensuite.)
'
' Intérêt : le code source VBA est versionné en texte dans vba/ (Git ne sait pas
' comparer un .xlsm). Après une modification d'un fichier de vba/, relancer
' InstallerProjet pour mettre le classeur à jour.
'==============================================================================
Option Explicit

Private Const VBEXT_CT_MSFORM As Long = 3
Private Const STYLE_LISTE As Long = 2          ' fmStyleDropDownList

'------------------------------------------------------------------ point d'entrée
Public Sub InstallerProjet()
    Dim dossierVBA As String
    If Not AccesProjetAutorise() Then
        MsgBox "Accès au projet VBA refusé." & vbCrLf & vbCrLf & _
               "Fichier > Options > Centre de gestion de la confidentialité > Paramètres" & vbCrLf & _
               "> Paramètres des macros > cocher « Accès approuvé au modèle d'objet du projet VBA »." & _
               vbCrLf & vbCrLf & "Puis relancer InstallerProjet.", vbExclamation, "Installation"
        Exit Sub
    End If
    dossierVBA = CheminDossierVBA()
    If Len(Dir(dossierVBA & "modules" & Application.PathSeparator & "ModAtelier.bas")) = 0 Then
        MsgBox "Dossier vba introuvable : " & dossierVBA & vbCrLf & _
               "Le classeur doit rester dans le dossier excel/ du projet.", vbCritical, "Installation"
        Exit Sub
    End If

    RemplacerModule "ModAtelier", dossierVBA & "modules" & Application.PathSeparator & "ModAtelier.bas"
    CreerFrmEntree dossierVBA & "userforms" & Application.PathSeparator & "frmEntree_code.vba"
    CreerFrmSuivi dossierVBA & "userforms" & Application.PathSeparator & "frmSuivi_code.vba"
    CreerFrmFacture dossierVBA & "userforms" & Application.PathSeparator & "frmFacture_code.vba"
    CreerBoutons

    MsgBox "Installation terminée : ModAtelier, frmEntree, frmSuivi, frmFacture et boutons." & vbCrLf & _
           "Enregistrer le classeur (Ctrl+S).", vbInformation, "Installation"
End Sub

'------------------------------------------------------------------ outils
Private Function AccesProjetAutorise() As Boolean
    Dim nombre As Long
    On Error Resume Next
    nombre = ThisWorkbook.VBProject.VBComponents.Count
    AccesProjetAutorise = (Err.Number = 0)
    On Error GoTo 0
End Function

' Dossier du classeur sur le disque. Quand le classeur est dans OneDrive,
' ThisWorkbook.Path renvoie une adresse https:// : on retrouve alors le
' dossier local en cherchant la fin de l'adresse sous le dossier OneDrive.
Private Function DossierLocal() As String
    Dim chemin As String, reste As String
    Dim morceaux() As String, racine As Variant
    Dim i As Long, j As Long
    chemin = ThisWorkbook.Path
    If LCase$(Left$(chemin, 4)) <> "http" Then
        DossierLocal = chemin
        Exit Function
    End If
    morceaux = Split(Replace(chemin, "%20", " "), "/")
    For Each racine In Array(Environ$("OneDrive"), Environ$("OneDriveConsumer"), Environ$("OneDriveCommercial"))
        If Len(racine) > 0 Then
            For i = 3 To UBound(morceaux)
                reste = ""
                For j = i To UBound(morceaux)
                    reste = reste & "\" & morceaux(j)
                Next j
                If Len(Dir(racine & reste, vbDirectory)) > 0 Then
                    DossierLocal = racine & reste
                    Exit Function
                End If
            Next i
        End If
    Next racine
    DossierLocal = chemin
End Function

Private Function CheminDossierVBA() As String
    Dim s As String
    s = Application.PathSeparator
    CheminDossierVBA = DossierLocal() & s & ".." & s & "vba" & s
End Function

Private Sub SupprimerComposant(ByVal nom As String)
    ' Renommer avant de supprimer : la suppression n'est effective qu'à la fin
    ' de la macro, et le nom doit être libre tout de suite.
    Dim comp As Object
    On Error Resume Next
    Set comp = ThisWorkbook.VBProject.VBComponents(nom)
    On Error GoTo 0
    If comp Is Nothing Then Exit Sub
    comp.Name = Left$(nom, 20) & "_old" & Format$(Now, "hhnnss")
    ThisWorkbook.VBProject.VBComponents.Remove comp
End Sub

Private Sub RemplacerModule(ByVal nom As String, ByVal chemin As String)
    SupprimerComposant nom
    ThisWorkbook.VBProject.VBComponents.Import chemin
End Sub

Private Function CreerUserForm(ByVal nom As String, ByVal titre As String, _
                               ByVal largeur As Single, ByVal hauteur As Single) As Object
    Dim comp As Object
    SupprimerComposant nom
    Set comp = ThisWorkbook.VBProject.VBComponents.Add(VBEXT_CT_MSFORM)
    comp.Name = nom
    comp.Properties("Caption") = titre
    comp.Properties("Width") = largeur
    comp.Properties("Height") = hauteur
    Set CreerUserForm = comp
End Function

Private Sub ChargerCode(ByVal comp As Object, ByVal chemin As String)
    With comp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromFile chemin
    End With
End Sub

Private Function Ajouter(ByVal comp As Object, ByVal typeControle As String, ByVal nom As String, _
                         ByVal texte As String, ByVal x As Single, ByVal y As Single, _
                         ByVal largeur As Single, ByVal hauteur As Single) As Object
    Dim c As Object
    Set c = comp.Designer.Controls.Add("Forms." & typeControle & ".1")
    c.Name = nom
    c.Left = x: c.Top = y: c.Width = largeur: c.Height = hauteur
    If typeControle = "Label" Or typeControle = "CommandButton" Or typeControle = "CheckBox" Then c.Caption = texte
    If typeControle = "ComboBox" Then c.Style = STYLE_LISTE
    Set Ajouter = c
End Function

Private Sub LigneSaisie(ByVal comp As Object, ByVal libelle As String, ByVal typeControle As String, _
                        ByVal nom As String, ByVal y As Single, ByVal largeur As Single)
    ' Une ligne de formulaire : libellé à gauche, contrôle à droite
    Ajouter comp, "Label", "lbl_" & nom, libelle, 12, y + 2, 110, 16
    Ajouter comp, typeControle, nom, "", 126, y, largeur, 18
End Sub

'------------------------------------------------------------------ frmEntree
Private Sub CreerFrmEntree(ByVal cheminCode As String)
    Dim comp As Object, c As Object, y As Single, i As Long
    Dim libelles As Variant, types As Variant, noms As Variant
    Set comp = CreerUserForm("frmEntree", "Entrée d'un véhicule au garage", 360, 384)

    Set c = Ajouter(comp, "Label", "lblNumOR", "N° OR", 12, 8, 324, 18)
    c.Font.Bold = True
    libelles = Array("Immatriculation", "Marque", "Modèle", "Client", "Catégorie", _
                     "Intervention", "Entrée le", "Restitution promise", "Commentaire")
    types = Array("TextBox", "TextBox", "TextBox", "TextBox", "ComboBox", _
                  "ComboBox", "TextBox", "TextBox", "TextBox")
    noms = Array("txtImmat", "txtMarque", "txtModele", "txtClient", "cboCategorie", _
                 "cboIntervention", "txtEntree", "txtPromise", "txtCommentaire")
    y = 36
    For i = 0 To UBound(noms)
        LigneSaisie comp, CStr(libelles(i)), CStr(types(i)), CStr(noms(i)), y, 210
        y = y + 24
    Next i
    With comp.Designer.Controls("cboIntervention")
        .ColumnCount = 2
        .ColumnWidths = "75 pt;150 pt"
        .ListWidth = 240
    End With
    comp.Designer.Controls("txtImmat").MaxLength = 9

    Set c = Ajouter(comp, "Label", "lblPrix", "", 126, y, 210, 18)
    c.Font.Bold = True
    y = y + 22
    Set c = Ajouter(comp, "Label", "lblAlerte", "", 12, y + 4, 324, 30)
    c.ForeColor = RGB(200, 0, 0)
    c.WordWrap = True
    Ajouter comp, "CommandButton", "btnValider", "Valider l'entrée", 126, y + 40, 100, 26
    Ajouter comp, "CommandButton", "btnAnnuler", "Annuler", 236, y + 40, 100, 26
    comp.Designer.Controls("btnValider").Default = True
    ChargerCode comp, cheminCode
End Sub

'------------------------------------------------------------------ frmSuivi
Private Sub CreerFrmSuivi(ByVal cheminCode As String)
    Dim comp As Object, c As Object, y As Single, i As Long
    Dim libelles As Variant, types As Variant, noms As Variant
    Set comp = CreerUserForm("frmSuivi", "Suivi de l'atelier", 420, 389)

    LigneSaisie comp, "Rechercher (immat.)", "TextBox", "txtRecherche", 10, 280
    LigneSaisie comp, "Véhicule présent", "ComboBox", "cboOR", 34, 280
    comp.Designer.Controls("cboOR").ListWidth = 300
    Set c = Ajouter(comp, "Label", "lblInfos", "", 12, 60, 394, 100)
    c.BackColor = RGB(242, 242, 242)
    c.WordWrap = True

    libelles = Array("Nouvelle étape", "Mécanicien", "Date / heure", "Commentaire")
    types = Array("ComboBox", "ComboBox", "TextBox", "TextBox")
    noms = Array("cboEtape", "cboMecanicien", "txtHeure", "txtCommentaire")
    y = 168
    For i = 0 To UBound(noms)
        LigneSaisie comp, CStr(libelles(i)), CStr(types(i)), CStr(noms(i)), y, 280
        y = y + 24
    Next i

    Set c = Ajouter(comp, "Label", "lblAlerte", "", 12, y + 4, 394, 30)
    c.ForeColor = RGB(200, 0, 0)
    c.WordWrap = True
    Ajouter comp, "CommandButton", "btnAvancer", "Enregistrer le passage", 12, y + 40, 150, 26
    Ajouter comp, "CommandButton", "btnNouvelle", "Nouvelle entrée...", 170, y + 40, 120, 26
    Ajouter comp, "CommandButton", "btnFermer", "Fermer", 298, y + 40, 108, 26
    ChargerCode comp, cheminCode
End Sub

'------------------------------------------------------------------ frmFacture
Private Sub CreerFrmFacture(ByVal cheminCode As String)
    Dim comp As Object, c As Object
    Set comp = CreerUserForm("frmFacture", "Facturation", 330, 296)
    Set c = Ajouter(comp, "Label", "lblOR", "", 12, 8, 300, 30)
    c.WordWrap = True
    LigneSaisie comp, "Pièces (€ HT)", "TextBox", "txtPieces", 44, 100
    LigneSaisie comp, "Main d'oeuvre (h)", "TextBox", "txtHeures", 68, 100
    Ajouter comp, "Label", "lblTaux", "", 12, 96, 300, 16
    Ajouter comp, "Label", "lblHT", "", 12, 118, 300, 16
    Ajouter comp, "Label", "lblTVA", "", 12, 138, 300, 16
    Set c = Ajouter(comp, "Label", "lblTTC", "", 12, 160, 300, 20)
    c.Font.Bold = True
    c.Font.Size = 12
    Ajouter comp, "CheckBox", "chkPDF", "Enregistrer la facture en PDF", 12, 190, 300, 18
    Ajouter comp, "CommandButton", "btnValider", "Valider la facture", 60, 220, 110, 26
    Ajouter comp, "CommandButton", "btnAnnuler", "Annuler", 180, 220, 90, 26
    ChargerCode comp, cheminCode
End Sub

'------------------------------------------------------------------ boutons Accueil
Private Sub CreerBoutons()
    Dim ws As Worksheet, i As Long, textes As Variant, macros As Variant, zone As Range, b As Object
    Set ws = ThisWorkbook.Worksheets("Accueil")
    For i = ws.Buttons.Count To 1 Step -1
        If Left$(ws.Buttons(i).Name, 4) = "btn_" Then ws.Buttons(i).Delete
    Next i
    textes = Array("1. Nouvelle entrée de véhicule", "2. Suivi de l'atelier", _
                   "3. Exporter pour Python", "4. Exporter + générer les pages HTML", _
                   "5. Préparer la démo (dates à aujourd'hui)", _
                   "6. Réinitialiser les données (retour en arrière)")
    macros = Array("Bouton_NouvelleEntree", "Bouton_SuiviAtelier", "Bouton_Exporter", _
                   "Bouton_ExporterEtGenerer", "Bouton_PreparerDemo", "Bouton_Reinitialiser")
    For i = 0 To UBound(textes)
        Set zone = ws.Range("B" & (6 + 3 * i)).Resize(2, 2)
        Set b = ws.Buttons.Add(zone.Left, zone.Top, zone.Width, zone.Height)
        b.Caption = textes(i)
        b.OnAction = macros(i)
        b.Name = "btn_" & macros(i)
    Next i
End Sub
