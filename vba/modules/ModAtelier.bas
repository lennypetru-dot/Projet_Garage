Attribute VB_Name = "ModAtelier"
'==============================================================================
' ModAtelier - Module standard du projet "Suivi atelier garage"
'
' Rôle : lien bidirectionnel Excel <-> VBA et export vers Python.
'   - Fonctions (Function) : contrôles et lectures paramétrées
'   - Procédures (Sub)     : écritures dans les feuilles, export CSV, Python
'
' Feuilles utilisées :
'   OR          : un ordre de réparation par ligne (ligne 1 = en-têtes)
'   Mouvements  : un passage d'étape par ligne
'   Referentiel : étapes, interventions, mécaniciens, paramètres
'   Tarifs      : prix des pièces (HT) et heures de main d'oeuvre par intervention
'==============================================================================
Option Explicit

' ---- Noms des feuilles ----
Public Const FEUIL_OR As String = "OR"
Public Const FEUIL_MVT As String = "Mouvements"
Public Const FEUIL_REF As String = "Referentiel"
Public Const FEUIL_TARIF As String = "Tarifs"
Public Const FEUIL_FACTURE As String = "Facture"

' ---- Colonnes de la feuille OR ----
Public Const COL_OR_NUM As Long = 1
Public Const COL_OR_IMMAT As Long = 2
Public Const COL_OR_MARQUE As Long = 3
Public Const COL_OR_MODELE As Long = 4
Public Const COL_OR_CLIENT As Long = 5
Public Const COL_OR_INTERV As Long = 6
Public Const COL_OR_ENTREE As Long = 7
Public Const COL_OR_PROMISE As Long = 8
Public Const COL_OR_ETAPE As Long = 9
Public Const COL_OR_STATUT As Long = 10
Public Const COL_OR_SORTIE As Long = 11
Public Const COL_OR_COMMENT As Long = 12
Public Const COL_OR_ESTIME As Long = 13
Public Const COL_OR_PIECES As Long = 14
Public Const COL_OR_MO As Long = 15
Public Const COL_OR_TTC As Long = 16

' ---- Colonnes de la feuille Mouvements ----
Public Const COL_MVT_ID As Long = 1
Public Const COL_MVT_OR As Long = 2
Public Const COL_MVT_ETAPE As Long = 3
Public Const COL_MVT_DEBUT As Long = 4
Public Const COL_MVT_FIN As Long = 5
Public Const COL_MVT_MECA As Long = 6
Public Const COL_MVT_COMMENT As Long = 7

' ---- Colonnes de la feuille Referentiel ----
Public Const COL_REF_ETAPE_CODE As Long = 1
Public Const COL_REF_ETAPE_LIB As Long = 2
Public Const COL_REF_INT_CODE As Long = 4
Public Const COL_REF_INT_LIB As Long = 5
Public Const COL_REF_INT_CAT As Long = 6
Public Const COL_REF_MECA As Long = 8
Public Const COL_REF_PARAM_NOM As Long = 10
Public Const COL_REF_PARAM_VAL As Long = 11

' ---- Colonnes de la feuille Tarifs ----
Public Const COL_TAR_CODE As Long = 1
Public Const COL_TAR_PIECES As Long = 3
Public Const COL_TAR_HEURES As Long = 4

'==============================================================================
' FONCTIONS
'==============================================================================

' Lit une colonne d'une feuille à partir de la ligne 2 jusqu'à la 1re cellule vide.
Public Function LireColonne(ByVal nomFeuille As String, ByVal colonne As Long) As Collection
    Dim ws As Worksheet, ligne As Long, resultat As New Collection
    Set ws = ThisWorkbook.Worksheets(nomFeuille)
    ligne = 2
    Do While Len(Trim$(CStr(ws.Cells(ligne, colonne).Value))) > 0
        resultat.Add CStr(ws.Cells(ligne, colonne).Value)
        ligne = ligne + 1
    Loop
    Set LireColonne = resultat
End Function

' Valeur d'un paramètre de la feuille Referentiel (chaîne vide si absent).
Public Function Parametre(ByVal nom As String) As String
    Dim ws As Worksheet, trouve As Range
    Set ws = ThisWorkbook.Worksheets(FEUIL_REF)
    Set trouve = ws.Columns(COL_REF_PARAM_NOM).Find(What:=nom, LookAt:=xlWhole, MatchCase:=False)
    If trouve Is Nothing Then
        Parametre = ""
    Else
        Parametre = CStr(ws.Cells(trouve.Row, COL_REF_PARAM_VAL).Value)
    End If
End Function

' Vrai si l'immatriculation respecte le format SIV : AA-123-AA.
Public Function ImmatriculationValide(ByVal immat As String) As Boolean
    ImmatriculationValide = (UCase$(Trim$(immat)) Like "[A-Z][A-Z]-###-[A-Z][A-Z]")
End Function

' Numéro du prochain OR pour une année : préfixe + année + compteur sur 4 chiffres.
Public Function ProchainNumeroOR(ByVal annee As Integer) As String
    Dim ws As Worksheet, ligne As Long, prefixe As String, texte As String
    Dim numero As Long, maxi As Long
    Set ws = ThisWorkbook.Worksheets(FEUIL_OR)
    prefixe = Parametre("PrefixeOR") & CStr(annee) & "-"
    ligne = 2
    Do While Len(CStr(ws.Cells(ligne, COL_OR_NUM).Value)) > 0
        texte = CStr(ws.Cells(ligne, COL_OR_NUM).Value)
        If Left$(texte, Len(prefixe)) = prefixe Then
            numero = Val(Mid$(texte, Len(prefixe) + 1))
            If numero > maxi Then maxi = numero
        End If
        ligne = ligne + 1
    Loop
    ProchainNumeroOR = prefixe & Format$(maxi + 1, "0000")
End Function

' Ligne de la feuille OR qui contient un numéro d'OR (0 si introuvable).
Public Function LigneOR(ByVal numOR As String) As Long
    Dim trouve As Range
    Set trouve = ThisWorkbook.Worksheets(FEUIL_OR).Columns(COL_OR_NUM).Find( _
        What:=numOR, LookAt:=xlWhole, MatchCase:=True)
    If trouve Is Nothing Then LigneOR = 0 Else LigneOR = trouve.Row
End Function

' Position (1, 2, ...) d'une étape dans le flux, lue dans le Referentiel (0 si inconnue).
Public Function RangEtape(ByVal codeEtape As String) As Long
    Dim codes As Collection, i As Long
    Set codes = LireColonne(FEUIL_REF, COL_REF_ETAPE_CODE)
    For i = 1 To codes.Count
        If codes(i) = codeEtape Then
            RangEtape = i
            Exit Function
        End If
    Next i
    RangEtape = 0
End Function

' Code de l'étape qui suit une étape donnée (chaîne vide si c'est la dernière).
Public Function EtapeSuivante(ByVal codeEtape As String) As String
    Dim codes As Collection, rang As Long
    Set codes = LireColonne(FEUIL_REF, COL_REF_ETAPE_CODE)
    rang = RangEtape(codeEtape)
    If rang = 0 Or rang >= codes.Count Then
        EtapeSuivante = ""
    Else
        EtapeSuivante = codes(rang + 1)
    End If
End Function

' Vrai si le véhicule est déjà passé par une étape.
Public Function EtapeVisitee(ByVal numOR As String, ByVal codeEtape As String) As Boolean
    Dim ws As Worksheet, ligne As Long
    Set ws = ThisWorkbook.Worksheets(FEUIL_MVT)
    ligne = 2
    Do While Len(CStr(ws.Cells(ligne, COL_MVT_ID).Value)) > 0
        If ws.Cells(ligne, COL_MVT_OR).Value = numOR And ws.Cells(ligne, COL_MVT_ETAPE).Value = codeEtape Then
            EtapeVisitee = True
            Exit Function
        End If
        ligne = ligne + 1
    Loop
    EtapeVisitee = False
End Function

' Ligne du mouvement en cours (sans date de fin) d'un OR (0 si aucun).
Public Function LigneMouvementEnCours(ByVal numOR As String) As Long
    Dim ws As Worksheet, ligne As Long
    Set ws = ThisWorkbook.Worksheets(FEUIL_MVT)
    ligne = 2
    LigneMouvementEnCours = 0
    Do While Len(CStr(ws.Cells(ligne, COL_MVT_ID).Value)) > 0
        If ws.Cells(ligne, COL_MVT_OR).Value = numOR And IsEmpty(ws.Cells(ligne, COL_MVT_FIN).Value) Then
            LigneMouvementEnCours = ligne
        End If
        ligne = ligne + 1
    Loop
End Function

' Durée en heures (calendaires) entre deux dates ; 0 si fin <= début.
' (Le calcul en heures d'ouverture est fait par Python.)
Public Function DureeHeures(ByVal debut As Date, ByVal fin As Date) As Double
    If fin <= debut Then
        DureeHeures = 0
    Else
        DureeHeures = Round((fin - debut) * 24, 2)
    End If
End Function

' Vrai si la date promise est dépassée à l'instant donné.
Public Function DelaiDepasse(ByVal datePromise As Date, ByVal instant As Date) As Boolean
    DelaiDepasse = (instant > datePromise)
End Function

' Dossier du classeur sur le disque. Quand le classeur est dans OneDrive,
' ThisWorkbook.Path renvoie une adresse https:// : on retrouve alors le
' dossier local en cherchant la fin de l'adresse sous le dossier OneDrive.
Public Function DossierClasseur() As String
    Dim chemin As String, reste As String
    Dim morceaux() As String, racine As Variant
    Dim i As Long, j As Long
    chemin = ThisWorkbook.Path
    If LCase$(Left$(chemin, 4)) <> "http" Then
        DossierClasseur = chemin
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
                    DossierClasseur = racine & reste
                    Exit Function
                End If
            Next i
        End If
    Next racine
    DossierClasseur = chemin
End Function

' Chemin absolu à partir d'un chemin relatif au dossier du classeur.
Public Function CheminAbsolu(ByVal cheminRelatif As String) As String
    If InStr(1, cheminRelatif, ":") > 0 Or Left$(cheminRelatif, 2) = "\\" Then
        CheminAbsolu = cheminRelatif
    Else
        CheminAbsolu = DossierClasseur() & Application.PathSeparator & cheminRelatif
    End If
End Function

' Valeur de cellule convertie en texte pour le CSV (dates au format d'échange,
' nombres décimaux avec un point quel que soit le réglage régional).
Public Function TexteCSV(ByVal valeur As Variant) As String
    If IsEmpty(valeur) Then
        TexteCSV = ""
    ElseIf VarType(valeur) = vbDate Then
        TexteCSV = Format$(valeur, Parametre("FormatDateExport"))
    ElseIf VarType(valeur) = vbDouble Or VarType(valeur) = vbSingle Or VarType(valeur) = vbCurrency Then
        TexteCSV = Trim$(Str$(valeur))
    Else
        TexteCSV = Replace(Replace(CStr(valeur), Parametre("SeparateurCSV"), ","), vbLf, " ")
    End If
End Function

' Ligne d'une intervention dans la feuille Tarifs (0 si absente).
Public Function LigneTarif(ByVal codeIntervention As String) As Long
    Dim trouve As Range
    Set trouve = ThisWorkbook.Worksheets(FEUIL_TARIF).Columns(COL_TAR_CODE).Find( _
        What:=codeIntervention, LookAt:=xlWhole, MatchCase:=True)
    If trouve Is Nothing Then LigneTarif = 0 Else LigneTarif = trouve.Row
End Function

' Prix des pièces HT prévu pour une intervention (0 si absente des tarifs).
Public Function PrixPiecesHT(ByVal codeIntervention As String) As Double
    Dim ligne As Long
    ligne = LigneTarif(codeIntervention)
    If ligne > 0 Then PrixPiecesHT = ThisWorkbook.Worksheets(FEUIL_TARIF).Cells(ligne, COL_TAR_PIECES).Value
End Function

' Heures de main d'oeuvre facturées pour une intervention (0 si absente des tarifs).
Public Function HeuresMO(ByVal codeIntervention As String) As Double
    Dim ligne As Long
    ligne = LigneTarif(codeIntervention)
    If ligne > 0 Then HeuresMO = ThisWorkbook.Worksheets(FEUIL_TARIF).Cells(ligne, COL_TAR_HEURES).Value
End Function

' Montant TTC : (pièces HT + heures x taux horaire HT) x (1 + TVA), arrondi au centime.
Public Function MontantTTC(ByVal piecesHT As Double, ByVal heures As Double, _
                           ByVal tauxHoraire As Double, ByVal tauxTVA As Double) As Double
    MontantTTC = Round((piecesHT + heures * tauxHoraire) * (1 + tauxTVA), 2)
End Function

' Prix estimé TTC d'une intervention d'après la feuille Tarifs et les paramètres.
Public Function PrixEstimeTTC(ByVal codeIntervention As String) As Double
    PrixEstimeTTC = MontantTTC(PrixPiecesHT(codeIntervention), HeuresMO(codeIntervention), _
                               Val(Parametre("TauxHoraireHT")), Val(Parametre("TauxTVA")))
End Function

' Libellé d'une intervention lu dans la feuille Tarifs (le code si absent).
Public Function LibelleIntervention(ByVal codeIntervention As String) As String
    Dim ligne As Long
    ligne = LigneTarif(codeIntervention)
    If ligne = 0 Then
        LibelleIntervention = codeIntervention
    Else
        LibelleIntervention = CStr(ThisWorkbook.Worksheets(FEUIL_TARIF).Cells(ligne, 2).Value)
    End If
End Function

' Lit un fichier texte encodé en UTF-8 (config.json).
Public Function LireTexteUTF8(ByVal chemin As String) As String
    Dim flux As Object
    Set flux = CreateObject("ADODB.Stream")
    flux.Type = 2
    flux.Charset = "utf-8"
    flux.Open
    flux.LoadFromFile chemin
    LireTexteUTF8 = flux.ReadText
    flux.Close
End Function

' Remplace la valeur de "date_reference" dans le texte de config.json par null.
Public Function TexteConfigHeureReelle(ByVal texte As String) As String
    TexteConfigHeureReelle = TexteConfigDateReference(texte, "null")
End Function

' Remplace la valeur de "date_reference" dans le texte de config.json par
' valeurJson : null, ou une date entre guillemets ("2026-12-15 10:00").
Public Function TexteConfigDateReference(ByVal texte As String, ByVal valeurJson As String) As String
    Dim debut As Long, deuxPoints As Long, valeurDebut As Long, valeurFin As Long
    debut = InStr(1, texte, Chr$(34) & "date_reference" & Chr$(34))
    If debut = 0 Then
        TexteConfigDateReference = texte
        Exit Function
    End If
    deuxPoints = InStr(debut, texte, ":")
    valeurDebut = deuxPoints + 1
    Do While Mid$(texte, valeurDebut, 1) = " "
        valeurDebut = valeurDebut + 1
    Loop
    If Mid$(texte, valeurDebut, 1) = Chr$(34) Then
        valeurFin = InStr(valeurDebut + 1, texte, Chr$(34))       ' fin de la chaîne
    Else
        valeurFin = valeurDebut + Len("null") - 1                 ' valeur null
    End If
    TexteConfigDateReference = Left$(texte, valeurDebut - 1) & valeurJson & Mid$(texte, valeurFin + 1)
End Function

' Convertit un champ de CSV en valeur de cellule : date "aaaa-mm-jj hh:mm",
' nombre à point décimal, texte, ou vide.
Public Function ValeurCSV(ByVal texte As String) As Variant
    If Len(texte) = 0 Then
        ValeurCSV = Empty
    ElseIf texte Like "####-##-## ##:##" Then
        ValeurCSV = DateSerial(CInt(Left$(texte, 4)), CInt(Mid$(texte, 6, 2)), CInt(Mid$(texte, 9, 2))) + _
                    TimeSerial(CInt(Mid$(texte, 12, 2)), CInt(Mid$(texte, 15, 2)), 0)
    ElseIf IsNumeric(Replace(texte, ".", ",")) And texte Like "*#" And Not texte Like "*[A-Za-z]*" Then
        ValeurCSV = Val(texte)
    Else
        ValeurCSV = texte
    End If
End Function

' Montant au format "1 234,50 €".
Public Function TexteEuros(ByVal montant As Double) As String
    TexteEuros = Format$(montant, "#,##0.00") & " €"
End Function

'==============================================================================
' PROCÉDURES
'==============================================================================

' Écrit un fichier texte en UTF-8 (config.json).
Public Sub EcrireTexteUTF8(ByVal chemin As String, ByVal texte As String)
    Dim flux As Object
    Set flux = CreateObject("ADODB.Stream")
    flux.Type = 2
    flux.Charset = "utf-8"
    flux.Open
    flux.WriteText texte
    flux.SaveToFile chemin, 2                                     ' 2 = écraser
    flux.Close
End Sub

' Modifie la valeur d'un paramètre de la feuille Referentiel.
Public Sub DefinirParametre(ByVal nom As String, ByVal valeur As String)
    Dim ws As Worksheet, trouve As Range
    Set ws = ThisWorkbook.Worksheets(FEUIL_REF)
    Set trouve = ws.Columns(COL_REF_PARAM_NOM).Find(What:=nom, LookAt:=xlWhole, MatchCase:=False)
    If trouve Is Nothing Then Exit Sub
    ws.Cells(trouve.Row, COL_REF_PARAM_VAL).NumberFormat = "@"
    ws.Cells(trouve.Row, COL_REF_PARAM_VAL).Value = valeur
End Sub

' Ajoute nbJours à toutes les dates des colonnes indiquées d'une feuille.
Public Sub DecalerColonnes(ByVal nomFeuille As String, ByVal colonnes As Variant, ByVal nbJours As Long)
    Dim ws As Worksheet, ligne As Long, colonne As Variant
    Set ws = ThisWorkbook.Worksheets(nomFeuille)
    ligne = 2
    Do While Len(CStr(ws.Cells(ligne, 1).Value)) > 0
        For Each colonne In colonnes
            If VarType(ws.Cells(ligne, colonne).Value) = vbDate Then
                ws.Cells(ligne, colonne).Value = ws.Cells(ligne, colonne).Value + nbJours
            End If
        Next colonne
        ligne = ligne + 1
    Loop
End Sub

' Prépare la démo : décale les dates des données au jour indiqué et passe
' les calculs Python à l'heure réelle (date_reference = null dans config.json).
Public Sub PreparerDemo(ByVal jourCible As Date)
    Dim nbJours As Long, cheminConfig As String
    nbJours = Int(jourCible) - Int(CDate(Parametre("DateDonneesDemo")))
    DecalerColonnes FEUIL_OR, Array(COL_OR_ENTREE, COL_OR_PROMISE, COL_OR_SORTIE), nbJours
    DecalerColonnes FEUIL_MVT, Array(COL_MVT_DEBUT, COL_MVT_FIN), nbJours
    DefinirParametre "DateDonneesDemo", Format$(jourCible, "yyyy-mm-dd")
    cheminConfig = CheminAbsolu(Parametre("FichierConfig"))
    EcrireTexteUTF8 cheminConfig, TexteConfigHeureReelle(LireTexteUTF8(cheminConfig))
End Sub

' Efface toutes les lignes de données d'une feuille (la ligne 1 d'en-têtes est gardée).
Public Sub ViderFeuille(ByVal nomFeuille As String)
    Dim ws As Worksheet, derniere As Long
    Set ws = ThisWorkbook.Worksheets(nomFeuille)
    derniere = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If derniere >= 2 Then ws.Range(ws.Rows(2), ws.Rows(derniere)).ClearContents
End Sub

' Recopie un fichier CSV (même format que l'export) dans une feuille, à partir de la ligne 2.
Public Sub ImporterFeuilleCSV(ByVal nomFeuille As String, ByVal cheminFichier As String)
    Dim ws As Worksheet, num As Integer, texte As String, champs() As String
    Dim ligne As Long, colonne As Long
    Set ws = ThisWorkbook.Worksheets(nomFeuille)
    num = FreeFile
    Open cheminFichier For Input As #num
    If Not EOF(num) Then Line Input #num, texte                  ' en-têtes ignorés
    ligne = 2
    Do While Not EOF(num)
        Line Input #num, texte
        If Len(texte) > 0 Then
            champs = Split(texte, Parametre("SeparateurCSV"))
            For colonne = 0 To UBound(champs)
                ws.Cells(ligne, colonne + 1).Value = ValeurCSV(champs(colonne))
            Next colonne
            ligne = ligne + 1
        End If
    Loop
    Close #num
End Sub

' Remet l'atelier à zéro. avecDonneesTest = True : recharge les données de test
' d'origine et remet les calculs Python à leur date fixe (annule « Préparer la démo »).
' avecDonneesTest = False : atelier vide, calculs Python à l'heure réelle.
Public Sub ReinitialiserDonnees(ByVal avecDonneesTest As Boolean)
    Dim dossier As String, cheminConfig As String, dateTest As String
    ViderFeuille FEUIL_OR
    ViderFeuille FEUIL_MVT
    cheminConfig = CheminAbsolu(Parametre("FichierConfig"))
    If avecDonneesTest Then
        dossier = CheminAbsolu(Parametre("DossierDonneesTest")) & Application.PathSeparator
        ImporterFeuilleCSV FEUIL_OR, dossier & Parametre("FichierOrdres")
        ImporterFeuilleCSV FEUIL_MVT, dossier & Parametre("FichierMouvements")
        dateTest = Trim$(Replace(Parametre("DateReferenceTest"), "'", ""))
        If Not dateTest Like "####-##-## ##:##" And IsDate(dateTest) Then
            dateTest = Format$(CDate(dateTest), "yyyy-mm-dd hh:nn")
        End If
        DefinirParametre "DateDonneesDemo", Left$(dateTest, 10)
        EcrireTexteUTF8 cheminConfig, TexteConfigDateReference(LireTexteUTF8(cheminConfig), Chr$(34) & dateTest & Chr$(34))
    Else
        EcrireTexteUTF8 cheminConfig, TexteConfigHeureReelle(LireTexteUTF8(cheminConfig))
    End If
End Sub

' Remplit la feuille Facture pour un OR et l'enregistre en PDF (dossier DossierFactures).
Public Sub ExporterFacturePDF(ByVal numOR As String)
    Dim f As Worksheet, o As Worksheet, ligne As Long, dossier As String, fichier As String
    ligne = LigneOR(numOR)
    If ligne = 0 Then Exit Sub
    Set f = ThisWorkbook.Worksheets(FEUIL_FACTURE)
    Set o = ThisWorkbook.Worksheets(FEUIL_OR)
    f.Range("B2").Value = Parametre("NomGarage")
    f.Range("C5").Value = numOR
    f.Range("C6").Value = Now
    f.Range("C7").Value = o.Cells(ligne, COL_OR_CLIENT).Value
    f.Range("C8").Value = o.Cells(ligne, COL_OR_MARQUE).Value & " " & o.Cells(ligne, COL_OR_MODELE).Value
    f.Range("C9").Value = o.Cells(ligne, COL_OR_IMMAT).Value
    f.Range("C10").Value = LibelleIntervention(CStr(o.Cells(ligne, COL_OR_INTERV).Value))
    f.Range("C13").Value = o.Cells(ligne, COL_OR_PIECES).Value
    f.Range("C14").Value = o.Cells(ligne, COL_OR_MO).Value
    f.Range("C16").Value = Val(Parametre("TauxTVA"))
    dossier = CheminAbsolu(Parametre("DossierFactures"))
    If Len(Dir(dossier, vbDirectory)) = 0 Then MkDir dossier
    fichier = dossier & Application.PathSeparator & "Facture_" & numOR & ".pdf"
    f.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fichier, OpenAfterPublish:=True
End Sub

' Remplit une ListBox ou une ComboBox avec les valeurs d'une collection.
Public Sub RemplirListe(ByVal controle As Object, ByVal valeurs As Collection)
    Dim valeur As Variant
    controle.Clear
    For Each valeur In valeurs
        controle.AddItem CStr(valeur)
    Next valeur
End Sub

' Ajoute un ordre de réparation dans la feuille OR.
Public Sub EnregistrerOR(ByVal numOR As String, ByVal immat As String, ByVal marque As String, _
                         ByVal modele As String, ByVal client As String, ByVal codeIntervention As String, _
                         ByVal dateEntree As Date, ByVal datePromise As Date, ByVal commentaire As String, _
                         ByVal prixEstime As Double)
    Dim ws As Worksheet, ligne As Long
    Set ws = ThisWorkbook.Worksheets(FEUIL_OR)
    ligne = ws.Cells(ws.Rows.Count, COL_OR_NUM).End(xlUp).Row + 1
    ws.Cells(ligne, COL_OR_NUM).Value = numOR
    ws.Cells(ligne, COL_OR_IMMAT).Value = UCase$(Trim$(immat))
    ws.Cells(ligne, COL_OR_MARQUE).Value = Trim$(marque)
    ws.Cells(ligne, COL_OR_MODELE).Value = Trim$(modele)
    ws.Cells(ligne, COL_OR_CLIENT).Value = Trim$(client)
    ws.Cells(ligne, COL_OR_INTERV).Value = codeIntervention
    ws.Cells(ligne, COL_OR_ENTREE).Value = dateEntree
    ws.Cells(ligne, COL_OR_PROMISE).Value = datePromise
    ws.Cells(ligne, COL_OR_STATUT).Value = "En cours"
    ws.Cells(ligne, COL_OR_COMMENT).Value = Trim$(commentaire)
    ws.Cells(ligne, COL_OR_ESTIME).Value = prixEstime
    ws.Range(ws.Cells(ligne, COL_OR_ENTREE), ws.Cells(ligne, COL_OR_PROMISE)).NumberFormat = "dd/mm/yyyy hh:mm"
End Sub

' Enregistre la facture d'un OR : pièces HT, main d'oeuvre HT et total TTC.
Public Sub EnregistrerFacture(ByVal numOR As String, ByVal piecesHT As Double, _
                              ByVal heures As Double, ByVal totalTTC As Double)
    Dim ligne As Long
    ligne = LigneOR(numOR)
    If ligne = 0 Then Exit Sub
    With ThisWorkbook.Worksheets(FEUIL_OR)
        .Cells(ligne, COL_OR_PIECES).Value = Round(piecesHT, 2)
        .Cells(ligne, COL_OR_MO).Value = Round(heures * Val(Parametre("TauxHoraireHT")), 2)
        .Cells(ligne, COL_OR_TTC).Value = Round(totalTTC, 2)
    End With
End Sub

' Enregistre le passage d'un OR dans une étape :
' ferme le mouvement en cours, crée le nouveau et met à jour la feuille OR.
Public Sub EnregistrerMouvement(ByVal numOR As String, ByVal codeEtape As String, ByVal debut As Date, _
                                ByVal mecanicien As String, ByVal commentaire As String)
    Dim ws As Worksheet, ligne As Long, enCours As Long, ligneOrdre As Long
    Set ws = ThisWorkbook.Worksheets(FEUIL_MVT)

    enCours = LigneMouvementEnCours(numOR)
    If enCours > 0 Then ws.Cells(enCours, COL_MVT_FIN).Value = debut

    ligne = ws.Cells(ws.Rows.Count, COL_MVT_ID).End(xlUp).Row + 1
    ws.Cells(ligne, COL_MVT_ID).Value = "M" & Format$(ligne - 1, "0000")
    ws.Cells(ligne, COL_MVT_OR).Value = numOR
    ws.Cells(ligne, COL_MVT_ETAPE).Value = codeEtape
    ws.Cells(ligne, COL_MVT_DEBUT).Value = debut
    ws.Cells(ligne, COL_MVT_MECA).Value = mecanicien
    ws.Cells(ligne, COL_MVT_COMMENT).Value = Trim$(commentaire)
    ws.Range(ws.Cells(ligne, COL_MVT_DEBUT), ws.Cells(ligne, COL_MVT_FIN)).NumberFormat = "dd/mm/yyyy hh:mm"

    ligneOrdre = LigneOR(numOR)
    If ligneOrdre = 0 Then Exit Sub
    With ThisWorkbook.Worksheets(FEUIL_OR)
        .Cells(ligneOrdre, COL_OR_ETAPE).Value = codeEtape
        If codeEtape = Parametre("EtapeFinale") Then
            .Cells(ligneOrdre, COL_OR_STATUT).Value = "Restitué"
            .Cells(ligneOrdre, COL_OR_SORTIE).Value = debut
            .Cells(ligneOrdre, COL_OR_SORTIE).NumberFormat = "dd/mm/yyyy hh:mm"
        Else
            .Cells(ligneOrdre, COL_OR_STATUT).Value = "En cours"
            .Cells(ligneOrdre, COL_OR_SORTIE).ClearContents
        End If
    End With
End Sub

' Écrit une feuille (en-têtes compris) dans un fichier CSV.
Public Sub ExporterFeuilleCSV(ByVal nomFeuille As String, ByVal cheminFichier As String)
    Dim ws As Worksheet, ligne As Long, colonne As Long, nbCol As Long, texte As String
    Dim num As Integer, separateur As String
    Set ws = ThisWorkbook.Worksheets(nomFeuille)
    separateur = Parametre("SeparateurCSV")
    nbCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    num = FreeFile
    Open cheminFichier For Output As #num
    ligne = 1
    Do While Len(CStr(ws.Cells(ligne, 1).Value)) > 0
        texte = ""
        For colonne = 1 To nbCol
            If colonne > 1 Then texte = texte & separateur
            texte = texte & TexteCSV(ws.Cells(ligne, colonne).Value)
        Next colonne
        Print #num, texte
        ligne = ligne + 1
    Loop
    Close #num
End Sub

' Exporte les feuilles OR et Mouvements vers le dossier d'échange lu par Python.
Public Sub ExporterEchange(ByVal afficherMessage As Boolean)
    Dim dossier As String
    dossier = CheminAbsolu(Parametre("DossierEchange"))
    If Len(Dir(dossier, vbDirectory)) = 0 Then
        MsgBox "Dossier d'échange introuvable :" & vbCrLf & dossier, vbCritical, "Export"
        Exit Sub
    End If
    ExporterFeuilleCSV FEUIL_OR, dossier & Application.PathSeparator & Parametre("FichierOrdres")
    ExporterFeuilleCSV FEUIL_MVT, dossier & Application.PathSeparator & Parametre("FichierMouvements")
    If afficherMessage Then
        MsgBox "Export terminé dans :" & vbCrLf & dossier, vbInformation, "Export"
    End If
End Sub

' Lance le traitement Python (main.py) dans une fenêtre de commande.
Public Sub LancerTraitementPython(ByVal ouvrirPages As Boolean)
    Dim dossierPython As String, commande As String
    dossierPython = CheminAbsolu(Parametre("DossierPython"))
    commande = "cmd.exe /k cd /d """ & dossierPython & """ && " & Parametre("CommandePython") & " main.py"
    If ouvrirPages Then commande = commande & " --ouvrir"
    Shell commande, vbNormalFocus
End Sub

'==============================================================================
' MACROS DES BOUTONS (sans paramètre, appelées depuis la feuille Accueil)
'==============================================================================
' Les UserForms sont appelés par leur nom (VBA.UserForms.Add) pour que ce module
' se compile même avant la création des UserForms par ModInstallation.
Public Sub Bouton_NouvelleEntree()
    Dim formulaire As Object
    Set formulaire = VBA.UserForms.Add("frmEntree")
    formulaire.Show
    Unload formulaire
End Sub

Public Sub Bouton_SuiviAtelier()
    Dim formulaire As Object
    Set formulaire = VBA.UserForms.Add("frmSuivi")
    formulaire.Show
End Sub

Public Sub Bouton_Exporter()
    ExporterEchange True
End Sub

Public Sub Bouton_ExporterEtGenerer()
    ExporterEchange False
    LancerTraitementPython True
End Sub

Public Sub Bouton_PreparerDemo()
    Dim jours As Long
    jours = Int(Date) - Int(CDate(Parametre("DateDonneesDemo")))
    If MsgBox("Préparer la démo :" & vbCrLf & _
              "- toutes les dates (OR et mouvements) sont décalées de " & jours & " jour(s)" & vbCrLf & _
              "  pour que les données de test tombent aujourd'hui ;" & vbCrLf & _
              "- les calculs Python passent à l'heure réelle (config.json)." & vbCrLf & vbCrLf & _
              "Continuer ?", vbYesNo + vbQuestion, "Préparer la démo") = vbNo Then Exit Sub
    PreparerDemo Date
    ExporterEchange False
    MsgBox "Démo prête. Cliquer ensuite sur le bouton 4 pour régénérer les pages.", vbInformation, "Préparer la démo"
End Sub

Public Sub Bouton_Reinitialiser()
    Dim reponse As VbMsgBoxResult
    reponse = MsgBox("Réinitialiser les données de l'atelier :" & vbCrLf & vbCrLf & _
                     "OUI : remettre les données de test d'origine" & vbCrLf & _
                     "        (annule les saisies et le bouton 5) ;" & vbCrLf & _
                     "NON : tout effacer (atelier vide, heure réelle) ;" & vbCrLf & _
                     "ANNULER : ne rien changer." & vbCrLf & vbCrLf & _
                     "Les saisies actuelles seront perdues.", _
                     vbYesNoCancel + vbExclamation, "Réinitialiser")
    If reponse = vbCancel Then Exit Sub
    ReinitialiserDonnees (reponse = vbYes)
    ExporterEchange False
    MsgBox "Données réinitialisées. Cliquer sur le bouton 4 pour régénérer les pages.", _
           vbInformation, "Réinitialiser"
End Sub
