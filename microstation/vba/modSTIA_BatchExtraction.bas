Attribute VB_Name = "modSTIA_BatchExtraction"
Option Explicit

' ============================================================================
' modSTIA_BatchExtraction - BE STIA / Gabin LEBALLAIS
'
' Ouvre tous les .dgn d'un dossier projet, reutilise la lecture de tags de
' modSTIA_Extraction (meme projet VBA), et consolide le tout dans UN
' classeur Excel :
'   - un onglet par isometrique (nomme d'apres le champ NLIGNE, ou le nom
'     de fichier si NLIGNE est vide)
'   - un onglet "Table debit consolidee" : regroupement par description/
'     DN/SCH/matiere/N ASTM, tous isometriques du dossier confondus
'
' PRE-REQUIS : modSTIA_Extraction doit etre importe dans le meme projet
' VBA (ce module appelle ExtraireDonneesModeleActif, GrouperComposants,
' EcrireEnteteEtBom, ChampEntete, qui y sont definis en Public).
'
' Fichier volontairement en ASCII pur (pas d'accents), memes raisons que
' modSTIA_Extraction.bas.
'
' FIABILITE : la boucle d'ouverture/fermeture de fichiers (Application.
' OpenDesignFile / DesignFile.Close) suit le schema standard documente pour
' le traitement par lots en VBA MicroStation, mais n'a pas ete executee
' faute d'installation MicroStation dans cet environnement de
' developpement. A valider sur un dossier de 2-3 fichiers avant de lancer
' sur un lot complet. Voir README.md du dossier.
' ============================================================================

' Macro a lancer depuis MicroStation : Macro > Visual Basic Editor > F5
' (avec le curseur dans cette Sub), ou keyin :
'   vba run modSTIA_BatchExtraction.GenererTableDeDebitProjet
Public Sub GenererTableDeDebitProjet()
    Dim dossier As String
    Dim fso As Object
    Dim xlApp As Object
    Dim wb As Object
    Dim consolide As Object
    Dim erreurs As New Collection
    Dim fichier As Object
    Dim premier As Boolean
    Dim nbFichiers As Long
    Dim wsConsolide As Object
    Dim e As Variant
    Dim msg As String

    dossier = ChoisirDossier()
    If dossier = "" Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(dossier) Then
        MsgBox "Dossier introuvable : " & dossier, vbCritical
        Exit Sub
    End If

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = True
    Set wb = xlApp.Workbooks.Add
    Set consolide = CreateObject("Scripting.Dictionary")

    premier = True
    nbFichiers = 0

    For Each fichier In fso.GetFolder(dossier).Files
        If LCase(fso.GetExtensionName(fichier.Path)) = "dgn" Then
            nbFichiers = nbFichiers + 1
            If Not TraiterUnFichier(fichier.Path, wb, consolide, premier) Then
                erreurs.Add fichier.Path
            End If
        End If
    Next fichier

    If nbFichiers = 0 Then
        MsgBox "Aucun fichier .dgn trouve dans : " & dossier, vbExclamation
        wb.Close False
        Exit Sub
    End If

    Set wsConsolide = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    wsConsolide.Name = "Table debit consolidee"
    EcrireConsolide wsConsolide, consolide

    msg = nbFichiers & " fichier(s) .dgn traite(s)."
    If erreurs.Count > 0 Then
        msg = msg & vbCrLf & erreurs.Count & " fichier(s) en erreur :" & vbCrLf
        For Each e In erreurs
            msg = msg & "- " & e & vbCrLf
        Next e
    End If
    MsgBox msg, vbInformation
End Sub

' Traite un fichier .dgn : ouverture, extraction, ecriture de son onglet,
' ajout au consolide, fermeture. Retourne False en cas d'erreur (fichier
' verrouille, corrompu...) sans interrompre le traitement des autres
' fichiers du dossier.
Private Function TraiterUnFichier(chemin As String, wb As Object, consolide As Object, ByRef premier As Boolean) As Boolean
    Dim df As DesignFile
    Dim donnees As Object
    Dim groupes As Object
    Dim nomOnglet As String
    Dim ws As Object

    On Error GoTo Echec

    Set df = Application.OpenDesignFile(chemin)

    Set donnees = ExtraireDonneesModeleActif()
    Set groupes = GrouperComposants(donnees("Lignes"))

    nomOnglet = ChampEntete(donnees("Entete"), "NLIGNE")
    If nomOnglet = "" Then nomOnglet = NomFichierSansExtension(chemin)
    nomOnglet = Left(NettoyerNomOnglet(nomOnglet), 31)

    If premier Then
        Set ws = wb.Worksheets(1)
        premier = False
    Else
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    End If
    ws.Name = nomOnglet

    EcrireEnteteEtBom ws, donnees("Entete"), groupes
    AjouterAuConsolide consolide, groupes

    df.Close

    TraiterUnFichier = True
    Exit Function

Echec:
    TraiterUnFichier = False
    If Not df Is Nothing Then
        On Error Resume Next
        df.Close
        On Error GoTo 0
    End If
End Function

Private Function NomFichierSansExtension(chemin As String) As String
    Dim s As String
    Dim p As Long
    s = Mid(chemin, InStrRev(chemin, "\") + 1)
    p = InStrRev(s, ".")
    If p > 0 Then s = Left(s, p - 1)
    NomFichierSansExtension = s
End Function

Private Function NettoyerNomOnglet(s As String) As String
    Dim interdits As Variant
    Dim c As Variant
    Dim r As String
    r = s
    interdits = Array("\", "/", "?", "*", "[", "]", ":")
    For Each c In interdits
        r = Replace(r, c, "-")
    Next c
    NettoyerNomOnglet = r
End Function

' Cumule les groupes d'un isometrique dans le dictionnaire consolide
' projet (cle = description/DN/SCH/matiere/N ASTM, sans la longueur
' unitaire puisqu'on totalise sur tout le dossier).
Private Sub AjouterAuConsolide(consolide As Object, groupes As Object)
    Dim cle As Variant
    Dim cleConso As String
    Dim g As Object
    Dim gc As Object

    For Each cle In groupes.Keys
        Set g = groupes(cle)
        cleConso = g("DESCRIPTION") & "|" & g("DN") & "|" & g("SCH") & "|" & g("MATIERE") & "|" & g("NASTM")

        If Not consolide.Exists(cleConso) Then
            Set gc = CreateObject("Scripting.Dictionary")
            gc.Add "DESCRIPTION", g("DESCRIPTION")
            gc.Add "DN", g("DN")
            gc.Add "SCH", g("SCH")
            gc.Add "MATIERE", g("MATIERE")
            gc.Add "NASTM", g("NASTM")
            gc.Add "QTE", 0#
            gc.Add "LONGUEUR_TOTALE", 0#
            gc.Add "KG", 0#
            consolide.Add cleConso, gc
        End If

        Set gc = consolide(cleConso)
        gc("QTE") = gc("QTE") + g("QTE")
        gc("LONGUEUR_TOTALE") = gc("LONGUEUR_TOTALE") + g("LONGUEUR_TOTALE")
        gc("KG") = gc("KG") + g("KG")
    Next cle
End Sub

Private Sub EcrireConsolide(ws As Object, consolide As Object)
    Dim entetesCol As Variant
    Dim col As Integer
    Dim ligne As Long
    Dim cle As Variant
    Dim g As Object
    Dim totQte As Double
    Dim totLong As Double
    Dim totKg As Double

    ws.Cells(1, 1).Value = "TABLE DE DEBIT CONSOLIDEE - PROJET"
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14

    ligne = 3
    entetesCol = Array("Description", "DN", "SCH", "Matiere", "N ASTM", _
                        "Qte totale", "Longueur totale (mm)", "Masse totale (kg)")
    For col = 0 To UBound(entetesCol)
        ws.Cells(ligne, col + 1).Value = entetesCol(col)
        ws.Cells(ligne, col + 1).Font.Bold = True
    Next col

    For Each cle In consolide.Keys
        ligne = ligne + 1
        Set g = consolide(cle)

        ws.Cells(ligne, 1).Value = g("DESCRIPTION")
        ws.Cells(ligne, 2).Value = g("DN")
        ws.Cells(ligne, 3).Value = g("SCH")
        ws.Cells(ligne, 4).Value = g("MATIERE")
        ws.Cells(ligne, 5).Value = g("NASTM")
        ws.Cells(ligne, 6).Value = g("QTE")
        ws.Cells(ligne, 7).Value = g("LONGUEUR_TOTALE")
        ws.Cells(ligne, 8).Value = g("KG")

        totQte = totQte + g("QTE")
        totLong = totLong + g("LONGUEUR_TOTALE")
        totKg = totKg + g("KG")
    Next cle

    ligne = ligne + 1
    ws.Cells(ligne, 1).Value = "TOTAL PROJET"
    ws.Cells(ligne, 1).Font.Bold = True
    ws.Cells(ligne, 6).Value = totQte
    ws.Cells(ligne, 7).Value = totLong
    ws.Cells(ligne, 8).Value = totKg
    ws.Range(ws.Cells(ligne, 1), ws.Cells(ligne, 8)).Font.Bold = True

    ws.Range(ws.Cells(4, 8), ws.Cells(ligne, 8)).NumberFormat = "0.00"
    ws.Columns("A:H").AutoFit
End Sub

' Boite de saisie simple (portable, zero dependance) plutot qu'un
' FileDialog Office dont la disponibilite dans l'hote VBA MicroStation
' n'est pas garantie.
Private Function ChoisirDossier() As String
    ChoisirDossier = InputBox( _
        "Chemin complet du dossier contenant les .dgn du projet :" & vbCrLf & _
        "Exemple : C:\Projets\CASCADYA\Isometriques", _
        "Table de debit - dossier projet")
End Function
