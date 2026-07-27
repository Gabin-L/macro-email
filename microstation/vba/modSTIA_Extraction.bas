Attribute VB_Name = "modSTIA_Extraction"
Option Explicit

' ============================================================================
' modSTIA_Extraction - BE STIA / Gabin LEBALLAIS
'
' Extrait la nomenclature (BOM) et la table de debit d'UN isometrique (le
' fichier .dgn actif) vers un classeur Excel au format STIA.
'
' PRE-REQUIS (a faire une fois par fichier, ou une fois dans un fichier
' modele/seed copie pour chaque nouvel isometrique), via le dialogue natif
' MicroStation Element > Tags > Define (chemin exact selon configuration/
' workspace) :
'
'   Tag Set "STIA_ENTETE" - 1 instance, attachee au cartouche/bordure
'       NLIGNE, CLASSE, FLUIDE, PDESIGN, TDESIGN, MATIERE, SCHEDULE, TEST, NORME
'
'   Tag Set "STIA_COMPOSANT" - 1 instance par composant place (coude,
'   bride, vanne, troncon de tube...)
'       DESCRIPTION, DN, SCH, MATIERE, NASTM, LONGUEUR, QTE, KG
'
'   -> Definir TOUS les champs en type "Character" (texte), y compris les
'      champs numeriques (DN, LONGUEUR, QTE, KG). Simplifie la lecture VBA ;
'      la conversion numerique se fait a l'extraction (fonction NumOrZero).
'
' Fichier volontairement en ASCII pur (pas d'accents) : evite les problemes
' d'encodage a l'import du .bas dans l'editeur VBA sur un poste different.
'
' FIABILITE : ecrit a partir de la documentation officielle de l'API VBA
' MicroStation (HasAnyTags / GetTags / TagElement.Value / TagSetName /
' TagDefinitionName confirmes par la doc Bentley et LA Solutions). Jamais
' execute faute d'installation MicroStation dans cet environnement de
' developpement -> a valider sur 2-3 isometriques reels avant usage en
' serie. Voir README.md du dossier pour le detail des points a verifier.
' ============================================================================

' kg/m, acier/inox - cf. abaque STIA (a completer selon vos DN/SCH reels)
Private Function TableMasseLineique() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "25|10S", 1.27:   d.Add "25|40", 1.69:   d.Add "25|80", 2.2
    d.Add "50|10S", 2.09:   d.Add "50|40", 3.39:   d.Add "50|80", 4.86
    d.Add "80|10S", 3.4:    d.Add "80|40", 5.74:   d.Add "80|80", 7.68
    d.Add "100|10S", 4.15:  d.Add "100|40", 7.09:  d.Add "100|80", 9.39
    d.Add "150|10S", 7.82:  d.Add "150|40", 13.62: d.Add "150|80", 17.15
    Set TableMasseLineique = d
End Function

Private Function Champ(d As Object, nom As String) As String
    If d.Exists(nom) Then
        Champ = d(nom)
    Else
        Champ = ""
    End If
End Function

Private Function NumOrZero(s As String) As Double
    If IsNumeric(s) Then
        NumOrZero = CDbl(s)
    Else
        NumOrZero = 0
    End If
End Function

' Scanne le modele actif, lit toutes les instances STIA_ENTETE et
' STIA_COMPOSANT portees par les elements du fichier. Retourne un
' Dictionary avec deux cles :
'   "Entete" -> Dictionary des champs d'en-tete (NLIGNE, CLASSE, ...)
'   "Lignes" -> Collection de Dictionary, un par composant tague
Public Function ExtraireDonneesModeleActif() As Object
    Dim resultat As Object
    Dim entete As Object
    Dim lignes As New Collection
    Dim oScanCriteria As New ElementScanCriteria
    Dim oEnumerator As ElementEnumerator
    Dim el As Element
    Dim oTags() As TagElement
    Dim i As Long
    Dim composant As Object

    Set resultat = CreateObject("Scripting.Dictionary")
    Set entete = CreateObject("Scripting.Dictionary")

    Set oEnumerator = ActiveModelReference.Scan(oScanCriteria)
    Do While oEnumerator.MoveNext
        Set el = oEnumerator.Current
        If el.HasAnyTags Then
            oTags = el.GetTags()
            If UBound(oTags) >= LBound(oTags) Then
                Select Case oTags(LBound(oTags)).TagSetName

                    Case "STIA_ENTETE"
                        For i = LBound(oTags) To UBound(oTags)
                            entete(oTags(i).TagDefinitionName) = CStr(oTags(i).Value)
                        Next i

                    Case "STIA_COMPOSANT"
                        Set composant = CreateObject("Scripting.Dictionary")
                        For i = LBound(oTags) To UBound(oTags)
                            composant(oTags(i).TagDefinitionName) = CStr(oTags(i).Value)
                        Next i
                        lignes.Add composant

                End Select
            End If
        End If
    Loop

    resultat.Add "Entete", entete
    resultat.Add "Lignes", lignes
    Set ExtraireDonneesModeleActif = resultat
End Function

' Regroupe les composants identiques (meme description/DN/SCH/matiere/
' N ASTM/longueur) en sommant quantites et masses. Calcule automatiquement
' la masse des troncons de tube depuis l'abaque si le champ KG est vide.
Public Function GrouperComposants(lignes As Collection) As Object
    Dim groupes As Object
    Dim masses As Object
    Dim c As Object
    Dim g As Object
    Dim cle As String
    Dim cleMasse As String
    Dim qte As Double
    Dim longueur As Double
    Dim masseUnitaire As Double

    Set groupes = CreateObject("Scripting.Dictionary")
    Set masses = TableMasseLineique()

    For Each c In lignes
        cle = Champ(c, "DESCRIPTION") & "|" & Champ(c, "DN") & "|" & Champ(c, "SCH") & "|" _
            & Champ(c, "MATIERE") & "|" & Champ(c, "NASTM") & "|" & Champ(c, "LONGUEUR")

        qte = NumOrZero(Champ(c, "QTE"))
        If qte = 0 Then qte = 1

        longueur = NumOrZero(Champ(c, "LONGUEUR"))
        masseUnitaire = NumOrZero(Champ(c, "KG"))

        If masseUnitaire = 0 And longueur > 0 And InStr(1, LCase(Champ(c, "DESCRIPTION")), "tube") > 0 Then
            cleMasse = Champ(c, "DN") & "|" & Champ(c, "SCH")
            If masses.Exists(cleMasse) Then
                masseUnitaire = masses(cleMasse) * (longueur / 1000#)
            End If
        End If

        If Not groupes.Exists(cle) Then
            Set g = CreateObject("Scripting.Dictionary")
            g.Add "DESCRIPTION", Champ(c, "DESCRIPTION")
            g.Add "DN", Champ(c, "DN")
            g.Add "SCH", Champ(c, "SCH")
            g.Add "MATIERE", Champ(c, "MATIERE")
            g.Add "NASTM", Champ(c, "NASTM")
            g.Add "LONGUEUR", longueur
            g.Add "QTE", 0#
            g.Add "LONGUEUR_TOTALE", 0#
            g.Add "KG", 0#
            groupes.Add cle, g
        End If

        Set g = groupes(cle)
        g("QTE") = g("QTE") + qte
        g("LONGUEUR_TOTALE") = g("LONGUEUR_TOTALE") + longueur * qte
        g("KG") = g("KG") + masseUnitaire * qte
    Next c

    Set GrouperComposants = groupes
End Function

Public Function ChampEntete(entete As Object, nom As String) As String
    If entete.Exists(nom) Then
        ChampEntete = entete(nom)
    Else
        ChampEntete = ""
    End If
End Function

' Ecrit l'en-tete de ligne + le tableau de nomenclature/debit dans la
' feuille Excel ws (deja creee, vide). Reutilisee par modSTIA_BatchExtraction.
Public Sub EcrireEnteteEtBom(ws As Object, entete As Object, groupes As Object)
    Dim entetesCol As Variant
    Dim col As Integer
    Dim ligne As Long
    Dim item As Long
    Dim cle As Variant
    Dim g As Object
    Dim totQte As Double
    Dim totLong As Double
    Dim totKg As Double

    ws.Cells(1, 1).Value = "NOMENCLATURE / TABLE DE DEBIT - STIA BE"
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14

    ws.Cells(2, 1).Value = "N ligne :"
    ws.Cells(2, 2).Value = ChampEntete(entete, "NLIGNE")
    ws.Cells(2, 4).Value = "Classe :"
    ws.Cells(2, 5).Value = ChampEntete(entete, "CLASSE")
    ws.Cells(2, 7).Value = "Fluide :"
    ws.Cells(2, 8).Value = ChampEntete(entete, "FLUIDE")

    ws.Cells(3, 1).Value = "Matiere tube :"
    ws.Cells(3, 2).Value = ChampEntete(entete, "MATIERE")
    ws.Cells(3, 4).Value = "Schedule :"
    ws.Cells(3, 5).Value = ChampEntete(entete, "SCHEDULE")
    ws.Cells(3, 7).Value = "Norme :"
    ws.Cells(3, 8).Value = ChampEntete(entete, "NORME")

    ligne = 5
    entetesCol = Array("Item", "Qte", "Description", "DN", "SCH", "Matiere", "N ASTM", _
                        "Long. unit. (mm)", "Long. totale (mm)", "Masse (kg)")
    For col = 0 To UBound(entetesCol)
        ws.Cells(ligne, col + 1).Value = entetesCol(col)
        ws.Cells(ligne, col + 1).Font.Bold = True
    Next col

    item = 1
    For Each cle In groupes.Keys
        ligne = ligne + 1
        Set g = groupes(cle)

        ws.Cells(ligne, 1).Value = item
        ws.Cells(ligne, 2).Value = g("QTE")
        ws.Cells(ligne, 3).Value = g("DESCRIPTION")
        ws.Cells(ligne, 4).Value = g("DN")
        ws.Cells(ligne, 5).Value = g("SCH")
        ws.Cells(ligne, 6).Value = g("MATIERE")
        ws.Cells(ligne, 7).Value = g("NASTM")
        ws.Cells(ligne, 8).Value = g("LONGUEUR")
        ws.Cells(ligne, 9).Value = g("LONGUEUR_TOTALE")
        ws.Cells(ligne, 10).Value = g("KG")

        totQte = totQte + g("QTE")
        totLong = totLong + g("LONGUEUR_TOTALE")
        totKg = totKg + g("KG")
        item = item + 1
    Next cle

    ligne = ligne + 1
    ws.Cells(ligne, 1).Value = "TOTAL"
    ws.Cells(ligne, 2).Value = totQte
    ws.Cells(ligne, 9).Value = totLong
    ws.Cells(ligne, 10).Value = totKg
    ws.Range(ws.Cells(ligne, 1), ws.Cells(ligne, 10)).Font.Bold = True

    ws.Range(ws.Cells(6, 10), ws.Cells(ligne, 10)).NumberFormat = "0.00"
    ws.Columns("A:J").AutoFit
End Sub

' Macro a lancer depuis MicroStation : Macro > Visual Basic Editor > F5
' (avec le curseur dans cette Sub), ou keyin :
'   vba run modSTIA_Extraction.GenererNomenclatureFichierActif
Public Sub GenererNomenclatureFichierActif()
    Dim donnees As Object
    Dim groupes As Object
    Dim xlApp As Object
    Dim wb As Object
    Dim ws As Object

    Set donnees = ExtraireDonneesModeleActif()

    If donnees("Lignes").Count = 0 Then
        MsgBox "Aucun composant portant le Tag Set STIA_COMPOSANT trouve dans le fichier actif." _
            & vbCrLf & "Verifiez que les tags sont bien attaches (Element > Tags > Attach).", vbExclamation
        Exit Sub
    End If

    Set groupes = GrouperComposants(donnees("Lignes"))

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = True
    Set wb = xlApp.Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Name = "Nomenclature"

    EcrireEnteteEtBom ws, donnees("Entete"), groupes

    MsgBox donnees("Lignes").Count & " composant(s) tague(s) -> " & groupes.Count _
        & " ligne(s) de nomenclature generee(s).", vbInformation
End Sub
