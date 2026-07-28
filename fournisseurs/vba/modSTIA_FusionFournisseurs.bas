Attribute VB_Name = "modSTIA_FusionFournisseurs"
Option Explicit
Option Compare Text ' comparaisons de chaines insensibles a la casse (tri, dedoublonnage)

' ============================================================================
' modSTIA_FusionFournisseurs - BE STIA / Gabin LEBALLAIS
'
' Fusionne 3 classeurs fournisseurs/sous-traitants en UN annuaire consolide
' sans doublon :
'   - Listing_Fournisseur__Sous_traitant.xlsx  (feuille "Feuil2")
'   - Contacts_fournisseurs_Anthony.xlsx        (feuille "Feuil1")
'   - Fournisseurs_Fusion.xlsx                  (feuilles "Annuaire
'     Fournisseurs" et "Sous-traitants Derval")
'
' METHODE (identique a celle documentee dans la feuille "Verification
' croisee" du classeur Annuaire_Fournisseurs_STIA.xlsx livre avec cette
' macro) :
'   1. Chaque ligne source est rattachee a une fiche par nom d'entreprise
'      normalise (accents/casse/espaces ignores).
'   2. Deux fiches de noms differents sont fusionnees automatiquement si
'      elles partagent un email strictement identique.
'   3. La table ALIAS_CONFIRMES ci-dessous rattache les variantes de nom
'      confirmees lors de la revue initiale (meme domaine mail / meme
'      telephone / meme contact) mais qui n'ont pas d'email identique
'      permettant une fusion automatique.
'   4. Les cellules contenant un identifiant/mot de passe (ex "Mdp:",
'      "ID:") sont detectees et exclues plutot que diffusees.
'
' Cette macro reproduit le socle mecanique de la fusion livree. Elle NE
' recalcule PAS automatiquement de nouvelles correspondances "douteuses"
' (nom proche, domaine mail partage) : celles-ci doivent etre revues a la
' main puis ajoutees a ALIAS_CONFIRMES si confirmees (voir README.md).
'
' UTILISATION : voir README.md de ce dossier (fournisseurs/vba).
'
' Fichier volontairement en ASCII pur (pas d'accents) : evite les problemes
' d'encodage a l'import du .bas dans l'editeur VBA sur un poste different.
'
' FIABILITE : ecrit a partir de la documentation officielle de l'API VBA
' Excel (Workbooks.Open, Range, Scripting.Dictionary, VBScript.RegExp,
' Application.GetOpenFilename). Jamais execute faute d'Excel dans cet
' environnement de developpement -> a valider sur les 3 fichiers reels
' avant usage recurrent (tester d'abord "verifier le nombre de fiches
' obtenu" ci-dessous contre les ~167 fiches de la livraison initiale).
' ============================================================================

' ----------------------------------------------------------------------
' Alias confirmes lors de la revue croisee initiale (cle = nom normalise
' source, valeur = nom normalise cible). Voir la feuille "Verification
' croisee" d'Annuaire_Fournisseurs_STIA.xlsx pour la justification de
' chacun.
' ----------------------------------------------------------------------
Private Function AliasConfirmes() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add NormaliserNom("DOLOGRAPHIC"), NormaliserNom("HD SIGNALETIQUE")
    d.Add NormaliserNom("FRANS BOHNOMME"), NormaliserNom("CHAUSSON")
    d.Add NormaliserNom("SONAFI"), NormaliserNom("TRANSFLEX")
    d.Add NormaliserNom("MICHAUD CHAILLY"), NormaliserNom("MICHAUD & CHAILLY")
    d.Add NormaliserNom("NEWLOK"), NormaliserNom("NEW LOC NORD SUR ERDRE")
    d.Add NormaliserNom("TEKNI LEV"), NormaliserNom("TECKNI LEV")
    Set AliasConfirmes = d
End Function

' Mots-cles secteur -> libelle (sous-ensemble du dictionnaire complet
' utilise pour la livraison initiale ; completer ici si de nouveaux
' produits/secteurs apparaissent dans de futurs exports).
Private Function MotsClesSecteur() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "robinetterie", "Robinetterie / Vannes" : d.Add "vanne", "Robinetterie / Vannes"
    d.Add "flexible", "Raccords / Flexibles" : d.Add "raccord", "Raccords / Flexibles"
    d.Add "calorifuge", "Calorifuge / Isolation" : d.Add "isolation", "Calorifuge / Isolation"
    d.Add "peinture", "Traitement de surface" : d.Add "galvanis", "Traitement de surface"
    d.Add "zingu", "Traitement de surface" : d.Add "degraissage", "Traitement de surface"
    d.Add "air comprime", "Air comprime / Pneumatique" : d.Add "pneumatique", "Air comprime / Pneumatique"
    d.Add "nacelle", "Levage, engins de location" : d.Add "grutage", "Levage, engins de location"
    d.Add "transport", "Transport / Logistique" : d.Add "affretement", "Transport / Logistique"
    d.Add "pompe", "Pompes" : d.Add "laser", "Decoupe laser"
    d.Add "pliage", "Chaudronnerie / Serrurerie" : d.Add "usinage", "Usinage"
    d.Add "cintrage", "Cintrage / Faconnage tube" : d.Add "emboutissage", "Emboutissage"
    d.Add "soudure", "Metaux d'apport de soudage" : d.Add "soudage", "Metaux d'apport de soudage"
    d.Add "chaudronnerie", "Chaudronnerie / Serrurerie" : d.Add "metallerie", "Chaudronnerie / Serrurerie"
    d.Add "tuyauterie", "Tuyauterie industrielle" : d.Add "instrumentation", "Instrumentation / Regulation"
    d.Add "joint", "Joints d'etancheite" : d.Add "cable", "Accessoires de levage"
    d.Add "electricite", "Elec / Automatisme" : d.Add "automatisme", "Elec / Automatisme"
    d.Add "outillage", "Outillage industriel" : d.Add "supportage", "Supportage tuyauterie"
    d.Add "topograph", "Geometre / Topographe" : d.Add "emballage", "Emballage"
    d.Add "boulonnerie", "Visserie / Accastillage" : d.Add "visserie", "Visserie / Accastillage"
    d.Add "inox", "Acier - Alu - Inox" : d.Add "acier", "Acier - Alu - Inox"
    d.Add "tube", "Acier - Alu - Inox" : d.Add "plastique", "Matiere plastique"
    d.Add "quincaillerie", "Quincaillerie" : d.Add "vapeur", "Robinetterie / Vannes"
    Set MotsClesSecteur = d
End Function

' ----------------------------------------------------------------------
' Utilitaires texte
' ----------------------------------------------------------------------

Private Function SupprimerAccents(ByVal s As String) As String
    Const A As String = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ"
    Const AVEC As String = "àâäáãåèéêëìîïíòôöóõùûüúñçÀÂÄÁÃÅÈÉÊËÌÎÏÍÒÔÖÓÕÙÛÜÚÑÇ"
    Const SANS As String = "aaaaaaeeeeiiiiooooouuuuncAAAAAAEEEEIIIIOOOOOUUUUNC"
    Dim i As Long, p As Long
    Dim result As String
    result = s
    For i = 1 To Len(AVEC)
        result = Replace(result, Mid(AVEC, i, 1), Mid(SANS, i, 1))
    Next i
    SupprimerAccents = result
End Function

Private Function NormaliserNom(ByVal s As String) As String
    Dim re As Object
    Dim result As String
    result = UCase(SupprimerAccents(Trim(s)))
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "[^A-Z0-9&]+"
    result = re.Replace(result, " ")
    re.Pattern = "\s+"
    result = Trim(re.Replace(result, " "))
    NormaliserNom = result
End Function

Private Function EstDonneeSensible(ByVal s As String) As Boolean
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "\bmdp\b|mot de passe|password|^id\s*:"
    EstDonneeSensible = re.Test(s)
End Function

' Extrait toutes les adresses email d'un texte (gere aussi "Nom <email>").
Private Function ExtraireEmails(ByVal s As String) As Collection
    Dim result As New Collection
    Dim re As Object, mc As Object, m As Object
    Dim e As String
    If Len(Trim(s)) = 0 Then
        Set ExtraireEmails = result
        Exit Function
    End If
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = True
    re.Pattern = "[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}"
    Set mc = re.Execute(s)
    For Each m In mc
        e = LCase(Trim(m.Value))
        If Not DansCollection(result, e) Then result.Add e
    Next m
    Set ExtraireEmails = result
End Function

' Extrait les numeros de telephone (regroupes en "tokens" numeriques,
' normalises sur les 9 derniers chiffres + "0" en tete).
Private Function ExtraireTelephones(ByVal s As String) As Collection
    Dim result As New Collection
    Dim re As Object, mc As Object, m As Object
    Dim digits As String, tok As String, i As Long, ch As String
    If Len(Trim(s)) = 0 Then
        Set ExtraireTelephones = result
        Exit Function
    End If
    tok = Replace(s, "(0)", " ")
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "\+?\d[\d\s.\-]{6,}\d"
    Set mc = re.Execute(tok)
    For Each m In mc
        digits = SeulementChiffres(m.Value)
        AjouterTelephoneNormalise result, digits
    Next m
    If result.Count = 0 Then
        digits = SeulementChiffres(tok)
        AjouterTelephoneNormalise result, digits
    End If
    Set ExtraireTelephones = result
End Function

Private Sub AjouterTelephoneNormalise(result As Collection, digits As String)
    Dim norm As String
    If Len(digits) >= 9 And Len(digits) <= 14 Then
        norm = "0" & Right(digits, 9)
        If Not DansCollection(result, norm) Then result.Add norm
    End If
End Sub

Private Function SeulementChiffres(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then out = out & ch
    Next i
    SeulementChiffres = out
End Function

Private Function FormatTelephone(ByVal digits As String) As String
    If Len(digits) <> 10 Then
        FormatTelephone = digits
        Exit Function
    End If
    FormatTelephone = Mid(digits, 1, 2) & " " & Mid(digits, 3, 2) & " " & Mid(digits, 5, 2) & _
        " " & Mid(digits, 7, 2) & " " & Mid(digits, 9, 2)
End Function

Private Function DansCollection(col As Collection, val As String) As Boolean
    Dim item As Variant
    For Each item In col
        If item = val Then
            DansCollection = True
            Exit Function
        End If
    Next item
    DansCollection = False
End Function

Private Function CollectionVersTexte(col As Collection, sep As String) As String
    Dim item As Variant, out As String
    For Each item In col
        If out = "" Then
            out = CStr(item)
        Else
            out = out & sep & CStr(item)
        End If
    Next item
    CollectionVersTexte = out
End Function

' ----------------------------------------------------------------------
' Fiche fournisseur (Dictionary "libre", meme esprit que les Dictionary
' de composants dans modSTIA_Extraction.bas)
' ----------------------------------------------------------------------

Private Function NouvelleFiche(nom As String) As Object
    Dim f As Object
    Set f = CreateObject("Scripting.Dictionary")
    f.Add "Entreprise", nom
    f.Add "Contacts", New Collection
    f.Add "Emails", New Collection
    f.Add "Telephones", New Collection
    f.Add "Secteurs", New Collection
    f.Add "Specificite", New Collection
    f.Add "Sources", New Collection
    Set NouvelleFiche = f
End Function

Private Sub FusionnerLigneDansFiche(f As Object, contact As String, email As String, _
        tel As String, secteur As String, produit As String, source As String)
    Dim e As Variant, t As Variant
    If EstDonneeSensible(contact) Or EstDonneeSensible(email) Or EstDonneeSensible(tel) Then
        Exit Sub ' identifiant/mot de passe : on ignore la ligne
    End If
    If Len(Trim(contact)) > 0 And InStr(contact, "@") = 0 Then
        If Not DansCollection(f("Contacts"), contact) Then f("Contacts").Add contact
    End If
    For Each e In ExtraireEmails(email)
        If Not DansCollection(f("Emails"), e) Then f("Emails").Add e
    Next e
    For Each t In ExtraireTelephones(tel)
        If Not DansCollection(f("Telephones"), t) Then f("Telephones").Add t
    Next t
    If Len(Trim(secteur)) > 0 And Not DansCollection(f("Secteurs"), secteur) Then
        f("Secteurs").Add secteur
    End If
    If Len(Trim(produit)) > 0 And Not DansCollection(f("Specificite"), produit) Then
        f("Specificite").Add produit
    End If
    If Not DansCollection(f("Sources"), source) Then f("Sources").Add source
End Sub

Private Sub ClasserSecteurParMotsCles(f As Object, texte As String)
    Dim mots As Object, cle As Variant
    Dim blob As String
    Set mots = MotsClesSecteur()
    blob = LCase(SupprimerAccents(texte))
    For Each cle In mots.Keys
        If InStr(blob, cle) > 0 Then
            If Not DansCollection(f("Secteurs"), mots(cle)) Then f("Secteurs").Add mots(cle)
        End If
    Next cle
End Sub

' ----------------------------------------------------------------------
' Regroupement (equivalent du union-find Python : cle = nom normalise,
' fusion supplementaire si un email est deja rattache a une autre fiche)
' ----------------------------------------------------------------------

Private Sub AjouterOuFusionner(groupes As Object, emailIndex As Object, nomBrut As String, _
        contact As String, email As String, tel As String, secteur As String, _
        produit As String, source As String)
    Dim alias_ As Object
    Dim cle As String
    Dim f As Object
    Dim emails As Collection, e As Variant

    If Len(Trim(nomBrut)) = 0 Then Exit Sub

    Set alias_ = AliasConfirmes()
    cle = NormaliserNom(nomBrut)
    If alias_.Exists(cle) Then cle = alias_(cle)

    ' Fusion par email deja connu (equivalent de l'union-find email)
    If Not EstDonneeSensible(email) Then
        Set emails = ExtraireEmails(email)
        For Each e In emails
            If emailIndex.Exists(CStr(e)) Then
                cle = emailIndex(CStr(e))
                Exit For
            End If
        Next e
    End If

    If Not groupes.Exists(cle) Then
        groupes.Add cle, NouvelleFiche(nomBrut)
    End If
    Set f = groupes(cle)

    FusionnerLigneDansFiche f, contact, email, tel, secteur, produit, source
    ClasserSecteurParMotsCles f, secteur & " " & produit & " " & nomBrut

    For Each e In ExtraireEmails(email)
        If Not emailIndex.Exists(CStr(e)) Then emailIndex.Add CStr(e), cle
    Next e
End Sub

' ----------------------------------------------------------------------
' Lecture des fichiers sources
' ----------------------------------------------------------------------

' Listing_Fournisseur__Sous_traitant.xlsx / Feuil2 : une ligne = un
' fournisseur (colonnes B..H : Specialite, Fournisseur, Prestation,
' Email, Contact, Telephone, Descriptions).
Private Sub LireListingFournisseur(ws As Object, groupes As Object, emailIndex As Object)
    Dim r As Long, last As Long
    last = ws.Cells(ws.Rows.Count, 3).End(-4162).row ' xlUp
    For r = 3 To last
        If Len(Trim(ws.Cells(r, 3).Value & "")) > 0 Then
            AjouterOuFusionner groupes, emailIndex, CStr(ws.Cells(r, 3).Value), _
                CStr(ws.Cells(r, 6).Value & ""), CStr(ws.Cells(r, 5).Value & ""), _
                CStr(ws.Cells(r, 7).Value & ""), CStr(ws.Cells(r, 2).Value & ""), _
                CStr(ws.Cells(r, 4).Value & "") & " " & CStr(ws.Cells(r, 8).Value & ""), _
                "Listing_Fournisseur"
        End If
    Next r
End Sub

' Contacts_fournisseurs_Anthony.xlsx / Feuil1 : blocs multi-lignes,
' colonne A = entreprise (uniquement sur la 1ere ligne du bloc), C/E/G/I
' = Contact/Mail/Tel/Produits sur chaque ligne utile.
Private Sub LireContactsAnthony(ws As Object, groupes As Object, emailIndex As Object)
    Dim r As Long, last As Long
    Dim entrepriseCourante As String
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).row
    entrepriseCourante = ""
    For r = 7 To last
        If Len(Trim(ws.Cells(r, 1).Value & "")) > 0 Then
            entrepriseCourante = CStr(ws.Cells(r, 1).Value)
        End If
        If Len(entrepriseCourante) > 0 Then
            If Len(Trim(ws.Cells(r, 3).Value & "")) > 0 Or Len(Trim(ws.Cells(r, 5).Value & "")) > 0 _
                    Or Len(Trim(ws.Cells(r, 7).Value & "")) > 0 Or Len(Trim(ws.Cells(r, 9).Value & "")) > 0 Then
                AjouterOuFusionner groupes, emailIndex, entrepriseCourante, _
                    CStr(ws.Cells(r, 3).Value & ""), CStr(ws.Cells(r, 5).Value & ""), _
                    CStr(ws.Cells(r, 7).Value & ""), "", CStr(ws.Cells(r, 9).Value & ""), _
                    "Contacts_Anthony"
            End If
        End If
    Next r
End Sub

' Fournisseurs_Fusion.xlsx / "Sous-traitants Derval" : matrice de procedes,
' pas de contact/email/tel -> secteur + specificite uniquement.
Private Sub LireSousTraitantsDerval(ws As Object, groupes As Object, emailIndex As Object)
    Dim r As Long, last As Long
    Dim procedes As String
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).row
    For r = 5 To last
        If IsNumeric(ws.Cells(r, 1).Value) Then
            procedes = ""
            If ws.Cells(r, 6).Value = "X" Then procedes = procedes & "Decoupe laser; "
            If ws.Cells(r, 7).Value = "X" Then procedes = procedes & "Pliage; "
            If ws.Cells(r, 8).Value = "X" Then procedes = procedes & "Usinage; "
            If ws.Cells(r, 9).Value = "X" Then procedes = procedes & "Cintrage; "
            If ws.Cells(r, 10).Value = "X" Then procedes = procedes & "Emboutissage; "
            procedes = procedes & CStr(ws.Cells(r, 11).Value & "")
            AjouterOuFusionner groupes, emailIndex, CStr(ws.Cells(r, 2).Value), _
                "", "", "", "Sous-traitance industrielle (metallerie/soudure)", _
                procedes & " | " & CStr(ws.Cells(r, 3).Value & "") & " (" & _
                CStr(ws.Cells(r, 4).Value & "") & ") - " & CStr(ws.Cells(r, 5).Value & ""), _
                "Fusion_SousTraitantsDerval"
        End If
    Next r
End Sub

' ----------------------------------------------------------------------
' Ecriture du classeur resultat
' ----------------------------------------------------------------------

Private Sub StyleEntete(rng As Object)
    With rng
        .Interior.Color = RGB(31, 78, 121) ' FF1F4E79
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Name = "Arial"
        .HorizontalAlignment = -4108 ' xlCenter
        .VerticalAlignment = -4108
        .WrapText = True
    End With
End Sub

Private Sub EcrireAnnuaire(wsOut As Object, groupes As Object)
    Dim cle As Variant, f As Object, r As Long
    Dim noms() As String, i As Long, j As Long, tmp As String

    wsOut.Cells(1, 1).Value = "ANNUAIRE FOURNISSEURS - genere par modSTIA_FusionFournisseurs"
    wsOut.Cells(1, 1).Font.Bold = True
    wsOut.Cells(1, 1).Font.Size = 13
    wsOut.Cells(1, 1).Font.Name = "Arial"
    wsOut.Cells(1, 1).Interior.Color = RGB(31, 78, 121)
    wsOut.Cells(1, 1).Font.Color = RGB(255, 255, 255)
    wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(1, 7)).Merge

    wsOut.Cells(2, 1).Value = "Genere le " & Format(Now, "dd/mm/yyyy") & " - " & groupes.Count & " fiches"
    wsOut.Cells(2, 1).Font.Name = "Arial"
    wsOut.Cells(2, 1).Font.Italic = True

    Dim headers As Variant
    headers = Array("Entreprise", "Contact(s)", "Email(s)", "Telephone(s)", _
                     "Secteur d'activite", "Specificite / Competences", "Sources")
    For j = 0 To UBound(headers)
        wsOut.Cells(4, j + 1).Value = headers(j)
    Next j
    StyleEntete wsOut.Range(wsOut.Cells(4, 1), wsOut.Cells(4, UBound(headers) + 1))

    ' tri alphabetique simple des cles (nombre de fiches reste gerable,
    ' pas besoin d'un tri optimise)
    ReDim noms(groupes.Count - 1)
    i = 0
    For Each cle In groupes.Keys
        noms(i) = cle
        i = i + 1
    Next cle
    For i = LBound(noms) To UBound(noms) - 1
        For j = i + 1 To UBound(noms)
            If groupes(noms(j))("Entreprise") < groupes(noms(i))("Entreprise") Then
                tmp = noms(i) : noms(i) = noms(j) : noms(j) = tmp
            End If
        Next j
    Next i

    r = 5
    Dim telsTxt As String, t As Variant
    For i = LBound(noms) To UBound(noms)
        Set f = groupes(noms(i))
        telsTxt = ""
        For Each t In f("Telephones")
            If telsTxt <> "" Then telsTxt = telsTxt & Chr(10)
            telsTxt = telsTxt & FormatTelephone(CStr(t))
        Next t
        wsOut.Cells(r, 1).Value = f("Entreprise")
        wsOut.Cells(r, 2).Value = CollectionVersTexte(f("Contacts"), Chr(10))
        wsOut.Cells(r, 3).Value = CollectionVersTexte(f("Emails"), Chr(10))
        wsOut.Cells(r, 4).Value = telsTxt
        wsOut.Cells(r, 5).Value = CollectionVersTexte(f("Secteurs"), Chr(10))
        wsOut.Cells(r, 6).Value = CollectionVersTexte(f("Specificite"), Chr(10))
        wsOut.Cells(r, 7).Value = CollectionVersTexte(f("Sources"), Chr(10))
        wsOut.Range(wsOut.Cells(r, 1), wsOut.Cells(r, 7)).WrapText = True
        wsOut.Range(wsOut.Cells(r, 1), wsOut.Cells(r, 7)).VerticalAlignment = -4160 ' xlTop
        wsOut.Range(wsOut.Cells(r, 1), wsOut.Cells(r, 7)).Font.Name = "Arial"
        wsOut.Range(wsOut.Cells(r, 1), wsOut.Cells(r, 7)).Font.Size = 10
        r = r + 1
    Next i

    wsOut.Columns("A").ColumnWidth = 26
    wsOut.Columns("B").ColumnWidth = 24
    wsOut.Columns("C").ColumnWidth = 30
    wsOut.Columns("D").ColumnWidth = 18
    wsOut.Columns("E").ColumnWidth = 24
    wsOut.Columns("F").ColumnWidth = 45
    wsOut.Columns("G").ColumnWidth = 26
    wsOut.Rows("5:" & r - 1).AutoFit
    wsOut.Range("A5").Select
    wsOut.Application.ActiveWindow.FreezePanes = True
    wsOut.Range(wsOut.Cells(4, 1), wsOut.Cells(r - 1, 7)).AutoFilter
End Sub

' ----------------------------------------------------------------------
' Macro a lancer depuis Excel : Developpeur > Visual Basic > F5 (curseur
' dans cette Sub), ou Alt+F8 > FusionnerFournisseurs > Executer.
' ----------------------------------------------------------------------
Public Sub FusionnerFournisseurs()
    Dim xlApp As Object
    Dim wbListing As Object, wbContacts As Object, wbFusion As Object, wbOut As Object
    Dim cheminListing As Variant, cheminContacts As Variant, cheminFusion As Variant
    Dim groupes As Object, emailIndex As Object

    On Error GoTo Erreur

    cheminListing = Application.GetOpenFilename( _
        "Fichiers Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm", , "1/3 - Choisir Listing_Fournisseur__Sous_traitant.xlsx")
    If cheminListing = False Then Exit Sub
    cheminContacts = Application.GetOpenFilename( _
        "Fichiers Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm", , "2/3 - Choisir Contacts_fournisseurs_Anthony.xlsx")
    If cheminContacts = False Then Exit Sub
    cheminFusion = Application.GetOpenFilename( _
        "Fichiers Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm", , "3/3 - Choisir Fournisseurs_Fusion.xlsx")
    If cheminFusion = False Then Exit Sub

    Application.ScreenUpdating = False
    Set groupes = CreateObject("Scripting.Dictionary")
    Set emailIndex = CreateObject("Scripting.Dictionary")

    Set wbListing = Workbooks.Open(cheminListing, ReadOnly:=True)
    LireListingFournisseur wbListing.Sheets("Feuil2"), groupes, emailIndex
    wbListing.Close SaveChanges:=False

    Set wbContacts = Workbooks.Open(cheminContacts, ReadOnly:=True)
    LireContactsAnthony wbContacts.Sheets("Feuil1"), groupes, emailIndex
    wbContacts.Close SaveChanges:=False

    Set wbFusion = Workbooks.Open(cheminFusion, ReadOnly:=True)
    LireSousTraitantsDerval wbFusion.Sheets("Sous-traitants Derval"), groupes, emailIndex
    wbFusion.Close SaveChanges:=False

    Set wbOut = Workbooks.Add
    EcrireAnnuaire wbOut.Sheets(1), groupes
    wbOut.Sheets(1).Name = "Annuaire Fournisseurs"

    Application.ScreenUpdating = True
    MsgBox groupes.Count & " fiches fournisseur generees (sans doublon)." & vbCrLf & _
        "Comparer ce total aux ~167 fiches de la livraison initiale : un ecart important" & vbCrLf & _
        "signale probablement une nouvelle variante de nom a ajouter a ALIAS_CONFIRMES.", vbInformation
    Exit Sub

Erreur:
    Application.ScreenUpdating = True
    MsgBox "Erreur pendant la fusion : " & Err.Description & vbCrLf & _
        "Verifiez que les 3 fichiers choisis ont bien les onglets attendus " & _
        "(Feuil2, Feuil1, 'Sous-traitants Derval').", vbCritical
End Sub
