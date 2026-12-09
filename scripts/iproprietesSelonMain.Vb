'==========================================================
' RÈGLE PROJET : ER26127EF
'
' Copie les propriétés de projet depuis :
' 00-Main.iam
'
' Certaines propriétés locales ne sont jamais écrasées :
'   - Status
'   - SHEET
'   - Part Number
'   - Title
'
' Le titre du document courant :
'   1. Conserver le titre existant
'   2. Sinon utiliser le Part Number
'   3. Sinon utiliser le nom du fichier
'==========================================================


'----------------------------------------------------------
' DOCUMENT COURANT
'----------------------------------------------------------

Dim currentDoc As Inventor.Document = ThisDoc.Document


'----------------------------------------------------------
' TROUVER 00-Main.iam
'
' On suppose que 00-Main.iam est dans le même dossier
' que le document courant.
'----------------------------------------------------------

Dim currentFolder As String =
    System.IO.Path.GetDirectoryName(currentDoc.FullFileName)

Dim mainAssemblyPath As String =
    System.IO.Path.Combine(currentFolder, "00-Main.iam")


If Not System.IO.File.Exists(mainAssemblyPath) Then

    MessageBox.Show(
        "Impossible de trouver le fichier :" & vbCrLf &
        mainAssemblyPath,
        "Propriétés du projet")

    Return

End If


'----------------------------------------------------------
' OUVRIR / RÉCUPÉRER L'ASSEMBLAGE PRINCIPAL
'----------------------------------------------------------

Dim mainDoc As Inventor.Document = Nothing
Dim wasAlreadyOpen As Boolean = False


'Vérifier s'il est déjà ouvert
For Each openDoc As Inventor.Document In ThisApplication.Documents

    If String.Equals(
        openDoc.FullFileName,
        mainAssemblyPath,
        StringComparison.OrdinalIgnoreCase) Then

        mainDoc = openDoc
        wasAlreadyOpen = True
        Exit For

    End If

Next


'Sinon l'ouvrir invisiblement
If mainDoc Is Nothing Then

    mainDoc = ThisApplication.Documents.Open(
        mainAssemblyPath,
        False)

End If


'----------------------------------------------------------
' PROPERTY SETS DE L'ASSEMBLAGE PRINCIPAL
'----------------------------------------------------------

Dim summaryProps As Inventor.PropertySet =
    mainDoc.PropertySets.Item(
        "Inventor Summary Information")

Dim documentSummaryProps As Inventor.PropertySet =
    mainDoc.PropertySets.Item(
        "Document Summary Information")

Dim designProps As Inventor.PropertySet =
    mainDoc.PropertySets.Item(
        "Design Tracking Properties")

Dim customProps As Inventor.PropertySet =
    mainDoc.PropertySets.Item(
        "Inventor User Defined Properties")


'----------------------------------------------------------
' VARIABLES PROVENANT DE 00-Main.iam
'----------------------------------------------------------

Dim projectName As String = ""
Dim costCode As String = ""
Dim companyName As String = ""
Dim authorName As String = ""
Dim designerName As String = ""
Dim vendorName As String = ""
Dim documentStatus As String = ""

Dim clientProjectNumber As String = ""
Dim clientName As String = ""
Dim sheetValue As String = ""


'----------------------------------------------------------
' LIRE LES PROPRIÉTÉS STANDARD
'----------------------------------------------------------

Try
    projectName =
        CStr(designProps.Item("Project").Value).Trim()
Catch
    projectName = ""
End Try


Try
    costCode =
        CStr(designProps.Item("Cost Center").Value).Trim()
Catch
    costCode = ""
End Try


Try
    designerName =
        CStr(designProps.Item("Designer").Value).Trim()
Catch
    designerName = ""
End Try


Try
    vendorName =
        CStr(designProps.Item("Vendor").Value).Trim()
Catch
    vendorName = ""
End Try


Try
    authorName =
        CStr(summaryProps.Item("Author").Value).Trim()
Catch
    authorName = ""
End Try


Try
    companyName =
        CStr(documentSummaryProps.Item("Company").Value).Trim()
Catch
    companyName = ""
End Try


Try
    documentStatus =
        CStr(designProps.Item("User Status").Value).Trim()
Catch
    documentStatus = ""
End Try


'----------------------------------------------------------
' LIRE LES PROPRIÉTÉS PERSONNALISÉES
'----------------------------------------------------------

Try
    clientProjectNumber =
        CStr(customProps.Item("No Projet Client").Value).Trim()
Catch
    clientProjectNumber = ""
End Try


Try
    clientName =
        CStr(customProps.Item("Client").Value).Trim()
Catch
    clientName = ""
End Try


Try
    sheetValue =
        CStr(customProps.Item("SHEET").Value).Trim()
Catch
    sheetValue = ""
End Try


'----------------------------------------------------------
' COPIER LES PROPRIÉTÉS DE PROJET
'
' Celles-ci sont toujours synchronisées avec 00-Main.iam
'----------------------------------------------------------

iProperties.Value("Project", "Project") =
    projectName

iProperties.Value("Project", "Cost Center") =
    costCode

iProperties.Value("Project", "Designer") =
    designerName

iProperties.Value("Project", "Vendor") =
    vendorName

iProperties.Value("Summary", "Author") =
    authorName

iProperties.Value("Summary", "Company") =
    companyName


'----------------------------------------------------------
' PROPRIÉTÉS PERSONNALISÉES DE PROJET
'
' Toujours synchronisées avec 00-Main.iam
'----------------------------------------------------------

iProperties.Value("Custom", "No Projet Client") =
    clientProjectNumber

iProperties.Value("Custom", "Client") =
    clientName


'----------------------------------------------------------
' STATUS
'
' Ne pas écraser une valeur déjà présente.
' Si vide, prendre la valeur de 00-Main.iam.
'----------------------------------------------------------

Dim currentStatus As String = ""

Try
    currentStatus =
        CStr(iProperties.Value(
            "Status",
            "Status")).Trim()
Catch
    currentStatus = ""
End Try


If currentStatus = "" Then

    If documentStatus <> "" Then

        iProperties.Value(
            "Status",
            "Status") = documentStatus

    End If

End If


'----------------------------------------------------------
' SHEET
'
' Ne pas écraser une valeur déjà présente.
' Si vide, prendre la valeur de 00-Main.iam.
'----------------------------------------------------------

Dim currentSheet As String = ""

Try
    currentSheet =
        CStr(iProperties.Value(
            "Custom",
            "SHEET")).Trim()
Catch
    currentSheet = ""
End Try


If currentSheet = "" Then

    If sheetValue <> "" Then

        iProperties.Value(
            "Custom",
            "SHEET") = sheetValue

    End If

End If


'----------------------------------------------------------
' PART NUMBER
'
' Le Part Number demeure propre au document courant.
' Cette règle ne l'écrase jamais.
'----------------------------------------------------------

Dim partNumber As String = ""

Try
    partNumber =
        CStr(iProperties.Value(
            "Project",
            "Part Number")).Trim()
Catch
    partNumber = ""
End Try


'----------------------------------------------------------
' TITLE
'
' Ne jamais écraser un titre existant.
'
' Si le titre est vide :
'   1. Utiliser le Part Number local
'   2. Sinon utiliser le nom du fichier
'----------------------------------------------------------

Dim currentTitle As String = ""
Dim newTitle As String = ""

Try
    currentTitle =
        CStr(iProperties.Value(
            "Summary",
            "Title")).Trim()
Catch
    currentTitle = ""
End Try


If currentTitle = "" Then

    If partNumber <> "" Then

        newTitle = partNumber

    Else

        newTitle =
            System.IO.Path.GetFileNameWithoutExtension(
                currentDoc.FullFileName)

    End If


    If newTitle <> "" Then

        iProperties.Value(
            "Summary",
            "Title") = newTitle

    End If

End If


'----------------------------------------------------------
' FERMER 00-Main.iam S'IL A ÉTÉ OUVERT PAR LA RÈGLE
'----------------------------------------------------------

If Not wasAlreadyOpen Then

    mainDoc.Close(True)

End If
