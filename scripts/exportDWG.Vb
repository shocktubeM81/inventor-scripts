Sub Main()

    '==========================================================
    ' EXPORT DWG + PDF - UNE FEUILLE PAR FICHIER
    '
    ' Format :
    ' <COST CODE>-<TYPE>-<No feuille>_R<revision>
    '
    ' Exemple :
    ' ER26127EF-E-300_RA.dwg
    ' ER26127EF-E-300_RA.pdf
    '
    ' Valeurs par défaut :
    '   COST CODE = ER26000
    '   TYPE      = E
    '   REVISION  = A
    '
    ' La révision est propre à chaque feuille.
    '==========================================================


    '----------------------------------------------------------
    ' VÉRIFIER LE TYPE DE DOCUMENT
    '----------------------------------------------------------

    If ThisDoc.Document.DocumentType <> _
        DocumentTypeEnum.kDrawingDocumentObject Then

        MessageBox.Show(
            "Cette règle doit être exécutée depuis un dessin Inventor.",
            "Export DWG + PDF"
        )

        Exit Sub

    End If


    Dim doc As DrawingDocument =
        CType(ThisDoc.Document, DrawingDocument)


    '----------------------------------------------------------
    ' VÉRIFIER QUE LE DESSIN EST ENREGISTRÉ
    '----------------------------------------------------------

    If String.IsNullOrWhiteSpace(doc.FullFileName) Then

        MessageBox.Show(
            "Le dessin doit être enregistré avant l'export.",
            "Export DWG + PDF"
        )

        Exit Sub

    End If


    '----------------------------------------------------------
    ' DOSSIER DE SORTIE
    '----------------------------------------------------------

    Dim outputFolder As String =
        System.IO.Path.GetDirectoryName(doc.FullFileName)


    '----------------------------------------------------------
    ' PROPRIÉTÉS PERSONNALISÉES
    '----------------------------------------------------------

    Dim costCode As String =
        GetOrCreateCustomProperty(
            doc,
            "COST CODE",
            "ER26000"
        )

    Dim drawingType As String =
        GetOrCreateCustomProperty(
            doc,
            "TYPE",
            "E"
        )


    costCode = CleanFileName(costCode)
    drawingType = CleanFileName(drawingType)


    '----------------------------------------------------------
    ' TRADUCTEUR DWG
    '----------------------------------------------------------

    Dim dwgAddIn As TranslatorAddIn =
        CType(
            ThisApplication.ApplicationAddIns.ItemById(
                "{C24E3AC2-122E-11D5-8E91-0010B541CD80}"
            ),
            TranslatorAddIn
        )


    If dwgAddIn Is Nothing Then

        MessageBox.Show(
            "Le traducteur DWG est introuvable.",
            "Export DWG + PDF"
        )

        Exit Sub

    End If


    If Not dwgAddIn.Activated Then
        dwgAddIn.Activate()
    End If


    '----------------------------------------------------------
    ' TRADUCTEUR PDF
    '----------------------------------------------------------

    Dim pdfAddIn As TranslatorAddIn =
        CType(
            ThisApplication.ApplicationAddIns.ItemById(
                "{0AC6FD96-2F4D-42CE-8BE0-8AEA580399E4}"
            ),
            TranslatorAddIn
        )


    If pdfAddIn Is Nothing Then

        MessageBox.Show(
            "Le traducteur PDF est introuvable.",
            "Export DWG + PDF"
        )

        Exit Sub

    End If


    If Not pdfAddIn.Activated Then
        pdfAddIn.Activate()
    End If


    '----------------------------------------------------------
    ' CONTEXTE D'EXPORT
    '----------------------------------------------------------

    Dim context As TranslationContext =
        ThisApplication.TransientObjects.CreateTranslationContext()

    context.Type =
        IOMechanismEnum.kFileBrowseIOMechanism


    '----------------------------------------------------------
    ' OBJETS DWG
    '----------------------------------------------------------

    Dim dwgOptions As NameValueMap =
        ThisApplication.TransientObjects.CreateNameValueMap()

    Dim dwgDataMedium As DataMedium =
        ThisApplication.TransientObjects.CreateDataMedium()


    '----------------------------------------------------------
    ' OBJETS PDF
    '----------------------------------------------------------

    Dim pdfOptions As NameValueMap =
        ThisApplication.TransientObjects.CreateNameValueMap()

    Dim pdfDataMedium As DataMedium =
        ThisApplication.TransientObjects.CreateDataMedium()


    '----------------------------------------------------------
    ' CONSERVER LA FEUILLE ACTIVE
    '----------------------------------------------------------

    Dim originalSheet As Sheet =
        doc.ActiveSheet


    '----------------------------------------------------------
    ' COMPTEURS
    '----------------------------------------------------------

    Dim dwgExportedCount As Integer = 0
    Dim pdfExportedCount As Integer = 0

    Dim sheetIndex As Integer = 0


    '==========================================================
    ' EXPORTER CHAQUE FEUILLE
    '==========================================================

    For Each sheet As Sheet In doc.Sheets

        sheetIndex += 1


        '------------------------------------------------------
        ' ACTIVER LA FEUILLE
        '------------------------------------------------------

        Sheet.Activate()


        '------------------------------------------------------
        ' NOM / NUMÉRO DE FEUILLE
        '
        ' Ex. :
        ' 300:4 -> 300
        '------------------------------------------------------

        Dim sheetNumber As String =
            GetSheetName(Sheet)

        sheetNumber =
            CleanFileName(sheetNumber)


        '------------------------------------------------------
        ' RÉVISION PROPRE À LA FEUILLE
        '
        ' A si vide
        '------------------------------------------------------

        Dim revision As String = ""

        Try
            revision = Sheet.Revision.Trim()
        Catch
            revision = ""
        End Try


        If String.IsNullOrWhiteSpace(revision) Then

            revision = "A"

            ' Inscrire également A dans la feuille
            Try
                Sheet.Revision = revision
            Catch
                ' Ne pas interrompre l'export
            End Try

        End If


        revision =
            CleanFileName(revision)


        '------------------------------------------------------
        ' NOM DE BASE
        '
        ' Exemple :
        ' ER26127EF-E-300_RA
        '------------------------------------------------------

        Dim baseFileName As String =
            costCode & "-" &
            drawingType & "-" &
            sheetNumber &
            "_R" & revision


        '======================================================
        ' EXPORT DWG
        '======================================================

        Dim dwgFileName As String =
            baseFileName & ".dwg"

        Dim dwgOutputPath As String =
            System.IO.Path.Combine(
                outputFolder,
                dwgFileName
            )


        dwgOptions.Clear()


        If dwgAddIn.HasSaveCopyAsOptions(
            doc,
            context,
            dwgOptions
        ) Then

            ' Conserver les options DWG
            ' retournées par Inventor.

        End If


        dwgDataMedium.FileName =
            dwgOutputPath


        Try

            dwgAddIn.SaveCopyAs(
                doc,
                context,
                dwgOptions,
                dwgDataMedium
            )

            dwgExportedCount += 1


        Catch ex As Exception

            MessageBox.Show(
                "Erreur lors de l'exportation DWG de la feuille : " &
                sheetNumber &
                vbCrLf & vbCrLf &
                ex.Message,
                "Export DWG"
            )

        End Try


        '======================================================
        ' EXPORT PDF
        '======================================================

        Dim pdfFileName As String =
            baseFileName & ".pdf"

        Dim pdfOutputPath As String =
            System.IO.Path.Combine(
                outputFolder,
                pdfFileName
            )


        pdfOptions.Clear()


        If pdfAddIn.HasSaveCopyAsOptions(
            doc,
            context,
            pdfOptions
        ) Then

            '--------------------------------------------------
            ' QUALITÉ PDF
            '--------------------------------------------------

            pdfOptions.Value("All_Color_AS_Black") = 0

            pdfOptions.Value("Remove_Line_Weights") = 0

            pdfOptions.Value("Vector_Resolution") = 400


            '--------------------------------------------------
            ' EXPORTER UNIQUEMENT CETTE FEUILLE
            '--------------------------------------------------

            pdfOptions.Value("Sheet_Range") =
                Inventor.PrintRangeEnum.kPrintSheetRange

            pdfOptions.Value("Custom_Begin_Sheet") =
                sheetIndex

            pdfOptions.Value("Custom_End_Sheet") =
                sheetIndex

        End If


        pdfDataMedium.FileName =
            pdfOutputPath


        Try

            pdfAddIn.SaveCopyAs(
                doc,
                context,
                pdfOptions,
                pdfDataMedium
            )

            pdfExportedCount += 1


        Catch ex As Exception

            MessageBox.Show(
                "Erreur lors de l'exportation PDF de la feuille : " &
                sheetNumber &
                vbCrLf & vbCrLf &
                ex.Message,
                "Export PDF"
            )

        End Try


    Next


    '----------------------------------------------------------
    ' RESTAURER LA FEUILLE INITIALE
    '----------------------------------------------------------

    If originalSheet IsNot Nothing Then
        originalSheet.Activate()
    End If


    '----------------------------------------------------------
    ' MESSAGE FINAL
    '----------------------------------------------------------

    MessageBox.Show(
        "Export terminé." &
        vbCrLf & vbCrLf &
        "DWG : " &
        dwgExportedCount.ToString() &
        vbCrLf &
        "PDF : " &
        pdfExportedCount.ToString() &
        vbCrLf & vbCrLf &
        outputFolder,
        "Export DWG + PDF"
    )

End Sub



'==============================================================
' OBTENIR OU CRÉER UNE PROPRIÉTÉ PERSONNALISÉE
'
' Si la propriété :
'   - n'existe pas -> elle est créée
'   - est vide     -> valeur par défaut
'==============================================================

Function GetOrCreateCustomProperty(
    doc As Inventor.Document,
    propertyName As String,
    defaultValue As String
) As String


    Dim customSet As PropertySet =
        doc.PropertySets.Item(
            "Inventor User Defined Properties"
        )


    Dim prop As Inventor.Property = Nothing


    Try

        prop =
            customSet.Item(propertyName)

    Catch

        prop = Nothing

    End Try


    '----------------------------------------------------------
    ' CRÉER SI ABSENTE
    '----------------------------------------------------------

    If prop Is Nothing Then

        prop =
            customSet.Add(
                defaultValue,
                propertyName
            )

        Return defaultValue

    End If


    '----------------------------------------------------------
    ' LIRE LA VALEUR
    '----------------------------------------------------------

    Dim value As String = ""


    Try

        value =
            CStr(prop.Value).Trim()

    Catch

        value = ""

    End Try


    '----------------------------------------------------------
    ' VALEUR PAR DÉFAUT SI VIDE
    '----------------------------------------------------------

    If String.IsNullOrWhiteSpace(value) Then

        prop.Value =
            defaultValue

        value =
            defaultValue

    End If


    Return value

End Function



'==============================================================
' OBTENIR LE NOM DE FEUILLE
'
' Inventor peut retourner :
'
'   300:4
'
' On conserve seulement :
'
'   300
'==============================================================

Function GetSheetName(
    sheet As Inventor.Sheet
) As String


    Dim value As String =
        sheet.Name.Trim()


    If value.Contains(":") Then

        value =
            value.Substring(
                0,
                value.LastIndexOf(":")
            )

    End If


    Return value.Trim()

End Function



'==============================================================
' NETTOYER UN NOM DE FICHIER WINDOWS
'==============================================================

Function CleanFileName(
    value As String
) As String


    Dim result As String =
        value.Trim()


    For Each c As Char In _
        System.IO.Path.GetInvalidFileNameChars()

        result =
            result.Replace(c, "_"c)

    Next


    Return result

End Function
