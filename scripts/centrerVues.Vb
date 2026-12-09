Sub Main()

    ' Vérifier que le document actif est un dessin
    If ThisDoc.Document.DocumentType <> _
        DocumentTypeEnum.kDrawingDocumentObject Then

        MessageBox.Show(
            "Cette règle doit être exécutée dans un dessin Inventor.",
            "Centrer les vues"
        )
        Exit Sub
    End If

    Dim doc As DrawingDocument = CType(ThisDoc.Document, DrawingDocument)
    Dim sheet As Sheet = doc.ActiveSheet
    Dim views As DrawingViews = sheet.DrawingViews

    If views.Count = 0 Then
        MessageBox.Show(
            "La feuille active ne contient aucune vue.",
            "Centrer les vues"
        )
        Exit Sub
    End If

    Dim tg As TransientGeometry = ThisApplication.TransientGeometry
    Dim uom As UnitsOfMeasure = doc.UnitsOfMeasure

    ' ----------------------------------------------------------
    ' CENTRE DE L'ENSEMBLE DES VUES
    ' ----------------------------------------------------------

    Dim viewsCenter As Point2d = GetViewsCenter(views)

    ' ----------------------------------------------------------
    ' DÉTERMINER LA HAUTEUR OCCUPÉE PAR LE CARTOUCHE
    ' ----------------------------------------------------------

    Dim bottomOffset As Double = 0

    If sheet.TitleBlock IsNot Nothing Then

        Dim titleBlockName As String =
            sheet.TitleBlock.Definition.Name.ToUpper()

        Select Case titleBlockName

            Case "Cartouche A", "Cartouche B"

                bottomOffset = uom.ConvertUnits(
                    1.583,
                    UnitsTypeEnum.kInchLengthUnits,
                    UnitsTypeEnum.kDatabaseLengthUnits
                )

        End Select

    End If

    ' ----------------------------------------------------------
    ' CENTRE DE LA ZONE UTILE DE LA FEUILLE
    '
    ' Le cartouche A/B occupe 1.583 po dans le bas.
    ' On centre donc les vues entre le dessus du cartouche
    ' et le haut de la feuille.
    ' ----------------------------------------------------------

    Dim sheetCenter As Point2d = tg.CreatePoint2d(
        sheet.Width / 2,
        (sheet.Height + bottomOffset) / 2
    )

    ' Déplacement nécessaire
    Dim moveVector As Vector2d =
        viewsCenter.VectorTo(sheetCenter)

    Dim transaction As Transaction = Nothing

    Try

        ThisApplication.ScreenUpdating = False

        transaction =
            ThisApplication.TransactionManager.StartTransaction(
                doc,
                "Centrer les vues"
            )

        MoveIndependentViews(
            views,
            moveVector.X,
            moveVector.Y
        )

        transaction.End()
        transaction = Nothing

        doc.Update()

    Catch ex As Exception

        If transaction IsNot Nothing Then
            transaction.Abort()
        End If

        MessageBox.Show(
            "Impossible de centrer les vues." & vbCrLf & vbCrLf &
            ex.Message,
            "Erreur"
        )

    Finally

        ThisApplication.ScreenUpdating = True

    End Try

End Sub


Function GetViewsCenter(views As DrawingViews) As Point2d

    Dim firstView As DrawingView = views.Item(1)

    Dim minimumX As Double = firstView.Left
    Dim maximumX As Double = firstView.Left + firstView.Width
    Dim minimumY As Double = firstView.Top - firstView.Height
    Dim maximumY As Double = firstView.Top

    For Each view As DrawingView In views

        minimumX = Math.Min(
            minimumX,
            View.Left
        )

        maximumX = Math.Max(
            maximumX,
            View.Left + View.Width
        )

        minimumY = Math.Min(
            minimumY,
            View.Top - View.Height
        )

        maximumY = Math.Max(
            maximumY,
            View.Top
        )

    Next

    Return ThisApplication.TransientGeometry.CreatePoint2d(
        (minimumX + maximumX) / 2,
        (minimumY + maximumY) / 2
    )

End Function


Sub MoveIndependentViews(
    views As DrawingViews,
    deltaX As Double,
    deltaY As Double
)

    Dim tg As TransientGeometry =
        ThisApplication.TransientGeometry

    For Each view As DrawingView In views

        ' Les vues projetées suivent leur vue parente.
        If View.ParentView Is Nothing Then

            Dim newPosition As Point2d =
                tg.CreatePoint2d(
                    View.Position.X + deltaX,
                    View.Position.Y + deltaY
                )

            View.Position = newPosition

        End If

    Next

End Sub
