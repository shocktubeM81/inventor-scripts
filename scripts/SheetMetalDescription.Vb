'Précision désirée : 1/16"
Dim fractionStep As Double = 1.0 / 16.0

Dim doc As Inventor.PartDocument = ThisDoc.Document
Dim uom As Inventor.UnitsOfMeasure = doc.UnitsOfMeasure

'Vérifier qu'il s'agit d'une pièce de tôlerie
If Not TypeOf doc.ComponentDefinition Is Inventor.SheetMetalComponentDefinition Then
    MessageBox.Show("This rule is intended for sheet metal parts.")
    Return
End If

Dim smDef As Inventor.SheetMetalComponentDefinition
smDef = doc.ComponentDefinition

'Les dimensions de mise à plat sont retournées dans les unités du document
Dim flatLength As Double = SheetMetal.FlatExtentsLength
Dim flatWidth As Double = SheetMetal.FlatExtentsWidth

'Détecter les plis dans la mise à plat
Dim flatPattern As Inventor.FlatPattern = smDef.FlatPattern

Dim bendUpCount As Integer =
    flatPattern.GetEdgesOfType(
        Inventor.FlatPatternEdgeTypeEnum.kBendUpFlatPatternEdge).Count

Dim bendDownCount As Integer =
    flatPattern.GetEdgesOfType(
        Inventor.FlatPatternEdgeTypeEnum.kBendDownFlatPatternEdge).Count

Dim plateName As String

If bendUpCount > 0 Or bendDownCount > 0 Then
    plateName = "BENT PLATE"
Else
    plateName = "PLATE"
End If

'Conversion des dimensions vers les pouces
flatLength = uom.ConvertUnits(
    flatLength,
    uom.LengthUnits,
    Inventor.UnitsTypeEnum.kInchLengthUnits)

flatWidth = uom.ConvertUnits(
    flatWidth,
    uom.LengthUnits,
    Inventor.UnitsTypeEnum.kInchLengthUnits)

'L'épaisseur de l'API est exprimée dans les unités internes d'Inventor
Dim thickness As Double = uom.ConvertUnits(
    smDef.Thickness.Value,
    Inventor.UnitsTypeEnum.kDatabaseLengthUnits,
    Inventor.UnitsTypeEnum.kInchLengthUnits)

'Arrondir au 1/16"
flatLength = Math.Round(flatLength / fractionStep) * fractionStep
flatWidth = Math.Round(flatWidth / fractionStep) * fractionStep
thickness = Math.Round(thickness / fractionStep) * fractionStep

'Convertir en fractions
Dim lengthText As String =
    Autodesk.iLogic.Runtime.MathString.FormatAsFraction(flatLength, 3)

Dim widthText As String =
    Autodesk.iLogic.Runtime.MathString.FormatAsFraction(flatWidth, 3)

Dim thicknessText As String =
    Autodesk.iLogic.Runtime.MathString.FormatAsFraction(thickness, 3)

Dim quote As String = Chr(34)

'Écrire la description
iProperties.Value("Project", "Description") =
    plateName & " " & thicknessText &
    " - " & lengthText &
    " x " & widthText
