Attribute VB_Name = "PortfolioTemplate"
Option Explicit

Public Sub ConstruirePortefeuille()
    Application.ScreenUpdating = False
    Dim wb As Workbook
    Set wb = ThisWorkbook

    DeleteSheetIfExists wb, "Portefeuille"
    DeleteSheetIfExists wb, "Référentiels"

    Dim wsRef As Worksheet
    Set wsRef = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsRef.Name = "Référentiels"
    BuildReferenceSheet wsRef, wb

    Dim wsPortefeuille As Worksheet
    Set wsPortefeuille = wb.Worksheets.Add(Before:=wsRef)
    wsPortefeuille.Name = "Portefeuille"
    BuildPortfolioSheet wsPortefeuille, wb

    wsPortefeuille.Activate
    wsPortefeuille.Range("A2").Select
    ActiveWindow.FreezePanes = True

    Application.ScreenUpdating = True
End Sub

Private Sub BuildPortfolioSheet(ByVal ws As Worksheet, ByVal wb As Workbook)
    Dim headers As Variant
    headers = Array(_
        "Département", "Direction", "Service", "Axe stratégique", "Programme", _
        "Nom du projet", "Chef de projet", "Actions à réaliser", "Points de vigilance", _
        "Non démarré", "Cadrage", "Étude détaillée", "Achats", "Réalisation", _
        "Poste-réalisation", "Clôturé", "Abandon", "Report")

    ws.Range("A1").Resize(1, UBound(headers) + 1).Value = ToHorizontal(headers)
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(233, 245, 255)
    ws.Rows(1).RowHeight = 30
    ws.Rows(1).WrapText = True

    With ws
        .Columns("A:A").ColumnWidth = 20
        .Columns("B:B").ColumnWidth = 35
        .Columns("C:C").ColumnWidth = 30
        .Columns("D:D").ColumnWidth = 35
        .Columns("E:E").ColumnWidth = 30
        .Columns("F:F").ColumnWidth = 32
        .Columns("G:G").ColumnWidth = 25
        .Columns("H:I").ColumnWidth = 45
        .Columns("H:I").WrapText = True
        .Columns("J:R").ColumnWidth = 14
    End With

    Dim headerCount As Long
    headerCount = UBound(headers) + 1

    Dim lo As ListObject
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(2, headerCount), , xlYes)
    lo.Name = "tbl_Portefeuille"
    lo.TableStyle = "TableStyleMedium2"
    lo.DataBodyRange.Rows(1).ClearContents

    ApplyValidations ws
    ApplyAxisColorCoding ws
    ApplyStageFormatting ws

    ws.Range("H2:I2").EntireColumn.WrapText = True
End Sub

Private Sub BuildReferenceSheet(ByVal ws As Worksheet, ByVal wb As Workbook)
    Dim structureData As Variant
    structureData = Array(_
        Array("DGA", "Direction générale", "Pilotage stratégique"), _
        Array("Direction du Cabinet", "Direction du Cabinet", "Direction du Cabinet"), _
        Array("Département Citoyenneté", "Direction du Cabinet du Maire", "Cabinet du Maire"), _
        Array("Département Citoyenneté", "Direction de l'action culturelle et du Patrimoine", "Action culturelle et Patrimoine"), _
        Array("Département Citoyenneté", "Direction de la Jeunesse et des Sports", "Jeunesse et Sports"), _
        Array("Département Citoyenneté", "Direction de la Prévention et de la Tranquilité publique", "Prévention et Tranquilité publique"), _
        Array("Département Citoyenneté", "Direction de la Vie des quartiers et de la Participation citoyenne", "Vie des quartiers"), _
        Array("Département Développement urbain durable", "Direction du Développement urbain et de la Transition écologique", "Développement urbain"), _
        Array("Département Développement urbain durable", "Direction de l'Habitat, du logement et du Foncier", "Habitat, logement et Foncier"), _
        Array("Département Patrimoine bâti et Cadre de vie", "Direction des Bâtiments", "Bâtiments"), _
        Array("Département Patrimoine bâti et Cadre de vie", "Direction des Espaces publics", "Espaces publics"), _
        Array("Département Patrimoine bâti et Cadre de vie", "Direction de la Gestion de proximité et du Commerce", "Gestion de proximité et Commerce"), _
        Array("Département Ressources", "Direction des Affaires juridiques, des Achats et des Marchés publics", "Affaires juridiques et Achats"), _
        Array("Département Ressources", "Direction des Finances", "Finances"), _
        Array("Département Ressources", "Direction des Relations avec les usagers", "Relations avec les usagers"), _
        Array("Département Ressources", "Direction du Numérique", "Numérique"), _
        Array("Département Ressources", "Direction des Ressources Humaines", "Ressources Humaines"), _
        Array("Département Solidarités et Proximité", "Direction de l'action sociale et solidaire", "Action sociale et solidaire"), _
        Array("Département Solidarités et Proximité", "Direction de l'éducation et des loisirs", "Éducation et Loisirs"), _
        Array("Département Solidarités et Proximité", "Direction de la Petite Enfance", "Petite Enfance"), _
        Array("Département Solidarités et Proximité", "Direction de la Santé", "Santé"), _
        Array("Département Solidarités et Proximité", "Transverse", "Transverse"))

    ws.Range("A1").Value = "Département"
    ws.Range("B1").Value = "Direction"
    ws.Range("C1").Value = "Service"

    Dim i As Long
    For i = LBound(structureData) To UBound(structureData)
        ws.Cells(i + 2, 1).Value = structureData(i)(0)
        ws.Cells(i + 2, 2).Value = structureData(i)(1)
        ws.Cells(i + 2, 3).Value = structureData(i)(2)
    Next i

    Dim axes As Variant
    axes = Array("Modernisation de l'action publique", "Une ville au service de ses usagers", _
                 "Une ville innovante", "Une infratstructure IT moderne")
    ws.Range("E1").Value = "Axes stratégiques"
    ws.Range("E2").Resize(UBound(axes) + 1, 1).Value = ToVertical(axes)

    Dim programmes As Variant
    programmes = Array("Outils collaboratifs", "Renforcement numérique des directions métier", "Dématérialisation", _
                       "Relation Usager", "Ecole Numérique", "Data utile", "Outil Innovant", "Maintenance SI", "Réglementaire")
    ws.Range("G1").Value = "Programmes"
    ws.Range("G2").Resize(UBound(programmes) + 1, 1).Value = ToVertical(programmes)

    Dim chefs As Variant
    chefs = Array("Tom Coillot", "Stéphanie Alexandre", "Patrice Dijoux")
    ws.Range("I1").Value = "Chefs de projet"
    ws.Range("I2").Resize(UBound(chefs) + 1, 1).Value = ToVertical(chefs)

    Dim suivi As Variant
    suivi = Array("Prévu", "En cours", "Terminé", "Bloqué")
    ws.Range("K1").Value = "Valeurs de suivi"
    ws.Range("K2").Resize(UBound(suivi) + 1, 1).Value = ToVertical(suivi)

    ws.Columns("A:K").EntireColumn.AutoFit

    AddOrUpdateName wb, "lst_departements", ws.Range("A2:A" & UBound(structureData) + 2)
    AddOrUpdateName wb, "lst_directions", ws.Range("B2:B" & UBound(structureData) + 2)
    AddOrUpdateName wb, "lst_services", ws.Range("C2:C" & UBound(structureData) + 2)
    AddOrUpdateName wb, "lst_axes", ws.Range("E2:E" & UBound(axes) + 2)
    AddOrUpdateName wb, "lst_programmes", ws.Range("G2:G" & UBound(programmes) + 2)
    AddOrUpdateName wb, "lst_chefs", ws.Range("I2:I" & UBound(chefs) + 2)
    AddOrUpdateName wb, "lst_suivi", ws.Range("K2:K" & UBound(suivi) + 2)
End Sub

Private Sub ApplyValidations(ByVal ws As Worksheet)
    AddListValidation ws.Range("A2:A500"), "=lst_departements"
    AddListValidation ws.Range("B2:B500"), "=lst_directions"
    AddListValidation ws.Range("C2:C500"), "=lst_services"
    AddListValidation ws.Range("D2:D500"), "=lst_axes"
    AddListValidation ws.Range("E2:E500"), "=lst_programmes"
    AddListValidation ws.Range("G2:G500"), "=lst_chefs"
    Dim stageRange As Range
    Set stageRange = ws.Range("J2:R500")
    AddListValidation stageRange, "=lst_suivi"
End Sub

Private Sub ApplyAxisColorCoding(ByVal ws As Worksheet)
    Dim rng As Range
    Set rng = ws.Range("D2:D500")
    rng.FormatConditions.Delete

    AddAxisRule rng, "Modernisation de l'action publique", RGB(166, 199, 237)
    AddAxisRule rng, "Une ville au service de ses usagers", RGB(198, 239, 206)
    AddAxisRule rng, "Une ville innovante", RGB(237, 221, 246)
    AddAxisRule rng, "Une infratstructure IT moderne", RGB(255, 229, 204)
End Sub

Private Sub ApplyStageFormatting(ByVal ws As Worksheet)
    Dim stageRange As Range
    Set stageRange = ws.Range("J2:R500")

    stageRange.FormatConditions.Delete

    Dim fc As FormatCondition
    Set fc = stageRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=J2=\"Prévu\"")
    fc.Interior.Color = RGB(229, 239, 251)

    Set fc = stageRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=J2=\"En cours\"")
    fc.Interior.Color = RGB(255, 242, 204)

    Set fc = stageRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=J2=\"Terminé\"")
    fc.Interior.Color = RGB(226, 239, 218)

    Set fc = stageRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=J2=\"Bloqué\"")
    fc.Interior.Color = RGB(255, 199, 206)
End Sub

Private Sub AddAxisRule(ByVal rng As Range, ByVal matchValue As String, ByVal colorCode As Long)
    Dim fc As FormatCondition
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=$D2=\"" & matchValue & "\"")
    fc.Interior.Color = colorCode
End Sub

Private Sub AddListValidation(ByVal target As Range, ByVal formula As String)
    With target.Validation
        On Error Resume Next
        .Delete
        On Error GoTo 0
    End With
    target.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=formula
    target.Validation.IgnoreBlank = True
    target.Validation.InCellDropdown = True
    target.Validation.ErrorTitle = "Valeur non valide"
    target.Validation.ErrorMessage = "Choisissez une valeur proposée dans la liste déroulante."
End Sub

Private Sub DeleteSheetIfExists(ByVal wb As Workbook, ByVal sheetName As String)
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(sheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
End Sub

Private Sub AddOrUpdateName(ByVal wb As Workbook, ByVal nameText As String, ByVal target As Range)
    On Error Resume Next
    wb.Names(nameText).Delete
    On Error GoTo 0
    wb.Names.Add Name:=nameText, RefersTo:=target
End Sub

Private Function ToHorizontal(ByVal arr As Variant) As Variant
    Dim temp() As Variant
    Dim i As Long
    ReDim temp(1 To 1, 1 To UBound(arr) + 1)
    For i = LBound(arr) To UBound(arr)
        temp(1, i + 1) = arr(i)
    Next i
    ToHorizontal = temp
End Function

Private Function ToVertical(ByVal arr As Variant) As Variant
    Dim temp() As Variant
    Dim i As Long
    ReDim temp(1 To UBound(arr) + 1, 1 To 1)
    For i = LBound(arr) To UBound(arr)
        temp(i + 1, 1) = arr(i)
    Next i
    ToVertical = temp
End Function
