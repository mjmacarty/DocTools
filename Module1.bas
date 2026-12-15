Attribute VB_Name = "Module1"
'==============================================================================
' DOC TOOLS ADD-IN
' Formatting and Worksheet Utilities
' Free to use and distribute
'
' Every formatting button works on the current selection only: nothing guesses
' which cells are inputs or outputs. Select, then click.
'
' Styles
'   Input          cream fill, blue font, gold bar on the left
'   Output         pale blue-grey fill, bold black font, slate bar on the left;
'                  the row label to the left is bolded too
'   Decision       pale green fill, green font, green bar on the left
'   Section Header blue-grey band, bold slate font
'   Total          thin line above, double line below
'   Clean Labels   strips fill, borders and colour from label cells
'
' Colour code (font colours)
'   hardcoded numbers  #2F5597 blue
'   cross-sheet links  #008000 green
'   other formulas     black
'
' Number formats: negatives in parentheses, zeros shown as an en dash
'==============================================================================

Option Explicit

' ---- Palette (hex, so it can be changed in one place) -----------------------
Private Const INPUT_FILL As String = "#FFF9E6"
Private Const INPUT_FONT As String = "#2F5597"
Private Const INPUT_BAR As String = "#F4B400"
Private Const INPUT_LINE As String = "#F3E3B3"

Private Const OUTPUT_FILL As String = "#E7ECF1"
Private Const OUTPUT_FONT As String = "#000000"
Private Const OUTPUT_BAR As String = "#2F3E4E"
Private Const OUTPUT_LINE As String = "#C9D3DD"

Private Const DECISION_FILL As String = "#E2EFDA"
Private Const DECISION_FONT As String = "#375623"
Private Const DECISION_BAR As String = "#548235"
Private Const DECISION_LINE As String = "#C6E0B4"

Private Const HEADER_FILL As String = "#D6DEE6"
Private Const HEADER_FONT As String = "#2F3E4E"

Private Const LINK_FONT As String = "#008000"
Private Const FORMULA_FONT As String = "#000000"

'==============================================================================
' RIBBON CALLBACKS
' Each ribbon button requires a Sub with (control As IRibbonControl)
'==============================================================================
Public Sub rbFormatAsInput(control As IRibbonControl)
    FormatAsInput
End Sub

Public Sub rbFormatAsDecision(control As IRibbonControl)
    FormatAsDecision
End Sub

Public Sub rbFormatAsOutput(control As IRibbonControl)
    FormatAsOutput
End Sub

Public Sub rbFormatAsSectionHeader(control As IRibbonControl)
    FormatAsSectionHeader
End Sub

Public Sub rbFormatAsTotal(control As IRibbonControl)
    FormatAsTotal
End Sub

Public Sub rbCleanLabels(control As IRibbonControl)
    CleanLabels
End Sub

Public Sub rbColorCode(control As IRibbonControl)
    ColorCode
End Sub

Public Sub rbNumberFormat(control As IRibbonControl)
    ' One callback for the Number Format menu; the button's tag says which.
    ApplyNumberFormat control.Tag
End Sub

Public Sub rbFormulaComment(control As IRibbonControl)
    FormulaComment
End Sub

Public Sub rbMyFooter(control As IRibbonControl)
    MyFooter
End Sub

Public Sub rbGridHeadings(control As IRibbonControl)
    Grid_Headings
End Sub

Public Sub rbListFormulas(control As IRibbonControl)
    ListFormulas
End Sub

Public Sub rbQuickMap(control As IRibbonControl)
    QuickMap
End Sub

'==============================================================================
' MODEL FORMATTING
'==============================================================================
Sub FormatAsInput()
Attribute FormatAsInput.VB_ProcData.VB_Invoke_Func = "I\n14"
'
' Hardcoded inputs: cream fill, blue font, right-aligned, gold bar on the left.
' Each contiguous block gets one unbroken bar.
' Keyboard Shortcut: Ctrl+Shift+I
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    Dim area As Range
    For Each area In Selection.Areas
        ApplyBarStyle area, INPUT_FILL, INPUT_FONT, False, INPUT_BAR, INPUT_LINE
        area.HorizontalAlignment = xlRight
    Next area

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Input"
End Sub

Sub FormatAsOutput()
Attribute FormatAsOutput.VB_ProcData.VB_Invoke_Func = "O\n14"
'
' Key results: pale blue-grey fill, bold black font, slate bar on the left.
' Also bolds the row label (the nearest text cell to the left in each row).
' Keyboard Shortcut: Ctrl+Shift+O
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    Dim area As Range
    For Each area In Selection.Areas
        ApplyBarStyle area, OUTPUT_FILL, OUTPUT_FONT, True, OUTPUT_BAR, OUTPUT_LINE
        BoldRowLabels area
    Next area

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Output"
End Sub

Sub FormatAsDecision()
Attribute FormatAsDecision.VB_ProcData.VB_Invoke_Func = "D\n14"
'
' Decision variables (e.g. Solver changing cells): pale green fill,
' green font, green bar on the left.
' Keyboard Shortcut: Ctrl+Shift+D
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    Dim area As Range
    For Each area In Selection.Areas
        ApplyBarStyle area, DECISION_FILL, DECISION_FONT, False, DECISION_BAR, DECISION_LINE
        area.HorizontalAlignment = xlRight
    Next area

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Decision"
End Sub

Sub FormatAsSectionHeader()
'
' Section header band. Select the header row across the label and value
' columns, e.g. A5:D5. Fill and bold slate font; no borders.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    With Selection
        .Interior.Color = HexRGB(HEADER_FILL)
        .Font.Bold = True
        .Font.Color = HexRGB(HEADER_FONT)
    End With

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Section Header"
End Sub

Sub FormatAsTotal()
'
' Totals: thin line above, double line below. Leaves fill and font alone.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    Dim area As Range
    For Each area In Selection.Areas
        With area.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlColorIndexAutomatic
        End With
        With area.Borders(xlEdgeBottom)
            .LineStyle = xlDouble
            .Weight = xlThick
            .ColorIndex = xlColorIndexAutomatic
        End With
    Next area

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Total"
End Sub

Sub CleanLabels()
'
' Resets label cells to plain text: no fill, no borders, automatic font
' colour, not bold or italic, left-aligned. Trims stray spaces from typed
' text (formulas are left untouched). The workbook font is kept.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    Dim area As Range
    For Each area In Selection.Areas
        area.Interior.Pattern = xlNone
        area.Borders.LineStyle = xlNone
        With area.Font
            .ColorIndex = xlColorIndexAutomatic
            .Bold = False
            .Italic = False
        End With
        area.HorizontalAlignment = xlLeft
    Next area

    ' Trim only cells that hold typed text, and only inside the used range,
    ' so selecting whole columns stays fast.
    Dim used As Range, cell As Range, trimmed As String
    Set used = Intersect(Selection, ActiveSheet.UsedRange)
    If Not used Is Nothing Then
        For Each cell In used.Cells
            If Not cell.HasFormula Then
                If VarType(cell.Value) = vbString Then
                    trimmed = Trim$(cell.Value)
                    If trimmed <> cell.Value Then cell.Value = trimmed
                End If
            End If
        Next cell
    End If

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Clean Labels"
End Sub

'==============================================================================
' COLOUR CODE AND NUMBER FORMATS
'==============================================================================
Sub ColorCode()
'
' Sets font colour by what each selected cell holds:
'   typed numbers            blue  (#2F5597)
'   formulas to other sheets green (#008000) - any formula with ! or [
'   all other formulas       black
' Text and empty cells are left alone.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed

    Dim used As Range, cell As Range
    Set used = Intersect(Selection, ActiveSheet.UsedRange)
    If used Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    For Each cell In used.Cells
        If cell.HasFormula Then
            If InStr(cell.Formula, "!") > 0 Or InStr(cell.Formula, "[") > 0 Then
                cell.Font.Color = HexRGB(LINK_FONT)
            Else
                cell.Font.Color = HexRGB(FORMULA_FONT)
            End If
        ElseIf Not IsEmpty(cell.Value) Then
            If IsNumeric(cell.Value) And VarType(cell.Value) <> vbString Then
                cell.Font.Color = HexRGB(INPUT_FONT)
            End If
        End If
    Next cell

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Color Code"
End Sub

Sub FormatMoney()
    ApplyNumberFormat "money"     ' $1,235   ($1,235)   -
End Sub

Sub FormatRate()
    ApplyNumberFormat "rate"      ' $12.50   ($12.50)   -
End Sub

Sub FormatCount()
    ApplyNumberFormat "count"     ' 1,235    (1,235)    -
End Sub

Sub FormatPercent()
    ApplyNumberFormat "percent"   ' 12.5%    (12.5%)    -
End Sub

Sub ApplyNumberFormat(kind As String)
'
' Applies one of the house number formats to the selection.
' Positives carry a trailing space the width of ")" so they line up with
' negatives. The dollar sign sits next to the number (not accounting style).
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed

    Dim body As String
    Select Case LCase$(kind)
        Case "money":   body = "$#,##0"
        Case "rate":    body = "$#,##0.00"
        Case "count":   body = "#,##0"
        Case "percent": body = "0.0%"
        Case Else
            MsgBox "Unknown number format: " & kind, vbExclamation, "Doc Tools"
            Exit Sub
    End Select

    Selection.NumberFormat = HouseFormat(body)
    Exit Sub
Failed:
    ReportError "Number Format"
End Sub

Private Function HouseFormat(body As String) As String
    ' positive;negative;zero  ->  e.g. $#,##0_);($#,##0);"-"_)
    ' The zero section uses an en dash, built with ChrW so the source file
    ' stays plain ASCII on Windows and Mac.
    HouseFormat = body & "_);(" & body & ");""" & ChrW(8211) & """_)"
End Function

'==============================================================================
' FORMATTING HELPERS
'==============================================================================
Private Sub ApplyBarStyle(rng As Range, fillHex As String, fontHex As String, _
                          isBold As Boolean, barHex As String, lineHex As String)
' Fill + font, thin light borders all round and inside, then a thick
' coloured bar down the left edge of the block.
    rng.Borders.LineStyle = xlNone   ' clear any earlier style first

    rng.Interior.Color = HexRGB(fillHex)
    rng.Font.Color = HexRGB(fontHex)
    rng.Font.Bold = isBold

    SetBorder rng, xlEdgeTop, xlThin, lineHex
    SetBorder rng, xlEdgeBottom, xlThin, lineHex
    SetBorder rng, xlEdgeRight, xlThin, lineHex
    If rng.Rows.Count > 1 Then SetBorder rng, xlInsideHorizontal, xlThin, lineHex
    If rng.Columns.Count > 1 Then SetBorder rng, xlInsideVertical, xlThin, lineHex
    SetBorder rng, xlEdgeLeft, xlThick, barHex
End Sub

Private Sub SetBorder(rng As Range, edge As XlBordersIndex, wt As XlBorderWeight, hexColor As String)
    With rng.Borders(edge)
        .LineStyle = xlContinuous
        .Weight = wt
        .Color = HexRGB(hexColor)
    End With
End Sub

Private Sub BoldRowLabels(area As Range)
' For each row of the area, bolds the nearest cell to the left that holds
' text. Number cells in between (e.g. other value columns) are skipped.
    If area.Column = 1 Then Exit Sub

    Dim rowRng As Range, c As Long, probe As Range, rowsToScan As Range
    Set rowsToScan = Intersect(area, area.Worksheet.UsedRange)
    If rowsToScan Is Nothing Then Exit Sub
    For Each rowRng In rowsToScan.Rows
        For c = area.Column - 1 To 1 Step -1
            Set probe = area.Worksheet.Cells(rowRng.Row, c)
            If VarType(probe.Value) = vbString Then
                If Len(Trim$(probe.Value)) > 0 Then
                    probe.Font.Bold = True
                    Exit For
                End If
            End If
        Next c
    Next rowRng
End Sub

Private Function HexRGB(hexColor As String) As Long
' "#RRGGBB" -> VBA colour value
    Dim h As String
    h = Replace(hexColor, "#", "")
    HexRGB = RGB(CLng("&H" & Mid$(h, 1, 2)), _
                 CLng("&H" & Mid$(h, 3, 2)), _
                 CLng("&H" & Mid$(h, 5, 2)))
End Function

Private Function SelectionIsRange() As Boolean
    SelectionIsRange = (TypeName(Selection) = "Range")
    If Not SelectionIsRange Then
        MsgBox "Select some cells first.", vbInformation, "Doc Tools"
    End If
End Function

Private Sub ReportError(what As String)
    Application.ScreenUpdating = True
    MsgBox what & " could not be applied:" & vbCrLf & Err.Description & _
           vbCrLf & vbCrLf & "If the sheet is protected, unprotect it first.", _
           vbExclamation, "Doc Tools"
End Sub

'==============================================================================
' UTILITIES
'==============================================================================
Sub FormulaComment()
' Adds comments to the currently selected cells, containing each cell's formula.
' Works on both Windows and macOS.

    Dim cell As Range
    Dim commentText As String
    Dim maxCommentWidth As Single

    maxCommentWidth = 300

    If Not SelectionIsRange() Then Exit Sub

    For Each cell In Selection.Cells
        If cell.HasFormula Then
            If Not cell.Comment Is Nothing Then
                cell.Comment.Delete
            End If

            commentText = cell.Address(RowAbsolute:=False, ColumnAbsolute:=False) & ": " & cell.Formula
            cell.AddComment commentText

            With cell.Comment.Shape
                .Width = maxCommentWidth

                #If Mac Then
                    ' TextFrame.AutoSize not supported on Mac
                    ' Estimate height based on character count and width
                    Dim charsPerLine As Integer
                    charsPerLine = Int(maxCommentWidth / 6)
                    Dim numLines As Integer
                    numLines = Int(Len(commentText) / charsPerLine) + 2
                    .Height = numLines * 14
                #Else
                    .TextFrame.AutoSize = True
                #End If
            End With
            cell.Comment.Visible = True
        End If
    Next cell
End Sub


Sub MyFooter()
' Adds standard footer, clears header.
' Footer: filename+sheet | username | date+time

    With ActiveSheet.PageSetup
        .LeftHeader = ""
        .CenterHeader = ""
        .RightHeader = ""
        .LeftFooter = "&""Arial""&I&08&F, &A"
        .CenterFooter = "&""Arial""&I&08" & Application.UserName
        .RightFooter = "&""Arial,Italic""&8&D, &T"
    End With
End Sub

Sub Grid_Headings()
' Sets standard print settings: gridlines, headings, centered, comments in place.

    With ActiveSheet.PageSetup
        .PrintHeadings = True
        .PrintGridlines = True
        .PrintComments = xlPrintInPlace
        .CenterHorizontally = True
        .Draft = False
    End With
End Sub

Sub ListFormulas()
' Creates a new sheet listing all formulas on the current sheet.
' Source: http://www.j-walk.com/ss/excel/tips/tip37.htm

    Dim formulacells As Range, cell As Range
    Dim FormulaSheet As Worksheet
    Dim Row As Long

    On Error Resume Next
    Set formulacells = ActiveSheet.Range("A1").SpecialCells(xlFormulas, 23)
    On Error GoTo 0

    If formulacells Is Nothing Then
        MsgBox "No Formulas.", vbInformation, "Doc Tools"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Set FormulaSheet = ActiveWorkbook.Worksheets.Add
    On Error Resume Next   ' name may be too long or already taken
    FormulaSheet.Name = Left$("Formulas in " & formulacells.Parent.Name, 31)
    On Error GoTo 0

    With FormulaSheet
        .Range("A1") = "Address"
        .Range("B1") = "Formula"
        .Range("C1") = "Value"
        .Range("A1:C1").Font.Bold = True

        Row = 2
        For Each cell In formulacells
            Application.StatusBar = Format((Row - 1) / formulacells.Count, "0%")
            .Cells(Row, 1) = cell.Address(RowAbsolute:=False, ColumnAbsolute:=False)
            .Cells(Row, 2) = " " & cell.Formula
            .Cells(Row, 3) = cell.Value
            Row = Row + 1
        Next cell

        .Columns("A:C").AutoFit
    End With
    Application.StatusBar = False
    Application.ScreenUpdating = True
End Sub

Sub QuickMap()
' Creates a colour-coded map of the current sheet:
'   F (red)    = Formula cells
'   T (green)  = Text cells
'   N (yellow) = Number cells
' Source: http://www.j-walk.com/ss/excel/tips/tip28.htm

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub

    Dim formulacells As Range, TextCells As Range, NumberCells As Range
    Dim Area As Range, mapSheet As Worksheet

    On Error Resume Next
    Set formulacells = ActiveSheet.Range("A1").SpecialCells(xlFormulas, xlNumbers + xlTextValues + xlLogical)
    Set TextCells = ActiveSheet.Range("A1").SpecialCells(xlConstants, xlTextValues)
    Set NumberCells = ActiveSheet.Range("A1").SpecialCells(xlConstants, xlNumbers)
    On Error GoTo 0

    Application.ScreenUpdating = False
    Set mapSheet = ActiveWorkbook.Worksheets.Add
    With mapSheet.Cells
        .ColumnWidth = 2
        .Font.Size = 8
        .HorizontalAlignment = xlCenter
    End With

    If Not formulacells Is Nothing Then
        For Each Area In formulacells.Areas
            With mapSheet.Range(Area.Address)
                .Value = "F"
                .Interior.ColorIndex = 3
            End With
        Next Area
    End If

    If Not TextCells Is Nothing Then
        For Each Area In TextCells.Areas
            With mapSheet.Range(Area.Address)
                .Value = "T"
                .Interior.ColorIndex = 4
            End With
        Next Area
    End If

    If Not NumberCells Is Nothing Then
        For Each Area In NumberCells.Areas
            With mapSheet.Range(Area.Address)
                .Value = "N"
                .Interior.ColorIndex = 6
            End With
        Next Area
    End If
    Application.ScreenUpdating = True
End Sub

'==============================================================================
' USER-DEFINED FUNCTIONS
'==============================================================================

' Returns the formula of a cell as a string.
' Source: www.mvps.org/dmcritchie
Public Function GetFormula(cell As Range) As String
    GetFormula = cell.Formula
End Function

' Same as GetFormula, but shows single quote prefix and array braces.
' Source: www.mvps.org/dmcritchie
Public Function GetFormulaT(cell As Range) As String
    If VarType(cell) = 8 Then
        GetFormulaT = "'" & cell.Formula
    Else
        GetFormulaT = cell.Formula
    End If
    If cell.HasArray Then
        GetFormulaT = "{" & cell.Formula & "}"
    End If
End Function

' Returns cell address and formula combined.
' Source: www.mvps.org/dmcritchie
Public Function GetFormulaD(cell As Range) As String
    GetFormulaD = cell.Address(0, 0) & ": " & cell.Formula
End Function

' Returns formula only for cells that contain formulas; blank otherwise.
' Source: www.mvps.org/dmcritchie
Public Function ShowFormula(cell As Range) As String
    If cell.HasFormula Then ShowFormula = cell.Formula
End Function
