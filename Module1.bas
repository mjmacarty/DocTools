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
'   Output         pale blue-gray fill, bold black font, slate bar on the left;
'                  the row label to the left is bolded too
'   Decision       pale green fill, green font, green bar on the left
'   Section Header blue-gray band, bold slate font
'   Total          thin line above, double line below
'   Clean Labels   strips fill, borders and color from label cells
'
' Color code (font colors)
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

Private Const HEADER_FILL As String = "#2F3E4E"
Private Const HEADER_FONT As String = "#FFFFFF"

Private Const LINK_FONT As String = "#008000"
Private Const FORMULA_FONT As String = "#000000"

' Quick Map
Private Const MAP_FORMULA_FILL As String = "#F2F2F2"
Private Const MAP_LINK_FILL As String = "#E2F0D9"
Private Const MAP_TEXT_FONT As String = "#808080"
Private Const MAP_HARDCODE_FILL As String = "#F8CBAD"
Private Const MAP_HARDCODE_FONT As String = "#C00000"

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

Public Sub rbLegend(control As IRibbonControl)
    InsertLegend
End Sub

Public Sub rbPasteNames(control As IRibbonControl)
    PasteNames
End Sub

Public Sub rbSheetSetup(control As IRibbonControl)
    SheetSetup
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
' Key results: pale blue-gray fill, bold black font, slate bar on the left.
' Also bolds the row label (the nearest text cell to the left in each row).
' Keyboard Shortcut: Ctrl+Shift+O
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    Dim area As Range
    For Each area In Selection.Areas
        ApplyBarStyle area, OUTPUT_FILL, OUTPUT_FONT, True, OUTPUT_BAR, OUTPUT_LINE
        area.HorizontalAlignment = xlRight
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
' Section header band: dark slate fill, bold white text, no borders.
' Select the header row across the label and value columns, e.g. B5:E5.
' With one cell selected, the band stretches across the surrounding table
' (the block Excel picks with Ctrl+A). Cells are never merged.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed
    Application.ScreenUpdating = False

    Dim band As Range
    If Selection.Cells.CountLarge = 1 Then
        Set band = Intersect(ActiveCell.EntireRow, ActiveCell.CurrentRegion)
    Else
        Set band = Selection
    End If

    With band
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
' color, not bold or italic, left-aligned. Trims stray spaces from typed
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
' COLOR CODE AND NUMBER FORMATS
'==============================================================================
Sub ColorCode()
'
' Sets font color by what each cell holds:
'   typed numbers            blue  (#2F5597)
'   links to other sheets    green (#008000) - a sheet reference (Sheet2!A1)
'                            or a name that lives on another sheet
'   all other formulas       black
' Text and empty cells are left alone.
' With one cell selected it colors the whole sheet; with a range selected,
' just that range.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed

    Dim used As Range, cell As Range, links As Collection, headerFill As Long
    If Selection.Cells.CountLarge = 1 Then
        Set used = ActiveSheet.UsedRange
    Else
        Set used = Intersect(Selection, ActiveSheet.UsedRange)
    End If
    If used Is Nothing Then Exit Sub

    Set links = OtherSheetNames(ActiveSheet)
    headerFill = HexRGB(HEADER_FILL)

    Application.ScreenUpdating = False
    For Each cell In used.Cells
        If cell.Interior.Color = headerFill Then
            ' section header band: keep its white text
        ElseIf cell.HasFormula Then
            If IsLinkFormula(cell.Formula, links) Then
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
' colored bar down the left edge of the block.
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
' "#RRGGBB" -> VBA color value
    Dim h As String
    h = Replace(hexColor, "#", "")
    HexRGB = RGB(CLng("&H" & Mid$(h, 1, 2)), _
                 CLng("&H" & Mid$(h, 3, 2)), _
                 CLng("&H" & Mid$(h, 5, 2)))
End Function

Private Function IsLinkFormula(ByVal f As String, links As Collection) As Boolean
' True when a formula pulls from another sheet or workbook: either a sheet
' reference (Sheet2!A1, [Book.xlsx]Sheet1!A1) or a name from OtherSheetNames.
    Dim item As Variant
    If InStr(f, "!") > 0 Then
        IsLinkFormula = True
        Exit Function
    End If
    For Each item In links
        If FormulaUsesName(f, CStr(item)) Then
            IsLinkFormula = True
            Exit Function
        End If
    Next item
End Function

Private Function OtherSheetNames(ws As Worksheet) As Collection
' The names a formula on ws could use that point to a different sheet or
' workbook: named ranges, plus Excel tables that sit on other sheets
' (=SalesTable[Units]). Names holding a constant (TaxRate = 0.21) are not links.
    Dim result As New Collection, nm As Name, rng As Range
    Dim shortName As String, p As Long, sh As Worksheet, tbl As ListObject
    For Each nm In ws.Parent.Names
        If nm.Visible And InStr(nm.Name, "_xlnm.") = 0 _
                      And InStr(nm.Name, "_FilterDatabase") = 0 Then
            shortName = nm.Name
            p = InStr(shortName, "!")
            If p > 0 Then
                ' A sheet-level name is used without its prefix only on its
                ' own sheet; elsewhere it carries "!" and is caught anyway.
                If nm.Parent.Name = ws.Name Then
                    shortName = Mid$(shortName, p + 1)
                Else
                    shortName = ""
                End If
            End If

            If Len(shortName) > 0 Then
                Set rng = Nothing
                On Error Resume Next
                Set rng = nm.RefersToRange
                On Error GoTo 0
                If rng Is Nothing Then
                    If InStr(nm.RefersTo, "[") > 0 Then result.Add shortName
                ElseIf rng.Worksheet.Name <> ws.Name _
                    Or rng.Worksheet.Parent.Name <> ws.Parent.Name Then
                    result.Add shortName
                End If
            End If
        End If
    Next nm

    For Each sh In ws.Parent.Worksheets
        If sh.Name <> ws.Name Then
            For Each tbl In sh.ListObjects
                result.Add tbl.Name
            Next tbl
        End If
    Next sh
    Set OtherSheetNames = result
End Function

Private Function FormulaUsesName(ByVal f As String, ByVal nameText As String) As Boolean
' True if nameText appears in the formula as a whole name, outside quoted
' text. "Rate" does not match inside "TaxRate" or "Rate2".
    Dim uf As String, un As String, p As Long, beforeCh As String, afterCh As String
    uf = UCase$(BlankQuotedText(f))
    un = UCase$(nameText)
    p = InStr(1, uf, un)
    Do While p > 0
        If p > 1 Then beforeCh = Mid$(uf, p - 1, 1) Else beforeCh = ""
        afterCh = Mid$(uf, p + Len(un), 1)
        If Not (beforeCh Like "[A-Z0-9_.\]") And Not (afterCh Like "[A-Z0-9_.\(]") Then
            FormulaUsesName = True
            Exit Function
        End If
        p = InStr(p + 1, uf, un)
    Loop
End Function

Private Function BlankQuotedText(ByVal f As String) As String
' Replaces the inside of "quoted text" and [brackets] with spaces, so words
' in text strings and table columns (Table1[Rate]) are never mistaken for
' names.
    Dim i As Long, inQuotes As Boolean, nest As Long, ch As String
    For i = 1 To Len(f)
        ch = Mid$(f, i, 1)
        If ch = """" And nest = 0 Then
            inQuotes = Not inQuotes
        ElseIf inQuotes Then
            Mid$(f, i, 1) = " "
        ElseIf ch = "[" Then
            nest = nest + 1
        ElseIf ch = "]" Then
            If nest > 0 Then nest = nest - 1
        ElseIf nest > 0 Then
            Mid$(f, i, 1) = " "
        End If
    Next i
    BlankQuotedText = f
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
' DOCUMENT AND SHEET SETUP
'==============================================================================
Sub InsertLegend()
'
' Inserts a key to the color system at the selected cell: a styled sample
' cell and a description for each cell type. The Decision row is included
' only when the sheet has Decision-styled cells.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed

    Dim anchor As Range, r As Long, rowCount As Long, showDecision As Boolean
    Set anchor = ActiveCell
    showDecision = SheetUsesFill(ActiveSheet, DECISION_FILL)
    rowCount = 5 + IIf(showDecision, 1, 0)

    If Not OkToOverwrite(anchor.Resize(rowCount, 2)) Then Exit Sub
    Application.ScreenUpdating = False

    anchor.Value = "Key"
    anchor.Font.Bold = True
    r = 1
    AddLegendRow anchor.Offset(r, 0), "Input", "Typed assumption: change these": r = r + 1
    AddLegendRow anchor.Offset(r, 0), "Output", "Key result": r = r + 1
    If showDecision Then
        AddLegendRow anchor.Offset(r, 0), "Decision", "Decision variable (Solver changing cell)": r = r + 1
    End If
    AddLegendRow anchor.Offset(r, 0), "Link", "Pulled from another sheet": r = r + 1
    AddLegendRow anchor.Offset(r, 0), "Formula", "Calculated"

    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Legend"
End Sub

Private Sub AddLegendRow(sample As Range, kind As String, description As String)
    sample.Value = kind
    Select Case kind
        Case "Input"
            ApplyBarStyle sample, INPUT_FILL, INPUT_FONT, False, INPUT_BAR, INPUT_LINE
        Case "Output"
            ApplyBarStyle sample, OUTPUT_FILL, OUTPUT_FONT, True, OUTPUT_BAR, OUTPUT_LINE
        Case "Decision"
            ApplyBarStyle sample, DECISION_FILL, DECISION_FONT, False, DECISION_BAR, DECISION_LINE
        Case "Link"
            sample.Font.Color = HexRGB(LINK_FONT)
        Case "Formula"
            sample.Font.Color = HexRGB(FORMULA_FONT)
    End Select
    sample.HorizontalAlignment = xlRight
    With sample.Offset(0, 1)
        .Value = description
        .HorizontalAlignment = xlLeft
    End With
End Sub

Private Function SheetUsesFill(ws As Worksheet, fillHex As String) As Boolean
' True if any typed number on the sheet has this fill color.
' Decision cells hold typed numbers, so only those are checked (fast).
    Dim numbers As Range, cell As Range, target As Long
    target = HexRGB(fillHex)
    On Error Resume Next
    Set numbers = ws.Cells.SpecialCells(xlConstants, xlNumbers)
    On Error GoTo 0
    If numbers Is Nothing Then Exit Function
    For Each cell In numbers.Cells
        If cell.Interior.Color = target Then
            SheetUsesFill = True
            Exit Function
        End If
    Next cell
End Function

Sub PasteNames()
'
' Lists the workbook's named ranges at the selected cell: name, what it
' refers to, and a live value (a formula such as =GrowthRate, so it stays
' current). Sorted by name. Hidden and Excel-internal names are skipped.
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed

    Dim nm As Name, nameCount As Long, i As Long, j As Long
    Dim nameList() As String, refList() As String, tmp As String

    ' Collect the names worth showing
    ReDim nameList(1 To ActiveWorkbook.Names.Count + 1)
    ReDim refList(1 To ActiveWorkbook.Names.Count + 1)
    For Each nm In ActiveWorkbook.Names
        If nm.Visible And InStr(nm.Name, "_xlnm.") = 0 _
                      And InStr(nm.Name, "_FilterDatabase") = 0 Then
            nameCount = nameCount + 1
            nameList(nameCount) = nm.Name
            refList(nameCount) = nm.RefersTo
        End If
    Next nm

    If nameCount = 0 Then
        MsgBox "This workbook has no named ranges.", vbInformation, "Doc Tools"
        Exit Sub
    End If

    ' Sort by name, ignoring case (insertion sort: lists are short)
    For i = 2 To nameCount
        For j = i To 2 Step -1
            If LCase$(nameList(j)) >= LCase$(nameList(j - 1)) Then Exit For
            tmp = nameList(j): nameList(j) = nameList(j - 1): nameList(j - 1) = tmp
            tmp = refList(j): refList(j) = refList(j - 1): refList(j - 1) = tmp
        Next j
    Next i

    Dim anchor As Range
    Set anchor = ActiveCell
    If Not OkToOverwrite(anchor.Resize(nameCount + 1, 3)) Then Exit Sub
    Application.ScreenUpdating = False

    anchor.Resize(1, 3).Value = Array("Name", "Refers to", "Value")
    With anchor.Resize(1, 3)
        .Font.Bold = True
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
    End With

    For i = 1 To nameCount
        anchor.Offset(i, 0).Value = nameList(i)
        anchor.Offset(i, 1).Value = "'" & refList(i)
        WriteNameValue anchor.Offset(i, 2), nameList(i), refList(i)
    Next i

    WidenToFit anchor.Resize(nameCount + 1, 3)
    Application.ScreenUpdating = True
    Exit Sub
Failed:
    ReportError "Paste Names"
End Sub

Private Sub WriteNameValue(target As Range, nameText As String, refText As String)
' A live =Name formula for single cells and constants. Ranges and LAMBDA
' functions can't show as one value, so they get a short note instead.
    Dim rng As Range
    If UCase$(Left$(refText, 8)) = "=LAMBDA(" Then
        target.Value = "(function)"
        Exit Sub
    End If

    On Error Resume Next
    Set rng = ActiveWorkbook.Names(nameText).RefersToRange
    On Error GoTo 0

    If Not rng Is Nothing Then
        If rng.Cells.Count > 1 Then
            target.Value = "(" & rng.Rows.Count & " x " & rng.Columns.Count & " range)"
            Exit Sub
        End If
        target.NumberFormat = rng.NumberFormat
    End If
    target.Formula = "=" & nameText
    target.HorizontalAlignment = xlRight
End Sub

Sub SheetSetup()
'
' Standard model-sheet layout:
'   - gridlines off
'   - column A narrowed to a spacer (skipped if column A has anything in it)
'   - panes frozen at the selected cell, like Excel's Freeze Panes
'     (select A1 to unfreeze)
'   - zoom 100%
'
    If Not SelectionIsRange() Then Exit Sub
    On Error GoTo Failed

    Dim note As String, freezeAt As Range
    Set freezeAt = ActiveCell

    With ActiveWindow
        .DisplayGridlines = False
        .Zoom = 100
        .FreezePanes = False
        If freezeAt.Address <> "$A$1" Then
            .ScrollRow = 1
            .ScrollColumn = 1
            freezeAt.Select
            .FreezePanes = True
        End If
    End With

    If Application.WorksheetFunction.CountA(ActiveSheet.Columns(1)) = 0 Then
        ActiveSheet.Columns(1).ColumnWidth = 2
    Else
        note = vbCrLf & vbCrLf & "Column A has content, so it was left at its current width."
    End If

    If Len(note) > 0 Then MsgBox "Sheet set up." & note, vbInformation, "Doc Tools"
    Exit Sub
Failed:
    ReportError "Sheet Setup"
End Sub

Private Function OkToOverwrite(target As Range) As Boolean
    If Application.WorksheetFunction.CountA(target) = 0 Then
        OkToOverwrite = True
    Else
        OkToOverwrite = (MsgBox("Some cells in " & target.Address(False, False) & _
            " already have content. Overwrite them?", _
            vbQuestion + vbOKCancel, "Doc Tools") = vbOK)
    End If
End Function

Private Sub WidenToFit(rng As Range)
' AutoFit, but never make a column narrower than it already was.
    Dim col As Range, before As Double
    For Each col In rng.Columns
        before = col.EntireColumn.ColumnWidth
        col.Columns.AutoFit
        If col.EntireColumn.ColumnWidth < before Then col.EntireColumn.ColumnWidth = before
    Next col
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
' Creates a color-coded map of the current sheet on a new sheet. Each cell
' of the map holds a letter in the same position as the original cell:
'   N  typed number                    cream, blue letter (like Input cells)
'   F  formula                         light gray
'   L  formula linking another sheet   green letter (like Color Code)
'   T  text                            plain, gray letter
'   H  formula with a typed number     orange, bold - worth a look
' A key is placed to the right of the map.
' Based on: http://www.j-walk.com/ss/excel/tips/tip28.htm

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub

    Dim src As Worksheet, mapSheet As Worksheet
    Dim formulaCells As Range, textCells As Range, numberCells As Range
    Dim area As Range, cell As Range, target As Range
    Dim hardcodeCount As Long, keyCol As Long, links As Collection

    Set src = ActiveSheet
    Set links = OtherSheetNames(src)
    On Error Resume Next
    Set formulaCells = src.Cells.SpecialCells(xlFormulas, 23)
    Set textCells = src.Cells.SpecialCells(xlConstants, xlTextValues)
    Set numberCells = src.Cells.SpecialCells(xlConstants, xlNumbers)
    On Error GoTo 0

    If formulaCells Is Nothing And textCells Is Nothing And numberCells Is Nothing Then
        MsgBox "This sheet is empty.", vbInformation, "Doc Tools"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Set mapSheet = src.Parent.Worksheets.Add(After:=src)
    On Error Resume Next   ' name may be too long or already taken
    mapSheet.Name = Left$("Map of " & src.Name, 31)
    On Error GoTo 0
    ActiveWindow.DisplayGridlines = True
    With mapSheet.Cells
        .ColumnWidth = 2
        .Font.Size = 8
        .HorizontalAlignment = xlCenter
    End With

    If Not textCells Is Nothing Then
        For Each area In textCells.Areas
            MapStyle mapSheet.Range(area.Address), "T"
        Next area
    End If

    If Not numberCells Is Nothing Then
        For Each area In numberCells.Areas
            MapStyle mapSheet.Range(area.Address), "N"
        Next area
    End If

    ' Formulas are checked one by one: each can be F, L or H.
    If Not formulaCells Is Nothing Then
        For Each cell In formulaCells.Cells
            Set target = mapSheet.Range(cell.Address)
            If FormulaHasHardcode(cell.Formula) Then
                MapStyle target, "H"
                hardcodeCount = hardcodeCount + 1
            ElseIf IsLinkFormula(cell.Formula, links) Then
                MapStyle target, "L"
            Else
                MapStyle target, "F"
            End If
        Next cell
    End If

    ' Key, two columns to the right of the last used column
    keyCol = src.UsedRange.Column + src.UsedRange.Columns.Count + 1
    With mapSheet
        .Cells(1, keyCol).Value = "Key"
        .Cells(1, keyCol).Font.Bold = True
        AddKeyRow mapSheet, 2, keyCol, "N", "Typed number"
        AddKeyRow mapSheet, 3, keyCol, "F", "Formula"
        AddKeyRow mapSheet, 4, keyCol, "L", "Link to another sheet"
        AddKeyRow mapSheet, 5, keyCol, "T", "Text"
        AddKeyRow mapSheet, 6, keyCol, "H", "Number typed inside a formula"
        .Columns(keyCol + 1).ColumnWidth = 30
    End With

    Application.ScreenUpdating = True

    If hardcodeCount > 0 Then
        MsgBox hardcodeCount & " formula(s) have a number typed into them (orange H)." & vbCrLf & _
               "Consider moving each number into its own input cell.", _
               vbInformation, "Doc Tools"
    End If
End Sub

Private Sub MapStyle(rng As Range, code As String)
    rng.Value = code
    Select Case code
        Case "N"
            rng.Interior.Color = HexRGB(INPUT_FILL)
            rng.Font.Color = HexRGB(INPUT_FONT)
        Case "F"
            rng.Interior.Color = HexRGB(MAP_FORMULA_FILL)
            rng.Font.Color = HexRGB(FORMULA_FONT)
        Case "L"
            rng.Interior.Color = HexRGB(MAP_LINK_FILL)
            rng.Font.Color = HexRGB(LINK_FONT)
        Case "T"
            rng.Font.Color = HexRGB(MAP_TEXT_FONT)
        Case "H"
            rng.Interior.Color = HexRGB(MAP_HARDCODE_FILL)
            rng.Font.Color = HexRGB(MAP_HARDCODE_FONT)
            rng.Font.Bold = True
    End Select
End Sub

Private Sub AddKeyRow(ws As Worksheet, r As Long, c As Long, code As String, description As String)
    MapStyle ws.Cells(r, c), code
    With ws.Cells(r, c + 1)
        .Value = description
        .HorizontalAlignment = xlLeft
    End With
End Sub

Private Function FormulaHasHardcode(ByVal f As String) As Boolean
' True when a formula contains a typed number that should probably live in
' its own input cell. Ignored, so it doesn't cry wolf:
'   - digits that are part of a cell reference or name (A1, $B$2, LOG10, Q2Sales)
'   - text in quotes, sheet names in quotes, anything in [brackets]
'   - row ranges like 1:1
'   - the numbers 0, 1, 12 and 100, and powers (^2)
'   - arguments of structural functions such as ROUND(x, 2) or INDEX(r, 3)
    Const STRUCTURAL As String = "|ROUND|ROUNDUP|ROUNDDOWN|MROUND|TRUNC|INT|" & _
        "VLOOKUP|HLOOKUP|XLOOKUP|XMATCH|MATCH|INDEX|OFFSET|" & _
        "LEFT|RIGHT|MID|DATE|EDATE|EOMONTH|WEEKDAY|WORKDAY|NETWORKDAYS|" & _
        "LARGE|SMALL|RANK|RANK.EQ|RANK.AVG|PERCENTILE|PERCENTILE.INC|QUARTILE|QUARTILE.INC|" & _
        "SUBTOTAL|AGGREGATE|TAKE|DROP|SEQUENCE|SORT|SORTBY|CHOOSECOLS|CHOOSEROWS|"

    Dim i As Long, j As Long, n As Long, depth As Long, nest As Long
    Dim ch As String, prevCh As String, prevTok As String, tok As String
    Dim ident As String, fn As String
    Dim stack() As String
    ReDim stack(0 To 16)

    n = Len(f)
    i = 2                      ' skip the leading =
    Do While i <= n
        ch = Mid$(f, i, 1)
        Select Case ch
            Case """"          ' text in quotes ("" is an escaped quote)
                i = i + 1
                Do While i <= n
                    If Mid$(f, i, 1) = """" Then
                        If Mid$(f, i + 1, 1) = """" Then i = i + 1 Else Exit Do
                    End If
                    i = i + 1
                Loop
                ident = ""
            Case "'"           ' quoted sheet name ('' is an escaped quote)
                i = i + 1
                Do While i <= n
                    If Mid$(f, i, 1) = "'" Then
                        If Mid$(f, i + 1, 1) = "'" Then i = i + 1 Else Exit Do
                    End If
                    i = i + 1
                Loop
                ident = ""
            Case "["           ' structured references, external workbooks
                nest = 1
                Do While i < n And nest > 0
                    i = i + 1
                    Select Case Mid$(f, i, 1)
                        Case "[": nest = nest + 1
                        Case "]": nest = nest - 1
                    End Select
                Loop
                ident = ""
            Case "("
                depth = depth + 1
                If depth > UBound(stack) Then ReDim Preserve stack(0 To depth * 2)
                fn = UCase$(ident)
                fn = Replace(Replace(fn, "_XLFN.", ""), "_XLWS.", "")
                stack(depth) = fn
                ident = ""
            Case ")"
                If depth > 0 Then depth = depth - 1
                ident = ""
            Case Else
                If i > 1 Then prevCh = Mid$(f, i - 1, 1) Else prevCh = ""
                If IsDigitStart(f, i) And Not (prevCh Like "[A-Za-z0-9_$.:\]") Then
                    ' a number literal: read all of it
                    j = i
                    Do While j <= n
                        If Not (Mid$(f, j, 1) Like "[0-9.]") Then Exit Do
                        j = j + 1
                    Loop
                    tok = Mid$(f, i, j - i)
                    prevTok = PrevNonSpace(f, i)
                    If Mid$(f, j, 1) = ":" Then
                        ' row range such as 1:5 - not a number
                    ElseIf IsHarmlessNumber(tok) Then
                        ' 0, 1, 12, 100
                    ElseIf prevTok = "^" Then
                        ' a power such as ^2
                    ElseIf (prevTok = "," Or prevTok = "(") And depth > 0 Then
                        If InStr(STRUCTURAL, "|" & stack(depth) & "|") = 0 Then
                            FormulaHasHardcode = True
                            Exit Function
                        End If
                    Else
                        FormulaHasHardcode = True
                        Exit Function
                    End If
                    i = j - 1
                    ident = ""
                ElseIf ch Like "[A-Za-z0-9_.\]" Then
                    ident = ident & ch
                Else
                    ident = ""
                End If
        End Select
        i = i + 1
    Loop
End Function

Private Function IsDigitStart(f As String, i As Long) As Boolean
    Dim ch As String
    ch = Mid$(f, i, 1)
    If ch Like "[0-9]" Then
        IsDigitStart = True
    ElseIf ch = "." Then
        IsDigitStart = (Mid$(f, i + 1, 1) Like "[0-9]")
    End If
End Function

Private Function PrevNonSpace(f As String, i As Long) As String
    Dim k As Long
    For k = i - 1 To 1 Step -1
        If Mid$(f, k, 1) <> " " Then
            PrevNonSpace = Mid$(f, k, 1)
            Exit Function
        End If
    Next k
End Function

Private Function IsHarmlessNumber(tok As String) As Boolean
    Dim v As Double
    v = Val(tok)
    IsHarmlessNumber = (v = 0 Or v = 1 Or v = 12 Or v = 100)
End Function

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
