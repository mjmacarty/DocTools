'==============================================================================
' DOC TOOLS ADD-IN
' Formatting and Worksheet Utilities
' Free to use and distribute
'==============================================================================

Option Explicit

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
' FORMATTING
'==============================================================================
Sub FormatAsInput()
'
' Formats cells as Input Values (yellow background)
' Keyboard Shortcut: Ctrl+Shift+I
'
    Selection.Interior.Color = RGB(255, 255, 204)
    Selection.Borders(xlEdgeLeft).LineStyle = xlContinuous
    Selection.Borders(xlEdgeTop).LineStyle = xlContinuous
    Selection.Borders(xlEdgeBottom).LineStyle = xlContinuous
    Selection.Borders(xlEdgeRight).LineStyle = xlContinuous
    If Selection.Columns.Count > 1 Then
        Selection.Borders(xlInsideVertical).LineStyle = xlContinuous
    End If
    If Selection.Rows.Count > 1 Then
        Selection.Borders(xlInsideHorizontal).LineStyle = xlContinuous
    End If
End Sub

Sub FormatAsDecision()
'
' Formats cells as Decision Variables (green background)
' Keyboard Shortcut: Ctrl+Shift+D
'
    Selection.Interior.Color = RGB(142, 217, 115)
    Selection.Borders(xlEdgeLeft).LineStyle = xlContinuous
    Selection.Borders(xlEdgeTop).LineStyle = xlContinuous
    Selection.Borders(xlEdgeBottom).LineStyle = xlContinuous
    Selection.Borders(xlEdgeRight).LineStyle = xlContinuous
    If Selection.Columns.Count > 1 Then
        Selection.Borders(xlInsideVertical).LineStyle = xlContinuous
    End If
    If Selection.Rows.Count > 1 Then
        Selection.Borders(xlInsideHorizontal).LineStyle = xlContinuous
    End If
End Sub

Sub FormatAsOutput()
'
' Formats cells as Output Values (grey background, bold, thick borders)
' Keyboard Shortcut: Ctrl+Shift+O
'
    Selection.Interior.Color = RGB(217, 217, 217)
    Selection.Font.Bold = True
    If Selection.Columns.Count > 1 Then
        Selection.Borders(xlInsideVertical).LineStyle = xlContinuous
    End If
    If Selection.Rows.Count > 1 Then
        Selection.Borders(xlInsideHorizontal).LineStyle = xlContinuous
    End If
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlMedium
    End With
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
    Dim approxHeight As Single

    maxCommentWidth = 300

    If Selection Is Nothing Then Exit Sub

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
			cell.Comment.Visible = Tiue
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
    Dim Row As Integer

    On Error Resume Next
    Set formulacells = Range("A1").SpecialCells(xlFormulas, 23)

    If formulacells Is Nothing Then
        MsgBox "No Formulas."
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Set FormulaSheet = ActiveWorkbook.Worksheets.Add
    FormulaSheet.Name = "Formulas in " & formulacells.Parent.Name

    With FormulaSheet
        Range("A1") = "Address"
        Range("B1") = "Formula"
        Range("C1") = "Value"
        Range("A1:C1").Font.Bold = True
    End With

    Row = 2
    For Each cell In formulacells
        Application.StatusBar = Format((Row - 1) / formulacells.Count, "0%")
        With FormulaSheet
            Cells(Row, 1) = cell.Address(RowAbsolute:=False, ColumnAbsolute:=False)
            Cells(Row, 2) = " " & cell.Formula
            Cells(Row, 3) = cell.Value
            Row = Row + 1
        End With
    Next cell

    FormulaSheet.Columns("A:C").AutoFit
    Application.StatusBar = False
End Sub

Sub QuickMap()
' Creates a colour-coded map of the current sheet:
'   F (red)    = Formula cells
'   T (green)  = Text cells
'   N (yellow) = Number cells
' Source: http://www.j-walk.com/ss/excel/tips/tip28.htm

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub

    Dim formulacells As Range, TextCells As Range, NumberCells As Range
    Dim Area As Range

    On Error Resume Next
    Set formulacells = Range("A1").SpecialCells(xlFormulas, xlNumbers + xlTextValues + xlLogical)
    Set TextCells = Range("A1").SpecialCells(xlConstants, xlTextValues)
    Set NumberCells = Range("A1").SpecialCells(xlConstants, xlNumbers)
    On Error GoTo 0

    Sheets.Add
    With Cells
        .ColumnWidth = 2
        .Font.Size = 8
        .HorizontalAlignment = xlCenter
    End With

    Application.ScreenUpdating = False

    If Not IsEmpty(formulacells) Then
        For Each Area In formulacells.Areas
            With ActiveSheet.Range(Area.Address)
                .Value = "F"
                .Interior.ColorIndex = 3
            End With
        Next Area
    End If

    If Not IsEmpty(TextCells) Then
        For Each Area In TextCells.Areas
            With ActiveSheet.Range(Area.Address)
                .Value = "T"
                .Interior.ColorIndex = 4
            End With
        Next Area
    End If

    If Not IsEmpty(NumberCells) Then
        For Each Area In NumberCells.Areas
            With ActiveSheet.Range(Area.Address)
                .Value = "N"
                .Interior.ColorIndex = 6
            End With
        Next Area
    End If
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
