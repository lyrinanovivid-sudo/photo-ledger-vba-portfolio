Attribute VB_Name = "DemoTemplates"
Option Explicit

' New blank demonstration layouts, not copied from the work workbook.
Public Sub CreateDemoTemplates()
    Dim w As Worksheet, p As Worksheet, y As Long, k As Long, j As Long
    ' Never modify existing templates or work sheets.
    For Each w In ThisWorkbook.Worksheets
        If w.Name = "写真" Or w.Name = "作業写真_台紙" Or w.Name = "点名一覧" Then
            MsgBox "新規の空ブックで実行してください。既存シートは変更しません。", vbExclamation
            Exit Sub
        End If
    Next w
    Set w = ThisWorkbook.Worksheets.Add
    w.Name = "写真"
    w.Columns("A:L").ColumnWidth = 7
    w.Rows("1:58").RowHeight = 12
    w.Range("A1:L58").Font.Name = "メイリオ"
    w.Range("A1:L58").Font.Size = 9
    w.Range("A1:L1").Merge
    w.Range("A1").Value = "架空の写真台帳"
    For k = 0 To 2
        y = 18 * k
        For j = 3 To 5
            w.Range(w.Cells(y + j, 2), w.Cells(y + j, 4)).Merge
            w.Range(w.Cells(y + j, 5), w.Cells(y + j, 11)).Merge
        Next j
        w.Cells(y + 3, 2).Value = "点名"
        w.Cells(y + 4, 2).Value = "種別"
        w.Cells(y + 5, 2).Value = "備考"
        w.Cells(y + 7, 2).Value = "近景"
        w.Cells(y + 7, 8).Value = "遠景"
        w.Range(w.Cells(y + 8, 2), w.Cells(y + 19, 5)).BorderAround xlContinuous
        w.Range(w.Cells(y + 8, 8), w.Cells(y + 19, 11)).BorderAround xlContinuous
    Next k
    With w.PageSetup
        .PrintArea = "$A$1:$L$58"
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    Set p = ThisWorkbook.Worksheets.Add
    p.Name = "点名一覧"
    p.Range("A1").Value = "架空の測量業務"
    p.Range("B2").Value = "画像フォルダパス："
    p.Range("A3:C3").Value = Array("点名", "種別", "備考")
    p.Range("E3").Value = "点名(撮影順)"
    p.Columns("A:E").ColumnWidth = 18
    Set w = ThisWorkbook.Worksheets.Add
    w.Name = "作業写真_台紙"
    w.Columns("A:K").ColumnWidth = 7
    w.Columns("I:J").ColumnWidth = 13
    w.Rows("1:57").RowHeight = 12
    w.Range("A1:K57").Font.Name = "メイリオ"
    For k = 0 To 2
        y = 19 * k
        w.Range(w.Cells(y + 2, 2), w.Cells(y + 19, 7)).BorderAround xlContinuous
        w.Range(w.Cells(y + 2, 9), w.Cells(y + 3, 10)).Merge
        w.Range(w.Cells(y + 4, 9), w.Cells(y + 5, 10)).Merge
        For j = 6 To 19
            w.Range(w.Cells(y + j, 9), w.Cells(y + j, 10)).Merge
        Next j
    Next k
    MsgBox "デモ台紙を作成しました。PM_Setup または SP_Setup を実行してください。"
End Sub
