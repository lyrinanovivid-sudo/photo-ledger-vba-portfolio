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
    StyleNearFarTemplate w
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


' Applies presentation-only changes to the public demo template.
' Keep the 58-row page, 18-row point blocks, E:K values and B:E/H:K photo
' ranges compatible with PhotoManager.PM_Build and PM_Swap.
Private Sub StyleNearFarTemplate(ByVal w As Worksheet)
    Dim y As Long, k As Long, j As Long
    Dim navy As Long, pale As Long, edge As Long
    Dim r As Range

    navy = RGB(30, 90, 130)
    pale = RGB(235, 244, 249)
    edge = RGB(151, 174, 190)

    With w.Range("A1:L58")
        .Interior.Color = RGB(255, 255, 255)
        .Font.Name = "メイリオ"
        .Font.Size = 9
        .Font.Color = RGB(30, 58, 76)
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlNone
    End With
    w.Columns("A").ColumnWidth = 2.5
    w.Columns("B:E").ColumnWidth = 9
    w.Columns("F:G").ColumnWidth = 2
    w.Columns("H:K").ColumnWidth = 9
    w.Columns("L").ColumnWidth = 2.5
    w.Rows("1:58").RowHeight = 12
    w.Rows(1).RowHeight = 24
    w.Rows("56:58").RowHeight = 6

    With w.Range("A1:L1")
        .Interior.Color = navy
        .Font.Color = vbWhite
        .Font.Size = 14
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With

    For k = 0 To 2
        y = 18 * k
        w.Rows(y + 2).RowHeight = 8
        w.Rows(y + 6).RowHeight = 8
        w.Rows(y + 7).RowHeight = 14
        w.Rows((y + 8) & ":" & (y + 19)).RowHeight = 13.5
        For j = 3 To 5
            w.Rows(y + j).RowHeight = 16
            Set r = w.Range(w.Cells(y + j, 2), w.Cells(y + j, 4))
            With r
                .Interior.Color = pale
                .HorizontalAlignment = xlCenter
                .Font.Bold = True
                .Font.Size = 10
                .BorderAround Weight:=xlThin, Color:=edge
            End With
            Set r = w.Range(w.Cells(y + j, 5), w.Cells(y + j, 11))
            With r
                .HorizontalAlignment = xlLeft
                .IndentLevel = 1
                .NumberFormat = "@"
                .Font.Bold = (j = 3)
                .Font.Size = 10
                .BorderAround Weight:=xlThin, Color:=edge
            End With
        Next j

        ' Center the labels across each photo frame without merging new cells.
        Set r = w.Range(w.Cells(y + 7, 2), w.Cells(y + 7, 5))
        StylePhotoCaption r, navy
        Set r = w.Range(w.Cells(y + 7, 8), w.Cells(y + 7, 11))
        StylePhotoCaption r, navy

        ' PM_Build inserts the images into these exact ranges.
        w.Range(w.Cells(y + 8, 2), w.Cells(y + 19, 5)).BorderAround Weight:=xlThin, Color:=edge
        w.Range(w.Cells(y + 8, 8), w.Cells(y + 19, 11)).BorderAround Weight:=xlThin, Color:=edge
    Next k

    With w.PageSetup
        .PrintArea = "$A$1:$L$58"
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .PrintGridlines = False
        .CenterHorizontally = True
        .CenterVertically = True
        .LeftMargin = Application.CentimetersToPoints(1.2)
        .RightMargin = Application.CentimetersToPoints(1.2)
        .TopMargin = Application.CentimetersToPoints(1)
        .BottomMargin = Application.CentimetersToPoints(1)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
End Sub

Private Sub StylePhotoCaption(ByVal r As Range, ByVal navy As Long)
    With r
        .Interior.Color = navy
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenterAcrossSelection
    End With
End Sub

' Optional update for an existing test workbook made by CreateDemoTemplates.
' Never run against the original work template.
Public Sub RefreshDemoPhotoTemplate()
    Dim w As Worksheet
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets("写真")
    If CStr(w.Range("A1").Value) <> "架空の写真台帳" Then
        MsgBox "公開用デモ台紙ではないため変更しません。", vbExclamation
        Exit Sub
    End If
    If w.Shapes.Count > 0 Then
        MsgBox "写真入りの台紙は変更しません。新規の検証用ブックを使用してください。", vbExclamation
        Exit Sub
    End If
    StyleNearFarTemplate w
    MsgBox "デモ台紙の体裁を更新しました。写真割当から写真帳を再作成してください。"
    Exit Sub
Failed:
    MsgBox "デモ台紙の更新エラー：" & Err.Description, vbExclamation
End Sub
