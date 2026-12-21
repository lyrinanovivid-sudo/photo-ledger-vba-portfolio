Attribute VB_Name = "SinglePhotoManager"
Option Explicit
Private Const ED As String = "作業写真割当"
Private Const TP As String = "作業写真_台紙"
Private Const OP As String = "作業写真_出力"
Private Const TMP As String = "作業写真_作成中"
Private Const GAL As String = "作業写真一覧"
Private Const FR As Long = 7

Private Function HasSheet(ByVal nm As String) As Boolean
    Dim w As Worksheet
    On Error Resume Next
    Set w = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    HasSheet = Not w Is Nothing
End Function

Private Function MakeSheet(ByVal nm As String) As Worksheet
    If Not HasSheet(nm) Then
        Set MakeSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        MakeSheet.name = nm
    Else
        Set MakeSheet = ThisWorkbook.Worksheets(nm)
    End If
End Function

Private Sub Btn(ByVal w As Worksheet, ByVal title As String, ByVal proc As String, ByVal col As Long, ByVal row As Long)
    Dim s As Shape
    On Error Resume Next
    w.Shapes("SPButton_" & proc).Delete
    On Error GoTo 0
    Set s = w.Shapes.AddShape(msoShapeRoundedRectangle, w.Cells(row, col).Left, w.Cells(row, col).Top, 140, 25)
    s.name = "SPButton_" & proc: s.TextFrame.Characters.text = title
    s.Fill.ForeColor.RGB = RGB(35, 100, 80): s.TextFrame.Characters.Font.Color = vbWhite
    s.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & proc
    s.Placement = xlFreeFloating
End Sub

Public Sub SP_Setup()
    Dim w As Worksheet, g As Worksheet, i As Long, headers As Variant
    On Error GoTo Failed
    If Not HasSheet(TP) Then
        MsgBox "添付「作業写真.xlsm」の「貼付け用」シートを、このブックへコピーし「作業写真_台紙」に変更してください。"
        Exit Sub
    End If
    If Not HasSheet(ED) Then
        Set w = MakeSheet(ED): Set g = MakeSheet(GAL)
        w.Cells.Font.name = "メイリオ": w.Cells.Font.Size = 10
        w.Range("A1:F1").Merge: w.Range("A1") = "作業写真：独立した写真を1ページに縦3段で配置"
        w.Range("A1").Font.Size = 15: w.rows(1).RowHeight = 30
        w.Range("A2:F2").Merge: w.Range("A2") = "読込→説明・備考と写真IDを入力→確認→作成。行の順番が掲載順です。"
        w.Range("A3") = "業務名": w.Range("B3:D3").Merge
        w.Range("G1") = "読み込みフォルダ": w.Range("G2:K2").Merge
        headers = Array("写真ID", "作業名", "作業内容・備考", "プレビュー", "確認結果", "写真番号（任意）")
        For i = 0 To 5: w.Cells(6, i + 1) = headers(i): Next
        w.Columns("A").ColumnWidth = 12: w.Columns("B:C").ColumnWidth = 30
        w.Columns("D").ColumnWidth = 38: w.Columns("E").ColumnWidth = 27: w.Columns("F").ColumnWidth = 18
        w.Range("A6:F6").Interior.Color = RGB(35, 100, 80): w.Range("A6:F6").Font.Color = vbWhite
        w.Range("B7:C2006").WrapText = True: w.Range("B7:C2006").Interior.Color = RGB(255, 249, 220)
        w.Range("A7:A2006").Interior.Color = RGB(225, 240, 255)
        g.Range("A1:D1").value = Array("ID", "ファイル名", "フルパス", "読込状態")
        g.Columns("A").ColumnWidth = 10: g.Columns("B").ColumnWidth = 40: g.Columns("C").Hidden = True
        w.Activate: ActiveWindow.SplitRow = 6: ActiveWindow.FreezePanes = True
    Else
        Set w = ThisWorkbook.Worksheets(ED)
    End If
    Btn w, "フォルダ読込", "SP_Load", 1, 4
    Btn w, "プレビュー更新", "SP_Preview", 2, 4
    Btn w, "写真帳作成", "SP_Build", 3, 4
    Btn w, "業務名変更", "SP_Title", 5, 4
    Btn w, "一括リセット", "SP_Reset", 5, 5
    Btn w, "説明を一括入力", "SP_Caption", 2, 5
    SP_Layout
    w.Activate
    MsgBox "作業写真版を準備しました。近景・遠景版は変更していません。保存してください。"
    Exit Sub
Failed:
    MsgBox "作業写真版の導入エラー：" & Err.Description
End Sub

Private Function LastRow() As Long
    Dim w As Worksheet, c As Long
    Set w = ThisWorkbook.Worksheets(ED)
    LastRow = FR - 1
    For c = 1 To 3
        LastRow = Application.Max(LastRow, w.Cells(w.rows.count, c).End(xlUp).row)
    Next
End Function

Private Function PathOf(ByVal id As Variant) As String
    Dim x As Double, g As Worksheet
    If IsError(id) Then Exit Function
    If Not IsNumeric(id) Then Exit Function
    x = CDbl(id)
    If x < 1 Or x > 1000 Or x <> Fix(x) Then Exit Function
    Set g = ThisWorkbook.Worksheets(GAL)
    If g.Cells(CLng(x) + 1, 1).value = x Then PathOf = CStr(g.Cells(CLng(x) + 1, 3).value)
End Function

Private Sub Pic(ByVal w As Worksheet, ByVal path As String, ByVal box As Range, ByVal nm As String)
    Dim s As Shape, f As Double
    Set s = w.Shapes.AddPicture(path, msoFalse, msoTrue, box.Left + 3, box.Top + 3, -1, -1)
    s.name = nm: s.LockAspectRatio = msoTrue
    f = Application.Min((box.width - 6) / s.width, (box.Height - 6) / s.Height)
    s.width = s.width * f
    s.Left = box.Left + (box.width - s.width) / 2: s.Top = box.Top + (box.Height - s.Height) / 2
    s.Placement = xlMoveAndSize
End Sub

Private Sub ClearPics(ByVal w As Worksheet)
    Dim i As Long
    For i = w.Shapes.count To 1 Step -1
        If Left$(w.Shapes(i).name, 6) = "SPPic_" Then w.Shapes(i).Delete
    Next
End Sub

Public Sub SP_Load()
    Dim w As Worksheet, g As Worksheet, dlg As FileDialog, folder As String, fn As String, ext As String
    Dim a(1 To 1000) As String, n As Long, i As Long, j As Long, tempName As String
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(ED): Set g = ThisWorkbook.Worksheets(GAL)
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    If dlg.Show <> -1 Then Exit Sub
    folder = dlg.SelectedItems(1) & "\": fn = Dir$(folder & "*.*")
    Do While fn <> ""
        ext = LCase$(Mid$(fn, InStrRev(fn, ".") + 1))
        If ext = "jpg" Or ext = "jpeg" Or ext = "png" Or ext = "bmp" Then
            n = n + 1
            If n > 1000 Then Err.Raise 5, , "1000枚以内のフォルダを選択してください。"
            a(n) = fn
        End If
        fn = Dir$()
    Loop
    If n = 0 Then MsgBox "対象写真がありません。": Exit Sub
    If LastRow >= FR Then
        If MsgBox("現在の作業写真割当を置き換えますか？", vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    End If
    For i = 2 To n
        tempName = a(i): j = i - 1
        Do While j >= 1
            If StrComp(a(j), tempName, vbTextCompare) <= 0 Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = tempName
    Next
    ClearPics w
    w.Range("A7:F" & Application.Max(7, LastRow)).ClearContents
    g.Range("A2:D" & Application.Max(2, g.Cells(g.rows.count, 1).End(xlUp).row)).ClearContents
    w.Range("G2").value = folder
    For i = 1 To n
        g.Cells(i + 1, 1) = i: g.Cells(i + 1, 2) = a(i): g.Cells(i + 1, 3) = folder & a(i)
        w.Cells(i + FR - 1, 1) = i
    Next
    ThisWorkbook.names.Add name:="SPPhotoIDs", RefersTo:="='" & GAL & "'!$A$2:$A$" & CStr(n + 1)
    With w.Range("A7:A2006").Validation
        .Delete: .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=SPPhotoIDs"
        .IgnoreBlank = True: .InCellDropdown = True: .ShowError = True
    End With
    SP_Preview
    MsgBox n & "枚をファイル名順に読み込みました。撮影時刻順ではありません。"
    Exit Sub
Failed:
    MsgBox "読込エラー：" & Err.Description
End Sub

Public Sub SP_Preview()
    Dim w As Worksheet, r As Long, path As String, detail As String
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(ED)
    Application.ScreenUpdating = False: ClearPics w
    For r = FR To LastRow
        w.rows(r).RowHeight = 115: w.Cells(r, 5).ClearContents
        path = PathOf(w.Cells(r, 1).value)
        If path <> "" Then
            On Error Resume Next
            Err.Clear
            Pic w, path, w.Cells(r, 4), "SPPic_" & r
            detail = Err.Description
            On Error GoTo Failed
            If detail <> "" Then w.Cells(r, 5) = "画像読込不可：" & detail
        ElseIf Application.CountA(w.Range(w.Cells(r, 1), w.Cells(r, 3))) > 0 Then
            w.Cells(r, 5) = "写真IDが空欄または無効"
        End If
    Next
    Application.ScreenUpdating = True
    Exit Sub
Failed:
    Application.ScreenUpdating = True: MsgBox "プレビューエラー：" & Err.Description
End Sub

Public Sub SP_Caption()
    Dim v As Variant, w As Worksheet, r As Long, n As Long
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(ED)
    v = Application.InputBox("写真がある行すべてに入れる説明を入力してください。", "説明の一括入力", Type:=2)
    If VarType(v) = vbBoolean Then Exit Sub
    If MsgBox("写真がある行の説明を上書きしますか？", vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    For r = FR To LastRow
        If PathOf(w.Cells(r, 1).value) <> "" Then
            w.Cells(r, 2).NumberFormat = "@": w.Cells(r, 2).value = CStr(v): n = n + 1
        End If
    Next
    MsgBox n & "件へ入力しました。写真帳は再作成してください。"
    Exit Sub
Failed:
    MsgBox Err.Description
End Sub

Public Sub SP_Title()
    Dim v As Variant, w As Worksheet
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(ED)
    v = Application.InputBox("全ページの上余白に表示する業務名。空欄で非表示。", "業務名変更", w.Range("B3").value, Type:=2)
    If VarType(v) = vbBoolean Then Exit Sub
    w.Range("B3").NumberFormat = "@": w.Range("B3").value = CStr(v)
    If HasSheet(OP) Then ThisWorkbook.Worksheets(OP).PageSetup.CenterHeader = Replace(CStr(v), "&", "&&")
    Exit Sub
Failed:
    MsgBox "業務名変更エラー：" & Err.Description
End Sub

Public Sub SP_Build()
    Dim w As Worksheet, t As Worksheet, r As Long, n As Long, k As Long, page As Long, y As Long, i As Long
    Dim path As String, used As Object, id As String, invalid As Long
    Dim contentLines As Collection, firstLine As Long
    Dim alerts As Boolean, screen As Boolean
    alerts = Application.DisplayAlerts: screen = Application.ScreenUpdating
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(ED)
    If Not HasSheet(TP) Then Err.Raise 5, , "作業写真_台紙シートをコピーしてください。"
    firstLine = DetailStart()
    SP_Preview
    Set used = CreateObject("Scripting.Dictionary")
    For r = FR To LastRow
        If Application.CountA(w.Range(w.Cells(r, 1), w.Cells(r, 3))) > 0 Then
            If w.Cells(r, 5).value <> "" Then invalid = invalid + 1
            Set contentLines = NoteLines(CStr(w.Cells(r, 3).value))
            If firstLine + contentLines.count - 1 > 14 Then
                w.Cells(r, 5) = "作業内容が表示行から収まりません": invalid = invalid + 1
            End If
            path = PathOf(w.Cells(r, 1).value)
            If path <> "" Then
                id = CStr(CLng(w.Cells(r, 1).value))
                If used.Exists(id) Then
                    w.Cells(r, 5) = "写真IDが重複": invalid = invalid + 1
                Else
                    used.Add id, r
                End If
                n = n + 1
            End If
        End If
    Next
    If invalid > 0 Then MsgBox "確認結果のエラーを修正してください。": Exit Sub
    If n = 0 Then MsgBox "写真を読み込んでください。": Exit Sub
    If HasSheet(OP) Then
        If MsgBox("作業写真_出力を作り直しますか？手作業の編集は失われます。", vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    End If
    Application.ScreenUpdating = False: Application.DisplayAlerts = False
    If HasSheet(TMP) Then ThisWorkbook.Worksheets(TMP).Delete
    ThisWorkbook.Worksheets(TP).Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count)
    Set t = ActiveSheet: t.name = TMP
    For i = t.Shapes.count To 1 Step -1: t.Shapes(i).Delete: Next
    If t.UsedRange.row + t.UsedRange.rows.count - 1 > 57 Then t.rows("58:" & t.UsedRange.row + t.UsedRange.rows.count - 1).Delete
    ' Each independent photo occupies 19 rows. Three photos make a 57-row page.
    For k = 0 To 2
        y = k * 19
        t.Range(t.Cells(y + 2, 2), t.Cells(y + 19, 7)).ClearContents
        t.Range(t.Cells(y + 2, 9), t.Cells(y + 19, 10)).ClearContents
        t.Range(t.Cells(y + 6, 9), t.Cells(y + 19, 10)).UnMerge
        For i = 6 To 19
            t.Range(t.Cells(y + i, 9), t.Cells(y + i, 10)).Merge
        Next
        With t.Range(t.Cells(y + 2, 9), t.Cells(y + 3, 10))
            .Interior.Color = RGB(128, 128, 128)
            .Font.Color = vbWhite: .Font.Bold = True: .Font.Size = 16
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
        With t.Range(t.Cells(y + 4, 9), t.Cells(y + 5, 10))
            .Font.Color = vbBlack: .Font.Size = 11: .Font.Bold = False
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        End With
        With t.Range(t.Cells(y + 6, 9), t.Cells(y + 19, 10))
            .Font.Color = vbBlack: .Font.Size = 11: .Font.Bold = False
            .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
            .Borders(xlInsideHorizontal).LineStyle = xlDash
            .Borders(xlEdgeLeft).LineStyle = xlContinuous
            .Borders(xlEdgeRight).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
        End With
    Next
    For page = 2 To (n + 2) \ 3
        t.rows("1:57").Copy Destination:=t.rows((page - 1) * 57 + 1)
    Next
    Application.CutCopyMode = False: k = 0
    For r = FR To LastRow
        path = PathOf(w.Cells(r, 1).value)
        If path <> "" Then
            y = 19 * k
            Pic t, path, t.Range(t.Cells(y + 2, 2), t.Cells(y + 19, 7)), "SPPic_" & k
            With t.Cells(y + 2, 9)
                .NumberFormat = "@"
                If Len(CStr(w.Cells(r, 6).value)) > 0 Then .value = w.Cells(r, 6).value Else .value = CStr((k Mod 3) + 1)
            End With
            t.Cells(y + 4, 9).NumberFormat = "@": t.Cells(y + 4, 9).value = w.Cells(r, 2).value
            t.Cells(y + 4, 9).MergeArea.WrapText = True
            WriteDetails t, y, CStr(w.Cells(r, 3).value)
            k = k + 1
        End If
    Next
    t.ResetAllPageBreaks
    For page = 1 To (n - 1) \ 3
        t.HPageBreaks.Add Before:=t.Cells(page * 57 + 1, 1)
    Next
    With t.PageSetup
        .PrintArea = "$A$1:$K$" & ((n + 2) \ 3) * 57
        .PrintTitleRows = "": .PrintTitleColumns = ""
        .CenterHeader = Replace(CStr(w.Range("B3").value), "&", "&&")
        .PaperSize = xlPaperA4: .Orientation = xlPortrait
        .LeftMargin = Application.CentimetersToPoints(2)
        .RightMargin = Application.CentimetersToPoints(1)
        .TopMargin = Application.CentimetersToPoints(2.5)
        .BottomMargin = Application.CentimetersToPoints(2.5)
        .Zoom = 99: .CenterHorizontally = False
    End With
    If HasSheet(OP) Then ThisWorkbook.Worksheets(OP).Delete
    t.name = OP: t.Calculate: t.Range("A1").Select
    Application.DisplayAlerts = alerts: Application.ScreenUpdating = screen
    MsgBox n & "枚の写真帳を作成しました。印刷プレビューで縦3段の配置を確認して保存してください。"
    Exit Sub
Failed:
    Application.DisplayAlerts = alerts: Application.ScreenUpdating = screen
    MsgBox "作成エラー：" & Err.Description & vbCrLf & "作成中シートは未完成です。"
End Sub

Public Sub SP_Reset()
    Dim w As Worksheet, g As Worksheet, alerts As Boolean
    alerts = Application.DisplayAlerts
    On Error GoTo Failed
    If MsgBox("作業写真版の写真割当・説明・一覧・読込フォルダ・出力を消します。業務名、台紙、元写真、近景遠景版は残します。実行しますか？", vbYesNo + vbExclamation + vbDefaultButton2) <> vbYes Then Exit Sub
    Set w = ThisWorkbook.Worksheets(ED): Set g = ThisWorkbook.Worksheets(GAL)
    ClearPics w: w.Range("A7:F" & Application.Max(7, LastRow)).ClearContents
    w.Range("G2").MergeArea.ClearContents
    w.Range("A7:A2006").Validation.Delete
    g.Range("A2:D" & Application.Max(2, g.Cells(g.rows.count, 1).End(xlUp).row)).ClearContents
    Application.DisplayAlerts = False
    If HasSheet(OP) Then ThisWorkbook.Worksheets(OP).Delete
    If HasSheet(TMP) Then ThisWorkbook.Worksheets(TMP).Delete
    On Error Resume Next
    ThisWorkbook.names("SPPhotoIDs").Delete
    On Error GoTo Failed
    Application.DisplayAlerts = alerts
    MsgBox "作業写真版をリセットしました。"
    Exit Sub
Failed:
    Application.DisplayAlerts = alerts: MsgBox "リセットエラー：" & Err.Description
End Sub

Public Sub SP_Rebind()
    Dim w As Worksheet, s As Shape
    For Each w In ThisWorkbook.Worksheets
        For Each s In w.Shapes
            If Left$(s.name, 9) = "SPButton_" Then s.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & Mid$(s.name, 10)
        Next
    Next
    MsgBox "作業写真版のボタンを現在のブック名に設定しました。保存してください。"
End Sub

Public Sub SP_Layout()
    Dim w As Worksheet, s As Shape, names As Variant, titles As Variant, i As Long
    If Not HasSheet(ED) Then MsgBox "先にSP_Setupを実行してください。": Exit Sub
    Set w = ThisWorkbook.Worksheets(ED)
    names = Array("SP_Load", "SP_Preview", "SP_Build", "SP_Title", "SP_Caption", "SP_Details", "SP_DetailRow", "SP_Reset")
    titles = Array("フォルダ読込", "プレビュー更新", "写真帳作成", "業務名変更", "作業名を一括入力", "作業内容を一括入力", "内容の表示行", "一括リセット")
    w.rows("4:5").RowHeight = 34
    For i = 0 To UBound(names)
        Btn w, CStr(titles(i)), CStr(names(i)), 1, 4
        Set s = w.Shapes("SPButton_" & names(i))
        s.Left = w.Range("A4").Left + (i Mod 4) * 160 + 4
        s.Top = w.Cells(4 + i \ 4, 1).Top + 4
        s.width = 148: s.Height = 26
    Next
    w.Range("A6").value = "写真ID": w.Range("B6").value = "作業名"
    w.Range("C6").value = "作業内容・備考": w.Range("D6").value = "プレビュー"
    w.Range("E6").value = "確認結果": w.Range("F6").value = "写真番号（任意）"
    w.Columns("A").ColumnWidth = 12: w.Columns("B").ColumnWidth = 28
    w.Columns("C").ColumnWidth = 32: w.Columns("D").ColumnWidth = 38
    w.Columns("E").ColumnWidth = 27: w.Columns("F").ColumnWidth = 20
    w.rows(1).RowHeight = 30: w.rows(2).RowHeight = 30: w.rows(3).RowHeight = 26
    w.Range("A2:F2").WrapText = True
    w.Range("G2:K2").WrapText = True
    w.Range("B3:D3").Interior.Color = RGB(255, 249, 220)
    w.Columns("G").ColumnWidth = 18
    w.Range("G3").value = "内容表示行（1～14）"
    If Len(CStr(w.Range("H3").value)) = 0 Then w.Range("H3").value = 1
    w.Range("H3").Interior.Color = RGB(255, 249, 220)
    With w.Range("H3").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="1", Formula2:="14"
        .ShowError = True: .IgnoreBlank = False
    End With
    w.Range("B7:C2006").WrapText = True
    w.Range("A6:F6").Font.Bold = True
    w.Range("A6:F6").Interior.Color = RGB(35, 100, 80): w.Range("A6:F6").Font.Color = vbWhite
End Sub

Private Function DetailStart() As Long
    Dim v As Variant
    v = ThisWorkbook.Worksheets(ED).Range("H3").value
    If IsError(v) Then Err.Raise 5, , "内容表示行には1～14を指定してください。"
    If Len(CStr(v)) = 0 Then v = 1
    If Not IsNumeric(v) Then Err.Raise 5, , "内容表示行には1～14を指定してください。"
    If CDbl(v) < 1 Or CDbl(v) > 14 Or CDbl(v) <> Fix(CDbl(v)) Then Err.Raise 5, , "内容表示行には1～14の整数を指定してください。"
    DetailStart = CLng(v)
End Function

Private Function NoteLines(ByVal text As String) As Collection
    Dim chunks As Collection, part As Variant, segment As String, ch As String
    Dim i As Long, units As Long, cost As Long
    Set chunks = New Collection
    text = Replace(Replace(text, vbCrLf, vbLf), vbCr, vbLf)
    For Each part In Split(text, vbLf)
        segment = "": units = 0
        For i = 1 To Len(CStr(part))
            ch = Mid$(CStr(part), i, 1)
            If AscW(ch) >= 0 And AscW(ch) < 128 Then cost = 1 Else cost = 2
            If units + cost > 24 Then
                chunks.Add segment: segment = "": units = 0
            End If
            segment = segment & ch: units = units + cost
        Next
        chunks.Add segment
    Next
    Set NoteLines = chunks
End Function

Private Sub WriteDetails(ByVal w As Worksheet, ByVal offset As Long, ByVal text As String)
    Dim chunks As Collection, idx As Long, start As Long
    start = DetailStart(): Set chunks = NoteLines(text)
    If start + chunks.count - 1 > 14 Then Err.Raise 5, , "指定した表示行から作業内容が収まりません。"
    For idx = 1 To chunks.count
        w.Cells(offset + 4 + start + idx, 9).NumberFormat = "@"
        w.Cells(offset + 4 + start + idx, 9).value = chunks(idx)
    Next
End Sub

Public Sub SP_Details()
    Dim w As Worksheet, v As Variant, r As Long, n As Long, path As String
    Dim chunks As Collection, start As Long
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(ED)
    v = Application.InputBox("写真がある行すべての「作業内容・備考」へ入力する文字を指定してください（255文字未満）。", "作業内容・備考の一括入力", Type:=2)
    If VarType(v) = vbBoolean Then Exit Sub
    start = DetailStart(): Set chunks = NoteLines(CStr(v))
    If start + chunks.count - 1 > 14 Then
        MsgBox "表示行" & start & "からは収まりません。表示行を上にするか、内容を短くしてください。": Exit Sub
    End If
    For r = FR To LastRow
        path = PathOf(w.Cells(r, 1).value)
        If Len(path) > 0 Then
            If Len(Dir$(path)) > 0 Then n = n + 1
        End If
    Next
    If n = 0 Then MsgBox "写真がある行がありません。": Exit Sub
    If MsgBox(n & "件の作業内容・備考を上書きします。表示開始は罫線欄の上から" & start & "行目です。続けますか？", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    For r = FR To LastRow
        path = PathOf(w.Cells(r, 1).value)
        If Len(path) > 0 Then
            If Len(Dir$(path)) > 0 Then
                w.Cells(r, 3).NumberFormat = "@": w.Cells(r, 3).value = CStr(v)
            End If
        End If
    Next
    MsgBox "作業内容・備考を入力しました。写真帳を再作成すると反映されます。"
    Exit Sub
Failed:
    MsgBox "一括入力エラー：" & Err.Description
End Sub

Public Sub SP_DetailRow()
    Dim w As Worksheet, v As Variant
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(ED)
    v = Application.InputBox("写真右側の罫線欄で、上から何行目に作業内容・備考を表示しますか？（1～14）番号・作業名欄は数えません。", "内容の表示開始行", DetailStart(), Type:=1)
    If VarType(v) = vbBoolean Then Exit Sub
    If v < 1 Or v > 14 Or v <> Fix(v) Then MsgBox "1～14の整数で指定してください。": Exit Sub
    w.Range("H3").value = CLng(v)
    MsgBox "全写真共通で上から" & v & "行目から表示します。写真帳を再作成してください。"
    Exit Sub
Failed:
    MsgBox "表示行の設定エラー：" & Err.Description
End Sub
