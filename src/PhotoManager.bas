Attribute VB_Name = "PhotoManager"
Option Explicit

Private Const EDITOR As String = "写真割当"
Private Const GALLERY As String = "写真一覧"
Private Const OUTSHEET As String = "写真帳_出力"
Private Const TEMP As String = "写真帳_作成中"
Private Const FIRST As Long = 7
Private Const MAXPHOTOS As Long = 1000

Private Function ExistsSheet(ByVal nm As String) As Boolean
    Dim w As Worksheet
    On Error Resume Next
    Set w = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    ExistsSheet = Not w Is Nothing
End Function

Private Function Sheet(ByVal nm As String) As Worksheet
    If Not ExistsSheet(nm) Then
        Set Sheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        Sheet.name = nm
    Else
        Set Sheet = ThisWorkbook.Worksheets(nm)
    End If
End Function

Private Function LastPoint() As Long
    Dim c As Long, w As Worksheet
    Set w = ThisWorkbook.Worksheets(EDITOR)
    For c = 1 To 5
        LastPoint = Application.Max(LastPoint, w.Cells(w.rows.count, c).End(xlUp).row)
    Next
    If LastPoint < FIRST Then LastPoint = FIRST - 1
End Function

Private Sub Button(ByVal w As Worksheet, ByVal title As String, ByVal proc As String, ByVal col As Long, ByVal row As Long)
    Dim s As Shape
    Set s = w.Shapes.AddShape(msoShapeRoundedRectangle, w.Cells(row, col).Left, w.Cells(row, col).Top, 145, 25)
    s.name = "PMButton_" & proc
    s.TextFrame.Characters.text = title
    s.TextFrame.Characters.Font.Color = vbWhite
    s.Fill.ForeColor.RGB = RGB(30, 90, 130)
    s.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & proc
    s.Placement = xlFreeFloating
End Sub

Public Sub PM_Setup()
    Dim w As Worksheet, g As Worksheet, i As Long, headers As Variant
    On Error GoTo Failed
    If Not ExistsSheet("写真") Then Err.Raise 5, , "このブックに写真帳のテンプレート「写真」シートが必要です。マクロの取り込み先も確認してください。"
    If ExistsSheet(EDITOR) Then
        PM_Update
        Exit Sub
    End If
    EnsurePointList
    Set w = Sheet(EDITOR): Set g = Sheet(GALLERY)
    w.Cells.Font.name = "メイリオ": w.Cells.Font.Size = 10
    w.Range("A1:I1").Merge: w.Range("A1") = "写真を確認して点名・近景・遠景を指定"
    w.Range("A1").Font.Size = 16: w.rows(1).RowHeight = 30
    w.Range("A2:I2").Merge: w.Range("A2") = "①フォルダ読込 → ②点名と写真IDを修正 → ③プレビュー更新 → ④チェック → ⑤写真帳作成"
    w.Range("A3:I3").Merge: w.Range("A3") = "近景・遠景IDは自由に選択できます。空行の挿入は行全体で行ってください。"
    w.rows("4:5").RowHeight = 30
    Button w, "フォルダ読込", "PM_Load", 1, 4
    Button w, "連番入力", "PM_Number", 3, 4
    Button w, "プレビュー更新", "PM_Preview", 5, 4
    Button w, "割当チェック", "PM_Check", 7, 4
    Button w, "写真帳を作成", "PM_Build", 1, 5
    Button w, "選択点の近遠入替", "PM_Swap", 3, 5
    Button w, "写真一覧を見る", "PM_Gallery", 5, 5
    Button w, "業務名変更", "PM_JobName", 7, 5
    ResetControls w
    headers = Array("点名", "種別", "備考", "近景ID", "遠景ID", "近景プレビュー", "遠景プレビュー", "確認結果", "内部ID")
    For i = 0 To UBound(headers): w.Cells(6, i + 1) = headers(i): Next
    w.Columns("A").ColumnWidth = 23: w.Columns("B").ColumnWidth = 14
    w.Columns("C").ColumnWidth = 22: w.Columns("D:E").ColumnWidth = 11
    w.Columns("F:G").ColumnWidth = 28: w.Columns("H").ColumnWidth = 32
    w.Columns("I").Hidden = True
    w.Range("A6:H6").Interior.Color = RGB(30, 90, 130): w.Range("A6:H6").Font.Color = vbWhite
    w.Range("A6:H6").Font.Bold = True
    g.Cells.Font.name = "メイリオ"
    g.Range("A1:E1").Merge: g.Range("A1") = "写真一覧：IDを「写真割当」の近景・遠景欄に指定"
    g.Range("A2") = "ID": g.Range("B2") = "ファイル名": g.Range("C2") = "写真": g.Range("D2") = "フルパス": g.Range("E2") = "プレビュー状態"
    g.Columns("A").ColumnWidth = 9: g.Columns("B").ColumnWidth = 40
    g.Columns("C").ColumnWidth = 42: g.Columns("D").Hidden = True: g.Columns("E").ColumnWidth = 24
    w.Activate: ActiveWindow.SplitRow = 6: ActiveWindow.FreezePanes = True
    w.Range("A3") = JobTitle()
    MsgBox "導入完了。「フォルダ読込」から開始してください。元の写真・元シートは変更しません。"
    Exit Sub
Failed:
    MsgBox "導入エラー：" & Err.Description
End Sub

Private Function JobTitle() As String
    Dim value As Variant
    If ExistsSheet("点名一覧") Then
        value = ThisWorkbook.Worksheets("点名一覧").Range("A1").value
    ElseIf ExistsSheet(EDITOR) Then
        value = ThisWorkbook.Worksheets(EDITOR).Range("A3").value
    ElseIf ExistsSheet(OUTSHEET) Then
        value = ThisWorkbook.Worksheets(OUTSHEET).Range("A1").value
    Else
        value = ""
    End If
    If Not IsError(value) Then JobTitle = CStr(value)
End Function

Private Sub EnsurePointList()
    Dim title As String, t As Worksheet, w As Worksheet, r As Long, c As Long
    If ExistsSheet("点名一覧") Then Exit Sub
    title = JobTitle()
    Set t = Sheet("点名一覧")
    t.Range("A1").NumberFormat = "@": t.Range("A1").value = title
    t.Range("B2").value = "画像フォルダパス："
    t.Range("A3").value = "点名": t.Range("B3").value = "種別": t.Range("C3").value = "備考"
    t.Range("E3").value = "点名(撮影順)"
    If ExistsSheet(EDITOR) Then
        Set w = ThisWorkbook.Worksheets(EDITOR)
        t.Range("C2").value = w.Range("J2").value
        For r = FIRST To LastPoint
            For c = 1 To 3
                t.Cells(r - FIRST + 4, c).NumberFormat = "@"
                t.Cells(r - FIRST + 4, c).value = w.Cells(r, c).value
            Next
        Next
    End If
End Sub

Public Sub PM_Update()
    Dim w As Worksheet, i As Long
    On Error GoTo Failed
    If Not ExistsSheet(EDITOR) Then
        PM_Setup
        Exit Sub
    End If
    EnsurePointList
    Set w = ThisWorkbook.Worksheets(EDITOR)
    For i = w.Shapes.count To 1 Step -1
        If w.Shapes(i).name = "PMButton_PM_JobName" Then w.Shapes(i).Delete
    Next
    Button w, "業務名変更", "PM_JobName", 7, 5
    ResetControls w
    w.Range("A3") = JobTitle()
    w.Activate
    MsgBox "操作ボタンを更新しました。連番入力と種別一括入力が利用できます。点名・写真割当は保持しています。保存してください。"
    Exit Sub
Failed:
    MsgBox "更新エラー：" & Err.Description & vbCrLf & "マクロの取り込み先ブック：" & ThisWorkbook.name
End Sub

Private Sub ResetControls(ByVal w As Worksheet)
    Dim i As Long
    For i = w.Shapes.count To 1 Step -1
        If w.Shapes(i).name = "PMButton_PM_ResetAll" Or w.Shapes(i).name = "PMButton_PM_Kind" Then w.Shapes(i).Delete
    Next
    Button w, "一括リセット", "PM_ResetAll", 10, 4
    Button w, "種別一括入力", "PM_Kind", 10, 5
    w.Range("J1") = "読み込みフォルダ"
    w.Range("J2:M2").Merge
    w.Range("J2:M2").WrapText = True
    w.rows(2).RowHeight = Application.Max(w.rows(2).RowHeight, 32)
End Sub

Public Sub PM_ResetAll()
    Dim w As Worksheet, t As Worksheet, LastRow As Long, c As Long, i As Long
    Dim alerts As Boolean, screen As Boolean, events As Boolean
    alerts = Application.DisplayAlerts: screen = Application.ScreenUpdating: events = Application.EnableEvents
    On Error GoTo Failed
    If Not ExistsSheet("写真") Then MsgBox "写真テンプレートが見つかりません。消去は行いません。": Exit Sub
    EnsurePointList
    If MsgBox("点名・写真割当、読み込みフォルダ、写真一覧、作成済み写真帳を一括リセットします。" & vbCrLf & _
              "元の写真シートの貼付写真と点名一覧の入力も消します。" & vbCrLf & _
              "業務名・作成ログ・元の写真ファイルは残します。元に戻す操作はできません。" & vbCrLf & _
              "必要な内容は先に別名保存してください。実行しますか？", vbYesNo + vbExclamation + vbDefaultButton2, "一括リセット") <> vbYes Then Exit Sub
    Application.ScreenUpdating = False: Application.EnableEvents = False
    Set w = ThisWorkbook.Worksheets(EDITOR)
    DeletePreviews w, "PMPrev_"
    LastRow = Application.Max(FIRST, w.UsedRange.row + w.UsedRange.rows.count - 1)
    w.Range("A" & FIRST & ":I" & LastRow).ClearContents
    w.Range("J2").MergeArea.ClearContents
    With w.Range("D7:E" & Application.Max(2006, LastRow)).Validation
        .Delete
    End With
    If ExistsSheet(GALLERY) Then
        Set t = ThisWorkbook.Worksheets(GALLERY)
        DeletePreviews t, "PMThumb_"
        LastRow = Application.Max(3, t.UsedRange.row + t.UsedRange.rows.count - 1)
        t.Range("A3:E" & LastRow).ClearContents
    End If
    Set t = ThisWorkbook.Worksheets("点名一覧")
    LastRow = 4
    For c = 1 To 8
        LastRow = Application.Max(LastRow, t.Cells(t.rows.count, c).End(xlUp).row)
    Next
    t.Range("A4:H" & LastRow).ClearContents
    t.Range("C2").ClearContents
    ' The old rename macro writes its first file name in H3.
    t.Range("H3").ClearContents
    Set t = ThisWorkbook.Worksheets("写真")
    For i = t.Shapes.count To 1 Step -1
        If t.Shapes(i).Type = msoPicture Or t.Shapes(i).Type = msoLinkedPicture Then t.Shapes(i).Delete
    Next
    LastRow = t.UsedRange.row + t.UsedRange.rows.count - 1
    If LastRow > 58 Then t.rows("59:" & LastRow).Delete
    t.Calculate
    Application.DisplayAlerts = False
    If ExistsSheet(OUTSHEET) Then ThisWorkbook.Worksheets(OUTSHEET).Delete
    If ExistsSheet(TEMP) Then ThisWorkbook.Worksheets(TEMP).Delete
    On Error Resume Next
    ThisWorkbook.names("PMPhotoIDs").Delete
    On Error GoTo Failed
    w.Activate: w.Range("A7").Select
    Application.DisplayAlerts = alerts: Application.ScreenUpdating = screen: Application.EnableEvents = events
    MsgBox "リセットしました。次のフォルダを読み込めます。業務名・作成ログ・元写真は残しています。"
    Exit Sub
Failed:
    Application.DisplayAlerts = alerts: Application.ScreenUpdating = screen: Application.EnableEvents = events
    MsgBox "リセット中にエラーが発生しました：" & Err.Description & vbCrLf & "一部だけ消去されている可能性があります。入力内容を確認してください。"
End Sub

Public Sub PM_JobName()
    Dim title As Variant, t As Worksheet, page As Long, LastRow As Long
    On Error GoTo Failed
    title = Application.InputBox("全ページに表示する文字を入力してください。「業務名：」も自由に追加・削除できます。空欄にすると見出しを消します。", "業務名を一括変更", JobTitle(), Type:=2)
    If VarType(title) = vbBoolean Then Exit Sub
    title = Trim$(CStr(title))
    If Len(title) > 150 Then MsgBox "業務名は150文字以内で入力してください。": Exit Sub
    EnsurePointList
    With ThisWorkbook.Worksheets("点名一覧").Range("A1")
        .NumberFormat = "@"
        .value = title
    End With
    ThisWorkbook.Worksheets(EDITOR).Range("A3").value = title
    If ExistsSheet("写真") Then ThisWorkbook.Worksheets("写真").Calculate
    If ExistsSheet(OUTSHEET) Then
        Set t = ThisWorkbook.Worksheets(OUTSHEET)
        LastRow = t.UsedRange.row + t.UsedRange.rows.count - 1
        For page = 0 To (LastRow - 1) \ 58
            With t.Cells(page * 58 + 1, 1)
                .NumberFormat = "@"
                .value = title
            End With
        Next
        t.Calculate
    End If
    MsgBox "業務名を変更しました。作成済み写真帳の全ページにも反映しました。保存してください。"
    Exit Sub
Failed:
    MsgBox "業務名変更エラー：" & Err.Description
End Sub

Public Sub PM_Gallery()
    ThisWorkbook.Worksheets(GALLERY).Activate
End Sub

Public Sub PM_Rebind()
    Dim w As Worksheet, s As Shape, proc As String
    For Each w In ThisWorkbook.Worksheets
        For Each s In w.Shapes
            proc = ""
            If Left$(s.name, 9) = "PMButton_" Then proc = Mid$(s.name, 10)
            If Left$(s.name, 6) = "PMOut_" Then proc = "PM_SelectPhoto"
            If proc <> "" Then s.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & proc
        Next
    Next
    MsgBox "ボタンを現在のブック名に設定しました。保存してください。"
End Sub

Private Function IsImage(ByVal name As String) As Boolean
    Dim ext As String
    ext = LCase$(Mid$(name, InStrRev(name, ".") + 1))
    IsImage = (ext = "jpg" Or ext = "jpeg" Or ext = "png" Or ext = "bmp")
End Function

Private Sub DeletePreviews(ByVal w As Worksheet, ByVal prefix As String)
    Dim i As Long
    For i = w.Shapes.count To 1 Step -1
        If Left$(w.Shapes(i).name, Len(prefix)) = prefix Then w.Shapes(i).Delete
    Next
End Sub

Private Sub FitPicture(ByVal w As Worksheet, ByVal path As String, ByVal box As Range, ByVal nm As String)
    Dim s As Shape, ratio As Double
    Set s = w.Shapes.AddPicture(path, msoFalse, msoTrue, box.Left + 3, box.Top + 3, -1, -1)
    s.name = nm: s.LockAspectRatio = msoTrue
    ratio = Application.Min((box.width - 6) / s.width, (box.Height - 6) / s.Height)
    s.width = s.width * ratio
    s.Left = box.Left + (box.width - s.width) / 2
    s.Top = box.Top + (box.Height - s.Height) / 2
    s.Placement = xlMoveAndSize
End Sub

Private Sub SortNames(ByRef names() As String, ByVal count As Long)
    Dim i As Long, j As Long, t As String
    For i = 2 To count
        t = names(i): j = i - 1
        Do While j >= 1
            If StrComp(names(j), t, vbTextCompare) <= 0 Then Exit Do
            names(j + 1) = names(j): j = j - 1
        Loop
        names(j + 1) = t
    Next
End Sub

Public Sub PM_Load()
    Dim dlg As FileDialog, folder As String, fn As String, names() As String
    Dim n As Long, i As Long, r As Long, oldLast As Long, w As Worksheet, g As Worksheet, src As Worksheet
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(EDITOR): Set g = ThisWorkbook.Worksheets(GALLERY)
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    If dlg.Show <> -1 Then Exit Sub
    folder = dlg.SelectedItems(1)
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    ReDim names(1 To MAXPHOTOS)
    fn = Dir$(folder & "*.*")
    Do While fn <> ""
        If IsImage(fn) Then
            n = n + 1
            If n > MAXPHOTOS Then Err.Raise 5, , "一度に読み込める写真は1000枚までです。フォルダを分けてください。"
            names(n) = fn
        End If
        fn = Dir$()
    Loop
    If n = 0 Then MsgBox "対応写真がありません。JPG/JPEG/PNG/BMPを選んでください。": Exit Sub
    If LastPoint >= FIRST Then
        If MsgBox("現在の割当を置き換えます。必要なら先に別名保存してください。続けますか？", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    End If
    EnsurePointList
    SortNames names, n
    Application.ScreenUpdating = False
    w.Range("J2").value = folder
    DeletePreviews w, "PMPrev_": DeletePreviews g, "PMThumb_"
    oldLast = Application.Max(LastPoint, FIRST)
    w.Range("A" & FIRST & ":I" & oldLast).ClearContents
    g.Range("A3:E" & Application.Max(3, g.Cells(g.rows.count, 1).End(xlUp).row)).ClearContents
    Set src = ThisWorkbook.Worksheets("点名一覧")
    For i = 1 To n
        r = i + 2
        g.Cells(r, 1) = i: g.Cells(r, 2) = names(i): g.Cells(r, 4) = folder & names(i)
        g.rows(r).RowHeight = 115
        On Error Resume Next
        Err.Clear
        FitPicture g, folder & names(i), g.Cells(r, 3), "PMThumb_" & i
        If Err.Number <> 0 Then g.Cells(r, 5) = "読込不可：形式・破損を確認"
        Err.Clear
        On Error GoTo Failed
    Next
    For i = 1 To (n + 1) \ 2
        r = FIRST + i - 1
        w.Cells(r, 1).NumberFormat = "@"
        w.Cells(r, 1) = src.Cells(i + 3, 1).value
        w.Cells(r, 2) = src.Cells(i + 3, 2).value
        w.Cells(r, 3) = src.Cells(i + 3, 3).value
        w.Cells(r, 4) = 2 * i - 1
        If 2 * i <= n Then w.Cells(r, 5) = 2 * i
        w.Cells(r, 9) = "P" & Format$(i, "00000")
        w.rows(r).RowHeight = 100
    Next
    ThisWorkbook.names.Add name:="PMPhotoIDs", RefersTo:="='" & GALLERY & "'!$A$3:$A$" & CStr(n + 2)
    With w.Range("D7:E2006").Validation
        .Delete: .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=PMPhotoIDs"
        .IgnoreBlank = True: .InCellDropdown = True: .ShowError = True
    End With
    w.Range("A7:C2006").Interior.Color = RGB(255, 249, 220)
    w.Range("D7:E2006").Interior.Color = RGB(225, 240, 255)
    w.Activate
    PM_Preview
    Application.ScreenUpdating = True
    MsgBox n & "枚をファイル名順で仮割当しました。撮影時刻順ではありません。追加写真がある位置では後続の組合せも確認してください。"
    Exit Sub
Failed:
    Application.ScreenUpdating = True
    MsgBox "読込エラー：" & Err.Description & vbCrLf & "途中まで読み込まれている場合は、再読込してください。"
End Sub

Private Function PhotoPath(ByVal id As Variant) As String
    Dim x As Double, g As Worksheet
    If IsError(id) Then Exit Function
    If Len(Trim$(CStr(id))) = 0 Or Not IsNumeric(id) Then Exit Function
    x = CDbl(id)
    If x < 1 Or x > MAXPHOTOS Or x <> Fix(x) Then Exit Function
    Set g = ThisWorkbook.Worksheets(GALLERY)
    If g.Cells(CLng(x) + 2, 1).value <> x Then Exit Function
    PhotoPath = CStr(g.Cells(CLng(x) + 2, 4).value)
End Function

Public Sub PM_Preview()
    Dim w As Worksheet, r As Long, c As Long, path As String
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(EDITOR)
    Application.ScreenUpdating = False
    DeletePreviews w, "PMPrev_"
    For r = FIRST To LastPoint
        w.rows(r).RowHeight = 100
        For c = 4 To 5
            path = PhotoPath(w.Cells(r, c).value)
            If Len(path) > 0 Then
                If Len(Dir$(path)) > 0 Then
                    On Error Resume Next
                    FitPicture w, path, w.Cells(r, c + 2), "PMPrev_" & r & "_" & c
                    Err.Clear
                    On Error GoTo Failed
                End If
            End If
        Next
    Next
    Application.ScreenUpdating = True
    Exit Sub
Failed:
    Application.ScreenUpdating = True
    MsgBox "プレビュー更新エラー：" & Err.Description
End Sub

Private Function HasPhoto(ByVal w As Worksheet, ByVal r As Long) As Boolean
    Dim c As Long, path As String, id As Variant
    On Error GoTo Done
    For c = 4 To 5
        id = w.Cells(r, c).value
        path = PhotoPath(id)
        If Len(path) > 0 Then
            If Len(Dir$(path)) > 0 Then
                If ThisWorkbook.Worksheets(GALLERY).Cells(CLng(id) + 2, 5).value = "" Then
                    HasPhoto = True
                    Exit Function
                End If
            End If
        End If
    Next
Done:
End Function

Public Sub PM_Number()
    Dim w As Worksheet, prefix As Variant, numberText As Variant, Target As Range
    Dim r As Long, firstRow As Long, endRow As Long, idx As Long, n As Long, i As Long
    Dim startValue As Long, width As Long, text As String, preview As String
    On Error GoTo Failed
    If ActiveSheet.name <> EDITOR Then MsgBox "写真割当で実行してください。": Exit Sub
    Set w = ThisWorkbook.Worksheets(EDITOR)
    endRow = LastPoint
    prefix = Application.InputBox("先頭文字を入力（例：TD.）。不要なら空欄。", "連番入力 1/3", "TD.", Type:=2)
    If VarType(prefix) = vbBoolean Then Exit Sub
    numberText = Application.InputBox("開始する数字を入力してください。1 → 1,2,3 / 001 → 001,002,003 / 054 → 054,055,056", "連番入力 2/3", "001", Type:=2)
    If VarType(numberText) = vbBoolean Then Exit Sub
    text = Trim$(CStr(numberText))
    For i = 0 To 9
        text = Replace(text, ChrW(&HFF10 + i), CStr(i))
    Next
    If Len(text) < 1 Or Len(text) > 9 Or text Like "*[!0-9]*" Then
        MsgBox "数字だけを1～9桁で入力してください（例：1、001）。": Exit Sub
    End If
    width = Len(text): startValue = CLng(text)
    On Error Resume Next
    Set Target = Application.InputBox("開始セルを指定（例：A7）。入力またはマウスで1セル選択してください。開始行以降の写真がある行すべてに入力します。", "連番入力 3/3", "$A$7", Type:=8)
    On Error GoTo Failed
    If Target Is Nothing Then Exit Sub
    If Not (Target.Parent Is w) Then MsgBox "写真割当のセルを指定してください。": Exit Sub
    If Target.Cells.CountLarge <> 1 Then MsgBox "開始セルは1セルだけ指定してください。": Exit Sub
    firstRow = Target.row
    If firstRow < FIRST Or firstRow > endRow Then MsgBox "写真のある範囲の開始セルを指定してください。": Exit Sub
    For r = firstRow To endRow
        If HasPhoto(w, r) Then n = n + 1
    Next
    If n = 0 Then MsgBox "開始行以降に読み込み可能な写真がありません。": Exit Sub
    preview = CStr(prefix) & Format$(startValue, String$(width, "0")) & " ～ " & CStr(prefix) & Format$(startValue + n - 1, String$(width, "0"))
    If MsgBox(preview & vbCrLf & n & "件の点名を上書きします。写真のない行は飛ばし、番号を詰めて入力します。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    For r = firstRow To endRow
        If HasPhoto(w, r) Then
            w.Cells(r, 1).NumberFormat = "@"
            w.Cells(r, 1).value = CStr(prefix) & Format$(startValue + idx, String$(width, "0"))
            idx = idx + 1
        End If
    Next
    MsgBox idx & "件の点名を入力しました。既知点番号などの例外は個別に上書きしてください。作成済み写真帳は再作成してください。"
    Exit Sub
Failed:
    MsgBox "連番入力エラー：" & Err.Description
End Sub

Public Sub PM_Kind()
    Dim w As Worksheet, choice As Variant, kind As Variant, r As Long, n As Long
    On Error GoTo Failed
    If ActiveSheet.name <> EDITOR Then MsgBox "写真割当で実行してください。": Exit Sub
    Set w = ThisWorkbook.Worksheets(EDITOR)
    choice = Application.InputBox("種別を番号で選択してください。" & vbCrLf & "1：金属鋲" & vbCrLf & "2：金属標" & vbCrLf & "3：コンクリート杭" & vbCrLf & "4：その他（文字入力）", "種別一括入力", "1", Type:=2)
    If VarType(choice) = vbBoolean Then Exit Sub
    Select Case Trim$(CStr(choice))
        Case "1", "１": kind = "金属鋲"
        Case "2", "２": kind = "金属標"
        Case "3", "３": kind = "コンクリート杭"
        Case "4", "４"
            kind = Application.InputBox("種別を入力してください。", "その他の種別", Type:=2)
            If VarType(kind) = vbBoolean Then Exit Sub
            kind = Trim$(CStr(kind))
            If Len(kind) = 0 Then MsgBox "種別を入力してください。": Exit Sub
        Case Else
            MsgBox "1～4を選択してください。": Exit Sub
    End Select
    For r = FIRST To LastPoint
        If HasPhoto(w, r) Then n = n + 1
    Next
    If n = 0 Then MsgBox "読み込み可能な写真がありません。": Exit Sub
    If MsgBox("写真がある" & n & "件の種別を「" & kind & "」に上書きします。", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    For r = FIRST To LastPoint
        If HasPhoto(w, r) Then
            w.Cells(r, 2).NumberFormat = "@"
            w.Cells(r, 2).value = CStr(kind)
        End If
    Next
    MsgBox n & "件へ種別を反映しました。例外は個別に修正できます。作成済み写真帳は再作成してください。"
    Exit Sub
Failed:
    MsgBox "種別入力エラー：" & Err.Description
End Sub

Private Sub AddIssue(ByVal w As Worksheet, ByVal r As Long, ByVal msg As String)
    w.Cells(r, 8) = w.Cells(r, 8).value & msg & " / "
End Sub

Private Function Validate(ByRef unused As Long) As Long
    Dim w As Worksheet, g As Worksheet, names As Object, used As Object, r As Long, c As Long
    Dim nm As String, id As String, path As String, rowFirst As Long
    Set w = ThisWorkbook.Worksheets(EDITOR): Set g = ThisWorkbook.Worksheets(GALLERY)
    Set names = CreateObject("Scripting.Dictionary"): names.CompareMode = vbTextCompare
    Set used = CreateObject("Scripting.Dictionary")
    w.Range("H7:H" & Application.Max(FIRST, LastPoint)).ClearContents
    For r = FIRST To LastPoint
        nm = Trim$(CStr(w.Cells(r, 1).value))
        If Application.CountA(w.Range(w.Cells(r, 1), w.Cells(r, 5))) > 0 Then
            If nm = "" Then
                AddIssue w, r, "点名未入力"
            ElseIf names.Exists(nm) Then
                AddIssue w, r, "点名重複": AddIssue w, CLng(names(nm)), "点名重複"
            Else
                names.Add nm, r
            End If
            For c = 4 To 5
                id = Trim$(CStr(w.Cells(r, c).value))
                path = PhotoPath(id)
                If path = "" Then
                    AddIssue w, r, "近景/遠景IDが未指定または無効"
                Else
                    id = CStr(CLng(id))
                    If Len(Dir$(path)) = 0 Then AddIssue w, r, "写真ファイルなし"
                    If g.Cells(CLng(id) + 2, 5).value <> "" Then AddIssue w, r, "写真の読込不可"
                    If used.Exists(id) Then
                        AddIssue w, r, "写真ID " & id & " が重複"
                        AddIssue w, CLng(used(id)), "写真ID " & id & " が重複"
                    Else
                        used.Add id, r
                    End If
                End If
            Next
        End If
    Next
    For r = FIRST To LastPoint
        If Len(w.Cells(r, 8).value) > 0 Then Validate = Validate + 1
    Next
    unused = 0
    For r = 3 To g.Cells(g.rows.count, 1).End(xlUp).row
        If Not used.Exists(CStr(g.Cells(r, 1).value)) Then unused = unused + 1
    Next
End Function

Public Sub PM_Check()
    Dim n As Long, unused As Long
    On Error GoTo Failed
    n = Validate(unused)
    MsgBox "要修正：" & n & "行 / 未使用写真：" & unused & "枚" & vbCrLf & "未使用写真は追加・予備写真として残せます。"
    Exit Sub
Failed:
    MsgBox "確認エラー：" & Err.Description
End Sub

Public Sub PM_Build()
    Dim w As Worksheet, t As Worksheet, src As Worksheet, s As Shape, r As Long, k As Long, n As Long
    Dim page As Long, y As Long, unused As Long, c As Long, id As String, path As String
    Dim start As Double, elapsed As Double, oldAlerts As Boolean, oldScreen As Boolean, calc As XlCalculation
    Dim log As Worksheet, lr As Long, pointID As String
    Dim isPublicDemo As Boolean, templateRow As Long
    oldAlerts = Application.DisplayAlerts: oldScreen = Application.ScreenUpdating: calc = Application.Calculation
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(EDITOR)
    If Validate(unused) > 0 Then MsgBox "写真割当の確認結果を修正してください。": Exit Sub
    For r = FIRST To LastPoint
        If Len(Trim$(CStr(w.Cells(r, 1).value))) > 0 Then n = n + 1
    Next
    If n = 0 Then MsgBox "点名を入力してください。": Exit Sub
    If unused > 0 Then
        If MsgBox("未使用写真が" & unused & "枚あります。予備写真として残し、作成しますか？", vbYesNo) <> vbYes Then Exit Sub
    End If
    If ExistsSheet(OUTSHEET) Then
        If MsgBox("写真帳_出力を作り直します。手作業で加えた編集は失われます。続けますか？", vbYesNo) <> vbYes Then Exit Sub
    End If
    start = Timer: Application.ScreenUpdating = False: Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    If ExistsSheet(TEMP) Then ThisWorkbook.Worksheets(TEMP).Delete
    ThisWorkbook.Worksheets("写真").Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count)
    Set t = ActiveSheet: t.name = TEMP
    For k = t.Shapes.count To 1 Step -1: t.Shapes(k).Delete: Next
    If t.UsedRange.row + t.UsedRange.rows.count - 1 > 58 Then
        t.rows("59:" & t.UsedRange.row + t.UsedRange.rows.count - 1).Delete
    End If
    isPublicDemo = (CStr(ThisWorkbook.Worksheets("写真").Range("A1").Value) = "架空の写真台帳")
    t.Range("A1:L58").Copy
    For page = 2 To (n + 2) \ 3
        t.rows("1:58").Copy Destination:=t.rows((page - 1) * 58 + 1)
        If isPublicDemo Then
            For templateRow = 1 To 58
                t.Rows((page - 1) * 58 + templateRow).RowHeight = t.Rows(templateRow).RowHeight
            Next templateRow
        End If
    Next
    Application.CutCopyMode = False
    k = 0
    For r = FIRST To LastPoint
        If Len(Trim$(CStr(w.Cells(r, 1).value))) > 0 Then
            y = 58 * (k \ 3) + 18 * (k Mod 3)
            t.Cells(y + 3, 5) = w.Cells(r, 1).value
            t.Cells(y + 4, 5) = w.Cells(r, 2).value
            t.Cells(y + 5, 5) = w.Cells(r, 3).value
            pointID = "P" & Format$(r, "00000")
            w.Cells(r, 9) = pointID
            For c = 4 To 5
                path = PhotoPath(w.Cells(r, c).value)
                If c = 4 Then
                    FitPicture t, path, t.Range(t.Cells(y + 8, 2), t.Cells(y + 19, 5)), "PMOut_" & k & "_N"
                Else
                    FitPicture t, path, t.Range(t.Cells(y + 8, 8), t.Cells(y + 19, 11)), "PMOut_" & k & "_F"
                End If
                Set s = t.Shapes(t.Shapes.count)
                s.AlternativeText = "PM|" & pointID & "|" & CStr(k) & "|" & CStr(w.Cells(r, 4).value) & "|" & CStr(w.Cells(r, 5).value)
                s.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!PM_SelectPhoto"
            Next
            k = k + 1
        End If
    Next
    For k = n To ((n + 2) \ 3) * 3 - 1
        y = 58 * (k \ 3) + 18 * (k Mod 3)
        t.Cells(y + 3, 5).MergeArea.ClearContents
        t.Cells(y + 4, 5).MergeArea.ClearContents
        t.Cells(y + 5, 5).MergeArea.ClearContents
    Next
    For page = 0 To (n - 1) \ 3
        t.Cells(page * 58 + 1, 1).NumberFormat = "@"
        t.Cells(page * 58 + 1, 1) = JobTitle()
    Next
    If isPublicDemo Then
        ConfigureDemoPrintLayout t, (n + 2) \ 3
    Else
        t.ResetAllPageBreaks
        For page = 1 To (n - 1) \ 3
            t.HPageBreaks.Add Before:=t.Cells(page * 58 + 1, 1)
        Next
        With t.PageSetup
            .PrintArea = "$A$1:$L$" & ((n + 2) \ 3) * 58
            .PrintTitleRows = "": .PrintTitleColumns = ""
            .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
        End With
    End If
    Button t, "選択点の近遠入替", "PM_Swap", 14, 2
    t.Range("N5") = "写真をクリック、または点名セルを選んで入替。"
    t.Range("N6") = "入力変更後は写真割当から再作成してください。"
    If ExistsSheet(OUTSHEET) Then ThisWorkbook.Worksheets(OUTSHEET).Delete
    t.name = OUTSHEET
    Application.Calculation = calc: t.Calculate
    elapsed = Timer - start: If elapsed < 0 Then elapsed = elapsed + 86400
    Set log = Sheet("写真作成ログ")
    log.Range("A1:F1").value = Array("作成日時", "点数", "貼付枚数", "生成処理秒", "未使用写真", "測定範囲")
    lr = log.Cells(log.rows.count, 1).End(xlUp).row + 1
    log.Cells(lr, 1) = Now: log.Cells(lr, 1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
    log.Cells(lr, 2) = n: log.Cells(lr, 3) = n * 2: log.Cells(lr, 4) = Round(elapsed, 1)
    log.Cells(lr, 5) = unused: log.Cells(lr, 6) = "写真帳生成のみ。点名入力・選択・確認時間を含まない"
    log.Columns("A:F").AutoFit
    t.Activate: t.Range("A1").Select
    Application.DisplayAlerts = oldAlerts: Application.ScreenUpdating = oldScreen
    MsgBox n & "点の写真帳を作成しました。保存と印刷プレビューでの確認を行ってください。"
    Exit Sub
Failed:
    Application.Calculation = calc: Application.DisplayAlerts = oldAlerts: Application.ScreenUpdating = oldScreen
    MsgBox "作成エラー：" & Err.Description & vbCrLf & "作成中シートは未完成です。元の写真シートは変更していません。"
End Sub

Public Sub PM_SelectPhoto()
    Dim s As Shape
    On Error GoTo Failed
    Set s = ActiveSheet.Shapes(CStr(Application.Caller))
    s.TopLeftCell.Select
    Exit Sub
Failed:
    MsgBox "入れ替える点の点名セルを選択してください。"
End Sub

Public Sub PM_Swap()
    Dim w As Worksheet, t As Worksheet, r As Long, k As Long, y As Long, block As Long
    Dim a As Shape, b As Shape, v As Variant, meta As Variant, pointID As String, found As Boolean
    Dim ax As Double, ay As Double, aw As Double, ah As Double, bx As Double, by As Double, bw As Double, bh As Double
    On Error GoTo Failed
    Set w = ThisWorkbook.Worksheets(EDITOR)
    If ActiveSheet.name = EDITOR Then
        r = ActiveCell.row
        If r < FIRST Or r > LastPoint Then MsgBox "入替対象の行を選択してください。": Exit Sub
        v = w.Cells(r, 4).value: w.Cells(r, 4) = w.Cells(r, 5).value: w.Cells(r, 5) = v
        PM_Preview
        MsgBox "割当を入れ替えました。写真帳へ反映するには再作成してください。"
        Exit Sub
    End If
    If ActiveSheet.name <> OUTSHEET Then MsgBox "写真割当または写真帳_出力で対象を選んでください。": Exit Sub
    Set t = ActiveSheet
    If ActiveCell.Column > 12 Then MsgBox "写真か点名セルを選択してから押してください。": Exit Sub
    block = (ActiveCell.row - 1) \ 58
    y = (ActiveCell.row - 1) Mod 58
    If y < 2 Or y >= 56 Then MsgBox "対象点の写真または点名セルを選択してください。": Exit Sub
    k = block * 3 + (y - 2) \ 18
    Set a = t.Shapes("PMOut_" & k & "_N"): Set b = t.Shapes("PMOut_" & k & "_F")
    meta = Split(a.AlternativeText, "|"): pointID = meta(1)
    For r = FIRST To LastPoint
        If w.Cells(r, 9).value = pointID Then found = True: Exit For
    Next
    If Not found Then Err.Raise 5, , "対応する割当行がありません。写真帳を再作成してください。"
    If CStr(w.Cells(r, 1).value) <> CStr(t.Cells(block * 58 + 18 * (k Mod 3) + 3, 5).value) Then Err.Raise 5, , "点名が変更されています。写真帳を再作成してください。"
    If CStr(w.Cells(r, 4).value) <> meta(3) Or CStr(w.Cells(r, 5).value) <> meta(4) Then Err.Raise 5, , "割当が変更されています。写真帳を再作成してください。"
    y = block * 58 + 18 * (k Mod 3)
    ' Move existing embedded pictures; no source file is required.
    ax = a.Left: ay = a.Top: aw = a.width: ah = a.Height
    bx = b.Left: by = b.Top: bw = b.width: bh = b.Height
    PlaceExisting a, t.Range(t.Cells(y + 8, 8), t.Cells(y + 19, 11))
    PlaceExisting b, t.Range(t.Cells(y + 8, 2), t.Cells(y + 19, 5))
    a.name = "PMSwapTemporary"
    b.name = "PMOut_" & k & "_N": a.name = "PMOut_" & k & "_F"
    v = w.Cells(r, 4).value: w.Cells(r, 4) = w.Cells(r, 5).value: w.Cells(r, 5) = v
    a.AlternativeText = "PM|" & pointID & "|" & CStr(k) & "|" & CStr(w.Cells(r, 4).value) & "|" & CStr(w.Cells(r, 5).value)
    b.AlternativeText = a.AlternativeText
    PM_Preview
    t.Activate
    Exit Sub
Failed:
    MsgBox "入替できません：" & Err.Description
End Sub

Private Sub PlaceExisting(ByVal s As Shape, ByVal box As Range)
    Dim ratio As Double
    s.LockAspectRatio = msoTrue
    ratio = Application.Min((box.width - 6) / s.width, (box.Height - 6) / s.Height)
    s.width = s.width * ratio
    s.Left = box.Left + (box.width - s.width) / 2
    s.Top = box.Top + (box.Height - s.Height) / 2
End Sub


' A4 portrait, one 58-row block per page. Numeric Zoom preserves manual page
' breaks and is calculated from both dimensions (points), not a fixed percent.
' Used only with the public demo template; other templates retain their settings.
Private Sub ConfigureDemoPrintLayout(ByVal w As Worksheet, ByVal pageCount As Long)
    Const PAGE_ROWS As Long = 58
    Dim page As Long, h As Double, tallest As Double
    Dim availableW As Double, availableH As Double, printScale As Double
    Dim zoomPercent As Long
    For page = 0 To pageCount - 1
        h = w.Range(w.Cells(page * PAGE_ROWS + 1, 1), w.Cells((page + 1) * PAGE_ROWS, 12)).Height
        If h > tallest Then tallest = h
    Next page
    With w.PageSetup
        .PrintArea = "$A$1:$L$" & pageCount * PAGE_ROWS
        .PrintTitleRows = "": .PrintTitleColumns = ""
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .PrintGridlines = False
        .CenterHorizontally = True
        .CenterVertically = True
        .LeftMargin = Application.CentimetersToPoints(1)
        .RightMargin = Application.CentimetersToPoints(1)
        .TopMargin = Application.CentimetersToPoints(1)
        .BottomMargin = Application.CentimetersToPoints(1)
        .HeaderMargin = Application.CentimetersToPoints(0.5)
        .FooterMargin = Application.CentimetersToPoints(0.5)
        ' Extra 10pt allowance for printer and rounding differences.
        availableW = Application.CentimetersToPoints(21) - .LeftMargin - .RightMargin - 10
        availableH = Application.CentimetersToPoints(29.7) - .TopMargin - .BottomMargin - 10
        printScale = Application.Min(availableW / w.Range("A1:L58").Width, availableH / tallest)
        zoomPercent = CLng(Int(printScale * 100))
        .Zoom = Application.Max(10, Application.Min(400, zoomPercent))
    End With
    w.ResetAllPageBreaks
    For page = 1 To pageCount - 1
        w.HPageBreaks.Add Before:=w.Cells(page * PAGE_ROWS + 1, 1)
    Next page
End Sub
