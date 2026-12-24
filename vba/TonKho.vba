Option Explicit

'==============================================================
' TinhTonKho    : tinh ton hom nay va so voi lan truoc do
' LocTui        : chi chon lai loai tui (状況), khong doc lai du lieu
' NapFileHomQua : nap file cu (hom qua) de co so lieu so sanh
'==============================================================

' ---- CAI DAT: sua o day neu ten cot trong file khac ----
Private Const H_ATTR As String = "属性"
Private Const H_SIZE As String = "寸法"
Private Const H_LOT As String = "ロット番号"
Private Const H_STAT As String = "状況"
Private Const KEEP_DAYS As Long = 60             ' so ngay giu lich su

Private Const SH_SUM As String = "集計"
Private Const SH_HIS As String = "履歴"
Private Const SH_DUP As String = "重複"
Private Const SH_LST As String = "在庫一覧"

Private mDup As Variant                          ' cac dong trung bi bo qua
Private mDupN As Long
Private mSel(3 To 7) As Boolean                  ' tui duoc chon 

Public Sub TinhTonKho()
    Dim ws As Worksheet, wb As Workbook, dat As Variant, n As Long
    Dim hr As Long, c(1 To 4) As Long

    Set ws = FindDataSheet(ThisWorkbook, hr, c)
    If ws Is Nothing Then
        Set wb = PickBook("今日のファイルを選択")
        If wb Is Nothing Then Exit Sub
        Set ws = FindDataSheet(wb, hr, c)
    End If
    If ws Is Nothing Then
        wb.Close False
        MsgBox "見出し（属性・寸法・ロット番号・状況）が見つかりません。", vbExclamation
        Exit Sub
    End If

    n = ReadData(ws, hr, c, dat)
    If Not wb Is Nothing Then wb.Close False
    If n = 0 Then
        MsgBox "データがありません。", vbExclamation
        Exit Sub
    End If
    SaveHistory Date, dat, n
    WriteDup Date
    If ChonTui() Then MakeReport Date
End Sub

Public Sub LocTui()
    Dim h As Worksheet, m As Double
    Set h = GetSheet(SH_HIS)
    m = Application.WorksheetFunction.Max(h.Range("A:A"))
    If m = 0 Then
        MsgBox "先に TinhTonKho を実行してください。", vbExclamation
        Exit Sub
    End If
    If ChonTui() Then MakeReport CDate(m)
End Sub

Private Function ChonTui() As Boolean
    Dim w As Worksheet, i As Long, any1 As Boolean
    Set w = GetSheet("メニュー")
    If w.Shapes.Count = 0 Then
        TaoMenu
        MsgBox "メニューを作成しました。状況を選んでからもう一度実行してください。"
        Exit Function
    End If
    For i = 1 To 5
        mSel(i + 2) = (w.Shapes("tui" & i).AlternativeText = "1")
        If mSel(i + 2) Then any1 = True
    Next i
    If Not any1 Then
        MsgBox "状況を1つ以上選択してください。", vbExclamation
        Exit Function
    End If
    ChonTui = True
End Function

Private Function SelText() As String
    Dim i As Long, nm As Variant
    nm = Array("外部倉庫", "中国", "台湾", "空", "その他")
    For i = 0 To 4
        If mSel(i + 3) Then
            If SelText <> "" Then SelText = SelText & "・"
            SelText = SelText & nm(i)
        End If
    Next i
End Function

Public Sub NapFileHomQua()
    Dim ws As Worksheet, wb As Workbook, dat As Variant, n As Long
    Dim hr As Long, c(1 To 4) As Long, s As String, d As Date

    s = InputBox("ファイルの日付 (yyyy/mm/dd)", "前回データ取込", Format(Date - 1, "yyyy/mm/dd"))
    If s = "" Then Exit Sub
    If Not IsDate(s) Then
        MsgBox "日付が正しくありません。", vbExclamation
        Exit Sub
    End If
    d = CDate(s)
    If d >= Date Then
        MsgBox "今日より前の日付を入力してください。", vbExclamation
        Exit Sub
    End If
    Set wb = PickBook("前回（昨日）のファイルを選択")
    If wb Is Nothing Then Exit Sub
    Set ws = FindDataSheet(wb, hr, c)
    If Not ws Is Nothing Then n = ReadData(ws, hr, c, dat)
    wb.Close False
    If n = 0 Then
        MsgBox "見出しまたはデータが見つかりません。", vbExclamation
        Exit Sub
    End If
    SaveHistory d, dat, n
    MsgBox Format(d, "yyyy/mm/dd") & " を取込みました（" & n & "巻、重複除外 " & mDupN & "行）。次に TinhTonKho を実行してください。"
End Sub

Private Function PickBook(ByVal ttl As String) As Workbook
    Dim f As Variant
    f = Application.GetOpenFilename("Excel (*.xls*;*.csv),*.xls*;*.csv", , ttl)
    If VarType(f) = vbBoolean Then Exit Function
    If StrComp(CStr(f), ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox "別のファイルを選択してください。", vbExclamation
        Exit Function
    End If
    Set PickBook = Workbooks.Open(CStr(f), 0, True)
End Function

' Tim sheet co du 4 tieu de trong 20 dong dau
Private Function FindDataSheet(wb As Workbook, ByRef hr As Long, ByRef c() As Long) As Worksheet
    Dim ws As Worksheet, r As Long, k As Long, i As Long, lastC As Long, t As String
    For Each ws In wb.Worksheets
        If ws.Name <> SH_SUM And ws.Name <> SH_HIS And ws.Name <> SH_DUP And ws.Name <> SH_LST Then
            lastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
            For r = 1 To 20
                For i = 1 To 4
                    c(i) = 0
                Next i
                For k = 1 To lastC
                    t = Clean(ws.Cells(r, k).Value)
                    If t = H_ATTR And c(1) = 0 Then c(1) = k
                    If t = H_SIZE And c(2) = 0 Then c(2) = k
                    If t = H_LOT And c(3) = 0 Then c(3) = k
                    If t = H_STAT And c(4) = 0 Then c(4) = k
                Next k
                If c(1) > 0 And c(2) > 0 And c(3) > 0 And c(4) > 0 Then
                    hr = r
                    Set FindDataSheet = ws
                    Exit Function
                End If
            Next r
        End If
    Next ws
End Function

Private Function Clean(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    Clean = Trim(Replace(Replace(Replace(CStr(v), vbLf, ""), vbCr, ""), "　", " "))
End Function

' Moi dong = 1 cuon. Trung 属性 + 寸法 + ロット番号 thi chi tinh dong dau.
' Dong khong co ロット番号 van tinh, vi khong the biet co trung hay khong.
' Doc ca dong dang bi an boi filter.
Private Function ReadData(ws As Worksheet, ByVal hr As Long, ByRef c() As Long, ByRef out As Variant) As Long
    Dim lastR As Long, r As Long, n As Long, k As String, f As Long
    Dim a As String, s As String, l As String, st As String, seen As Object
    mDupN = 0
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastR <= hr Then Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    ReDim out(1 To lastR - hr, 1 To 4)
    ReDim mDup(1 To lastR - hr, 1 To 7)
    For r = hr + 1 To lastR
        a = Clean(ws.Cells(r, c(1)).Value)
        s = Clean(ws.Cells(r, c(2)).Value)
        l = Clean(ws.Cells(r, c(3)).Value)
        If a <> "" Or s <> "" Or l <> "" Then
            st = Clean(ws.Cells(r, c(4)).Value)
            If st = "" Then st = "空"
            k = UCase(a & vbTab & s & vbTab & l)
            f = 0
            If l <> "" Then
                If seen.Exists(k) Then f = seen.Item(k) Else seen.Add k, r
            End If
            If f > 0 Then
                mDupN = mDupN + 1
                mDup(mDupN, 1) = r
                mDup(mDupN, 2) = a
                mDup(mDupN, 3) = s
                mDup(mDupN, 4) = l
                mDup(mDupN, 5) = st
                mDup(mDupN, 6) = f
                mDup(mDupN, 7) = Clean(ws.Cells(f, c(4)).Value)
                If mDup(mDupN, 7) = "" Then mDup(mDupN, 7) = "空"
            Else
                n = n + 1
                out(n, 1) = a
                out(n, 2) = s
                out(n, 3) = l
                out(n, 4) = st
            End If
        End If
    Next r
    ReadData = n
End Function

Private Sub WriteDup(ByVal d As Date)
    Dim w As Worksheet
    Set w = GetSheet(SH_DUP)
    w.Cells.Clear
    w.Range("A1").Value = "重複のため除外した行: " & mDupN & " 行  （" & Format(d, "yyyy/mm/dd") & "）"
    w.Range("A3:G3").Value = Array("除外した行", H_ATTR, H_SIZE, H_LOT, H_STAT, "集計した行", "集計した状況")
    w.Range("A3:G3").Font.Bold = True
    w.Range("A3:G3").Interior.Color = RGB(255, 230, 153)
    If mDupN > 0 Then
        w.Range("B4:E" & (mDupN + 3)).NumberFormat = "@"
        w.Range("A4").Resize(mDupN, 7).Value = mDup
    End If
    w.Columns("A:G").ColumnWidth = 14
End Sub

Private Function GetSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = nm Then
            Set GetSheet = ws
            Exit Function
        End If
    Next ws
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = nm
    Set GetSheet = ws
End Function

' Chay lai trong ngay thi ghi de so lieu cua ngay do
Private Sub SaveHistory(ByVal d As Date, ByRef dat As Variant, ByVal n As Long)
    Dim h As Worksheet, old As Variant, res() As Variant, lastR As Long
    Dim i As Long, j As Long, m As Long, dd As Long
    Set h = GetSheet(SH_HIS)
    lastR = h.Cells(h.Rows.Count, 1).End(xlUp).Row
    If lastR < 1 Then lastR = 1
    ReDim res(1 To lastR + n, 1 To 5)
    If lastR >= 2 Then
        old = h.Range("A1:E" & lastR).Value
        For i = 2 To lastR
            dd = CLng(CDate(old(i, 1)))
            If dd <> CLng(d) And dd >= CLng(Date) - KEEP_DAYS Then
                m = m + 1
                For j = 2 To 5
                    res(m, j) = old(i, j)
                Next j
                res(m, 1) = dd
            End If
        Next i
    End If
    For i = 1 To n
        m = m + 1
        res(m, 1) = CLng(d)
        For j = 1 To 4
            res(m, j + 1) = dat(i, j)
        Next j
    Next i
    h.Cells.Clear
    h.Range("A1:E1").Value = Array("日付", H_ATTR, H_SIZE, H_LOT, H_STAT)
    h.Range("B2:E" & (m + 1)).NumberFormat = "@"
    h.Range("A2:A" & (m + 1)).NumberFormat = "yyyy/mm/dd"
    h.Range("A2").Resize(m, 5).Value = res
End Sub

Private Function StatCol(ByVal s As String) As Long
    Select Case s
        Case "外部倉庫": StatCol = 3
        Case "中国": StatCol = 4
        Case "台湾": StatCol = 5
        Case "空": StatCol = 6
        Case Else: StatCol = 7
    End Select
End Function

Private Sub MakeReport(ByVal d As Date)
    Dim h As Worksheet, w As Worksheet, v As Variant, lastR As Long, i As Long
    Dim prev As Long, dd As Long, t As Long, k As String, m As Long, ng As Long
    Dim ls() As Variant, nl As Long, j As Long
    Dim g As Object, s() As Variant, tNow As Double, tPrev As Double, msg1 As String
    t = CLng(d)
    Set h = GetSheet(SH_HIS)
    lastR = h.Cells(h.Rows.Count, 1).End(xlUp).Row
    v = h.Range("A1:E" & lastR).Value
    For i = 2 To lastR
        dd = CLng(CDate(v(i, 1)))
        If dd < t And dd > prev Then prev = dd
    Next i

    Set g = CreateObject("Scripting.Dictionary")
    ReDim s(1 To lastR + 1, 1 To 5)
    ReDim ls(1 To lastR, 1 To 4)
    For i = 2 To lastR
        dd = CLng(CDate(v(i, 1)))
        If (dd = t Or dd = prev) And mSel(StatCol(CStr(v(i, 5)))) Then
            k = CStr(v(i, 2)) & vbTab & CStr(v(i, 3))
            If Not g.Exists(k) Then
                ng = ng + 1
                g.Add k, ng
                s(ng, 1) = CStr(v(i, 2))
                s(ng, 2) = CStr(v(i, 3))
                s(ng, 3) = 0
                s(ng, 4) = 0
            End If
            m = g.Item(k)
            If dd = t Then
                s(m, 3) = s(m, 3) + 1
                tNow = tNow + 1
                nl = nl + 1
                For j = 1 To 4
                    ls(nl, j) = CStr(v(i, j + 1))
                Next j
            Else
                s(m, 4) = s(m, 4) + 1
                tPrev = tPrev + 1
            End If
        End If
    Next i
    s(ng + 1, 1) = "合計"
    s(ng + 1, 3) = tNow
    s(ng + 1, 4) = tPrev
    For i = 1 To ng + 1
        If prev = 0 Then
            s(i, 4) = "-"
            s(i, 5) = "-"
        Else
            s(i, 5) = s(i, 3) - s(i, 4)
        End If
    Next i

    Set w = GetSheet(SH_SUM)
    w.AutoFilterMode = False
    w.Cells.Clear
    w.Range("A1").Value = "状況: " & SelText() & "  （単位: 巻）"
    w.Range("A2").Value = "今回: " & Format(d, "yyyy/mm/dd") & "  前回: " & PrevText(prev)
    w.Range("A4:E4").Value = Array(H_ATTR, H_SIZE, "今回", "前回", "増減")
    w.Range("A5:B" & (ng + 5)).NumberFormat = "@"
    w.Range("C5:D" & (ng + 5)).NumberFormat = "#,##0"
    w.Range("E5:E" & (ng + 5)).NumberFormat = "+#,##0;[Red]-#,##0;0"
    w.Range("A5").Resize(ng + 1, 5).Value = s
    w.Range("A4:E4").Font.Bold = True
    w.Range("A4:E4").Interior.Color = RGB(221, 235, 247)
    w.Range("A" & (ng + 5) & ":E" & (ng + 5)).Font.Bold = True
    w.Columns("A:E").ColumnWidth = 14
    If ng > 1 Then
        w.Range("A5:E" & (ng + 4)).Sort Key1:=w.Range("A5"), Order1:=xlAscending, _
            Key2:=w.Range("B5"), Order2:=xlAscending, Header:=xlNo
    End If
    WriteList d, ls, nl
    w.Activate

    msg1 = "状況: " & SelText() & vbLf & vbLf & "合計: " & Format(tNow, "#,##0") & " 巻" & vbLf
    If prev = 0 Then
        msg1 = msg1 & "増減: 前回データなし"
    Else
        msg1 = msg1 & "増減: " & Format(tNow - tPrev, "+#,##0;-#,##0;0") & " 巻  （前回 " & PrevText(prev) & ": " & Format(tPrev, "#,##0") & " 巻）"
    End If
    m = GetSheet(SH_DUP).Cells(GetSheet(SH_DUP).Rows.Count, 1).End(xlUp).Row - 3
    If m > 0 Then msg1 = msg1 & vbLf & "重複除外: " & m & " 行 （「" & SH_DUP & "」シート参照）"
    msg1 = msg1 & vbLf & vbLf & "属性・寸法別: 「" & SH_SUM & "」シート" & vbLf & "全リスト: 「" & SH_LST & "」シート"
    MsgBox msg1
End Sub

' Danh sach tung cuon dang con, theo tui da chon
Private Sub WriteList(ByVal d As Date, ByRef ls As Variant, ByVal nl As Long)
    Dim w As Worksheet
    Set w = GetSheet(SH_LST)
    w.AutoFilterMode = False
    w.Cells.Clear
    w.Range("A1").Value = "状況: " & SelText() & "   " & Format(d, "yyyy/mm/dd") & "   合計: " & nl & " 巻"
    w.Range("A3:D3").Value = Array(H_ATTR, H_SIZE, H_LOT, H_STAT)
    w.Range("A3:D3").Font.Bold = True
    w.Range("A3:D3").Interior.Color = RGB(221, 235, 247)
    w.Columns("A:D").ColumnWidth = 16
    If nl = 0 Then Exit Sub
    w.Range("A4:D" & (nl + 3)).NumberFormat = "@"
    w.Range("A4").Resize(nl, 4).Value = ls
    If nl > 1 Then
        w.Range("A4:D" & (nl + 3)).Sort Key1:=w.Range("A4"), Order1:=xlAscending, _
            Key2:=w.Range("B4"), Order2:=xlAscending, Key3:=w.Range("C4"), Order3:=xlAscending, Header:=xlNo
    End If
    w.Range("A3:D" & (nl + 3)).AutoFilter
End Sub

Private Function PrevText(ByVal p As Long) As String
    If p = 0 Then PrevText = "なし" Else PrevText = Format(CDate(p), "yyyy/mm/dd")
End Function

' ===== MENU: bam nut de chon tui =====
Public Sub TaoMenu()
    Dim w As Worksheet, sh As Shape, i As Long
    Set w = GetSheet("メニュー")
    Do While w.Shapes.Count > 0
        w.Shapes(1).Delete
    Loop
    w.Cells.Clear
    w.Range("A1").Value = "① 状況をクリックして選択（青 = 集計する、灰色 = 集計しない）"
    w.Range("A7").Value = "② 実行"
    For i = 1 To 5
        Set sh = w.Shapes.AddShape(1, 10 + (i - 1) * 115, 30, 105, 40)
        sh.Name = "tui" & i
        sh.OnAction = "BamTui"
        VeNut sh, i, True
    Next i
    ThemNut w, "nutTinh", "今日の在庫を集計", "TinhTonKho", 10
    ThemNut w, "nutLoc", "状況だけ変えて再表示", "LocTui", 200
    ThemNut w, "nutNap", "前回ファイル取込", "NapFileHomQua", 390
    w.Activate
End Sub

Private Sub ThemNut(w As Worksheet, ByVal nm As String, ByVal tx As String, ByVal mac As String, ByVal x As Double)
    Dim sh As Shape
    Set sh = w.Shapes.AddShape(1, x, 130, 180, 45)
    sh.Name = nm
    sh.OnAction = mac
    sh.TextFrame.Characters.Text = tx
    sh.Fill.ForeColor.RGB = RGB(0, 128, 80)
End Sub

Private Function TenTui(ByVal i As Long) As String
    TenTui = Array("外部倉庫", "中国", "台湾", "空", "その他")(i - 1)
End Function

Private Sub VeNut(sh As Shape, ByVal i As Long, ByVal bat As Boolean)
    If bat Then
        sh.AlternativeText = "1"
        sh.TextFrame.Characters.Text = "● " & TenTui(i)
        sh.Fill.ForeColor.RGB = RGB(0, 112, 192)
    Else
        sh.AlternativeText = "0"
        sh.TextFrame.Characters.Text = "○ " & TenTui(i)
        sh.Fill.ForeColor.RGB = RGB(150, 150, 150)
    End If
End Sub

Public Sub BamTui()
    Dim sh As Shape
    Set sh = ThisWorkbook.Worksheets("メニュー").Shapes(CStr(Application.Caller))
    VeNut sh, CLng(Right(sh.Name, 1)), sh.AlternativeText <> "1"
End Sub
