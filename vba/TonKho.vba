Option Explicit

'==============================================================
' TaoMenu       : tao sheet menu co nut bam (chay 1 lan dau)
' TinhTonKho    : tinh ton hom nay va so voi lan truoc do
' LocTui        : chi doi lua chon roi xem lai, khong doc lai file
' NapFileHomQua : nap file cu (hom qua) de co so lieu so sanh
'==============================================================

Private Const SH_MENU As String = "メニュー"
Private Const SH_SUM As String = "集計"
Private Const SH_HIS As String = "履歴"
Private Const SH_DUP As String = "重複"
Private Const SH_LST As String = "在庫一覧"
Private Const MENU_TITLE As String = "① 集計する条件をクリックして選択（青 = 集計する、灰色 = 集計しない）"

Private mDup As Variant              ' cac dong trung bi bo qua
Private mDupN As Long
Private mSel(1 To 6) As Boolean      ' 1-2: 状態   3-6: 袋原産国
Private mWasOpen As Boolean          ' file da mo san thi khong dong lai

Public Sub TinhTonKho()
    Dim dat As Variant, n As Long
    On Error GoTo Loi
    If Not ChonTui() Then Exit Sub
    n = DocFile("今日のファイルを選択", dat)
    If n > 0 Then
        SaveHistory Date, dat, n
        WriteDup Date
        MakeReport Date
    End If
    XongViec
    Exit Sub
Loi:
    XongViec
    MsgBox "エラー " & Err.Number & ": " & Err.Description, vbExclamation
End Sub

Public Sub LocTui()
    Dim h As Worksheet, m As Double
    On Error GoTo Loi
    Set h = GetSheet(SH_HIS)
    m = Application.WorksheetFunction.Max(h.Range("A:A"))
    If m = 0 Or CStr(h.Range("G1").Value) <> "袋原産国" Then
        MsgBox "先に「今日の在庫を集計」を実行してください。", vbExclamation
        Exit Sub
    End If
    If ChonTui() Then MakeReport CDate(m)
    XongViec
    Exit Sub
Loi:
    XongViec
    MsgBox "エラー " & Err.Number & ": " & Err.Description, vbExclamation
End Sub

Public Sub NapFileHomQua()
    Dim dat As Variant, n As Long, s As String, d As Date
    On Error GoTo Loi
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
    n = DocFile("前回（昨日）のファイルを選択", dat)
    If n > 0 Then
        SaveHistory d, dat, n
        XongViec
        MsgBox Format(d, "yyyy/mm/dd") & " を取込みました（" & Format(n, "#,##0") & " 巻、重複除外 " & mDupN & " 行）。" & vbLf & "次に「今日の在庫を集計」を押してください。"
    End If
    XongViec
    Exit Sub
Loi:
    XongViec
    MsgBox "エラー " & Err.Number & ": " & Err.Description, vbExclamation
End Sub

Private Sub XongViec()
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' Chon file, doc du lieu, dong file. Khong sua gi trong file goc.
Private Function DocFile(ByVal ttl As String, ByRef dat As Variant) As Long
    Dim wb As Workbook, ws As Worksheet, hr As Long, c(1 To 6) As Long, thieu As String
    Set wb = PickBook(ttl)
    If wb Is Nothing Then Exit Function
    Set ws = FindDataSheet(wb, hr, c, thieu)
    If Not ws Is Nothing Then DocFile = ReadData(ws, hr, c, dat)
    If Not mWasOpen Then wb.Close False
    If ws Is Nothing Then
        MsgBox "見出しが見つかりません: " & thieu, vbExclamation
    ElseIf DocFile = 0 Then
        MsgBox "データがありません。", vbExclamation
    End If
End Function

Private Function PickBook(ByVal ttl As String) As Workbook
    Dim f As Variant, wb As Workbook
    mWasOpen = False
    f = Application.GetOpenFilename("Excel (*.xls*),*.xls*", , ttl)
    If VarType(f) = vbBoolean Then Exit Function
    If StrComp(CStr(f), ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox "在庫データのファイルを選択してください。", vbExclamation
        Exit Function
    End If
    For Each wb In Workbooks
        If StrComp(wb.FullName, CStr(f), vbTextCompare) = 0 Then
            mWasOpen = True
            Set PickBook = wb
            Exit Function
        End If
    Next wb
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Set PickBook = Workbooks.Open(CStr(f), 0, True)
End Function

' Tim sheet co du cac tieu de trong 20 dong dau
Private Function FindDataSheet(wb As Workbook, ByRef hr As Long, ByRef c() As Long, ByRef thieu As String) As Worksheet
    Dim ws As Worksheet, r As Long, k As Long, i As Long, lastC As Long, t As String, nm As Variant, best As Long, cnt As Long, ms As String
    nm = Array("品番", "品番属性", "寸法", "ロット番号", "状態", "袋原産国")
    best = -1
    For Each ws In wb.Worksheets
        lastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
        If lastC > 100 Then lastC = 100
        For r = 1 To 20
            For i = 1 To 6
                c(i) = 0
            Next i
            For k = 1 To lastC
                t = Replace(Clean(ws.Cells(r, k).Value), " ", "")
                If t = "品番" And c(1) = 0 Then c(1) = k
                If (t = "品番属性" Or t = "属性") And c(2) = 0 Then c(2) = k
                If t = "寸法" And c(3) = 0 Then c(3) = k
                If t = "ロット番号" And c(4) = 0 Then c(4) = k
                If (t = "状態" Or t = "状況") And c(5) = 0 Then c(5) = k
                If Left(t, 3) = "袋原産" And c(6) = 0 Then c(6) = k
            Next k
            cnt = 0
            ms = ""
            For i = 1 To 6
                If c(i) > 0 Then
                    cnt = cnt + 1
                Else
                    ms = ms & " " & nm(i - 1)
                End If
            Next i
            If cnt = 6 Then
                hr = r
                Set FindDataSheet = ws
                Exit Function
            End If
            If cnt > best Then
                best = cnt
                thieu = ms
            End If
        Next r
    Next ws
End Function

Private Function Clean(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    Clean = Trim(Replace(Replace(Replace(CStr(v), vbLf, ""), vbCr, ""), "　", " "))
End Function

' Moi dong = 1 cuon. Trung ca 属性 + 寸法 + ロット番号 thi chi tinh dong dau.
' Dong khong co so lot van tinh. Doc ca dong dang bi an boi filter.
Private Function ReadData(ws As Worksheet, ByVal hr As Long, ByRef c() As Long, ByRef out As Variant) As Long
    Dim lastR As Long, r As Long, n As Long, j As Long, k As String, f As Long, tot As Long, maxC As Long
    Dim v As Variant, x(1 To 6) As String, seen As Object
    mDupN = 0
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastR <= hr Then Exit Function
    For j = 1 To 6
        If c(j) > maxC Then maxC = c(j)
    Next j
    v = ws.Range(ws.Cells(hr, 1), ws.Cells(lastR, maxC)).Value
    tot = lastR - hr + 1
    Set seen = CreateObject("Scripting.Dictionary")
    ReDim out(1 To tot, 1 To 6)
    ReDim mDup(1 To tot, 1 To 10)
    For r = 2 To tot
        For j = 1 To 6
            x(j) = Clean(v(r, c(j)))
        Next j
        If x(2) <> "" Or x(3) <> "" Or x(4) <> "" Then
            k = UCase(x(2) & vbTab & x(3) & vbTab & x(4))
            f = 0
            If x(4) <> "" Then
                If seen.Exists(k) Then f = seen.Item(k) Else seen.Add k, r
            End If
            If f > 0 Then
                mDupN = mDupN + 1
                mDup(mDupN, 1) = r + hr - 1
                For j = 1 To 6
                    mDup(mDupN, j + 1) = x(j)
                Next j
                mDup(mDupN, 8) = f + hr - 1
                mDup(mDupN, 9) = Clean(v(f, c(5)))
                mDup(mDupN, 10) = Clean(v(f, c(6)))
            Else
                n = n + 1
                For j = 1 To 6
                    out(n, j) = x(j)
                Next j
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
    w.Range("A3:J3").Value = Array("除外した行", "品番", "品番属性", "寸法", "ロット番号", "状態", "袋原産国", "集計した行", "集計した状態", "集計した袋")
    ToTieuDe w.Range("A3:J3")
    If mDupN > 0 Then
        w.Range("B4:G" & (mDupN + 3)).NumberFormat = "@"
        w.Range("A4").Resize(mDupN, 10).Value = mDup
    End If
    w.Columns("A:J").ColumnWidth = 14
    w.Columns("D:E").ColumnWidth = 22
End Sub

Private Sub ToTieuDe(rg As Range)
    rg.Font.Bold = True
    rg.Interior.Color = RGB(221, 235, 247)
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

Private Function DongCuoi(w As Worksheet) As Long
    Dim r As Long
    r = w.UsedRange.Row + w.UsedRange.Rows.Count - 1
    Do While r > 1
        If CStr(w.Cells(r, 1).Value) <> "" Then Exit Do
        r = r - 1
    Loop
    DongCuoi = r
End Function

' Chi giu 2 ngay gan nhat (moi ngay hon 40.000 dong, giu nhieu se day sheet).
' Chay lai trong ngay thi ghi de so lieu cua ngay do.
Private Sub SaveHistory(ByVal d As Date, ByRef dat As Variant, ByVal n As Long)
    Dim h As Worksheet, old As Variant, res() As Variant, lastR As Long
    Dim i As Long, j As Long, m As Long, dd As Long, t As Long, giu As Long
    t = CLng(d)
    Set h = GetSheet(SH_HIS)
    lastR = 1
    If CStr(h.Range("G1").Value) = "袋原産国" Then lastR = DongCuoi(h)
    If lastR >= 2 Then
        old = h.Range("A1:G" & lastR).Value
        If t = CLng(Date) Then
            For i = 2 To lastR
                dd = CLng(CDate(old(i, 1)))
                If dd < t And dd > giu Then giu = dd
            Next i
        Else
            giu = CLng(Date)
        End If
    End If
    ReDim res(1 To lastR + n, 1 To 7)
    For i = 2 To lastR
        If CLng(CDate(old(i, 1))) = giu Then
            m = m + 1
            res(m, 1) = giu
            For j = 2 To 7
                res(m, j) = old(i, j)
            Next j
        End If
    Next i
    For i = 1 To n
        m = m + 1
        res(m, 1) = t
        For j = 1 To 6
            res(m, j + 1) = dat(i, j)
        Next j
    Next i
    h.Cells.Clear
    h.Range("A1:G1").Value = Array("日付", "品番", "品番属性", "寸法", "ロット番号", "状態", "袋原産国")
    h.Range("B2:G" & (m + 1)).NumberFormat = "@"
    h.Range("A2:A" & (m + 1)).NumberFormat = "yyyy/mm/dd"
    h.Range("A2").Resize(m, 7).Value = res
End Sub

' Dong nay co thuoc lua chon tren menu khong
Private Function DuocChon(ByVal tt As String, ByVal tui As String) As Boolean
    Dim a As Long, b As Long
    If tt = "外部倉庫" Then a = 1 Else a = 2
    Select Case tui
        Case "中国": b = 3
        Case "台湾": b = 4
        Case "", "空": b = 5
        Case Else: b = 6
    End Select
    DuocChon = mSel(a) And mSel(b)
End Function

Private Sub MakeReport(ByVal d As Date)
    Dim h As Worksheet, w As Worksheet, v As Variant, lastR As Long, i As Long, j As Long
    Dim prev As Long, dd As Long, t As Long, k As String, m As Long, ng As Long, nl As Long
    Dim ls() As Variant, s() As Variant, g As Object
    Dim tNow As Long, tPrev As Long, trung As Long, msg1 As String
    Application.ScreenUpdating = False
    t = CLng(d)
    Set h = GetSheet(SH_HIS)
    lastR = DongCuoi(h)
    v = h.Range("A1:G" & lastR).Value
    For i = 2 To lastR
        dd = CLng(CDate(v(i, 1)))
        If dd < t And dd > prev Then prev = dd
    Next i

    Set g = CreateObject("Scripting.Dictionary")
    ReDim s(1 To lastR + 1, 1 To 6)
    ReDim ls(1 To lastR, 1 To 6)
    For i = 2 To lastR
        dd = CLng(CDate(v(i, 1)))
        If (dd = t Or dd = prev) And DuocChon(CStr(v(i, 6)), CStr(v(i, 7))) Then
            k = CStr(v(i, 2)) & vbTab & CStr(v(i, 3)) & vbTab & CStr(v(i, 4))
            If Not g.Exists(k) Then
                ng = ng + 1
                g.Add k, ng
                For j = 1 To 3
                    s(ng, j) = CStr(v(i, j + 1))
                Next j
                s(ng, 4) = 0
                s(ng, 5) = 0
            End If
            m = g.Item(k)
            If dd = t Then
                s(m, 4) = s(m, 4) + 1
                tNow = tNow + 1
                nl = nl + 1
                For j = 1 To 6
                    ls(nl, j) = CStr(v(i, j + 1))
                Next j
            Else
                s(m, 5) = s(m, 5) + 1
                tPrev = tPrev + 1
            End If
        End If
    Next i
    s(ng + 1, 1) = "合計"
    s(ng + 1, 4) = tNow
    s(ng + 1, 5) = tPrev
    For i = 1 To ng + 1
        If prev = 0 Then
            s(i, 5) = "-"
            s(i, 6) = "-"
        Else
            s(i, 6) = s(i, 4) - s(i, 5)
        End If
    Next i

    Set w = GetSheet(SH_SUM)
    w.AutoFilterMode = False
    w.Cells.Clear
    w.Range("A1").Value = SelText() & "  （単位: 巻）"
    w.Range("A2").Value = "今回: " & Format(d, "yyyy/mm/dd") & "  前回: " & PrevText(prev)
    w.Range("A4:F4").Value = Array("品番", "品番属性", "寸法", "今回", "前回", "増減")
    ToTieuDe w.Range("A4:F4")
    w.Range("A5:C" & (ng + 5)).NumberFormat = "@"
    w.Range("D5:E" & (ng + 5)).NumberFormat = "#,##0"
    w.Range("F5:F" & (ng + 5)).NumberFormat = "+#,##0;[Red]-#,##0;0"
    w.Range("A5").Resize(ng + 1, 6).Value = s
    w.Range("A" & (ng + 5) & ":F" & (ng + 5)).Font.Bold = True
    w.Columns("A:F").ColumnWidth = 12
    w.Columns("C").ColumnWidth = 26
    If ng > 1 Then
        w.Range("A5:F" & (ng + 4)).Sort Key1:=w.Range("A5"), Order1:=xlAscending, _
            Key2:=w.Range("B5"), Order2:=xlAscending, Key3:=w.Range("C5"), Order3:=xlAscending, Header:=xlNo
    End If
    If ng > 0 Then w.Range("A4:F" & (ng + 4)).AutoFilter
    WriteList d, ls, nl
    w.Activate
    Application.ScreenUpdating = True

    ' so dong trung nam trong lua chon hien tai
    Set h = GetSheet(SH_DUP)
    For i = 4 To DongCuoi(h)
        If DuocChon(CStr(h.Cells(i, 6).Value), CStr(h.Cells(i, 7).Value)) Then trung = trung + 1
    Next i

    msg1 = SelText() & vbLf & vbLf & "合計: " & Format(tNow, "#,##0") & " 巻" & vbLf
    If prev = 0 Then
        msg1 = msg1 & "増減: 前回データなし"
    Else
        msg1 = msg1 & "増減: " & Format(tNow - tPrev, "+#,##0;-#,##0;0") & " 巻  （前回 " & PrevText(prev) & ": " & Format(tPrev, "#,##0") & " 巻）"
    End If
    If trung > 0 Then msg1 = msg1 & vbLf & "重複除外: " & trung & " 行 （「" & SH_DUP & "」シート参照）"
    MsgBox msg1
End Sub

' Danh sach tung cuon dang con, theo lua chon
Private Sub WriteList(ByVal d As Date, ByRef ls As Variant, ByVal nl As Long)
    Dim w As Worksheet
    Set w = GetSheet(SH_LST)
    w.AutoFilterMode = False
    w.Cells.Clear
    w.Range("A1").Value = SelText() & "   " & Format(d, "yyyy/mm/dd") & "   合計: " & Format(nl, "#,##0") & " 巻"
    w.Range("A3:F3").Value = Array("品番", "品番属性", "寸法", "ロット番号", "状態", "袋原産国")
    ToTieuDe w.Range("A3:F3")
    w.Columns("A:F").ColumnWidth = 12
    w.Columns("C:D").ColumnWidth = 24
    If nl = 0 Then Exit Sub
    w.Range("A4:F" & (nl + 3)).NumberFormat = "@"
    w.Range("A4").Resize(nl, 6).Value = ls
    If nl > 1 Then
        w.Range("A4:F" & (nl + 3)).Sort Key1:=w.Range("A4"), Order1:=xlAscending, _
            Key2:=w.Range("B4"), Order2:=xlAscending, Key3:=w.Range("C4"), Order3:=xlAscending, Header:=xlNo
    End If
    w.Range("A3:F" & (nl + 3)).AutoFilter
End Sub

Private Function PrevText(ByVal p As Long) As String
    If p = 0 Then PrevText = "なし" Else PrevText = Format(CDate(p), "yyyy/mm/dd")
End Function

' ===== MENU =====
Public Sub TaoMenu()
    Dim w As Worksheet, sh As Shape, i As Long
    Set w = GetSheet(SH_MENU)
    Do While w.Shapes.Count > 0
        w.Shapes(1).Delete
    Loop
    w.Cells.Clear
    w.Range("A1").Value = MENU_TITLE
    For i = 1 To 6
        If i <= 2 Then
            Set sh = w.Shapes.AddShape(1, 110 + (i - 1) * 115, 35, 105, 36)
        Else
            Set sh = w.Shapes.AddShape(1, 110 + (i - 3) * 115, 85, 105, 36)
        End If
        sh.Name = "tui" & i
        sh.OnAction = "BamTui"
        VeNut sh, i, True
    Next i
    ThemNut w, "nhan1", "状態", "", 10, 35, 90, 36, RGB(90, 90, 90)
    ThemNut w, "nhan2", "袋原産国", "", 10, 85, 90, 36, RGB(90, 90, 90)
    ThemNut w, "nutTinh", "② 今日の在庫を集計", "TinhTonKho", 10, 150, 180, 45, RGB(0, 128, 80)
    ThemNut w, "nutLoc", "条件だけ変えて再表示", "LocTui", 200, 150, 180, 45, RGB(0, 128, 80)
    ThemNut w, "nutNap", "前回ファイル取込", "NapFileHomQua", 390, 150, 180, 45, RGB(0, 128, 80)
    w.Activate
End Sub

Private Sub ThemNut(w As Worksheet, ByVal nm As String, ByVal tx As String, ByVal mac As String, ByVal x As Double, ByVal y As Double, ByVal rong As Double, ByVal cao As Double, ByVal mau As Long)
    Dim sh As Shape
    Set sh = w.Shapes.AddShape(1, x, y, rong, cao)
    sh.Name = nm
    If mac <> "" Then sh.OnAction = mac
    sh.TextFrame.Characters.Text = tx
    sh.Fill.ForeColor.RGB = mau
End Sub

Private Function TenTui(ByVal i As Long) As String
    Dim nm As Variant
    nm = Array("外部倉庫", "外部倉庫以外", "中国", "台湾", "空", "その他")
    TenTui = nm(i - 1)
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
    Set sh = ThisWorkbook.Worksheets(SH_MENU).Shapes(CStr(Application.Caller))
    VeNut sh, CLng(Right(sh.Name, 1)), sh.AlternativeText <> "1"
End Sub

Private Function ChonTui() As Boolean
    Dim w As Worksheet, i As Long
    Set w = GetSheet(SH_MENU)
    If CStr(w.Range("A1").Value) <> MENU_TITLE Then
        TaoMenu
        MsgBox "メニューを作成しました。条件を選んでからもう一度実行してください。"
        Exit Function
    End If
    For i = 1 To 6
        mSel(i) = (w.Shapes("tui" & i).AlternativeText = "1")
    Next i
    If Not (mSel(1) Or mSel(2)) Or Not (mSel(3) Or mSel(4) Or mSel(5) Or mSel(6)) Then
        MsgBox "状態と袋原産国をそれぞれ1つ以上選択してください。", vbExclamation
        Exit Function
    End If
    ChonTui = True
End Function

Private Function SelText() As String
    Dim i As Long, a As String, b As String
    For i = 1 To 6
        If mSel(i) Then
            If i <= 2 Then a = a & "・" & TenTui(i) Else b = b & "・" & TenTui(i)
        End If
    Next i
    SelText = "状態: " & Mid(a, 2) & " / 袋: " & Mid(b, 2)
End Function
