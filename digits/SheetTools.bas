Attribute VB_Name = "SheetTools"
Option Explicit

' ThaiDigits for Microsoft Excel 1.1 - created by Arthit Fischer
' Rule: a cell that holds a number keeps its value; only the way it is shown changes.
' Every change to a cell goes through Keep first, so UndoLast can put it back.

Private uSheet() As Object, uAddr() As String, uKind() As Long
Private uText() As Variant, uFmt() As String, uAfter() As String
Private uFont() As String, uSize() As Double, uColor() As Double
Private uCount As Long, uIndex As Object
Private oldCalc As Long, busy As Boolean, skipped As Long

' ---------- Ribbon buttons ----------
Public Sub TD_SelToThai(control As Object): RunTool "selthai": End Sub
Public Sub TD_SelToArabic(control As Object): RunTool "selarabic": End Sub
Public Sub TD_AllToThai(control As Object): RunTool "allthai": End Sub
Public Sub TD_AllToArabic(control As Object): RunTool "allarabic": End Sub
Public Sub TD_Baht(control As Object): RunTool "baht": End Sub
Public Sub TD_Date(control As Object): RunTool "date" & control.Tag: End Sub
Public Sub TD_ToNumber(control As Object): RunTool "number": End Sub
Public Sub TD_Trim(control As Object): RunTool "trim": End Sub
Public Sub TD_Page(control As Object): RunTool "page" & control.Tag: End Sub
Public Sub TD_Font16(control As Object): RunTool "gov" & control.Tag: End Sub
Public Sub TD_Check(control As Object): RunTool "check": End Sub
Public Sub TD_FixFont(control As Object): RunTool "fix" & control.Tag: End Sub
Public Sub TD_Spell(control As Object): RunTool "spell": End Sub
Public Sub TD_IdCheck(control As Object): RunTool "idcheck": End Sub
Public Sub TD_MaskId(control As Object): RunTool "mask": End Sub
Public Sub TD_Clean(control As Object): RunTool "clean": End Sub
Public Sub TD_Undo(control As Object): UndoLast: End Sub
Public Sub TD_Manual(control As Object): OpenWeb "https://arthitf.github.io/arunlab/digits/#excel": End Sub
Public Sub TD_Home(control As Object): OpenWeb "https://arthitf.github.io/arunlab/": End Sub

Private Sub Tell(ByVal s As String)
    MsgBox s, 64, {{งานราชการ}}
End Sub

Private Function Ask(ByVal s As String) As Boolean
    Application.ScreenUpdating = True
    Ask = MsgBox(s, 36, {{งานราชการ}}) = 6
    Application.ScreenUpdating = False
End Function

Private Sub OpenWeb(ByVal url As String)
    On Error GoTo Oops
    ThisWorkbook.FollowHyperlink url
    Exit Sub
Oops:
    Tell {{เปิดเว็บไม่ได้ ให้เปิดเองที่ }} & url
End Sub

Private Sub RunTool(ByVal what As String)
    Dim note As String
    If ActiveWorkbook Is Nothing Then
        Tell {{กรุณาเปิดไฟล์ก่อน}}
        Exit Sub
    End If
    If TypeName(ActiveSheet) <> "Worksheet" Then
        Tell {{กรุณาเลือกชีตที่เป็นตารางก่อน}}
        Exit Sub
    End If
    If what <> "check" And what <> "clean" And ActiveSheet.ProtectContents Then
        Tell {{ชีตนี้ถูกป้องกันการแก้ไข ให้ยกเลิกการป้องกันก่อน}}
        Exit Sub
    End If
    On Error GoTo Oops
    note = DoTool(what)
Done:
    EndChange
    If uCount > 0 Then Application.OnUndo {{ย้อนกลับ งานราชการ}}, "'" & ThisWorkbook.Name & "'!UndoLast"
    If Len(note) > 0 Then Tell note
    Exit Sub
Oops:
    note = {{ทำรายการไม่สำเร็จ ถ้าข้อมูลเปลี่ยนไปบางส่วน ให้กดปุ่ม ย้อนกลับ}} & vbCrLf & Err.Description
    Resume Done
End Sub

Public Function DoTool(ByVal what As String) As String
    skipped = 0
    ' Page settings cannot be undone, so an older command must not be offered for undo after them
    If Left$(what, 4) = "page" Then uCount = 0
    Select Case what
        Case "selthai": DoTool = ConvertCells(Target(), True)
        Case "selarabic": DoTool = ConvertCells(Target(), False)
        Case "allthai": DoTool = ConvertCells(ActiveSheet.UsedRange, True)
        Case "allarabic": DoTool = ConvertCells(ActiveSheet.UsedRange, False)
        Case "baht": DoTool = AddBaht()
        Case "date1", "date2", "date3": DoTool = ThaiDates(CLng(Right$(what, 1)))
        Case "number": DoTool = TextToNumber()
        Case "trim": DoTool = TrimCells()
        Case "page1": DoTool = PageSetupFor(1)
        Case "page2": DoTool = PageSetupFor(2)
        Case "page3": DoTool = RepeatRows()
        Case "gov1", "gov2": DoTool = GovText(CLng(Right$(what, 1)))
        Case "check": DoTool = Report()
        Case "fix1", "fix2": DoTool = FixFont(CLng(Right$(what, 1)))
        Case "spell": DoTool = FixSpelling()
        Case "idcheck": DoTool = CheckIds()
        Case "mask": DoTool = MaskIds()
        Case "clean": DoTool = CleanFile()
    End Select
End Function

' ---------- Cells to work on ----------
Private Function Target() As Object
    If TypeName(Selection) <> "Range" Then Exit Function
    Set Target = Intersect(Selection, ActiveSheet.UsedRange)
End Function

' 0 empty or error, 1 text typed in, 2 number typed in, 3 formula giving text, 4 formula giving a number
Private Function KindOf(ByVal c As Object, ByVal v As Variant) As Long
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case 8: If Len(v) > 0 Then KindOf = IIf(c.HasFormula, 3, 1)
        Case 2, 3, 4, 5, 6, 14, 20: KindOf = IIf(c.HasFormula, 4, 2)
    End Select
End Function

' Reads each area once, then returns only the cells worth looking at.
' want: 0 anything filled, 1 text, 2 anything that could hold a 13-digit number
Private Function Filled(ByVal area As Object, Optional ByVal want As Long = 0) As Collection
    Dim found As New Collection, a As Object, v As Variant, r As Long, k As Long
    Set Filled = found
    If area Is Nothing Then Exit Function
    For Each a In area.Areas
        If a.Cells.CountLarge = 1 Then
            If Wanted(a.Value2, want) Then found.Add a.Cells(1, 1)
        Else
            v = a.Value2
            For r = 1 To UBound(v, 1)
                For k = 1 To UBound(v, 2)
                    If Wanted(v(r, k), want) Then found.Add a.Cells(r, k)
                Next
            Next
        End If
    Next
End Function

Private Function Wanted(ByVal v As Variant, ByVal want As Long) As Boolean
    If IsEmpty(v) Then Exit Function
    If want = 0 Then
        Wanted = True
    ElseIf VarType(v) = 8 Then
        Wanted = want = 1 Or Len(v) >= 13
    ElseIf want = 2 And VarType(v) = 5 Then
        Wanted = v >= 1000000000000#
    End If
End Function

' The two halves of a range, for walking down to parts that share one format
Private Function Half(ByVal r As Object, ByVal second As Boolean) As Object
    Dim n As Long
    If r.Rows.Count > 1 Then
        n = r.Rows.Count \ 2
        If second Then Set Half = r.Offset(n, 0).Resize(r.Rows.Count - n) Else Set Half = r.Resize(n)
    Else
        n = r.Columns.Count \ 2
        If second Then Set Half = r.Offset(0, n).Resize(1, r.Columns.Count - n) Else Set Half = r.Resize(1, n)
    End If
End Function

' ---------- Changing and undoing ----------
Private Sub BeginChange()
    uCount = 0
    Set uIndex = Nothing
    ReDim uSheet(1 To 256), uAddr(1 To 256), uKind(1 To 256), uText(1 To 256), uFmt(1 To 256)
    ReDim uAfter(1 To 256), uFont(1 To 256), uSize(1 To 256), uColor(1 To 256)
    Application.ScreenUpdating = False
    oldCalc = Application.Calculation
    Application.Calculation = -4135
    busy = True
End Sub

Private Sub EndChange()
    Dim i As Long, c As Object
    If busy Then
        For i = 1 To uCount
            Set c = uSheet(i).Range(uAddr(i))
            If uKind(i) And 1 Then uAfter(i) = Snapshot(c)
            ' Thai digits and long dates are wider; ##### would hide the number
            If uKind(i) And 2 Then
                If c.Cells.CountLarge > 1 Then
                    If IsTooNarrow(c) Then c.EntireColumn.AutoFit
                ElseIf Left$(c.Text, 2) = "##" Then
                    c.EntireColumn.AutoFit
                End If
            End If
        Next
        Application.Calculation = oldCalc
    End If
    busy = False
    Application.ScreenUpdating = True
End Sub

Private Function IsTooNarrow(ByVal r As Object) As Boolean
    Dim i As Long
    ' A sample is enough: widening is a convenience, not a correction
    For i = 1 To IIf(r.Rows.Count > 200, 200, r.Rows.Count)
        If Left$(r.Cells(i, 1).Text, 2) = "##" Then
            IsTooNarrow = True
            Exit Function
        End If
    Next
End Function

Private Function Snapshot(ByVal c As Object) As String
    Snapshot = CStr(c.Formula)
End Function

' what: 1 contents, 2 number format, 4 font, 8 fill
Private Sub Keep(ByVal c As Object, ByVal what As Long)
    AddEntry c, what
    ' A text cell comes back as text even when it looks like a number
    If VarType(c.Value2) = 8 And Not c.HasFormula Then
        uText(uCount) = c.Value2
        uKind(uCount) = uKind(uCount) + 16
    Else
        uText(uCount) = c.Formula
    End If
    uFmt(uCount) = c.NumberFormat
    If what And 4 Then
        If IsNull(c.Font.Name) Or IsNull(c.Font.Size) Then
            uKind(uCount) = uKind(uCount) - 4
        Else
            uFont(uCount) = c.Font.Name
            uSize(uCount) = c.Font.Size
        End If
    End If
    If what And 8 Then uColor(uCount) = IIf(c.Interior.ColorIndex = -4142, -1, c.Interior.Color)
End Sub

Private Sub AddEntry(ByVal c As Object, ByVal what As Long)
    Dim n As Long
    uCount = uCount + 1
    If uCount > UBound(uAddr) Then
        n = UBound(uAddr) * 2
        ReDim Preserve uSheet(1 To n), uAddr(1 To n), uKind(1 To n), uText(1 To n), uFmt(1 To n)
        ReDim Preserve uAfter(1 To n), uFont(1 To n), uSize(1 To n), uColor(1 To n)
    End If
    Set uSheet(uCount) = c.Worksheet
    uAddr(uCount) = c.Address(False, False)
    uKind(uCount) = what
End Sub

Private Function IsEdited(ByVal c As Object, ByVal k As Long, ByVal was As String) As Boolean
    If k And 1 Then IsEdited = Snapshot(c) <> was
End Function

Public Sub UndoLast()
    Dim i As Long, c As Object, lost As Long, k As Long, note As String
    If uCount = 0 Then
        Tell {{ไม่มีคำสั่งให้ย้อนกลับ ย้อนได้เฉพาะคำสั่งล่าสุดของแท็บนี้}}
        Exit Sub
    End If
    On Error GoTo Oops
    Application.ScreenUpdating = False
    For i = uCount To 1 Step -1
        Set c = Nothing
        On Error Resume Next
        Set c = uSheet(i).Range(uAddr(i))
        On Error GoTo Oops
        k = uKind(i)
        If c Is Nothing Then
            lost = lost + 1
        ElseIf IsEdited(c, k, uAfter(i)) Then
            ' Edited by hand since then: the newer entry wins
            lost = lost + 1
        Else
            If k And 2 Then c.NumberFormat = uFmt(i)
            If k And 1 Then
                If k And 16 Then
                    PutText c, CStr(uText(i))
                Else
                    c.Formula = uText(i)
                End If
            End If
            If k And 4 Then
                c.Font.Name = uFont(i)
                c.Font.Size = uSize(i)
            End If
            If k And 8 Then
                If uColor(i) < 0 Then c.Interior.ColorIndex = -4142 Else c.Interior.Color = uColor(i)
            End If
        End If
    Next
    note = {{ย้อนกลับแล้ว}}
    If lost > 0 Then note = note & {{ ยกเว้น }} & lost & {{ ช่องที่แก้เองหลังจากนั้น หรือชีตถูกลบไปแล้ว}}
    uCount = 0
Done:
    Application.ScreenUpdating = True
    Tell note
    Exit Sub
Oops:
    note = {{ย้อนกลับไม่ครบ }} & Err.Description
    Resume Done
End Sub

' Writes text without letting Excel turn it into a number, a date or a formula
Private Sub PutText(ByVal c As Object, ByVal s As String)
    Dim i As Long, old As String
    If IsMixed(c) Then
        old = c.Value2
        If Len(old) = Len(s) And Len(s) <= 255 Then
            For i = 1 To Len(s)
                If Mid$(old, i, 1) <> Mid$(s, i, 1) Then c.Characters(i, 1).Text = Mid$(s, i, 1)
            Next
            Exit Sub
        End If
    End If
    If c.NumberFormat = "@" Then
        c.Value = s
    ElseIf c.PrefixCharacter = "'" Or LooksLikeData(s) Then
        c.Value = "'" & s
    Else
        c.Value = s
    End If
End Sub

Private Function IsMixed(ByVal c As Object) As Boolean
    IsMixed = IsNull(c.Font.Name) Or IsNull(c.Font.Size) Or IsNull(c.Font.Bold) Or IsNull(c.Font.Color)
End Function

Private Function LooksLikeData(ByVal s As String) As Boolean
    Dim t As String
    t = Trim$(Digits(s, False))
    If Len(t) = 0 Then
        LooksLikeData = Len(s) > 0
    Else
        LooksLikeData = InStr("=+-@'", Left$(t, 1)) > 0 Or IsDigit(Left$(t, 1)) Or IsNumeric(t) Or IsDate(t) Or UCase$(t) = "TRUE" Or UCase$(t) = "FALSE"
    End If
End Function

' ---------- Digits ----------
' Converts every digit except those inside e-mail and web addresses
Public Function ConvertText(ByVal s As String, ByVal toThai As Boolean) As String
    Dim keepAt As String, i As Long, out As String, ch As String
    If Not toThai Then
        ConvertText = Digits(s, False)
        Exit Function
    End If
    keepAt = LinkMask(s)
    If InStr(keepAt, "1") = 0 Then
        ConvertText = Digits(s, True)
        Exit Function
    End If
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Mid$(keepAt, i, 1) = "0" Then ch = Digits(ch, True)
        out = out & ch
    Next
    ConvertText = out
End Function

' One character per letter of s: 1 inside an address, 0 outside
Public Function LinkMask(ByVal s As String) As String
    Const MAILCHARS As String = "abcdefghijklmnopqrstuvwxyz0123456789._-+"
    Const URLCHARS As String = "abcdefghijklmnopqrstuvwxyz0123456789._-+/:?&=%#~@"
    Dim m As String, t As String, i As Long, a As Long, b As Long, k As Variant
    m = String(Len(s), "0")
    t = LCase$(s)
    i = InStr(t, "@")
    Do While i > 0
        a = i
        b = i
        Do While a > 1
            If InStr(MAILCHARS, Mid$(t, a - 1, 1)) = 0 Then Exit Do
            a = a - 1
        Loop
        Do While b < Len(t)
            If InStr(MAILCHARS, Mid$(t, b + 1, 1)) = 0 Then Exit Do
            b = b + 1
        Loop
        Mid$(m, a, b - a + 1) = String(b - a + 1, "1")
        i = InStr(b + 1, t, "@")
    Loop
    For Each k In Array("http", "www.")
        i = InStr(t, k)
        Do While i > 0
            b = i
            Do While b < Len(t)
                If InStr(URLCHARS, Mid$(t, b + 1, 1)) = 0 Then Exit Do
                b = b + 1
            Loop
            Mid$(m, i, b - i + 1) = String(b - i + 1, "1")
            i = InStr(b + 1, t, k)
        Loop
    Next
    LinkMask = m
End Function

' Splits a number format at ";" outside quotes and brackets, and sets the digit shape of each part
Public Function DigitFormat(ByVal f As String, ByVal toThai As Boolean) As String
    Dim i As Long, ch As String, inQuote As Boolean, inBracket As Boolean, part As String, out As String
    For i = 1 To Len(f) + 1
        ch = Mid$(f, i, 1)
        If i > Len(f) Or (ch = ";" And Not inQuote And Not inBracket) Then
            out = out & OnePart(part, toThai)
            If i <= Len(f) Then out = out & ";"
            part = ""
        Else
            If ch = """" Then inQuote = Not inQuote
            If Not inQuote Then
                If ch = "[" Then inBracket = True
                If ch = "]" Then inBracket = False
            End If
            part = part & ch
        End If
    Next
    DigitFormat = out
End Function

' Thai Windows marks typed Thai digits with a leading t, as in t0.00
Private Function DropT(ByVal p As String) As String
    Dim i As Long, nx As String
    DropT = p
    i = 1
    Do While Mid$(p, i, 1) = "["
        If InStr(i, p, "]") = 0 Then Exit Function
        i = InStr(i, p, "]") + 1
    Loop
    nx = Mid$(p, i + 1, 1)
    If Mid$(p, i, 1) = "t" And Len(nx) > 0 Then
        If InStr("0#?.,Gd$-(" & ChrW(3647), nx) > 0 Then DropT = Left$(p, i - 1) & Mid$(p, i + 1)
    End If
End Function

Private Function OnePart(ByVal p As String, ByVal toThai As Boolean) As String
    Dim a As Long, b As Long, h As String
    p = DropT(p)
    OnePart = p
    If Len(p) = 0 Then Exit Function
    a = InStr(p, "[$-")
    If a > 0 Then
        b = InStr(a, p, "]")
        h = Mid$(p, a + 3, b - a - 3)
        If InStr(h, ",") > 0 Then h = Left$(h, InStr(h, ",") - 1)
        h = Right$("00000000" & h, 8)
        If toThai Then
            h = "D" & Mid$(h, 3)
        ElseIf Left$(h, 2) = "0D" Then
            h = Mid$(h, 3)
            If h = "000000" Then h = "" Else h = "1" & h
        Else
            Exit Function
        End If
        If Len(h) > 0 Then h = "[$-" & h & "]"
        OnePart = Left$(p, a - 1) & h & Mid$(p, b + 1)
    ElseIf toThai Then
        If InStr(p, "@") = 0 Then OnePart = "[$-D000000]" & p
    End If
End Function

Private Function ConvertCells(ByVal area As Object, ByVal toThai As Boolean) As String
    Dim a As Object, col As Object, c As Object, v As Variant, x As Variant, s As String, n As Long, k As Long, hit As Long, r As Long, j As Long, nums As Long, seen As Boolean, before As Long
    If area Is Nothing Then
        ConvertCells = {{ไม่พบข้อมูลในช่วงที่เลือก}}
        Exit Function
    End If
    BeginChange
    For Each a In area.Areas
        For j = 1 To a.Columns.Count
            Set col = a.Columns(j)
            v = col.Value2
            nums = 0
            For r = 1 To a.Rows.Count
                If IsArray(v) Then x = v(r, 1) Else x = v
                If VarType(x) = 5 Then
                    nums = nums + 1
                    seen = True
                ElseIf VarType(x) = 8 Then
                    seen = True
                    s = ConvertText(x, toThai)
                    If s <> x Then
                        Set c = col.Cells(r, 1)
                        If c.HasFormula Then
                            hit = hit + 1
                        Else
                            Keep c, 1
                            PutText c, s
                            n = n + 1
                        End If
                    End If
                End If
            Next
            If nums > 0 Then
                before = uCount
                ShapeRange col, toThai
                If uCount > before Then k = k + nums
            End If
        Next
    Next
    If Not seen Then
        ConvertCells = {{ไม่พบข้อมูลในช่วงที่เลือก}}
        Exit Function
    End If
    If n + k = 0 And hit = 0 Then
        ConvertCells = {{ไม่พบตัวเลขที่ต้องแปลง}}
        Exit Function
    End If
    ConvertCells = {{แปลงข้อความ }} & n & {{ ช่อง}} & vbCrLf & {{เปลี่ยนการแสดงผลตัวเลข }} & k & {{ ช่อง (ค่าเดิมไม่เปลี่ยน ยังคำนวณได้)}}
    If hit > 0 Then ConvertCells = ConvertCells & vbCrLf & {{ไม่แปลงสูตรที่ให้ผลเป็นข้อความ }} & hit & {{ ช่อง}}
End Function

' Changes the number format of a whole block at once where it is the same all through
Private Sub ShapeRange(ByVal r As Object, ByVal toThai As Boolean)
    Dim f As String
    If IsNull(r.NumberFormat) Then
        ShapeRange Half(r, False), toThai
        ShapeRange Half(r, True), toThai
        Exit Sub
    End If
    If r.NumberFormat = "@" Then Exit Sub
    f = DigitFormat(r.NumberFormat, toThai)
    If f = r.NumberFormat Then Exit Sub
    AddEntry r, 2
    uFmt(uCount) = r.NumberFormat
    r.NumberFormat = f
End Sub

' ---------- Money and dates ----------
Private Function AddBaht() As String
    Dim area As Object, c As Object, list As New Collection, x As Variant
    Set area = Target()
    If area Is Nothing Then
        AddBaht = {{กรุณาเลือกช่องจำนวนเงินก่อน}}
        Exit Function
    End If
    If area.Areas.Count > 1 Or area.Columns.Count > 1 Then
        AddBaht = {{ให้เลือกจำนวนเงินทีละคอลัมน์ คำอ่านจะใส่ในคอลัมน์ทางขวา}}
        Exit Function
    End If
    For Each c In area.Cells
        x = KindOf(c, c.Value2)
        If x = 2 Or x = 4 Then
            If Not IsDate(c.Value) Then
                If Len(c.Offset(0, 1).Formula) > 0 Then
                    AddBaht = {{ช่องทางขวาของ }} & c.Address(False, False) & {{ มีข้อมูลอยู่แล้ว ให้แทรกคอลัมน์ว่างก่อน}}
                    Exit Function
                End If
                list.Add c
            End If
        End If
    Next
    If list.Count = 0 Then
        AddBaht = {{ไม่พบตัวเลขในช่วงที่เลือก ถ้าตัวเลขเป็นข้อความ ให้กดปุ่ม ข้อความเป็นตัวเลข ก่อน}}
        Exit Function
    End If
    BeginChange
    For Each c In list
        Keep c.Offset(0, 1), 3
        If c.Offset(0, 1).NumberFormat = "@" Then c.Offset(0, 1).NumberFormat = "General"
        c.Offset(0, 1).Formula = "=BAHTTEXT(" & c.Address(False, False) & ")"
    Next
    AddBaht = {{ใส่คำอ่าน }} & list.Count & {{ ช่อง คำอ่านเปลี่ยนตามเมื่อแก้จำนวนเงิน}}
End Function

' Reads day/month/year or year-month-day; a two-digit or Buddhist year becomes a Christian year. 0 = not a date
Public Function ReadDate(ByVal s As String) As Double
    Dim p As Variant, i As Long, d As Long, m As Long, y As Long, t As Date, names As Variant, full As Variant
    s = Trim$(Digits(Replace(s, ChrW(160), " "), False))
    full = Split({{มกราคม,กุมภาพันธ์,มีนาคม,เมษายน,พฤษภาคม,มิถุนายน,กรกฎาคม,สิงหาคม,กันยายน,ตุลาคม,พฤศจิกายน,ธันวาคม}}, ",")
    names = Split({{ม.ค.,ก.พ.,มี.ค.,เม.ย.,พ.ค.,มิ.ย.,ก.ค.,ส.ค.,ก.ย.,ต.ค.,พ.ย.,ธ.ค.}}, ",")
    For i = 0 To 11
        If InStr(s, full(i)) > 0 Then s = Replace(s, full(i), "/" & (i + 1) & "/"): Exit For
        If InStr(s, names(i)) > 0 Then s = Replace(s, names(i), "/" & (i + 1) & "/"): Exit For
    Next
    s = Replace(Replace(Replace(s, {{พ.ศ.}}, ""), "-", "/"), " ", "")
    s = Replace(s, ".", "/")
    p = Split(s, "/")
    If UBound(p) <> 2 Then Exit Function
    For i = 0 To 2
        If Len(p(i)) = 0 Or Len(p(i)) > 4 Then Exit Function
        If p(i) Like "*[!0-9]*" Then Exit Function
    Next
    If Len(p(0)) = 4 Then
        d = CLng(p(2)): m = CLng(p(1)): y = CLng(p(0))
    Else
        d = CLng(p(0)): m = CLng(p(1)): y = CLng(p(2))
    End If
    If y < 100 Then y = y + 2500
    If y >= 2400 Then y = y - 543
    If m < 1 Or m > 12 Or d < 1 Or d > 31 Or y < 1901 Then Exit Function
    t = DateSerial(y, m, d)
    If Day(t) <> d Then Exit Function
    ReadDate = CDbl(t)
End Function

' A real date whose year is really a Buddhist year, moved back 543 years; unchanged if fine
Public Function FixYear(ByVal v As Double) As Double
    Dim t As Date
    FixYear = v
    If v < 182623 Or v > 2958465 Then Exit Function
    t = CDate(Int(v))
    If Year(t) < 2400 Or Year(t) > 2700 Then Exit Function
    If Day(DateSerial(Year(t) - 543, Month(t), Day(t))) <> Day(t) Then Exit Function
    FixYear = CDbl(DateSerial(Year(t) - 543, Month(t), Day(t))) + (v - Int(v))
End Function

Private Function ThaiDates(ByVal style As Long) As String
    Dim area As Object, c As Variant, v As Variant, kind As Long, n As Long, moved As Long, bad As Long, d As Double, f As String, list As Collection
    f = Choose(style, "[$-D07041E]d mmmm yyyy", "[$-D07041E]d mmm yyyy", "[$-107041E]d mmmm yyyy")
    If TypeName(Selection) = "Range" Then
        If Selection.Cells.CountLarge = 1 And IsEmpty(ActiveCell.Value2) Then
            BeginChange
            Keep ActiveCell, 3
            ActiveCell.NumberFormat = f
            ActiveCell.Value2 = CDbl(Date)
            If ActiveCell.Value2 <> FixYear(ActiveCell.Value2) Then ActiveCell.Value2 = FixYear(ActiveCell.Value2)
            Exit Function
        End If
    End If
    Set area = Target()
    Set list = Filled(area)
    If list.Count = 0 Then
        ThaiDates = {{กรุณาเลือกช่องวันที่ก่อน หรือเลือกช่องว่าง 1 ช่องเพื่อใส่วันที่วันนี้}}
        Exit Function
    End If
    BeginChange
    For Each c In list
        v = c.Value2
        kind = KindOf(c, v)
        If kind = 1 Then
            d = ReadDate(v)
            If d > 0 Then
                Keep c, 3
                c.NumberFormat = f
                c.Value2 = d
                n = n + 1
            Else
                bad = bad + 1
            End If
        ElseIf kind = 2 Or kind = 4 Then
            If IsDate(c.Value) Then
                d = FixYear(v)
                If d <> v And kind = 2 Then
                    Keep c, 3
                    c.Value2 = d
                    moved = moved + 1
                Else
                    Keep c, 2
                End If
                c.NumberFormat = f
                n = n + 1
            Else
                bad = bad + 1
            End If
        End If
    Next
    ThaiDates = {{จัดวันที่แล้ว }} & n & {{ ช่อง ยังเรียงลำดับและคำนวณได้}}
    If moved > 0 Then ThaiDates = ThaiDates & vbCrLf & {{แก้ปี พ.ศ. ที่ Excel เข้าใจเป็นปี ค.ศ. }} & moved & {{ ช่อง}}
    If bad > 0 Then ThaiDates = ThaiDates & vbCrLf & {{ข้ามช่องที่ไม่ใช่วันที่ }} & bad & {{ ช่อง}}
End Function

' ---------- Text to number, spaces ----------
' Returns True and the value when s is a plain amount. Codes such as 0812345678 stay as text.
Public Function PlainNumber(ByVal s As String) As String
    Dim t As String, neg As Boolean, i As Long, p As Variant, g As Variant
    t = Trim$(Digits(Replace(s, ChrW(160), " "), False))
    If Left$(t, 1) = "'" Then t = Trim$(Mid$(t, 2))
    If Left$(t, 1) = "(" And Right$(t, 1) = ")" Then
        neg = True
        t = Trim$(Mid$(t, 2, Len(t) - 2))
    ElseIf Left$(t, 1) = "-" Then
        neg = True
        t = Trim$(Mid$(t, 2))
    End If
    If Len(t) = 0 Then Exit Function
    If t Like "*[!0-9.,]*" Then Exit Function
    p = Split(t, ".")
    If UBound(p) > 1 Then Exit Function
    If UBound(p) = 1 Then
        If Len(p(1)) = 0 Or InStr(p(1), ",") > 0 Then Exit Function
    End If
    If InStr(p(0), ",") > 0 Then
        g = Split(p(0), ",")
        If Len(g(0)) = 0 Or Len(g(0)) > 3 Then Exit Function
        For i = 1 To UBound(g)
            If Len(g(i)) <> 3 Then Exit Function
        Next
    End If
    t = Replace(t, ",", "")
    p = Split(t, ".")
    If Len(p(0)) = 0 Then Exit Function
    If Len(p(0)) > 1 And Left$(p(0), 1) = "0" Then Exit Function
    If Len(Replace(t, ".", "")) > 15 Then Exit Function
    If Len(p(0)) = 13 And UBound(p) = 0 Then
        If IsCitizenId(p(0)) Then Exit Function
    End If
    PlainNumber = IIf(neg, "-", "") & t
End Function

Private Function TextToNumber() As String
    Dim c As Variant, v As Variant, s As String, n As Long, bad As Long, list As Collection, f As String, k As Long
    Set list = Filled(Target())
    If list.Count = 0 Then
        TextToNumber = {{กรุณาเลือกช่องที่มีตัวเลขก่อน}}
        Exit Function
    End If
    BeginChange
    For Each c In list
        v = c.Value2
        If KindOf(c, v) = 1 Then
            s = PlainNumber(v)
            If Len(s) > 0 Then
                f = "General"
                k = InStr(s, ".")
                If k > 0 Then f = "0." & String(Len(s) - k, "0")
                If InStr(v, ",") > 0 Then f = "#,##" & IIf(k > 0, f, "0")
                If CountDigits(v, False) > 0 Then f = DigitFormat(f, True)
                Keep c, 3
                c.NumberFormat = f
                c.Value2 = Val(s)
                n = n + 1
            Else
                bad = bad + 1
            End If
        End If
    Next
    If n = 0 Then
        TextToNumber = {{ไม่พบตัวเลขที่เก็บเป็นข้อความ}}
    Else
        TextToNumber = {{เปลี่ยนเป็นตัวเลขที่คำนวณได้ }} & n & {{ ช่อง}}
    End If
    If bad > 0 Then TextToNumber = TextToNumber & vbCrLf & {{คงเป็นข้อความ }} & bad & {{ ช่อง เช่น หัวตาราง เบอร์โทร รหัสที่ขึ้นต้นด้วย 0 และเลขประจำตัวประชาชน}}
End Function

Public Function CleanSpaces(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    If Trim$(s) = s And InStr(s, "  ") = 0 And Not (s Like "*[" & Chr$(1) & "-" & Chr$(9) & Chr$(11) & "-" & Chr$(31) & ChrW(160) & ChrW(8203) & ChrW(65279) & "]*") Then
        CleanSpaces = s
        Exit Function
    End If
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case AscW(ch)
            Case 160, 9: ch = " "
            Case 8203, -257, 13: ch = ""
            Case 0 To 8, 11, 12, 14 To 31: ch = ""
        End Select
        out = out & ch
    Next
    Do While InStr(out, "  ") > 0
        out = Replace(out, "  ", " ")
    Loop
    CleanSpaces = Trim$(out)
End Function

Private Function TrimCells() As String
    Dim c As Variant, v As Variant, s As String, n As Long, list As Collection
    Set list = Filled(Target())
    If list.Count = 0 Then
        TrimCells = {{กรุณาเลือกช่องก่อน}}
        Exit Function
    End If
    BeginChange
    For Each c In list
        v = c.Value2
        If KindOf(c, v) = 1 Then
            s = CleanSpaces(v)
            If s <> v And Len(s) > 0 And Not IsMixed(c) Then
                Keep c, 1
                PutText c, s
                n = n + 1
            End If
        End If
    Next
    TrimCells = IIf(n = 0, {{ไม่พบช่องว่างเกิน}}, {{ตัดช่องว่างเกิน }} & n & {{ ช่อง}})
End Function

' ---------- Page and font ----------
Private Function PageSetupFor(ByVal way As Long) As String
    With ActiveSheet.PageSetup
        .PaperSize = 9
        .Orientation = way
        .LeftMargin = Application.CentimetersToPoints(IIf(way = 1, 3, 2))
        .RightMargin = Application.CentimetersToPoints(2)
        .TopMargin = Application.CentimetersToPoints(IIf(way = 1, 2, 3))
        .BottomMargin = Application.CentimetersToPoints(2)
        .HeaderMargin = Application.CentimetersToPoints(1)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .CenterHeader = "- &P -"
        .DifferentFirstPageHeaderFooter = True
    End With
    PageSetupFor = {{ตั้ง A4 }} & IIf(way = 1, {{แนวตั้ง ขอบซ้าย 3 ขวา 2 ซม.}}, {{แนวนอน ขอบบน 3 ซม. ด้านอื่น 2 ซม.}}) & {{ พอดี 1 หน้ากว้าง และใส่เลขหน้าตั้งแต่หน้า 2 แล้ว คำสั่งนี้ย้อนกลับอัตโนมัติไม่ได้}}
End Function

Private Function RepeatRows() As String
    If TypeName(Selection) <> "Range" Then Exit Function
    If Selection.Areas(1).Rows.Count > 10 Then
        RepeatRows = {{ให้เลือกเฉพาะแถวหัวตาราง ไม่เกิน 10 แถว}}
        Exit Function
    End If
    ActiveSheet.PageSetup.PrintTitleRows = Selection.Areas(1).EntireRow.Address
    RepeatRows = {{หัวตารางแถว }} & Replace(Selection.Areas(1).EntireRow.Address(False, False), ":", "-") & {{ จะพิมพ์ซ้ำทุกหน้า}}
End Function

Private Function BadFont() As String
    BadFont = "TH SarabunIT" & ChrW(3673)
End Function

Private Function GovFont(ByVal which As Long) As String
    GovFont = IIf(which = 2, "TH Sarabun New", "TH SarabunPSK")
End Function

' Excel has no list of fonts, so look for the file; a miss is only a hint, not a reason to stop
Private Function FontHint(ByVal which As Long) As String
    Dim a As Variant, f As Variant, names As Variant
    If InStr(Application.OperatingSystem, "Mac") > 0 Then Exit Function
    If which = 2 Then
        names = Array("THSarabun*New*.ttf", "TH Sarabun*New*.ttf")
    Else
        names = Array("THSarabun.ttf", "THSarabun_*.ttf", "THSarabun*PSK*.ttf", "TH Sarabun.ttf", "TH Sarabun*PSK*.ttf")
    End If
    For Each a In Array(Environ$("WINDIR") & "\Fonts\", Environ$("LOCALAPPDATA") & "\Microsoft\Windows\Fonts\")
        For Each f In names
            If HasFile(a & f) Then Exit Function
        Next
    Next
    FontHint = {{ไม่พบไฟล์ฟอนต์ }} & GovFont(which) & {{ ในเครื่องนี้ ถ้าตัวอักษรแสดงไม่ถูกต้อง ให้ติดตั้งฟอนต์ หรือเลือกอีกแบบ}}
End Function

Private Function HasFile(ByVal p As String) As Boolean
    On Error Resume Next
    HasFile = Len(Dir$(p)) > 0
End Function

Private Function GovText(ByVal which As Long) As String
    Dim area As Object, c As Object
    Set area = Target()
    If area Is Nothing Then
        GovText = {{กรุณาเลือกช่องที่มีข้อมูลก่อน}}
        Exit Function
    End If
    BeginChange
    For Each c In area.Areas
        KeepFont c
    Next
    area.Font.Name = GovFont(which)
    area.Font.Size = 16
    area.EntireRow.AutoFit
    GovText = FontHint(which)
End Function

Private Sub KeepFont(ByVal r As Object)
    If IsNull(r.Font.Name) Or IsNull(r.Font.Size) Then
        If r.Cells.CountLarge = 1 Then Exit Sub
        KeepFont Half(r, False)
        KeepFont Half(r, True)
        Exit Sub
    End If
    AddEntry r, 4
    uFont(uCount) = r.Font.Name
    uSize(uCount) = r.Font.Size
End Sub

' Blocks that use the font nm go into found; cells that mix fonts are counted
Private Sub FindFont(ByVal r As Object, ByVal nm As String, ByVal found As Collection, ByRef mixed As Long)
    If IsNull(r.Font.Name) Then
        If r.Cells.CountLarge = 1 Then
            mixed = mixed + 1
            Exit Sub
        End If
        FindFont Half(r, False), nm, found, mixed
        FindFont Half(r, True), nm, found, mixed
    ElseIf r.Font.Name = nm Then
        found.Add r
    End If
End Sub

' ---------- Whole file ----------
' Unprotected worksheets; the names of protected ones go into left
Private Function OpenSheets(ByRef locked As String) As Collection
    Dim found As New Collection, w As Object
    Set OpenSheets = found
    For Each w In ActiveWorkbook.Worksheets
        If w.ProtectContents Then
            locked = locked & vbCrLf & {{ข้ามชีตที่ถูกป้องกัน: }} & w.Name
        Else
            found.Add w
        End If
    Next
End Function

Private Function FixFont(ByVal which As Long) As String
    Dim hint As String, w As Variant, c As Variant, v As Variant, bad As String, good As String, n As Long, mixed As Long, locked As String, kind As Long, s As String, sheets As Collection, blocks As Collection, b As Variant
    bad = BadFont()
    good = GovFont(which)
    Set sheets = OpenSheets(locked)
    BeginChange
    For Each w In sheets
        Set blocks = New Collection
        FindFont w.UsedRange, bad, blocks, mixed
        For Each b In blocks
            For Each c In Filled(b)
                v = c.Value2
                kind = KindOf(c, v)
                Keep c, 7
                c.Font.Name = good
                If kind = 1 Then
                    s = ConvertText(v, True)
                    If s <> v Then PutText c, s
                ElseIf kind = 2 Or kind = 4 Then
                    If c.NumberFormat <> "@" Then c.NumberFormat = DigitFormat(c.NumberFormat, True)
                End If
                n = n + 1
            Next
        Next
    Next
    If n = 0 Then
        FixFont = {{ไม่พบฟอนต์ }} & bad
    Else
        FixFont = {{เปลี่ยนเป็น }} & good & " " & n & {{ ช่อง และแสดงเป็นเลขไทยแล้ว}}
        hint = FontHint(which)
        If Len(hint) > 0 Then FixFont = FixFont & vbCrLf & hint
    End If
    If mixed > 0 Then FixFont = FixFont & vbCrLf & {{มีช่องที่ใช้หลายฟอนต์ปนกัน }} & mixed & {{ ช่อง ให้ตรวจเอง}}
    FixFont = FixFont & locked
End Function

' Corrects the listed misspellings and the spacing around repetition marks
Public Function FixText(ByVal s As String) As String
    Dim p As Variant, w As Variant, i As Long, m As Variant, f As Long, a As String, b As String
    For Each p In WordPairs()
        w = Split(p, "=")
        i = InStr(s, w(0))
        Do While i > 0
            If SkipWord(s, i, CStr(w(0))) Then
                i = InStr(i + Len(w(0)), s, w(0))
            Else
                s = Left$(s, i - 1) & w(1) & Mid$(s, i + Len(w(0)))
                i = InStr(i + Len(w(1)), s, w(0))
            End If
        Loop
    Next
    For Each m In Array({{ๆ}}, {{ฯลฯ}})
        i = InStr(s, m)
        Do While i > 0
            a = ""
            If i > 1 Then a = Mid$(s, i - 1, 1)
            b = Mid$(s, i + Len(m), 1)
            f = MarkFault(a, b)
            If f >= 2 Then s = Left$(s, i + Len(m) - 1) & " " & Mid$(s, i + Len(m))
            If f = 1 Or f = 3 Then
                s = Left$(s, i - 1) & " " & Mid$(s, i)
                i = i + 1
            End If
            i = InStr(i + Len(m), s, m)
        Loop
    Next
    FixText = s
End Function

Private Function FixSpelling() As String
    Dim w As Variant, c As Variant, v As Variant, s As String, hits As New Collection, t As String, n As Long, locked As String, p As Variant, k As Long, shown As Long, total() As Long, pairs As Variant, i As Long, marks As Long, sheets As Collection
    pairs = WordPairs()
    ReDim total(0 To UBound(pairs))
    Set sheets = OpenSheets(locked)
    For Each w In sheets
        For Each c In Filled(w.UsedRange, 1)
            v = c.Value2
            If FixText(v) <> v Then
                If KindOf(c, v) = 1 Then
                    hits.Add c
                    For i = 0 To UBound(pairs)
                        total(i) = total(i) + CountWord(v, Split(pairs(i), "=")(0))
                    Next
                    marks = marks + CountMarks(v, {{ๆ}}) + CountMarks(v, {{ฯลฯ}})
                End If
            End If
        Next
    Next
    If hits.Count = 0 Then
        FixSpelling = {{ไม่พบคำผิดในรายการที่ตรวจ และไม้ยมกเว้นวรรคถูกแล้ว (ตรวจเฉพาะคำที่ผิดบ่อย ไม่ใช่ทุกคำ)}} & locked
        Exit Function
    End If
    For i = 0 To UBound(pairs)
        If total(i) > 0 Then
            shown = shown + 1
            If shown <= 15 Then t = t & Replace(pairs(i), "=", " > ") & "  (" & total(i) & ")" & vbCrLf
        End If
    Next
    If shown > 15 Then t = t & "..." & vbCrLf
    If marks > 0 Then t = t & {{เว้นวรรคหน้าและหลัง ๆ และ ฯลฯ  }} & "(" & marks & ")" & vbCrLf
    If Not Ask({{พบจุดที่ควรแก้ใน }} & hits.Count & {{ ช่อง (ทุกชีต)}} & vbCrLf & vbCrLf & t & vbCrLf & {{แก้ทั้งหมดหรือไม่ ถ้าเป็นชื่อเฉพาะหรือข้อความที่คัดลอกมาอ้างอิง ให้ตอบ No}}) Then Exit Function
    BeginChange
    For Each c In hits
        s = FixText(c.Value2)
        If IsMixed(c) And Len(s) <> Len(c.Value2) Then
            skipped = skipped + 1
        Else
            Keep c, 1
            PutText c, s
            n = n + 1
        End If
    Next
    FixSpelling = {{แก้แล้ว }} & n & {{ ช่อง}}
    If skipped > 0 Then FixSpelling = FixSpelling & vbCrLf & {{ข้ามช่องที่มีหลายรูปแบบตัวอักษร }} & skipped & {{ ช่อง}}
    FixSpelling = FixSpelling & locked
End Function

' ---------- Citizen ID numbers ----------
' 0 not an ID-like value, 1 valid, 2 wrong
Public Function IdState(ByVal s As String) As Long
    Dim t As String
    t = Replace(Replace(Trim$(Digits(s, False)), "-", ""), " ", "")
    If Len(t) < 10 Or t Like "*[!0-9]*" Then Exit Function
    IdState = IIf(IsCitizenId(t), 1, 2)
End Function

Private Function IdText(ByVal v As Variant) As String
    If VarType(v) = 8 Then
        IdText = v
    ElseIf v > 999999999 And v < 1E+15 Then
        If v = Int(v) Then IdText = Format$(v, "0")
    End If
End Function

Private Function CheckIds() As String
    Dim c As Variant, v As Variant, good As Long, bad As Long, st As Long, list As Collection
    Set list = Filled(Target())
    If list.Count = 0 Then
        CheckIds = {{กรุณาเลือกคอลัมน์เลขประจำตัวประชาชนก่อน}}
        Exit Function
    End If
    BeginChange
    For Each c In list
        v = c.Value2
        If KindOf(c, v) > 0 Then
            st = IdState(IdText(v))
            If st = 1 Then good = good + 1
            If st = 2 Then
                bad = bad + 1
                Keep c, 8
                c.Interior.Color = 65535
            End If
        End If
    Next
    CheckIds = {{เลขถูกต้องตามสูตรตรวจ }} & good & {{ ช่อง}} & vbCrLf & {{เลขผิดหรือไม่ครบ 13 หลัก }} & bad & {{ ช่อง}}
    If bad > 0 Then CheckIds = CheckIds & {{ ระบายสีเหลืองไว้แล้ว}}
    CheckIds = CheckIds & vbCrLf & {{ตรวจรูปแบบเลขเท่านั้น ไม่ได้ยืนยันว่ามีบุคคลนี้จริง}}
End Function

Private Function MaskText(ByVal v As Variant) As String
    Dim s As String, a As Variant
    If VarType(v) <> 8 Then
        s = IdText(v)
        If Len(s) = 13 Then
            If IsCitizenId(s) Then MaskText = MaskOne(s)
        End If
        Exit Function
    End If
    If CountDigits(v, True) + CountDigits(v, False) < 13 Then Exit Function
    If Len(FindIds(v)) = 0 Then Exit Function
    s = v
    For Each a In Split(FindIds(v), "|")
        s = Replace(s, a, MaskOne(a))
    Next
    MaskText = s
End Function

Private Function MaskIds() As String
    Dim w As Variant, c As Variant, v As Variant, s As String, hits As New Collection, inFormula As Long, locked As String, kind As Long, sheets As Collection
    Set sheets = OpenSheets(locked)
    For Each w In sheets
        For Each c In Filled(w.UsedRange, 2)
            v = c.Value2
            If Len(MaskText(v)) > 0 Then
                kind = KindOf(c, v)
                If kind > 0 Then
                    If kind > 2 Then inFormula = inFormula + 1 Else hits.Add c
                End If
            End If
        Next
    Next
    If hits.Count = 0 Then
        MaskIds = {{ไม่พบเลขประจำตัวประชาชน 13 หลักที่ถูกต้อง}}
    Else
        If Not Ask({{พบเลขประจำตัวประชาชน }} & hits.Count & {{ ช่อง (ทุกชีต) ต้องการปิดเป็น x เหลือ 3 หลักท้ายหรือไม่ (ควรทำกับสำเนา)}}) Then Exit Function
        BeginChange
        For Each c In hits
            s = MaskText(c.Value2)
            Keep c, 3
            PutText c, s
        Next
        MaskIds = {{ปิดแล้ว }} & hits.Count & {{ ช่อง กรุณาตรวจข้อคิดเห็น รูปภาพ และเลขที่พิมพ์ผิดด้วยตนเอง}}
    End If
    If inFormula > 0 Then MaskIds = MaskIds & vbCrLf & {{เลขที่ได้จากสูตรไม่ถูกปิด }} & inFormula & {{ ช่อง}}
    MaskIds = MaskIds & locked
End Function

' ---------- Check and clean ----------
Private Function Report() As String
    Dim w As Object, c As Variant, v As Variant, kind As Long, a As Long, t As Long, asText As Long, wrongYear As Long, bad As Long, words As Long, ids As Long, errs As Long, hidden As Long, spaces As Long, nm As String, x As Variant, r As Long, k As Long, blocks As Collection
    nm = BadFont()
    Application.ScreenUpdating = False
    For Each w In ActiveWorkbook.Worksheets
        If w.Visible <> -1 Then hidden = hidden + 1
        v = w.UsedRange.Value2
        For r = 1 To w.UsedRange.Rows.Count
            For k = 1 To w.UsedRange.Columns.Count
                If IsArray(v) Then x = v(r, k) Else x = v
                If IsError(x) Then
                    errs = errs + 1
                ElseIf VarType(x) = 8 Then
                    If CountDigits(x, True) > 0 Then a = a + 1
                    If CountDigits(x, False) > 0 Then t = t + 1
                    ' Formula cells are asked about only when the text has something to report
                    If Len(PlainNumber(x)) > 0 Then
                        If Not w.UsedRange.Cells(r, k).HasFormula Then asText = asText + 1
                    End If
                    If FixText(x) <> x Then
                        If Not w.UsedRange.Cells(r, k).HasFormula Then words = words + 1
                    End If
                    If CleanSpaces(x) <> x Then
                        If Not w.UsedRange.Cells(r, k).HasFormula Then spaces = spaces + 1
                    End If
                    If Len(x) >= 13 Then
                        If Len(MaskText(x)) > 0 Then ids = ids + 1
                    End If
                ElseIf VarType(x) = 5 Then
                    If x >= 1000000000000# Then
                        If Len(MaskText(x)) > 0 Then ids = ids + 1
                    ElseIf x > 182623 And x < 366000 Then
                        If FixYear(x) <> x Then
                            If IsDate(w.UsedRange.Cells(r, k).Value) Then wrongYear = wrongYear + 1
                        End If
                    End If
                End If
            Next
        Next
        Set blocks = New Collection
        FindFont w.UsedRange, nm, blocks, kind
        For Each c In blocks
            bad = bad + Application.WorksheetFunction.CountA(c)
        Next
    Next
    Report = {{ตรวจ }} & ActiveWorkbook.Worksheets.Count & {{ ชีต}} & vbCrLf
    If a > 0 And t > 0 Then Report = Report & {{! ข้อความใช้เลขอารบิก }} & a & {{ ช่อง และเลขไทย }} & t & {{ ช่อง ปนกัน}} & vbCrLf
    If asText > 0 Then Report = Report & {{! ตัวเลขเก็บเป็นข้อความ คำนวณไม่ได้ }} & asText & {{ ช่อง}} & vbCrLf
    If wrongYear > 0 Then Report = Report & {{! วันที่ใช้ปี พ.ศ. แต่ Excel เข้าใจเป็น ค.ศ. }} & wrongYear & {{ ช่อง}} & vbCrLf
    If errs > 0 Then Report = Report & {{! สูตรผิดพลาด เช่น #N/A }} & errs & {{ ช่อง}} & vbCrLf
    If bad > 0 Then Report = Report & {{! ใช้ฟอนต์ }} & nm & " " & bad & {{ ช่อง}} & vbCrLf
    If words > 0 Then Report = Report & {{! คำผิดหรือไม้ยมกที่ไม่เว้นวรรค }} & words & {{ ช่อง}} & vbCrLf
    If spaces > 0 Then Report = Report & {{! ช่องว่างเกิน }} & spaces & {{ ช่อง}} & vbCrLf
    If ids > 0 Then Report = Report & {{! มีเลขประจำตัวประชาชน }} & ids & {{ ช่อง ตรวจก่อนเผยแพร่}} & vbCrLf
    If hidden > 0 Then Report = Report & {{! มีชีตที่ซ่อนอยู่ }} & hidden & {{ ชีต}} & vbCrLf
    If InStr(Report, "!") = 0 Then Report = Report & {{ไม่พบจุดที่ต้องแก้ในรายการที่ตรวจ}}
End Function

Private Function CleanFile() As String
    If Not Ask({{ล้างชื่อผู้เขียน บริษัท หัวเรื่อง และคุณสมบัติอื่นของไฟล์นี้หรือไม่ ย้อนกลับไม่ได้ ควรทำกับสำเนาก่อนส่งออก}}) Then Exit Function
    ActiveWorkbook.RemoveDocumentInformation 8
    ActiveWorkbook.RemovePersonalInformation = True
    CleanFile = {{ล้างแล้ว ให้กดบันทึกไฟล์อีกครั้ง ข้อคิดเห็นและชีตที่ซ่อนยังอยู่}}
End Function

' ---------- Shared with the Word tools (copied in by build.py) ----------
