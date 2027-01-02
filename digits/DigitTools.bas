Attribute VB_Name = "DigitTools"
Option Explicit

' ThaiDigits for Microsoft Word 2.3.2 - created by Arthit Fischer
' {{...}} is Thai text; build.py turns it into U("hex") so the module does not
' depend on the code page of the PC.

Private Const STYLE_ARABIC As Long = 0
Private Const STYLE_THAI As Long = 54

' ---------- Ribbon buttons ----------
Public Sub TD_DocToThai(control As Object): RunDocument True: End Sub
Public Sub TD_DocToArabic(control As Object): RunDocument False: End Sub
Public Sub TD_SelToThai(control As Object): RunSelection True: End Sub
Public Sub TD_SelToArabic(control As Object): RunSelection False: End Sub
Public Sub TD_AutoToThai(control As Object): RunTool "autothai": End Sub
Public Sub TD_AutoToArabic(control As Object): RunTool "autoarabic": End Sub
Public Sub TD_Baht(control As Object): RunTool "baht": End Sub
Public Sub TD_Date(control As Object): RunTool "date": End Sub
Public Sub TD_Page(control As Object): RunTool "page": End Sub
Public Sub TD_PageNo(control As Object): RunTool "pageno": End Sub
Public Sub TD_FixFont(control As Object): RunTool "fix" & control.Tag: End Sub
Public Sub TD_DateShort(control As Object): RunTool "dateshort": End Sub
Public Sub TD_DateBlank(control As Object): RunTool "dateblank": End Sub
Public Sub TD_Year(control As Object): RunTool "year": End Sub
Public Sub TD_Form(control As Object): RunTool "form" & control.Tag: End Sub
Public Sub TD_Bib(control As Object): RunTool "bib": End Sub
Public Sub TD_Spell(control As Object): RunTool "spell": End Sub
Public Sub TD_Clean(control As Object): RunTool "clean": End Sub
Public Sub TD_Font16(control As Object): RunTool "gov" & control.Tag: End Sub
Public Sub TD_Para(control As Object): RunTool "para": End Sub
Public Sub TD_MaskId(control As Object): RunTool "mask": End Sub
Public Sub TD_Phrase(control As Object): RunTool "phrase" & control.Tag: End Sub
Public Sub TD_Manual(control As Object): OpenWeb "https://arthitf.github.io/arunlab/digits/": End Sub
Public Sub TD_Home(control As Object): OpenWeb "https://arthitf.github.io/arunlab/": End Sub
Public Sub TD_Check(control As Object): RunTool "check": End Sub

' Alt+F8 entry points
Public Sub Arabic2thai(): RunDocument True: End Sub
Public Sub Thai2Arabic(): RunDocument False: End Sub

' ---------- Shared ----------
Private Function Ready() As Boolean
    If Documents.Count = 0 Then
        Tell {{กรุณาเปิดเอกสารก่อน}}
    ElseIf ActiveDocument.ProtectionType <> -1 Then
        Tell {{เอกสารนี้ถูกป้องกันการแก้ไข จึงแก้ไขไม่ได้}}
    Else
        Ready = True
    End If
End Function

Private Sub Tell(ByVal s As String)
    MsgBox s, 64, {{งานราชการ}}
End Sub

Private Sub Failed(ByVal s As String)
    MsgBox {{ทำรายการไม่สำเร็จ ถ้าเอกสารเปลี่ยนไปบางส่วน ให้กด Ctrl + Z}} & vbCrLf & s, 48, {{งานราชการ}}
End Sub

' One Ctrl+Z for the whole command; where Word lacks this, the command still runs
Private Sub GroupUndo(ByVal starting As Boolean)
    On Error Resume Next
    If starting Then
        Application.UndoRecord.StartCustomRecord {{งานราชการ}}
    Else
        Application.UndoRecord.EndCustomRecord
    End If
End Sub

Private Sub OpenWeb(ByVal url As String)
    On Error GoTo Oops
    If Documents.Count > 0 Then
        ActiveDocument.FollowHyperlink url
    Else
        ThisDocument.FollowHyperlink url
    End If
    Exit Sub
Oops:
    Tell {{เปิดเว็บไม่ได้ ให้เปิดเองที่ }} & url
End Sub

Private Sub RunTool(ByVal what As String)
    Dim undoOpen As Boolean, note As String
    On Error GoTo Oops
    If Not Ready() Then Exit Sub
    If what = "check" Then
        Tell Report()
        Exit Sub
    End If
    GroupUndo True
    undoOpen = True
    Select Case what
        Case "autothai": note = AutoNumbers(True)
        Case "autoarabic": note = AutoNumbers(False)
        Case "baht": note = InsertBaht()
        Case "date": note = InsertDate(False)
        Case "dateshort": note = InsertDate(True)
        Case "dateblank": InsertBlankDate
        Case "year": note = SwapYears()
        Case "bib": note = BibParagraph()
        Case "spell": note = FixSpelling()
        Case "clean": note = CleanFile()
        Case "gov1", "gov2": note = GovText(CLng(Right$(what, 1)))
        Case "para": note = GovParagraph()
        Case "mask": note = MaskIds()
        Case "page": note = PageLayout()
        Case "pageno": note = PageNumber()
        Case "fix1", "fix2": note = FixFont(CLng(Right$(what, 1)))
        Case Else
            If Left$(what, 6) = "phrase" Then InsertPhrase CLng(Mid$(what, 7))
            If Left$(what, 4) = "form" Then note = InsertForm(CLng(Mid$(what, 5)))
    End Select
Done:
    If undoOpen Then GroupUndo False
    Application.ScreenUpdating = True
    If Len(note) > 0 Then Tell note
    Exit Sub
Oops:
    Failed Err.Description
    note = ""
    Resume Done
End Sub

' ---------- Digits ----------
Private Sub RunDocument(ByVal toThai As Boolean)
    Dim story As Object, part As Object, n As Long, hadCodes As Boolean, undoOpen As Boolean, ok As Boolean
    On Error GoTo Oops
    If Not Ready() Then Exit Sub
    Application.ScreenUpdating = False
    GroupUndo True
    undoOpen = True
    ' With field codes on screen, Find would also change the codes themselves
    hadCodes = ActiveWindow.View.ShowFieldCodes
    If hadCodes Then ActiveWindow.View.ShowFieldCodes = False
    ' Touching a header first makes Word list every header and footer story
    n = ActiveDocument.Sections(1).Headers(1).Range.StoryType
    n = 0
    For Each story In ActiveDocument.StoryRanges
        Set part = story
        Do While Not part Is Nothing
            ' Story 4 is comments, which belong to the people who wrote them
            If part.StoryType <> 4 Then n = n + ReplaceDigits(part, toThai)
            If part.StoryType >= 6 And part.StoryType <= 11 Then n = n + ReplaceInShapes(part, toThai)
            Set part = part.NextStoryRange
        Loop
    Next
    ok = True
Done:
    If hadCodes Then ActiveWindow.View.ShowFieldCodes = True
    If undoOpen Then GroupUndo False
    Application.ScreenUpdating = True
    If ok Then Finish n
    Exit Sub
Oops:
    Failed Err.Description
    Resume Done
End Sub

Private Sub RunSelection(ByVal toThai As Boolean)
    Dim c As Object, r As Object, n As Long, undoOpen As Boolean, ok As Boolean
    On Error GoTo Oops
    If Not Ready() Then Exit Sub
    If Selection.Start = Selection.End Then
        Tell {{กรุณาเลือกข้อความที่ต้องการแปลงก่อน}}
        Exit Sub
    End If
    Application.ScreenUpdating = False
    GroupUndo True
    undoOpen = True
    If Selection.Type = 4 Then
        For Each c In Selection.Cells
            n = n + ReplaceDigits(c.Range, toThai)
        Next
    Else
        Set r = Selection.Range
        n = ReplaceDigits(r, toThai)
    End If
    ok = True
Done:
    If undoOpen Then GroupUndo False
    Application.ScreenUpdating = True
    If ok Then Finish n
    Exit Sub
Oops:
    Failed Err.Description
    Resume Done
End Sub

Private Sub Finish(ByVal n As Long)
    If n = 0 Then
        Tell {{ไม่พบตัวเลขที่ต้องแปลง}}
    Else
        Application.StatusBar = {{แปลงแล้ว }} & n & {{ ตัว}}
    End If
End Sub

Private Function ReplaceDigits(ByVal target As Object, ByVal toThai As Boolean) As Long
    Dim before As Long, at As Long, keep As Collection, r As Object
    before = CountDigits(target.Text, toThai)
    If before = 0 Then Exit Function
    Set keep = New Collection
    CollectLinks target, toThai, keep
    ' Web addresses and e-mail stop working in Thai digits, so work around them
    at = target.Start
    For Each r In keep
        If r.Start > at Then SwapPart target, at, r.Start, toThai
        If r.End > at Then at = r.End
    Next
    If at = target.Start Then
        SwapDigits target, toThai
    ElseIf target.End > at Then
        SwapPart target, at, target.End, toThai
    End If
    ' A part that crosses table cells can grow over a link; put such a link back
    For Each r In keep
        SwapDigits r, Not toThai
    Next
    ' With Track Changes on, the old digits stay in the text as deletions
    If ActiveDocument.TrackRevisions Then
        ReplaceDigits = before
    Else
        ReplaceDigits = before - CountDigits(target.Text, toThai)
    End If
End Function

Private Sub SwapPart(ByVal target As Object, ByVal a As Long, ByVal b As Long, ByVal toThai As Boolean)
    Dim r As Object
    Set r = target.Duplicate
    r.SetRange a, b
    SwapDigits r, toThai
End Sub

Private Sub SwapDigits(ByVal target As Object, ByVal toThai As Boolean)
    Dim i As Long, r As Object, s As String, a As Long, b As Long
    s = target.Text
    If Len(s) = 1 Then
        ' Find on a range equal to the search text would run past the range
        If CountDigits(s, toThai) = 1 Then target.Text = Digits(s, toThai)
        Exit Sub
    End If
    If toThai Then
        a = 48: b = 3664
    Else
        a = 3664: b = 48
    End If
    For i = 0 To 9
        If InStr(s, ChrW(a + i)) > 0 Then
            Set r = target.Duplicate
            With r.Find
                .ClearFormatting
                .Replacement.ClearFormatting
                .Text = ChrW(a + i)
                .Replacement.Text = ChrW(b + i)
                .Forward = True
                .Wrap = 0
                .Format = False
                .MatchCase = False
                .MatchWholeWord = False
                .MatchWildcards = False
                .MatchSoundsLike = False
                .MatchAllWordForms = False
                .Execute Replace:=2
            End With
        End If
    Next
End Sub

Private Sub CollectLinks(ByVal target As Object, ByVal toThai As Boolean, ByVal keep As Collection)
    Const MAILCHARS As String = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789._-+"
    Const URLCHARS As String = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789._-+/:?&=%#~@"
    Dim h As Object, s As String
    If Not toThai Then Exit Sub
    For Each h In target.Hyperlinks
        If Len(h.Address) > 0 Then AddLink h.Range, keep
    Next
    s = LCase$(target.Text)
    If InStr(s, "@") > 0 Then FindLinks target, "@", MAILCHARS, MAILCHARS, keep
    If InStr(s, "http") > 0 Then FindLinks target, "http", "", URLCHARS, keep
    If InStr(s, "www.") > 0 Then FindLinks target, "www.", "", URLCHARS, keep
End Sub

Private Sub FindLinks(ByVal target As Object, ByVal key As String, ByVal leftChars As String, ByVal rightChars As String, ByVal keep As Collection)
    Dim r As Object, hit As Object, last As Long
    Set r = target.Duplicate
    SetFind r, key
    r.Find.MatchCase = False
    last = -1
    Do While r.Find.Execute
        If r.Start <= last Or Not r.InRange(target) Then Exit Do
        last = r.Start
        Set hit = r.Duplicate
        If Len(leftChars) > 0 Then hit.MoveStartWhile leftChars, -1073741823
        hit.MoveEndWhile rightChars, 1073741823
        AddLink hit, keep
        r.Collapse 0
    Loop
End Sub

Private Sub AddLink(ByVal r As Object, ByVal keep As Collection)
    Dim i As Long
    ' A link that already holds Thai digits is left out: it cannot be told apart later
    If CountDigits(r.Text, True) > 0 And CountDigits(r.Text, False) = 0 Then
        For i = 1 To keep.Count
            If keep(i).Start = r.Start And keep(i).End = r.End Then Exit Sub
            If keep(i).Start > r.Start Then
                keep.Add r.Duplicate, , i
                Exit Sub
            End If
        Next
        keep.Add r.Duplicate
    End If
End Sub

' Text boxes inside headers and footers are not part of StoryRanges
Private Function ReplaceInShapes(ByVal part As Object, ByVal toThai As Boolean) As Long
    Dim s As Object, has As Boolean
    On Error Resume Next
    For Each s In part.ShapeRange
        has = False
        has = s.TextFrame.HasText
        If has Then ReplaceInShapes = ReplaceInShapes + ReplaceDigits(s.TextFrame.TextRange, toThai)
        Err.Clear
    Next
End Function

Private Function CountDigits(ByVal s As String, ByVal arabic As Boolean) As Long
    Dim i As Long, a As Long
    a = IIf(arabic, 48, 3664)
    For i = 0 To 9
        CountDigits = CountDigits + Len(s) - Len(Replace(s, ChrW(a + i), ""))
    Next
End Function

Private Function Digits(ByVal s As String, ByVal toThai As Boolean) As String
    Dim i As Long
    For i = 0 To 9
        If toThai Then
            s = Replace(s, ChrW(48 + i), ChrW(3664 + i))
        Else
            s = Replace(s, ChrW(3664 + i), ChrW(48 + i))
        End If
    Next
    Digits = s
End Function

' ---------- Automatic numbers ----------
Private Function AutoNumbers(ByVal toThai As Boolean) As String
    Dim lt As Object, lv As Object, sec As Object, n As Long, a As Long, b As Long
    a = IIf(toThai, STYLE_ARABIC, STYLE_THAI)
    b = IIf(toThai, STYLE_THAI, STYLE_ARABIC)
    For Each lt In ActiveDocument.ListTemplates
        For Each lv In lt.ListLevels
            If lv.NumberStyle = a And Len(lv.NumberFormat) > 0 Then
                lv.NumberStyle = b
                n = n + 1
            End If
        Next
    Next
    For Each sec In ActiveDocument.Sections
        If sec.Footers(1).PageNumbers.NumberStyle = a Then sec.Footers(1).PageNumbers.NumberStyle = b
    Next
    If ActiveDocument.Footnotes.Count > 0 Then ActiveDocument.Footnotes.NumberStyle = b
    If ActiveDocument.Endnotes.Count > 0 Then ActiveDocument.Endnotes.NumberStyle = b
    AutoNumbers = {{เปลี่ยนเลขข้อ เลขหน้า และเลขเชิงอรรถอัตโนมัติแล้ว}}
End Function

' ---------- Money and dates ----------
Private Function InsertBaht() As String
    Dim r As Object, tail As Object, s As String, words As String, baht As String
    baht = {{บาท}}
    Set r = Selection.Range
    If r.Start = r.End Then
        r.MoveStartWhile NumberChars(), -1073741823
        r.MoveEndWhile NumberChars(), 1073741823
    End If
    s = Digits(r.Text, False)
    s = Replace(Replace(Replace(Replace(Replace(Replace(s, ",", ""), " ", ""), baht, ""), ChrW(160), ""), vbCr, ""), Chr$(7), "")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    words = BahtText(s)
    If Len(words) = 0 Then
        InsertBaht = {{กรุณาวางเคอร์เซอร์ที่จำนวนเงิน หรือเลือกจำนวนเงินก่อน เช่น 1,250.50}}
        Exit Function
    End If
    TrimPick r, "."
    If InStr(r.Text, baht) = 0 Then
        Set tail = r.Duplicate
        tail.Collapse 0
        tail.MoveEnd 1, 4
        If Left$(LTrim$(tail.Text), 3) = baht Then
            r.End = r.End + InStr(tail.Text, baht) + 2
        Else
            r.InsertAfter " " & baht
        End If
    End If
    r.InsertAfter " (" & words & ")"
    r.Collapse 0
    r.Select
End Function

' Drops spaces, paragraph marks and the end-of-cell mark from the end of a picked range
Private Sub TrimPick(ByVal r As Object, ByVal also As String)
    Do While r.End > r.Start
        If InStr(" " & vbCr & Chr$(7) & also, Right$(r.Text, 1)) = 0 Then Exit Do
        r.MoveEnd 1, -1
    Loop
End Sub

' What is selected, as ranges. Selection.Range of a table column also covers its neighbours.
Private Function Picked() As Collection
    Dim found As New Collection, c As Object, r As Object
    If Selection.Type = 4 Then
        For Each c In Selection.Cells
            Set r = c.Range
            r.MoveEnd 1, -1
            found.Add r
        Next
    Else
        found.Add Selection.Range
    End If
    Set Picked = found
End Function

Private Function NumberChars() As String
    Dim i As Long
    NumberChars = "0123456789,."
    For i = 0 To 9
        NumberChars = NumberChars & ChrW(3664 + i)
    Next
End Function

Public Function BahtText(ByVal s As String) As String
    Dim p As Long, whole As String, frac As String, i As Long
    p = InStr(s, ".")
    If p > 0 Then
        whole = Left$(s, p - 1)
        frac = Mid$(s, p + 1)
    Else
        whole = s
    End If
    If Len(whole) = 0 And Len(frac) = 0 Then Exit Function
    If Len(whole) > 15 Or Len(frac) > 2 Then Exit Function
    For i = 1 To Len(whole & frac)
        If InStr("0123456789", Mid$(whole & frac, i, 1)) = 0 Then Exit Function
    Next
    frac = Left$(frac & "00", 2)
    Do While Left$(whole, 1) = "0"
        whole = Mid$(whole, 2)
    Loop
    If Len(whole) = 0 And frac = "00" Then
        BahtText = {{ศูนย์บาทถ้วน}}
        Exit Function
    End If
    If Len(whole) > 0 Then BahtText = ReadNumber(whole) & {{บาท}}
    If frac = "00" Then
        BahtText = BahtText & {{ถ้วน}}
    Else
        BahtText = BahtText & ReadNumber(frac) & {{สตางค์}}
    End If
End Function

Private Function ReadNumber(ByVal s As String) As String
    Dim names As Variant, units As Variant, i As Long, d As Long, place As Long, higher As Boolean, out As String
    If Len(s) > 6 Then
        out = ReadNumber(Left$(s, Len(s) - 6)) & {{ล้าน}}
        s = Right$(s, 6)
        higher = True
    End If
    names = Split({{,หนึ่ง,สอง,สาม,สี่,ห้า,หก,เจ็ด,แปด,เก้า}}, ",")
    units = Split({{,สิบ,ร้อย,พัน,หมื่น,แสน}}, ",")
    For i = 1 To Len(s)
        d = CLng(Mid$(s, i, 1))
        place = Len(s) - i
        If d > 0 Then
            If place = 0 And d = 1 And higher Then
                out = out & {{เอ็ด}}
            ElseIf place = 1 And d = 1 Then
                out = out & {{สิบ}}
            ElseIf place = 1 And d = 2 Then
                out = out & {{ยี่สิบ}}
            Else
                out = out & names(d) & units(place)
            End If
            higher = True
        End If
    Next
    ReadNumber = out
End Function

Private Function InsertDate(ByVal short As Boolean) As String
    Dim r As Object, out As String
    Set r = Selection.Range
    If r.Start = r.End Then
        r.InsertAfter ThaiDate(Day(Date), Month(Date), Year(Date), short)
        r.Collapse 0
        r.Select
        Exit Function
    End If
    TrimPick r, ""
    out = ParseDate(r.Text, short)
    If Len(out) = 0 Then
        InsertDate = {{อ่านวันที่ไม่ได้ ให้เลือกวันที่แบบ วัน/เดือน/ปี เช่น 31/12/2569 หรือไม่เลือกข้อความ เพื่อแทรกวันที่วันนี้}}
    Else
        r.Text = out
    End If
End Function

Public Function ParseDate(ByVal s As String, ByVal short As Boolean) As String
    Dim p As Variant, d As Long, m As Long, y As Long, i As Long, t As Date
    s = Replace(Replace(Trim$(Digits(s, False)), "-", "/"), ".", "/")
    p = Split(s, "/")
    If UBound(p) <> 2 Then Exit Function
    For i = 0 To 2
        p(i) = Trim$(p(i))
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
    If m < 1 Or m > 12 Or d < 1 Or d > 31 Or y < 1800 Then Exit Function
    t = DateSerial(y, m, d)
    If Day(t) <> d Then Exit Function
    ParseDate = ThaiDate(d, m, y, short)
End Function

Private Function ThaiDate(ByVal d As Long, ByVal m As Long, ByVal y As Long, ByVal short As Boolean) As String
    Dim names As Variant
    If short Then
        names = Split({{ม.ค.,ก.พ.,มี.ค.,เม.ย.,พ.ค.,มิ.ย.,ก.ค.,ส.ค.,ก.ย.,ต.ค.,พ.ย.,ธ.ค.}}, ",")
    Else
        names = Split({{มกราคม,กุมภาพันธ์,มีนาคม,เมษายน,พฤษภาคม,มิถุนายน,กรกฎาคม,สิงหาคม,กันยายน,ตุลาคม,พฤศจิกายน,ธันวาคม}}, ",")
    End If
    ' Some Windows calendars already return the Buddhist year
    If y < 2400 Then y = y + 543
    ThaiDate = Digits(d & " " & names(m - 1) & " " & y, True)
End Function

Private Sub InsertPhrase(ByVal n As Long)
    Dim list As Variant, r As Object
    list = PhraseList()
    Set r = Selection.Range
    r.Collapse 0
    r.InsertAfter list(n)
    r.Collapse 0
    r.Select
End Sub

' ---------- Page layout ----------
Private Function PhraseList() As Variant
    Dim t As String
    t = {{จึงเรียนมาเพื่อโปรดทราบ|จึงเรียนมาเพื่อโปรดทราบและถือปฏิบัติต่อไป|จึงเรียนมาเพื่อโปรดพิจารณา|จึงเรียนมาเพื่อโปรดพิจารณาอนุมัติ|จึงเรียนมาเพื่อโปรดพิจารณาลงนาม|}}
    t = t & {{จึงเรียนมาเพื่อโปรดพิจารณาให้ความอนุเคราะห์|ขอแสดงความนับถือ|ขอแสดงความนับถืออย่างยิ่ง|ขอนมัสการด้วยความเคารพ|}}
    t = t & {{ความละเอียดแจ้งแล้ว นั้น|รายละเอียดปรากฏตามสิ่งที่ส่งมาด้วย|ทั้งนี้ ตั้งแต่บัดนี้เป็นต้นไป}}
    PhraseList = Split(t, "|")
End Function

Private Sub InsertBlankDate()
    Dim r As Object, m As String, k As Long
    ' Letters are usually drafted with the day left blank for the signer
    m = ThaiDate(1, Month(Date), Year(Date), False)
    Set r = Selection.Range
    r.Collapse 0
    r.InsertAfter String(8, ChrW(160)) & Mid$(m, 3)
    r.Collapse 0
    r.Select
End Sub

' ---------- Buddhist / Christian year ----------
' Years found in s, separated by |. Only whole four-digit numbers count.
Public Function FindYears(ByVal s As String) As String
    Dim found As String, t As String, i As Long, y As Long
    t = " " & Digits(s, False) & " "
    For i = 2 To Len(t) - 4
        If Mid$(t, i, 4) Like "####" And Not IsDigit(Mid$(t, i - 1, 1)) And Not IsDigit(Mid$(t, i + 4, 1)) Then
            y = CLng(Mid$(t, i, 4))
            If (y >= 2400 And y <= 2699) Or (y >= 1857 And y <= 2156) Then
                If InStr("|" & found & "|", "|" & Mid$(s, i - 1, 4) & "|") = 0 Then
                    If Len(found) > 0 Then found = found & "|"
                    found = found & Mid$(s, i - 1, 4)
                End If
            End If
        End If
    Next
    FindYears = found
End Function

Private Function IsDigit(ByVal c As String) As Boolean
    If Len(c) = 1 Then IsDigit = InStr("0123456789", c) > 0
End Function

Public Function SwapYear(ByVal s As String) As String
    Dim y As Long
    y = CLng(Digits(s, False))
    If y >= 2400 Then y = y - 543 Else y = y + 543
    SwapYear = CStr(y)
    If CountDigits(s, False) > 0 Then SwapYear = Digits(SwapYear, True)
End Function

Private Function SwapYears() As String
    Dim parts As Collection, r As Object, found As String, toBE As Boolean
    If NothingSelected() Then
        SwapYears = {{กรุณาเลือกข้อความที่มีปีก่อน เช่น พ.ศ. 2569}}
        Exit Function
    End If
    Set parts = Picked()
    For Each r In parts
        If Len(found) = 0 Then found = FindYears(r.Text)
    Next
    If Len(found) = 0 Then
        SwapYears = {{ไม่พบปี 4 หลักในข้อความที่เลือก}}
        Exit Function
    End If
    ' The first year sets the direction, so a mixed selection ends up in one era
    toBE = CLng(Digits(Left$(found, 4), False)) < 2400
    For Each r In parts
        SwapYearsIn r, toBE
    Next
End Function

Private Sub SwapYearsIn(ByVal target As Object, ByVal toBE As Boolean)
    Dim list As Variant, i As Long, r As Object, last As Long, q As Object, ok As Boolean
    list = Split(FindYears(target.Text), "|")
    For i = 0 To UBound(list)
        If (CLng(Digits(list(i), False)) < 2400) = toBE Then
            If target.Text = list(i) Then
                ' Find on a range equal to the search text would run past the range
                target.Text = SwapYear(CStr(list(i)))
                Exit Sub
            End If
            Set r = target.Duplicate
            SetFind r, CStr(list(i))
            last = -1
            Do While r.Find.Execute
                If r.Start <= last Or r.End > target.End Then Exit Do
                last = r.Start
                ok = True
                Set q = r.Duplicate
                If q.MoveStart(1, -1) <> 0 Then ok = Not IsDigit(Digits(Left$(q.Text, 1), False))
                Set q = r.Duplicate
                If q.MoveEnd(1, 1) <> 0 Then ok = ok And Not IsDigit(Digits(Right$(q.Text, 1), False))
                If ok Then r.Text = SwapYear(CStr(list(i)))
                r.Collapse 0
            Loop
        End If
    Next
    If toBE Then
        ReplaceText target, {{ค.ศ.}}, {{พ.ศ.}}
    Else
        ReplaceText target, {{พ.ศ.}}, {{ค.ศ.}}
    End If
End Sub

Private Sub SetFind(ByVal r As Object, ByVal s As String)
    With r.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = s
        .Forward = True
        .Wrap = 0
        .Format = False
        .MatchCase = True
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
    End With
End Sub

Private Sub ReplaceText(ByVal target As Object, ByVal a As String, ByVal b As String)
    Dim r As Object
    Set r = target.Duplicate
    SetFind r, a
    r.Find.Replacement.Text = b
    r.Find.Execute Replace:=2
End Sub

' ---------- Document forms ----------
' One line per paragraph; the letter before ":" sets the layout (see FormLine)
Private Function FormText(ByVal n As Long) As String
    Dim t As String
    Const SIGN As String = "|N:|N:|N:"
    Select Case n
        Case 0
            t = {{C:(ตราครุฑ สูง ๓ ซม.)|T:ที่ ........../..........~(ส่วนราชการเจ้าของหนังสือ)|D:(วัน เดือน ปี)|L:เรื่อง  ..........|L:เรียน  ..........|}}
            t = t & {{L:อ้างถึง  .......... (ถ้ามี)|L:สิ่งที่ส่งมาด้วย  .......... (ถ้ามี)|I:(ภาคเหตุ) ด้วย ..........|I:(ภาคความประสงค์) ..........|I:จึงเรียนมาเพื่อโปรดพิจารณา|}}
            t = t & {{E:ขอแสดงความนับถือ}} & SIGN & {{|S:(พิมพ์ชื่อเต็ม)|S:(ตำแหน่ง)|N:|N:|}}
            t = t & {{N:(ส่วนราชการเจ้าของเรื่อง)|N:โทร. ..........|N:ไปรษณีย์อิเล็กทรอนิกส์ ..........}}
        Case 1
            t = {{H:บันทึกข้อความ|M:ส่วนราชการ ..........  โทร. ..........|M:ที่ ..........~วันที่ ..........|M:เรื่อง ..........|L:เรียน  ..........|}}
            t = t & {{I:(ภาคเหตุ) ด้วย ..........|I:(ภาคความประสงค์) ..........|I:จึงเรียนมาเพื่อโปรดพิจารณา}} & SIGN & {{|S:(พิมพ์ชื่อเต็ม)|S:(ตำแหน่ง)}}
        Case 2
            t = {{C:(ตราครุฑ สูง ๓ ซม.)|C:คำสั่ง (ชื่อส่วนราชการ)|C:ที่ ........../..........|C:เรื่อง ..........|C:____________________|}}
            t = t & {{I:(เหตุผลและอำนาจที่ออกคำสั่ง) ..........|I:(ข้อความที่สั่ง) ..........|I:ทั้งนี้ ตั้งแต่ ..........|I:สั่ง ณ วันที่ ..... เดือน .......... พ.ศ. ....}}
            t = t & SIGN & {{|S:(พิมพ์ชื่อเต็ม)|S:(ตำแหน่ง)}}
        Case 3
            t = {{C:(ตราครุฑ สูง ๓ ซม.)|C:ประกาศ (ชื่อส่วนราชการ)|C:เรื่อง ..........|C:____________________|}}
            t = t & {{I:(เหตุผลที่ประกาศ) ..........|I:(ข้อความที่ประกาศ) ..........|I:ประกาศ ณ วันที่ ..... เดือน .......... พ.ศ. ....}}
            t = t & SIGN & {{|S:(พิมพ์ชื่อเต็ม)|S:(ตำแหน่ง)}}
        Case 4
            t = {{C:รายงานการประชุม ..........|C:ครั้งที่ ........../..........|C:เมื่อวันที่ ..........|C:ณ ..........|C:____________________|}}
            t = t & {{B:ผู้มาประชุม|N:๑. ..........|B:ผู้ไม่มาประชุม (ถ้ามี)|N:๑. ..........|B:ผู้เข้าร่วมประชุม (ถ้ามี)|N:๑. ..........|B:เริ่มประชุมเวลา .......... น.|}}
            t = t & {{B:ระเบียบวาระที่ ๑ เรื่องที่ประธานแจ้งให้ที่ประชุมทราบ|I:..........|B:ระเบียบวาระที่ ๒ เรื่องรับรองรายงานการประชุม|I:..........|}}
            t = t & {{B:ระเบียบวาระที่ ๓ เรื่องที่เสนอให้ที่ประชุมทราบ|I:..........|B:ระเบียบวาระที่ ๔ เรื่องที่เสนอให้ที่ประชุมพิจารณา|I:..........|I:มติที่ประชุม ..........|}}
            t = t & {{B:ระเบียบวาระที่ ๕ เรื่องอื่น ๆ (ถ้ามี)|I:..........|B:เลิกประชุมเวลา .......... น.}} & SIGN
            t = t & {{|S:(พิมพ์ชื่อเต็ม)|S:ผู้จดรายงานการประชุม}}
        Case 5
            t = Mid$(SIGN, 2) & {{|S:(พิมพ์ชื่อเต็ม)|S:(ตำแหน่ง)}}
        Case 6: t = {{U:ด่วนที่สุด}}
        Case 7: t = {{U:ด่วนมาก}}
        Case 8: t = {{U:ด่วน}}
    End Select
    FormText = t
End Function

Private Function InsertForm(ByVal n As Long) As String
    Dim lines As Variant, r As Object, i As Long, body As String
    If Selection.Information(12) Then
        InsertForm = {{ให้วางเคอร์เซอร์นอกตารางก่อน}}
        Exit Function
    End If
    lines = Split(FormText(n), "|")
    Set r = Selection.Paragraphs(1).Range
    If Len(r.Text) > 1 Then
        If n >= 6 Then
            ' Urgency marks go above the current line
            r.InsertParagraphBefore
            Set r = r.Paragraphs(1).Range
        Else
            r.InsertParagraphAfter
            Set r = r.Paragraphs(r.Paragraphs.Count).Range
        End If
    End If
    For i = 0 To UBound(lines)
        If i > 0 Then body = body & vbCr
        body = body & Replace(Mid$(lines(i), 3), "~", vbTab)
    Next
    r.InsertBefore body
    For i = 0 To UBound(lines)
        FormLine r.Paragraphs(i + 1), Left$(lines(i), 1)
    Next
    r.Collapse 1
    r.Select
End Function

Private Sub FormLine(ByVal p As Object, ByVal kind As String)
    Dim f As Object, parts As Variant, i As Long, pos As Long, r As Object, k As Long, nm As String
    If p.Range.ListFormat.ListType <> 0 Then p.Range.ListFormat.RemoveNumbers
    p.LeftIndent = 0
    p.RightIndent = 0
    p.FirstLineIndent = 0
    p.LineSpacingRule = 0
    p.SpaceBefore = 0
    p.SpaceAfter = 0
    p.Alignment = 0
    p.TabStops.ClearAll
    Set f = p.Range.Font
    nm = GovFont()
    f.Name = nm
    f.NameBi = nm
    f.Size = 16
    f.SizeBi = 16
    f.Bold = False
    f.BoldBi = False
    f.Color = -16777216
    Select Case kind
        Case "C": p.Alignment = 1
        Case "D": p.LeftIndent = CentimetersToPoints(8)
        Case "L": p.SpaceBefore = 6
        Case "T": p.TabStops.Add CentimetersToPoints(16), 2
        Case "B"
            p.SpaceBefore = 6
            f.Bold = True
            f.BoldBi = True
        Case "I"
            p.FirstLineIndent = CentimetersToPoints(2.5)
            p.SpaceBefore = 6
            p.Alignment = 9
        Case "E", "S"
            p.LeftIndent = CentimetersToPoints(3)
            p.Alignment = 1
            If kind = "E" Then p.SpaceBefore = 12
        Case "H"
            p.Alignment = 1
            f.Bold = True
            f.BoldBi = True
            f.Size = 29
            f.SizeBi = 29
            p.LineSpacingRule = 4
            p.LineSpacing = 35
        Case "U"
            f.Bold = True
            f.BoldBi = True
            f.Size = 32
            f.SizeBi = 32
            f.Color = 255
        Case "M"
            p.TabStops.Add CentimetersToPoints(8), 0
            parts = Split(p.Range.Text, vbTab)
            pos = p.Range.Start
            For i = 0 To UBound(parts)
                k = InStr(parts(i), " ")
                Set r = p.Range.Duplicate
                r.SetRange pos, pos + k - 1
                r.Font.Bold = True
                r.Font.BoldBi = True
                r.Font.Size = 20
                r.Font.SizeBi = 20
                pos = pos + Len(parts(i)) + 1
            Next
    End Select
End Sub

Private Function BibParagraph() As String
    Dim p As Object
    For Each p In Selection.Paragraphs
        If p.Range.ListFormat.ListType = 0 Then
            p.LeftIndent = CentimetersToPoints(1.27)
            p.RightIndent = 0
            p.FirstLineIndent = -CentimetersToPoints(1.27)
            p.Alignment = 0
        End If
    Next
End Function

' ---------- Spelling and repetition marks ----------
Private Function WordPairs() As Variant
    Dim t As String
    t = {{อนุญาติ=อนุญาต|สังเกตุ=สังเกต|ปรากฎ=ปรากฏ|กฏหมาย=กฎหมาย|กฏกระทรวง=กฎกระทรวง|กฏระเบียบ=กฎระเบียบ|กฏเกณฑ์=กฎเกณฑ์|ปฎิ=ปฏิ|บุคคลากร=บุคลากร|}}
    t = t & {{กระทันหัน=กะทันหัน|ลายเซ็นต์=ลายเซ็น|ผลลัพท์=ผลลัพธ์|โครงการณ์=โครงการ|มาตราฐาน=มาตรฐาน|สัมนา=สัมมนา|ประสพการณ์=ประสบการณ์|ไตรมาศ=ไตรมาส|}}
    t = t & {{งบประมาน=งบประมาณ|ภาระกิจ=ภารกิจ|เจตนารมย์=เจตนารมณ์|รณรงณ์=รณรงค์|โทรศัพย์=โทรศัพท์|เลขาณุการ=เลขานุการ|พฤษจิกายน=พฤศจิกายน|ศรีษะ=ศีรษะ|}}
    t = t & {{อินเตอร์เน็ต=อินเทอร์เน็ต|อีเมล์=อีเมล|เว็ปไซต์=เว็บไซต์|เว็ปไซด์=เว็บไซต์|เว็บไซด์=เว็บไซต์|ดิจิตอล=ดิจิทัล|ซอฟท์แวร์=ซอฟต์แวร์|}}
    t = t & {{อิเลคทรอนิกส์=อิเล็กทรอนิกส์|อิเล็คทรอนิกส์=อิเล็กทรอนิกส์|อัพเดท=อัปเดต|อัพเดต=อัปเดต|อัพโหลด=อัปโหลด|}}
    t = t & {{เปอร์เซนต์=เปอร์เซ็นต์|โควต้า=โควตา|นะค่ะ=นะคะ}}
    WordPairs = Split(t, "|")
End Function

' Times a misspelling appears; the rule-word spellings are fine after "pra-", so skip those
Public Function CountWord(ByVal s As String, ByVal w As String) As Long
    Dim i As Long
    i = InStr(s, w)
    Do While i > 0
        If Not SkipWord(s, i, w) Then CountWord = CountWord + 1
        i = InStr(i + Len(w), s, w)
    Loop
End Function

Private Function SkipWord(ByVal s As String, ByVal i As Long, ByVal w As String) As Boolean
    If i > 1 Then SkipWord = Left$(w, 2) = {{กฏ}} And Mid$(s, i - 1, 1) = {{า}}
End Function

' 0 = fine, 1 = space needed before, 2 = after, 3 = both. The mark is the last letter of a.
Private Function MarkFault(ByVal before As String, ByVal after As String) As Long
    Dim c As Long
    If Len(before) > 0 Then
        c = AscW(before)
        If c >= 3585 And c <= 3662 And c <> 3654 Then MarkFault = 1
    End If
    If Len(after) > 0 Then
        c = AscW(after)
        If c >= 3585 And c <= 3673 And c <> 3654 And c <> 3631 Then MarkFault = MarkFault + 2
    End If
End Function

Public Function CountMarks(ByVal s As String, ByVal mark As String) As Long
    Dim i As Long, a As String
    i = InStr(s, mark)
    Do While i > 0
        a = ""
        If i > 1 Then a = Mid$(s, i - 1, 1)
        If MarkFault(a, Mid$(s, i + Len(mark), 1)) > 0 Then CountMarks = CountMarks + 1
        i = InStr(i + Len(mark), s, mark)
    Loop
End Function

Private Function FixSpelling() As String
    Dim pairs As Variant, i As Long, n As Long, total As Long, shown As Long, marks As Long, t As String, w As Variant, rest As Long
    pairs = WordPairs()
    For i = 0 To UBound(pairs)
        w = Split(pairs(i), "=")
        n = ScanWord(CStr(w(0)), CStr(w(1)), False)
        If n > 0 Then
            total = total + n
            shown = shown + 1
            If shown <= 15 Then t = t & w(0) & " > " & w(1) & "  (" & n & ")" & vbCrLf
        End If
    Next
    If shown > 15 Then t = t & "..." & vbCrLf
    marks = ScanMarks(False)
    If marks > 0 Then t = t & {{เว้นวรรคหน้าและหลัง ๆ และ ฯลฯ  }} & "(" & marks & ")" & vbCrLf
    If total + marks = 0 Then
        FixSpelling = {{ไม่พบคำผิดในรายการที่ตรวจ และไม้ยมกเว้นวรรคถูกแล้ว (ตรวจเฉพาะคำที่ผิดบ่อย ไม่ใช่ทุกคำ)}}
        Exit Function
    End If
    If MsgBox({{พบจุดที่ควรแก้}} & vbCrLf & vbCrLf & t & vbCrLf & {{แก้ทั้งหมดหรือไม่ ถ้าเป็นชื่อเฉพาะหรือข้อความที่คัดลอกมาอ้างอิง ให้ตอบ No}}, 36, {{งานราชการ}}) <> 6 Then Exit Function
    For i = 0 To UBound(pairs)
        w = Split(pairs(i), "=")
        n = ScanWord(CStr(w(0)), CStr(w(1)), True)
    Next
    n = ScanMarks(True)
    rest = ScanMarks(False)
    For i = 0 To UBound(pairs)
        w = Split(pairs(i), "=")
        rest = rest + ScanWord(CStr(w(0)), CStr(w(1)), False)
    Next
    FixSpelling = {{แก้แล้ว }} & (total + marks - rest) & {{ แห่ง}}
    If rest > 0 Then FixSpelling = FixSpelling & vbCrLf & {{เหลือที่แก้ไม่ได้ }} & rest & {{ แห่ง}}
End Function

Private Function ScanWord(ByVal bad As String, ByVal good As String, ByVal change As Boolean) As Long
    Dim story As Object, part As Object, n As Long, r As Object, q As Object, last As Long, skip As Boolean
    For Each story In ActiveDocument.StoryRanges
        Set part = story
        Do While Not part Is Nothing
            If part.StoryType <> 4 Then n = CountWord(part.Text, bad) Else n = 0
            ScanWord = ScanWord + n
            If change And n > 0 Then
                Set r = part.Duplicate
                SetFind r, bad
                last = -1
                Do While r.Find.Execute
                    If r.Start <= last Then Exit Do
                    last = r.Start
                    Set q = r.Duplicate
                    skip = False
                    If q.MoveStart(1, -1) <> 0 Then skip = SkipWord(q.Text, 2, bad)
                    If Not skip Then r.Text = good
                    r.Collapse 0
                Loop
            End If
            Set part = part.NextStoryRange
        Loop
    Next
End Function

Private Function ScanMarks(ByVal change As Boolean) As Long
    Dim story As Object, part As Object, n As Long, r As Object, q As Object, last As Long, k As Long, m As Variant, a As String, b As String, f As Long
    For Each story In ActiveDocument.StoryRanges
        Set part = story
        Do While Not part Is Nothing
            For Each m In Array({{ๆ}}, {{ฯลฯ}})
                If part.StoryType <> 4 Then n = CountMarks(part.Text, CStr(m)) Else n = 0
                ScanMarks = ScanMarks + n
                If change And n > 0 Then
                    Set r = part.Duplicate
                    SetFind r, CStr(m)
                    last = -1
                    Do While r.Find.Execute
                        If r.Start <= last Then Exit Do
                        a = ""
                        b = ""
                        Set q = r.Duplicate
                        If q.MoveStart(1, -1) <> 0 Then a = Left$(q.Text, 1)
                        Set q = r.Duplicate
                        If q.MoveEnd(1, 1) <> 0 Then b = Mid$(q.Text, Len(m) + 1, 1)
                        f = MarkFault(a, b)
                        If f >= 2 Then r.InsertAfter " "
                        If f = 1 Or f = 3 Then r.InsertBefore " "
                        r.Collapse 0
                        last = r.Start - 1
                    Loop
                End If
            Next
            Set part = part.NextStoryRange
        Loop
    Next
End Function

' ---------- Author details in the file ----------
Private Function CleanFile() As String
    If ActiveDocument.Revisions.Count > 0 Then
        CleanFile = {{ให้ยอมรับหรือปฏิเสธการแก้ไขที่ติดตามไว้ให้หมดก่อน}}
        Exit Function
    End If
    If MsgBox({{ล้างชื่อผู้เขียน บริษัท หัวเรื่อง และคุณสมบัติอื่นของไฟล์นี้หรือไม่ ชื่อผู้ให้ข้อคิดเห็นจะหายด้วย ย้อนกลับไม่ได้ ควรทำกับสำเนาก่อนส่งออก}}, 36, {{งานราชการ}}) <> 6 Then Exit Function
    ActiveDocument.RemoveDocumentInformation 8
    ActiveDocument.RemovePersonalInformation = True
    CleanFile = {{ล้างแล้ว ให้กดบันทึกไฟล์อีกครั้ง}}
End Function

Private Function NothingSelected() As Boolean
    NothingSelected = (Selection.Start = Selection.End)
End Function

Private Function GovText(ByVal which As Long) As String
    Dim nm As String
    If NothingSelected() Then
        GovText = {{กรุณาเลือกข้อความก่อน}}
        Exit Function
    End If
    nm = FontOnPc(which)
    If Len(nm) = 0 Then
        GovText = NoFont(which)
        Exit Function
    End If
    With Selection.Font
        .Name = nm
        .NameBi = nm
        .Size = 16
        .SizeBi = 16
    End With
End Function

Private Function GovParagraph() As String
    Dim p As Object
    For Each p In Selection.Paragraphs
        ' Numbered and bulleted paragraphs keep their own indents
        If p.Range.ListFormat.ListType = 0 Then
            p.LeftIndent = 0
            p.RightIndent = 0
            p.FirstLineIndent = CentimetersToPoints(2.5)
            p.LineSpacingRule = 0
            p.SpaceBefore = 6
            p.SpaceAfter = 0
            p.Alignment = 9
        End If
    Next
End Function

Private Function PageLayout() As String
    Dim sec As Object, n As Long
    For Each sec In ActiveDocument.Sections
        If sec.PageSetup.Orientation = 0 Then
            sec.PageSetup.PaperSize = 7
            sec.PageSetup.LeftMargin = CentimetersToPoints(3)
            sec.PageSetup.RightMargin = CentimetersToPoints(2)
            n = n + 1
        End If
    Next
    If n = 0 Then
        PageLayout = {{ไม่ได้เปลี่ยน เพราะทุกส่วนเป็นหน้าแนวนอน}}
    Else
        PageLayout = {{ตั้งกระดาษ A4 ขอบซ้าย 3 ซม. ขอบขวา 2 ซม. แล้ว หน้าแนวนอนไม่ถูกเปลี่ยน}}
    End If
End Function

Private Function PageNumber() As String
    Dim hd As Object, r As Object, f As Object
    Set hd = ActiveDocument.Sections(1).Headers(1)
    If Len(hd.Range.Text) > 1 Then
        PageNumber = {{หัวกระดาษมีข้อความอยู่แล้ว จึงไม่ได้ใส่เลขหน้าทับ}}
        Exit Function
    End If
    ActiveDocument.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True
    Set r = hd.Range
    r.Text = "-  -"
    r.ParagraphFormat.Alignment = 1
    Set r = hd.Range
    r.SetRange r.Start + 2, r.Start + 2
    ActiveDocument.Fields.Add r, -1, "PAGE \* ThaiArabic", False
    Set r = hd.Range
    r.Font.Name = GovFont()
    r.Font.NameBi = GovFont()
    r.Font.Size = 16
    r.Font.SizeBi = 16
    PageNumber = {{ใส่เลขหน้ากึ่งกลางด้านบนแล้ว โดยเว้นหน้าแรก}}
End Function

' ---------- Citizen ID ----------
Public Function IsCitizenId(ByVal s As String) As Boolean
    Dim i As Long, t As Long
    s = Replace(Replace(Digits(s, False), "-", ""), " ", "")
    If Len(s) <> 13 Or s Like "*[!0-9]*" Then Exit Function
    If Left$(s, 1) = "0" Then Exit Function
    For i = 1 To 12
        t = t + CLng(Mid$(s, i, 1)) * (14 - i)
    Next
    IsCitizenId = ((11 - t Mod 11) Mod 10 = CLng(Right$(s, 1)))
End Function

Public Function MaskOne(ByVal s As String) As String
    Dim i As Long, n As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) = "-" Or Mid$(s, i, 1) = " " Then
            MaskOne = MaskOne & Mid$(s, i, 1)
        Else
            n = n + 1
            MaskOne = MaskOne & IIf(n <= 10, "x", Mid$(s, i, 1))
        End If
    Next
End Function

Private Function MaskIds() As String
    Dim n As Long, rest As Long
    If ActiveDocument.TrackRevisions Or ActiveDocument.Revisions.Count > 0 Then
        MaskIds = {{ให้ปิดการติดตามการเปลี่ยนแปลง และยอมรับการแก้ไขทั้งหมดก่อน มิฉะนั้นเลขเดิมจะยังดูย้อนหลังได้}}
        Exit Function
    End If
    n = ScanIds(False)
    If n = 0 Then
        MaskIds = {{ไม่พบเลขประจำตัวประชาชน 13 หลักที่ถูกต้อง}}
        Exit Function
    End If
    If MsgBox({{พบเลขประจำตัวประชาชน }} & n & {{ แห่ง ต้องการปิดเป็น x เหลือ 3 หลักท้ายหรือไม่ (ควรทำกับสำเนา)}}, 36, {{งานราชการ}}) <> 6 Then Exit Function
    ScanIds True
    rest = ScanIds(False)
    If rest > 0 Then
        MaskIds = {{! ยังปิดไม่ได้ }} & rest & {{ แห่ง อย่าเพิ่งส่งไฟล์ ให้แก้ด้วยตนเองก่อน}}
        Exit Function
    End If
    MaskIds = {{ปิดแล้ว }} & n & {{ แห่ง กรุณาตรวจรูปภาพและเลขที่พิมพ์ผิดด้วยตนเอง}}
End Function

Private Function ScanIds(ByVal change As Boolean) As Long
    Dim story As Object, part As Object, n As Long, found As Variant, i As Long, r As Object
    n = ActiveDocument.Sections(1).Headers(1).Range.StoryType
    For Each story In ActiveDocument.StoryRanges
        Set part = story
        Do While Not part Is Nothing
            found = Split(FindIds(part.Text), "|")
            For i = 0 To UBound(found)
                ScanIds = ScanIds + 1
                If change Then
                    Set r = part.Duplicate
                    SetFind r, CStr(found(i))
                    r.Find.Replacement.Text = MaskOne(found(i))
                    r.Find.Execute Replace:=2
                End If
            Next
            Set part = part.NextStoryRange
        Loop
    Next
End Function

' Word's wildcard search rejects a 13-digit pattern as too complex, so read the text itself
Public Function FindIds(ByVal t As String) As String
    Dim s As String, i As Long, n As Long, tok As String
    s = Digits(t, False) & " "
    i = 1
    Do While i <= Len(s) - 13
        n = 0
        If Mid$(s, i, 1) Like "#" Then
            If i = 1 Then
                n = 1
            ElseIf InStr("0123456789-", Mid$(s, i - 1, 1)) = 0 Then
                n = 1
            End If
        End If
        If n = 1 Then
            n = 0
            tok = Mid$(s, i, 17)
            If tok Like "#-####-#####-##-#" Or tok Like "# #### ##### ## #" Then
                n = 17
            ElseIf Left$(tok, 13) Like "#############" Then
                n = 13
            End If
            If n > 0 Then
                If Mid$(s, i + n, 1) Like "#" Or Not IsCitizenId(Left$(tok, n)) Then n = 0
            End If
        End If
        If n > 0 Then
            If Len(FindIds) > 0 Then FindIds = FindIds & "|"
            FindIds = FindIds & Mid$(t, i, n)
            i = i + n
        Else
            i = i + 1
        End If
    Loop
End Function

' ---------- TH SarabunIT9 ----------
Private Function BadFont() As String
    BadFont = "TH SarabunIT" & ChrW(3673)
End Function

' 1 TH SarabunPSK (newer copies call themselves TH Sarabun PSK), 2 TH Sarabun New; "" if this PC lacks it
Private Function FontOnPc(ByVal which As Long) As String
    Dim f As Variant, want As String
    want = IIf(which = 2, "THSARABUNNEW", "THSARABUNPSK")
    For Each f In Application.FontNames
        If UCase$(Replace(f, " ", "")) = want Then
            FontOnPc = f
            Exit Function
        End If
    Next
End Function

Private Function NoFont(ByVal which As Long) As String
    NoFont = {{เครื่องนี้ไม่มีฟอนต์ }} & IIf(which = 2, "TH Sarabun New", "TH SarabunPSK") & {{ ให้ติดตั้งฟอนต์ก่อน หรือเลือกอีกแบบ}}
End Function

' For letter forms and page numbers, where nobody picks a font
Private Function GovFont() As String
    GovFont = FontOnPc(1)
    If Len(GovFont) = 0 Then GovFont = FontOnPc(2)
    If Len(GovFont) = 0 Then GovFont = "TH SarabunPSK"
End Function

Private Function FixFont(ByVal which As Long) As String
    Dim story As Object, part As Object, st As Object, n As Long, good As String, bad As String
    good = FontOnPc(which)
    If Len(good) = 0 Then
        FixFont = NoFont(which)
        Exit Function
    End If
    bad = BadFont()
    Application.ScreenUpdating = False
    ' Touching a header first makes Word list every header and footer story
    n = ActiveDocument.Sections(1).Headers(1).Range.StoryType
    n = 0
    For Each story In ActiveDocument.StoryRanges
        Set part = story
        Do While Not part Is Nothing
            ' Story 4 is comments, which belong to the people who wrote them
            If part.StoryType <> 4 Then n = n + FixPart(part, bad, good)
            If part.StoryType >= 6 And part.StoryType <= 11 Then n = n + FixShapes(part, bad, good)
            Set part = part.NextStoryRange
        Loop
    Next
    On Error Resume Next
    For Each st In ActiveDocument.Styles
        ' Only paragraph and character styles; list and table styles have no font of their own
        If st.Type = 1 Or st.Type = 2 Then
            If st.InUse Then
                If st.Font.Name = bad Then
                    st.Font.Name = good
                    n = n + 1
                End If
                If st.Font.NameBi = bad Then st.Font.NameBi = good
            End If
        End If
    Next
    On Error GoTo 0
    If n = 0 Then
        FixFont = {{ไม่พบฟอนต์ }} & bad
    Else
        FixFont = {{เปลี่ยนเป็นฟอนต์ }} & good & {{ และแปลงเป็นเลขไทยจริงแล้ว กรุณาตรวจอีเมลและลิงก์อีกครั้ง}}
    End If
End Function

' Font names are read straight from the text. Word's own search by font misses a
' document that uses one font throughout. good = "" only looks and changes nothing.
Private Function FixPart(ByVal part As Object, ByVal bad As String, ByVal good As String) As Long
    Dim p As Object
    If OneFont(part) Then
        FixPart = FixSpan(part, bad, good)
        Exit Function
    End If
    For Each p In part.Paragraphs
        FixPart = FixPart + FixSpan(p.Range, bad, good)
        If FixPart > 0 And Len(good) = 0 Then Exit Function
    Next
End Function

' Text boxes inside headers and footers are not part of StoryRanges
Private Function FixShapes(ByVal part As Object, ByVal bad As String, ByVal good As String) As Long
    Dim s As Object, has As Boolean
    On Error Resume Next
    For Each s In part.ShapeRange
        has = False
        has = s.TextFrame.HasText
        If has Then FixShapes = FixShapes + FixPart(s.TextFrame.TextRange, bad, good)
        Err.Clear
    Next
End Function

Private Function OneFont(ByVal r As Object) As Boolean
    OneFont = Len(r.Font.Name) > 0 And Len(r.Font.NameBi) > 0
End Function

' Halves a span with mixed fonts until each piece has one font
Private Function FixSpan(ByVal r As Object, ByVal bad As String, ByVal good As String) As Long
    Dim half As Object, size As Long, middle As Long, latin As Boolean, thai As Boolean
    size = r.End - r.Start
    If OneFont(r) Or size < 2 Then
        latin = (r.Font.Name = bad)
        thai = (r.Font.NameBi = bad)
        If Not latin And Not thai Then Exit Function
        FixSpan = 1
        If Len(good) = 0 Then Exit Function
        If latin Then r.Font.Name = good
        If thai Then r.Font.NameBi = good
        ReplaceDigits r, True
        Exit Function
    End If
    middle = r.Start + size \ 2
    ' The second half first, so that the first half keeps its place
    Set half = r.Duplicate
    half.SetRange middle, r.End
    If half.End - half.Start < size Then FixSpan = FixSpan(half, bad, good)
    Set half = r.Duplicate
    half.SetRange r.Start, middle
    If half.End - half.Start < size Then FixSpan = FixSpan + FixSpan(half, bad, good)
End Function

' ---------- Check ----------
Private Function LinkDigits(ByVal target As Object) As Long
    Dim keep As New Collection, i As Long, last As Long
    CollectLinks target, True, keep
    last = -1
    For i = 1 To keep.Count
        If keep(i).Start >= last Then
            LinkDigits = LinkDigits + CountDigits(keep(i).Text, True)
            last = keep(i).End
        End If
    Next
End Function

Private Function Report() As String
    Dim story As Object, part As Object, sec As Object, a As Long, t As Long, sp As Long, bad As Boolean, margin As Boolean, s As String, k As Long, c As Long, v As Variant
    For Each story In ActiveDocument.StoryRanges
        Set part = story
        Do While Not part Is Nothing
            If part.StoryType <> 4 Then
                s = part.Text
                a = a + CountDigits(s, True)
                c = LinkDigits(part)
                k = k + c
                a = a - c
                t = t + CountDigits(s, False)
                If InStr(s, "   ") > 0 Then sp = sp + UBound(Split(s, "   "))
                If Not bad Then bad = FixPart(part, BadFont(), "") > 0
            End If
            Set part = part.NextStoryRange
        Loop
    Next
    For Each sec In ActiveDocument.Sections
        If sec.PageSetup.Orientation = 0 Then
            If Abs(sec.PageSetup.LeftMargin - CentimetersToPoints(3)) > 1 Or Abs(sec.PageSetup.RightMargin - CentimetersToPoints(2)) > 1 Then margin = True
        End If
    Next
    Report = {{เลขอารบิก }} & a & {{ ตัว}} & vbCrLf & {{เลขไทย }} & t & {{ ตัว}} & vbCrLf
    c = 0
    For Each v In WordPairs()
        c = c + ScanWord(CStr(Split(v, "=")(0)), "", False)
    Next
    c = c + ScanMarks(False)
    If k > 0 Then Report = Report & {{ไม่นับเลขในอีเมลและลิงก์ }} & k & {{ ตัว}} & vbCrLf
    If a > 0 And t > 0 Then Report = Report & {{! มีเลขไทยปนเลขอารบิก}} & vbCrLf
    If bad Then Report = Report & {{! ใช้ฟอนต์ }} & BadFont() & {{ ให้กดปุ่ม แก้ฟอนต์ IT๙}} & vbCrLf
    If margin Then Report = Report & {{! ขอบซ้ายไม่ใช่ 3 ซม. หรือขอบขวาไม่ใช่ 2 ซม.}} & vbCrLf
    If sp > 0 Then Report = Report & {{! เว้นวรรคติดกัน 3 เคาะขึ้นไป }} & sp & {{ แห่ง}} & vbCrLf
    If c > 0 Then Report = Report & {{! คำผิดหรือไม้ยมกที่ไม่เว้นวรรค }} & c & {{ แห่ง ให้กดปุ่ม แก้คำผิดและไม้ยมก}} & vbCrLf
    c = ScanIds(False)
    If c > 0 Then Report = Report & {{! มีเลขประจำตัวประชาชน }} & c & {{ แห่ง ตรวจก่อนเผยแพร่}} & vbCrLf
    If InStr(Report, "!") = 0 Then Report = Report & {{ไม่พบจุดที่ต้องแก้ในรายการที่ตรวจ}}
End Function

Private Function U(ByVal h As String) As String
    Dim i As Long
    For i = 1 To Len(h) Step 4
        U = U & ChrW(CLng("&H" & Mid$(h, i, 4)))
    Next
End Function
