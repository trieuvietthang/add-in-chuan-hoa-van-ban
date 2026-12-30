Attribute VB_Name = "modPoints"
Option Explicit
' Thu tu diem theo bang chu cai tieng Viet (numstyle=vietletter) va chon nhanh kieu so Khoan.
' Word khong co kieu so "a b c d (d gach) e g h i k": diem dung cap goc + 3 cap phu cung danh sach (xem modLists):
'   diem 1-4 va 6 -> style goc (a b c d, e) ; 5 -> "_2" (d gach) ; 7-9 -> "_3" (g h i) ; tu 10 -> "_4" (k l m ...)

Private Function SuffixFor(ByVal n As Long) As String
    Select Case n
        Case 1 To 4, 6: SuffixFor = ""
        Case 5: SuffixFor = "_2"
        Case 7 To 9: SuffixFor = "_3"
        Case Else: SuffixFor = "_4"
    End Select
End Function

Private Function IsHigher(ByVal prof As Object, ByVal p As Paragraph, ByVal v As Long) As Boolean
    Dim lv As Long
    lv = modProfile.LevelOfStyle(prof, p.Style.NameLocal)
    IsHigher = (lv > 0 And lv < v)
End Function

' Mo rong vung ra het (cac) khoan chua no: tu cap cao hon gan nhat phia truoc den cap cao hon ke tiep phia sau
Private Function Expand(ByVal rng As Range, ByVal prof As Object, ByVal v As Long) As Range
    Dim p As Paragraph, q As Paragraph, a As Long, b As Long
    Set p = rng.Paragraphs(1)
    Do Until IsHigher(prof, p, v)
        Set q = p.Previous
        If q Is Nothing Then Exit Do
        Set p = q
    Loop
    a = p.Range.Start
    Set p = rng.Paragraphs(rng.Paragraphs.Count)
    b = p.Range.End
    Set p = p.Next
    Do Until p Is Nothing
        If IsHigher(prof, p, v) Then Exit Do
        b = p.Range.End
        Set p = p.Next
    Loop
    Set Expand = rng.Duplicate
    Expand.SetRange a, b
End Function

' Gan lai style goc/phu cho cac diem quanh rng. Tra ve so doan da doi. Nguoi goi lo UndoRecord va EnsureProfile.
Public Function FixRange(ByVal rng As Range, ByVal prof As Object) As Long
    Dim v As Long, st As String, p As Paragraph, nm As String, want As String, lv As Long, n As Long, c As Long
    v = modProfile.VietLevel(prof)
    If v = 0 Then Exit Function
    st = modProfile.LevelStyle(prof, v)
    For Each p In Expand(rng, prof, v).Paragraphs
        nm = p.Style.NameLocal
        lv = modProfile.LevelOfStyle(prof, nm)
        If lv = v Then
            n = n + 1
            want = st & SuffixFor(n)
            If StrComp(nm, want, vbTextCompare) <> 0 Then
                p.Style = rng.Document.Styles(want)
                c = c + 1
            End If
        ElseIf lv > 0 And lv < v Then
            n = 0
        End If
    Next p
    FixRange = c
End Function

' Sap lai ca van ban sau khi chen/xoa/keo doi diem bang tay. Van ban chua danh so theo ho so -> khong dung toi.
Public Function FixDoc(ByVal doc As Document, ByVal profileName As String) As Long
    Dim prof As Object, en As Long, ed As String
    If Len(modLists.ActiveProfileName(doc)) = 0 Then Exit Function
    modUndo.BeginUndo doc, "Sap lai thu tu diem"
    On Error GoTo EH
    Set prof = modProfile.LoadProfile(profileName)
    modLists.EnsureProfile doc, prof
    FixDoc = FixRange(doc.Content, prof)
    modUndo.EndUndo
    Exit Function
EH:
    en = Err.Number: ed = Err.Description
    modUndo.EndUndo
    Err.Raise en, "modPoints", ed
End Function

' ---- Kieu so Khoan: levelN.choices = cac mau so cach nhau "|" ----
Private Function KhoanLevel(ByVal prof As Object) As Long
    Dim i As Long
    For i = 1 To modProfile.LevelCount(prof)
        If LCase$(modProfile.PGet(prof, modProfile.LevelKey(i, "refkind"))) = "khoan" Then
            If Len(modProfile.PGet(prof, modProfile.LevelKey(i, "choices"))) > 0 Then KhoanLevel = i
            Exit Function
        End If
    Next i
End Function

Private Function Sample(ByVal fmt As String) As String
    Dim i As Long
    For i = 1 To 9
        fmt = Replace(fmt, "%" & CStr(i), "1")
    Next i
    Sample = fmt
End Function

' "chi so dang dung;mau 1;mau 2..." ; rong = ho so khong co lua chon. Mau tu go trong form duoc them o cuoi.
Public Function KhoanChoices(ByVal profileName As String) As String
    Dim prof As Object, lv As Long, a() As String, i As Long, cur As String, idx As Long, s As String
    Set prof = modProfile.LoadProfile(profileName)
    lv = KhoanLevel(prof)
    If lv = 0 Then Exit Function
    cur = modProfile.PGet(prof, modProfile.LevelKey(lv, "format"))
    a = Split(modProfile.PGet(prof, modProfile.LevelKey(lv, "choices")), "|")
    idx = -1
    For i = 0 To UBound(a)
        If Trim$(a(i)) = cur Then idx = i
        s = s & ";" & Sample(Trim$(a(i)))
    Next i
    If idx < 0 Then
        idx = UBound(a) + 1
        s = s & ";" & Sample(cur)
    End If
    KhoanChoices = CStr(idx) & s
End Function

' Luu lua chon vao tep ho so; van ban dang dung ho so nay thi doi so ngay
Public Sub SetKhoanChoice(ByVal doc As Document, ByVal profileName As String, ByVal idx As Long)
    Dim prof As Object, lv As Long, a() As String, d As Object, en As Long, ed As String
    Set prof = modProfile.LoadProfile(profileName)
    lv = KhoanLevel(prof)
    If lv = 0 Then Exit Sub
    a = Split(modProfile.PGet(prof, modProfile.LevelKey(lv, "choices")), "|")
    If idx < 0 Or idx > UBound(a) Then Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    d("level" & CStr(lv) & "|format") = Trim$(a(idx))
    modIniEdit.SaveEdits modConfig.ConfigDir & "\profiles\" & profileName & ".ini", d
    If StrComp(modLists.ActiveProfileName(doc), profileName, vbTextCompare) <> 0 Then Exit Sub
    modUndo.BeginUndo doc, "Kieu so Khoan"
    On Error GoTo EH
    modLists.EnsureProfile doc, modProfile.LoadProfile(profileName)
    modUndo.EndUndo
    Exit Sub
EH:
    en = Err.Number: ed = Err.Description
    modUndo.EndUndo
    Err.Raise en, "modPoints", ed
End Sub
