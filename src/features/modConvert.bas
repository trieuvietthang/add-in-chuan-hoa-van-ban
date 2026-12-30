Attribute VB_Name = "modConvert"
Option Explicit
' Chuyen so go tay ("Dieu 1.", "1.", "1.1", "a)") thanh danh so tu dong theo ho so. Co xem truoc.
' Nhan dien bang bieu thuc chinh quy trong ho so (levelN.detect); chon cap co khop DAI NHAT.
' levelN.within=C: chi chuyen khi doan nam trong pham vi cap C (vd Khoan/Diem phai nam trong mot Dieu),
' de danh sach "1. 2." o phan dau (ben A, ben B) va o phu luc khong bi keo vao so Khoan.

Private mOpen As Boolean        ' dang nam trong pham vi cap mScope (Dieu)
Private mOpenOl As Long         ' cap outline cua doan mo pham vi
Private mScope As Long
Private mEndRe As Object

Private Function MatchLevel(ByVal prof As Object, ByVal txt As String, ByRef matchLen As Long) As Long
    Dim i As Long, re As Object, m As Object, best As Long, pat As String
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = False
    For i = 1 To modProfile.LevelCount(prof)
        pat = modProfile.PGet(prof, modProfile.LevelKey(i, "detect"))
        If Len(pat) > 0 And Len(modProfile.LevelStyle(prof, i)) > 0 Then
            re.Pattern = pat
            If re.Test(txt) Then
                Set m = re.Execute(txt)(0)
                If m.Length > best Then
                    best = m.Length
                    MatchLevel = i
                End If
            End If
        End If
    Next i
    matchLen = best
End Function

Private Function ParaText(ByVal p As Paragraph) As String
    ParaText = Replace(Replace(p.Range.Text, vbCr, ""), Chr(7), "")
End Function

Private Function WithinOf(ByVal prof As Object, ByVal level As Long) As Long
    WithinOf = CLng(Val(modProfile.PGet(prof, modProfile.LevelKey(level, "within"), "0")))
End Function

Private Sub ResetScope(ByVal prof As Object)
    Dim i As Long, pat As String
    mOpen = False: mOpenOl = 10: mScope = 0
    Set mEndRe = Nothing
    For i = 1 To modProfile.LevelCount(prof)
        If mScope = 0 Then mScope = WithinOf(prof, i)
    Next i
    pat = modProfile.PGet(prof, "profile.scopeend")
    If mScope > 0 And Len(pat) > 0 Then
        Set mEndRe = CreateObject("VBScript.RegExp")
        mEndRe.Pattern = pat
    End If
End Sub

' Cap nhat pham vi theo doan p. lv = cap cua doan (da danh so hoac go tay), 0 neu la doan thuong
Private Sub TrackScope(ByVal p As Paragraph, ByVal t As String, ByVal lv As Long)
    Dim ol As Long
    If lv = mScope Then
        mOpen = True
        mOpenOl = p.Format.OutlineLevel
    ElseIf lv > 0 And lv < mScope Then
        mOpen = False
    ElseIf mOpen Then
        ol = p.Format.OutlineLevel
        If ol < 10 Then
            ' De muc ngang/cao hon Dieu (vd ten phu luc) ket thuc pham vi
            If ol < mOpenOl And mOpenOl < 10 Then mOpen = False
            If lv = 0 And (ol = mOpenOl Or mOpenOl = 10) Then mOpen = False
        End If
        If Not mEndRe Is Nothing Then If mEndRe.Test(t) Then mOpen = False
    End If
End Sub

' Cap se chuyen cua doan p (0 = giu nguyen); ml = do dai so go tay
Private Function Classify(ByVal p As Paragraph, ByVal prof As Object, ByRef t As String, ByRef ml As Long) As Long
    Dim lv As Long, cur As Long
    t = ParaText(p)
    lv = MatchLevel(prof, t, ml)
    If Len(t) <= ml Then lv = 0
    If mScope > 0 Then
        cur = modProfile.LevelOfStyle(prof, p.Style.NameLocal)
        TrackScope p, t, IIf(cur > 0, cur, lv)
        If lv > 0 And Not mOpen Then If WithinOf(prof, lv) > 0 Then lv = 0
    End If
    Classify = lv
End Function

' Vung chon bat dau giua van ban: doc cac doan phia truoc de biet da o trong Dieu nao chua
Private Sub PrimeScope(ByVal rng As Range, ByVal prof As Object)
    Dim p As Paragraph, a As Long, t As String, ml As Long, lv As Long
    ResetScope prof
    If mScope = 0 Or rng.StoryType <> 1 Then Exit Sub
    a = rng.Paragraphs(1).Range.Start
    If a <= 0 Then Exit Sub
    For Each p In rng.Document.Range(0, a).Paragraphs
        If p.Range.Start < a Then lv = Classify(p, prof, t, ml)
    Next p
End Sub

' Tra ve nhieu dong "stt|cap|tien to se bo", moi dong ket thuc bang vbLf
Public Function PreviewTyped(ByVal rng As Range, ByVal profileName As String) As String
    Dim prof As Object, p As Paragraph, i As Long, lv As Long, ml As Long, t As String, s As String
    Set prof = modProfile.LoadProfile(profileName)
    PrimeScope rng, prof
    For Each p In rng.Paragraphs
        i = i + 1
        lv = Classify(p, prof, t, ml)
        If lv > 0 Then s = s & CStr(i) & "|" & CStr(lv) & "|" & Left$(t, ml) & vbLf
    Next p
    PreviewTyped = s
End Function

' Tra ve so doan da chuyen. Khong co gi de chuyen -> khong dung toi van ban.
Public Function ConvertTyped(ByVal rng As Range, ByVal profileName As String) As Long
    Dim doc As Document, prof As Object, p As Paragraph, i As Long, k As Long, n As Long, en As Long, ed As String
    Dim plan() As String, kv() As String
    plan = Split(PreviewTyped(rng, profileName), vbLf)
    If UBound(plan) < 1 Then Exit Function
    Set doc = rng.Document
    modUndo.BeginUndo doc, "Chuyen so go tay"
    On Error GoTo EH
    Set prof = modProfile.LoadProfile(profileName)
    modLists.EnsureProfile doc, prof
    modLists.SetActiveProfile doc, profileName
    kv = Split(plan(0), "|")
    For Each p In rng.Paragraphs
        i = i + 1
        If i = CLng(kv(0)) Then
            doc.Range(p.Range.Start, p.Range.Start + Len(kv(2))).Delete
            p.Style = doc.Styles(modProfile.LevelStyle(prof, CLng(kv(1))))
            n = n + 1
            k = k + 1
            If k >= UBound(plan) Then Exit For
            kv = Split(plan(k), "|")
        End If
    Next p
    modPoints.FixRange rng, prof
    modUndo.EndUndo
    ConvertTyped = n
    Exit Function
EH:
    en = Err.Number: ed = Err.Description
    modUndo.EndUndo
    Err.Raise en, "modConvert", ed
End Function
