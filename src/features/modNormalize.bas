Attribute VB_Name = "modNormalize"
Option Explicit
' Chuan hoa trang / phong / gian dong / so trang theo chuan (config/standards/*.ini) + ho so.
' Cung mot loi chay cho xem truoc (apply=False, khong ghi) va ap dung (apply=True): dem so thay doi.
' Khong dung Font.Reset (mat in dam, S4). Chi sua thuoc tinh sai, nen chay lai = 0 thay doi.

Private mTotal As Long
Private mOut As String

Private Sub Note(ByVal key As String, ByVal n As Long)
    If n > 0 Then
        mOut = mOut & key & "|" & CStr(n) & vbLf
        mTotal = mTotal + n
    End If
End Sub

Private Function LoadStd(ByVal stdName As String) As Object
    Dim d As Object, f As String
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    f = modConfig.ConfigDir & "\standards\" & stdName & ".ini"
    If Len(Dir$(f)) = 0 Then Err.Raise vbObjectError + 1003, "modNormalize", modStrings.T("err.noconfig")
    modProfile.ParseIni modConfig.ReadUtf8(f), d
    Set LoadStd = d
End Function

Private Function Num(ByVal std As Object, ByVal key As String, ByVal def As String) As Single
    Num = CSng(Val(modProfile.PGet(std, key, def)))
End Function

' ---- Trang ----
Private Function DoPage(ByVal doc As Document, ByVal std As Object, ByVal apply As Boolean) As Long
    Dim sec As Section, n As Long, t As Single, b As Single, l As Single, r As Single, w As Single, h As Single
    Dim ew As Single, eh As Single
    t = CentimetersToPoints(Num(std, "page.top", "2"))
    b = CentimetersToPoints(Num(std, "page.bottom", "2"))
    l = CentimetersToPoints(Num(std, "page.left", "3"))
    r = CentimetersToPoints(Num(std, "page.right", "2"))
    w = CentimetersToPoints(21)
    h = CentimetersToPoints(29.7)
    For Each sec In doc.Sections
        With sec.PageSetup
            If .Orientation = 0 Then
                ew = w: eh = h
            Else
                ew = h: eh = w
            End If
            If Abs(.PageWidth - ew) > 1 Or Abs(.PageHeight - eh) > 1 Then
                n = n + 1
                If apply Then .PaperSize = 7
            End If
            If Abs(.TopMargin - t) > 0.5 Then
                n = n + 1
                If apply Then .TopMargin = t
            End If
            If Abs(.BottomMargin - b) > 0.5 Then
                n = n + 1
                If apply Then .BottomMargin = b
            End If
            If Abs(.LeftMargin - l) > 0.5 Then
                n = n + 1
                If apply Then .LeftMargin = l
            End If
            If Abs(.RightMargin - r) > 0.5 Then
                n = n + 1
                If apply Then .RightMargin = r
            End If
        End With
    Next sec
    DoPage = n
End Function

' ---- Style: fiPts = -1 -> khong dong den thut dau dong (do danh so quan ly) ----
Private Function FixStyle(ByVal st As Style, ByVal std As Object, ByVal apply As Boolean, ByVal fiPts As Single) As Long
    Dim n As Long, fn As String, fs As Single, ls As Single, sa As Single, sb As Single
    fn = modProfile.PGet(std, "base.font", "Times New Roman")
    fs = Num(std, "base.size", "13")
    ls = LinesToPoints(Num(std, "base.linespacing", "1.15"))
    sa = Num(std, "base.spaceafter", "6")
    sb = Num(std, "base.spacebefore", "0")
    With st
        If .Font.Name <> fn Then
            n = n + 1
            If apply Then .Font.Name = fn
        End If
        If Abs(.Font.Size - fs) > 0.01 Then
            n = n + 1
            If apply Then .Font.Size = fs
        End If
        With .ParagraphFormat
            If .LineSpacingRule <> 5 Or Abs(.LineSpacing - ls) > 0.1 Then
                n = n + 1
                If apply Then
                    .LineSpacingRule = 5
                    .LineSpacing = ls
                End If
            End If
            If Abs(.SpaceAfter - sa) > 0.1 Then
                n = n + 1
                If apply Then .SpaceAfter = sa
            End If
            If Abs(.SpaceBefore - sb) > 0.1 Then
                n = n + 1
                If apply Then .SpaceBefore = sb
            End If
            If fiPts >= 0 Then
                If Abs(.FirstLineIndent - fiPts) > 0.5 Then
                    n = n + 1
                    If apply Then .FirstLineIndent = fiPts
                End If
            End If
        End With
    End With
    FixStyle = n
End Function

Private Function DoStyles(ByVal doc As Document, ByVal prof As Object, ByVal std As Object, ByVal apply As Boolean) As Long
    Dim n As Long, i As Long, st As Style, fi As Single
    fi = CentimetersToPoints(Num(std, "base.firstindent", "0"))
    n = n + FixStyle(doc.Styles(-1), std, apply, fi)        ' Normal
    n = n + FixStyle(doc.Styles(-32), std, apply, 0)        ' Header
    n = n + FixStyle(doc.Styles(-33), std, apply, 0)        ' Footer
    For i = 1 To modProfile.LevelCount(prof)
        Set st = Nothing
        On Error Resume Next
        Set st = doc.Styles(modProfile.LevelStyle(prof, i))
        On Error GoTo 0
        If Not st Is Nothing Then
            n = n + FixStyle(st, std, apply, -1)
            If st.ParagraphFormat.PageBreakBefore Then
                n = n + 1
                If apply Then st.ParagraphFormat.PageBreakBefore = False
            End If
        End If
    Next i
    Set st = Nothing
    On Error Resume Next
    Set st = doc.Styles("STC_TocTitle")
    On Error GoTo 0
    If Not st Is Nothing Then
        If st.ParagraphFormat.PageBreakBefore Then
            n = n + 1
            If apply Then st.ParagraphFormat.PageBreakBefore = False
        End If
    End If
    DoStyles = n
End Function

Private Function TocStyleNames(ByVal doc As Document) As String
    Dim i As Long
    For i = -20 To -28 Step -1      ' wdStyleTOC1..9
        TocStyleNames = TocStyleNames & "|" & doc.Styles(i).NameLocal & "|"
    Next i
End Function

' Chi can deu doan than van ban dang can trai. Bo qua: doan trong, de muc, style cap (ho so tu quy dinh), muc luc,
' doan co ngat dong mem (Shift+Enter: can deu se keo gian dong ngan). Khong sua style Normal vi bang va dau/chan trang ke thua no.
Private Function CanJustify(ByVal p As Paragraph, ByVal f As ParagraphFormat, ByVal prof As Object, ByVal tocNames As String) As Boolean
    Dim t As String, nm As String
    If f.Alignment <> 0 Then Exit Function
    If f.OutlineLevel <> 10 Then Exit Function
    t = p.Range.Text
    If Len(t) <= 1 Or InStr(t, Chr(11)) > 0 Then Exit Function
    nm = p.Style.NameLocal
    If modProfile.LevelOfStyle(prof, nm) > 0 Then Exit Function
    CanJustify = (InStr(tocNames, "|" & nm & "|") = 0)
End Function

' ---- Tung doan: font/co sai (ke ca run), gian dong truc tiep, can deu; bang chi sua font, bo thut dau dong ----
Private Sub DoParas(ByVal doc As Document, ByVal prof As Object, ByVal std As Object, ByVal apply As Boolean, ByRef nFont As Long, ByRef nSize As Long, ByRef nSpace As Long, ByRef nAlign As Long)
    Dim p As Paragraph, r As Range, fn As String, fs As Single, ls As Single, sa As Single, sb As Single, inTbl As Boolean, just As Boolean, tocNames As String
    Dim f As ParagraphFormat    ' doc qua p.Format: ~0,03 ms/thuoc tinh; doc thang p.LineSpacing, p.Alignment... ~0,8 ms (do 2026-12-30)
    just = (LCase$(modProfile.PGet(std, "base.align")) = "justify")
    If just Then tocNames = TocStyleNames(doc)
    fn = modProfile.PGet(std, "base.font", "Times New Roman")
    fs = Num(std, "base.size", "13")
    ls = LinesToPoints(Num(std, "base.linespacing", "1.15"))
    sa = Num(std, "base.spaceafter", "6")
    sb = Num(std, "base.spacebefore", "0")
    For Each p In doc.Paragraphs
        Set r = p.Range
        Set f = p.Format
        inTbl = r.Information(12)
        If r.Font.Name <> fn Then
            nFont = nFont + 1
            If apply Then r.Font.Name = fn
        End If
        If Abs(r.Font.Size - fs) > 0.01 Then
            nSize = nSize + 1
            If apply Then r.Font.Size = fs
        End If
        If inTbl Then
            If Abs(f.FirstLineIndent) > 0.5 Then
                nSpace = nSpace + 1
                If apply Then p.FirstLineIndent = 0
            End If
        Else
            If f.LineSpacingRule <> 5 Or Abs(f.LineSpacing - ls) > 0.1 Or Abs(f.SpaceAfter - sa) > 0.1 Or Abs(f.SpaceBefore - sb) > 0.1 Then
                nSpace = nSpace + 1
                If apply Then
                    p.LineSpacingRule = 5
                    p.LineSpacing = ls
                    p.SpaceAfter = sa
                    p.SpaceBefore = sb
                End If
            End If
            If just Then
                If CanJustify(p, f, prof, tocNames) Then
                    nAlign = nAlign + 1
                    If apply Then p.Alignment = 3
                End If
            End If
        End If
    Next p
End Sub

' ---- So trang (field PAGE) o chan/dau trang; khong ghi de noi dung co san ----
Private Function HasPageField(ByVal rng As Range) As Boolean
    Dim f As Field
    For Each f In rng.Fields
        If f.Type = 33 Then HasPageField = True
    Next f
End Function

' Doan chi gom so trang ("1", "- 1 -"), khong co chu nao khac cua nguoi dung
Private Function OnlyPageNo(ByVal p As Paragraph) As Boolean
    Dim t As String, ch As Variant
    If p.Range.Fields.Count <> 1 Then Exit Function
    If p.Range.Fields(1).Type <> 33 Then Exit Function
    t = Replace(p.Range.Text, p.Range.Fields(1).Result.Text, "", 1, 1)
    For Each ch In Array(vbCr, " ", "-", ChrW(8211), ChrW(160), vbTab)
        t = Replace(t, CStr(ch), "")
    Next ch
    OnlyPageNo = (Len(t) = 0)
End Function

' Xoa doan thu i cua dau/chan trang. Doan cuoi khong xoa duoc dau doan -> gop vao doan truoc va tra lai dinh dang doan truoc
Private Sub DropPara(ByVal hf As HeaderFooter, ByVal i As Long)
    Dim cc As ContentControl, r As Range, q As Paragraph, pf As ParagraphFormat, st As String
    Set cc = hf.Range.Paragraphs(i).Range.ParentContentControl
    If cc Is Nothing Then
        If hf.Range.Paragraphs(i).Range.ContentControls.Count > 0 Then Set cc = hf.Range.Paragraphs(i).Range.ContentControls(1)
    End If
    If Not cc Is Nothing Then
        cc.LockContentControl = False
        cc.LockContents = False
        cc.Delete False
    End If
    Set r = hf.Range.Paragraphs(i).Range
    If i < hf.Range.Paragraphs.Count Then
        r.Delete
        Exit Sub
    End If
    r.MoveEnd 1, -1
    If i > 1 Then
        Set q = hf.Range.Paragraphs(i - 1)
        If Not q.Range.Information(12) Then
            Set pf = q.Format.Duplicate
            st = q.Style.NameLocal
            r.SetRange q.Range.End - 1, r.End
            r.Delete
            hf.Range.Paragraphs(i - 1).Style = st
            hf.Range.Paragraphs(i - 1).Format = pf
            Exit Sub
        End If
    End If
    r.Delete
End Sub

' Bo so trang dung rieng mot doan (do ban cu hoac chuan khac dat o phia doi dien); chu nguoi dung go thi giu nguyen
Private Function DropNumbers(ByVal hf As HeaderFooter, ByVal apply As Boolean) As Long
    Dim i As Long, n As Long
    For i = hf.Range.Paragraphs.Count To 1 Step -1
        If OnlyPageNo(hf.Range.Paragraphs(i)) Then
            n = n + 1
            If apply Then DropPara hf, i
        End If
    Next i
    DropNumbers = n
End Function

' Bao dam co so trang, canh giua
Private Function EnsureNumber(ByVal doc As Document, ByVal hf As HeaderFooter, ByVal apply As Boolean) As Long
    Dim n As Long, r As Range, p As Paragraph
    If HasPageField(hf.Range) Then
        For Each p In hf.Range.Paragraphs
            If p.Alignment <> 1 Then
                If OnlyPageNo(p) Then
                    n = n + 1
                    If apply Then p.Alignment = 1
                End If
            End If
        Next p
    Else
        n = 1
        If apply Then
            If Len(hf.Range.Text) > 1 Then hf.Range.InsertParagraphAfter
            Set r = hf.Range.Paragraphs(hf.Range.Paragraphs.Count).Range
            r.Collapse 1
            doc.Fields.Add r, 33
            hf.Range.Paragraphs(hf.Range.Paragraphs.Count).Alignment = 1
        End If
    End If
    EnsureNumber = n
End Function

Private Function SideOf(ByVal sec As Section, ByVal atHeader As Boolean, ByVal idx As Long) As HeaderFooter
    If atHeader Then Set SideOf = sec.Headers(idx) Else Set SideOf = sec.Footers(idx)
End Function

Private Function HfEmpty(ByVal hf As HeaderFooter) As Boolean
    With hf.Range
        HfEmpty = (Len(.Text) <= 1 And .Fields.Count = 0 And .InlineShapes.Count = 0 And .ShapeRange.Count = 0)
    End With
End Function

' Trang dau cua section: hide = khong hien so. Section sau section 1 van phai hien so, tru khi danh so lai tu 1 (phu luc)
Private Function DoFirstPage(ByVal doc As Document, ByVal sec As Section, ByVal hide As Boolean, ByVal atHeader As Boolean, ByVal apply As Boolean) As Long
    Dim diff As Boolean, hf As HeaderFooter
    diff = (sec.PageSetup.DifferentFirstPageHeaderFooter <> 0)
    If hide Then
        If Not diff Then
            DoFirstPage = 1
            If apply Then sec.PageSetup.DifferentFirstPageHeaderFooter = -1
        End If
    ElseIf diff Then
        If HfEmpty(sec.Headers(2)) And HfEmpty(sec.Footers(2)) Then
            DoFirstPage = 1
            If apply Then sec.PageSetup.DifferentFirstPageHeaderFooter = 0
        Else
            ' Trang dau co tieu de rieng: giu nguyen, chi them so; dang noi voi section truoc thi khong dung toi
            Set hf = SideOf(sec, atHeader, 2)
            If Not (sec.Index > 1 And hf.LinkToPrevious) Then DoFirstPage = EnsureNumber(doc, hf, apply)
        End If
    End If
End Function

Private Function RestartsAtOne(ByVal sec As Section) As Boolean
    With sec.Headers(1).PageNumbers
        If .RestartNumberingAtSection Then RestartsAtOne = (.StartingNumber <= 1)
    End With
End Function

Private Function DoPageNumber(ByVal doc As Document, ByVal std As Object, ByVal apply As Boolean) As Long
    Dim sec As Section, hf As HeaderFooter, where As String, first As Boolean, n As Long, atHeader As Boolean
    where = LCase$(modProfile.PGet(std, "pagenumber.where", "footer"))
    If where = "none" Then Exit Function
    atHeader = (where = "header")
    first = (Val(modProfile.PGet(std, "pagenumber.firstpage", "0")) <> 0)
    For Each sec In doc.Sections
        n = n + DoFirstPage(doc, sec, (Not first) And (sec.Index = 1 Or RestartsAtOne(sec)), atHeader, apply)
        Set hf = SideOf(sec, Not atHeader, 1)
        If Not (sec.Index > 1 And hf.LinkToPrevious) Then n = n + DropNumbers(hf, apply)
        Set hf = SideOf(sec, atHeader, 1)
        If Not (sec.Index > 1 And hf.LinkToPrevious) Then n = n + EnsureNumber(doc, hf, apply)
    Next sec
    DoPageNumber = n
End Function

Private Function Core(ByVal doc As Document, ByVal profileName As String, ByVal stdName As String, ByVal apply As Boolean) As String
    Dim prof As Object, std As Object, nF As Long, nS As Long, nP As Long, nA As Long
    mOut = "": mTotal = 0
    Set prof = modProfile.LoadProfile(profileName)
    If Len(stdName) = 0 Then stdName = modProfile.PGet(prof, "profile.standard", "ND30")
    Set std = LoadStd(stdName)
    Note "norm.page", DoPage(doc, std, apply)
    Note "norm.style", DoStyles(doc, prof, std, apply)
    DoParas doc, prof, std, apply, nF, nS, nP, nA
    Note "norm.font", nF
    Note "norm.size", nS
    Note "norm.space", nP
    Note "norm.align", nA
    Note "norm.footer", DoPageNumber(doc, std, apply)
    Core = mOut
End Function

' Tra ve cac dong "khoa|so luong" (khoa tra cuu qua modStrings.T); chuoi rong = khong co gi can sua
Public Function PreviewStandard(ByVal doc As Document, ByVal profileName As String, ByVal stdName As String) As String
    PreviewStandard = Core(doc, profileName, stdName, False)
End Function

' Tra ve tong so thay doi; mot UndoRecord
Public Function ApplyStandard(ByVal doc As Document, ByVal profileName As String, ByVal stdName As String) As Long
    Dim en As Long, ed As String
    modUndo.BeginUndo doc, "Chuan hoa trang va phong"
    On Error GoTo EH
    Core doc, profileName, stdName, True
    ApplyStandard = mTotal
    modUndo.EndUndo
    Exit Function
EH:
    en = Err.Number: ed = Err.Description
    modUndo.EndUndo
    Err.Raise en, "modNormalize", ed
End Function
