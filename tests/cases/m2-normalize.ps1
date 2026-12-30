# Test M2: KB-B1..B3, KB-F1 (chuẩn hóa trang/phông/giãn dòng/số trang), idempotent, Undo, chữ không đổi.
# Văn bản tổng hợp. Dot-source từ run-tests.ps1 (dùng Invoke-Macro, Get-* của m1-numbering.ps1).

function Get-Snap($d) {
    $ps = @(1..$d.Paragraphs.Count | ForEach-Object {
            $p = $d.Paragraphs.Item($_)
            '{0}/{1}/{2:N1}/{3:N1}/{4:N1}' -f $p.Range.Font.Name, $p.Range.Font.Size, $p.LineSpacing, $p.SpaceAfter, $p.SpaceBefore })
    $s = $d.Sections.Item(1).PageSetup
    $ft = "$($d.Sections.Item(1).Footers.Item(1).Range.Fields.Count)H$($d.Sections.Item(1).Headers.Item(1).Range.Fields.Count)"
    $al = @(1..$d.Paragraphs.Count | ForEach-Object { $d.Paragraphs.Item($_).Alignment }) -join ""
    return ($ps -join ';') + ('#{0:N1}/{1:N1}/{2:N1}/{3:N1}/{4:N1}#F{5}' -f $s.PageWidth, $s.TopMargin, $s.BottomMargin, $s.LeftMargin, $s.RightMargin, $ft) + "A$al"
}

function New-M2Doc($w) {
    $t = 'Tieu de', 'Pham vi ap dung', 'Khoan mot', 'Diem a', 'Doan van thuong co chu dam trong do', 'Doan cuoi'
    $d = New-TestDoc $w $t
    $lv = 1, 1, 2, 3
    for ($i = 1; $i -le 4; $i++) { Set-Level $w $d $i $lv[$i-1] 'HopDong' }
    # định dạng rác: font/cỡ lạ, giãn dòng đơn, lề Letter
    $d.Paragraphs.Item(2).Range.Font.Name = 'Calibri'; $d.Paragraphs.Item(2).Range.Font.Size = 14
    $r5 = $d.Paragraphs.Item(5).Range; $r5.Font.Name = 'Arial'; $r5.Font.Size = 11
    $r5.ParagraphFormat.SpaceAfter = 0; $r5.ParagraphFormat.LineSpacingRule = 0
    $wd = $d.Range($r5.Start + 20, $r5.Start + 25); $wd.Font.Bold = $true
    $d.Paragraphs.Item(6).Range.Font.Size = 16
    $ps = $d.Sections.Item(1).PageSetup
    $ps.PaperSize = 2   # Letter
    $ps.TopMargin = 72; $ps.BottomMargin = 72; $ps.LeftMargin = 72; $ps.RightMargin = 72
    [void]$d.Comments.Add($d.Paragraphs.Item(3).Range, 'nhan xet')
    [void]$d.Footnotes.Add($d.Paragraphs.Item(4).Range.Characters.Item(1), [Type]::Missing, 'chu thich')
    $d.Content.InsertParagraphAfter()
    $tb = $d.Tables.Add($d.Paragraphs.Last.Range, 1, 2)
    $tb.Cell(1, 1).Range.Text = 'O mot'; $tb.Cell(1, 2).Range.Text = 'O hai'
    $tb.Range.Font.Name = 'Verdana'; $tb.Range.Font.Size = 9
    return $d
}

# Số trang: chuyển số do bản cũ đặt ở chân trang, giữ chữ của người dùng, văn bản nhiều section. Gọi trong Invoke-M2Tests (dùng Add-Res ở đó).
function Invoke-Norm($w, $d, $std) { [int](Invoke-Macro $w 'modApi.NormalizeDoc' @([string]$d.Name, 'HopDong', [string]$std)) }
function Get-HfText($hf) { ([string]$hf.Range.Text) -replace '\r', '/' }

function Invoke-M2PageNumberTests($w) {
    # a) chân trang có chữ + số trang ở đoạn cuối (đúng kiểu bản cũ tạo ra)
    $d = New-TestDoc $w ('Mot', 'Hai')
    $ft = $d.Sections.Item(1).Footers.Item(1)
    $ft.Range.Text = 'Cong ty ABC'; $ft.Range.InsertParagraphAfter()
    $r = $ft.Range.Paragraphs.Last.Range; $r.Collapse(1); [void]$d.Fields.Add($r, 33); $ft.Range.Paragraphs.Last.Alignment = 1
    $d.UndoClear(); [void](Invoke-Norm $w $d 'ND30')
    $sec = $d.Sections.Item(1)
    Add-Res 'KB-B1 so-cu-chan-trang' ($sec.Headers.Item(1).Range.Fields.Count -eq 1 -and $sec.Footers.Item(1).Range.Fields.Count -eq 0) "h=$($sec.Headers.Item(1).Range.Fields.Count) f=$($sec.Footers.Item(1).Range.Fields.Count)"
    $p = $sec.Footers.Item(1).Range.Paragraphs
    Add-Res 'KB-B1 giu-chu-chan-trang' ((Get-HfText $sec.Footers.Item(1)) -eq 'Cong ty ABC/' -and $p.Item(1).Alignment -eq 0) "[$(Get-HfText $sec.Footers.Item(1))] align=$($p.Item(1).Alignment)"
    $n2 = Invoke-Norm $w $d 'ND30'
    Add-Res 'KB-B1 so-cu idempotent' ($n2 -eq 0) "lần 2=$n2"
    # đổi sang ISO (chân trang, hiện cả trang đầu): không còn hai số
    [void](Invoke-Norm $w $d 'ISO9001'); $sec = $d.Sections.Item(1)
    Add-Res 'KB-B1 doi-chuan-ISO' ($sec.Headers.Item(1).Range.Fields.Count -eq 0 -and $sec.Footers.Item(1).Range.Fields.Count -eq 1 -and (Get-HfText $sec.Footers.Item(1)) -like 'Cong ty ABC/*' -and $sec.PageSetup.DifferentFirstPageHeaderFooter -eq 0) (Get-HfText $sec.Footers.Item(1))
    $d.Close(0)

    # b) "Trang X" do người dùng tự gõ: không xóa
    $d = New-TestDoc $w ('Mot', 'Hai')
    $ft = $d.Sections.Item(1).Footers.Item(1); $ft.Range.Text = 'Trang '
    $r = $ft.Range; [void]$r.MoveEnd(1, -1); $r.Collapse(0); [void]$d.Fields.Add($r, 33)
    [void](Invoke-Norm $w $d 'ND30')
    Add-Res 'KB-B1 giu-so-trang-tu-go' ((Get-HfText $d.Sections.Item(1).Footers.Item(1)) -like 'Trang *') (Get-HfText $d.Sections.Item(1).Footers.Item(1))
    $d.Close(0)

    # c) số trang nằm trong content control (kiểu Insert > Page Number của Word)
    $d = New-TestDoc $w ('Mot', 'Hai')
    $ft = $d.Sections.Item(1).Footers.Item(1); [void]$d.Fields.Add($ft.Range, 33)
    [void]$ft.Range.ContentControls.Add(0, $ft.Range.Paragraphs.Item(1).Range)
    [void](Invoke-Norm $w $d 'ND30'); $ft = $d.Sections.Item(1).Footers.Item(1)
    Add-Res 'KB-B1 so-trong-content-control' ($ft.Range.Fields.Count -eq 0 -and $ft.Range.ContentControls.Count -eq 0) "f=$($ft.Range.Fields.Count) cc=$($ft.Range.ContentControls.Count)"
    $d.Close(0)

    # d) hai section: chỉ ẩn ở trang thứ nhất của văn bản; section 3 đánh số lại từ 1 (phụ lục) thì ẩn trang đầu của nó
    $d = New-TestDoc $w ('Mot', 'Hai', 'Ba')
    $d.Paragraphs.Item(3).Range.InsertBreak(2); $d.Paragraphs.Item(2).Range.InsertBreak(2)
    foreach ($x in $d.Sections) { $x.PageSetup.DifferentFirstPageHeaderFooter = -1 }   # trạng thái bản cũ để lại
    $pn = $d.Sections.Item(3).Headers.Item(1).PageNumbers; $pn.RestartNumberingAtSection = $true; $pn.StartingNumber = 1
    [void](Invoke-Norm $w $d 'ND30')
    $df = @($d.Sections | ForEach-Object { [int]($_.PageSetup.DifferentFirstPageHeaderFooter -ne 0) }) -join ''
    $hf = @($d.Sections | ForEach-Object { $_.Headers.Item(1).Range.Fields.Count }) -join ''
    Add-Res 'KB-B1 nhieu-section' ($df -eq '101' -and $hf -eq '111') "khac-trang-dau=$df so=$hf"
    Add-Res 'KB-B1 nhieu-section idempotent' ((Invoke-Norm $w $d 'ND30') -eq 0)
    $d.Close(0)

    # e) section 2 có tiêu đề riêng ở trang đầu: giữ nội dung, thêm số vào tiêu đề đó
    $d = New-TestDoc $w ('Mot', 'Hai'); $d.Paragraphs.Item(2).Range.InsertBreak(2)
    $s2 = $d.Sections.Item(2); $s2.PageSetup.DifferentFirstPageHeaderFooter = -1
    $s2.Headers.Item(2).LinkToPrevious = $false; $s2.Headers.Item(2).Range.Text = 'PHU LUC'
    [void](Invoke-Norm $w $d 'ND30'); $h2 = $d.Sections.Item(2).Headers.Item(2)
    Add-Res 'KB-B1 giu-tieu-de-trang-dau' ((Get-HfText $h2) -like 'PHU LUC/*' -and $h2.Range.Fields.Count -eq 1) (Get-HfText $h2)
    $d.Close(0)
}

# Căn đều hai bên (mục II.6.e): chỉ đoạn thân văn bản đang căn trái; không đụng căn giữa/phải, bảng, đoạn có ngắt dòng mềm
function Invoke-M2AlignTests($w) {
    $d = New-TestDoc $w ('Giua', 'Phai', 'Than van ban', "Dong mot$([char]11)Dong hai", 'De muc', 'Cuoi')
    $d.Paragraphs.Item(1).Alignment = 1; $d.Paragraphs.Item(2).Alignment = 2; $d.Paragraphs.Item(5).OutlineLevel = 1
    $d.Content.InsertParagraphAfter(); $tb = $d.Tables.Add($d.Paragraphs.Last.Range, 1, 1); $tb.Cell(1, 1).Range.Text = 'O'
    $d.UndoClear()
    $pv = [string](Invoke-Macro $w 'modApi.PreviewNormalize' @([string]$d.Name, 'HopDong', 'ND30'))
    Add-Res 'KB-B1 can-deu xem-truoc' ($pv -match 'norm\.align\|2') ($pv -replace "`n", ' ')
    [void](Invoke-Norm $w $d 'ND30')
    $a = @(1..6 | ForEach-Object { $d.Paragraphs.Item($_).Alignment }) -join ''
    Add-Res 'KB-B1 can-deu chon-loc' ($a -eq '123003' -and $tb.Range.Paragraphs.Item(1).Alignment -eq 0) "$a bang=$($tb.Range.Paragraphs.Item(1).Alignment)"
    Add-Res 'KB-B1 can-deu idempotent' ((Invoke-Norm $w $d 'ND30') -eq 0)
    $d.Close(0)
}

function Invoke-M2Tests($w) {
    $res = New-Object System.Collections.Generic.List[object]
    function Add-Res($n, $ok, $d = '') { $res.Add([pscustomobject]@{ Name = $n; Ok = [bool]$ok; Detail = $d }); [Console]::Error.WriteLine("  .. $n $ok $d") }
    function Near($a, $b, $tol = 0.6) { [math]::Abs([double]$a - [double]$b) -le $tol }
    $cm = 28.3465

    try {
        $d = New-M2Doc $w
        $texts0 = Get-Texts $d; $ls0 = Get-ListStrings $d
        $cm0 = $d.Comments.Count; $fn0 = $d.Footnotes.Count; $tb0 = $d.Tables.Count
        $snap0 = Get-Snap $d

        # --- Xem trước: có nội dung, không sửa văn bản
        $pv = [string](Invoke-Macro $w 'modApi.PreviewNormalize' @([string]$d.Name, 'HopDong', 'ND30'))
        Add-Res 'KB-F1 preview' ($pv -match 'norm\.page' -and $pv -match 'norm\.font') ($pv -replace "`n", ' ')
        Add-Res 'KB-F1 preview-khong-sua' ((Get-Snap $d) -eq $snap0)

        # --- Áp ND30
        $d.UndoClear()
        $n = [int](Invoke-Macro $w 'modApi.NormalizeDoc' @([string]$d.Name, 'HopDong', 'ND30'))
        Add-Res 'KB-B1 count' ($n -gt 0) "thay đổi $n"
        $s = $d.Sections.Item(1).PageSetup
        Add-Res 'KB-B1 a4' ((Near $s.PageWidth (21 * $cm)) -and (Near $s.PageHeight (29.7 * $cm))) "$($s.PageWidth)x$($s.PageHeight)"
        Add-Res 'KB-B1 le' ((Near $s.TopMargin (2 * $cm)) -and (Near $s.BottomMargin (2 * $cm)) -and (Near $s.LeftMargin (3 * $cm)) -and (Near $s.RightMargin (2 * $cm))) "$($s.TopMargin)/$($s.BottomMargin)/$($s.LeftMargin)/$($s.RightMargin)"
        $bad = @(1..$d.Paragraphs.Count | Where-Object { $r = $d.Paragraphs.Item($_).Range; $r.Font.Name -ne 'Times New Roman' -or $r.Font.Size -ne 13 })
        Add-Res 'KB-B2 font-size-0-sai' ($bad.Count -eq 0) "đoạn sai: $($bad -join ',')"
        Add-Res 'KB-B2 giu-in-dam' ($d.Range($d.Paragraphs.Item(5).Range.Start + 20, $d.Paragraphs.Item(5).Range.Start + 25).Font.Bold -eq -1)
        $p5 = $d.Paragraphs.Item(5)
        Add-Res 'KB-B3 giãn dòng 1.15' ((Near $p5.LineSpacing 13.8 0.2) -and $p5.LineSpacingRule -eq 5) "$($p5.LineSpacing)/$($p5.LineSpacingRule)"
        Add-Res 'KB-B3 thut-dau-dong' (Near $p5.FirstLineIndent (1.27 * $cm) 0.6) "FirstLineIndent $($p5.FirstLineIndent)"
        Add-Res 'KB-B3 so-giu-nguyen' ((Join-Arr (Get-ListStrings $d)) -eq (Join-Arr $ls0)) (Join-Arr (Get-ListStrings $d))
        Add-Res 'KB-F1 dieu-thut' ((Near $d.Paragraphs.Item(1).FirstLineIndent 0 0.6) -and (Near $d.Paragraphs.Item(1).LeftIndent 0 0.6)) "$($d.Paragraphs.Item(1).FirstLineIndent)/$($d.Paragraphs.Item(1).LeftIndent)"
        Add-Res 'KB-F1 chu-khong-doi' ((Join-Arr (Get-Texts $d)) -eq (Join-Arr $texts0))
        Add-Res 'KB-F1 khong-mat-cmt-fn-bang' ($d.Comments.Count -eq $cm0 -and $d.Footnotes.Count -eq $fn0 -and $d.Tables.Count -eq $tb0) "$($d.Comments.Count)/$($d.Footnotes.Count)/$($d.Tables.Count)"
        $sec = $d.Sections.Item(1)
        # NĐ 30/2020, Phụ lục I, Phần I, mục I.7: giữa lề trên, không hiện ở trang thứ nhất
        $h = $sec.Headers.Item(1).Range; $ff = $sec.Footers.Item(1).Range
        Add-Res 'KB-B1 so-trang' ($h.Fields.Count -eq 1 -and $h.Paragraphs.Last.Alignment -eq 1 -and $ff.Fields.Count -eq 0 -and $sec.PageSetup.DifferentFirstPageHeaderFooter -ne 0) "header=$($h.Fields.Count) footer=$($ff.Fields.Count)"
        Add-Res 'KB-B1 can-deu' ($d.Paragraphs.Item(5).Alignment -eq 3) "align=$($d.Paragraphs.Item(5).Alignment)"
        $snap1 = Get-Snap $d

        # --- Idempotent
        $n2 = [int](Invoke-Macro $w 'modApi.NormalizeDoc' @([string]$d.Name, 'HopDong', 'ND30'))
        Add-Res 'KB-F1 idempotent-count' ($n2 -eq 0) "lần 2 thay đổi $n2"
        Add-Res 'KB-F1 idempotent-snap' ((Get-Snap $d) -eq $snap1)
        $pv2 = [string](Invoke-Macro $w 'modApi.PreviewNormalize' @([string]$d.Name, 'HopDong', 'ND30'))
        Add-Res 'KB-F1 preview-sach' ($pv2.Trim() -eq '') $pv2

        # --- ISO 9001 (cỡ 12, giãn 1.2)
        $n3 = [int](Invoke-Macro $w 'modApi.NormalizeDoc' @([string]$d.Name, 'HopDong', 'ISO9001'))
        $bad = @(1..$d.Paragraphs.Count | Where-Object { $d.Paragraphs.Item($_).Range.Font.Size -ne 12 })
        Add-Res 'KB-B2 ISO co-12' ($bad.Count -eq 0 -and $n3 -gt 0) "đoạn sai: $($bad -join ',')"
        Add-Res 'KB-B3 ISO gian-1.2' (Near $d.Paragraphs.Item(5).LineSpacing 14.4 0.2) "$($d.Paragraphs.Item(5).LineSpacing)"
        $d.Close(0)

        Invoke-M2PageNumberTests $w
        Invoke-M2AlignTests $w

        # --- Undo: 1 lần Ctrl+Z về đúng trạng thái ban đầu
        $d = New-M2Doc $w
        $snapU = Get-Snap $d
        $d.UndoClear()
        [void](Invoke-Macro $w 'modApi.NormalizeDoc' @([string]$d.Name, 'HopDong', 'ND30'))
        [void]$d.Undo(1)
        Add-Res 'KB-F1 undo' ((Get-Snap $d) -eq $snapU) ((Get-Snap $d))
        $d.Close(0)
    } catch { Add-Res 'M2' $false $_.Exception.Message }

    return $res
}
