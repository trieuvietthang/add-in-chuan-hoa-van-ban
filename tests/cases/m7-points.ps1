# Test M7: thu tu diem tieng Viet (a b c d đ e g h i k l...), chuyen "1." go tay trong pham vi Dieu, chon kieu Khoan. Van ban tong hop.

function Invoke-M7Tests($w, $workDir) {
    $res = New-Object System.Collections.Generic.List[object]
    function Add-Res($n, $ok, $d = '') { $res.Add([pscustomobject]@{ Name = $n; Ok = [bool]$ok; Detail = $d }); [Console]::Error.WriteLine("  .. $n $ok $d") }
    function Check($n, $exp, $act) { $e = Join-Arr $exp; $a = Join-Arr $act; Add-Res $n ($e -eq $a) $(if ($e -ne $a) { "mong đợi [$e] thực tế [$a]" } else { '' }) }
    function New-Leveled([int[]]$lv, $prof) {
        $d = New-TestDoc $w @($lv | ForEach-Object { "Noi dung $_" })
        for ($i = 1; $i -le $lv.Count; $i++) { Set-Level $w $d $i $lv[$i - 1] $prof }
        return $d
    }

    # --- KB-A9 day chu cai tieng Viet, ve a) o khoan moi
    try {
        $d = New-TestDoc $w @(1..18 | ForEach-Object { "Doan $_" })
        Set-Level $w $d 1 1 'HopDong'; Set-Level $w $d 2 2 'HopDong'
        [void](Invoke-Macro $w 'modApi.ApplyLevelParas' @([string]$d.Name, 3, 16, 3, 'HopDong'))
        Set-Level $w $d 17 2 'HopDong'; Set-Level $w $d 18 3 'HopDong'
        $exp = @('Điều 1.', '1.', 'a)', 'b)', 'c)', 'd)', 'đ)', 'e)', 'g)', 'h)', 'i)', 'k)', 'l)', 'm)', 'n)', 'o)', '2.', 'a)')
        Check 'KB-A9 day-chu-cai' $exp (Get-ListStrings $d)
        # chen mot diem vao giua roi bam "Sap lai thu tu diem"
        $d.Paragraphs.Item(4).Range.InsertParagraphBefore()
        [void](Invoke-Macro $w 'modApi.FixPointsDoc' @([string]$d.Name, 'HopDong'))
        $exp2 = @('Điều 1.', '1.', 'a)', 'b)', 'c)', 'd)', 'đ)', 'e)', 'g)', 'h)', 'i)', 'k)', 'l)', 'm)', 'n)', 'o)', 'p)', '2.', 'a)')
        Check 'KB-A9 chen-giua' $exp2 (Get-ListStrings $d)
        $n2 = [int](Invoke-Macro $w 'modApi.FixPointsDoc' @([string]$d.Name, 'HopDong'))
        Add-Res 'KB-A9 idempotent' ($n2 -eq 0) "n=$n2"
        # xoa mot diem
        $d.Paragraphs.Item(4).Range.Delete() | Out-Null
        [void](Invoke-Macro $w 'modApi.FixPointsDoc' @([string]$d.Name, 'HopDong'))
        Check 'KB-A9 xoa-giua' $exp (Get-ListStrings $d)
        # mot lan Undo
        $d.Paragraphs.Item(4).Range.InsertParagraphBefore(); $bf = Get-Styles $d; $d.UndoClear()
        [void](Invoke-Macro $w 'modApi.FixPointsDoc' @([string]$d.Name, 'HopDong')); [void]$d.Undo(1)
        Check 'KB-A9 undo' $bf (Get-Styles $d)
        $d.Close(0)
    } catch { Add-Res 'KB-A9' $false $_.Exception.Message }

    # --- KB-A9 tiet nam duoi "đ)", "g)" dem lai tu (i); ca ba ho so
    foreach ($c in @(@('HopDong', 1, 2, 3, 4, 'Điều 1.', '1.'), @('QuyDinh', 3, 4, 5, 6, 'Điều 1.', '1.'), @('CongVan', 2, 3, 4, 5, '1.', '1.1.'))) {
        try {
            $p, $a, $b, $x, $t = $c[0..4]
            $d = New-Leveled @($a, $b, $x, $t, $t, $x, $x, $x, $x, $t, $t, $x, $x, $t, $a, $b, $x, $t) $p
            $s = Get-ListStrings $d
            Check "KB-A9 tiet-$p" @('a)', '(i)', '(ii)', 'b)', 'c)', 'd)', 'đ)', '(i)', '(ii)', 'e)', 'g)', '(i)') $s[2..13]
            Check "KB-A9 dau-$p" @($c[5], $c[6], 'a)', '(i)') @($s[0], $s[1], $s[16], $s[17])
            $d.Close(0)
        } catch { Add-Res "KB-A9 tiet-$($c[0])" $false $_.Exception.Message }
    }

    # --- KB-A9 chuan hoa: cac diem sau "d)" cung phong, co, vi tri thut; chay lai khong con gi de chinh
    try {
        $d = New-Leveled @(1, 2, 3, 3, 3, 3, 3, 3, 3) 'HopDong'
        [void](Invoke-Macro $w 'modApi.NormalizeDoc' @([string]$d.Name, 'HopDong', 'ND30'))
        $sig = @(3..9 | ForEach-Object { $q = $d.Paragraphs.Item($_); "$($q.Range.Font.Name)/$($q.Range.Font.Size)/$($q.LeftIndent)/$($q.FirstLineIndent)/$($q.Alignment)/$($q.SpaceAfter)" })
        Add-Res 'KB-A9 dinh-dang-dong-nhat' (@($sig | Select-Object -Unique).Count -eq 1 -and $sig[0] -like '*/13/*') (($sig | Select-Object -Unique) -join ' ; ')
        $pv = [string](Invoke-Macro $w 'modApi.PreviewNormalize' @([string]$d.Name, 'HopDong', 'ND30'))
        Add-Res 'KB-A9 chuan-hoa-idempotent' ($pv -eq '') $pv
        $d.Close(0)
    } catch { Add-Res 'KB-A9 chuan-hoa' $false $_.Exception.Message }

    # --- KB-A9 dan chieu "điểm đ khoản 1 Điều 1" dung, "điểm f" sai
    try {
        $d = New-TestDoc $w @('Mot', 'Hai', 'x', 'x', 'x', 'x', 'x', 'Theo điểm đ khoản 1 Điều 1 cua Hop dong', 'Theo điểm f khoản 1 Điều 1 cua Hop dong')
        Set-Level $w $d 1 1 'HopDong'; Set-Level $w $d 2 2 'HopDong'
        [void](Invoke-Macro $w 'modApi.ApplyLevelParas' @([string]$d.Name, 3, 7, 3, 'HopDong'))
        $o = [string](Invoke-Macro $w 'modApi.CheckRefsDoc' @([string]$d.Name, 'HopDong'))
        Check 'KB-A9 dan-chieu-diem-dd' @('R4', 'R5') @($o -split "`n" | Where-Object { $_ } | ForEach-Object { ($_ -split '\|')[0] })
        $d.Close(0)
    } catch { Add-Res 'KB-A9 dan-chieu' $false $_.Exception.Message }

    # --- KB-A4 "1." trong Dieu: chuyen; o phan dau va phu luc: giu nguyen
    try {
        $typed = 'HOP DONG', '1. BEN A', '2. BEN B', 'Điều 1. Pham vi', 'Doan dan', '1. Khoan mot', 'a) diem', 'b) diem', '2. Khoan hai', 'a) x', 'b) x', 'c) x', 'd) x', 'đ) x', 'e) x', 'g) x', 'Điều 2. Khac', '1. Khoan', 'PHỤ LỤC I', '1. Muc phu luc', 'a) y'
        $exp = '', '', '', 'Điều 1.', '', '1.', 'a)', 'b)', '2.', 'a)', 'b)', 'c)', 'd)', 'đ)', 'e)', 'g)', 'Điều 2.', '1.', '', '', ''
        foreach ($p in 'HopDong', 'QuyDinh') {
            $d = New-TestDoc $w $typed; $d.UndoClear()
            $n = [int](Invoke-Macro $w 'modApi.ConvertTypedParas' @([string]$d.Name, 0, 0, $p))
            Check "KB-A4 pham-vi-dieu-$p" $exp (Get-ListStrings $d)
            Check "KB-A4 giu-chu-$p" @('1. BEN A', '1. Muc phu luc', 'a) y', 'Khoan mot') @((Get-Texts $d)[1, 19, 20, 5])
            $n2 = [int](Invoke-Macro $w 'modApi.ConvertTypedParas' @([string]$d.Name, 0, 0, $p))
            Add-Res "KB-A4 idempotent-$p" ($n -eq 14 -and $n2 -eq 0) "n=$n n2=$n2"
            [void]$d.Undo(1)
            Check "KB-A4 undo-$p" $typed (Get-Texts $d)
            $d.Close(0)
        }
        # phu luc nhan ra bang de muc (Heading 1) khi Dieu la Heading 2, khong can chu "PHU LUC"
        $d = New-TestDoc $w @('Điều 1. A', '1. K', 'Bieu mau', '1. M')
        $d.Paragraphs.Item(1).Style = -3; $d.Paragraphs.Item(3).Style = -2
        [void](Invoke-Macro $w 'modApi.ConvertTypedParas' @([string]$d.Name, 0, 0, 'HopDong'))
        Check 'KB-A4 het-pham-vi-de-muc' @('Điều 1.', '1.', '', '') (Get-ListStrings $d)
        $d.Close(0)
        # chi chon mot doan nam trong Dieu
        $d = New-TestDoc $w @('Điều 1. A', '1. K', '2. K')
        $pv = [string](Invoke-Macro $w 'modApi.PreviewTypedParas' @([string]$d.Name, 2, 2, 'HopDong'))
        [void](Invoke-Macro $w 'modApi.ConvertTypedParas' @([string]$d.Name, 2, 2, 'HopDong'))
        Check 'KB-A4 vung-chon' @('1|2|1. ', 'Điều 1. A', 'K', '2. K') (@($pv.Trim("`n")) + (Get-Texts $d))
        $d.Close(0)
    } catch { Add-Res 'KB-A4 pham-vi' $false $_.Exception.Message }

    # --- KB-A10 chon nhanh kieu Khoan 1. / 1.1 (tren ban sao config)
    $cfgOrig = [string](Join-Path $workDir 'config'); $cfg3 = [string](Join-Path $workDir 'config-khoan')
    try {
        Copy-Item $cfgOrig $cfg3 -Recurse
        [void](Invoke-Macro $w 'modConfig.SetConfigDir' @($cfg3))
        $d = New-Leveled @(1, 2, 2, 3) 'HopDong'
        $ch = [string](Invoke-Macro $w 'modApi.KhoanChoices' @('HopDong'))
        Add-Res 'KB-A10 danh-sach' ($ch -eq '0;1.;1.1') $ch
        $d.UndoClear()
        [void](Invoke-Macro $w 'modApi.SetKhoanChoice' @([string]$d.Name, 'HopDong', 1))
        Check 'KB-A10 sang-1.1' @('Điều 1.', '1.1', '1.2', 'a)') (Get-ListStrings $d)
        Add-Res 'KB-A10 da-luu' (([string](Invoke-Macro $w 'modApi.KhoanChoices' @('HopDong'))) -eq '1;1.;1.1')
        [void](Invoke-Macro $w 'modApi.SetKhoanChoice' @([string]$d.Name, 'HopDong', 0))
        Check 'KB-A10 ve-1.' @('Điều 1.', '1.', '2.', 'a)') (Get-ListStrings $d)
        $d.Close(0)
        # van ban danh so bang ban cu (numstyle=lowerletter): lenh ke tiep nang len thu tu co "đ", tiet khong doi
        $hd = [string](Join-Path $cfg3 'profiles\HopDong.ini'); $ini = [IO.File]::ReadAllText($hd)
        [IO.File]::WriteAllText($hd, $ini.Replace('vietletter', 'lowerletter'), (New-Object Text.UTF8Encoding $false))
        $d = New-Leveled @(1, 2, 3, 4, 3, 3, 3, 3, 4, 4, 3) 'HopDong'
        $old = Get-ListStrings $d
        [IO.File]::WriteAllText($hd, $ini, (New-Object Text.UTF8Encoding $false))
        [void](Invoke-Macro $w 'modApi.FixPointsDoc' @([string]$d.Name, 'HopDong'))
        Check 'KB-A9 nang-cap-ban-cu' @('e)', 'a)', '(i)', 'b)', 'c)', 'd)', 'đ)', '(i)', '(ii)', 'e)') (@($old[7]) + (Get-ListStrings $d)[2..10])
        $d.Close(0)
        # van ban chua dung ho so nay: chi luu lua chon, khong dung toi van ban
        $d = New-TestDoc $w @('Van ban la'); $c0 = $d.ListTemplates.Count
        [void](Invoke-Macro $w 'modApi.SetKhoanChoice' @([string]$d.Name, 'HopDong', 1))
        Add-Res 'KB-A10 khong-dung-van-ban-khac' ($d.ListTemplates.Count -eq $c0 -and $d.Paragraphs.Item(1).Style.NameLocal -eq 'Normal')
        $d.Close(0)
    } catch { Add-Res 'KB-A10' $false $_.Exception.Message }
    finally { try { [void](Invoke-Macro $w 'modConfig.SetConfigDir' @($cfgOrig)) } catch {} }
    return $res
}
