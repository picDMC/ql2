# Rollback nhanh tet2 hoac main ve tag. Dat file nay ben trong folder repo (ten bat ky).
# Vi du:  .\rollback2.ps1                 (hoi chon nhanh)
#         .\rollback2.ps1 -Branch main    (main: Enter = tag sao luu gan nhat khac ban hien tai)
# Chi dung ky tu ASCII de tranh loi ma hoa khi mo bang PowerShell.
# Co che an toan: gap BAT KY loi nao -> dung ngay, bao loi len man hinh, khong lam tiep.
param([ValidateSet("tet2", "main", "")][string]$Branch = "")
$ErrorActionPreference = "Stop"
$Repo   = $null          # tu nhan folder repo
$Ok     = $false
$Step   = "Khoi dong"    # buoc dang chay (de bao loi o dau)
$BackupName   = $null
$BackupPushed = $false   # da tao nhanh backup tren GitHub chua
$ForcePushed  = $false   # da ghi de nhanh tren GitHub chua
$curRemote    = $null    # commit cua nhanh truoc khi rollback
$target       = $null    # commit cua tag duoc chon
$SelfPath     = $PSCommandPath
$SelfBytes    = $null    # giu ban sao script, phong khi reset ve commit cu chua co file nay
if ($SelfPath) { $SelfBytes = [IO.File]::ReadAllBytes($SelfPath) }
$MainTag      = '(^|[-_/.])main([-_/.]|$)'

function Set-Step($t) { $script:Step = $t; Write-Host "[..] $t" -ForegroundColor DarkGray }

function Show-Failure($msg, $trace) {
    Write-Host ""
    Write-Host "################ PHAT HIEN LOI - DA DUNG NGAY ################" -ForegroundColor Red
    Write-Host "Buoc : $script:Step" -ForegroundColor Red
    Write-Host "Loi  : $msg" -ForegroundColor Red
    if ($trace) { Write-Host $trace -ForegroundColor DarkGray }
    Write-Host ""
    if ($script:ForcePushed) {
        Write-Host "CANH BAO: nhanh $Branch tren GitHub DA bi ghi de truoc khi loi xay ra." -ForegroundColor Yellow
        if ($script:BackupName) {
            Write-Host "Hoan tac: git reset --hard $script:BackupName ; git push --force origin $Branch" -ForegroundColor Yellow
        }
    }
    elseif ($script:BackupPushed) {
        Write-Host "Nhanh $Branch tren GitHub CHUA bi thay doi. Chi co nhanh sao luu $script:BackupName da duoc tao (co the xoa)." -ForegroundColor Yellow
    }
    else {
        Write-Host "Chua co thay doi nao duoc ghi len GitHub. Du an an toan." -ForegroundColor Green
    }
    Write-Host "=== THAT BAI ===" -ForegroundColor Red
}

# Chay git, bat stdout+stderr, loi (ma != 0) -> throw kem noi dung loi cua git.
function Invoke-Git {
    $a = $args
    $old = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $raw  = & git @a 2>&1
        $code = $LASTEXITCODE
    } finally { $ErrorActionPreference = $old }
    $lines = @($raw | ForEach-Object { "$_" })
    if ($code -ne 0) {
        throw ("git $($a -join ' ') loi (ma $code)" + $(if ($lines.Count) { ":`n" + ($lines -join "`n") } else { "" }))
    }
    return $lines
}

function Restore-Self {
    if ($script:SelfPath -and $script:SelfBytes -and -not (Test-Path -LiteralPath $script:SelfPath)) {
        [IO.File]::WriteAllBytes($script:SelfPath, $script:SelfBytes)
    }
}

# Loi sau khi da push: tu dua nhanh tren GitHub ve dung commit truoc khi rollback.
function Restore-Branch {
    try {
        Write-Host "[..] Gap loi sau khi push, dang tu khoi phuc $script:Branch" -ForegroundColor Yellow
        $line = @(Invoke-Git ls-remote origin "refs/heads/$script:Branch")
        if ($line.Count -eq 0) { throw "Khong doc duoc nhanh $script:Branch tren GitHub." }
        $now = ($line[0] -split '\s+')[0]
        if ($now -eq $script:target) {
            Invoke-Git push "--force-with-lease=$($script:Branch):$($script:target)" origin "$($script:curRemote):refs/heads/$script:Branch" | Out-Null
        }
        elseif ($now -ne $script:curRemote) {
            throw "Nhanh $script:Branch da bi nguoi khac thay doi ($now), khong tu ghi de."
        }
        $script:ForcePushed = $false
        Write-Host "DA KHOI PHUC: $script:Branch tren GitHub van la ban truoc khi rollback." -ForegroundColor Green
        Invoke-Git reset --hard $script:curRemote | Out-Null
        Restore-Self
    }
    catch {
        Write-Host "Khoi phuc tu dong khong hoan tat: $($_.Exception.Message)" -ForegroundColor Red
    }
}

# Neu co loi ngoai try thi van bao loi, khong tu tat cua so
trap {
    Show-Failure $_.Exception.Message $_.ScriptStackTrace
    Read-Host "Nhan Enter de dong cua so"
    exit 1
}

try {
    # ---------- 1. Kiem tra moi truong ----------
    Set-Step "Kiem tra Git"
    if (-not (Get-Command git -ErrorAction SilentlyContinue)) { throw "Chua cai Git (hoac git khong co trong PATH)." }

    Set-Step "Xac dinh folder repo"
    $here = $PSScriptRoot
    if ([string]::IsNullOrEmpty($here)) { $here = Split-Path -Parent $MyInvocation.MyCommand.Path }
    if ([string]::IsNullOrEmpty($here)) { $here = (Get-Location).Path }
    $top = @(Invoke-Git -C $here rev-parse --show-toplevel)
    if ($top.Count -eq 0 -or [string]::IsNullOrWhiteSpace($top[0])) { throw "Script phai nam ben trong folder repo Git: $here" }
    $Repo = $top[0].Trim()
    Set-Location -LiteralPath $Repo
    Write-Host "Repo: $Repo" -ForegroundColor Cyan

    Set-Step "Kiem tra remote origin"
    $remotes = @(Invoke-Git remote)
    if ($remotes -notcontains "origin") { throw "Repo khong co remote 'origin'." }

    Set-Step "Kiem tra trang thai git dang do dang (merge/rebase/lock)"
    foreach ($n in @("MERGE_HEAD", "CHERRY_PICK_HEAD", "REVERT_HEAD", "rebase-merge", "rebase-apply", "index.lock")) {
        $p = (@(Invoke-Git rev-parse --git-path $n))[0].Trim()
        if (Test-Path -LiteralPath $p) { throw "Repo dang o trang thai do dang ($n). Hay hoan tat/huy thao tac do (hoac dong chuong trinh git khac) roi chay lai." }
    }

    Set-Step "Chon nhanh can rollback"
    while (-not $Branch) {
        $b = (Read-Host "Rollback nhanh nao? [1] tet2  [2] main  (de trong = tet2)").Trim()
        if ($b -eq "" -or $b -eq "1") { $Branch = "tet2" }
        elseif ($b -eq "2") { $Branch = "main" }
        else { Write-Host "So khong hop le." -ForegroundColor Yellow }
    }
    $isMain = ($Branch -eq "main")

    Set-Step "Kiem tra thay doi chua commit"
    # Bo qua chinh file script nay neu no chua duoc git theo doi
    $selfName = if ($SelfPath) { Split-Path -Leaf $SelfPath } else { "" }
    $dirty = @(Invoke-Git status --porcelain | Where-Object { -not ($selfName -and $_.StartsWith("??") -and $_.TrimEnd('"').EndsWith($selfName)) })
    if ($dirty.Count -gt 0) { throw ("Repo co thay doi chua commit (reset se lam mat), hay xu ly truoc:`n" + ($dirty -join "`n")) }

    # ---------- 2. Dong bo du lieu tu GitHub ----------
    Set-Step "Tai du lieu tu GitHub (fetch)"
    Invoke-Git fetch origin --tags --prune --force | Out-Null

    Set-Step "Kiem tra nhanh origin/$Branch"
    try { $curRemote = (@(Invoke-Git rev-parse --verify "origin/$Branch^{commit}"))[0].Trim() }
    catch { throw "Khong thay nhanh origin/$Branch tren GitHub.`n$($_.Exception.Message)" }
    if (-not $curRemote) { throw "Khong doc duoc commit cua origin/$Branch." }

    # ---------- 3. Danh sach tag ----------
    Set-Step "Doc danh sach tag"
    $all = @(Invoke-Git for-each-ref --sort=-creatordate "--format=%(refname:short)|%(creatordate:iso8601)|%(subject)" refs/tags)
    # main: chi lay tag co chu "main" (vd backup-main-...); tet2: bo cac tag do de tranh chon nham
    $rows = @($all | Where-Object { (($_ -split '\|', 3)[0] -match $MainTag) -eq $isMain })
    $hidden = $all.Count - $rows.Count
    if ($rows.Count -eq 0) { throw "Khong co tag nao cua $Branch. Tao tag: git tag ten-tag ; git push origin ten-tag (tag cua main phai co chu 'main')" }

    Set-Step "Doc thong tin tung tag"
    $items = @()
    foreach ($row in $rows) {
        $p = $row -split '\|', 3
        $full = ""
        try { $full = (@(Invoke-Git rev-parse "$($p[0])^{commit}"))[0].Trim() }
        catch { throw "Tag '$($p[0])' khong tro toi commit hop le.`n$($_.Exception.Message)" }
        $when = $p[1]; if ($when.Length -gt 16) { $when = $when.Substring(0, 16) }
        $subj = ""; if ($p.Count -ge 3) { $subj = $p[2] }
        # tag tu dong cua main co chu thich giong nhau -> hien tieu de commit de de phan biet
        if ($isMain) { $subj = "$(@(Invoke-Git log -1 --format=%s $full)[0])" }
        $items += [pscustomobject]@{ Name = $p[0]; Full = $full; When = $when; Subj = $subj; IsCur = ($full -eq $curRemote) }
    }

    # main duoc tag 4 lan/ngay: moi commit chi giu tag moi nhat
    if ($isMain) {
        $seen = @{}
        $items = @($items | Where-Object { if ($seen.ContainsKey($_.Full)) { $false } else { $seen[$_.Full] = $true; $true } })
    }

    # Chi hien: tag hien tai (moi nhat) + 5 tag ngay sau no
    $curIdx = -1
    for ($i = 0; $i -lt $items.Count; $i++) { if ($items[$i].IsCur) { $curIdx = $i; break } }
    $show = @(); $hiddenCur = 0
    if ($curIdx -ge 0) {
        $show += $items[$curIdx]
        $hiddenCur = @($items | Where-Object { $_.IsCur }).Count - 1
        if ($curIdx + 1 -lt $items.Count) {
            $show += @($items[($curIdx + 1)..($items.Count - 1)] | Where-Object { -not $_.IsCur } | Select-Object -First 5)
        }
    } else {
        $show = @($items | Select-Object -First 5)
    }

    $tags = @()
    Write-Host ""
    Write-Host "Chon tag de dua $Branch quay ve:" -ForegroundColor Cyan
    if ($hidden -gt 0) { Write-Host "(Da an $hidden tag cua nhanh khac)" -ForegroundColor DarkGray }
    if ($hiddenCur -gt 0) { Write-Host "(Da gop them $hiddenCur tag khac cung commit hien tai)" -ForegroundColor DarkGray }
    if ($curIdx -lt 0) { Write-Host "(Khong co tag nao trung ban hien tai - hien 5 tag moi nhat)" -ForegroundColor Yellow }
    for ($i = 0; $i -lt $show.Count; $i++) {
        $t = $show[$i]
        $tags += $t.Name
        $cur = ""
        if ($t.IsCur) { $cur = "  <-- dang la ban hien tai" }
        Write-Host ("  [{0}] {1}  ({2}, {3}) {4}{5}" -f ($i + 1), $t.Name, $t.Full.Substring(0, 7), $t.When, $t.Subj, $cur)
    }
    Write-Host ""

    $Step = "Chon tag"
    $pick = $null
    $Ok = $null
    # main: mac dinh la tag gan nhat co commit KHAC ban hien tai
    $def = $null
    if ($isMain) { $def = @($show | Where-Object { -not $_.IsCur } | ForEach-Object { $_.Name })[0] }
    $prompt = "Nhap so roi Enter (de trong = huy)"
    if ($def) { $prompt = "Nhap so roi Enter (de trong = $def, q = huy)" }
    while ($true) {
        $in = Read-Host $prompt
        if ($def -and [string]::IsNullOrWhiteSpace($in)) { $pick = $def; break }
        if ([string]::IsNullOrWhiteSpace($in) -or $in.Trim() -eq "q") { Write-Host "Da huy, khong thay doi gi."; break }
        $n = 0
        if ([int]::TryParse($in.Trim(), [ref]$n) -and $n -ge 1 -and $n -le $tags.Count) { $pick = $tags[$n - 1]; break }
        Write-Host "So khong hop le." -ForegroundColor Yellow
    }

    if ($pick) {
        Set-Step "Xac dinh commit cua tag $pick"
        $target = (@(Invoke-Git rev-parse "$pick^{commit}"))[0].Trim()
        if (-not $target) { throw "Khong doc duoc commit cua tag $pick." }
        if ($target -eq $curRemote) {
            Write-Host "Tag '$pick' trung voi ban hien tai cua $Branch - khong co gi de rollback." -ForegroundColor Yellow
            $Ok = $null
        }
        elseif ($isMain -and $(
            Set-Step "Xac nhan rollback main"
            if (-not (@(Invoke-Git ls-tree --name-only $target .github/workflows/backup-tag.yml))) {
                Write-Host "CANH BAO: ban '$pick' chua co backup-tag.yml -> rollback xong, tu dong sao luu tag se NGUNG." -ForegroundColor Yellow
            }
            Write-Host "main se ve '$pick' ($($target.Substring(0,7))) va Render tu deploy ban nay." -ForegroundColor Yellow
            (Read-Host "Go MAIN de xac nhan") -cne "MAIN"
        )) {
            Write-Host "Da huy, khong thay doi gi."
        }
        else {
            # ---------- 4. Sao luu ----------
            Set-Step "Sao luu ban hien tai len GitHub"
            $BackupName = "backup-$Branch-" + (Get-Date -Format "yyyyMMdd-HHmmss")
            Invoke-Git branch $BackupName $curRemote | Out-Null
            Invoke-Git push origin $BackupName | Out-Null
            $BackupPushed = $true

            Set-Step "Xac minh nhanh sao luu tren GitHub"
            $chk = @(Invoke-Git ls-remote origin "refs/heads/$BackupName")
            if ($chk.Count -eq 0 -or ($chk[0] -split '\s+')[0] -ne $curRemote) { throw "Nhanh sao luu $BackupName tren GitHub khong khop. DUNG de tranh mat du lieu." }
            Write-Host "Da sao luu ban hien tai: nhanh $BackupName" -ForegroundColor Green

            # ---------- 5. Reset va push ----------
            Set-Step "Kiem tra commit chua push tren may"
            if (@(Invoke-Git branch --list $Branch).Count -gt 0) {
                $ahead = [int](@(Invoke-Git rev-list --count "origin/$Branch..refs/heads/$Branch")[0])
                if ($ahead -gt 0) { throw "Nhanh $Branch tren may co $ahead commit chua push (se bi mat). Hay push hoac sao luu truoc." }
            }

            Set-Step "Checkout $Branch"
            Invoke-Git checkout -B $Branch $curRemote | Out-Null

            Set-Step "Reset $Branch ve tag $pick"
            Invoke-Git reset --hard $target | Out-Null
            Restore-Self

            Set-Step "Push len GitHub (force-with-lease)"
            $ForcePushed = $true   # tu day nhanh tren GitHub co the da bi doi
            Invoke-Git push "--force-with-lease=${Branch}:${curRemote}" origin $Branch | Out-Null

            # ---------- 6. Xac minh ----------
            Set-Step "Xac minh ket qua"
            Invoke-Git fetch origin $Branch | Out-Null
            $l = (@(Invoke-Git rev-parse HEAD))[0].Trim()
            $r = (@(Invoke-Git rev-parse "origin/$Branch"))[0].Trim()
            if ($l -ne $target -or $r -ne $target) { throw "Ket qua khong khop tag $pick (local $l, remote $r)." }

            Write-Host ""
            Write-Host "$Branch da ve tag '$pick' ($($target.Substring(0,7)))." -ForegroundColor Green
            Write-Host "Hoan tac (neu can): git reset --hard $BackupName ; git push --force-with-lease origin $Branch"
            if ($isMain) { Write-Host "Kiem tra tien trinh deploy trong Render > Events." }
            else { Write-Host "Neu package.json khac ban cu, chay lai npm install trong folder repo." }
            $Ok = $true
        }
    }
}
catch {
    $Ok = $false
    $msg = $_.Exception.Message
    if ($ForcePushed) { Restore-Branch }
    Show-Failure $msg $null
}

Write-Host ""
if ($Ok -eq $true) { Write-Host "=== THANH CONG ===" -ForegroundColor Green }
Write-Host ""
Read-Host "Nhan Enter de dong cua so"
if ($Ok -eq $false) { exit 1 }
