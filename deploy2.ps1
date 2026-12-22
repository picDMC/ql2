# Dùng:  .\deploy2.ps1 -Zip "C:\Users\ban\Downloads\qlcl.zip"
#        .\deploy2.ps1 -Zip "...\qlcl.zip" -Mirror   (đồng bộ HẲN theo zip: file không có trong zip sẽ bị xóa khỏi repo)
#        .\deploy2.ps1                                (không zip: chỉ commit/push phần dở dang)
# Đặt file này ở thư mục gốc của repo ql2 đã clone. Push lên nhánh main => Render tự build và deploy.
param(
    [string]$Zip,                      # tùy chọn: bỏ trống = chỉ tiếp tục commit/push phần dở dang
    [string]$Repo,
    [string]$Branch = "main",
    [switch]$Mirror                    # xóa khỏi repo những file không còn trong zip (dọn code Node cũ)
)
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

if (-not $Repo) {
    $Repo = $PSScriptRoot
    if (-not $Repo) { $Repo = Split-Path -Parent $MyInvocation.MyCommand.Path }
}
$SelfPath = $PSCommandPath
if (-not $SelfPath) { $SelfPath = $MyInvocation.MyCommand.Path }

# git add -A nhưng bỏ qua chính deploy2.ps1
$AddAll = @('add', '-A', '--', '.', ':(exclude)deploy2.ps1')

function Invoke-Git {
    & git.exe @args
    if ($LASTEXITCODE -ne 0) { throw "Lệnh 'git $($args -join ' ')' thất bại (mã $LASTEXITCODE)" }
}

function Invoke-Commit {
    # Ghi tên commit ra file UTF-8 (không BOM) rồi commit bằng -F: giữ đúng tiếng Việt, dấu nháy, ký tự đặc biệt
    param([string]$Message)
    $f = Join-Path $env:TEMP ("commitmsg_" + [guid]::NewGuid() + ".txt")
    [IO.File]::WriteAllText($f, $Message, (New-Object System.Text.UTF8Encoding $false))
    try { Invoke-Git commit -F $f }
    finally { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
}

function Reset-Clean {
    # Đưa repo về trạng thái sạch nhưng giữ nguyên deploy2.ps1
    $bytes = $null
    if ($SelfPath -and (Test-Path -LiteralPath $SelfPath)) { $bytes = [IO.File]::ReadAllBytes($SelfPath) }
    Invoke-Git reset --hard HEAD
    git clean -fd -e deploy2.ps1 | Out-Null
    if ($bytes) { [IO.File]::WriteAllBytes($SelfPath, $bytes) }
}

function Show-Changes {
    # In bảng các file thay đổi (đã stage), trả về chuỗi tóm tắt
    $st = @{}
    foreach ($l in @(git -c core.quotepath=false diff --cached --name-status --no-renames)) {
        $p = $l -split "`t", 2
        $st[$p[1]] = $p[0]
    }

    Write-Host ("{0,-4} {1,-5} {2,9} {3,9}  {4}" -f "STT", "LOẠI", "+THÊM", "-XÓA", "FILE") -ForegroundColor Cyan
    Write-Host ("-" * 72) -ForegroundColor DarkGray

    $n = 0; $sumA = 0; $sumD = 0; $cNew = 0; $cMod = 0; $cDel = 0
    $names = @()
    foreach ($l in @(git -c core.quotepath=false diff --cached --numstat --no-renames)) {
        $p = $l -split "`t", 3
        $file = $p[2]
        $n++
        $names += Split-Path $file -Leaf
        switch ($st[$file]) {
            'A'     { $label = 'MỚI'; $color = 'Green';  $cNew++ }
            'D'     { $label = 'XÓA'; $color = 'Red';    $cDel++ }
            default { $label = 'SỬA'; $color = 'Yellow'; $cMod++ }
        }
        if ($p[0] -eq '-') {
            $a = 'nhị phân'; $d = ''
        } else {
            $a = "+$($p[0])"; $d = "-$($p[1])"
            $sumA += [int]$p[0]; $sumD += [int]$p[1]
        }
        Write-Host ("{0,-4} {1,-5} {2,9} {3,9}  {4}" -f $n, $label, $a, $d, $file) -ForegroundColor $color
    }

    Write-Host ("-" * 72) -ForegroundColor DarkGray
    $summary = "$n file (mới $cNew, sửa $cMod, xóa $cDel), +$sumA/-$sumD dòng"
    Write-Host "TỔNG: $summary" -ForegroundColor Cyan
    $script:ChangedNames = $names
    $script:DelCount = $cDel
    return $summary
}

function Read-CommitMessage {
    $msg = (Read-Host "Nhập tên commit (Enter = mặc định)").Trim()
    if (-not $msg) {
        $list = @($script:ChangedNames | Select-Object -First 5)
        $more = @($script:ChangedNames).Count - $list.Count
        $txt  = $list -join ', '
        if ($more -gt 0) { $txt += ", ... +$more file" }
        $msg = "update $(Get-Date -Format 'yyyy-MM-dd_HHmm') ($txt)"
    }
    return $msg
}

$Tmp      = $null
$marker   = $null
$copied   = $false   # đã chép file từ zip nhưng chưa commit
$unpushed = $false   # có commit chưa push

try {
    # ---- 1. Kiểm tra môi trường ----
    if (-not (Get-Command git.exe -ErrorAction SilentlyContinue)) { throw "Máy chưa cài Git." }
    if ($Zip) {
        if (-not (Test-Path -LiteralPath $Zip -PathType Leaf)) { throw "Không tìm thấy file zip: $Zip" }
        $Zip = (Resolve-Path -LiteralPath $Zip).Path
        if ([IO.Path]::GetExtension($Zip) -ne ".zip") { throw "File không phải .zip: $Zip" }
    }
    $gitDir = Join-Path $Repo ".git"
    if (-not (Test-Path -LiteralPath $gitDir)) { throw "Không phải git repo: $Repo" }
    Set-Location -LiteralPath $Repo
    $marker = Join-Path $gitDir "deploy2.inprogress"

    # dọn thư mục tạm cũ do lần chạy bị ngắt để lại
    Get-ChildItem -LiteralPath $env:TEMP -Directory -Filter "deploy_*" -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-1) } |
        Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

    # ---- 2. Phát hiện trạng thái dở dang do tắt máy/mất điện ----
    $lock = Join-Path $gitDir "index.lock"
    if (Test-Path -LiteralPath $lock) {
        if (Get-Process git -ErrorAction SilentlyContinue) { throw "Đang có tiến trình git khác chạy. Hãy đợi hoặc đóng nó rồi chạy lại." }
        Remove-Item -LiteralPath $lock -Force
        Write-Host "Đã xóa file khóa index.lock còn sót lại do lần chạy trước bị ngắt." -ForegroundColor Yellow
    }
    foreach ($f in 'MERGE_HEAD', 'CHERRY_PICK_HEAD', 'REVERT_HEAD', 'rebase-merge', 'rebase-apply') {
        if (Test-Path -LiteralPath (Join-Path $gitDir $f)) {
            throw "Git đang ở giữa một thao tác dở ($f). Chạy 'git status' để xem; hủy bằng 'git rebase --abort' hoặc 'git merge --abort' rồi chạy lại."
        }
    }

    $cur   = (git symbolic-ref --short HEAD | Select-Object -First 1).Trim()
    git rev-parse --verify -q HEAD | Out-Null
    $hasHead = ($LASTEXITCODE -eq 0)   # false = repo mới, chưa có commit nào
    $dirty = @(git -c core.quotepath=false status --porcelain | Where-Object { $_ -notmatch 'deploy2\.ps1"?\s*$' })

    if ($dirty.Count -gt 0) {
        if ($hasHead -and $cur -ne $Branch) { throw "Đang ở nhánh '$cur' nhưng có thay đổi chưa commit. Hãy xử lý thủ công rồi chạy lại." }
        Invoke-Git @AddAll

        $interrupted = Test-Path -LiteralPath $marker
        Write-Host ""
        Write-Host "PHÁT HIỆN THAY ĐỔI DỞ DANG (có thể do lần chạy trước bị ngắt đột ngột):" -ForegroundColor Yellow
        $null = Show-Changes
        Write-Host ""
        if ($interrupted) {
            Write-Host "Lần chạy trước bị ngắt khi đang chép/commit, file có thể chưa đầy đủ." -ForegroundColor Red
            Write-Host "Khuyến nghị: chọn [2] để hủy phần dở, rồi chạy lại cùng file zip." -ForegroundColor Red
            $def = '2'
        } else {
            $def = '1'
        }
        Write-Host "  [1] Commit các thay đổi này rồi tiếp tục"
        Write-Host "  [2] Hủy bỏ các thay đổi này (về trạng thái sạch)"
        Write-Host "  [3] Thoát để tự xử lý"
        $choice = (Read-Host "Chọn 1/2/3 (Enter = $def)").Trim()
        if (-not $choice) { $choice = $def }

        switch ($choice) {
            '1' {
                $msg = Read-CommitMessage
                Invoke-Commit $msg
                $unpushed = $true
                Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue
                Write-Host "Đã commit phần dở dang: $msg" -ForegroundColor Green
            }
            '2' {
                $ok = (Read-Host "Gõ XOA để xác nhận hủy các thay đổi trên").Trim()
                if ($ok -ne 'XOA') { git reset -q; throw "Đã hủy thao tác theo yêu cầu, chưa thay đổi gì." }
                Reset-Clean
                Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue
                Write-Host "Đã đưa repo về trạng thái sạch." -ForegroundColor Green
            }
            default {
                git reset -q
                Write-Host "Đã thoát, chưa thay đổi gì." -ForegroundColor Yellow
                return
            }
        }
    }
    elseif (Test-Path -LiteralPath $marker) {
        Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue
    }

    # ---- 3. Đồng bộ với GitHub ----
    Invoke-Git fetch origin
    git ls-remote --exit-code --heads origin $Branch | Out-Null
    $remoteHas = ($LASTEXITCODE -eq 0)
    if ($cur -ne $Branch) {
        if ($remoteHas) { Invoke-Git checkout $Branch } else { Invoke-Git checkout -B $Branch }
    }

    if ($remoteHas) {
        & git.exe pull --rebase --autostash origin $Branch
        if ($LASTEXITCODE -ne 0) {
            & git.exe rebase --abort | Out-Null
            throw "Không đồng bộ được với GitHub (xung đột hoặc lỗi mạng). Đã hủy rebase, hãy xử lý thủ công."
        }
    } else {
        Write-Host "Nhánh '$Branch' chưa có trên GitHub: lần push này sẽ tạo nhánh." -ForegroundColor Yellow
    }

    # ---- 4. Áp dụng file zip (nếu có) ----
    if ($Zip) {
        $Tmp = Join-Path $env:TEMP ("deploy_" + [guid]::NewGuid())
        Expand-Archive -LiteralPath $Zip -DestinationPath $Tmp
        $items = @(Get-ChildItem -LiteralPath $Tmp -Force)
        if ($items.Count -eq 0) { throw "File zip rỗng." }
        $src = $Tmp
        if ($items.Count -eq 1 -and $items[0].PSIsContainer) { $src = $items[0].FullName }

        Set-Content -LiteralPath $marker -Value (Get-Date -Format 'o')   # đánh dấu đang chép
        $copied = $true
        $mode = '/E'
        if ($Mirror) { $mode = '/MIR' }
        robocopy $src $Repo $mode /XD .git node_modules .venv venv __pycache__ /XF .env config.js deploy2.ps1 /NFL /NDL /NJH /NJS | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "robocopy lỗi (mã $LASTEXITCODE)" }

        Invoke-Git @AddAll
        git diff --cached --quiet
        if ($LASTEXITCODE -eq 0) {
            Write-Host "File zip không có thay đổi so với repo." -ForegroundColor Green
            $copied = $false
            Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue
        }
        elseif ($LASTEXITCODE -gt 1) {
            throw "git diff lỗi (mã $LASTEXITCODE)"
        }
        else {
            Write-Host ""
            Write-Host "CÁC FILE SẼ ĐƯỢC COMMIT:" -ForegroundColor Cyan
            $null = Show-Changes
            Write-Host ""
            if ($Mirror -and $script:DelCount -gt 0) {
                $ok = (Read-Host "Sẽ XÓA $($script:DelCount) file không có trong zip. Gõ OK để tiếp tục").Trim()
                if ($ok -ne 'OK') { throw "Đã hủy theo yêu cầu, không xóa gì (các thay đổi vừa chép được hoàn tác)." }
            }
            $msg = Read-CommitMessage
            Invoke-Commit $msg
            $copied   = $false
            $unpushed = $true
            Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue
        }
    }

    # ---- 5. Push mọi commit chưa đẩy lên ----
    $ahead = 0
    git rev-parse --verify -q HEAD | Out-Null
    if ($LASTEXITCODE -eq 0) {
        if ($remoteHas) { $ahead = [int](git rev-list --count "origin/$Branch..HEAD" | Select-Object -First 1) }
        else { $ahead = [int](git rev-list --count HEAD | Select-Object -First 1) }
    }
    if ($ahead -gt 0) {
        Write-Host ""
        Write-Host "Có $ahead commit chưa push:" -ForegroundColor Cyan
        if ($remoteHas) { git log --oneline "origin/$Branch..HEAD" } else { git log --oneline -n 10 }
        if ($remoteHas) { Invoke-Git push origin $Branch } else { Invoke-Git push -u origin $Branch }
        $unpushed = $false
        Write-Host ""
        Write-Host "Đã push lên GitHub -> $Branch. Render sẽ tự build và deploy (xem tiến trình trong Render > Events)." -ForegroundColor Green
    }
    elseif (-not $Zip) {
        Write-Host "Không có thay đổi dở dang và chưa chỉ định file zip, không có gì để làm." -ForegroundColor Yellow
    }
    else {
        Write-Host "Không có gì mới để push." -ForegroundColor Green
    }
}
catch {
    Write-Host ""
    Write-Host "LỖI - ĐÃ DỪNG: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "(dòng $($_.InvocationInfo.ScriptLineNumber) của deploy2.ps1)" -ForegroundColor DarkGray

    if ($copied) {
        Write-Host "Đang hoàn tác các thay đổi vừa chép..." -ForegroundColor Yellow
        try {
            Reset-Clean
            if ($marker) { Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue }
            Write-Host "Đã hoàn tác, repo về trạng thái sạch." -ForegroundColor Yellow
        } catch {
            Write-Host "Không hoàn tác được tự động, hãy kiểm tra bằng: git status" -ForegroundColor Red
        }
    }
    elseif ($unpushed) {
        Write-Host "Có commit đã tạo trên máy nhưng CHƯA push. Sửa lỗi rồi chạy lại script (không cần file zip) để push tiếp." -ForegroundColor Yellow
    }
    exit 1
}
finally {
    if ($Tmp) { Remove-Item -LiteralPath $Tmp -Recurse -Force -ErrorAction SilentlyContinue }
}
