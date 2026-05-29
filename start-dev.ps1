$root = $PSScriptRoot

$services = @(
    @{ title = "Eureka";       dir = "eureka-server";       cmd = "mvn spring-boot:run" },
    @{ title = "API Gateway";  dir = "api-gateway";         cmd = "mvn spring-boot:run" },
    @{ title = "Auth";         dir = "auth-service";        cmd = "mvn spring-boot:run" },
    @{ title = "Merchant";     dir = "merchant-service";    cmd = "mvn spring-boot:run" },
    @{ title = "Terminal";     dir = "terminal-service";    cmd = "mvn spring-boot:run" },
    @{ title = "Transaction";  dir = "transaction-service"; cmd = "mvn spring-boot:run" },
    @{ title = "Risk";         dir = "risk-service";        cmd = "mvn spring-boot:run" },
    @{ title = "Settlement";   dir = "settlement-service";  cmd = "mvn spring-boot:run" },
    @{ title = "Ops";          dir = "ops-service";         cmd = "mvn spring-boot:run" },
    @{ title = "Frontend";     dir = "frontend";            cmd = "npm run dev" }
)

$tempDir = Join-Path $env:TEMP "ax-dev-tabs"
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

$wtArgs = @()
$first = $true

foreach ($svc in $services) {
    $fullPath = Join-Path $root $svc.dir
    $batPath  = Join-Path $tempDir ($svc.dir + ".bat")

    $cdLine = 'cd /d "{0}"' -f $fullPath
    $batLines = @(
        '@echo off',
        'set "PATH=C:\Program Files\nodejs;%PATH%"',
        $cdLine,
        $svc.cmd
    )
    Set-Content -LiteralPath $batPath -Value $batLines -Encoding ASCII

    $fragment = "--title `"$($svc.title)`" cmd /k `"$batPath`""

    if ($first) {
        $wtArgs += "new-tab $fragment"
        $first = $false
    } else {
        $wtArgs += "; new-tab $fragment"
    }
}

Start-Process "wt" -ArgumentList ($wtArgs -join " ")
