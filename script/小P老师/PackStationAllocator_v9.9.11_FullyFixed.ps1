<# 
.SYNOPSIS 
    包台分配程序 - 前后端一体脚本 (增强日志修复版 v9.9.1) 
.DESCRIPTION 
    PowerShell 作为后端 HTTP 服务器，提供 HTML 前端界面 
    使用 ODBC 连接 AST085 数据库 
.NOTES 
    修复了 v9.9 遗漏 Clear-OldPackingRecords 定义的问题
    记录变量、SQL语句、决策路径到本地 TXT 日志。
#> 

# ====================== 配置参数 ======================
$odbcConnectionString = "DSN=AST085;UID=KAZHA4;PWD=REDACTED;"
$port = 8080
$logBaseDir = $PSScriptRoot # 日志存放根目录

# ====================== 全局变量 ======================
$script:currentScanState = @{
    uname        = $null
    trono        = $null
    shortr08     = $null
    lastScanTime = $null
}

function Reset-CurrentState {
    $script:currentScanState.uname = $null
    $script:currentScanState.trono = $null
    $script:currentScanState.shortr08 = $null
    $script:currentScanState.lastScanTime = $null
    Write-DebugLog "[State] 当前扫描状态已重置"
}

function Get-CurrentState {
    if (-not $script:currentScanState) {
        Reset-CurrentState
    }
    return $script:currentScanState
}


# ====================== 增强日志持久化函数 ======================
function Write-DebugLog {
    param([string]$info)
    $timestamp = Get-Date -Format 'HH:mm:ss.fff'
    $script:currentDebugLog += "$timestamp | $info`r`n"
    # 重要：每条日志都立即输出到控制台，方便调试
    Write-Host "$timestamp | $info" -ForegroundColor Gray
}

function Save-OperationLog {
    param([string]$summary = "SCAN_OPERATION")
    try {
        if (-not (Test-Path $logBaseDir)) { 
            New-Item -ItemType Directory -Path $logBaseDir -Force | Out-Null 
        }
        
        $fileName = (Get-Date).ToString("yyyy-MM-dd") + ".txt"
        $filePath = Join-Path $logBaseDir $fileName

        $logHeader = "================================================================================`r`n"
        $logHeader += "TIME: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | SUMMARY: $summary`r`n"
        $logHeader += "--------------------------------------------------------------------------------`r`n"

        $finalLog = $logHeader + $script:currentDebugLog + "================================================================================`r`n`r`n"
        
        $finalLog | Out-File -FilePath $filePath -Append -Encoding UTF8
        
        Write-Host "📝 日志已保存: $summary" -ForegroundColor Cyan
    } 
    catch {
        Write-Host "⚠️ 日志写入失败: $($_.Exception.Message)" -ForegroundColor Red
    } 
    finally {
        $script:currentDebugLog = ""   # 清空内存日志
    }
}

# ====================== 工具与状态管理函数 ======================

function Get-ScanValueType {
    param([string]$value)
    if ([string]::IsNullOrWhiteSpace($value)) { return 'unknown' }
    $v = $value.Trim()
    $type = 'unknown'
    if ($v -match '^[a-zA-Z]+[a-zA-Z0-9]*$') { $type = 'uname' }
    elseif ($v -match '^\d{3}$') { $type = 'trono' }
    elseif ($v -match '^\d{4,}$') { $type = 'shortr08' }
    Write-DebugLog "[Logic] Get-ScanValueType: '$v' -> $type"
    return $type
}


function Escape-SqlString {
    param([string]$value)
    if ([string]::IsNullOrEmpty($value)) { return "" }
    return $value -replace "'", "''"
}

# ====================== 启动时清理旧记录 (修复点：补全定义) ======================
function Clear-OldPackingRecords {
    $connection = $null
    $sql = @"
        DELETE FROM KAZHA4.TRO_DATA TD 
        WHERE TD.TRO_NO IN ( 
            SELECT TRO_NO FROM ( 
                SELECT TD2.TRO_NO, MIN(NVL(O40.STATO40, 0)) AS min_stato 
                FROM KAZHA4.TRO_DATA TD2 
                LEFT JOIN AST085.ASTRO_VIEW_CNT_O40T2 O40 ON TD2.ECARRNO = O40.ECARRNO 
                GROUP BY TD2.TRO_NO 
                HAVING MIN(NVL(O40.STATO40, 0)) >= 70 
            ) 
        )
"@
    try {
        Write-DebugLog "[Startup] Starting Clear-OldPackingRecords..."
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()
        $deleteCmd = $connection.CreateCommand()
        $deleteCmd.CommandText = $sql
        $rowsDeleted = $deleteCmd.ExecuteNonQuery()
        Write-Host "📊 启动清理完成，删除: $rowsDeleted 条旧记录" -ForegroundColor Green
        Write-DebugLog "[Startup] Clear-OldPackingRecords success. Deleted rows: $rowsDeleted"
    } catch {
        $err = "❌ 启动清理失败: $($_.Exception.Message)"
        Write-Host $err -ForegroundColor Red
        Write-DebugLog "[Startup Error] $err"
    } finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
        Save-OperationLog -summary "SYSTEM_STARTUP_CLEANUP"
    }
}

# ====================== 业务子函数 ======================

function Find-TempAreaRecord {
    param($context, [System.Data.Odbc.OdbcConnection]$connection)
    $safeTrono = Escape-SqlString $context.trono
    $safeShortr08 = Escape-SqlString $context.shortr08
    $tempSql = ""
    if ($context.trono) {
        $tempSql = "SELECT DISTINCT L46ADR, UNAME, TRO_NO, SHORTR08 FROM KAZHA4.TRO_DATA WHERE TRO_NO = '$safeTrono' AND L46ADR = '999'"
    } elseif ($context.shortr08) {
        $tempSql = "SELECT DISTINCT L46ADR, UNAME, TRO_NO, SHORTR08 FROM KAZHA4.TRO_DATA WHERE SHORTR08 = '$safeShortr08' AND L46ADR = '999'"
    }
    if (-not $tempSql) { return @{ isFromTempArea = $false } }

    #Write-DebugLog "[SQL] Find-TempAreaRecord Query: $tempSql"
    $reader = $null
    try {
        $cmd = $connection.CreateCommand()
        $cmd.CommandText = $tempSql
        $reader = $cmd.ExecuteReader()
        if ($reader.Read()) {
            $res = @{
                isFromTempArea = $true
                uname = $reader["UNAME"]
                targetTrono = $reader["TRO_NO"]
                targetShortr08 = $reader["SHORTR08"]
            }
            Write-DebugLog "[Logic] Find-TempAreaRecord: Match found! UNAME=$($res.uname)"
            return $res
        } else {
            Write-DebugLog "[SQL] Find-TempAreaRecord: No match found."
        }
    } finally { if ($reader) { $reader.Close() } }
    return @{ isFromTempArea = $false }
}

function Remove-CompletedPackages {
    param([System.Data.Odbc.OdbcConnection]$connection)
    $sql = @"
        DELETE FROM KAZHA4.TRO_DATA WHERE TRO_NO IN ( 
            SELECT TD.TRO_NO FROM KAZHA4.TRO_DATA TD 
            LEFT JOIN AST085.ASTRO_VIEW_CNT_O40T2 O40 ON TD.ECARRNO = O40.ECARRNO 
            GROUP BY TD.TRO_NO 
            HAVING COUNT(*) = COUNT(CASE WHEN O40.STATO40 IN (70, 85, 90, 0) OR O40.STATO40 IS NULL THEN 1 END) 
            AND COUNT(*) > 0 
        )
"@
    try {
        $cmd = $connection.CreateCommand()
        $cmd.CommandText = $sql
        $deletedRows = $cmd.ExecuteNonQuery()
        Write-DebugLog "[SQL] Remove-CompletedPackages: $deletedRows rows deleted."
    } catch { Write-DebugLog "[Error] Remove-CompletedPackages failed: $($_.Exception.Message)" }
}

function Test-DuplicateRecord {
    param($context, [System.Data.Odbc.OdbcConnection]$connection)
    
    $safeUname = Escape-SqlString $context.uname
    $safeTrono = Escape-SqlString $context.trono
    $safeShortr08 = Escape-SqlString $context.shortr08

    # ====================== 1. 全局车号查重（最高优先级） ======================
    if ($context.trono) {
        $globalSql = "
            SELECT TD.UNAME, TD.L46ADR, L47.PS FROM KAZHA4.TRO_DATA TD LEFT JOIN KAZHA4.PACKSTATION L47 ON TD.L46ADR = L47.L46ADR WHERE TD.TRO_NO = '$safeTrono' AND TD.L46ADR <> '999' AND TD.UNAME <> '$safeUname'"
        
        #Write-DebugLog "[SQL] Test-DuplicateRecord Global Check: $globalSql"
        
        $reader = $null
        try {
            $cmd = $connection.CreateCommand()
            $cmd.CommandText = $globalSql
            $reader = $cmd.ExecuteReader()
            
            if ($reader.Read()) {
                $existingUname = $reader["UNAME"]
                $location = if ($reader["L46ADR"] -eq "999") { "暂存区" } else { $reader["PS"] }
                Write-DebugLog "[Logic] Global duplicate detected: TRO_NO=$($context.trono) use by $existingUname at $location"
                return @{
                    isDuplicate = $true
                    message = "推车号 $($context.trono) 已被操作员 $existingUname 使用！位于 $location"
                }
            } else {
                Write-DebugLog "[SQL] Global Duplicate Check: No duplicate found for TRO_NO=$($context.trono) "
            }
        } finally {
            if ($reader) { $reader.Close() }
        }
    }

    # ====================== 2. 原有：同一操作员重复扫 ======================
    $sql = ""
    if ($context.trono) {
        $sql = "SELECT TD.L46ADR, TD.TRO_NO, L47.PS FROM KAZHA4.TRO_DATA TD LEFT JOIN KAZHA4.PACKSTATION L47 ON TD.L46ADR = L47.L46ADR WHERE TD.UNAME = '$safeUname' AND TD.TRO_NO = '$safeTrono'"
    } elseif ($context.shortr08) {
        $sql = "SELECT TD.L46ADR, TD.TRO_NO, L47.PS FROM KAZHA4.TRO_DATA TD LEFT JOIN KAZHA4.PACKSTATION L47 ON TD.L46ADR = L47.L46ADR WHERE TD.UNAME = '$safeUname' AND TD.SHORTR08 = '$safeShortr08'"
    } else { 
        return @{ isDuplicate = $false } 
    }

    #Write-DebugLog "[SQL] Test-DuplicateRecord Same User Check: $sql"
    
    $reader = $null
    try {
        $cmd = $connection.CreateCommand()
        $cmd.CommandText = $sql
        $reader = $cmd.ExecuteReader()
        
        if ($reader.Read()) {
            $location = if ($reader["L46ADR"] -eq "999") { "暂存区" } else { $reader["PS"] }
            $key = if ($context.trono) { "推车号$($context.trono)" } else { "行程号$($context.shortr08)" }
            Write-DebugLog "[Logic] Test-DuplicateRecord: Same user duplicate detected"
            return @{ 
                isDuplicate = $true
                message = "重复扫描：$key 已由您录入，位于 $location" 
            }
        } else {
            Write-DebugLog "[SQL] Same User Duplicate Check: No duplicate found."
        }
    } finally { 
        if ($reader) { $reader.Close() } 
    }

    return @{ isDuplicate = $false }
}

function Get-BestPackStation {
    param([System.Data.Odbc.OdbcConnection]$connection)
    $sql = @'
WITH TRIP AS (
    SELECT TRO_NO, RESTTRPAC, PACK, NVL(CASE WHEN (RESTTRPAC + PACK) = 0 THEN 0 ELSE RESTTRPAC / (RESTTRPAC + PACK) END, 0) AS RESTRATE, WEIGHT
    FROM (
        SELECT R08.TRO_NO,
               SUM(CASE WHEN O40.STATO40 IN (50, 60, 65) THEN 1 ELSE 0 END) AS RESTTRPAC,
               SUM(CASE WHEN O40.STATO40 IN (70, 80, 85, 90, 0) THEN 1 ELSE 0 END) AS PACK,
               SUM(O40.WEIGHT) AS WEIGHT
        FROM KAZHA4.TRO_DATA R08
        LEFT JOIN AST085.ASTRO_VIEW_CNT_O40X O40 ON R08.ECARRNO = O40.ECARRNO
        GROUP BY R08.TRO_NO
    )
),
BIND AS (
    SELECT * FROM KAZHA4.TRO_DATA
),
PSBAN AS (
    SELECT * FROM KAZHA4.PACKSTATION
),
DETAILS AS (
    SELECT DISTINCT
        CASE
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 1 AND 15 THEN 'L1'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 16 AND 30 THEN 'L2'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 31 AND 45 THEN 'L3'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 46 AND 60 THEN 'L4'
            ELSE ''
        END AS PACKGROUP,
        SUBSTR(L47.DEFLABPR, 4, 3) AS PACKSTATION,
        L47.L46ADR,
        TP.TRO_NO, TP.RESTTRPAC, TP.PACK, TP.RESTRATE, TP.WEIGHT,
        PB.DIS
    FROM AST085.ASTRO_VIEW_CNT_L47T1 L47
    LEFT JOIN BIND BD ON L47.L46ADR = BD.L46ADR
    LEFT JOIN TRIP TP ON BD.TRO_NO = TP.TRO_NO
    LEFT JOIN PSBAN PB ON L47.L46ADR = PB.L46ADR
    WHERE L47.DEFLABPR LIKE 'MPK%'
      AND TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 1 AND 60
      AND L47.UNAME <> ' '
      AND PB.BAN = 0
)
SELECT PACKGROUP, PACKSTATION, L46ADR,
       SUM(CASE WHEN TRO_NO IS NOT NULL THEN 1 ELSE 0 END) AS TRIPCOUNT,
       SUM(RESTTRPAC) AS RESTTRPAC,
       SUM(PACK) AS PACK,
       SUM(WEIGHT) AS WEIGHT,
       AVG(RESTRATE) AS AVG_RESTRATE,
       MAX(DIS) AS DIS
FROM DETAILS
GROUP BY PACKGROUP, PACKSTATION, L46ADR
ORDER BY TRIPCOUNT ASC, COALESCE(RESTTRPAC, 0) ASC, COALESCE(AVG_RESTRATE, 0) DESC, DIS ASC, PACKGROUP ASC, PACKSTATION ASC
'@
    Write-DebugLog "[SQL] Get-BestPackStation: Executing complex allocation query."
    $cmd = $connection.CreateCommand()
    $cmd.CommandText = $sql
    $reader = $cmd.ExecuteReader()
    $stations = @()
    while ($reader.Read()) {
        $stations += @{
            PACKGROUP   = if ($reader["PACKGROUP"] -is [DBNull]) { "" } else { $reader["PACKGROUP"] }
            PACKSTATION = if ($reader["PACKSTATION"] -is [DBNull]) { "" } else { $reader["PACKSTATION"] }
            L46ADR      = if ($reader["L46ADR"] -is [DBNull]) { "" } else { $reader["L46ADR"] }
            TRIPCOUNT   = if ($reader["TRIPCOUNT"] -is [DBNull]) { 0 } else { [int]$reader["TRIPCOUNT"] }
        }
    }
    $reader.Close()
    $allFull = ($stations | Where-Object { $_.TRIPCOUNT -lt 2 }).Count -eq 0
    $bestStation = if ($stations.Count -gt 0) { $stations[0] } else { $null }
    if ($bestStation) { Write-DebugLog "[Logic] Get-BestPackStation: Queried $($stations.Count) stations. Selected Station $($bestStation.PACKSTATION)" }
    return @{ allFull = $allFull; bestStation = $bestStation }
}

function Invoke-PackAllocation {
    param($context, $stationInfo, [bool]$isBusinessEnded, [System.Data.Odbc.OdbcConnection]$connection)
    
    Write-DebugLog "[Allocation START] uname=$($context.uname), trono=$($context.trono), shortr08=$($context.shortr08), isFromTemp=$($context.isFromTempArea)"

    # 新增：诊断查询，查看为什么 INSERT 会返回 0 行
    $diagnosticSql = "SELECT COUNT(*) as cnt, MIN(L54TYPE) as sample_type FROM AST085.ASTRO_VIEW_CNT_L48T1 L48 
                      LEFT JOIN AST085.ASTRO_VIEW_CNT_L47T1 L47 ON L48.L46ADR = L47.L46ADR 
                      WHERE L47.UNAME = '$($context.uname)' AND L48.L54TYPE = 16"
    try {
        $diagCmd = $connection.CreateCommand()
        $diagCmd.CommandText = $diagnosticSql
        $count = $diagCmd.ExecuteScalar()
        Write-DebugLog "[Diagnostic] Found $count records in L48/L47 for uname=$($context.uname)"
    } catch {
        Write-DebugLog "[Diagnostic Error] $($_.Exception.Message)"
    }
    $rawTrono = if ($context.targetTrono) { $context.targetTrono } else { $context.trono }
    $rawShortr08 = if ($context.targetShortr08) { $context.targetShortr08 } else { $context.shortr08 }
    $safeUname = Escape-SqlString $context.uname
    $safeTrono = Escape-SqlString $rawTrono
    $safeShortr08 = Escape-SqlString $rawShortr08
    $safeL46adr = if ($stationInfo.bestStation) { Escape-SqlString $stationInfo.bestStation.L46ADR } else { "999" }
    $sql = ""; $message = ""; $decision = "Default"

    $uname = $context.uname
    $trono = $context.trono
    $shortr08 = $context.shortr08

    if ($isBusinessEnded) {
        $decision = "BusinessEnded"; $message = "包台业务已结束，请推至暂存区"
        if (-not $context.isFromTempArea) {
            $troPart = if ($rawTrono) { "'$safeTrono' AS TRO_NO" } else { "'000' AS TRO_NO" }
            $shortPart = if ($rawShortr08) { "AND L48.SHORTR08 = '$safeShortr08'" } else { "" }
            $sql = "INSERT INTO KAZHA4.TRO_DATA SELECT $troPart, '999' AS L46ADR, L47.UNAME, L48.L48BOXID, L48.ECARRNO, L48.SHORTR08 FROM AST085.ASTRO_VIEW_CNT_L48T1 L48 LEFT JOIN AST085.ASTRO_VIEW_CNT_L47T1 L47 ON L48.L46ADR = L47.L46ADR WHERE L54TYPE = 16 AND L47.UNAME = '$safeUname' $shortPart AND NOT EXISTS (SELECT 1 FROM KAZHA4.TRO_DATA TD WHERE TD.ECARRNO = L48.ECARRNO)"
        }
    }
    elseif ($stationInfo.allFull) {
        $decision = "AllFull"
        if ($context.isFromTempArea) { $message = "所有包台已满，暂存区仍保留在暂存区" }
        else {
            $message = "所有包台已满，已放置到暂存区"
            $troPart = if ($rawTrono) { "'$safeTrono' AS TRO_NO" } else { "'000' AS TRO_NO" }
            $shortPart = if ($rawShortr08) { "AND L48.SHORTR08 = '$safeShortr08'" } else { "" }
            $sql = "INSERT INTO KAZHA4.TRO_DATA SELECT $troPart, '999' AS L46ADR, L47.UNAME, L48.L48BOXID, L48.ECARRNO, L48.SHORTR08 FROM AST085.ASTRO_VIEW_CNT_L48T1 L48 LEFT JOIN AST085.ASTRO_VIEW_CNT_L47T1 L47 ON L48.L46ADR = L47.L46ADR WHERE L54TYPE = 16 AND L47.UNAME = '$safeUname' $shortPart AND NOT EXISTS (SELECT 1 FROM KAZHA4.TRO_DATA TD WHERE TD.ECARRNO = L48.ECARRNO)"
        }
    }
    else {
        $decision = "NormalAllocation"; $stationName = $stationInfo.bestStation.PACKSTATION
        if ($context.isFromTempArea) {
            $wherePart = if ($rawTrono) { "TRO_NO = '$safeTrono'" } else { "SHORTR08 = '$safeShortr08'" }
            $sql = "UPDATE KAZHA4.TRO_DATA SET L46ADR = '$safeL46adr' WHERE $wherePart AND UNAME = '$safeUname' AND L46ADR = '999'"
            #$message = "用户 ${uname} 请推 ${trono} 号车至 ${stationName} 号包台"
            $message = "请推 ${trono} 号车至 ${stationName} 号包台"
        } else {
            $troPart = if ($rawTrono) { "'$safeTrono' AS TRO_NO" } else { "'000' AS TRO_NO" }
            $shortPart = if ($rawShortr08) { "AND L48.SHORTR08 = '$safeShortr08'" } else { "" }
            $sql = "INSERT INTO KAZHA4.TRO_DATA SELECT $troPart, '$safeL46adr' AS L46ADR, L47.UNAME, L48.L48BOXID, L48.ECARRNO, L48.SHORTR08 FROM AST085.ASTRO_VIEW_CNT_L48T1 L48 LEFT JOIN AST085.ASTRO_VIEW_CNT_L47T1 L47 ON L48.L46ADR = L47.L46ADR WHERE L54TYPE = 16 AND L47.UNAME = '$safeUname' $shortPart AND NOT EXISTS (SELECT 1 FROM KAZHA4.TRO_DATA TD WHERE TD.ECARRNO = L48.ECARRNO)"
            #$message = "用户 ${uname} 请推 ${trono} 号车至 ${stationName} 号包台"
            $message = "请推 ${trono} 号车至 ${stationName} 号包台"
        }
    }

    Write-DebugLog "[Logic] Invoke-PackAllocation: Decision=$decision"
    if ($sql) {
        #Write-DebugLog "[SQL] Invoke-PackAllocation Exec Query: $sql"
        try {
            $execCmd = $connection.CreateCommand()
            $execCmd.CommandText = $sql
            $affected = $execCmd.ExecuteNonQuery()
            Write-DebugLog "[SQL] Invoke-PackAllocation: Rows affected = $affected"
            if ($affected -eq 0) {
                    Write-DebugLog "[SQL] Invoke-PackAllocation: ⚠️ 警告：影响行数为0，可能有数据问题"
                }
        } catch { Write-DebugLog "[Error] Invoke-PackAllocation Execution failed: $($_.Exception.Message)" }
    }
    return $message
}   

function Process-ScanValue {
    param([string]$scanValue)

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $result = @{
        success        = $true
        needMore       = $true
        duplicate      = $false
        message        = ""
        processingTime = 0
        scanState      = $null
    }

    $state = Get-CurrentState
    $scanValue = $scanValue.Trim()
    $scanType = Get-ScanValueType -value $scanValue
    $now = Get-Date

    Write-DebugLog ">>> 新扫描: '$scanValue' 类型: $scanType <<<"

    try {
        # 1. 超时自动清理（180秒无操作则全清）
        if ($state.lastScanTime -and ($now - $state.lastScanTime).TotalSeconds -gt 10) {
            Write-DebugLog "[State] 超时 (>10秒)，重置所有字段"
            Reset-CurrentState
            $state = Get-CurrentState
        }
        $state.lastScanTime = $now

        # 2. 核心扫描逻辑（更新用户输入）
        switch ($scanType) {
            'uname' {
                if ($state.uname -ne $scanValue) {
                    Write-DebugLog "[State] 用户名变更: '$($state.uname)' -> '$scanValue'"
                }
                $state.uname = $scanValue
                $result.message = "账号已更新: $scanValue"
            }
            'trono' {
                $state.trono = $scanValue
                $state.shortr08 = $null
                $result.message = "推车号已录入: $scanValue"
            }
            'shortr08' {
                $state.shortr08 = $scanValue
                $state.trono = $null
                $result.message = "行程号已录入: $scanValue"
            }
            default {
                $result.success = $false
                $result.message = "未知条码格式"
                return $result
            }
        }

        # 3. 暂存区快捷识别（按你最新要求：优先级最高）
        $isFromTempArea = $false
        $effectiveUname = $state.uname

        if ($scanType -eq 'trono' -or $scanType -eq 'shortr08') {
            $tempContext = @{
                uname    = $null
                trono    = $state.trono
                shortr08 = $state.shortr08
            }
            
            $connectionTemp = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
            try {
                $connectionTemp.Open()
                $tempResult = Find-TempAreaRecord -context $tempContext -connection $connectionTemp
                
                if ($tempResult.isFromTempArea) {
                    Write-DebugLog "[TempArea] 暂存区存在记录，强制使用暂存区用户名: $($tempResult.uname)（忽略用户扫描的账号）"
                    $effectiveUname = $tempResult.uname
                    $isFromTempArea = $true
                    # 注意：这里不修改 $state.uname，保持用户看到的扫描状态
                }
            } finally {
                if ($connectionTemp.State -eq 'Open') { $connectionTemp.Close() }
            }
        }

        # 4. 判断是否可以执行分配
        $hasComplete = $effectiveUname -and ($state.trono -or $state.shortr08)

        if (-not $hasComplete) {
            $result.needMore = $true
            $result.scanState = $state
            
            if (-not $effectiveUname) {
                $result.message = "请先扫描账号"
            } else {
                $result.message = "账号已录入: $($state.uname)，请扫描推车号或行程号"
            }
            
            Save-OperationLog -summary "NEED_MORE_INPUT"
            return $result
        }

        # 5. 执行分配主程序
        $result.needMore = $false

        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        # 构造最终使用的上下文（使用 effectiveUname）
        $context = @{
            uname          = $effectiveUname
            trono          = $state.trono
            shortr08       = $state.shortr08
            isFromTempArea = $isFromTempArea
        }

        # 再次确认暂存区信息（供 Invoke-PackAllocation 使用）
        $tempCheck = Find-TempAreaRecord -context $context -connection $connection
        if ($tempCheck.isFromTempArea) {
            $context.isFromTempArea = $true
            $context.targetTrono    = $tempCheck.targetTrono
            $context.targetShortr08 = $tempCheck.targetShortr08
        }

        Remove-CompletedPackages -connection $connection

        # 非暂存区执行查重
        if (-not $context.isFromTempArea) {
            $dup = Test-DuplicateRecord -context $context -connection $connection
            if ($dup.isDuplicate) {
                $result.duplicate = $true
                $result.message = $dup.message
                # 【修复核心】发生重复扫描时，必须彻底清空状态，防止前一个用户的 uname 泄露给下一个用户
                Reset-CurrentState
                Save-OperationLog -summary "DUPLICATE_DETECTED"
                return $result
            }
        }

        # 业务结束判断 + 最佳包台 + 执行分配
        $onOffCmd = $connection.CreateCommand()
        $onOffCmd.CommandText = "SELECT COUNT(*) FROM KAZHA4.PACKSTATION WHERE BAN = 0 AND (ONOFF IS NULL OR ONOFF = 1)"
        $isBusinessEnded = ([int]$onOffCmd.ExecuteScalar() -eq 0)

        $stationInfo = if (-not $isBusinessEnded) { 
            Get-BestPackStation -connection $connection 
        } else { 
            @{ allFull = $true; bestStation = $null } 
        }

        $result.message = Invoke-PackAllocation -context $context -stationInfo $stationInfo -isBusinessEnded $isBusinessEnded -connection $connection

        # 成功后重置
        Reset-CurrentState
        Write-DebugLog "[Success] 分配完成，已清空所有扫描信息"
        Save-OperationLog -summary "SUCCESS_ALLOCATION"

    } catch {
        Write-DebugLog "[Critical Error] $($_.Exception.Message)"
        $result.success = $false
        $result.message = "系统错误: $($_.Exception.Message)"
        Reset-CurrentState
        Save-OperationLog -summary "ERROR"
    } 
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
        $result.processingTime = [math]::Round($stopwatch.Elapsed.TotalSeconds, 2)
        
        $result.scanState = if ($result.needMore -or (-not $result.success) -or $result.duplicate) {
            $state 
        } else {
            @{ uname = $null; trono = $null; shortr08 = $null }
        }
    }

    return $result
}

# ====================== HTML 前端页面 ======================
$htmlContent = @'

<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>包台分配程序</title>
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }
        
        body {
            font-family: "Microsoft YaHei", "Segoe UI", Arial, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            display: flex;
            justify-content: center;
            align-items: center;
            padding: 20px;
        }
        
        .container {
            background: rgba(255, 255, 255, 0.95);
            border-radius: 20px;
            box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
            padding: 20px; /* 减小内边距，避免内容溢出 */
            width: 50%;
            height: 100vh; /* 关键：占满视口高度 */
            max-width: 800px; /* 修复语法错误 */
            text-align: center;
            box-sizing: border-box; /* 确保 padding 不超出高度 */
            overflow: hidden; /* 防止内容溢出产生滚轮 */
            display: flex;
            flex-direction: column; /* 纵向排列子元素，适配高度 */
        }
        
        h1 {
            color: #333;
            margin-bottom: 10px;
            font-size: 2.5em;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.1);
        }
        
        .input-group {
            margin-bottom: 30px;
        }
        
        #scanInput {
            width: 100%;
            padding: 15px;
            font-size: 1.3em;
            border: 3px solid #ddd;
            border-radius: 10px;
            text-align: center;
            transition: all 0.3s ease;
            outline: none;
        }
        
        #scanInput:focus {
            border-color: #667eea;
            box-shadow: 0 0 15px rgba(102, 126, 234, 0.3);
        }
        
        .status {
            margin-top: 20px;
            padding: 20px;
            border-radius: 10px;
            font-size: 1.8em; /* 原 1.5em，增大5号左右 */
            min-height: 70px;
            display: flex;
            align-items: center;
            justify-content: center;
            flex-direction: row;
            gap: 15px;
            transition: all 0.3s ease;
        }
        
        .status.waiting {
            background: #f0f0f0;
            color: #666;
        }
        
        .status.success {
            background: #d4edda;
            color: #155724;
            border: 2px solid #c3e6cb;
        }
        
        .status.error {
            background: #f8d7da;
            color: #721c24;
            border: 2px solid #f5c6cb;
        }
        
        .status.info {
            background: #d1ecf1;
            color: #0c5460;
            border: 2px solid #bee5eb;
        }
        
        .icon {
            font-size: 1.8em;
            margin-bottom: 0;
        }
        
        .history {
            margin-top: 20px;
            text-align: left;
            flex: 1; /* 关键：占满剩余高度 */
            max-height: none; /* 取消最大高度限制 */
            overflow-y: auto; /* 仅历史记录区域按需滚动，整体无滚轮 */
            border-top: 2px solid #eee;
            padding-top: 10px;
        }
        
        .history h3 {
            color: #333;
            margin-bottom: 10px;
            font-size: 1.1em;
        }
        
        .history-item {
            padding: 8px 12px;
            margin-bottom: 8px;
            border-radius: 6px;
            font-size: 0.9em;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        
        .history-item.success {
            background: #e8f5e9;
            color: #2e7d32;
        }
        
        .history-item.error {
            background: #ffebee;
            color: #c62828;
        }
        
        .timestamp {
            font-size: 0.8em;
            color: #999;
        }
        
        .loading {
            display: inline-block;
            width: 20px;
            height: 20px;
            border: 3px solid #f3f3f3;
            border-top: 3px solid #667eea;
            border-radius: 50%;
            animation: spin 1s linear infinite;
            margin-left: 10px;
        }
        
        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        
        .stats {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 15px;
            margin-bottom: 20px;
        }
        
        .stat-box {
            background: #f8f9fa;
            padding: 10px;
            border-radius: 8px;
            border-left: 4px solid #667eea;
        }
        
        .stat-label {
            font-size: 0.85em;
            color: #666;
            margin-bottom: 3px;
        }
        
        .stat-value {
            font-size: 1.3em;
            font-weight: bold;
            color: #333;
        }
        
        .scan-state {
            margin: 15px 0;
            padding: 10px;
            background: #f8f9fa;
            border-radius: 8px;
            display: flex;
            justify-content: space-around;
            flex-wrap: wrap;
            gap: 10px;
        }
        
        .state-item {
            padding: 8px 15px;
            border-radius: 6px;
            background: #e9ecef;
        }
        
        .state-item.filled {
            background: #d4edda;
            color: #155724;
            font-weight: bold;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>📦 包台分配程序</h1>
        
        <div class="stats">
            <div class="stat-box">
                <div class="stat-label">今日处理</div>
                <div class="stat-value" id="todayCount">0</div>
            </div>
            <div class="stat-box">
                <div class="stat-label">系统状态</div>
                <div class="stat-value" style="color: #28a745;">正常</div>
            </div>
        </div>

        <!-- 新增扫描状态显示 -->
        <div class="scan-state" id="scanStateBox">
            <div class="state-item" id="stateUname">用户名: 未扫描</div>
            <div class="state-item" id="stateTrono">推车号: 未扫描</div>
            <div class="state-item" id="stateShortr08">行程号: 未扫描</div>
        </div>
        
        <div class="input-group">
            <input 
                type="text" 
                id="scanInput" 
                placeholder="请扫描条码..." 
                autocomplete="off"
                autofocus
            >
        </div>
        
        <div id="statusBox" class="status waiting">
            <span class="icon">⏳</span><span>等待扫描...</span>
        </div>
        
        <div class="history" id="historyBox" style="display: none;">
            <h3>📋 操作记录</h3>
            <div id="historyList"></div>
        </div>
    </div>

    <script>
        // 语音播报功能
        const synth = window.speechSynthesis;
        let voices = [];
        
        // 加载语音
        function loadVoices() {
            voices = synth.getVoices();
        }
        loadVoices();
        if (synth.onvoiceschanged !== undefined) {
            synth.onvoiceschanged = loadVoices;
        }
        
        // 语音播报函数
        function speak(text) {
            if (synth.speaking) {
                synth.cancel();
            }
            
            const utterance = new SpeechSynthesisUtterance(text);
            utterance.lang = 'zh-CN';
            utterance.rate = 0.9;
            utterance.pitch = 1;
            
            // 尝试使用中文语音
            const chineseVoice = voices.find(v => v.lang.includes('zh') || v.lang.includes('CN'));
            if (chineseVoice) {
                utterance.voice = chineseVoice;
            }
            
            synth.speak(utterance);
        }
        
        // DOM 元素
        const scanInput = document.getElementById('scanInput');
        const statusBox = document.getElementById('statusBox');
        const historyBox = document.getElementById('historyBox');
        const historyList = document.getElementById('historyList');
        const todayCountEl = document.getElementById('todayCount');
        const scanStateBox = document.getElementById('scanStateBox');
        const stateUname = document.getElementById('stateUname');
        const stateTrono = document.getElementById('stateTrono');
        const stateShortr08 = document.getElementById('stateShortr08');
        
        let todayCount = 0;
        let processing = false;
        let scanState = {
            uname: null,
            trono: null,
            shortr08: null
        };
        
        // 更新扫描状态显示
        function updateScanStateDisplay() {
            stateUname.textContent = `用户名: ${scanState.uname || '未扫描'}`;
            stateUname.className = `state-item ${scanState.uname ? 'filled' : ''}`;
            
            stateTrono.textContent = `推车号: ${scanState.trono || '未扫描'}`;
            stateTrono.className = `state-item ${scanState.trono ? 'filled' : ''}`;
            
            stateShortr08.textContent = `行程号: ${scanState.shortr08 || '未扫描'}`;
            stateShortr08.className = `state-item ${scanState.shortr08 ? 'filled' : ''}`;
        }
        
        // 重置扫描状态
        function resetScanState() {
            scanState = {
                uname: null,
                trono: null,
                shortr08: null
            };
            updateScanStateDisplay();
        }
        
        // 保持焦点
        function keepFocus() {
            if (!processing && document.activeElement !== scanInput) {
                scanInput.focus();
            }
        }
        
        setInterval(keepFocus, 100);
        document.addEventListener('click', () => {
            setTimeout(keepFocus, 50);
        });
        
        // 更新状态显示
        function updateStatus(type, message, icon) {
            statusBox.className = `status ${type}`;
            statusBox.innerHTML = `<span class="icon">${icon}</span><span>${message}</span>`;
        }
        
        // 添加历史记录
        function addHistory(type, message, processingTime = null) {
            historyBox.style.display = 'block';
            const item = document.createElement('div');
            item.className = `history-item ${type}`;
            const timeDisplay = processingTime !== null ? `${processingTime}s` : '';
            item.innerHTML = `
                <span>${message}</span>
                <span class="timestamp">${new Date().toLocaleTimeString()} ${timeDisplay}</span>
            `;
            historyList.insertBefore(item, historyList.firstChild);
            
            // 限制历史记录数量（减少一行）
            while (historyList.children.length > 9) {
                historyList.removeChild(historyList.lastChild);
            }
        }
        
        // 处理扫描
        async function handleScan(scanValue) {
            if (processing || !scanValue.trim()) return;
            
            processing = true;
            scanInput.disabled = true;
            updateStatus('waiting', '正在处理...<span class="loading"></span>', '⏳');
            
            try {
                const response = await fetch('/api/process', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ scanValue: scanValue.trim() })
                });
                
                const result = await response.json();
                
                // 更新前端扫描状态显示（无论成功失败都更新）
                if (result.scanState) {
                    scanState = result.scanState;
                    updateScanStateDisplay();
                }
                
                if (result.success) {
                    if (result.needMore) {
                        // 需要继续输入（用户名或车号缺失）
                        updateStatus('info', result.message, 'ℹ️');
                        speak(result.message);
                        addHistory('success', `${scanValue} - ${result.message}`, result.processingTime);
                    } 
                    else if (result.duplicate) {
                        // 重复扫描
                        updateStatus('error', result.message, '⚠️');
                        speak(result.message);
                        addHistory('error', `${scanValue} - ${result.message}`, result.processingTime);
                        setTimeout(resetScanState, 1500);
                    } 
                    else {
                        // 正常完成分配
                        updateStatus('success', result.message, '✅');
                        speak(result.message);
                        todayCount++;
                        todayCountEl.textContent = todayCount;
                        addHistory('success', `${scanValue} - ${result.message}`, result.processingTime);
                        
                        // 成功后延迟清空状态
                        setTimeout(() => {
                            resetScanState();
                            updateStatus('waiting', '等待扫描...', '⏳');
                        }, 1800);
                    }
                } else {
                    // 后端返回 success: false 的情况
                    const msg = result.message || '处理失败';
                    updateStatus('error', msg, '❌');
                    speak(msg);
                    addHistory('error', `${scanValue} - ${msg}`, result.processingTime);
                }
            } catch (error) {
                console.error(error);
                updateStatus('error', '网络错误，请检查连接', '❌');
                speak('网络错误');
                addHistory('error', `${scanValue} - 网络错误`, null);
            } finally {
                scanInput.value = '';
                scanInput.disabled = false;
                scanInput.focus();
                processing = false;
            }
        }

        
        // 输入事件监听
        let inputBuffer = '';
        let lastKeyTime = 0;
        
        scanInput.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                const value = scanInput.value.trim();
                if (value && !processing) {
                    handleScan(value);
                }
            }
        });
        
        // 防止表单提交
        scanInput.addEventListener('keypress', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
            }
        });
        
        // 页面加载完成后聚焦
        window.addEventListener('load', () => {
            scanInput.focus();
            speak('包台分配程序已就绪');
            updateScanStateDisplay();
        });
        
        // 防止失去焦点
        window.addEventListener('blur', () => {
            setTimeout(() => scanInput.focus(), 100);
        });
    </script>
</body>
</html>

'@

# ====================== HTTP 请求处理与启动 ======================
function Process-Request($context) {
    $request = $context.Request; $response = $context.Response
    if ($request.HttpMethod -eq "GET") {
        $buffer = [System.Text.Encoding]::UTF8.GetBytes($htmlContent)
        $response.ContentType = "text/html; charset=utf-8"
        $response.ContentLength64 = $buffer.Length
        $response.OutputStream.Write($buffer, 0, $buffer.Length)
    }
    elseif ($request.HttpMethod -eq "POST") {
        $reader = New-Object System.IO.StreamReader($request.InputStream)
        $body = $reader.ReadToEnd()
        $json = $body | ConvertFrom-Json
        $res = Process-ScanValue -scanValue $json.scanValue
        $resJson = $res | ConvertTo-Json -Depth 5
        $buffer = [System.Text.Encoding]::UTF8.GetBytes($resJson)
        $response.ContentType = "application/json; charset=utf-8"
        $response.ContentLength64 = $buffer.Length
        $response.OutputStream.Write($buffer, 0, $buffer.Length)
    }
    $response.Close()
}

$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$port/")
try {
    $listener.Start()
    Write-Host "包台分配程序 v9.9.1 已启动，请访问 http://localhost:$port/" -ForegroundColor Green
    Clear-OldPackingRecords
    Write-Host "=====================================`n" -ForegroundColor Yellow
    Write-Host "按 Ctrl+C 停止服务" -ForegroundColor Yellow
    Start-Process "http://localhost:$port/"
    while ($listener.IsListening) {
        $context = $listener.GetContext()
        Process-Request $context
    }
} catch { Write-Host "❌ 启动失败: $($_.Exception.Message)" -ForegroundColor Red }
finally { if ($listener) { $listener.Stop(); $listener.Close() } }
