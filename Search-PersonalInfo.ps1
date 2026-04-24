# =============================================================================
# Search-PersonalInfo.ps1
# 개인정보 평문 컬럼 사용처 탐색 스크립트
#
# 탐색 대상 : App(MyBatis XML), Function(SQL), Procedure(SQL)
# 검색 목록 : Info.txt (TABLE.COLUMN 형식, 한 줄에 하나씩)
# 결과 출력 : output.txt  (탭 구분, UTF-8 BOM – Excel에서 열기 가능)
# =============================================================================

param(
    [string]$BaseDir = $PSScriptRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# ──────────────────────────────────────────────────────────────────────────────
# 경로 설정
# ──────────────────────────────────────────────────────────────────────────────
$InfoFile   = Join-Path $BaseDir "Info.txt"
$OutputFile = Join-Path $BaseDir "output.txt"

# 탐색 폴더 목록 (키: CSV에 표시할 폴더명 레이블)
$SearchDirs = [ordered]@{
    "App"       = Join-Path $BaseDir "App"
    "Function"  = Join-Path $BaseDir "Function"
    "Procedure" = Join-Path $BaseDir "Procedure"
    "View"      = Join-Path $BaseDir "View"
}

# ──────────────────────────────────────────────────────────────────────────────
# 1. Info.txt 읽기 – TABLE.COLUMN 목록 파싱
# ──────────────────────────────────────────────────────────────────────────────
if (-not (Test-Path $InfoFile)) {
    Write-Error "Info.txt 파일을 찾을 수 없습니다: $InfoFile"
    exit 1
}

$targets = @(Get-Content $InfoFile -Encoding UTF8 |
             Where-Object { $_ -match '^\s*[A-Za-z_][A-Za-z0-9_]*\.[A-Za-z_][A-Za-z0-9_]*\s*$' } |
             ForEach-Object { $_.Trim().ToUpper() })

if ($targets.Count -eq 0) {
    Write-Error "Info.txt 에서 'TABLE.COLUMN' 형식 항목을 찾을 수 없습니다."
    exit 1
}

Write-Host ""
Write-Host "=== 개인정보 컬럼 탐색 시작 ===" -ForegroundColor Cyan
Write-Host "탐색 대상 ($($targets.Count)건):"
$targets | ForEach-Object { Write-Host "  • $_" }
Write-Host ""

# ──────────────────────────────────────────────────────────────────────────────
# 2. 헬퍼 함수
# ──────────────────────────────────────────────────────────────────────────────

# 파일 BOM을 읽어 인코딩 자동 감지 (FileStream으로 첫 4바이트만 읽음 – 대용량 파일 대응)
# UTF-16 LE (FF FE) → 'Unicode' / UTF-8 BOM (EF BB BF) → 'UTF8' / 그 외 → 'UTF8'
function Get-FileEncoding([string]$FilePath) {
    $buf = New-Object byte[] 4
    $fs  = [System.IO.File]::OpenRead($FilePath)
    $read = $fs.Read($buf, 0, 4)
    $fs.Close()
    if ($read -ge 2 -and $buf[0] -eq 0xFF -and $buf[1] -eq 0xFE) { return 'Unicode' }
    if ($read -ge 2 -and $buf[0] -eq 0xFE -and $buf[1] -eq 0xFF) { return 'BigEndianUnicode' }
    if ($read -ge 3 -and $buf[0] -eq 0xEF -and $buf[1] -eq 0xBB -and $buf[2] -eq 0xBF) { return 'UTF8' }
    return 'UTF8'  # BOM 없음 → UTF-8 or ANSI (ASCII 범위 컬럼명 탐색에는 무방)
}

# SQL 파일에서 객체명 추출
# dbo.OBJECTNAME.StoredProcedure.sql → OBJECTNAME
# VW_AcctInfo_ViewTable.sql          → VW_AcctInfo_ViewTable
function Get-SqlObjectName([string]$FilePath) {
    $base = [IO.Path]::GetFileNameWithoutExtension($FilePath)
    # SSMS 내보내기 형식: dbo.이름.StoredProcedure / UserDefinedFunction / View / Trigger
    if ($base -match '^(?:dbo\.)(.+?)\.(?:StoredProcedure|UserDefinedFunction|View|Trigger)$') {
        return $Matches[1]
    }
    # View 단독 파일 형식: VW_이름.sql (dbo. 접두사 없음)
    if ($base -match '^(VW_.+)$') {
        return $Matches[1]
    }
    return $base
}

# SQL 컨텍스트: 해당 라인 또는 위쪽 최대 30행을 역방향 검색
function Get-SqlClause([string[]]$Lines, [int]$Idx) {
    $line = $Lines[$Idx]

    # 현재 라인 우선 판단
    if ($line -imatch '\bSELECT\b')       { return "SELECT 절" }
    if ($line -imatch '\bINSERT\b')       { return "INSERT 절" }
    if ($line -imatch '\bUPDATE\s+\w')    { return "UPDATE 절" }
    if ($line -imatch '\bDELETE\b')       { return "DELETE 절" }
    if ($line -imatch '\bWHERE\b')        { return "WHERE 절"  }
    if ($line -imatch '\bSET\b')          { return "SET 절"    }
    if ($line -imatch '\bDECLARE\b')      { return "DECLARE"   }
    if ($line -imatch '\b(FROM|JOIN)\b')  { return "FROM/JOIN 절" }
    if ($line -imatch '\bGROUP\s+BY\b')   { return "GROUP BY 절" }
    if ($line -imatch '\bORDER\s+BY\b')   { return "ORDER BY 절" }
    if ($line -imatch '\bHAVING\b')       { return "HAVING 절" }
    if ($line -imatch '\bON\b')           { return "JOIN ON 절" }

    # 역방향으로 가장 가까운 SQL 키워드 탐색
    $limit = [Math]::Max(0, $Idx - 30)
    for ($i = $Idx - 1; $i -ge $limit; $i--) {
        $prev = $Lines[$i].TrimStart()
        if ($prev -imatch '^\s*SELECT\b')       { return "SELECT 절" }
        if ($prev -imatch '^\s*INSERT\b')       { return "INSERT 절" }
        if ($prev -imatch '^\s*UPDATE\s+\w')    { return "UPDATE 절" }
        if ($prev -imatch '^\s*DELETE\b')       { return "DELETE 절" }
        if ($prev -imatch '\bWHERE\b')          { return "WHERE 절"  }
        if ($prev -imatch '^\s*SET\b')          { return "SET 절"    }
        if ($prev -imatch '^\s*DECLARE\b')      { return "DECLARE"   }
        if ($prev -imatch '\b(FROM|JOIN)\b')    { return "FROM/JOIN 절" }
    }
    return "SQL 본문"
}

# MyBatis XML 컨텍스트: 가장 가까운 상위 SQL 문 태그의 id 반환
function Get-XmlStatementId([string[]]$Lines, [int]$Idx) {
    for ($i = $Idx; $i -ge 0; $i--) {
        $l = $Lines[$i]
        # <select id="foo">, <insert id="foo">, etc.
        if ($l -match '<(select|insert|update|delete|statement|sql)\b[^>]*\bid\s*=\s*["\x27]([^"\x27]+)["\x27]') {
            return "$($Matches[1].ToUpper()) id=[$($Matches[2])]"
        }
        if ($l -match '<resultMap\b[^>]*\bid\s*=\s*["\x27]([^"\x27]+)["\x27]') {
            return "resultMap id=[$($Matches[1])]"
        }
        if ($l -match '<parameterMap\b[^>]*\bid\s*=\s*["\x27]([^"\x27]+)["\x27]') {
            return "parameterMap id=[$($Matches[1])]"
        }
    }
    return "XML 본문"
}

# 매칭 위치 앞 30자 + 이후 라인 끝까지 추출 – 탭/개행은 공백 1개로 치환
function Get-Remark([string]$Line, [regex]$Pat) {
    $clean = ($Line -replace '[\r\n\t]', ' ').Trim()
    $m = $Pat.Match($clean)
    if (-not $m.Success) { return $clean }
    $start = [Math]::Max(0, $m.Index - 30)
    return $clean.Substring($start)
}

# LIKE 검색 여부 및 와일드카드 위치 판별 (±2행)
# 반환값: "%양쪽%" / "%앞" / "뒤%" / "Y"(패턴 불명) / ""(LIKE 없음)
function Get-LikeFlag([string[]]$Lines, [int]$Idx, [string]$Col) {
    $colPat  = [regex]"(?i)(?<!\w)(?:\w+\.)?$([regex]::Escape($Col))(?![.\w])"
    $likePat = [regex]"(?i)\bLIKE\b"
    $lo = [Math]::Max(0, $Idx - 2)
    $hi = [Math]::Min($Lines.Count - 1, $Idx + 2)
    for ($i = $lo; $i -le $hi; $i++) {
        $l = $Lines[$i]
        if (-not ($colPat.IsMatch($l) -and $likePat.IsMatch($l))) { continue }
        # LIKE 이후 최대 100자 추출하여 와일드카드 위치 판별
        $after = if ($l -imatch '(?i)\bLIKE\s+(.{1,100})') { $Matches[1] } else { "" }
        # 앞 % : LIKE '%... / LIKE N'%... / 동적SQL ''%...
        $hasLead = $after -match "^[N]?'{1,2}%"
        # 뒤 % : ...%' / ...%'' 문장 끝·주석·AND·OR, 또는 + '%' / + ''%''
        $hasTail = $after -match "%'{1,2}\s*(?:--|$|AND\b|OR\b)|'{1,2}\s*\+\s*'{1,2}%"
        if ($hasLead -and $hasTail) { return "%양쪽%" }
        if ($hasLead)               { return "%앞" }
        if ($hasTail)               { return "뒤%" }
        return "Y"
    }
    return ""
}

# ──────────────────────────────────────────────────────────────────────────────
# 3. 탐색 실행
# ──────────────────────────────────────────────────────────────────────────────
$results = [System.Collections.Generic.List[PSCustomObject]]::new()
$rowNo   = 0

foreach ($dirLabel in $SearchDirs.Keys) {
    $dirPath = $SearchDirs[$dirLabel]

    if (-not (Test-Path $dirPath)) {
        Write-Warning "폴더 없음, 건너뜀: $dirPath"
        continue
    }

    $files = @(Get-ChildItem -Path $dirPath -File -Recurse | Sort-Object FullName)
    Write-Host "[$dirLabel] 파일 수: $($files.Count)" -ForegroundColor Yellow

    foreach ($file in $files) {
        $ext = $file.Extension.ToLower()

        # 인코딩 자동 감지 (BOM 기준 – SQL이라도 UTF-8로 저장된 파일 대응)
        $enc = Get-FileEncoding $file.FullName

        try {
            $lines = @(Get-Content -Path $file.FullName -Encoding $enc)
        } catch {
            Write-Warning "읽기 실패: $($file.FullName) ($_)"
            continue
        }

        # 폴더 표시명: dirLabel 아래 상대 경로
        $subRel = $file.Directory.FullName.Substring($dirPath.Length).TrimStart('\', '/')
        $folderLabel = if ($subRel) { "$dirLabel\$subRel" } else { $dirLabel }

        # 객체/파일명
        $objectName = if ($ext -eq '.sql') { Get-SqlObjectName $file.FullName } else { $file.Name }

        # 각 탐색 대상별 검색
        foreach ($target in $targets) {
            $parts = $target -split '\.'
            if ($parts.Count -ne 2) { continue }
            $tbl = $parts[0]
            $col = $parts[1]

            # 검색 패턴
            # patExact : TABLE.COLUMN 완전 일치 (TACCTMST.BIRTHDAY)
            # patCol   : 컬럼명 단독 – 앞뒤 단어문자 없을 때 (A.BIRTHDAY, BIRTHDAY 단독)
            # patTable : 테이블명 정확한 단어 일치 – 컬럼 단독 참조 검증용
            $patExact = [regex]"(?i)\b$([regex]::Escape($tbl))\.$([regex]::Escape($col))\b"
            $patCol   = [regex]"(?i)(?<!\w)$([regex]::Escape($col))(?![.\w])"
            $patTable = [regex]"(?i)\b$([regex]::Escape($tbl))\b"

            # 컬럼 단독 참조 검증용: 파일 내 테이블명이 정확한 단어로 등장하는 라인 인덱스 목록
            $tblLineIdxs = @(for ($k = 0; $k -lt $lines.Count; $k++) {
                if ($patTable.IsMatch($lines[$k])) { $k }
            })

            for ($li = 0; $li -lt $lines.Count; $li++) {
                $line = $lines[$li]

                $isExact = $patExact.IsMatch($line)
                $isCol   = $patCol.IsMatch($line)

                if (-not ($isExact -or $isCol)) { continue }

                # 컬럼명 단독 참조일 경우: 대상 테이블명이 ±50행 내에 정확한 단어로 있어야 유효
                if ($isCol -and -not $isExact) {
                    $near = $tblLineIdxs | Where-Object { [Math]::Abs($_ - $li) -le 50 }
                    if (-not $near) { continue }
                }

                # 컨텍스트 설명 구성
                $clause = if ($ext -eq '.sql') {
                    Get-SqlClause  $lines $li
                } elseif ($ext -eq '.xml') {
                    Get-XmlStatementId $lines $li
                } else {
                    "파일 본문"
                }

                $location   = $clause
                $likeFlag   = Get-LikeFlag $lines $li $col
                $remarkPat  = if ($isExact) { $patExact } else { $patCol }
                $remark     = Get-Remark $line $remarkPat

                $rowNo++
                $results.Add([PSCustomObject]@{
                    No             = $rowNo
                    폴더명         = $folderLabel
                    객체또는파일명 = $objectName
                    라인번호       = ($li + 1)
                    위치설명       = $location
                    테이블명       = $tbl
                    컬럼명         = $col
                    LIKE검색       = $likeFlag
                    REMARK         = $remark
                })
            }
        }
    }
}

# ──────────────────────────────────────────────────────────────────────────────
# 4. CSV(탭 구분) 출력 – UTF-8 BOM (Excel 한글 호환)
# ──────────────────────────────────────────────────────────────────────────────
$header = "No.`t폴더명`t객체 또는 파일명`t라인 번호`t객체 내 해당 위치 설명`t테이블명`t컬럼명`tLIKE검색`tREMARK"

$body = @($results | ForEach-Object {
    "$($_.No)`t$($_.폴더명)`t$($_.객체또는파일명)`t$($_.라인번호)`t$($_.위치설명)`t$($_.테이블명)`t$($_.컬럼명)`t$($_.LIKE검색)`t$($_.REMARK)"
})

$outputLines = @($header) + $body

# UTF-8 BOM 인코딩으로 저장
$utf8Bom = New-Object System.Text.UTF8Encoding $true
[IO.File]::WriteAllLines($OutputFile, $outputLines, $utf8Bom)

Write-Host ""
Write-Host "=== 탐색 완료 ===" -ForegroundColor Cyan
Write-Host "총 $($results.Count)건 발견"
Write-Host "출력 파일: $OutputFile"
