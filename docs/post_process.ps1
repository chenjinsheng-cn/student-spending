# 报告后处理：插入/更新目录域
# 用法: powershell -File post_process.ps1 "C:\path\to\report.docx"
param(
    [Parameter(Mandatory = $true)][string]$DocPath
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

if (-not (Test-Path $DocPath)) {
    [Console]::WriteLine("文件不存在: $DocPath")
    exit 1
}

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

try {
    $d = $word.Documents.Open($DocPath)

    $tocPara = $null
    foreach ($p in $d.Paragraphs) {
        if ($p.Range.Text.Trim() -match '^目\s*录$') { $tocPara = $p; break }
    }

    if ($null -eq $tocPara) {
        [Console]::WriteLine("未找到「目录」标题，跳过")
    }
    elseif ($d.TablesOfContents.Count -gt 0) {
        $d.TablesOfContents.Item(1).Update()
        [Console]::WriteLine("目录已更新")
    }
    else {
        $rng = $tocPara.Range
        $rng.Collapse(0)
        $toc = $d.TablesOfContents.Add($rng, $true, 1, 3)
        Start-Sleep -Milliseconds 400
        $toc.Update()
        [Console]::WriteLine("目录已插入并更新")
    }

    $d.Save()
    [Console]::WriteLine("页数: $($d.ComputeStatistics(2))")
    $d.Close($true)
}
finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
