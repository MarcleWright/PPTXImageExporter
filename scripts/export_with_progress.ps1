param(
    [Parameter(Mandatory = $true)]
    [string]$PptxPath,
    [ValidateSet("all", "image", "video", "audio")]
    [string]$Kind = "all"
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$appDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$cliExe = Join-Path $appDir "PPTXMediaExporterCLI.exe"

if (-not (Test-Path -LiteralPath $cliExe)) {
    [System.Windows.Forms.MessageBox]::Show(
        "CLI executable not found:`n$cliExe",
        "PPTXMediaExporter",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
}

try {
    $resolvedPptx = (Resolve-Path -LiteralPath $PptxPath).Path
} catch {
    [System.Windows.Forms.MessageBox]::Show(
        "PPTX file not found:`n$PptxPath",
        "PPTXMediaExporter",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
}

$pptxItem = Get-Item -LiteralPath $resolvedPptx
$outputDir = Join-Path $pptxItem.DirectoryName ($pptxItem.BaseName + "_exported_media")

$stdoutPath = Join-Path $env:TEMP "pptx_export_stdout.log"
$stderrPath = Join-Path $env:TEMP "pptx_export_stderr.log"
$kindLabel = switch ($Kind) {
    "image" { "images" }
    "video" { "videos" }
    "audio" { "audio" }
    default { "all media" }
}

$startInfo = New-Object System.Diagnostics.ProcessStartInfo
$startInfo.FileName = $cliExe
$startInfo.Arguments = ('"' + $resolvedPptx + '" --kind ' + $Kind)
$startInfo.UseShellExecute = $false
$startInfo.RedirectStandardOutput = $true
$startInfo.RedirectStandardError = $true
$startInfo.CreateNoWindow = $true

$process = New-Object System.Diagnostics.Process
$process.StartInfo = $startInfo

$form = New-Object System.Windows.Forms.Form
$form.Text = "PPTXMediaExporter"
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.MinimizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(360, 96)
$form.TopMost = $true

$label = New-Object System.Windows.Forms.Label
$label.AutoSize = $false
$label.TextAlign = "MiddleLeft"
$label.Text = "Exporting $kindLabel, please wait..."
$label.Location = New-Object System.Drawing.Point(18, 14)
$label.Size = New-Object System.Drawing.Size(324, 20)

$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Style = "Marquee"
$progressBar.MarqueeAnimationSpeed = 30
$progressBar.Location = New-Object System.Drawing.Point(18, 42)
$progressBar.Size = New-Object System.Drawing.Size(324, 22)

$form.Controls.Add($label)
$form.Controls.Add($progressBar)

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 400

$timer.Add_Tick({
    if (-not $process.HasExited) {
        return
    }

    $timer.Stop()
    $stdout = $process.StandardOutput.ReadToEnd()
    $stderr = $process.StandardError.ReadToEnd()

    Set-Content -LiteralPath $stdoutPath -Value $stdout -Encoding UTF8
    Set-Content -LiteralPath $stderrPath -Value $stderr -Encoding UTF8

    if ($process.ExitCode -eq 0) {
        $form.Close()
        if (Test-Path -LiteralPath $outputDir) {
            Start-Process explorer.exe -ArgumentList "`"$outputDir`""
        }
        return
    }

    $form.Close()
    $message = if ([string]::IsNullOrWhiteSpace($stderr)) {
        "Export failed. Please check whether the PPTX file is valid."
    } else {
        $stderr.Trim()
    }

    [System.Windows.Forms.MessageBox]::Show(
        $message,
        "Export Failed",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
})

$form.Add_Shown({
    try {
        [void]$process.Start()
        $timer.Start()
    } catch {
        $form.Close()
        [System.Windows.Forms.MessageBox]::Show(
            "Unable to start CLI executable: $($_.Exception.Message)",
            "Export Failed",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
})

[void]$form.ShowDialog()
