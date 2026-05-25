param(
  [string]$InputPath,
  [string]$OutputPath,
  [switch]$NoClipboard,
  [switch]$DropTemplateComments
)

$ErrorActionPreference = "Stop"

function Get-InputText {
  param([string]$Path)

  if ($Path) {
    $resolved = Resolve-Path -LiteralPath $Path
    return [IO.File]::ReadAllText($resolved, [Text.Encoding]::UTF8)
  }

  $text = Get-Clipboard -Raw
  if ([string]::IsNullOrWhiteSpace($text)) {
    throw "Clipboard is empty. Copy the active TIA VB editor text first, or pass -InputPath."
  }

  return $text
}

function Get-SubDeclaration {
  param([string]$Text)

  $normalized = $Text -replace "`r`n", "`n"
  $lines = $normalized -split "`n", -1

  for ($i = 0; $i -lt $lines.Count; $i++) {
    $line = $lines[$i]
    if ($line -match '^\s*Sub\s+([^\s\(]+)\s*(\([^\r\n]*\))?\s*$') {
      return [pscustomobject]@{
        LineIndex = $i
        Name = $matches[1]
        Declaration = $line.Trim()
        Lines = $lines
      }
    }
  }

  throw "Cannot find a VB Sub declaration such as: Sub Create_SQL()"
}

function Get-EndSubIndex {
  param([string[]]$Lines, [int]$StartIndex)

  for ($i = $StartIndex + 1; $i -lt $Lines.Count; $i++) {
    if ($Lines[$i] -match '^\s*End\s+Sub\s*$') {
      return $i
    }
  }

  throw "Cannot find End Sub after the Sub declaration."
}

function Get-TemplateCommentLines {
  param([string[]]$Lines, [int]$SubIndex, [int]$EndIndex)

  $commentLines = New-Object System.Collections.Generic.List[string]

  for ($i = $SubIndex + 1; $i -lt $EndIndex; $i++) {
    $trimmed = $Lines[$i].Trim()
    if ($trimmed.Length -eq 0) {
      if ($commentLines.Count -gt 0) {
        $commentLines.Add("")
      }
      continue
    }
    if ($trimmed.StartsWith("'")) {
      $commentLines.Add($Lines[$i])
      continue
    }
  }

  while ($commentLines.Count -gt 0 -and $commentLines[$commentLines.Count - 1].Trim().Length -eq 0) {
    $commentLines.RemoveAt($commentLines.Count - 1)
  }

  return [string[]]$commentLines
}

function New-ExternalShellText {
  param(
    [string]$Declaration,
    [string]$ScriptName,
    [string[]]$CommentLines
  )

  $out = New-Object System.Collections.Generic.List[string]
  $out.Add($Declaration)

  if ($CommentLines -and $CommentLines.Count -gt 0) {
    foreach ($line in $CommentLines) {
      $out.Add($line)
    }
    $out.Add("")
  } else {
    $out.Add("")
  }

  $out.Add("Dim scriptCode")
  $out.Add("LoadExternalVBS ""$ScriptName"", scriptCode")
  $out.Add("If Len(scriptCode) > 0 Then Execute scriptCode")
  $out.Add("")
  $out.Add("End Sub")

  return ($out -join "`r`n")
}

$inputText = Get-InputText -Path $InputPath
$sub = Get-SubDeclaration -Text $inputText
$endIndex = Get-EndSubIndex -Lines $sub.Lines -StartIndex $sub.LineIndex

$comments = @()
if (-not $DropTemplateComments) {
  $comments = Get-TemplateCommentLines -Lines $sub.Lines -SubIndex $sub.LineIndex -EndIndex $endIndex
}

$shellText = New-ExternalShellText -Declaration $sub.Declaration -ScriptName $sub.Name -CommentLines $comments

if ($OutputPath) {
  $parent = Split-Path -Parent $OutputPath
  if ($parent -and -not (Test-Path -LiteralPath $parent)) {
    New-Item -ItemType Directory -Force -Path $parent | Out-Null
  }
  [IO.File]::WriteAllText($OutputPath, $shellText, [Text.Encoding]::UTF8)
}

if (-not $NoClipboard) {
  Set-Clipboard -Value $shellText
}

Write-Output "SCRIPT_NAME=$($sub.Name)"
Write-Output "SUB_LINE=$($sub.LineIndex + 1)"
Write-Output "END_LINE=$($endIndex + 1)"
Write-Output "COMMENT_LINES=$($comments.Count)"
if ($OutputPath) {
  Write-Output "OUTPUT=$OutputPath"
}
if (-not $NoClipboard) {
  Write-Output "CLIPBOARD=updated"
}
