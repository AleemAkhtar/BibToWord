<#
.SYNOPSIS
    Tests BibToWord.vba without opening the VBA editor.

.DESCRIPTION
    1. Takes every function of BibToWord.vba except the form's button handler, turns it into
       VBScript (drops the "As <Type>" declarations) and runs Tests.vbs against it with cscript.
    2. With -Word, adds every source those tests produced to a new, hidden Word document,
       inserts a citation for it and checks that Word formats the citation. The document is
       closed without saving. Word's master source list (Sources.xml) is backed up first and
       restored if Word changed it.

.EXAMPLE
    .\tests\Run-Tests.ps1 -Word
#>
param(
    [switch]$Word
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$work = Join-Path ([IO.Path]::GetTempPath()) 'BibToWordTests'
$outDir = Join-Path $work 'out'
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
New-Item -ItemType Directory -Force $outDir | Out-Null

# --- VBA -> VBScript ---
$vba = [IO.File]::ReadAllText((Join-Path $root 'BibToWord.vba'))
# Drop the procedures that need Word (the button handler, AddSource, InsertCitations)
$vbs = [regex]::Replace($vba, '(?ms)^Private (Sub|Function) (CommandButton1_Click|AddSource|InsertCitations)\(.*?^End (Sub|Function)[ \t]*\r?$', '')
$vbs = [regex]::Replace($vbs, '(?m)^\s*(Option Explicit|Attribute .*)\s*$', '')
$vbs = [regex]::Replace($vbs, '(?m)\bDim (\w+)\(\)', 'Dim $1')
$vbs = [regex]::Replace($vbs, '\s+As\s+(String|Long|Integer|Boolean|Variant|Date|Double|Object)\b', '')
$tests = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Tests.vbs'))
$combined = Join-Path $work 'combined.vbs'
[IO.File]::WriteAllText($combined, $vbs + "`r`n" + $tests, [Text.Encoding]::Unicode)

Write-Host '== Parser tests (cscript) =='
& cscript.exe //nologo $combined (Join-Path $PSScriptRoot 'fixtures') $outDir
$failed = $LASTEXITCODE

# --- Word end-to-end ---
if ($Word) {
    Write-Host '== Word tests (Sources.Add + citation) =='
    $master = Join-Path $env:APPDATA 'Microsoft\Bibliography\Sources.xml'
    $backup = Join-Path $work 'Sources.backup.xml'
    if (Test-Path $master) { Copy-Item $master $backup }
    $storedDir = Join-Path $work 'stored'
    New-Item -ItemType Directory -Force $storedDir | Out-Null

    $app = New-Object -ComObject Word.Application
    $app.Visible = $false
    try {
        $doc = $app.Documents.Add()
        foreach ($file in Get-ChildItem $outDir -Filter *.xml) {
            $xml = [IO.File]::ReadAllText($file.FullName, [Text.Encoding]::UTF8)
            $ns = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography'
            $parsed = [xml]"<b:Sources xmlns:b=`"$ns`">$xml</b:Sources>"
            $tag = $parsed.Sources.Source.Tag
            try {
                $doc.Bibliography.Sources.Add($xml) | Out-Null
                $range = $doc.Content
                $range.Collapse(0)  # wdCollapseEnd
                $field = $doc.Fields.Add($range, 96, $tag, $false)  # wdFieldCitation
                $field.Update() | Out-Null
                $result = $field.Result.Text
                if ($result -match 'Invalid source' -or [string]::IsNullOrWhiteSpace($result)) {
                    Write-Host "FAIL [$($file.Name)] Word citation: '$result'"
                    $failed++
                } else {
                    Write-Host "ok   [$($file.Name)] $tag -> $result"
                }

                # Read the source back from Word: every simple field we generated must be stored as is
                $stored = $null
                foreach ($s in $doc.Bibliography.Sources) { if ($s.Tag -eq $tag) { $stored = $s } }
                [IO.File]::WriteAllText((Join-Path $storedDir $file.Name), $stored.XML, (New-Object Text.UTF8Encoding $false))
                $storedXml = [xml]$stored.XML
                $sm = New-Object Xml.XmlNamespaceManager($storedXml.NameTable)
                $sm.AddNamespace('b', $ns)
                foreach ($el in $parsed.Sources.Source.ChildNodes) {
                    if ($el.LocalName -eq 'Author' -or $el.LocalName -eq 'Tag') { continue }
                    $node = $storedXml.SelectSingleNode("//b:$($el.LocalName)", $sm)
                    if ($null -eq $node -or $node.InnerText -ne $el.InnerText) {
                        Write-Host "FAIL [$($file.Name)] Word did not keep $($el.LocalName) = '$($el.InnerText)' (got '$($node.InnerText)')"
                        $failed++
                    }
                }
                # Corporate authors and people, if any, must survive too
                foreach ($p in $parsed.SelectNodes('//*[local-name()="Last" or local-name()="Corporate"]')) {
                    if ($stored.XML.IndexOf('>' + [Security.SecurityElement]::Escape($p.InnerText) + '<') -lt 0) {
                        Write-Host "FAIL [$($file.Name)] Word did not keep author '$($p.InnerText)'"
                        $failed++
                    }
                }
            } catch {
                Write-Host "FAIL [$($file.Name)] Word refused the source: $($_.Exception.Message)"
                $failed++
            }
        }
        $doc.Saved = $true
        $doc.Close()

        # Several entries in one paste: the same Word calls as AddSource and InsertCitations in the
        # macro, with the cursor in the middle of existing text and then in a footnote. Citations must
        # come in the order of the entries, the cursor must end after them, and an entry that is
        # already a source must only be cited again.
        Write-Host '== Word test: several entries at the cursor =='
        function Add-SourceLikeMacro($doc, $xml) {
            $tag = ([regex]'<b:Tag>(.*?)</b:Tag>').Match($xml).Groups[1].Value
            foreach ($s in $doc.Bibliography.Sources) { if ($s.Tag -eq $tag) { return $tag } }
            $doc.Bibliography.Sources.Add($xml) | Out-Null
            return $tag
        }
        function Insert-CitationsLikeMacro($app, $tags) {
            $app.Selection.Collapse([ref]0)  # wdCollapseEnd
            $pos = $app.Selection.Start
            $before = $app.Selection.Range.StoryLength
            for ($i = $tags.Count - 1; $i -ge 0; $i--) {
                $t = $app.Selection.Range.Duplicate
                $t.SetRange($pos, $pos)
                $t.Fields.Add($t, 96, $tags[$i], $false) | Out-Null
            }
            $pos += $app.Selection.Range.StoryLength - $before
            $app.Selection.SetRange($pos, $pos)
        }
        $doc = $app.Documents.Add()
        $doc.Content.Text = 'Before  After'
        $doc.Range(7, 7).Select()
        $tags = @()
        foreach ($file in Get-ChildItem (Join-Path $outDir 'multi') -Filter *.xml | Sort-Object { [int]$_.BaseName }) {
            $tags += Add-SourceLikeMacro $doc ([IO.File]::ReadAllText($file.FullName, [Text.Encoding]::UTF8))
        }
        Insert-CitationsLikeMacro $app $tags
        $app.Selection.TypeText('|')  # shows where the cursor ended
        $doc.Fields.Update() | Out-Null
        $codes = @($doc.Fields | ForEach-Object { ($_.Code.Text.Trim() -split '\s+')[1] })
        $text = $doc.Content.Text.Trim()
        Write-Host "     $text"
        if (($codes -join '|') -ne ($tags -join '|')) { Write-Host "FAIL [multi] citations: $($codes -join ', ')"; $failed++ }
        if ($doc.Bibliography.Sources.Count -ne 3) { Write-Host "FAIL [multi] expected 3 sources, got $($doc.Bibliography.Sources.Count)"; $failed++ }
        if (-not ($text.StartsWith('Before (') -and $text.EndsWith(')| After'))) { Write-Host "FAIL [multi] citations or cursor not in place"; $failed++ }
        if ($text -match 'Invalid source') { Write-Host "FAIL [multi] invalid citation"; $failed++ }

        $note = $doc.Footnotes.Add($doc.Range(0, 0))
        $note.Range.Text = 'See  here'
        $r = $note.Range.Duplicate
        $r.SetRange($note.Range.Start + 4, $note.Range.Start + 4)
        $r.Select()
        Insert-CitationsLikeMacro $app @($tags[1], $tags[2])
        $app.Selection.TypeText('|')
        $noteText = $doc.Footnotes.Item(1).Range.Text
        Write-Host "     footnote: $noteText"
        if ($noteText -notmatch '^See \(National Water Authority, 2021\)\(Okafor & Lindqvist, 2019\)\| here$') { Write-Host "FAIL [multi] footnote"; $failed++ }
        $doc.Saved = $true
        $doc.Close()
    } finally {
        # Discard every test document first, so Quit never waits on a hidden "Save changes?" prompt
        foreach ($d in @($app.Documents)) { $d.Saved = $true }
        $app.Quit()
        [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
    }

    if ((Test-Path $backup) -and ((Get-FileHash $backup).Hash -ne (Get-FileHash $master).Hash)) {
        Copy-Item $backup $master -Force
        Write-Host 'Word changed the master source list; it has been restored.'
    }

    # Posting an entry again must find the source Word stored, so nothing new is added
    Write-Host '== Duplicate tests (IsSameSource on the XML Word stored) =='
    $dupTests = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'DuplicateTests.vbs'))
    $combined2 = Join-Path $work 'duplicates.vbs'
    [IO.File]::WriteAllText($combined2, $vbs + "`r`n" + $dupTests, [Text.Encoding]::Unicode)
    & cscript.exe //nologo $combined2 $outDir $storedDir
    $failed += $LASTEXITCODE
}

if ($failed -eq 0) { Write-Host 'ALL TESTS PASSED' } else { Write-Host "$failed FAILURE(S)" }
exit $failed
