' Checks IsSameSource against the XML Word itself stored for each test source.
' Run-Tests.ps1 -Word runs this after the Word stage. Arguments: <output folder> <stored folder>.

Dim passCount, failCount, fso, outDir, storedDir, file, newXml, storedXml, laterTag, laterXml
passCount = 0
failCount = 0
outDir = WScript.Arguments(0)
storedDir = WScript.Arguments(1)
Set fso = CreateObject("Scripting.FileSystemObject")

Function ReadUtf8(path)
    Dim stream
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile path
    ReadUtf8 = stream.ReadText
    stream.Close
End Function

Sub Check(caseName, ok)
    If ok Then
        passCount = passCount + 1
    Else
        failCount = failCount + 1
        WScript.Echo "FAIL [" & caseName & "]"
    End If
End Sub

Function TagOf(xml)
    TagOf = XmlElementText(xml, "Tag")
End Function

For Each file In fso.GetFolder(outDir).Files
    If LCase(fso.GetExtensionName(file.Name)) = "xml" Then
        newXml = ReadUtf8(file.Path)
        storedXml = ReadUtf8(storedDir & "\" & file.Name)
        ' Posting the same entry again matches what Word stored
        Check file.Name & " matches itself in Word", IsSameSource(TagOf(storedXml), storedXml, TagOf(newXml), newXml)
    End If
Next

' The same page posted a year later has another tag but must still match the stored source
storedXml = ReadUtf8(storedDir & "\url_gfg.xml")
laterXml = UrlToSourceXml("https://www.geeksforgeeks.org/python-list-comprehension/", DateSerial(2027, 3, 1), laterTag)
Check "later year has another tag", laterTag <> TagOf(storedXml)
Check "later year same url matches", IsSameSource(TagOf(storedXml), storedXml, laterTag, laterXml)

' Another page of the same site, and a different BibTeX entry, must not match
laterXml = UrlToSourceXml("https://www.geeksforgeeks.org/binary-search/", DateSerial(2026, 12, 21), laterTag)
Check "other page no match", Not IsSameSource(TagOf(storedXml), storedXml, laterTag, laterXml)
newXml = ReadUtf8(storedDir & "\article.xml")
Check "other entry no match", Not IsSameSource(TagOf(storedXml), storedXml, TagOf(newXml), newXml)
' BibTeX entries are matched by tag only, even when they share a URL
Check "bibtex same url other tag", Not IsSameSource("a1", "<b:Source><b:Tag>a1</b:Tag><b:SourceType>Misc</b:SourceType><b:URL>u</b:URL></b:Source>", _
                                                    "a2", "<b:Source><b:Tag>a2</b:Tag><b:SourceType>Misc</b:SourceType><b:URL>u</b:URL></b:Source>")

WScript.Echo passCount & " passed, " & failCount & " failed"
WScript.Quit failCount
