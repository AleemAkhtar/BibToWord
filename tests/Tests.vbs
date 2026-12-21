' Test cases for BibToWord.vba.
' Run-Tests.ps1 puts the macro's functions (converted to VBScript) in front of this file and runs it
' with cscript. Arguments: <fixtures folder> <output folder>.
' Each case converts one fixture, checks the XML, and writes it to the output folder, where
' Run-Tests.ps1 picks it up to add it to a real Word document.

Dim passCount, failCount, fixturesDir, outDir, fso
passCount = 0
failCount = 0
fixturesDir = WScript.Arguments(0)
outDir = WScript.Arguments(1)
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

Sub WriteUtf8(path, text)
    Dim stream
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText text
    stream.SaveToFile path, 2
    stream.Close
End Sub

Sub Pass()
    passCount = passCount + 1
End Sub

Sub Fail(caseName, message)
    failCount = failCount + 1
    WScript.Echo "FAIL [" & caseName & "] " & message
End Sub

Sub AssertContains(caseName, xml, expected)
    If InStr(1, xml, expected, vbBinaryCompare) > 0 Then
        Pass
    Else
        Fail caseName, "expected to find: " & expected
    End If
End Sub

Sub AssertNotContains(caseName, xml, unexpected)
    If InStr(1, xml, unexpected, vbBinaryCompare) = 0 Then
        Pass
    Else
        Fail caseName, "did not expect: " & unexpected
    End If
End Sub

Sub AssertEqual(caseName, actual, expected)
    If actual = expected Then
        Pass
    Else
        Fail caseName, "expected [" & expected & "] but got [" & actual & "]"
    End If
End Sub

' Word accepts the source only if it is well-formed XML; check that with MSXML.
Sub AssertWellFormed(caseName, xml)
    Dim doc
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    doc.async = False
    If doc.loadXML("<b:Sources xmlns:b=""http://schemas.openxmlformats.org/officeDocument/2006/bibliography"">" & xml & "</b:Sources>") Then
        Pass
    Else
        Fail caseName, "XML is not well-formed: " & doc.parseError.reason
    End If
End Sub

' Converts a fixture the way the text box hands it over (CRLF line breaks), runs the
' common checks, saves the XML for the Word stage and returns it.
Function Convert(fixture, expectedTag)
    Dim text, xml, tag
    text = ReadUtf8(fixturesDir & "\" & fixture)
    text = Replace(Replace(text, vbCrLf, vbLf), vbLf, vbCrLf)
    On Error Resume Next
    xml = BibTexToSourceXml(text, tag)
    If Err.Number <> 0 Then
        Fail fixture, "conversion raised error " & Err.Number & ": " & Err.Description
        Err.Clear
        On Error GoTo 0
        Convert = ""
        Exit Function
    End If
    On Error GoTo 0
    If Left(xml, 10) <> "<b:Source>" Then Fail fixture, "conversion returned no source XML"
    AssertEqual fixture & " tag", Trim(tag), expectedTag
    AssertWellFormed fixture, xml
    WriteUtf8 outDir & "\" & fso.GetBaseName(fixture) & ".xml", xml
    Convert = xml
End Function

Dim x

' --- Baseline: entry types and fields the macro handled before these changes ---
x = Convert("article.bib", "smith2020deep")
AssertContains "article", x, "<b:SourceType>JournalArticle</b:SourceType>"
AssertContains "article", x, "<b:Title>Deep learning for things</b:Title>"
AssertContains "article", x, "<b:JournalName>Journal of Things</b:JournalName>"
AssertContains "article", x, "<b:Year>2020</b:Year>"
AssertContains "article", x, "<b:Volume>12</b:Volume>"
AssertContains "article", x, "<b:Number>3</b:Number>"
AssertContains "article", x, "<b:Publisher>Elsevier</b:Publisher>"
AssertContains "article", x, "<b:Last>Smith</b:Last><b:First>John</b:First><b:Middle>Adam</b:Middle>"
AssertContains "article", x, "<b:Last>Doe</b:Last><b:First>Jane</b:First>"

x = Convert("inproceedings.bib", "lee2019fast")
AssertContains "inproceedings", x, "<b:SourceType>ConferenceProceedings</b:SourceType>"
AssertContains "inproceedings", x, "<b:ConferenceName>Proceedings of the Conference on Speed</b:ConferenceName>"
AssertContains "inproceedings", x, "<b:Publisher>IEEE</b:Publisher>"

x = Convert("book.bib", "knuth1997art")
AssertContains "book", x, "<b:SourceType>BookSection</b:SourceType>"
AssertContains "book", x, "<b:Title>The Art of Computer Programming</b:Title>"
AssertContains "book", x, "<b:Last>Knuth</b:Last><b:First>Donald</b:First><b:Middle>E.</b:Middle>"

x = Convert("techreport.bib", "brown2018report")
AssertContains "techreport", x, "<b:SourceType>Report</b:SourceType>"
AssertContains "techreport", x, "<b:Institution>MIT</b:Institution>"

' --- URL and DOI ---
x = Convert("article_url_doi.bib", "garcia2021web")
AssertContains "url+doi", x, "<b:SourceType>JournalArticle</b:SourceType>"
AssertContains "url+doi", x, "<b:Title>Measuring the web</b:Title>"
AssertContains "url+doi", x, "<b:Year>2021</b:Year>"
AssertContains "url+doi", x, "<b:URL>https://www.example.com/paper?id=42</b:URL>"
AssertContains "url+doi", x, "<b:DOI>10.1145/3442381.3449792</b:DOI>"
AssertContains "url+doi", x, "<b:Last>Garcia</b:Last><b:First>Maria</b:First>"

x = Convert("misc_howpublished.bib", "pytorch2023docs")
AssertContains "howpublished", x, "<b:SourceType>Misc</b:SourceType>"
AssertContains "howpublished", x, "<b:URL>https://pytorch.org/docs/stable/index.html</b:URL>"
AssertNotContains "howpublished", x, "\url"

x = Convert("article_doi_only.bib", "chen2022graph")
AssertContains "doi only", x, "<b:DOI>10.1000/xyz123</b:DOI>"
AssertContains "doi only", x, "<b:Title>Graph things</b:Title>"
AssertNotContains "doi only", x, "<b:URL>"

AssertEqual "CleanDoi doi:", CleanDoi("doi:10.1/abc"), "10.1/abc"
AssertEqual "CleanDoi dx", CleanDoi("http://dx.doi.org/10.1/abc"), "10.1/abc"
AssertEqual "StripBibValue bare", StripBibValue(" 2020,"), "2020"
AssertEqual "StripBibValue quotes", StripBibValue("""Title"""), "Title"

' --- Access dates ---
Const YA = "<b:YearAccessed>"
Sub AssertDate(text, expected)
    AssertEqual "AccessedDateXml(" & text & ")", AccessedDateXml(text), expected
End Sub
AssertDate "2023-05-12", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed><b:DayAccessed>12</b:DayAccessed>"
AssertDate "2023-05", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "2023/11", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>November</b:MonthAccessed>"
AssertDate "May 2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "Sept. 2021", "<b:YearAccessed>2021</b:YearAccessed><b:MonthAccessed>September</b:MonthAccessed>"
AssertDate "12 May 2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed><b:DayAccessed>12</b:DayAccessed>"
AssertDate "March 3rd, 2022", "<b:YearAccessed>2022</b:YearAccessed><b:MonthAccessed>March</b:MonthAccessed><b:DayAccessed>3</b:DayAccessed>"
AssertDate "Jan 9, 2020", "<b:YearAccessed>2020</b:YearAccessed><b:MonthAccessed>January</b:MonthAccessed><b:DayAccessed>9</b:DayAccessed>"
AssertDate "12/05/2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed><b:DayAccessed>12</b:DayAccessed>"
AssertDate "05/31/2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed><b:DayAccessed>31</b:DayAccessed>"
AssertDate "05/2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "2019", "<b:YearAccessed>2019</b:YearAccessed>"
AssertDate "2023-13", "<b:YearAccessed>2023</b:YearAccessed>"
AssertDate "sometime", ""
AssertEqual "AccessedText none", AccessedText("Preprint"), ""
AssertEqual "AccessedText", AccessedText("Last accessed: 2023-05"), ": 2023-05"

x = Convert("misc_urldate.bib", "w3c2024html")
AssertContains "urldate", x, "<b:URL>https://html.spec.whatwg.org/</b:URL>"
AssertContains "urldate", x, "<b:YearAccessed>2024</b:YearAccessed><b:MonthAccessed>March</b:MonthAccessed><b:DayAccessed>15</b:DayAccessed>"

x = Convert("misc_wikipedia.bib", "wiki:bibtex")
AssertContains "wikipedia note", x, "<b:YearAccessed>2026</b:YearAccessed><b:MonthAccessed>December</b:MonthAccessed><b:DayAccessed>21</b:DayAccessed>"

x = Convert("article_accessed_month.bib", "ng2020month")
AssertContains "year+month", x, "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertNotContains "year+month", x, "<b:DayAccessed>"
AssertContains "year+month", x, "<b:Year>2020</b:Year>"

' --- Special characters / XML escaping ---
x = Convert("article_ampersand.bib", "khan2022ethics")
AssertContains "ampersand", x, "<b:JournalName>Computers &amp; Society</b:JournalName>"
AssertContains "ampersand", x, "<b:Publisher>John Wiley &amp; Sons</b:Publisher>"
AssertContains "ampersand", x, "&amp; data: a &lt; b &gt; c study at 100% scale</b:Title>"
AssertContains "ampersand", x, "<b:URL>https://example.org/search?q=ai&amp;page=2&amp;sort=new_date</b:URL>"
AssertContains "ampersand", x, "<b:DOI>10.1002/cs_2022.15</b:DOI>"
AssertNotContains "ampersand", x, "\&"

x = Convert("book_entities.bib", "ross2010html")
AssertContains "entities", x, "<b:Title>Tom &amp; Jerry: A History</b:Title>"
AssertContains "entities", x, "<b:Publisher>Simon &amp; Schuster</b:Publisher>"
AssertNotContains "entities", x, "&amp;amp;"

x = Convert("misc_wikipedia.bib", "wiki:bibtex")
AssertContains "wikipedia url", x, "<b:URL>https://en.wikipedia.org/w/index.php?title=BibTeX&amp;oldid=1</b:URL>"

AssertEqual "XmlEscape", XmlEscape("a & b < c > d"), "a &amp; b &lt; c &gt; d"

WScript.Echo passCount & " passed, " & failCount & " failed"
WScript.Quit failCount
