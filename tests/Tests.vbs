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
    AssertNotContains fixture, xml, "DayAccessed"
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
AssertContains "inproceedings", x, "<b:Pages>1-10</b:Pages>"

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
AssertDate "2023-05-12", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "2023-05", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "2023/11", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>November</b:MonthAccessed>"
AssertDate "May 2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "Sept. 2021", "<b:YearAccessed>2021</b:YearAccessed><b:MonthAccessed>September</b:MonthAccessed>"
AssertDate "12 May 2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "March 3rd, 2022", "<b:YearAccessed>2022</b:YearAccessed><b:MonthAccessed>March</b:MonthAccessed>"
AssertDate "Jan 9, 2020", "<b:YearAccessed>2020</b:YearAccessed><b:MonthAccessed>January</b:MonthAccessed>"
AssertDate "12/05/2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "05/31/2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "05/2023", "<b:YearAccessed>2023</b:YearAccessed><b:MonthAccessed>May</b:MonthAccessed>"
AssertDate "2019", "<b:YearAccessed>2019</b:YearAccessed>"
AssertDate "2023-13", "<b:YearAccessed>2023</b:YearAccessed>"
AssertDate "sometime", ""
AssertEqual "AccessedText none", AccessedText("Preprint"), ""
AssertEqual "AccessedText", AccessedText("Last accessed: 2023-05"), ": 2023-05"

x = Convert("misc_urldate.bib", "w3c2024html")
AssertContains "urldate", x, "<b:URL>https://html.spec.whatwg.org/</b:URL>"
AssertContains "urldate", x, "<b:YearAccessed>2024</b:YearAccessed><b:MonthAccessed>March</b:MonthAccessed>"
AssertNotContains "urldate", x, "<b:DayAccessed>"

x = Convert("misc_wikipedia.bib", "wiki:bibtex")
AssertContains "wikipedia note", x, "<b:YearAccessed>2026</b:YearAccessed><b:MonthAccessed>December</b:MonthAccessed>"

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

' --- LaTeX accents and other languages ---
' U("M\u00fcller") -> Müller, so expected values can be written in plain ASCII here
Function U(s)
    Dim r, i
    r = ""
    i = 1
    Do While i <= Len(s)
        If Mid(s, i, 2) = "\u" Then
            r = r & ChrW(CLng("&H" & Mid(s, i + 2, 4)))
            i = i + 6
        Else
            r = r & Mid(s, i, 1)
            i = i + 1
        End If
    Loop
    U = r
End Function

x = Convert("article_german.bib", "mueller2019groesse")
AssertContains "german", x, U("<b:Title>\u00dcber die Gr\u00f6\u00dfe von B\u00e4umen</b:Title>")
AssertContains "german", x, U("<b:Last>M\u00fcller</b:Last><b:First>J\u00f6rg</b:First>")
AssertContains "german", x, U("<b:Last>Stra\u00dfer</b:Last><b:First>Hans-Peter</b:First>")
AssertContains "german", x, U("<b:Last>Schr\u00f6der</b:Last><b:First>Gerhard</b:First>")
AssertContains "german", x, U("<b:JournalName>Zeitschrift f\u00fcr Informatik</b:JournalName>")
AssertContains "german", x, "<b:Pages>45-67</b:Pages>"
AssertNotContains "german", x, "\"
AssertNotContains "german", x, "{"

x = Convert("inproceedings_french_italian.bib", "francois2018ete")
AssertContains "french", x, U("<b:Title>L'\u00e9t\u00e9 \u00e0 Montr\u00e9al: na\u00efve approaches</b:Title>")
AssertContains "french", x, U("<b:Last>Fran\u00e7ois</b:Last><b:First>Ren\u00e9</b:First>")
AssertContains "french", x, U("<b:Last>Ga\u00e8tan</b:Last><b:First>\u00c9lodie</b:First>")
AssertContains "italian", x, U("<b:Last>Nicol\u00f2</b:Last><b:First>Lucia</b:First>")
AssertContains "italian", x, U("<b:Publisher>Universit\u00e0 di Bologna</b:Publisher>")
AssertContains "french", x, U("<b:ConferenceName>Actes de la Conf\u00e9rence</b:ConferenceName>")

x = Convert("misc_european.bib", "nunez2020mix")
AssertContains "european", x, U("<b:Title>Ca\u00e7a, Emphasis \u2014 bold and Bj\u00f8rn's \u201cquotes\u201d</b:Title>")
AssertContains "spanish", x, U("<b:Last>Nu\u00f1ez</b:Last><b:First>Jos\u00e9</b:First>")
AssertContains "danish", x, U("<b:Last>\u00d8stergaard</b:Last><b:First>S\u00f8ren</b:First>")
AssertContains "polish", x, U("<b:Last>\u0141ukasiewicz</b:Last><b:First>Pawe\u0142</b:First>")
AssertContains "czech", x, U("<b:Last>Dvo\u0159\u00e1k</b:Last><b:First>Anton\u00edn</b:First>")
AssertContains "hungarian", x, U("<b:Last>Erd\u0151s</b:Last><b:First>P\u00e1l</b:First>")

x = Convert("article_unicode.bib", "mueller2021utf")
AssertContains "unicode as is", x, U("<b:Title>Gr\u00f6\u00dfe und \u00dcbermut</b:Title>")
AssertContains "unicode as is", x, U("<b:Last>M\u00fcller</b:Last><b:First>J\u00f6rg</b:First>")
AssertContains "unicode as is", x, U("<b:JournalName>Caf\u00e9 Soci\u00e9t\u00e9</b:JournalName>")

x = Convert("misc_corporate.bib", "who2021report")
AssertContains "corporate", x, "<b:Author><b:Author><b:Corporate>World Health Organization</b:Corporate></b:Author></b:Author>"
AssertNotContains "corporate", x, "<b:NameList>"

x = Convert("misc_corporate_mixed.bib", "jj2020mixed")
AssertContains "corporate mixed", x, "<b:Person><b:Last>Smith</b:Last><b:First>John</b:First></b:Person><b:Person><b:Last>Johnson and Johnson</b:Last></b:Person>"

x = Convert("misc_wikipedia.bib", "wiki:bibtex")
AssertContains "wikipedia", x, "<b:Corporate>Wikipedia contributors</b:Corporate>"
AssertContains "wikipedia", x, U("<b:Title>BibTeX \u2014 Wikipedia, The Free Encyclopedia</b:Title>")

x = Convert("article.bib", "smith2020deep")
AssertContains "article pages", x, "<b:Pages>45-67</b:Pages>"

AssertEqual "LatexToText umlauts", LatexToText("{\""a}\""o\""{u}{\""{A}}"), U("\u00e4\u00f6\u00fc\u00c4")
AssertEqual "LatexToText ss space", LatexToText("Stra\ss e"), U("Stra\u00dfe")
AssertEqual "LatexToText cedilla space", LatexToText("Fran\c cois"), U("Fran\u00e7ois")
AssertEqual "LatexToText dotless i", LatexToText("\'\i"), U("\u00ed")
AssertEqual "LatexToText combining fallback", LatexToText("\~{e}"), U("e\u0303")
AssertEqual "LatexToText unknown command", LatexToText("\LaTeX{} rocks"), "LaTeX rocks"
AssertEqual "LatexToText escapes", LatexToText("50\% \& \_x \{y\}"), "50% & _x {y}"
AssertEqual "LatexToText title en dash kept", LatexToText("Smith--Waterman"), U("Smith\u2013Waterman")

' --- Web site from a URL alone ---
Dim today, tag1, tag2, tag3
today = DateSerial(2026, 12, 21)

' Converts a URL the way the button does and saves the XML for the Word stage
Function ConvertUrl(caseName, url, ByRef tag)
    Dim xml
    If Not IsWebAddress(url) Then Fail caseName, "not recognised as a web address: " & url
    xml = UrlToSourceXml(url, today, tag)
    AssertWellFormed caseName, xml
    WriteUtf8 outDir & "\url_" & caseName & ".xml", xml
    ConvertUrl = xml
End Function

x = ConvertUrl("gfg", "https://www.geeksforgeeks.org/python-list-comprehension/", tag1)
AssertContains "gfg", x, "<b:SourceType>InternetSite</b:SourceType>"
AssertContains "gfg", x, "<b:URL>https://www.geeksforgeeks.org/python-list-comprehension/</b:URL>"
AssertContains "gfg", x, "<b:InternetSiteTitle>geeksforgeeks.org</b:InternetSiteTitle>"
AssertContains "gfg", x, "<b:Author><b:Author><b:Corporate>geeksforgeeks.org</b:Corporate></b:Author></b:Author>"
AssertContains "gfg", x, "<b:Year>2026</b:Year>"
AssertContains "gfg", x, "<b:YearAccessed>2026</b:YearAccessed><b:MonthAccessed>December</b:MonthAccessed>"
AssertNotContains "gfg", x, "<b:DayAccessed>"
AssertEqual "gfg tag prefix", Left(tag1, 21), "geeksforgeeksorg2026-"

x = ConvertUrl("python", "https://docs.python.org/3/library/re.html?highlight=match&x=1#re.match" & vbCrLf, tag2)
AssertContains "python", x, "<b:InternetSiteTitle>python.org</b:InternetSiteTitle>"
AssertContains "python", x, "<b:Corporate>python.org</b:Corporate>"
AssertContains "python", x, "<b:URL>https://docs.python.org/3/library/re.html?highlight=match&amp;x=1#re.match</b:URL>"

x = ConvertUrl("bbc", "www.bbc.co.uk/news/technology", tag3)
AssertContains "bbc", x, "<b:InternetSiteTitle>bbc.co.uk</b:InternetSiteTitle>"

x = ConvertUrl("bare", "  stackoverflow.com/questions/123  ", tag3)
AssertContains "bare", x, "<b:InternetSiteTitle>stackoverflow.com</b:InternetSiteTitle>"
AssertContains "bare", x, "<b:URL>stackoverflow.com/questions/123</b:URL>"

' Same page -> same tag; other page of the same site -> other tag
UrlToSourceXml "https://www.geeksforgeeks.org/python-list-comprehension/", today, tag2
AssertEqual "same url same tag", tag2, tag1
UrlToSourceXml "https://www.geeksforgeeks.org/binary-search/", today, tag2
AssertEqual "other page other tag", (tag2 <> tag1), True

AssertEqual "SiteNameOf port+user", SiteNameOf("http://user@Blog.Example.COM:8080/a"), "example.com"
AssertEqual "SiteNameOf deep", SiteNameOf("https://a.b.c.medium.com/x"), "medium.com"
AssertEqual "SiteNameOf edu.pk", SiteNameOf("https://www.qau.edu.pk/"), "qau.edu.pk"
AssertEqual "SiteNameOf .io", SiteNameOf("https://github.io"), "github.io"
AssertEqual "SiteNameOf ip", SiteNameOf("http://192.168.1.10/admin"), "192.168.1.10"
AssertEqual "IsWebAddress bibtex", IsWebAddress("@misc{a," & vbCrLf & "url={https://x.org}" & vbCrLf & "}"), False
AssertEqual "IsWebAddress text", IsWebAddress("hello world"), False
AssertEqual "IsWebAddress word", IsWebAddress("hello"), False
AssertEqual "IsWebAddress http", IsWebAddress("HTTP://x.org"), True

' --- Year must be a real 4-digit year ---
x = Convert("misc_no_date.bib", "doe_nd_guide")
AssertNotContains "n.d.", x, "<b:Year>"
AssertContains "n.d.", x, "<b:Title>A guide without a date</b:Title>"
x = Convert("misc_nda.bib", "roe_nda_notes")
AssertNotContains "n.d.a", x, "<b:Year>"
AssertEqual "IsFourDigitYear 2021", IsFourDigitYear("2021"), True
AssertEqual "IsFourDigitYear spaces", IsFourDigitYear(" 1999 "), True
AssertEqual "IsFourDigitYear n.d.", IsFourDigitYear("n.d."), False
AssertEqual "IsFourDigitYear 2020a", IsFourDigitYear("2020a"), False
AssertEqual "IsFourDigitYear 1e10", IsFourDigitYear("1e10"), False
AssertEqual "IsFourDigitYear 99", IsFourDigitYear("99"), False
AssertEqual "IsFourDigitYear empty", IsFourDigitYear(""), False

' --- Several entries in one paste ---
Dim entries, multiTags(3), i, multiDir, multiText
multiDir = outDir & "\multi"
If Not fso.FolderExists(multiDir) Then fso.CreateFolder multiDir
multiText = ReadUtf8(fixturesDir & "\multi.bib")
entries = SplitBibEntries(multiText)
AssertEqual "multi count", UBound(entries) + 1, 4
If UBound(entries) = 3 Then
    For i = 0 To 3
        x = BibTexToSourceXml(entries(i), multiTags(i))
        AssertWellFormed "multi " & i, x
        AssertNotContains "multi " & i, x, "DayAccessed"
        WriteUtf8 multiDir & "\" & (i + 1) & ".xml", x
        If i = 0 Then
            AssertContains "multi 1", x, "<b:Pages>101-120</b:Pages>"
            AssertContains "multi 1", x, "<b:DOI>10.9999/jag.1998.12.3.101</b:DOI>"
            AssertContains "multi 1", x, "<b:URL>https://www.example.edu/~hartley/trees1998.pdf</b:URL>"
            AssertNotContains "multi 1", x, "stray"
        ElseIf i = 1 Then
            AssertContains "multi 2", x, "<b:SourceType>Report</b:SourceType>"
            AssertContains "multi 2", x, "<b:Corporate>National Water Authority</b:Corporate>"
            AssertContains "multi 2", x, "<b:URL>https://www.example.gov/files/2021-11/Rainwater%20Handbook_Final.pdf</b:URL>"
            AssertContains "multi 2", x, "<b:YearAccessed>2025</b:YearAccessed><b:MonthAccessed>August</b:MonthAccessed>"
            AssertNotContains "multi 2", x, "stray"
        ElseIf i = 2 Then
            AssertContains "multi 3", x, "<b:Last>Okafor</b:Last><b:First>Chidi</b:First><b:Middle>B.</b:Middle>"
            AssertContains "multi 3", x, "<b:Last>Lindqvist</b:Last><b:First>Maja</b:First><b:Middle>E.</b:Middle>"
            AssertContains "multi 3", x, "<b:Title>Composting at scale: a systematic review</b:Title>"
        End If
    Next
    AssertEqual "multi tags", multiTags(0) & "|" & multiTags(1) & "|" & multiTags(2) & "|" & multiTags(3), _
                "hartley1998trees|nwa2021water|okafor2019review|hartley1998trees"
End If

' A single entry (with blank lines around it) is still one entry; nothing is no entry
AssertEqual "single entry", UBound(SplitBibEntries(vbCrLf & ReadUtf8(fixturesDir & "\article.bib") & vbCrLf)) + 1, 1
AssertEqual "no entry", UBound(SplitBibEntries("   ")) + 1, 0
AssertEqual "only comment", UBound(SplitBibEntries("@comment{nothing}")) + 1, 0
AssertEqual "LF line breaks", UBound(SplitBibEntries(Replace(multiText, vbCrLf, vbLf))) + 1, 4

WScript.Echo passCount & " passed, " & failCount & " failed"
WScript.Quit failCount
