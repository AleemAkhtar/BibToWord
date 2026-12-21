' This VBA macro reads BibTeX formatted references from a text field, processes the input,
' and converts it into XML format to add it as a source in Word's bibliography.
' The macro handles different BibTeX entry types (e.g., @book, @article) and extracts key fields 
' like title, year, volume, pages, and author. It processes multiple authors and splits them 
' into first, last, and middle names. Finally, it adds the XML source to the document's bibliography 
' and inserts a citation at the current selection.
'
' It also reads URL, DOI and the last access date (urldate, accessed, note = {Accessed ...}),
' escapes special characters such as & for XML, and turns LaTeX accents ({\"u}, \'e, {\ss}, ...)
' into real letters. If the text field holds only a web address, a web site source is created
' from it (site name, corporate author, current year and access date). Several BibTeX entries
' pasted at once (e.g. a whole .bib file) are all added, each with its own citation.
' See CHANGELOG.md for details and tests\Run-Tests.ps1 for the tests.
'
' Current code limitations:
'    - One field per line: a field value that spans several lines is not read
'    - Author names must be written "Last, First Middle"
' Please feel free to update and improve the code. :)
'
' Author: Aleem Akhtar
' Version: 2.0.0


Private Sub CommandButton1_Click()
    Dim bibTag As String
    Dim xml As String
    Dim entries As Variant
    Dim tags() As String
    Dim i As Long

    ' Convert the text field into Word sources: a web address becomes a web site source,
    ' anything else is read as one or more BibTeX entries (e.g. a whole .bib file)
    If (IsWebAddress(xmlSource.Text)) Then
        ReDim tags(0)
        xml = UrlToSourceXml(xmlSource.Text, Date, bibTag)
        tags(0) = AddSource(xml, bibTag)
    Else
        entries = SplitBibEntries(xmlSource.Text)
        If (UBound(entries) < 0) Then
            MsgBox "No BibTeX entry or web address found.", vbExclamation
            Exit Sub
        End If
        ReDim tags(UBound(entries))
        For i = 0 To UBound(entries)
            xml = BibTexToSourceXml(entries(i), bibTag)
            tags(i) = AddSource(xml, bibTag)
        Next
    End If

    ' One citation per entry at the cursor, in the order of the entries
    InsertCitations tags

    ' Unload the form to close it
    Unload Me
End Sub


' Adds a source to the active document's bibliography and returns the tag to cite.
' If the source is already there (Word refuses a second source with the same tag), nothing new
' is added and the tag of the source that is already in the document is returned.
Private Function AddSource(ByVal xml As String, ByVal bibTag As String) As String
    Dim existing As Object

    ' Output the generated XML for debugging purposes
    Debug.Print vbCrLf
    Debug.Print xml

    For Each existing In ActiveDocument.Bibliography.Sources
        If (IsSameSource(existing.Tag, existing.XML, bibTag, xml)) Then
            AddSource = existing.Tag
            Exit Function
        End If
    Next
    ActiveDocument.Bibliography.Sources.Add xml
    AddSource = bibTag
End Function


' Inserts one citation per tag at the cursor, in order, and puts the cursor after them.
' Word does not insert a field right after another field, so the citations are inserted at the
' cursor from last to first: each new one goes in front of those already inserted.
' Works in the main text as well as in footnotes, tables and text boxes.
Private Sub InsertCitations(tags() As String)
    Dim position As Long
    Dim lengthBefore As Long
    Dim target As Object
    Dim i As Long

    Selection.Collapse wdCollapseEnd
    position = Selection.Start
    lengthBefore = Selection.Range.StoryLength
    For i = UBound(tags) To LBound(tags) Step -1
        Set target = Selection.Range.Duplicate
        target.SetRange position, position
        target.Fields.Add target, wdFieldCitation, tags(i)
    Next

    ' Put the cursor right after the last citation
    position = position + (Selection.Range.StoryLength - lengthBefore)
    Selection.SetRange position, position
End Sub


' Converts one BibTeX entry into the XML of a Word bibliography source.
' The entry's citation key is returned through bibTag.
' This function does not touch Word, so it can be tested on its own (see tests\).
Public Function BibTexToSourceXml(ByVal strXml As String, ByRef bibTag As String) As String
    Dim strLine() As String

    ' Split the XML content by line breaks into an array
    ' (accept Windows, Unix and old Mac line breaks alike)
    strLine = Split(Replace(Replace(strXml, vbCrLf, vbLf), vbCr, vbLf), vbLf)

    ' Extract the BibTeX type (e.g., @book, @article) and tag from the first line
    Dim category() As String
    category = Split(strLine(0), "{")
    Dim bibType As String
    bibType = LCase(Trim(category(0))) ' @Article, @ARTICLE and @article are the same type
    bibTag = category(1)
    Dim key As String
    Dim value As String
    Dim accessedXml As String
    
    ' Initialize the XML string for the bibliography source
    Dim xml As String
    xml = "<b:Source>"
    
    ' Remove the closing curly brace from the bibTag and add it to XML
    bibTag = Trim(Left(bibTag, Len(bibTag) - 1))
    xml = xml & "<b:Tag>" & XmlEscape(bibTag) & "</b:Tag>"
    
    ' Map BibTeX types to corresponding source types in XML
    If (bibType = "@inproceedings") Then
        xml = xml & "<b:SourceType>ConferenceProceedings</b:SourceType>"
    ElseIf (bibType = "@book") Then
        xml = xml & "<b:SourceType>BookSection</b:SourceType>"
    ElseIf (bibType = "@article") Then
        xml = xml & "<b:SourceType>JournalArticle</b:SourceType>"
    ElseIf (bibType = "@misc") Then
        xml = xml & "<b:SourceType>Misc</b:SourceType>"
    ElseIf (bibType = "@techreport") Then
        xml = xml & "<b:SourceType>Report</b:SourceType>"
    Else
        xml = xml & "<b:SourceType>Misc</b:SourceType>"
    End If

    ' Loop through each line of the input, process it, and add to the XML string
    For Each line In strLine
        
        ' Trim leading/trailing spaces from each line
        line = Trim(line)
        
        ' Remove trailing commas except for the last line
        If (Right(line, 1) = ",") Then
            line = Left(line, Len(line) - 1)
        End If
        
        ' Split each line into a key-value pair at the first '=' only:
        ' values such as URLs can contain '=' themselves
        Dim equalsAt As Long
        equalsAt = InStr(line, "=")

        ' Check if we have a valid key-value pair
        If (equalsAt > 1) Then
            key = LCase(Trim(Left(line, equalsAt - 1))) ' Convert the key to lowercase
            value = StripBibValue(Mid(line, equalsAt + 1)) ' Remove braces or quotes around the value

            ' Web sources often give their link as howpublished = {\url{...}}
            If (key = "howpublished" And InStr(value, "\url{") > 0) Then
                key = "url"
                value = ExtractLatexUrl(value)
            End If

            ' Make the value safe for XML: \& becomes &, and & < > are escaped as &amp; &lt; &gt;.
            ' Links are kept as they are apart from that; other text is converted from LaTeX.
            ' Authors are converted name by name in AuthorXml, as braces there mark corporate authors.
            If (key = "author") Then
                ' left as it is
            ElseIf (key = "url" Or key = "doi") Then
                value = XmlEscape(LatexSpecialChars(value))
            Else
                value = XmlEscape(LatexToText(value))
            End If

            ' Map BibTeX keys to corresponding XML fields
            If (key = "url") Then
                xml = xml & ("<b:URL>" & value & "</b:URL>")
            ElseIf (key = "doi") Then
                xml = xml & ("<b:DOI>" & CleanDoi(value) & "</b:DOI>")
            ElseIf (key = "urldate" Or key = "accessed" Or key = "accessdate" Or key = "access-date" Or _
                    key = "lastaccessed" Or key = "last-accessed" Or key = "visited") Then
                ' Last access date; only the first one found is used
                If (accessedXml = "") Then
                    accessedXml = AccessedDateXml(value)
                    xml = xml & accessedXml
                End If
            ElseIf (key = "note" And AccessedText(value) <> "") Then
                ' e.g. note = {Accessed: 2023-05-12} or note = "[Online; accessed 12-May-2023]"
                If (accessedXml = "") Then
                    accessedXml = AccessedDateXml(AccessedText(value))
                    xml = xml & accessedXml
                End If
            ElseIf (key = "title") Then
                xml = xml & ("<b:Title>" & value & "</b:Title>")
            ElseIf (key = "year") Then
                ' Only a real year (4 digits); "n.d.", "n.d.a", "in press" etc. are left out so Word
                ' shows its own text for a missing year
                If (IsFourDigitYear(value)) Then xml = xml & ("<b:Year>" & value & "</b:Year>")
            ElseIf (key = "volume") Then
                xml = xml & ("<b:Volume>" & value & "</b:Volume>")
            ElseIf (key = "booktitle" And bibType = "@inproceedings") Then
                xml = xml & ("<b:ConferenceName>" & value & "</b:ConferenceName>")
            ElseIf (key = "booktitle") Then
                xml = xml & ("<b:BookTitle>" & value & "</b:BookTitle>")
            ElseIf (key = "pages") Then
                ' Page ranges use a plain hyphen: 45--67 -> 45-67 (not an en dash)
                value = Replace(Replace(value, ChrW(&H2013), "-"), ChrW(&H2014), "-")
                xml = xml & ("<b:Pages>" & value & "</b:Pages>")
            ElseIf (key = "number") Then
                xml = xml & ("<b:Number>" & value & "</b:Number>")
            ElseIf (key = "journal") Then
                xml = xml & ("<b:JournalName>" & value & "</b:JournalName>")
            ElseIf (key = "publisher") Then
                xml = xml & ("<b:Publisher>" & value & "</b:Publisher>")
            ElseIf (key = "organization") Then
                xml = xml & ("<b:Publisher>" & value & "</b:Publisher>")
            ElseIf (key = "institution") Then
                xml = xml & ("<b:Institution>" & value & "</b:Institution>")
            ElseIf (key = "author") Then
                xml = xml & AuthorXml(value)
            End If
        End If
    Next

    ' Close the source XML block
    xml = xml & ("</b:Source>")

    BibTexToSourceXml = xml
End Function


' Removes the trailing comma and the braces or quotes around a BibTeX field value:
' {Some title} -> Some title, "Some title" -> Some title, 2020 -> 2020
Private Function StripBibValue(ByVal value As String) As String
    value = Trim(value)
    If (Right(value, 1) = ",") Then value = Trim(Left(value, Len(value) - 1))
    If (Len(value) >= 2) Then
        If (Left(value, 1) = "{" And Right(value, 1) = "}") Or _
           (Left(value, 1) = """" And Right(value, 1) = """") Then
            value = Mid(value, 2, Len(value) - 2)
        End If
    End If
    StripBibValue = Trim(value)
End Function


' Returns the link inside \url{...}, e.g. from howpublished = {\url{https://example.com}}
Private Function ExtractLatexUrl(ByVal value As String) As String
    Dim startAt As Long
    Dim endAt As Long
    startAt = InStr(value, "\url{")
    If (startAt = 0) Then
        ExtractLatexUrl = Trim(value)
        Exit Function
    End If
    startAt = startAt + Len("\url{")
    endAt = InStr(startAt, value, "}")
    If (endAt = 0) Then endAt = Len(value) + 1
    ExtractLatexUrl = Trim(Mid(value, startAt, endAt - startAt))
End Function


' Word expects a bare DOI (10.xxxx/...), so drop resolver prefixes such as https://doi.org/ or doi:
Private Function CleanDoi(ByVal value As String) As String
    Dim prefixes As Variant
    Dim prefix As Variant
    value = Trim(value)
    prefixes = Array("https://doi.org/", "http://doi.org/", "https://dx.doi.org/", "http://dx.doi.org/", "doi:")
    For Each prefix In prefixes
        If (LCase(Left(value, Len(prefix))) = prefix) Then
            value = Trim(Mid(value, Len(prefix) + 1))
            Exit For
        End If
    Next
    CleanDoi = value
End Function


' Returns the part of a note after "accessed" or "visited" (e.g. "Accessed: 2023-05" -> ": 2023-05"),
' or "" if the note says nothing about an access date.
Private Function AccessedText(ByVal note As String) As String
    Dim keywords As Variant
    Dim keyword As Variant
    Dim foundAt As Long
    keywords = Array("accessed", "visited")
    AccessedText = ""
    For Each keyword In keywords
        foundAt = InStr(LCase(note), keyword)
        If (foundAt > 0) Then
            AccessedText = Mid(note, foundAt + Len(keyword))
            Exit Function
        End If
    Next
End Function


' Full English name of month 1-12
Private Function EnglishMonthName(ByVal monthValue As Long) As String
    Dim names As Variant
    names = Array("January", "February", "March", "April", "May", "June", "July", _
                  "August", "September", "October", "November", "December")
    EnglishMonthName = names(monthValue - 1)
End Function


' Month number for an English month name or abbreviation (January, Jan, Sept, ...), 0 if it is none
Private Function MonthNumber(ByVal token As String) As Long
    Dim i As Long
    MonthNumber = 0
    token = LCase(token)
    If (token = "sept") Then token = "sep"
    If (Len(token) < 3) Then Exit Function
    For i = 1 To 12
        If (InStr(LCase(EnglishMonthName(i)), token) = 1) Then
            MonthNumber = i
            Exit Function
        End If
    Next
End Function


' Turns an access date into Word's YearAccessed and MonthAccessed elements. A day, if given,
' is left out on purpose: only year and month are kept.
' Understands 2023-05-12, 2023-05, 2023/05/12, May 2023, 12 May 2023, 12-May-2023, May 12, 2023,
' 12th May 2023, 12/05/2023 (day first unless the numbers say otherwise, e.g. 05/31/2023) and 2023.
' The day is still read, so the month is found correctly. Returns "" when no year can be found.
Private Function AccessedDateXml(ByVal text As String) As String
    Dim tokens() As String
    Dim token As Variant
    Dim nums(2) As Long
    Dim numCount As Long
    Dim yearValue As Long
    Dim monthValue As Long
    Dim dayValue As Long
    Dim yearFirst As Boolean
    Dim separator As Variant
    Dim result As String

    numCount = 0
    yearValue = 0
    monthValue = 0
    dayValue = 0
    yearFirst = False

    For Each separator In Array("-", "/", ",", ".", ":", ";", "[", "]", "(", ")", vbTab)
        text = Replace(text, separator, " ")
    Next
    tokens = Split(Trim(text), " ")

    For Each token In tokens
        token = Trim(token)
        ' 12th, 1st, 2nd, 3rd -> 12, 1, 2, 3
        If (Len(token) > 2) Then
            If (IsNumeric(Left(token, Len(token) - 2)) And _
                InStr("|st|nd|rd|th|", "|" & LCase(Right(token, 2)) & "|") > 0) Then
                token = Left(token, Len(token) - 2)
            End If
        End If
        If (Len(token) = 0) Then
            ' skip empty pieces between separators
        ElseIf (IsNumeric(token)) Then
            If (Len(token) = 4) Then
                If (yearValue = 0) Then
                    yearValue = CLng(token)
                    yearFirst = (numCount = 0 And monthValue = 0)
                End If
            ElseIf (Len(token) <= 2 And numCount <= 2) Then
                nums(numCount) = CLng(token)
                numCount = numCount + 1
            End If
        ElseIf (monthValue = 0) Then
            monthValue = MonthNumber(token)
        End If
    Next

    AccessedDateXml = ""
    If (yearValue = 0) Then Exit Function

    If (monthValue > 0) Then
        ' A month name was given: a number next to it is the day
        If (numCount > 0) Then dayValue = nums(0)
    ElseIf (numCount > 0) Then
        If (yearFirst) Then
            ' 2023-05-12 or 2023-05
            monthValue = nums(0)
            If (numCount > 1) Then dayValue = nums(1)
        ElseIf (numCount > 1) Then
            ' 12/05/2023 is read day first; 05/31/2023 can only be month first
            If (nums(0) <= 12 And nums(1) > 12) Then
                monthValue = nums(0)
                dayValue = nums(1)
            Else
                dayValue = nums(0)
                monthValue = nums(1)
            End If
        Else
            ' 05/2023
            monthValue = nums(0)
        End If
    End If

    If (monthValue < 1 Or monthValue > 12) Then
        monthValue = 0
        dayValue = 0
    End If
    If (dayValue < 1 Or dayValue > 31) Then dayValue = 0

    result = "<b:YearAccessed>" & yearValue & "</b:YearAccessed>"
    If (monthValue > 0) Then result = result & "<b:MonthAccessed>" & EnglishMonthName(monthValue) & "</b:MonthAccessed>"
    AccessedDateXml = result
End Function


' Escapes the characters XML does not allow in text: & < >
' Entities already present (e.g. "Computers &amp; Society" from some exports) are not escaped twice.
Private Function XmlEscape(ByVal value As String) As String
    value = Replace(value, "&amp;", "&")
    value = Replace(value, "&lt;", "<")
    value = Replace(value, "&gt;", ">")
    value = Replace(value, "&quot;", """")
    value = Replace(value, "&apos;", "'")
    value = Replace(value, "&", "&amp;")
    value = Replace(value, "<", "&lt;")
    value = Replace(value, ">", "&gt;")
    XmlEscape = value
End Function


' Turns BibTeX's escaped special characters back into the characters: \& \% \_ \# \$ -> & % _ # $
Private Function LatexSpecialChars(ByVal value As String) As String
    value = Replace(value, "\&", "&")
    value = Replace(value, "\%", "%")
    value = Replace(value, "\_", "_")
    value = Replace(value, "\#", "#")
    value = Replace(value, "\$", "$")
    LatexSpecialChars = value
End Function


' Converts a LaTeX-formatted BibTeX value into plain text for Word:
'   accents and letters   {\"u} \"{u} \'e \`a \^o \~n \c{c} \v{s} \H{o} \k{a} \={o} \.{z} \r{a}
'                         {\ss} {\o} {\ae} {\oe} {\aa} {\l} {\i}  ->  the matching Unicode letters
'   escaped characters    \& \% \_ \# \$ \{ \}  ->  & % _ # $ { }
'   formatting            \emph{x} \textbf{x} \textit{x} -> x, protective braces {AI} -> AI
'   dashes and quotes     --  ---  ``  ''  ~  ->  en dash, em dash, curly quotes, space
' Letters that are already Unicode (typed directly, not as LaTeX) are left as they are.
Private Function LatexToText(ByVal value As String) As String
    Dim result As String
    Dim i As Long
    Dim c As String
    Dim nextChar As String
    Dim command As String
    Dim letter As String

    result = ""
    i = 1
    Do While i <= Len(value)
        c = Mid(value, i, 1)
        If (c = "\" And i < Len(value)) Then
            nextChar = Mid(value, i + 1, 1)
            If (InStr("""'`^~=.", nextChar) > 0) Then
                ' Accent written as a symbol: \"u \'{e} \^o
                i = i + 2
                letter = ReadAccentLetter(value, i)
                result = result & AccentedLetter(nextChar, letter)
            ElseIf (IsAsciiLetter(nextChar)) Then
                ' Command written as a word: \c{c} \ss \emph{...}
                i = i + 1
                command = ""
                Do While i <= Len(value)
                    If (Not IsAsciiLetter(Mid(value, i, 1))) Then Exit Do
                    command = command & Mid(value, i, 1)
                    i = i + 1
                Loop
                If (InStr("|c|v|u|H|k|r|d|b|", "|" & command & "|") > 0) Then
                    ' Accent written as a letter: \c{c} \c c \v{s} \H{o}
                    i = SkipSpaces(value, i)
                    letter = ReadAccentLetter(value, i)
                    result = result & AccentedLetter(command, letter)
                ElseIf (SpecialLetter(command) <> "") Then
                    ' \ss \o \ae ...; as in LaTeX, the space that ends the command is not part of the text
                    result = result & SpecialLetter(command)
                    i = SkipSpaces(value, i)
                ElseIf (InStr("|emph|textit|textbf|textsc|texttt|textrm|textsf|textsl|textup|textnormal|" & _
                              "mathrm|mathit|mathbf|text|mbox|url|", "|" & command & "|") > 0) Then
                    ' Formatting: keep only the argument (its braces are dropped below)
                Else
                    ' Unknown command such as \LaTeX: keep its name
                    result = result & command
                End If
            Else
                ' Escaped character: \& \% \_ \# \$ \{ \}; \- is a hyphenation hint; \\ \, and "\ " are spaces
                If (nextChar = "\" Or nextChar = "," Or nextChar = " ") Then
                    result = result & " "
                ElseIf (nextChar <> "-") Then
                    result = result & nextChar
                End If
                i = i + 2
            End If
        ElseIf (c = "{" Or c = "}") Then
            ' Braces only protect capitals or group text in BibTeX
            i = i + 1
        ElseIf (c = "~") Then
            ' Non-breaking space
            result = result & " "
            i = i + 1
        Else
            result = result & c
            i = i + 1
        End If
    Loop

    result = Replace(result, "---", ChrW(&H2014))
    result = Replace(result, "--", ChrW(&H2013))
    result = Replace(result, "``", ChrW(&H201C))
    result = Replace(result, "''", ChrW(&H201D))
    LatexToText = result
End Function


Private Function IsAsciiLetter(ByVal c As String) As Boolean
    IsAsciiLetter = (Len(c) = 1 And InStr(1, "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ", c, vbBinaryCompare) > 0)
End Function


Private Function SkipSpaces(ByVal value As String, ByVal i As Long) As Long
    Do While i <= Len(value)
        If (Mid(value, i, 1) <> " ") Then Exit Do
        i = i + 1
    Loop
    SkipSpaces = i
End Function


' Reads the letter an accent applies to, starting at position i, and moves i past it:
' a, {a}, \i, {\i} (dotless i, as in \'{\i}) or {} (no letter)
Private Function ReadAccentLetter(ByVal value As String, ByRef i As Long) As String
    Dim c As String
    Dim depth As Long
    Dim inner As String

    ReadAccentLetter = ""
    If (i > Len(value)) Then Exit Function
    c = Mid(value, i, 1)
    If (c = "{") Then
        depth = 1
        i = i + 1
        inner = ""
        Do While i <= Len(value)
            c = Mid(value, i, 1)
            If (c = "{") Then depth = depth + 1
            If (c = "}") Then depth = depth - 1
            i = i + 1
            If (depth = 0) Then Exit Do
            inner = inner & c
        Loop
    ElseIf (c = "\") Then
        inner = Mid(value, i, 2)
        i = i + 2
    Else
        inner = c
        i = i + 1
    End If
    inner = Replace(Replace(inner, "\i", "i"), "\j", "j")
    inner = Replace(Replace(inner, "{", ""), "}", "")
    ReadAccentLetter = Trim(inner)
End Function


' Returns the letter with the accent: the precomposed Unicode letter (u-umlaut, e-acute, ...) when there is one,
' otherwise the letter followed by the combining accent mark.
Private Function AccentedLetter(ByVal accent As String, ByVal letter As String) As String
    Dim bases As String
    Dim codes As Variant
    Dim combining As Long
    Dim position As Long

    Select Case accent
        Case """" ' umlaut / diaeresis
            bases = "AEIOUYaeiouy"
            codes = Array(&HC4, &HCB, &HCF, &HD6, &HDC, &H178, &HE4, &HEB, &HEF, &HF6, &HFC, &HFF)
            combining = &H308
        Case "'" ' acute
            bases = "AEIOUYaeiouyCcNnSsZzLlRr"
            codes = Array(&HC1, &HC9, &HCD, &HD3, &HDA, &HDD, &HE1, &HE9, &HED, &HF3, &HFA, &HFD, _
                          &H106, &H107, &H143, &H144, &H15A, &H15B, &H179, &H17A, &H139, &H13A, &H154, &H155)
            combining = &H301
        Case "`" ' grave
            bases = "AEIOUaeiou"
            codes = Array(&HC0, &HC8, &HCC, &HD2, &HD9, &HE0, &HE8, &HEC, &HF2, &HF9)
            combining = &H300
        Case "^" ' circumflex
            bases = "AEIOUaeiou"
            codes = Array(&HC2, &HCA, &HCE, &HD4, &HDB, &HE2, &HEA, &HEE, &HF4, &HFB)
            combining = &H302
        Case "~" ' tilde
            bases = "ANOano"
            codes = Array(&HC3, &HD1, &HD5, &HE3, &HF1, &HF5)
            combining = &H303
        Case "c" ' cedilla
            bases = "CcSsTt"
            codes = Array(&HC7, &HE7, &H15E, &H15F, &H162, &H163)
            combining = &H327
        Case "v" ' caron / hacek
            bases = "CcDdEeNnRrSsTtZz"
            codes = Array(&H10C, &H10D, &H10E, &H10F, &H11A, &H11B, &H147, &H148, _
                          &H158, &H159, &H160, &H161, &H164, &H165, &H17D, &H17E)
            combining = &H30C
        Case "u" ' breve
            bases = "AaGg"
            codes = Array(&H102, &H103, &H11E, &H11F)
            combining = &H306
        Case "=" ' macron
            bases = "AaEeIiOoUu"
            codes = Array(&H100, &H101, &H112, &H113, &H12A, &H12B, &H14C, &H14D, &H16A, &H16B)
            combining = &H304
        Case "." ' dot above
            bases = "ZzIEeCcGg"
            codes = Array(&H17B, &H17C, &H130, &H116, &H117, &H10A, &H10B, &H120, &H121)
            combining = &H307
        Case "H" ' double acute
            bases = "OoUu"
            codes = Array(&H150, &H151, &H170, &H171)
            combining = &H30B
        Case "k" ' ogonek
            bases = "AaEeIiUu"
            codes = Array(&H104, &H105, &H118, &H119, &H12E, &H12F, &H172, &H173)
            combining = &H328
        Case "r" ' ring
            bases = "AaUu"
            codes = Array(&HC5, &HE5, &H16E, &H16F)
            combining = &H30A
        Case "d" ' dot below
            bases = ""
            combining = &H323
        Case "b" ' bar below
            bases = ""
            combining = &H331
        Case Else
            AccentedLetter = letter
            Exit Function
    End Select

    If (Len(letter) <> 1) Then
        AccentedLetter = letter
        Exit Function
    End If
    position = 0
    If (bases <> "") Then position = InStr(1, bases, letter, vbBinaryCompare)
    If (position > 0) Then
        AccentedLetter = ChrW(codes(position - 1))
    Else
        AccentedLetter = letter & ChrW(combining)
    End If
End Function


' Letters LaTeX writes as commands: \ss (sharp s), \o (o with stroke), \ae, ...; "" if the command is not one
Private Function SpecialLetter(ByVal command As String) As String
    Dim code As Long
    Select Case command
        Case "ss": code = &HDF
        Case "o": code = &HF8
        Case "O": code = &HD8
        Case "ae": code = &HE6
        Case "AE": code = &HC6
        Case "oe": code = &H153
        Case "OE": code = &H152
        Case "aa": code = &HE5
        Case "AA": code = &HC5
        Case "l": code = &H142
        Case "L": code = &H141
        Case "i": code = &H131
        Case "j": code = &H237
        Case "dh": code = &HF0
        Case "DH": code = &HD0
        Case "th": code = &HFE
        Case "TH": code = &HDE
        Case "ng": code = &H14B
        Case "NG": code = &H14A
        Case "dj": code = &H111
        Case "DJ": code = &H110
        Case "textendash": code = &H2013
        Case "textemdash": code = &H2014
        Case Else: code = 0
    End Select
    If (code = 0) Then
        SpecialLetter = ""
    Else
        SpecialLetter = ChrW(code)
    End If
End Function


' Builds Word's author XML from a BibTeX author field ("Last, First Middle and Last, First ...").
' An author wrapped in braces, such as {Wikipedia contributors} or {World Health Organization},
' is an organisation: alone it becomes Word's corporate author, among people it is kept whole.
Private Function AuthorXml(ByVal value As String) As String
    Dim authors As Variant
    Dim author As Variant
    Dim nameParts() As String
    Dim givenNames() As String
    Dim nameList As String
    Dim name As String
    Dim given As String
    Dim middle As String
    Dim i As Long

    authors = SplitAuthors(value)
    If (UBound(authors) = 0) Then
        If (IsCorporateName(authors(0))) Then
            AuthorXml = "<b:Author><b:Author><b:Corporate>" & XmlEscape(Trim(LatexToText(authors(0)))) & _
                        "</b:Corporate></b:Author></b:Author>"
            Exit Function
        End If
    End If

    nameList = ""
    For Each author In authors
        name = Trim(LatexToText(author))
        Do While InStr(name, "  ") > 0
            name = Replace(name, "  ", " ")
        Loop
        If (name = "") Then
            ' skip empty names, e.g. from a trailing "and"
        ElseIf (IsCorporateName(author)) Then
            nameList = nameList & "<b:Person><b:Last>" & XmlEscape(name) & "</b:Last></b:Person>"
        Else
            ' "Last, First Middle" or "Last, Jr, First Middle"
            nameParts = Split(name, ",")
            nameList = nameList & "<b:Person><b:Last>" & XmlEscape(Trim(nameParts(0))) & "</b:Last>"
            given = ""
            If (UBound(nameParts) >= 1) Then given = Trim(nameParts(UBound(nameParts)))
            If (given <> "") Then
                givenNames = Split(given, " ")
                nameList = nameList & "<b:First>" & XmlEscape(givenNames(0)) & "</b:First>"
                middle = ""
                For i = 1 To UBound(givenNames)
                    middle = middle & " " & givenNames(i)
                Next
                If (Trim(middle) <> "") Then nameList = nameList & "<b:Middle>" & XmlEscape(Trim(middle)) & "</b:Middle>"
            End If
            nameList = nameList & "</b:Person>"
        End If
    Next
    AuthorXml = "<b:Author><b:Author><b:NameList>" & nameList & "</b:NameList></b:Author></b:Author>"
End Function


' Splits an author field at " and " outside braces, so {Johnson and Johnson} stays one author
Private Function SplitAuthors(ByVal value As String) As Variant
    Dim depth As Long
    Dim i As Long
    Dim c As String
    Dim marked As String

    depth = 0
    marked = ""
    i = 1
    Do While i <= Len(value)
        c = Mid(value, i, 1)
        If (c = "{") Then depth = depth + 1
        If (c = "}") Then depth = depth - 1
        If (depth = 0 And LCase(Mid(value, i, 5)) = " and ") Then
            marked = marked & vbLf
            i = i + 5
        Else
            marked = marked & c
            i = i + 1
        End If
    Loop
    SplitAuthors = Split(marked, vbLf)
End Function


' True when the whole name is wrapped in one pair of braces: {World Health Organization}
Private Function IsCorporateName(ByVal author As String) As Boolean
    Dim depth As Long
    Dim i As Long
    Dim c As String

    IsCorporateName = False
    author = Trim(author)
    If (Left(author, 1) <> "{" Or Right(author, 1) <> "}") Then Exit Function
    depth = 0
    For i = 1 To Len(author)
        c = Mid(author, i, 1)
        If (c = "{") Then depth = depth + 1
        If (c = "}") Then depth = depth - 1
        If (depth = 0 And i < Len(author)) Then Exit Function
    Next
    IsCorporateName = True
End Function


' True when the text is a single web address rather than a BibTeX entry:
' https://..., http://..., www.... or a bare domain such as geeksforgeeks.org/some-page
Public Function IsWebAddress(ByVal text As String) As Boolean
    text = TrimAll(text)
    IsWebAddress = False
    If (text = "" Or Left(text, 1) = "@") Then Exit Function
    If (InStr(text, " ") > 0 Or InStr(text, vbLf) > 0 Or InStr(text, vbCr) > 0 Or InStr(text, vbTab) > 0) Then Exit Function
    If (LCase(Left(text, 7)) = "http://" Or LCase(Left(text, 8)) = "https://" Or LCase(Left(text, 4)) = "www.") Then
        IsWebAddress = True
    ElseIf (InStr(text, "{") = 0 And InStr(text, "=") = 0) Then
        ' bare domain: the part before the first / must look like name.tld
        IsWebAddress = (InStr(HostOf(text), ".") > 1 And Right(HostOf(text), 1) <> ".")
    End If
End Function


' Builds a Word "Web site" source from a URL alone:
'   URL               the address as given
'   Name of Web Site  the site's main domain, without subdomains (https://www.geeksforgeeks.org/x -> geeksforgeeks.org)
'   Corporate author  the same site name
'   Year              the current year
'   Date accessed     the current month and year
' today is passed in (the button passes Date) so the result can be tested.
' The tag, returned through bibTag, is the site name, the year and a short checksum of the URL,
' so different pages of one site get different tags and the same page always gets the same tag.
Public Function UrlToSourceXml(ByVal url As String, ByVal today As Date, ByRef bibTag As String) As String
    Dim siteName As String
    Dim xml As String

    url = TrimAll(url)
    siteName = SiteNameOf(url)
    bibTag = Replace(siteName, ".", "") & Year(today) & "-" & UrlChecksum(url)

    xml = "<b:Source>"
    xml = xml & "<b:Tag>" & XmlEscape(bibTag) & "</b:Tag>"
    xml = xml & "<b:SourceType>InternetSite</b:SourceType>"
    xml = xml & "<b:Author><b:Author><b:Corporate>" & XmlEscape(siteName) & "</b:Corporate></b:Author></b:Author>"
    xml = xml & "<b:InternetSiteTitle>" & XmlEscape(siteName) & "</b:InternetSiteTitle>"
    xml = xml & "<b:Year>" & Year(today) & "</b:Year>"
    xml = xml & "<b:YearAccessed>" & Year(today) & "</b:YearAccessed>"
    xml = xml & "<b:MonthAccessed>" & EnglishMonthName(Month(today)) & "</b:MonthAccessed>"
    xml = xml & "<b:URL>" & XmlEscape(url) & "</b:URL>"
    xml = xml & "</b:Source>"
    UrlToSourceXml = xml
End Function


' Host part of a URL in lower case: https://user@Docs.Python.org:443/3/?q=1 -> docs.python.org
Public Function HostOf(ByVal url As String) As String
    Dim host As String
    Dim cutAt As Long
    Dim separator As Variant

    host = TrimAll(url)
    cutAt = InStr(host, "://")
    If (cutAt > 0) Then host = Mid(host, cutAt + 3)
    For Each separator In Array("/", "?", "#")
        cutAt = InStr(host, separator)
        If (cutAt > 0) Then host = Left(host, cutAt - 1)
    Next
    cutAt = InStrRev(host, "@")
    If (cutAt > 0) Then host = Mid(host, cutAt + 1)
    cutAt = InStr(host, ":")
    If (cutAt > 0) Then host = Left(host, cutAt - 1)
    If (Right(host, 1) = ".") Then host = Left(host, Len(host) - 1)
    HostOf = LCase(host)
End Function


' Main domain of a URL, without subdomains: www.geeksforgeeks.org -> geeksforgeeks.org,
' docs.python.org -> python.org. Country domains with a second level are kept whole:
' www.bbc.co.uk -> bbc.co.uk, www.qau.edu.pk -> qau.edu.pk. IP addresses are returned as they are.
Public Function SiteNameOf(ByVal url As String) As String
    Dim host As String
    Dim labels() As String
    Dim count As Long
    Dim keep As Long
    Dim i As Long
    Dim result As String

    host = HostOf(url)
    labels = Split(host, ".")
    count = UBound(labels) + 1
    If (count <= 2 Or IsNumeric(Replace(host, ".", ""))) Then
        SiteNameOf = host
        Exit Function
    End If

    keep = 2
    ' co.uk, com.au, ac.jp, edu.pk, gov.in, org.br, ...: a common second level under a two-letter country
    If (Len(labels(count - 1)) = 2 And _
        InStr("|co|com|ac|edu|gov|org|net|or|ne|go|gob|nic|mil|", "|" & labels(count - 2) & "|") > 0) Then
        keep = 3
    End If

    result = labels(count - keep)
    For i = count - keep + 1 To count - 1
        result = result & "." & labels(i)
    Next
    SiteNameOf = result
End Function


' Short number derived from the URL (0-99999), so each page gets its own source tag
Private Function UrlChecksum(ByVal url As String) As Long
    Dim h As Long
    Dim i As Long
    Dim code As Long
    h = 7
    For i = 1 To Len(url)
        code = AscW(Mid(url, i, 1))
        If (code < 0) Then code = code + 65536
        h = (h * 31 + code) Mod 100003
    Next
    UrlChecksum = h Mod 100000
End Function


' Trim that also removes line breaks and tabs around the text (a pasted URL often ends with one)
Private Function TrimAll(ByVal text As String) As String
    Do While Len(text) > 0
        If (InStr(" " & vbCr & vbLf & vbTab, Left(text, 1)) = 0) Then Exit Do
        text = Mid(text, 2)
    Loop
    Do While Len(text) > 0
        If (InStr(" " & vbCr & vbLf & vbTab, Right(text, 1)) = 0) Then Exit Do
        text = Left(text, Len(text) - 1)
    Loop
    TrimAll = text
End Function


' True when a source already in the document is the one about to be added, so it is cited
' instead of added again: the same tag (the same BibTeX entry or the same page), or, for a
' web site, the same URL (a page posted again in a later year gets another tag).
Public Function IsSameSource(ByVal existingTag As String, ByVal existingXml As String, _
                             ByVal newTag As String, ByVal newXml As String) As Boolean
    Dim newUrl As String
    IsSameSource = (existingTag = newTag)
    If (IsSameSource) Then Exit Function
    If (InStr(newXml, "<b:SourceType>InternetSite</b:SourceType>") = 0) Then Exit Function
    newUrl = XmlElementText(newXml, "URL")
    If (newUrl = "") Then Exit Function
    IsSameSource = (XmlElementText(existingXml, "URL") = newUrl)
End Function


' Text of the first <b:name> element in a source's XML, "" if there is none
Private Function XmlElementText(ByVal xml As String, ByVal name As String) As String
    Dim startAt As Long
    Dim endAt As Long
    XmlElementText = ""
    startAt = InStr(xml, "<b:" & name & ">")
    If (startAt = 0) Then Exit Function
    startAt = startAt + Len("<b:" & name & ">")
    endAt = InStr(startAt, xml, "</b:" & name & ">")
    If (endAt = 0) Then Exit Function
    XmlElementText = Mid(xml, startAt, endAt - startAt)
End Function


' True only for a year written as exactly four digits, such as 2021
Private Function IsFourDigitYear(ByVal value As String) As Boolean
    Dim i As Long
    value = Trim(value)
    IsFourDigitYear = False
    If (Len(value) <> 4) Then Exit Function
    For i = 1 To 4
        If (InStr("0123456789", Mid(value, i, 1)) = 0) Then Exit Function
    Next
    IsFourDigitYear = True
End Function


' Splits pasted text into BibTeX entries: a new entry starts at each line beginning with @.
' Blank lines and text between entries are ignored; @comment, @string and @preamble blocks are skipped.
' Returns an array of entries (empty when there is none).
Public Function SplitBibEntries(ByVal text As String) As Variant
    Dim lines() As String
    Dim line As Variant
    Dim current As String
    Dim joined As String
    Dim marker As String

    marker = Chr(30) ' separates the entries in joined; never part of BibTeX text
    joined = ""
    current = ""
    lines = Split(Replace(Replace(text, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    For Each line In lines
        If (Left(Trim(line), 1) = "@") Then
            If (IsBibEntry(current)) Then joined = joined & marker & current
            current = Trim(line)
        ElseIf (current <> "") Then
            current = current & vbCrLf & line
        End If
    Next
    If (IsBibEntry(current)) Then joined = joined & marker & current

    If (joined = "") Then
        SplitBibEntries = Split("")
    Else
        SplitBibEntries = Split(Mid(joined, 2), marker)
    End If
End Function


' True for a block that is a reference entry (@article{..., @book{..., ...) and not
' @comment, @string or @preamble
Private Function IsBibEntry(ByVal block As String) As Boolean
    Dim braceAt As Long
    Dim entryType As String
    IsBibEntry = False
    If (Left(block, 1) <> "@") Then Exit Function
    braceAt = InStr(block, "{")
    If (braceAt = 0) Then Exit Function
    entryType = LCase(Trim(Mid(block, 2, braceAt - 2)))
    IsBibEntry = (entryType <> "" And entryType <> "comment" And entryType <> "string" And entryType <> "preamble")
End Function
