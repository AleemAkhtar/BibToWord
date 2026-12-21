' This VBA macro reads BibTeX formatted references from a text field, processes the input,
' and converts it into XML format to add it as a source in Word's bibliography.
' The macro handles different BibTeX entry types (e.g., @book, @article) and extracts key fields 
' like title, year, volume, pages, and author. It processes multiple authors and splits them 
' into first, last, and middle names. Finally, it adds the XML source to the document's bibliography 
' and inserts a citation at the current selection.
' 
' Current code limitations:
'    - This code cannot interpret & (ampersand) symbol and required 'and' in BibTex source i.e. Wiley & Sons
'    - This code cannot interpret other language characters
' Please feel free to update and improve the code. :)
' 
' Author: Aleem Akhtar
' Version: 1.0.0


Private Sub CommandButton1_Click()
    Dim bibTag As String
    Dim xml As String

    ' Convert the BibTeX text from the text field into Word source XML
    xml = BibTexToSourceXml(xmlSource.Text, bibTag)

    ' Output the generated XML for debugging purposes
    Debug.Print vbCrLf
    Debug.Print xml

    ' Add the new bibliography source to the active document's bibliography
    ActiveDocument.Bibliography.Sources.Add xml

    ' Insert a citation field in the document using the bibTag
    Selection.Fields.Add Selection.Range, _
        wdFieldCitation, bibTag

    ' Unload the form to close it
    Unload Me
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
    
    ' Initialize the XML string for the bibliography source
    Dim xml As String
    xml = "<b:Source>"
    
    ' Remove the closing curly brace from the bibTag and add it to XML
    bibTag = Trim(Left(bibTag, Len(bibTag) - 1))
    xml = xml & "<b:Tag>" & Trim(bibTag) & "</b:Tag>"
    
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

            ' Map BibTeX keys to corresponding XML fields
            If (key = "url") Then
                xml = xml & ("<b:URL>" & value & "</b:URL>")
            ElseIf (key = "howpublished" And InStr(value, "\url{") > 0) Then
                ' Web sources often give their link as howpublished = {\url{...}}
                xml = xml & ("<b:URL>" & ExtractLatexUrl(value) & "</b:URL>")
            ElseIf (key = "doi") Then
                xml = xml & ("<b:DOI>" & CleanDoi(value) & "</b:DOI>")
            ElseIf (key = "title") Then
                xml = xml & ("<b:Title>" & value & "</b:Title>")
            ElseIf (key = "year") Then
                xml = xml & ("<b:Year>" & value & "</b:Year>")
            ElseIf (key = "volume") Then
                xml = xml & ("<b:Volume>" & value & "</b:Volume>")
            ElseIf (key = "booktitle" And bibType = "@inproceedings") Then
                xml = xml & ("<b:ConferenceName>" & value & "</b:ConferenceName>")
            ElseIf (key = "booktitle") Then
                xml = xml & ("<b:BookTitle>" & value & "</b:BookTitle>")
            ElseIf (key = "pages") Then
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
                ' For author, split multiple authors and create name list
                xml = xml & ("<b:Author><b:Author><b:NameList>")
                Dim nameList As String
                nameList = ""
                Dim fullname() As String
                Dim authors() As String
                authors = Split(value, " and ") ' Split multiple authors
                
                ' Process each author's name (last, first, middle)
                For Each Author In authors
                    Author = Trim(Author)
                    fullname = Split(Author, ", ")
                    nameList = nameList & "<b:Person>"
                    nameList = nameList & "<b:Last>" & fullname(0) & "</b:Last>"
                    
                    ' If the author has both first and last names, split and add them
                    If (UBound(fullname) - LBound(fullname) + 1 = 2) Then
                        Dim givenNames() As String
                        givenNames = Split(fullname(1), " ")
                        If (UBound(givenNames) - LBound(givenNames) + 1 = 1) Then
                            nameList = nameList & "<b:First>" & givenNames(0) & "</b:First>"
                        Else
                            nameList = nameList & "<b:First>" & givenNames(0) & "</b:First>"
                            nameList = nameList & "<b:Middle>" & givenNames(1) & "</b:Middle>"
                        End If
                    End If
                    
                    nameList = nameList & "</b:Person>" & vbCrLf ' End the person block
                Next
                
                xml = xml & (nameList) ' Add the name list to XML
                xml = xml & ("</b:NameList></b:Author></b:Author>") ' Close author block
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
