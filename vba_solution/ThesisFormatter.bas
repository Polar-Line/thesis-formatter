Attribute VB_Name = "ThesisFormatter"
' ===========================================================
' ThesisFormatter.bas - Thesis Auto-Formatting VBA Macro
' ===========================================================
' How to use:
'   1. Word -> Developer -> Visual Basic
'   2. File -> Import File -> select this .bas file
'   3. Open your thesis -> run Main_FormatThesis macro
'   4. Or run Main_FormatWithTemplate to format with template
' ===========================================================

Option Explicit

Sub Main_FormatWithTemplate()
    Dim templatePath As String
    Dim thesisPath As String
    Dim coverPages As String
    Dim tmplDoc As Document
    Dim fmtRules As Object
    Dim coverContent As Object
    Dim thesisDoc As Document
    Dim outputPath As String

    templatePath = SelectFile("Select template", "Word Files (*.docx),*.docx")
    If templatePath = "" Then Exit Sub

    thesisPath = SelectFile("Select thesis", "Word Files (*.docx),*.docx")
    If thesisPath = "" Then Exit Sub

    coverPages = InputBox("Cover page number? (e.g. 1 or 1,2,3, enter 0 to skip)")

    Application.ScreenUpdating = False

    Set tmplDoc = Documents.Open(FileName:=templatePath, ReadOnly:=True, Visible:=False)
    Set fmtRules = ExtractFormatRules(tmplDoc)

    If coverPages <> "0" And coverPages <> "" Then
        Set coverContent = ExtractCoverPages(tmplDoc, coverPages)
    End If

    tmplDoc.Close SaveChanges:=False

    Set thesisDoc = Documents.Open(FileName:=thesisPath)

    If Not coverContent Is Nothing Then
        InsertCoverPages thesisDoc, coverContent, templatePath, coverPages
    End If

    ApplyFormatRules thesisDoc, fmtRules

    Application.ScreenUpdating = True

    outputPath = Left(thesisPath, InStrRev(thesisPath, ".") - 1) & "_formatted.docx"
    thesisDoc.SaveAs2 FileName:=outputPath, FileFormat:=wdFormatDocumentDefault

    MsgBox "Done! Output: " & outputPath
End Sub

Sub Main_FormatThesis()
    Dim answer As VbMsgBoxResult
    Dim doc As Document

    If Documents.Count = 0 Then
        MsgBox "Please open your thesis first!"
        Exit Sub
    End If

    answer = MsgBox("Apply standard format? Save backup first.", vbYesNo)
    If answer = vbNo Then Exit Sub

    Application.ScreenUpdating = False
    Set doc = ActiveDocument
    ApplyBuiltinFormatRules doc
    Application.ScreenUpdating = True

    MsgBox "Done! Press Ctrl+A then F9 to update TOC."
End Sub

Function ExtractFormatRules(tmplDoc As Document) As Object
    Dim rules As Object
    Dim pageSetup As Object
    Dim headings As Object
    Dim i As Integer
    Dim hStyle As Style
    Dim hInfo As Object
    Dim bodyInfo As Object
    Dim normalStyle As Style

    Set rules = CreateObject("Scripting.Dictionary")

    Set pageSetup = CreateObject("Scripting.Dictionary")
    With tmplDoc.Sections(1).PageSetup
        pageSetup.Add "PageWidth", .PageWidth
        pageSetup.Add "PageHeight", .PageHeight
        pageSetup.Add "TopMargin", .TopMargin
        pageSetup.Add "BottomMargin", .BottomMargin
        pageSetup.Add "LeftMargin", .LeftMargin
        pageSetup.Add "RightMargin", .RightMargin
        pageSetup.Add "Gutter", .Gutter
        pageSetup.Add "Orientation", .Orientation
    End With
    rules.Add "PageSetup", pageSetup

    Set headings = CreateObject("Scripting.Dictionary")
    For i = 1 To 9
        Set hStyle = Nothing
        On Error Resume Next
        Set hStyle = tmplDoc.Styles("Heading " & i)
        On Error GoTo 0
        If Not hStyle Is Nothing Then
            Set hInfo = CreateObject("Scripting.Dictionary")
            hInfo.Add "FontName", hStyle.Font.NameFarEast
            hInfo.Add "FontNameAscii", hStyle.Font.NameAscii
            hInfo.Add "FontSize", hStyle.Font.Size
            hInfo.Add "Bold", hStyle.Font.Bold
            hInfo.Add "Alignment", hStyle.ParagraphFormat.Alignment
            hInfo.Add "SpaceBefore", hStyle.ParagraphFormat.SpaceBefore
            hInfo.Add "SpaceAfter", hStyle.ParagraphFormat.SpaceAfter
            hInfo.Add "LineSpacing", hStyle.ParagraphFormat.LineSpacing
            headings.Add "Heading" & i, hInfo
            Set hStyle = Nothing
        End If
    Next i
    rules.Add "Headings", headings

    Set bodyInfo = CreateObject("Scripting.Dictionary")
    Set normalStyle = Nothing
    On Error Resume Next
    Set normalStyle = tmplDoc.Styles("Normal")
    On Error GoTo 0
    If Not normalStyle Is Nothing Then
        bodyInfo.Add "FontName", normalStyle.Font.NameFarEast
        bodyInfo.Add "FontNameAscii", normalStyle.Font.NameAscii
        bodyInfo.Add "FontSize", normalStyle.Font.Size
        bodyInfo.Add "LineSpacing", normalStyle.ParagraphFormat.LineSpacing
        bodyInfo.Add "FirstLineIndent", normalStyle.ParagraphFormat.FirstLineIndent
    Else
        bodyInfo.Add "FontName", ""
        bodyInfo.Add "FontNameAscii", "Times New Roman"
        bodyInfo.Add "FontSize", 12
        bodyInfo.Add "LineSpacing", 20
        bodyInfo.Add "FirstLineIndent", CentimetersToPoints(0.74)
    End If
    rules.Add "Body", bodyInfo

    Set ExtractFormatRules = rules
End Function

Function ExtractCoverPages(tmplDoc As Document, pageSpec As String) As Object
    Dim pages As Collection
    Dim pageNumbers() As String
    Dim pageNum As Variant
    Dim pn As Integer
    Dim pageRange As Range

    Set pages = New Collection
    pageNumbers = Split(pageSpec, ",")

    For Each pageNum In pageNumbers
        pn = CInt(Trim(pageNum))
        Set pageRange = GetPageRange(tmplDoc, pn)
        If Not pageRange Is Nothing Then
            pages.Add pageRange.Duplicate
        End If
    Next pageNum

    Set ExtractCoverPages = pages
End Function

Function GetPageRange(doc As Document, pageNum As Integer) As Range
    Dim startRange As Range
    Dim endRange As Range
    Dim result As Range

    Set startRange = doc.GoTo(What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=pageNum)

    If pageNum < doc.ComputeStatistics(wdStatisticPages) Then
        Set endRange = doc.GoTo(What:=wdGoToPage, Which:=wdGoToAbsolute, Count:=pageNum + 1)
    Else
        Set endRange = doc.Content
        endRange.End = doc.Content.End
    End If

    Set result = doc.Range(startRange.Start, endRange.Start)
    Set GetPageRange = result
End Function

Sub InsertCoverPages(thesisDoc As Document, coverContent As Object, templatePath As String, pageSpec As String)
    Dim insertPoint As Range
    Dim tmplDoc As Document
    Dim pageNums() As String
    Dim i As Integer
    Dim pn As Integer
    Dim pageRange As Range

    Set insertPoint = thesisDoc.Range(0, 0)
    Set tmplDoc = Documents.Open(FileName:=templatePath, ReadOnly:=True, Visible:=False)

    pageNums = Split(pageSpec, ",")

    For i = 0 To UBound(pageNums)
        pn = CInt(Trim(pageNums(i)))
        Set pageRange = GetPageRange(tmplDoc, pn)

        If Not pageRange Is Nothing Then
            pageRange.Copy
            insertPoint.Paste

            If i < UBound(pageNums) Then
                Set insertPoint = thesisDoc.Range(thesisDoc.Content.End - 1, thesisDoc.Content.End - 1)
                insertPoint.InsertBreak Type:=wdPageBreak
            End If
        End If
    Next i

    Set insertPoint = thesisDoc.Range(thesisDoc.Content.End - 1, thesisDoc.Content.End - 1)
    insertPoint.InsertBreak Type:=wdPageBreak

    tmplDoc.Close SaveChanges:=False
End Sub

Sub ApplyFormatRules(doc As Document, rules As Object)
    Dim ps As Object
    Dim sec As Section
    Dim para As Paragraph
    Dim paraIndex As Long
    Dim txt As String
    Dim role As String
    Dim level As Integer

    Set ps = rules("PageSetup")
    For Each sec In doc.Sections
        With sec.PageSetup
            .PageWidth = ps("PageWidth")
            .PageHeight = ps("PageHeight")
            .TopMargin = ps("TopMargin")
            .BottomMargin = ps("BottomMargin")
            .LeftMargin = ps("LeftMargin")
            .RightMargin = ps("RightMargin")
            .Gutter = ps("Gutter")
        End With
    Next sec

    paraIndex = 0
    For Each para In doc.Paragraphs
        paraIndex = paraIndex + 1

        On Error Resume Next
        txt = Trim(para.Range.text)
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            GoTo SkipPara
        End If
        On Error GoTo 0

        If Len(txt) <= 1 Then GoTo SkipPara

        role = ClassifyParagraph(para, doc)

        Select Case role
            Case "CHAPTER_HEADING"
                ApplyHeadingFormat para, rules, 1
            Case "SECTION_HEADING"
                level = DetectHeadingLevel(txt)
                ApplyHeadingFormat para, rules, level
            Case "ABSTRACT_TITLE_CN"
                ApplyAbstractTitle para, "CN"
            Case "ABSTRACT_TITLE_EN"
                ApplyAbstractTitle para, "EN"
            Case "BODY"
                ApplyBodyFormat para, rules
            Case "REF_TITLE"
                ApplyHeadingFormat para, rules, 1
            Case "REF_ENTRY"
                ApplyRefEntryFormat para
        End Select

SkipPara:
    Next para

    InsertSectionBreaks doc
End Sub

Function ClassifyParagraph(para As Paragraph, doc As Document) As String
    Dim txt As String
    Dim sn As String

    On Error Resume Next
    txt = Trim(para.Range.text)
    If Err.Number <> 0 Then
        ClassifyParagraph = "BODY"
        Exit Function
    End If

    sn = ""
    sn = para.Style
    If Err.Number <> 0 Then
        Err.Clear
        sn = ""
    End If
    On Error GoTo 0

    If Len(sn) > 0 Then
        If InStr(LCase(sn), "toc") > 0 Then
            ClassifyParagraph = "TOC"
            Exit Function
        End If
    End If

    If Len(txt) < 15 Then
        If InStr(txt, ChrW(25688)) > 0 And InStr(txt, ChrW(35201)) > 0 Then
            ClassifyParagraph = "ABSTRACT_TITLE_CN"
            Exit Function
        End If
    End If

    If Len(txt) < 15 Then
        If InStr(UCase(txt), "ABSTRACT") > 0 Then
            ClassifyParagraph = "ABSTRACT_TITLE_EN"
            Exit Function
        End If
    End If

    If Len(txt) < 15 Then
        If InStr(txt, ChrW(21442)) > 0 And InStr(txt, ChrW(29486)) > 0 Then
            ClassifyParagraph = "REF_TITLE"
            Exit Function
        End If
    End If

    If Len(txt) > 0 Then
        If Left(txt, 1) = "[" Or Left(txt, 1) = "(" Then
            ClassifyParagraph = "REF_ENTRY"
            Exit Function
        End If
    End If

    If Len(txt) < 10 Then
        If InStr(txt, ChrW(33258)) > 0 And InStr(txt, ChrW(35875)) > 0 Then
            ClassifyParagraph = "ACKNOWLEDGMENTS"
            Exit Function
        End If
    End If

    If Len(txt) < 10 Then
        If InStr(txt, ChrW(38468)) > 0 And InStr(txt, ChrW(24405)) > 0 Then
            ClassifyParagraph = "APPENDIX"
            Exit Function
        End If
    End If

    If Len(txt) >= 2 Then
        If Left(txt, 1) = ChrW(31532) And InStr(txt, ChrW(31456)) > 0 Then
            ClassifyParagraph = "CHAPTER_HEADING"
            Exit Function
        End If
    End If

    If IsSectionNumber(txt) Then
        ClassifyParagraph = "SECTION_HEADING"
        Exit Function
    End If

    ClassifyParagraph = "BODY"
End Function

Function IsSectionNumber(txt As String) As Boolean
    Dim parts() As String
    Dim i As Integer
    Dim sp As Integer
    Dim np As String

    If Len(txt) < 3 Then
        IsSectionNumber = False
        Exit Function
    End If

    sp = InStr(txt, " ")
    If sp = 0 Then sp = InStr(txt, vbTab)
    If sp = 0 Then sp = Len(txt) + 1

    np = Left(txt, sp - 1)

    parts = Split(np, ".")
    If UBound(parts) < 1 Then
        IsSectionNumber = False
        Exit Function
    End If

    For i = 0 To UBound(parts)
        If Not IsNumeric(parts(i)) Then
            IsSectionNumber = False
            Exit Function
        End If
    Next i

    IsSectionNumber = True
End Function

Function DetectHeadingLevel(txt As String) As Integer
    Dim sp As Integer
    Dim np As String
    Dim dots As Integer

    sp = InStr(txt, " ")
    If sp = 0 Then sp = Len(txt) + 1

    np = Left(txt, sp - 1)
    dots = UBound(Split(np, "."))

    DetectHeadingLevel = dots + 1
    If DetectHeadingLevel > 5 Then DetectHeadingLevel = 5
End Function

Sub ApplyHeadingFormat(para As Paragraph, rules As Object, level As Integer)
    Dim hKey As String
    Dim headings As Object
    Dim hInfo As Object

    hKey = "Heading" & level
    Set headings = rules("Headings")

    If Not headings.Exists(hKey) Then Exit Sub

    Set hInfo = headings(hKey)

    On Error Resume Next
    With para.Range.Font
        .NameFarEast = hInfo("FontName")
        .NameAscii = hInfo("FontNameAscii")
        .Size = hInfo("FontSize")
        .Bold = hInfo("Bold")
    End With

    With para.Range.ParagraphFormat
        .Alignment = hInfo("Alignment")
        .SpaceBefore = hInfo("SpaceBefore")
        .SpaceAfter = hInfo("SpaceAfter")
        .LineSpacing = hInfo("LineSpacing")
        .FirstLineIndent = 0
        .LeftIndent = 0
        .OutlineLevel = level - 1
    End With
    On Error GoTo 0
End Sub

Sub ApplyAbstractTitle(para As Paragraph, lang As String)
    On Error Resume Next
    With para.Range.Font
        If lang = "CN" Then
            .NameFarEast = ChrW(40657) & ChrW(20307)
            .Size = 18
        Else
            .NameAscii = "Arial"
            .Size = 16
        End If
        .Bold = True
    End With

    With para.Range.ParagraphFormat
        .Alignment = wdAlignParagraphCenter
        .FirstLineIndent = 0
        .LeftIndent = 0
        .SpaceBefore = 18
        .SpaceAfter = 18
    End With
    On Error GoTo 0
End Sub

Sub ApplyBodyFormat(para As Paragraph, rules As Object)
    Dim body As Object
    Set body = rules("Body")

    On Error Resume Next
    With para.Range.Font
        .NameFarEast = body("FontName")
        .NameAscii = body("FontNameAscii")
        .Size = body("FontSize")
    End With

    With para.Range.ParagraphFormat
        .LineSpacing = body("LineSpacing")
        .FirstLineIndent = body("FirstLineIndent")
        .Alignment = wdAlignParagraphJustify
    End With
    On Error GoTo 0
End Sub

Sub ApplyRefEntryFormat(para As Paragraph)
    On Error Resume Next
    With para.Range.Font
        .NameFarEast = ChrW(23435) & ChrW(20307)
        .NameAscii = "Times New Roman"
        .Size = 10.5
    End With

    With para.Range.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 16
        .FirstLineIndent = 0
        .LeftIndent = CentimetersToPoints(0.74)
        .FirstLineIndent = CentimetersToPoints(-0.74)
    End With
    On Error GoTo 0
End Sub

Sub InsertSectionBreaks(doc As Document)
    Dim para As Paragraph
    Dim i As Long
    Dim txt As String
    Dim prevPara As Range

    For i = doc.Paragraphs.Count To 1 Step -1
        Set para = doc.Paragraphs(i)

        On Error Resume Next
        txt = Trim(para.Range.text)
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            GoTo SkipSec
        End If
        On Error GoTo 0

        If Len(txt) < 30 Then
            If Left(txt, 1) = ChrW(31532) And InStr(txt, ChrW(31456)) > 0 Then
                If i > 1 Then
                    Set prevPara = doc.Paragraphs(i - 1).Range
                    On Error Resume Next
                    prevPara.InsertBreak Type:=wdSectionBreakNextPage
                    On Error GoTo 0
                End If
            End If
        End If

SkipSec:
    Next i
End Sub

Sub ApplyBuiltinFormatRules(doc As Document)
    Dim rules As Object
    Dim pageSetup As Object
    Dim headings As Object
    Dim h1 As Object
    Dim h2 As Object
    Dim h3 As Object
    Dim body As Object

    Set rules = CreateObject("Scripting.Dictionary")

    Set pageSetup = CreateObject("Scripting.Dictionary")
    pageSetup.Add "PageWidth", CentimetersToPoints(21)
    pageSetup.Add "PageHeight", CentimetersToPoints(29.7)
    pageSetup.Add "TopMargin", CentimetersToPoints(2.54)
    pageSetup.Add "BottomMargin", CentimetersToPoints(2.54)
    pageSetup.Add "LeftMargin", CentimetersToPoints(3.18)
    pageSetup.Add "RightMargin", CentimetersToPoints(3.18)
    pageSetup.Add "Gutter", CentimetersToPoints(0)
    rules.Add "PageSetup", pageSetup

    Set headings = CreateObject("Scripting.Dictionary")

    Set h1 = CreateObject("Scripting.Dictionary")
    h1.Add "FontName", ChrW(40657) & ChrW(20307)
    h1.Add "FontNameAscii", "Arial"
    h1.Add "FontSize", 16
    h1.Add "Bold", True
    h1.Add "Alignment", wdAlignParagraphCenter
    h1.Add "SpaceBefore", 17
    h1.Add "SpaceAfter", 16.5
    h1.Add "LineSpacing", 28.9
    headings.Add "Heading1", h1

    Set h2 = CreateObject("Scripting.Dictionary")
    h2.Add "FontName", ChrW(40657) & ChrW(20307)
    h2.Add "FontNameAscii", "Arial"
    h2.Add "FontSize", 14
    h2.Add "Bold", True
    h2.Add "Alignment", wdAlignParagraphLeft
    h2.Add "SpaceBefore", 13
    h2.Add "SpaceAfter", 13
    h2.Add "LineSpacing", 20.8
    headings.Add "Heading2", h2

    Set h3 = CreateObject("Scripting.Dictionary")
    h3.Add "FontName", ChrW(40657) & ChrW(20307)
    h3.Add "FontNameAscii", "Times New Roman"
    h3.Add "FontSize", 13
    h3.Add "Bold", True
    h3.Add "Alignment", wdAlignParagraphLeft
    h3.Add "SpaceBefore", 13
    h3.Add "SpaceAfter", 13
    h3.Add "LineSpacing", 20.8
    headings.Add "Heading3", h3

    rules.Add "Headings", headings

    Set body = CreateObject("Scripting.Dictionary")
    body.Add "FontName", ChrW(23435) & ChrW(20307)
    body.Add "FontNameAscii", "Times New Roman"
    body.Add "FontSize", 12
    body.Add "LineSpacing", 20
    body.Add "FirstLineIndent", CentimetersToPoints(0.74)
    rules.Add "Body", body

    ApplyFormatRules doc, rules
End Sub

Function SelectFile(title As String, filter As String) As String
    Dim fd As FileDialog

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .title = title
        .Filters.Clear
        .Filters.Add "Word Files", "*.docx"
        .AllowMultiSelect = False
        If .Show = -1 Then
            SelectFile = .SelectedItems(1)
        Else
            SelectFile = ""
        End If
    End With
End Function
