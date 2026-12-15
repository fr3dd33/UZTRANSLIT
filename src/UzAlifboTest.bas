Attribute VB_Name = "UzAlifboTest"
'===============================================================================
'  O'zbek Alifbo - built-in self-test
'
'  In Word: Tools > Macro > Macros (Mac) or View > Macros (Windows), choose
'  UzSelfTest and click Run. It converts sample words and a few small test
'  documents it creates itself, then opens a report. Your own documents are
'  not touched, and your options are restored afterwards.
'
'  The word list between the GENERATED markers comes from tests/cases.json
'  (build.js writes it). This file must stay pure ASCII, like UzAlifbo.bas.
'===============================================================================
Option Explicit

Private mPass As Long
Private mFail As Long
Private mReport As String
Private mDoc As Document

Public Sub UzSelfTest()
    Dim rep As String, doc As Document
    rep = UzSelfTestRun()
    Set doc = Documents.Add
    doc.Content.Text = rep
    doc.Content.Font.Name = "Arial"
    doc.Saved = True
    MsgBox mPass & " passed, " & mFail & " failed." & vbNewLine & vbNewLine & _
           "The full report is in the new document.", _
           IIf(mFail = 0, vbInformation, vbExclamation), "UzSelfTest"
End Sub

' Runs every check and returns the report text (used by tests\run-tests.ps1 too)
Public Function UzSelfTestRun() As String
    Dim typo As Boolean, links As Boolean, stage As String
    mPass = 0: mFail = 0: mReport = ""
    typo = UzGetOption("Typographic")
    links = UzGetOption("SkipLinks")
    On Error GoTo Crash
    stage = "words"
    UzSetOption "Typographic", False
    UzSetOption "SkipLinks", True
    WordCases
    stage = "typographic apostrophes"
    UzSetOption "Typographic", True
    TypoCases
    stage = "round trips"
    RoundTrips
    UzSetOption "Typographic", False
    stage = "document"
    DocFormatting
    stage = "selection"
    DocSelection
    stage = "six directions"
    DocDirections
    stage = "table and link"
    DocTable 3, T("Davlat \u015Fahar"), T("\u00C7oy"), T("Bugun \u00E7oy sayt \u015Fahar")
    DocTable 1, T("\u0414\u0430\u0432\u043B\u0430\u0442 \u0448\u0430\u04B3\u0430\u0440"), T("\u0427\u043E\u0439"), T("\u0411\u0443\u0433\u0443\u043D \u0447\u043E\u0439 \u0441\u0430\u0439\u0442 \u0448\u0430\u04B3\u0430\u0440")
Finish:
    On Error Resume Next
    If Not mDoc Is Nothing Then mDoc.Close 0
    Set mDoc = Nothing
    UzSetOption "Typographic", typo
    UzSetOption "SkipLinks", links
    UzSelfTestRun = Header() & vbCr & IIf(mReport = "", "All checks passed." & vbCr, mReport) & vbCr & _
                    "RESULT: " & mPass & " passed, " & mFail & " failed"
    Exit Function
Crash:
    Fail "stopped with an error during: " & stage, "error " & Err.Number & ": " & Err.Description, "no error"
    Resume Finish
End Function

Private Function Header() As String
    Dim s As String
    On Error Resume Next
    s = "O'zbek Alifbo self-test" & vbCr
    s = s & "Add-in version: " & UzVersion() & vbCr
    s = s & "Word: " & Application.Version & " (build " & Application.Build & ")" & vbCr
    s = s & "System: " & System.OperatingSystem & vbCr
    s = s & "Date: " & Format$(Now, "yyyy-mm-dd hh:nn") & vbCr
    Header = s
End Function


'-------------------------------------------------------------------------------
'  checks
'-------------------------------------------------------------------------------
Private Sub Check(ByVal nm As String, ByVal got As String, ByVal want As String)
    If StrComp(got, want, vbBinaryCompare) = 0 Then
        mPass = mPass + 1
    Else
        Fail nm, got, want
    End If
End Sub

Private Sub Fail(ByVal nm As String, ByVal got As String, ByVal want As String)
    mFail = mFail + 1
    mReport = mReport & "FAIL  " & nm & vbCr & "      got:  " & got & vbCr & "      want: " & want & vbCr
End Sub

' one word list entry: mode, input, expected
Private Sub W(ByVal mode As Long, ByVal inp As String, ByVal want As String)
    inp = T(inp)
    Check "mode " & mode & ": " & inp, UzTransliterate(inp, mode), T(want)
End Sub

' Lotin -> Kirill -> Lotin and Lotin -> Yangi -> Kirill -> Yangi -> Lotin
Private Sub R(ByVal s As String)
    Dim cyr As String, nw As String, cyr2 As String, nw2 As String
    s = T(s)
    UzSetOption "Typographic", InStr(1, s, ChrW(&H2BB), vbBinaryCompare) > 0
    cyr = UzTransliterate(s, 1)
    Check "round trip lat-cyr-lat: " & s, UzTransliterate(cyr, 2), s
    nw = UzTransliterate(s, 3)
    cyr2 = UzTransliterate(nw, 6)
    Check "new->cyr equals lat->cyr: " & s, cyr2, cyr
    nw2 = UzTransliterate(cyr2, 5)
    Check "cyr->new equals lat->new: " & s, nw2, nw
    Check "round trip new->lat: " & s, UzTransliterate(nw2, 4), s
End Sub


'-------------------------------------------------------------------------------
'  documents (each test creates its own document and closes it unsaved)
'-------------------------------------------------------------------------------
Private Sub NewDoc(ByVal txt As String)
    If Not mDoc Is Nothing Then mDoc.Close 0
    Set mDoc = Documents.Add
    mDoc.Content.Text = txt
End Sub

Private Sub CloseDoc()
    mDoc.Close 0
    Set mDoc = Nothing
End Sub

Private Function Body() As String
    Body = StripEnd(mDoc.Content.Text)
End Function

Private Function StripEnd(ByVal s As String) As String
    Do While Len(s) > 0
        Select Case Right$(s, 1)
        Case vbCr, vbLf, Chr$(7): s = Left$(s, Len(s) - 1)
        Case Else: Exit Do
        End Select
    Loop
    StripEnd = s
End Function

' formatting inside a word, header, links, changed-word count, single undo
Private Sub DocFormatting()
    Dim n As Long, ok As Boolean
    NewDoc "Salom, O'zbekiston! Bugun shahar juda go'zal. Sayt: www.kun.uz, pochta: info@gov.uz"
    mDoc.Range(9, 13).Font.Bold = True                  ' "zbek" inside O'zbekiston
    mDoc.Range(26, 32).Font.Color = 255                 ' "shahar"
    mDoc.Sections(1).Headers(1).Range.Text = "Choy va non"
    n = UzConvertActive(1)
    Check "document body", Body(), T("\u0421\u0430\u043B\u043E\u043C, \u040E\u0437\u0431\u0435\u043A\u0438\u0441\u0442\u043E\u043D! \u0411\u0443\u0433\u0443\u043D \u0448\u0430\u04B3\u0430\u0440 \u0436\u0443\u0434\u0430 \u0433\u045E\u0437\u0430\u043B. \u0421\u0430\u0439\u0442: www.kun.uz, \u043F\u043E\u0447\u0442\u0430: info@gov.uz")
    Check "document header", StripEnd(mDoc.Sections(1).Headers(1).Range.Text), T("\u0427\u043E\u0439 \u0432\u0430 \u043D\u043E\u043D")
    ok = (mDoc.Range(8, 12).Font.Bold = True) And (mDoc.Range(7, 8).Font.Bold = False) And (mDoc.Range(12, 17).Font.Bold = False)
    Check "bold kept inside a word", CStr(ok), "True"
    Check "colour kept", CStr(mDoc.Range(25, 30).Font.Color), "255"
    Check "changed word count", CStr(n), "11"
    mDoc.Undo
    Check "one undo step restores the text", Left$(Body(), 18), "Salom, O'zbekiston"
    CloseDoc
End Sub

Private Sub DocSelection()
    NewDoc "Birinchi gap. Ikkinchi gap."
    mDoc.Range(14, 27).Select
    UzConvertSelection 1
    Check "selection only", Body(), T("Birinchi gap. \u0418\u043A\u043A\u0438\u043D\u0447\u0438 \u0433\u0430\u043F.")
    CloseDoc
End Sub

Private Sub DocDirections()
    DocCase 1, "Bugun shahar go'zal: www.kun.uz", T("\u0411\u0443\u0433\u0443\u043D \u0448\u0430\u04B3\u0430\u0440 \u0433\u045E\u0437\u0430\u043B: www.kun.uz")
    DocCase 2, T("\u0411\u0443\u0433\u0443\u043D \u0448\u0430\u04B3\u0430\u0440 \u0433\u045E\u0437\u0430\u043B"), "Bugun shahar go'zal"
    DocCase 3, "Bugun shahar go'zal, info@gov.uz", T("Bugun \u015Fahar g\u00F6zal, info@gov.uz")
    DocCase 4, T("Bugun \u015Fahar g\u00F6zal"), "Bugun shahar go'zal"
    DocCase 5, T("\u0411\u0443\u0433\u0443\u043D \u0448\u0430\u04B3\u0430\u0440 \u0433\u045E\u0437\u0430\u043B"), T("Bugun \u015Fahar g\u00F6zal")
    DocCase 6, T("Bugun \u015Fahar g\u00F6zal, https://lex.uz/docs"), T("\u0411\u0443\u0433\u0443\u043D \u0448\u0430\u04B3\u0430\u0440 \u0433\u045E\u0437\u0430\u043B, https://lex.uz/docs")
End Sub

Private Sub DocCase(ByVal mode As Long, ByVal inp As String, ByVal want As String)
    NewDoc inp
    UzConvertActive mode
    Check "document, mode " & mode, Body(), want
    CloseDoc
End Sub

' a letter that starts with a table and has a hyperlink ending in a word
Private Sub DocTable(ByVal mode As Long, ByVal want1 As String, ByVal want2 As String, ByVal want3 As String)
    Dim tb As Table, at As Range
    NewDoc "Tabel" & vbCr & "Bugun choy "
    Set tb = mDoc.Tables.Add(mDoc.Paragraphs(1).Range, 1, 2)
    tb.Cell(1, 1).Range.Text = "Davlat shahar"
    tb.Cell(1, 2).Range.Text = "Choy"
    Set at = mDoc.Content
    at.SetRange mDoc.Content.End - 1, mDoc.Content.End - 1
    mDoc.Hyperlinks.Add Anchor:=at, Address:="http://kun.uz/", TextToDisplay:="sayt shahar"
    UzConvertActive mode
    Check "table, mode " & mode & ", cell 1", StripEnd(tb.Cell(1, 1).Range.Text), want1
    Check "table, mode " & mode & ", cell 2", StripEnd(tb.Cell(1, 2).Range.Text), want2
    Check "table, mode " & mode & ", paragraph", StripEnd(mDoc.Paragraphs(mDoc.Paragraphs.Count).Range.Text), want3
    Check "table, mode " & mode & ", link kept", mDoc.Hyperlinks.Count & " " & mDoc.Hyperlinks(1).Address, "1 http://kun.uz/"
    CloseDoc
End Sub

' Decodes \uXXXX escapes
Private Function T(ByVal s As String) As String
    Dim p As Long
    p = InStr(1, s, "\u", vbBinaryCompare)
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u", vbBinaryCompare)
    Loop
    T = s
End Function


'-------------------------------------------------------------------------------
'  GENERATED by build.js from tests/cases.json - do not edit by hand
'-------------------------------------------------------------------------------
'@@CASES@@
