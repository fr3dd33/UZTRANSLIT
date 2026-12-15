Attribute VB_Name = "UzAlifbo"
'===============================================================================
'  O'zbek Alifbo - Uzbek alphabet converter for Microsoft Word
'
'  Converts text between three Uzbek writing systems, in every direction:
'     Lotin   - official Latin script ........ O'  G'  Sh  Ch
'     Kirill  - Cyrillic script
'     Yangi   - Turkish-style Latin .......... O' -> O-umlaut, G' -> G-breve,
'                                              Sh -> S-cedilla, Ch -> C-cedilla
'
'  * Works on the selection, or on the whole document (body, headers, footers,
'    footnotes, endnotes, comments, text boxes) when nothing is selected.
'  * Keeps character formatting (bold, colour, fonts ... even inside a word).
'  * One conversion = one Undo step (Ctrl+Z).
'  * Leaves URLs, e-mail addresses and Roman numerals alone.
'
'  This file must stay pure ASCII: every non-ASCII character is written as
'  ChrW(&H....) or as a \uXXXX escape decoded by U(), so the module works with
'  any Windows code page.
'
'  Runs on Word for Windows and Word for Mac (2016 or later): the only
'  Windows API call (Unicode message box) is replaced by MsgBox on the Mac.
'===============================================================================
Option Explicit

#If Mac Then
' Word for Mac: MsgBox is Unicode already
#ElseIf VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

' Conversion modes (also usable from other macros: UzTransliterate "...", UZ_LAT_CYR)
Public Const UZ_LAT_CYR As Long = 1
Public Const UZ_CYR_LAT As Long = 2
Public Const UZ_LAT_NEW As Long = 3
Public Const UZ_NEW_LAT As Long = 4
Public Const UZ_CYR_NEW As Long = 5
Public Const UZ_NEW_CYR As Long = 6

Private Const APP_KEY As String = "UzAlifbo"
Private Const UZ_VERSION As String = "dev"     ' set by build.js from package.json
Private Const UNDEF As Long = 9999999          ' wdUndefined
Private Const FORWARD_ALL As Long = 1073741823     ' wdForward
Private Const BACKWARD_ALL As Long = -1073741823   ' wdBackward

' message box flags
Private Const MB_OKCANCEL As Long = &H1
Private Const MB_YESNO As Long = &H4
Private Const MB_ICONERROR As Long = &H10
Private Const MB_ICONQUESTION As Long = &H20
Private Const MB_ICONWARNING As Long = &H30
Private Const MB_ICONINFO As Long = &H40
Private Const IDOK As Long = 1
Private Const IDYES As Long = 6

' options (saved in HKCU\Software\VB and VBA Program Settings\UzAlifbo)
Private mTypo As Boolean          ' typographic apostrophes: o<U+02BB> g<U+02BB> and tutuq <U+02BC>
Private mSkipLinks As Boolean     ' do not touch URLs / e-mail addresses
Private mOptsLoaded As Boolean
Private mRibbon As Object
Private mSkipped As Long          ' words Word refused to change in the last conversion

' current token (filled by LoadToken), 1-based, zero padded at the end
Private mA() As Long              ' character codes
Private mL() As Long              ' lower-case character codes
Private mN As Long

' output segments of the last transliterated token:
' mSegLen(k) source characters became mSegOut(k)
Private mSegLen() As Long
Private mSegOut() As String
Private mSegN As Long


'===============================================================================
'  Macros (Developer > Macros, Quick Access Toolbar, keyboard shortcuts)
'===============================================================================
Public Sub UzLatinToCyrillic()
    RunConvert UZ_LAT_CYR
End Sub

Public Sub UzCyrillicToLatin()
    RunConvert UZ_CYR_LAT
End Sub

Public Sub UzLatinToNew()
    RunConvert UZ_LAT_NEW
End Sub

Public Sub UzNewToLatin()
    RunConvert UZ_NEW_LAT
End Sub

Public Sub UzCyrillicToNew()
    RunConvert UZ_CYR_NEW
End Sub

Public Sub UzNewToCyrillic()
    RunConvert UZ_NEW_CYR
End Sub

Public Sub UzHelp()
    Dim t As String
    t = "O\u02BBzbek Alifbo \u2014 Word uchun yozuv o\u02BBgiruvchi\n\n" &
        "Belgilangan matnni o\u02BBgiradi. Hech narsa belgilanmagan bo\u02BBlsa \u2014 butun hujjatni " &
        "(kolontitullar, izohlar va matn bloklari bilan).\n\n" &
        "   Lotin    O' G' Sh Ch\n" &
        "   \u041A\u0438\u0440\u0438\u043B\u043B   \u040E \u0492 \u0428 \u0427\n" &
        "   Yangi    \u00D6 \u011E \u015E \u00C7\n\n" &
        "Yangi alifbo:  O' \u2192 \u00D6,  G' \u2192 \u011E,  Sh \u2192 \u015E,  Ch \u2192 \u00C7\n\n" &
        "\u2022 Formatlash (qalin, rang, shrift) saqlanadi.\n" &
        "\u2022 Har bir o\u02BBgirish Ctrl+Z (Mac: Cmd+Z) bilan bir qadamda bekor qilinadi.\n" &
        "\u2022 Havolalar, e-mail manzillar va rim raqamlari (XXI, IV) o\u02BBzgartirilmaydi.\n" &
        "\u2022 \u00ABTipografik apostrof\u00BB yoqilsa, lotinda o\u02BB g\u02BB va tutuq belgisi \u02BC ishlatiladi; " &
        "aks holda oddiy ' belgisi.\n\n" &
        "Makroslar: UzLatinToCyrillic, UzCyrillicToLatin, UzLatinToNew, UzNewToLatin, UzCyrillicToNew, UzNewToCyrillic; " &
        "tekshiruv: UzSelfTest.\n\n" &
        "Versiya " & UZ_VERSION
    UMsg U(t), MB_ICONINFO
End Sub


'===============================================================================
'  Ribbon callbacks (customUI/customUI.xml)
'===============================================================================
Public Sub UzA_OnLoad(ByVal ribbon As Object)
    Set mRibbon = ribbon
End Sub

Public Sub UzA_OnAction(ByVal control As Object)
    Select Case control.Id
    Case "btnLatCyr": RunConvert UZ_LAT_CYR
    Case "btnCyrLat": RunConvert UZ_CYR_LAT
    Case "btnLatNew": RunConvert UZ_LAT_NEW
    Case "btnNewLat": RunConvert UZ_NEW_LAT
    Case "btnCyrNew": RunConvert UZ_CYR_NEW
    Case "btnNewCyr": RunConvert UZ_NEW_CYR
    Case "btnHelp": UzHelp
    End Select
End Sub

Public Sub UzA_GetPressed(ByVal control As Object, ByRef pressed)
    LoadOptions
    Select Case control.Id
    Case "chkTypo": pressed = mTypo
    Case "chkLinks": pressed = mSkipLinks
    Case Else: pressed = False
    End Select
End Sub

Public Sub UzA_OnToggle(ByVal control As Object, ByVal pressed As Boolean)
    LoadOptions
    Select Case control.Id
    Case "chkTypo"
        mTypo = pressed
        SaveOption "Typographic", pressed
    Case "chkLinks"
        mSkipLinks = pressed
        SaveOption "SkipLinks", pressed
    End Select
End Sub


'===============================================================================
'  Public helpers for other macros and automated tests
'===============================================================================
' Transliterate a plain string.  mode = UZ_LAT_CYR ... UZ_NEW_CYR
Public Function UzTransliterate(ByVal sText As String, ByVal mode As Long) As String
    Dim i As Long, j As Long, n As Long, res As String, tok As String
    LoadOptions
    n = Len(sText)
    i = 1
    Do While i <= n
        If IsTokenChar(CodeAt(sText, i), mode) Then
            j = i
            Do While j < n
                If Not IsTokenChar(CodeAt(sText, j + 1), mode) Then Exit Do
                j = j + 1
            Loop
            tok = Mid$(sText, i, j - i + 1)
            If mSkipLinks And SourceIsLatin(mode) And LooksLikeLink(sText, i, j) Then
                res = res & tok
            Else
                res = res & Translit(tok, mode)
            End If
            i = j + 1
        Else
            res = res & Mid$(sText, i, 1)
            i = i + 1
        End If
    Loop
    UzTransliterate = res
End Function

' Convert the whole active document without any prompt. Returns the number of changed words.
Public Function UzConvertActive(ByVal mode As Long) As Long
    LoadOptions
    UzConvertActive = DoConvert(mode, True)
End Function

' Convert the current selection without any prompt. Returns the number of changed words.
Public Function UzConvertSelection(ByVal mode As Long) As Long
    LoadOptions
    UzConvertSelection = DoConvert(mode, False)
End Function

' Brings the "O'zbek Alifbo" ribbon tab to the front
Public Sub UzShowTab()
    On Error Resume Next
    If Not mRibbon Is Nothing Then mRibbon.ActivateTab "UzA_Tab"
End Sub

' Version of this add-in, e.g. "1.1.0"
Public Function UzVersion() As String
    UzVersion = UZ_VERSION
End Function

' Current value of an option: name = "Typographic" or "SkipLinks"
Public Function UzGetOption(ByVal optName As String) As Boolean
    LoadOptions
    Select Case LCase$(optName)
    Case "typographic": UzGetOption = mTypo
    Case "skiplinks": UzGetOption = mSkipLinks
    End Select
End Function

' Change an option for this session and save it: name = "Typographic" or "SkipLinks"
Public Sub UzSetOption(ByVal optName As String, ByVal value As Boolean)
    LoadOptions
    Select Case LCase$(optName)
    Case "typographic": mTypo = value
    Case "skiplinks": mSkipLinks = value
    Case Else: Exit Sub
    End Select
    SaveOption optName, value
    If Not mRibbon Is Nothing Then mRibbon.Invalidate
End Sub


'===============================================================================
'  Document processing
'===============================================================================
Private Sub RunConvert(ByVal mode As Long)
    Dim whole As Boolean
    On Error GoTo Fail
    If Documents.Count = 0 Then
        UMsg U("Avval hujjat oching."), MB_ICONINFO
        Exit Sub
    End If
    LoadOptions
    If ActiveDocument.ProtectionType <> -1 Then          ' wdNoProtection
        UMsg U("Hujjat tahrirdan himoyalangan. Avval himoyani olib tashlang."), MB_ICONWARNING
        Exit Sub
    End If
    whole = (Selection.Start = Selection.End)
    If whole Then
        If UMsg(U("Matn belgilanmagan.\n\nButun hujjat o\u02BBgirilsinmi?\n\n") & ModeLabel(mode), _
                MB_YESNO Or MB_ICONQUESTION) <> IDYES Then Exit Sub
    End If
    If ActiveDocument.TrackRevisions Then
        If UMsg(U("\u00ABTrack Changes\u00BB (tuzatishlarni kuzatish) yoqilgan.\n" & _
                  "O\u02BBgirish kuzatuvsiz bajariladi, so\u02BBng kuzatish qayta yoqiladi. Davom etilsinmi?"), _
                MB_OKCANCEL Or MB_ICONWARNING) <> IDOK Then Exit Sub
    End If
    DoConvert mode, whole
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    UMsg U("Xatolik: ") & Err.Description, MB_ICONERROR
End Sub

Private Function DoConvert(ByVal mode As Long, ByVal whole As Boolean) As Long
    Dim doc As Document, hadTrack As Boolean, ur As Object, total As Long
    Dim errNo As Long, errMsg As String
    Set doc = ActiveDocument
    mSkipped = 0
    hadTrack = doc.TrackRevisions
    If hadTrack Then doc.TrackRevisions = False
    On Error Resume Next
    Set ur = Application.UndoRecord                     ' Word 2010+
    If Not ur Is Nothing Then ur.StartCustomRecord U("O\u02BBzbek Alifbo: ") & ModeLabel(mode)
    Err.Clear
    On Error GoTo Fail
    Application.ScreenUpdating = False
    If whole Then
        total = ConvertDocument(doc, mode)
    Else
        total = ConvertRange(Selection.Range, mode)
    End If
Finish:
    On Error Resume Next
    Application.ScreenUpdating = True
    If hadTrack Then doc.TrackRevisions = True
    If Not ur Is Nothing Then ur.EndCustomRecord
    SetStatus U("O\u02BBzbek Alifbo: ") & ModeLabel(mode) & " - " & total & U(" ta so\u02BBz o\u02BBgirildi.") & _
        IIf(mSkipped > 0, " " & mSkipped & U(" ta so\u02BBzni o\u02BBzgartirib bo\u02BBlmadi."), "")
    On Error GoTo 0
    If errNo <> 0 Then Err.Raise errNo, "UzAlifbo", errMsg
    DoConvert = total
    Exit Function
Fail:
    errNo = Err.Number
    errMsg = Err.Description
    Resume Finish
End Function

Private Function ConvertDocument(ByVal doc As Document, ByVal mode As Long) As Long
    Dim st As Range, s2 As Range, total As Long
    For Each st In doc.StoryRanges
        Set s2 = st
        Do While Not s2 Is Nothing
            total = total + ConvertRange(s2, mode)
            Set s2 = s2.NextStoryRange
        Loop
    Next st
    ConvertDocument = total
End Function

' Finds every word of the source script inside target and converts it in place.
Private Function ConvertRange(ByVal target As Range, ByVal mode As Long) As Long
    Dim r As Range, skips As Collection, src As String, dst As String, chars As String
    Dim startPos As Long, pos As Long, changed As Long, seen As Long, stalls As Long
    If target.Start >= target.End Then Exit Function
    If mSkipLinks And SourceIsLatin(mode) Then Set skips = FindLinks(target)
    ' Find the first letter of a word, then extend over the rest of it.
    ' No {n,m} quantifier: its separator follows the Windows list separator
    ' ("," or ";"), so such a pattern is invalid on many non-English systems.
    chars = TokenChars(mode)
    pos = target.Start
    Set r = target.Duplicate
    r.SetRange pos, pos
    SetupFind r, "[" & chars & "]", True
    ' The search always starts from a collapsed point. A range that starts in a
    ' table cell and ends past the table is widened by Word to whole rows, so
    ' searching "pos..end" can find the same letter again and loop forever.
    Do While r.Find.Execute
        If r.Start >= target.End Then Exit Do
        If r.Start < pos Then                           ' went backwards: never loop on it
            stalls = stalls + 1
            If stalls > 3 Then Exit Do
            r.SetRange pos, pos
        Else
            stalls = 0
            startPos = r.Start
            r.SetRange startPos, WordEnd(r, startPos, target.End, chars)
            src = r.Text
            dst = src
            ' A word next to a field or content-control marker can report more
            ' positions than letters: leave such a word alone rather than break it.
            If Len(src) = r.End - r.Start And Not InSkips(r, skips) Then dst = Translit(src, mode)
            If dst <> src Then
                If TryApplyToken(r, src, dst) Then
                    changed = changed + 1
                Else
                    dst = src
                    mSkipped = mSkipped + 1
                End If
            End If
            pos = startPos + Len(dst)
            If Len(src) <> r.End - r.Start And r.End > pos Then pos = r.End
            If Len(dst) = 0 Then pos = startPos + 1
            If pos >= target.End Then Exit Do
            r.SetRange pos, pos
            seen = seen + 1
            If (seen Mod 500) = 0 Then SetStatus U("O\u02BBzbek Alifbo: ") & seen & " ..."
        End If
    Loop
    ConvertRange = changed
End Function

Private Sub SetupFind(ByVal r As Range, ByVal pattern As String, ByVal wildcards As Boolean)
    With r.Find
        .ClearFormatting
        .Text = pattern
        .Forward = True
        .Wrap = 0                                       ' wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .MatchWildcards = wildcards
        On Error Resume Next                            ' options a user may have left on in the Find dialog
        .MatchPrefix = False
        .MatchSuffix = False
        .IgnorePunct = False
        .IgnoreSpace = False
        On Error GoTo 0
    End With
End Sub

' End of the word that starts at startPos: walks one visible character at a
' time (MoveEndWhile can step over hidden field and control markers).
Private Function WordEnd(ByVal r As Range, ByVal startPos As Long, ByVal limit As Long, ByRef chars As String) As Long
    Dim c As Range, k As Long, t As String
    Set c = r.Duplicate
    k = startPos + 1
    Do While k < limit
        c.SetRange k, k + 1
        t = c.Text
        If Len(t) <> 1 Or c.Start <> k Or c.End <> k + 1 Then Exit Do
        If InStr(1, chars, t, vbBinaryCompare) = 0 Then Exit Do
        k = k + 1
    Loop
    WordEnd = k
End Function

Private Function TryApplyToken(ByVal r As Range, ByRef src As String, ByRef dst As String) As Boolean
    On Error GoTo Failed
    ApplyToken r, src, dst
    TryApplyToken = True
    Exit Function
Failed:
End Function

' Replace the text of one word. If the word has mixed formatting, only the
' changed pieces are replaced (right to left) so every letter keeps its format.
Private Sub ApplyToken(ByVal r As Range, ByRef src As String, ByRef dst As String)
    Dim k As Long, p As Long, basePos As Long, off() As Long, sr As Range
    If Len(src) = 1 Or IsUniform(r) Then
        r.Text = dst
        Exit Sub
    End If
    basePos = r.Start
    ReDim off(1 To mSegN)
    p = 0
    For k = 1 To mSegN
        off(k) = p
        p = p + mSegLen(k)
    Next k
    For k = mSegN To 1 Step -1
        If mSegOut(k) <> Mid$(src, off(k) + 1, mSegLen(k)) Then
            Set sr = r.Duplicate
            sr.SetRange basePos + off(k), basePos + off(k) + mSegLen(k)
            sr.Text = mSegOut(k)
        End If
    Next k
End Sub

Private Function IsUniform(ByVal r As Range) As Boolean
    Dim f As Font
    Set f = r.Font
    If f.Name = "" Then Exit Function
    If f.Size = UNDEF Or f.Bold = UNDEF Or f.Italic = UNDEF Or f.Underline = UNDEF Then Exit Function
    If f.Color = UNDEF Or f.StrikeThrough = UNDEF Or f.Superscript = UNDEF Or f.Subscript = UNDEF Then Exit Function
    If f.Hidden = UNDEF Or f.SmallCaps = UNDEF Or f.AllCaps = UNDEF Then Exit Function
    If r.HighlightColorIndex = UNDEF Then Exit Function
    IsUniform = True
End Function

' Every character that can be part of a word of the source script, listed
' one by one (used both inside a [...] Find pattern and with MoveEndWhile)
Private Function TokenChars(ByVal mode As Long) As String
    Dim cls As String, k As Long
    If SourceIsLatin(mode) Then
        cls = LatinLetters() & ChrW(&HC7) & ChrW(&HE7) & ChrW(&HD6) & ChrW(&HF6) & _
              ChrW(&H11E) & ChrW(&H11F) & ChrW(&H15E) & ChrW(&H15F) & _
              "'`" & ChrW(&HB4) & ChrW(&H2BB) & ChrW(&H2BC) & ChrW(&H2018) & ChrW(&H2019)
    Else
        For k = &H410 To &H44F
            cls = cls & ChrW(k)
        Next k
        cls = cls & ChrW(&H401) & ChrW(&H451) & ChrW(&H40E) & ChrW(&H45E) & ChrW(&H492) & _
              ChrW(&H493) & ChrW(&H49A) & ChrW(&H49B) & ChrW(&H4B2) & ChrW(&H4B3)
    End If
    TokenChars = cls
End Function

Private Function LatinLetters() As String
    Dim k As Long, s As String
    For k = 65 To 90
        s = s & ChrW(k) & ChrW(k + 32)
    Next k
    LatinLetters = s
End Function

' Ranges holding URLs, www addresses, e-mails and bare domains (kun.uz).
' Plain-text searches for "://", "www.", "@" and ".uz" etc., each widened to the
' surrounding address characters: no wildcards, so it works in every locale.
Private Function FindLinks(ByVal target As Range) As Collection
    Dim col As New Collection, lit As Variant, r As Range, w As Range, nx As Range
    Dim urlc As String, k As Long, ok As Boolean, pos As Long, stalls As Long
    For k = 48 To 57
        urlc = urlc & ChrW(k)
    Next k
    urlc = urlc & LatinLetters() & "./:_=&%#~+-?@"
    For Each lit In Array("://", "www.", "@", ".uz", ".com", ".ru", ".org", ".net", ".gov", ".edu", ".io", ".info")
        pos = target.Start
        stalls = 0
        Set r = target.Duplicate
        r.SetRange pos, pos                             ' collapsed: see ConvertRange
        SetupFind r, CStr(lit), False
        Do While r.Find.Execute
            If r.Start >= target.End Then Exit Do
            If r.Start < pos Then                       ' went backwards: never loop on it
                stalls = stalls + 1
                If stalls > 3 Then Exit Do
                r.SetRange pos, pos
                GoTo NextMatch
            End If
            stalls = 0
            ok = True
            If Left$(lit, 1) = "." Then                 ' a domain ending must end the word: kun.uz, not .uzbek
                Set nx = r.Duplicate
                nx.Collapse 0                           ' wdCollapseEnd
                nx.MoveEnd 1, 1                         ' one character
                ok = Not (nx.Text Like "[A-Za-z0-9]")
            End If
            If ok Then
                Set w = r.Duplicate
                w.MoveStartWhile urlc, BACKWARD_ALL
                w.MoveEndWhile urlc, FORWARD_ALL
                col.Add w
            End If
            If r.End >= target.End Then Exit Do
            pos = r.End
            r.SetRange pos, pos
NextMatch:
        Loop
    Next lit
    Set FindLinks = col
End Function

Private Function InSkips(ByVal r As Range, ByVal skips As Collection) As Boolean
    Dim s As Variant
    If skips Is Nothing Then Exit Function
    For Each s In skips
        If r.Start < s.End And r.End > s.Start Then
            InSkips = True
            Exit Function
        End If
    Next s
End Function

' Same idea for plain strings: the whitespace-delimited chunk around a word
Private Function LooksLikeLink(ByRef sText As String, ByVal i As Long, ByVal j As Long) As Boolean
    Dim a As Long, b As Long
    a = i
    b = j
    Do While a > 1
        If IsSpaceCode(CodeAt(sText, a - 1)) Then Exit Do
        a = a - 1
    Loop
    Do While b < Len(sText)
        If IsSpaceCode(CodeAt(sText, b + 1)) Then Exit Do
        b = b + 1
    Loop
    LooksLikeLink = IsLinkText(Mid$(sText, a, b - a + 1))
End Function

Private Function IsLinkText(ByVal w As String) As Boolean
    Dim t As Variant, p As Long, after As String
    w = LCase$(w)
    If InStr(w, "@") > 0 Or InStr(w, "://") > 0 Or InStr(w, "www.") > 0 Then
        IsLinkText = True
        Exit Function
    End If
    For Each t In Array(".uz", ".com", ".ru", ".org", ".net", ".gov", ".edu", ".io", ".info")
        p = InStr(2, w, t)
        If p > 0 Then
            after = Mid$(w, p + Len(t), 1)
            If after = "" Or InStr("/.,;:!?)""" & ChrW(&HBB) & ChrW(&H201D), after) > 0 Then
                IsLinkText = True
                Exit Function
            End If
        End If
    Next t
End Function


'===============================================================================
'  Transliteration engine (one word at a time)
'===============================================================================
Private Function Translit(ByRef s As String, ByVal mode As Long) As String
    Select Case mode
    Case UZ_LAT_CYR: Translit = ToCyr(s, False)
    Case UZ_NEW_CYR: Translit = ToCyr(s, True)
    Case UZ_CYR_LAT: Translit = FromCyr(s, False)
    Case UZ_CYR_NEW: Translit = FromCyr(s, True)
    Case UZ_LAT_NEW: Translit = LatToNew(s)
    Case UZ_NEW_LAT: Translit = NewToLat(s)
    Case Else
        LoadToken s
        Emit mN, s
        Translit = s
    End Select
End Function

' Lotin / Yangi  ->  Kirill
Private Function ToCyr(ByRef s As String, ByVal srcNew As Boolean) As String
    Dim i As Long, c As Long, lc As Long, nx As Long, up As Boolean
    LoadToken s
    If IsRoman(s) Then
        Emit mN, s
        ToCyr = s
        Exit Function
    End If
    i = 1
    Do While i <= mN
        c = mA(i)
        lc = mL(i)
        nx = mL(i + 1)
        up = (c <> lc)
        Select Case lc
        Case 115                                        ' s
            If nx = 104 And Not srcNew Then             ' sh
                Emit 2, Cy(&H448, up)
                i = i + 2
            ElseIf IsApos(mA(i + 1)) And mL(i + 2) = 104 Then   ' s'h (Is'hoq)
                Emit 3, Cy(&H441, up) & Cy(&H4B3, IsUp(mA(i + 2)))
                i = i + 3
            Else
                Emit 1, Cy(&H441, up)
                i = i + 1
            End If
        Case 99                                         ' c
            If nx = 104 And Not srcNew Then             ' ch
                Emit 2, Cy(&H447, up)
                i = i + 2
            Else
                Emit 1, Cy(&H446, up)
                i = i + 1
            End If
        Case 111                                        ' o
            If OApos(i) Then                            ' o'
                Emit 2, Cy(&H45E, up)
                i = i + 2
            Else
                Emit 1, Cy(&H43E, up)
                i = i + 1
            End If
        Case 103                                        ' g
            If IsApos(mA(i + 1)) Then                   ' g'
                Emit 2, Cy(&H493, up)
                i = i + 2
            Else
                Emit 1, Cy(&H433, up)
                i = i + 1
            End If
        Case 116                                        ' t  (ts -> ts-letter in tsex, -tsiya, -tsion)
            If nx = 115 And (i = 1 Or (mL(i + 2) = 105 And ((mL(i + 3) = 121 And mL(i + 4) = 97) Or mL(i + 3) = 111))) Then
                Emit 2, Cy(&H446, up)
                i = i + 2
            Else
                Emit 1, Cy(&H442, up)
                i = i + 1
            End If
        Case 121                                        ' y
            If nx = 111 And Not OApos(i + 1) Then       ' yo   (but yo'l -> y + o')
                Emit 2, Cy(&H451, up)
                i = i + 2
            ElseIf nx = 117 Then                        ' yu
                Emit 2, Cy(&H44E, up)
                i = i + 2
            ElseIf nx = 97 Then                         ' ya
                Emit 2, Cy(&H44F, up)
                i = i + 2
            ElseIf nx = 101 Then                        ' ye  (obyekt -> hard sign + ye)
                If i > 1 And IsLatConsonant(mL(i - 1)) Then
                    Emit 2, Cy(&H44A, up) & Cy(&H435, IsUp(mA(i + 1)))
                Else
                    Emit 2, Cy(&H435, up)
                End If
                i = i + 2
            Else
                Emit 1, Cy(&H439, up)
                i = i + 1
            End If
        Case 101                                        ' e  (word start / after vowel -> e-reversed)
            If i = 1 Then
                Emit 1, Cy(&H44D, up)
            ElseIf Not IsLatLetter(mA(i - 1)) Or IsLatVowel(mL(i - 1)) Then
                Emit 1, Cy(&H44D, up)
            Else
                Emit 1, Cy(&H435, up)
            End If
            i = i + 1
        Case 104: Emit 1, Cy(&H4B3, up): i = i + 1      ' h
        Case 120: Emit 1, Cy(&H445, up): i = i + 1      ' x
        Case 113: Emit 1, Cy(&H49B, up): i = i + 1      ' q
        Case 106: Emit 1, Cy(&H436, up): i = i + 1      ' j
        Case &HF6: Emit 1, Cy(&H45E, up): i = i + 1     ' o-umlaut
        Case &H11F: Emit 1, Cy(&H493, up): i = i + 1    ' g-breve
        Case &H15F: Emit 1, Cy(&H448, up): i = i + 1    ' s-cedilla
        Case &HE7: Emit 1, Cy(&H447, up): i = i + 1     ' c-cedilla
        Case 97 To 122
            Emit 1, Cy(LatSimple(lc), up)
            i = i + 1
        Case Else
            If IsApos(c) And BetweenLetters(i) Then     ' tutuq belgisi -> hard sign
                Emit 1, Cy(&H44A, IsUp(mA(i - 1)) And IsUp(mA(i + 1)))
            Else
                Emit 1, ChrW(c)
            End If
            i = i + 1
        End Select
    Loop
    SoftSignWords s
    ToCyr = Joined()
End Function

' Kirill  ->  Lotin / Yangi
Private Function FromCyr(ByRef s As String, ByVal toNew As Boolean) As String
    Dim i As Long, c As Long, lc As Long, pv As Long, up As Boolean, o As String
    LoadToken s
    For i = 1 To mN
        c = mA(i)
        lc = mL(i)
        up = (c <> lc)
        If i > 1 Then pv = mL(i - 1) Else pv = 0
        Select Case lc
        Case &H430: o = "a"
        Case &H431: o = "b"
        Case &H432: o = "v"
        Case &H433: o = "g"
        Case &H434: o = "d"
        Case &H435                                      ' ye at word start, after a vowel or a sign
            If i = 1 Or Not IsUzCyr(mA(i - 1)) Or IsCyrVowel(pv) Or pv = &H44A Or pv = &H44C Then
                o = "ye"
            Else
                o = "e"
            End If
        Case &H451: o = "yo"
        Case &H436: o = "j"
        Case &H437: o = "z"
        Case &H438: o = "i"
        Case &H439: o = "y"
        Case &H43A: o = "k"
        Case &H43B: o = "l"
        Case &H43C: o = "m"
        Case &H43D: o = "n"
        Case &H43E: o = "o"
        Case &H43F: o = "p"
        Case &H440: o = "r"
        Case &H441                                      ' s + ha  ->  s'h  (Is'hoq)
            If mL(i + 1) = &H4B3 And Not toNew Then o = "s" & Tutuq() Else o = "s"
        Case &H442: o = "t"
        Case &H443: o = "u"
        Case &H444: o = "f"
        Case &H445: o = "x"
        Case &H446                                      ' ts after a vowel, s otherwise
            If i > 1 And IsCyrVowel(pv) Then o = "ts" Else o = "s"
        Case &H447
            If toNew Then o = ChrW(&HE7) Else o = "ch"
        Case &H448, &H449
            If toNew Then o = ChrW(&H15F) Else o = "sh"
        Case &H44A                                      ' hard sign
            Select Case mL(i + 1)
            Case &H435, &H451, &H44E, &H44F: o = ""      ' obyekt
            Case Else
                If pv = &H45E Then o = "" Else o = Tutuq()
            End Select
        Case &H44B: o = "i"
        Case &H44C: o = ""                              ' soft sign
        Case &H44D: o = "e"
        Case &H44E: o = "yu"
        Case &H44F: o = "ya"
        Case &H45E
            If toNew Then o = ChrW(&HF6) Else o = "o" & OMark()
        Case &H49B: o = "q"
        Case &H493
            If toNew Then o = ChrW(&H11F) Else o = "g" & OMark()
        Case &H4B3: o = "h"
        Case Else: o = ChrW(c): up = False
        End Select
        If up And Len(o) > 0 Then o = CaseOut(o, AllCapsAt(i))
        Emit 1, o
    Next i
    FromCyr = Joined()
End Function

' Lotin -> Yangi :  o' -> o-umlaut, g' -> g-breve, sh -> s-cedilla, ch -> c-cedilla
Private Function LatToNew(ByRef s As String) As String
    Dim i As Long, c As Long, lc As Long, nx As Long, up As Boolean
    LoadToken s
    i = 1
    Do While i <= mN
        c = mA(i)
        lc = mL(i)
        nx = mL(i + 1)
        up = (c <> lc)
        If lc = 115 And nx = 104 Then
            Emit 2, Lt(&H15F, up)
            i = i + 2
        ElseIf lc = 99 And nx = 104 Then
            Emit 2, Lt(&HE7, up)
            i = i + 2
        ElseIf lc = 115 And IsApos(mA(i + 1)) And mL(i + 2) = 104 Then   ' s'h -> sh
            Emit 3, ChrW(c) & ChrW(mA(i + 2))
            i = i + 3
        ElseIf lc = 111 And OApos(i) Then
            Emit 2, Lt(&HF6, up)
            i = i + 2
        ElseIf lc = 103 And IsApos(mA(i + 1)) Then
            Emit 2, Lt(&H11F, up)
            i = i + 2
        Else
            Emit 1, ChrW(c)
            i = i + 1
        End If
    Loop
    LatToNew = Joined()
End Function

' Yangi -> Lotin
Private Function NewToLat(ByRef s As String) As String
    Dim i As Long, c As Long, lc As Long, up As Boolean, o As String
    LoadToken s
    For i = 1 To mN
        c = mA(i)
        lc = mL(i)
        up = (c <> lc)
        Select Case lc
        Case &H15F: o = "sh"
        Case &HE7: o = "ch"
        Case &HF6: o = "o" & OMark()
        Case &H11F: o = "g" & OMark()
        Case 115                                        ' s + h stays two letters: s'h
            If mL(i + 1) = 104 Then o = "s" & Tutuq() Else o = "s"
        Case Else
            o = ChrW(c)
            up = False
        End Select
        If up Then o = CaseOut(o, AllCapsAt(i))
        Emit 1, o
    Next i
    NewToLat = Joined()
End Function

' Common words whose Cyrillic spelling has a soft sign that Latin does not show
Private Sub SoftSignWords(ByRef s As String)
    Dim w As String, pos As Long, k As Long, p As Long, up As Boolean
    w = LCase$(s)
    Select Case w
    Case "yanvar", "fevral", "aprel", "iyun", "iyul", "sentyabr", "oktyabr", "noyabr", "dekabr"
        pos = mN
    Case Else
        If Left$(w, 9) = "kompyuter" Then pos = 4
    End Select
    If pos < 2 Then Exit Sub
    up = IsUp(mA(pos)) And IsUp(mA(pos - 1))
    p = 0
    For k = 1 To mSegN
        p = p + mSegLen(k)
        If p >= pos Then
            mSegOut(k) = mSegOut(k) & Cy(&H44C, up)
            Exit Sub
        End If
    Next k
End Sub


'===============================================================================
'  Engine helpers
'===============================================================================
Private Sub LoadToken(ByRef s As String)
    Dim i As Long
    mN = Len(s)
    ReDim mA(0 To mN + 5)
    ReDim mL(0 To mN + 5)
    For i = 1 To mN
        mA(i) = AscW(Mid$(s, i, 1)) And &HFFFF&
        mL(i) = LowerCode(mA(i))
    Next i
    mSegN = 0
    ReDim mSegLen(1 To mN + 1)
    ReDim mSegOut(1 To mN + 1)
End Sub

Private Sub Emit(ByVal srcLen As Long, ByRef outText As String)
    mSegN = mSegN + 1
    mSegLen(mSegN) = srcLen
    mSegOut(mSegN) = outText
End Sub

Private Function Joined() As String
    Dim k As Long, r As String
    For k = 1 To mSegN
        r = r & mSegOut(k)
    Next k
    Joined = r
End Function

' o followed by an apostrophe means o' when a letter follows, or when the mark
' is one that is never a closing quote (U+02BB, `, U+2018)
Private Function OApos(ByVal i As Long) As Boolean
    Dim a As Long
    If mL(i) <> 111 Then Exit Function
    a = mA(i + 1)
    If Not IsApos(a) Then Exit Function
    OApos = IsLatLetter(mA(i + 2)) Or a = &H2BB Or a = 96 Or a = &H2018
End Function

Private Function BetweenLetters(ByVal i As Long) As Boolean
    If i <= 1 Or i >= mN Then Exit Function
    BetweenLetters = IsLatLetter(mA(i - 1)) And IsLatLetter(mA(i + 1))
End Function

' Is the word written in capitals around position i?  (SH vs Sh)
Private Function AllCapsAt(ByVal i As Long) As Boolean
    Dim nx As Long, pv As Long
    nx = mA(i + 1)
    If IsLatLetter(nx) Or IsUzCyr(nx) Then
        AllCapsAt = IsUp(nx)
        Exit Function
    End If
    If i > 1 Then
        pv = mA(i - 1)
        If IsLatLetter(pv) Or IsUzCyr(pv) Then AllCapsAt = IsUp(pv)
    End If
End Function

Private Function CaseOut(ByVal o As String, ByVal allCaps As Boolean) As String
    Dim k As Long, r As String
    For k = 1 To Len(o)
        If k = 1 Or allCaps Then
            r = r & ChrW(UpperCode(AscW(Mid$(o, k, 1)) And &HFFFF&))
        Else
            r = r & Mid$(o, k, 1)
        End If
    Next k
    CaseOut = r
End Function

Private Function Cy(ByVal lowerCode As Long, ByVal up As Boolean) As String
    If up Then Cy = ChrW(UpperCode(lowerCode)) Else Cy = ChrW(lowerCode)
End Function

Private Function Lt(ByVal lowerCode As Long, ByVal up As Boolean) As String
    If up Then Lt = ChrW(UpperCode(lowerCode)) Else Lt = ChrW(lowerCode)
End Function

Private Function LatSimple(ByVal lc As Long) As Long
    Select Case lc
    Case 97: LatSimple = &H430      ' a
    Case 98: LatSimple = &H431      ' b
    Case 100: LatSimple = &H434     ' d
    Case 102: LatSimple = &H444     ' f
    Case 105: LatSimple = &H438     ' i
    Case 107: LatSimple = &H43A     ' k
    Case 108: LatSimple = &H43B     ' l
    Case 109: LatSimple = &H43C     ' m
    Case 110: LatSimple = &H43D     ' n
    Case 112: LatSimple = &H43F     ' p
    Case 114: LatSimple = &H440     ' r
    Case 117: LatSimple = &H443     ' u
    Case 118, 119: LatSimple = &H432 ' v, w
    Case 122: LatSimple = &H437     ' z
    Case Else: LatSimple = lc
    End Select
End Function

Private Function OMark() As String              ' the mark in o' and g'
    If mTypo Then OMark = ChrW(&H2BB) Else OMark = "'"
End Function

Private Function Tutuq() As String              ' tutuq belgisi (hard sign)
    If mTypo Then Tutuq = ChrW(&H2BC) Else Tutuq = "'"
End Function

Private Function LowerCode(ByVal c As Long) As Long
    Select Case c
    Case 65 To 90, &HC0 To &HD6, &HD8 To &HDE: LowerCode = c + 32
    Case &H410 To &H42F: LowerCode = c + 32
    Case &H400 To &H40F: LowerCode = c + &H50
    Case &H11E, &H15E, &H492, &H49A, &H4B2: LowerCode = c + 1
    Case &H130: LowerCode = 105
    Case Else: LowerCode = c
    End Select
End Function

Private Function UpperCode(ByVal c As Long) As Long
    Select Case c
    Case 97 To 122, &HE0 To &HF6, &HF8 To &HFE: UpperCode = c - 32
    Case &H430 To &H44F: UpperCode = c - 32
    Case &H450 To &H45F: UpperCode = c - &H50
    Case &H11F, &H15F, &H493, &H49B, &H4B3: UpperCode = c - 1
    Case Else: UpperCode = c
    End Select
End Function

Private Function IsUp(ByVal c As Long) As Boolean
    IsUp = (LowerCode(c) <> c)
End Function

Private Function IsLatLetter(ByVal c As Long) As Boolean
    Select Case c
    Case 65 To 90, 97 To 122, &HC7, &HE7, &HD6, &HF6, &H11E, &H11F, &H15E, &H15F
        IsLatLetter = True
    End Select
End Function

Private Function IsLatVowel(ByVal lc As Long) As Boolean
    Select Case lc
    Case 97, 101, 105, 111, 117, &HF6
        IsLatVowel = True
    End Select
End Function

Private Function IsLatConsonant(ByVal lc As Long) As Boolean
    Select Case lc
    Case 98 To 100, 102 To 104, 106 To 110, 112 To 116, 118 To 122, &HE7, &H11F, &H15F
        IsLatConsonant = True
    End Select
End Function

Private Function IsUzCyr(ByVal c As Long) As Boolean
    Select Case c
    Case &H410 To &H44F, &H401, &H451, &H40E, &H45E, &H492, &H493, &H49A, &H49B, &H4B2, &H4B3
        IsUzCyr = True
    End Select
End Function

Private Function IsCyrVowel(ByVal lc As Long) As Boolean
    Select Case lc
    Case &H430, &H435, &H451, &H438, &H43E, &H443, &H44B, &H44D, &H44E, &H44F, &H45E
        IsCyrVowel = True
    End Select
End Function

Private Function IsApos(ByVal c As Long) As Boolean
    Select Case c
    Case 39, 96, &HB4, &H2BB, &H2BC, &H2018, &H2019
        IsApos = True
    End Select
End Function

Private Function IsSpaceCode(ByVal c As Long) As Boolean
    Select Case c
    Case 9, 10, 11, 12, 13, 32, &HA0, &H2002 To &H200B
        IsSpaceCode = True
    End Select
End Function

Private Function SourceIsLatin(ByVal mode As Long) As Boolean
    SourceIsLatin = (mode <> UZ_CYR_LAT And mode <> UZ_CYR_NEW)
End Function

Private Function IsTokenChar(ByVal c As Long, ByVal mode As Long) As Boolean
    If SourceIsLatin(mode) Then
        IsTokenChar = IsLatLetter(c) Or IsApos(c)
    Else
        IsTokenChar = IsUzCyr(c)
    End If
End Function

Private Function CodeAt(ByRef s As String, ByVal i As Long) As Long
    CodeAt = AscW(Mid$(s, i, 1)) And &HFFFF&
End Function

Private Function IsRoman(ByRef s As String) As Boolean
    Dim k As Long, v As Long, prev As Long, total As Long
    If Len(s) = 0 Or Len(s) > 15 Then Exit Function
    For k = 1 To Len(s)
        If InStr(1, "IVXLCDM", Mid$(s, k, 1), vbBinaryCompare) = 0 Then Exit Function
    Next k
    For k = Len(s) To 1 Step -1
        v = RomanValue(Mid$(s, k, 1))
        If v < prev Then
            total = total - v
        Else
            total = total + v
            prev = v
        End If
    Next k
    If total > 0 And total < 4000 Then IsRoman = (ToRoman(total) = s)
End Function

Private Function RomanValue(ByVal ch As String) As Long
    RomanValue = Choose(InStr(1, "IVXLCDM", ch, vbBinaryCompare), 1, 5, 10, 50, 100, 500, 1000)
End Function

Private Function ToRoman(ByVal v As Long) As String
    Dim vals As Variant, syms As Variant, k As Long, r As String
    vals = Array(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
    syms = Array("M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I")
    For k = 0 To 12
        Do While v >= vals(k)
            r = r & syms(k)
            v = v - vals(k)
        Loop
    Next k
    ToRoman = r
End Function


'===============================================================================
'  Options, messages, labels
'===============================================================================
Private Sub LoadOptions()
    If mOptsLoaded Then Exit Sub
    mTypo = (GetSetting(APP_KEY, "Options", "Typographic", "0") = "1")
    mSkipLinks = (GetSetting(APP_KEY, "Options", "SkipLinks", "1") = "1")
    mOptsLoaded = True
End Sub

Private Sub SaveOption(ByVal key As String, ByVal value As Boolean)
    If value Then
        SaveSetting APP_KEY, "Options", key, "1"
    Else
        SaveSetting APP_KEY, "Options", key, "0"
    End If
End Sub

Private Function ModeLabel(ByVal mode As Long) As String
    Dim lat As String, cyr As String, nw As String
    lat = "Lotin"
    cyr = U("\u041A\u0438\u0440\u0438\u043B\u043B")
    nw = U("Yangi alifbo (\u00D6 \u011E \u015E \u00C7)")
    Select Case mode
    Case UZ_LAT_CYR: ModeLabel = lat & U(" \u2192 ") & cyr
    Case UZ_CYR_LAT: ModeLabel = cyr & U(" \u2192 ") & lat
    Case UZ_LAT_NEW: ModeLabel = lat & U(" \u2192 ") & nw
    Case UZ_NEW_LAT: ModeLabel = nw & U(" \u2192 ") & lat
    Case UZ_CYR_NEW: ModeLabel = cyr & U(" \u2192 ") & nw
    Case UZ_NEW_CYR: ModeLabel = nw & U(" \u2192 ") & cyr
    End Select
End Function

' Unicode message box (VBA's MsgBox cannot show Cyrillic on every system)
Private Function UMsg(ByVal sText As String, ByVal flags As Long) As Long
    Dim cap As String
    cap = U("O\u02BBzbek Alifbo")
#If Mac Then
    UMsg = MsgBox(sText, flags, cap)                    ' same flag and result values
#Else
    UMsg = MessageBoxW(0, StrPtr(sText), StrPtr(cap), flags Or &H2000& Or &H10000)
#End If
End Function

' Status bar text; never lets a missing status bar stop a conversion
Private Sub SetStatus(ByVal s As String)
    On Error Resume Next
    Application.StatusBar = s
End Sub

' Decodes \uXXXX escapes
Private Function U(ByVal s As String) As String
    Dim p As Long
    s = Replace(s, "\n", vbNewLine)
    p = InStr(1, s, "\u", vbBinaryCompare)
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u", vbBinaryCompare)
    Loop
    U = s
End Function
