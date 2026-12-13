Attribute VB_Name = "VTWordNumberFormat"
Option Explicit
Option Private Module

' The number format: numbering mode and separator, the saved preference, heading scopes and heading numbers.

' Equation numbering style chosen or worked out per document in this Word
' session ("mode|separator|custom format", keyed by FullName). Written into
' the document only as MathType keeps it (MTEquationNumber2), when the format
' is chosen.
Private VT_WORD_SESSION_NUMBERING As Collection
Private VT_WORD_NUMBERING_SCOPE_DEPTH As Long
Private VT_WORD_NUMBERING_SCOPE_CACHED As Boolean
Private VT_WORD_NUMBERING_SCOPE_KEY As String
Private VT_WORD_NUMBERING_SCOPE_MODE As String
Private VT_WORD_NUMBERING_SCOPE_SEPARATOR As String
Private VT_WORD_NUMBERING_SCOPE_PATTERN As String
Private VT_WORD_NUMBERING_PREFERENCE_CACHE_LOADED As Boolean
Private VT_WORD_NUMBERING_PREFERENCE_CACHE_AVAILABLE As Boolean
Private VT_WORD_NUMBERING_PREFERENCE_CACHE_MODE As String
Private VT_WORD_NUMBERING_PREFERENCE_CACHE_SEPARATOR As String
Private VT_WORD_NUMBERING_PREFERENCE_CACHE_PATTERN As String
' Custom number formats (MathType's MTEquationNumber2, see VTNumberPatternSegments).
Public Const VT_WORD_MATHTYPE_FORMAT_PROPERTY As String = "MTEquationNumber2"
Public Const VT_WORD_MATHTYPE_CUSTOM_PROPERTY As String = "MTCustomEquationNumber"
Private Const VT_NUMBER_PATTERN_PARTS As String = "CSE"
Private Const VT_NUMBER_PATTERN_STYLES As String = "1IiAa"
Private Const VT_NUMBER_PATTERN_MAX_LENGTH As Long = 255

Public Sub VTApplyEquationNumberingFormatPreset(ByVal selectedIndex As Integer)
    Dim numberingMode As String
    Dim separatorText As String

    If selectedIndex < 0 Or selectedIndex > 4 Then Exit Sub
    VTPresetNumbering selectedIndex, numberingMode, separatorText
    VTApplyEquationNumberingFormat numberingMode, separatorText, ""
End Sub

' A custom format (MathType's pattern) for the active document.
Public Sub VTApplyEquationNumberingFormatPattern(ByVal pattern As String)
    Dim numberingMode As String
    Dim separatorText As String

    VTCustomNumbering pattern, numberingMode, separatorText
    VTApplyEquationNumberingFormat numberingMode, separatorText, pattern
End Sub

Private Sub VTApplyEquationNumberingFormat( _
    ByVal numberingMode As String, _
    ByVal separatorText As String, _
    ByVal pattern As String)

    Dim updated As Long

    On Error GoTo Failed
    If Documents.Count = 0 Then
        Err.Raise vbObjectError + 7401, "VisualTeX", _
            "Open a Word document first."
    End If

    VTSetEquationNumberingFormat _
        ActiveDocument, numberingMode, separatorText, pattern
    VTInvalidateWordEquationNumberingFormatControl
    updated = VTUpdateEquationNumbersCore(ActiveDocument, False)
    ' Where MathType reads it, so MathType's own numbers continue in it.
    VTWriteMathTypeNumberFormat ActiveDocument, numberingMode, separatorText, pattern
    Application.StatusBar = "VisualTeX: updated " & CStr(updated) & _
        " equation numbers."
    Exit Sub

Failed:
    VTShowError "equation numbering format", Err.Number, Err.Description
End Sub

Public Function VTTryReadEquationNumberingPreference( _
    ByRef numberingMode As String, _
    ByRef separatorText As String, _
    Optional ByRef pattern As String) As Boolean

    Dim encodedPreference As String
    Dim preferenceLine As String
    Dim fields As Variant
    Dim storedMode As String
    Dim storedSeparator As String
    Dim storedPattern As String

    numberingMode = ""
    separatorText = ""
    pattern = ""

    If VT_WORD_NUMBERING_PREFERENCE_CACHE_LOADED Then
        If VT_WORD_NUMBERING_PREFERENCE_CACHE_AVAILABLE Then
            numberingMode = VT_WORD_NUMBERING_PREFERENCE_CACHE_MODE
            separatorText = VT_WORD_NUMBERING_PREFERENCE_CACHE_SEPARATOR
            pattern = VT_WORD_NUMBERING_PREFERENCE_CACHE_PATTERN
            VTTryReadEquationNumberingPreference = True
        End If
        Exit Function
    End If

    On Error GoTo PreferenceUnavailable
    encodedPreference = VTFileBridgeCall( _
        "ReadVisualTeXNumberingPreference", "")
    If Len(encodedPreference) = 0 Then
        VT_WORD_NUMBERING_PREFERENCE_CACHE_LOADED = True
        VT_WORD_NUMBERING_PREFERENCE_CACHE_AVAILABLE = False
        Exit Function
    End If
    preferenceLine = VTBase64UrlDecodeUtf8(encodedPreference)
    If Len(preferenceLine) = 0 Or Len(preferenceLine) > 1000 Then Exit Function

    ' "mode|separator", or "mode|separator|custom format" (which may hold |).
    fields = Split(preferenceLine, "|", 3)
    If UBound(fields) < 1 Then Exit Function
    storedMode = LCase$(Trim$(CStr(fields(0))))
    storedSeparator = Trim$(CStr(fields(1)))
    If UBound(fields) = 2 Then
        storedPattern = Replace$(Replace$(CStr(fields(2)), vbCr, ""), vbLf, "")
        If Len(VTNumberPatternProblem(storedPattern)) > 0 Or _
           VTNumberPatternPresetIndex(storedPattern) >= 0 Then storedPattern = ""
    End If
    Select Case storedMode
        Case VT_WORD_NUMBERING_MODE_SEQUENCE
            storedSeparator = "."
        Case VT_WORD_NUMBERING_MODE_CHAPTER, _
             VT_WORD_NUMBERING_MODE_SECTION
            If storedSeparator <> "." And storedSeparator <> "-" Then _
                Exit Function
        Case Else
            Exit Function
    End Select

    If Len(storedPattern) > 0 Then VTCustomNumbering storedPattern, storedMode, storedSeparator
    numberingMode = storedMode
    separatorText = storedSeparator
    pattern = storedPattern
    VT_WORD_NUMBERING_PREFERENCE_CACHE_LOADED = True
    VT_WORD_NUMBERING_PREFERENCE_CACHE_AVAILABLE = True
    VT_WORD_NUMBERING_PREFERENCE_CACHE_MODE = storedMode
    VT_WORD_NUMBERING_PREFERENCE_CACHE_SEPARATOR = storedSeparator
    VT_WORD_NUMBERING_PREFERENCE_CACHE_PATTERN = storedPattern
    VTTryReadEquationNumberingPreference = True
    Exit Function

PreferenceUnavailable:
    Err.Clear
End Function

Private Sub VTWriteEquationNumberingPreference( _
    ByVal numberingMode As String, _
    ByVal separatorText As String, _
    Optional ByVal pattern As String = "")

    Dim encodedPreference As String
    Dim ignoredResponse As String
    Dim errorNumber As Long
    Dim errorDescription As String

    numberingMode = LCase$(Trim$(numberingMode))
    separatorText = Trim$(separatorText)
    Select Case numberingMode
        Case VT_WORD_NUMBERING_MODE_SEQUENCE
            separatorText = "."
        Case VT_WORD_NUMBERING_MODE_CHAPTER, _
             VT_WORD_NUMBERING_MODE_SECTION
            If separatorText <> "." And separatorText <> "-" Then
                Err.Raise vbObjectError + 7596, "VisualTeX", _
                    "The Equation numbering separator must be . or -."
            End If
        Case Else
            Err.Raise vbObjectError + 7596, "VisualTeX", _
                "The Equation numbering mode is invalid."
    End Select

    On Error GoTo PreferenceWriteFailed
    encodedPreference = VTBase64UrlEncodeUtf8( _
        numberingMode & "|" & separatorText & _
        IIf(Len(pattern) > 0, "|" & pattern, ""))
    ignoredResponse = VTFileBridgeCall( _
        "WriteVisualTeXNumberingPreference", encodedPreference)
    VT_WORD_NUMBERING_PREFERENCE_CACHE_LOADED = True
    VT_WORD_NUMBERING_PREFERENCE_CACHE_AVAILABLE = True
    VT_WORD_NUMBERING_PREFERENCE_CACHE_MODE = numberingMode
    VT_WORD_NUMBERING_PREFERENCE_CACHE_SEPARATOR = separatorText
    VT_WORD_NUMBERING_PREFERENCE_CACHE_PATTERN = pattern
    Exit Sub

PreferenceWriteFailed:
    errorNumber = Err.Number
    errorDescription = Err.Description
    Err.Clear
    Err.Raise errorNumber, "VisualTeX numbering preference", _
        "Unable to persist the Equation numbering format: " & _
        errorDescription
End Sub

Public Function VTEquationNumberingMode( _
    ByVal documentObject As Document) As String

    Dim numberingMode As String
    Dim separatorText As String

    VTResolveEquationNumbering documentObject, numberingMode, separatorText
    VTEquationNumberingMode = numberingMode
End Function

Public Function VTEquationNumberingSeparator( _
    ByVal documentObject As Document) As String

    Dim numberingMode As String
    Dim separatorText As String

    VTResolveEquationNumbering documentObject, numberingMode, separatorText
    VTEquationNumberingSeparator = separatorText
End Function

' One callback resolves the numbering style of its document dozens of times
' (every chapter prefix, separator and restart check asks again), and an
' answer that has to be worked out walks the document's equations and
' Bookmarks. Inside VisualTeX_ApplyPendingResult the answer cannot change
' except through VTRememberEquationNumbering, which keeps this cache in step.
Public Sub VTBeginNumberingResolveScope()
    If VT_WORD_NUMBERING_SCOPE_DEPTH <= 0 Then
        VT_WORD_NUMBERING_SCOPE_DEPTH = 0
        VT_WORD_NUMBERING_SCOPE_CACHED = False
    End If
    VT_WORD_NUMBERING_SCOPE_DEPTH = VT_WORD_NUMBERING_SCOPE_DEPTH + 1
End Sub

Public Sub VTEndNumberingResolveScope()
    If VT_WORD_NUMBERING_SCOPE_DEPTH > 0 Then _
        VT_WORD_NUMBERING_SCOPE_DEPTH = VT_WORD_NUMBERING_SCOPE_DEPTH - 1
    If VT_WORD_NUMBERING_SCOPE_DEPTH = 0 Then
        VT_WORD_NUMBERING_SCOPE_CACHED = False
        VT_WORD_NUMBERING_SCOPE_KEY = ""
    End If
End Sub

Public Sub VTResolveEquationNumbering( _
    ByVal documentObject As Document, _
    ByRef numberingMode As String, _
    ByRef separatorText As String, _
    Optional ByRef pattern As String)

    Dim scopeKey As String

    If VT_WORD_NUMBERING_SCOPE_DEPTH > 0 And Not documentObject Is Nothing Then
        scopeKey = VTSessionNumberingKey(documentObject)
        If VT_WORD_NUMBERING_SCOPE_CACHED And Len(scopeKey) > 0 And _
           StrComp(scopeKey, VT_WORD_NUMBERING_SCOPE_KEY, vbBinaryCompare) = 0 Then
            numberingMode = VT_WORD_NUMBERING_SCOPE_MODE
            separatorText = VT_WORD_NUMBERING_SCOPE_SEPARATOR
            pattern = VT_WORD_NUMBERING_SCOPE_PATTERN
            Exit Sub
        End If
    End If
    VTResolveEquationNumberingUncached documentObject, numberingMode, separatorText, pattern
    If Len(scopeKey) > 0 Then
        VT_WORD_NUMBERING_SCOPE_KEY = scopeKey
        VT_WORD_NUMBERING_SCOPE_MODE = numberingMode
        VT_WORD_NUMBERING_SCOPE_SEPARATOR = separatorText
        VT_WORD_NUMBERING_SCOPE_PATTERN = pattern
        VT_WORD_NUMBERING_SCOPE_CACHED = True
    End If
End Sub

' The style chosen (or worked out) for a document in this Word session wins;
' then the format MathType keeps in the document (MTEquationNumber2, which
' VisualTeX writes when the format is chosen); otherwise the document's own
' equation numbers show it, and a document without numbers uses the user's
' default. Earlier versions stored it in two document variables; they are
' still honoured when read and removed when VisualTeX next numbers the
' document (VTPinEquationNumbering).
Private Sub VTResolveEquationNumberingUncached( _
    ByVal documentObject As Document, _
    ByRef numberingMode As String, _
    ByRef separatorText As String, _
    ByRef pattern As String)

    Dim preferredMode As String
    Dim preferredSeparator As String
    Dim preferredPattern As String

    numberingMode = VT_WORD_NUMBERING_MODE_SEQUENCE
    separatorText = "."
    pattern = ""
    If Not documentObject Is Nothing Then
        If VTTryChosenEquationNumbering( _
           documentObject, numberingMode, separatorText, pattern) Then Exit Sub
        If VTTryMathTypeEquationNumbering( _
           documentObject, numberingMode, separatorText, pattern) Then
            VTRememberEquationNumbering _
                documentObject, numberingMode, separatorText, pattern
            Exit Sub
        End If
        pattern = ""
        If VTTryInferEquationNumbering( _
           documentObject, numberingMode, separatorText) Then
            VTRememberEquationNumbering _
                documentObject, numberingMode, separatorText
            Exit Sub
        End If
    End If
    numberingMode = VT_WORD_NUMBERING_MODE_SEQUENCE
    separatorText = "."
    If VTTryReadEquationNumberingPreference( _
       preferredMode, preferredSeparator, preferredPattern) Then
        numberingMode = preferredMode
        separatorText = preferredSeparator
        pattern = preferredPattern
    End If
End Sub

Private Function VTSessionNumberingKey(ByVal documentObject As Document) As String
    On Error Resume Next
    VTSessionNumberingKey = documentObject.FullName
    Err.Clear
    On Error GoTo 0
End Function

Private Sub VTRememberEquationNumbering( _
    ByVal documentObject As Document, _
    ByVal numberingMode As String, _
    ByVal separatorText As String, _
    Optional ByVal pattern As String = "")

    Dim sessionKey As String

    sessionKey = VTSessionNumberingKey(documentObject)
    If Len(sessionKey) = 0 Then Exit Sub
    If VT_WORD_SESSION_NUMBERING Is Nothing Then _
        Set VT_WORD_SESSION_NUMBERING = New Collection
    On Error Resume Next
    VT_WORD_SESSION_NUMBERING.Remove sessionKey
    Err.Clear
    On Error GoTo 0
    VT_WORD_SESSION_NUMBERING.Add numberingMode & "|" & separatorText & "|" & pattern, sessionKey
    If VT_WORD_NUMBERING_SCOPE_DEPTH > 0 Then
        VT_WORD_NUMBERING_SCOPE_KEY = sessionKey
        VT_WORD_NUMBERING_SCOPE_MODE = numberingMode
        VT_WORD_NUMBERING_SCOPE_SEPARATOR = separatorText
        VT_WORD_NUMBERING_SCOPE_PATTERN = pattern
        VT_WORD_NUMBERING_SCOPE_CACHED = True
    End If
End Sub

' The style chosen for this document (this session, or an earlier version's
' document variables), without looking at its numbers.
Private Function VTTryChosenEquationNumbering( _
    ByVal documentObject As Document, _
    ByRef numberingMode As String, _
    ByRef separatorText As String, _
    ByRef pattern As String) As Boolean

    Dim sessionKey As String
    Dim chosen As String
    Dim parts() As String
    Dim storedMode As String
    Dim storedSeparator As String

    sessionKey = VTSessionNumberingKey(documentObject)
    If Len(sessionKey) > 0 And Not VT_WORD_SESSION_NUMBERING Is Nothing Then
        On Error Resume Next
        chosen = VT_WORD_SESSION_NUMBERING(sessionKey)
        Err.Clear
        On Error GoTo 0
        If Len(chosen) > 0 Then
            parts = Split(chosen, "|", 3)
            numberingMode = parts(0)
            separatorText = parts(1)
            pattern = ""
            If UBound(parts) >= 2 Then pattern = parts(2)
            VTTryChosenEquationNumbering = True
            Exit Function
        End If
    End If
    If VTTryGetDocumentVariable( _
       documentObject, VT_WORD_NUMBERING_MODE_VARIABLE, storedMode) Then
        storedMode = LCase$(Trim$(storedMode))
        Select Case storedMode
            Case VT_WORD_NUMBERING_MODE_SEQUENCE, _
                 VT_WORD_NUMBERING_MODE_CHAPTER, _
                 VT_WORD_NUMBERING_MODE_SECTION
                numberingMode = storedMode
                separatorText = "."
                If VTTryGetDocumentVariable( _
                   documentObject, VT_WORD_NUMBERING_SEPARATOR_VARIABLE, _
                   storedSeparator) Then
                    If Trim$(storedSeparator) = "-" Then separatorText = "-"
                End If
                If numberingMode = VT_WORD_NUMBERING_MODE_SEQUENCE Then _
                    separatorText = "."
                VTTryChosenEquationNumbering = True
        End Select
    End If
End Function

' The style the first equation number in the document shows: a Word equation
' (#(...) with its SEQ field) or a numbered image formula, whichever comes
' first. Read from the visible prefix, so numbers made on Windows count too:
' none -> sequence, "2." -> chapter, "2.1-" -> section with a dash.
Private Function VTTryInferEquationNumbering( _
    ByVal documentObject As Document, _
    ByRef numberingMode As String, _
    ByRef separatorText As String) As Boolean

    Dim math As OMath
    Dim numberField As Field
    Dim exact As Range
    Dim marker As Range
    Dim candidate As Bookmark
    Dim index As Long
    Dim firstStart As Long
    Dim firstPrefix As String
    Dim found As Boolean
    Dim numberText As String
    Dim ordinalStart As Long
    Dim roots As Collection
    Dim searchFrom As Long
    Dim pictureField As Field
    Dim picturePrefix As String

    On Error GoTo InferFailed
    ' The first numbered equation decides. Its root is asked for a few at a time: a collection of every root of a long document
    ' costs 0.3 ms each (100 ms for 400 equations) and only the first one is read.
    searchFrom = documentObject.Content.Start
    Do
        Set roots = VTNumberFieldNativeMathRoots( _
            documentObject, searchFrom, documentObject.Content.End, False, 4)
        If roots.Count = 0 Then Exit Do
        For Each exact In roots
            searchFrom = exact.End
            Set numberField = VTPureNativeNumberField(exact)
            If Not numberField Is Nothing Then
                Set marker = VTNativeEquationArrayMarkerRange(exact)
                If Not marker Is Nothing Then
                    firstStart = exact.Start
                    firstPrefix = documentObject.Range( _
                        marker.End, VTEquationFieldStart(numberField)).Text
                    found = True
                    Exit Do
                End If
            End If
        Next exact
        If roots.Count < 4 Then Exit Do
    Loop
    For Each candidate In documentObject.Bookmarks
        If Left$(candidate.Name, Len(VT_WORD_NUMBER_BOOKMARK_PREFIX)) = _
           VT_WORD_NUMBER_BOOKMARK_PREFIX Then
            If Not found Or candidate.Range.Start < firstStart Then
                numberText = Trim$(candidate.Range.Text)
                ordinalStart = Len(numberText)
                Do While ordinalStart > 0
                    If Mid$(numberText, ordinalStart, 1) Like "[0-9]" Then
                        ordinalStart = ordinalStart - 1
                    Else
                        Exit Do
                    End If
                Loop
                If ordinalStart < Len(numberText) Then
                    firstStart = candidate.Range.Start
                    firstPrefix = Left$(numberText, ordinalStart)
                    found = True
                End If
            End If
        End If
    Next candidate
    ' A numbered picture: the prefix written in its VisualTeXPlaceRef. Its
    ' number bookmark spans the whole field, whose text does not show it.
    For Each pictureField In documentObject.Fields
        If pictureField.Type = wdFieldMacroButton Then
            If VTIsImagePlaceRef(pictureField) Then
                If Not found Or VTEquationFieldStart(pictureField) < firstStart Then
                    If VTTryImageNumberPrefixText(pictureField, picturePrefix) Then
                        firstStart = VTEquationFieldStart(pictureField)
                        firstPrefix = picturePrefix
                        found = True
                    End If
                End If
                Exit For
            End If
        End If
    Next pictureField
    If Not found Then Exit Function
    VTTryInferEquationNumbering = VTParseEquationNumberPrefix( _
        firstPrefix, numberingMode, separatorText)
    Exit Function

InferFailed:
    VTTryInferEquationNumbering = False
End Function

Private Function VTParseEquationNumberPrefix( _
    ByVal prefixText As String, _
    ByRef numberingMode As String, _
    ByRef separatorText As String) As Boolean

    Dim cleaned As String
    Dim body As String
    Dim position As Long

    For position = 1 To Len(prefixText)
        Select Case AscW(Mid$(prefixText, position, 1))
            Case 48 To 57, 46
                cleaned = cleaned & Mid$(prefixText, position, 1)
            Case 45, 8208, 8209, 8211, 8722
                cleaned = cleaned & "-"
        End Select
    Next position
    If Len(cleaned) = 0 Then
        numberingMode = VT_WORD_NUMBERING_MODE_SEQUENCE
        separatorText = "."
        VTParseEquationNumberPrefix = True
        Exit Function
    End If
    separatorText = Right$(cleaned, 1)
    If separatorText <> "." And separatorText <> "-" Then Exit Function
    body = Left$(cleaned, Len(cleaned) - 1)
    If Len(body) = 0 Or InStr(1, body, "-") > 0 Then Exit Function
    If InStr(1, body, ".") = 0 Then
        numberingMode = VT_WORD_NUMBERING_MODE_CHAPTER
    Else
        numberingMode = VT_WORD_NUMBERING_MODE_SECTION
    End If
    VTParseEquationNumberPrefix = True
End Function

' Numbering the document now: keep its style for the session and remove an
' earlier version's document variables. Only called while VisualTeX changes
' numbers, so an untouched document is never marked as changed.
Public Sub VTPinEquationNumbering(ByVal documentObject As Document)
    Dim numberingMode As String
    Dim separatorText As String
    Dim pattern As String

    If documentObject Is Nothing Then Exit Sub
    VTResolveEquationNumbering documentObject, numberingMode, separatorText, pattern
    VTRememberEquationNumbering documentObject, numberingMode, separatorText, pattern
    VTDeleteDocumentVariable documentObject, VT_WORD_NUMBERING_MODE_VARIABLE
    VTDeleteDocumentVariable documentObject, VT_WORD_NUMBERING_SEPARATOR_VARIABLE
End Sub

Public Function VTEquationNumberingDisplaySeparator( _
    ByVal documentObject As Document) As String

    If VTEquationNumberingSeparator(documentObject) = "-" Then
        ' Keep chapter/section Equation numbers typographically compact. Word
        ' treats U+2212 MINUS SIGN (and an ASCII hyphen promoted by OMath) as a
        ' binary math operator, which adds visible spacing around the separator
        ' inside numbered OMML. U+2010 HYPHEN is a punctuation separator instead:
        ' the shared VT_N_ Bookmark therefore renders identically in image text,
        ' native OMath REF results and ordinary body cross-references.
        VTEquationNumberingDisplaySeparator = ChrW(8208)
    Else
        VTEquationNumberingDisplaySeparator = "."
    End If
End Function

Public Function VTComparableEquationNumberText( _
    ByVal numberText As String) As String

    numberText = Trim$(numberText)
    numberText = Replace$(numberText, ChrW(8722), "-")
    numberText = Replace$(numberText, ChrW(8208), "-")
    numberText = Replace$(numberText, ChrW(8209), "-")
    VTComparableEquationNumberText = numberText
End Function

Public Sub VTSetEquationNumberingFormat( _
    ByVal documentObject As Document, _
    ByVal numberingMode As String, _
    ByVal separatorText As String, _
    Optional ByVal pattern As String = "")

    numberingMode = LCase$(Trim$(numberingMode))
    If documentObject Is Nothing Then
        Err.Raise vbObjectError + 7596, "VisualTeX", _
            "The Equation numbering format requires an open document."
    End If
    Select Case numberingMode
        Case VT_WORD_NUMBERING_MODE_SEQUENCE
            separatorText = "."
        Case VT_WORD_NUMBERING_MODE_CHAPTER, _
             VT_WORD_NUMBERING_MODE_SECTION
            If separatorText <> "." And separatorText <> "-" Then
                Err.Raise vbObjectError + 7596, "VisualTeX", _
                    "The Equation numbering separator must be . or -."
            End If
        Case Else
            Err.Raise vbObjectError + 7596, "VisualTeX", _
                "The Equation numbering mode is invalid."
    End Select
    If Len(pattern) > 0 Then
        If Len(VTNumberPatternProblem(pattern)) > 0 Then
            Err.Raise vbObjectError + 7596, "VisualTeX", VTNumberPatternProblem(pattern)
        End If
        If VTNumberPatternPresetIndex(pattern) >= 0 Then pattern = ""
    End If
    VTWriteEquationNumberingPreference numberingMode, separatorText, pattern
    VTRememberEquationNumbering documentObject, numberingMode, separatorText, pattern
    VTDeleteDocumentVariable documentObject, VT_WORD_NUMBERING_MODE_VARIABLE
    VTDeleteDocumentVariable documentObject, VT_WORD_NUMBERING_SEPARATOR_VARIABLE
End Sub

Public Function VTEquationNumberingRestartLevel( _
    ByVal documentObject As Document) As Long

    Select Case VTEquationNumberingMode(documentObject)
        Case VT_WORD_NUMBERING_MODE_CHAPTER
            VTEquationNumberingRestartLevel = 1
        Case VT_WORD_NUMBERING_MODE_SECTION
            VTEquationNumberingRestartLevel = 2
    End Select
End Function

' Heading paragraphs with an outline level from 1 to maxLevel that start before
' searchEnd, in document order, as Array(start, level). Word's Find visits only
' the paragraphs with the requested outline level (about 4 ms per hit on Word
' for Mac), while reading OutlineLevel paragraph by paragraph costs 0.2-0.3 ms
' for every paragraph of a long document. Find cannot match the end-of-cell
' mark, so with includeTables the paragraphs of tables are read directly and
' the result equals a walk over every paragraph.
Private Function VTOutlineHeadingParagraphs( _
    ByVal documentObject As Document, _
    ByVal maxLevel As Long, _
    ByVal searchEnd As Long, _
    ByVal includeTables As Boolean, _
    Optional ByVal searchStart As Long = -1) As Collection

    Dim result As Collection
    Dim scanRange As Range
    Dim paragraphRange As Range
    Dim tableObject As Table
    Dim tableParagraph As Paragraph
    Dim level As Long
    Dim headingStart As Long
    Dim previousEnd As Long
    Dim tableLevel As Long

    Set result = New Collection
    Set VTOutlineHeadingParagraphs = result
    If documentObject Is Nothing Or maxLevel < 1 Then Exit Function
    If searchEnd > documentObject.Content.End Then _
        searchEnd = documentObject.Content.End
    If searchStart < documentObject.Content.Start Then _
        searchStart = documentObject.Content.Start
    If searchEnd <= searchStart Then Exit Function
    For level = 1 To maxLevel
        Set scanRange = documentObject.Range( _
            Start:=searchStart, End:=documentObject.Content.End)
        With scanRange.Find
            .ClearFormatting
            .Text = "^p"
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .Format = True
            .MatchCase = False
            .MatchWholeWord = False
            .MatchWildcards = False
            .MatchSoundsLike = False
            .MatchAllWordForms = False
            .ParagraphFormat.OutlineLevel = level
        End With
        previousEnd = -1
        Do While scanRange.Find.Execute
            If scanRange.End <= previousEnd Then Exit Do
            previousEnd = scanRange.End
            Set paragraphRange = scanRange.Paragraphs(1).Range
            headingStart = paragraphRange.Start
            If headingStart >= searchEnd Then Exit Do
            If headingStart >= searchStart Then _
                VTAddHeadingParagraphEntry result, headingStart, level
            scanRange.Collapse wdCollapseEnd
        Loop
        scanRange.Find.ClearFormatting
    Next level
    If includeTables And searchEnd > documentObject.Content.Start Then
        For Each tableObject In documentObject.Range( _
            Start:=searchStart, End:=searchEnd).Tables
            For Each tableParagraph In tableObject.Range.Paragraphs
                headingStart = tableParagraph.Range.Start
                If headingStart >= searchEnd Then Exit For
                If headingStart < searchStart Then GoTo NextTableParagraph
                tableLevel = tableParagraph.OutlineLevel
                If tableLevel >= 1 And tableLevel <= maxLevel Then _
                    VTAddHeadingParagraphEntry result, headingStart, tableLevel
NextTableParagraph:
            Next tableParagraph
        Next tableObject
    End If
End Function

' Inserts Array(start, level) into entries ordered by start, once per start.
Private Sub VTAddHeadingParagraphEntry( _
    ByVal entries As Collection, _
    ByVal headingStart As Long, _
    ByVal level As Long)

    Dim index As Long

    For index = entries.Count To 1 Step -1
        If entries(index)(0) = headingStart Then Exit Sub
        If entries(index)(0) < headingStart Then
            entries.Add Array(headingStart, level), After:=index
            Exit Sub
        End If
    Next index
    If entries.Count = 0 Then
        entries.Add Array(headingStart, level)
    Else
        entries.Add Array(headingStart, level), Before:=1
    End If
End Sub

' The chapter ("3") or section ("3.2") number of the formula at formulaRange,
' by the rule of the OMML numbers (VTV2HeadingScope): the number written in the
' last heading of that level before the formula, from Word's list numbering or
' the heading text; headings are counted only in a document whose headings
' carry no number. "0" / "0.0" before any heading.
Public Function VTEquationHeadingPrefix( _
    ByVal formulaRange As Range, _
    ByVal numberingMode As String) As String

    Dim targetLevel As Long
    Dim scopeStart As Long
    Dim automatic As Boolean

    If formulaRange Is Nothing Then Exit Function
    numberingMode = LCase$(Trim$(numberingMode))
    If numberingMode = VT_WORD_NUMBERING_MODE_CHAPTER Then
        targetLevel = 1
    ElseIf numberingMode = VT_WORD_NUMBERING_MODE_SECTION Then
        targetLevel = 2
    Else
        Exit Function
    End If
    VTEquationHeadingPrefix = VTV2HeadingScope( _
        VTV2PlanHeadings(formulaRange.Document, targetLevel, formulaRange.Start), _
        formulaRange.Start, targetLevel, scopeStart, automatic)
End Function

Public Sub VTBuildEquationHeadingPrefixes( _
    ByVal documentObject As Document, _
    ByRef sequenceAnchors() As Long, _
    ByVal sequenceCount As Long, _
    ByVal numberingMode As String, _
    ByRef headingPrefixes() As String, _
    ByRef localOrdinals() As Long)

    Dim candidateParagraph As Paragraph
    Dim candidateLevel As Long
    Dim targetLevel As Long
    Dim itemIndex As Long
    Dim paragraphStart As Long
    Dim currentLocalOrdinal As Long
    Dim headings As Collection
    Dim scopeStart As Long
    Dim automatic As Boolean

    If documentObject Is Nothing Or sequenceCount <= 0 Then Exit Sub
    numberingMode = LCase$(Trim$(numberingMode))
    If numberingMode = VT_WORD_NUMBERING_MODE_CHAPTER Then
        targetLevel = 1
    ElseIf numberingMode = VT_WORD_NUMBERING_MODE_SECTION Then
        targetLevel = 2
    Else
        Exit Sub
    End If

    ReDim headingPrefixes(1 To sequenceCount)
    ReDim localOrdinals(1 To sequenceCount)

    ' Chapter and section numbers follow the OMML numbers (VTV2HeadingScope).
    Set headings = VTV2CollectHeadings(documentObject, targetLevel)
    For itemIndex = 1 To sequenceCount
        headingPrefixes(itemIndex) = VTV2HeadingScope( _
            headings, sequenceAnchors(itemIndex), targetLevel, _
            scopeStart, automatic)
    Next itemIndex

    ' The running number restarts at every heading of the numbering level, as
    ' SEQ \s does for OMML numbers. sequenceAnchors are sorted, so one forward
    ' paragraph pass assigns the local ordinals.
    itemIndex = 1
    For Each candidateParagraph In documentObject.Paragraphs
        paragraphStart = candidateParagraph.Range.Start
        Do While itemIndex <= sequenceCount
            If sequenceAnchors(itemIndex) > paragraphStart Then Exit Do
            currentLocalOrdinal = currentLocalOrdinal + 1
            localOrdinals(itemIndex) = currentLocalOrdinal
            itemIndex = itemIndex + 1
        Loop
        If itemIndex > sequenceCount Then Exit For
        candidateLevel = candidateParagraph.OutlineLevel
        If candidateLevel >= 1 And candidateLevel <= targetLevel Then
            currentLocalOrdinal = 0
        End If
    Next candidateParagraph
    Do While itemIndex <= sequenceCount
        currentLocalOrdinal = currentLocalOrdinal + 1
        localOrdinals(itemIndex) = currentLocalOrdinal
        itemIndex = itemIndex + 1
    Loop
End Sub

' --- small text helpers (Mac VBA has no regular expressions) ----------------

Private Function VTV2CodeUnit(ByVal character As String) As Long
    VTV2CodeUnit = AscW(character)
    If VTV2CodeUnit < 0 Then VTV2CodeUnit = VTV2CodeUnit + 65536
End Function

Private Function VTV2IsDigit(ByVal character As String) As Boolean
    Dim code As Long
    If Len(character) = 0 Then Exit Function
    code = VTV2CodeUnit(character)
    ' .NET \d (Windows) accepts ASCII and fullwidth digits in these labels.
    VTV2IsDigit = (code >= 48 And code <= 57) Or _
        (code >= &HFF10& And code <= &HFF19&)
End Function

Public Function VTV2IsSpace(ByVal character As String) As Boolean
    Dim code As Long
    If Len(character) = 0 Then Exit Function
    code = VTV2CodeUnit(character)
    ' .NET char.IsWhiteSpace.
    Select Case code
        Case 9 To 13, 32, 133, 160, 5760, 8192 To 8202, 8232, 8233, 8239, 8287, 12288
            VTV2IsSpace = True
    End Select
End Function

Public Function VTV2TrimSpaces(ByVal value As String) As String
    Do While Len(value) > 0
        If Not VTV2IsSpace(Left$(value, 1)) Then Exit Do
        value = Mid$(value, 2)
    Loop
    Do While Len(value) > 0
        If Not VTV2IsSpace(Right$(value, 1)) Then Exit Do
        value = Left$(value, Len(value) - 1)
    Loop
    VTV2TrimSpaces = value
End Function

Private Function VTV2IsWordCharacter(ByVal character As String) As Boolean
    Dim code As Long
    If Len(character) = 0 Then Exit Function
    code = VTV2CodeUnit(character)
    VTV2IsWordCharacter = (code >= 48 And code <= 57) Or _
        (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or _
        code = 95 Or code > 127
End Function

Private Function VTV2RemoveWholeWord( _
    ByVal text As String, ByVal word As String) As String

    Dim lowered As String
    Dim position As Long
    Dim before As String
    Dim after As String

    Do
        lowered = LCase$(text)
        position = InStr(1, lowered, word, vbBinaryCompare)
        Do While position > 0
            before = ""
            If position > 1 Then before = Mid$(text, position - 1, 1)
            after = Mid$(text, position + Len(word), 1)
            If Not VTV2IsWordCharacter(before) And _
               Not VTV2IsWordCharacter(after) Then Exit Do
            position = InStr(position + 1, lowered, word, vbBinaryCompare)
        Loop
        If position = 0 Then Exit Do
        text = Left$(text, position - 1) & Mid$(text, position + Len(word))
    Loop
    VTV2RemoveWholeWord = text
End Function

' Text sets of Windows' heading-number rules, spelled with ChrW so this module
' stays ASCII like the rest of the add-in source.
Private Function VTV2HeadingDecorations() As String
    ' The CJK chapter words U+7B2C U+7AE0 U+8282 U+7BC7 U+90E8 U+5377 and
    ' ASCII/fullwidth punctuation, dashes and brackets.
    VTV2HeadingDecorations = ChrW(&H7B2C&) & ChrW(&H7AE0&) & ChrW(&H8282&) & _
        ChrW(&H7BC7&) & ChrW(&H90E8&) & ChrW(&H5377&) & "." & ChrW(&HFF0E&) & _
        ChrW(&H3001&) & ",:" & ChrW(&HFF1A&) & ";" & ChrW(&HFF1B&) & "-" & _
        ChrW(&H2013&) & ChrW(&H2014&) & "()" & ChrW(&HFF08&) & ChrW(&HFF09&) & _
        "[]" & ChrW(&H3010&) & ChrW(&H3011&) & "{}"
End Function

Private Function VTV2HeadingNumberSeparators() As String
    ' Full stop, fullwidth full stop, hyphen, en dash, em dash.
    VTV2HeadingNumberSeparators = "." & ChrW(&HFF0E&) & "-" & ChrW(&H2013&) & ChrW(&H2014&)
End Function

Private Function VTV2HeadingNumberTerminators() As String
    ' U+7AE0 U+8282 U+7BC7 U+90E8, full stops, ideographic comma, colons,
    ' closing parentheses and dashes.
    VTV2HeadingNumberTerminators = ChrW(&H7AE0&) & ChrW(&H8282&) & ChrW(&H7BC7&) & _
        ChrW(&H90E8&) & "." & ChrW(&HFF0E&) & ChrW(&H3001&) & ":" & ChrW(&HFF1A&) & _
        ")" & ChrW(&HFF09&) & "-" & ChrW(&H2013&) & ChrW(&H2014&)
End Function

' Windows WordEquationNumbering.NormalizeHeadingNumberText: a list label such
' such as "3.2", "Chapter 3" or the CJK "chapter 3" form becomes "3" / "3.2";
' any other text fails.
Private Function VTV2HeadingListNumber( _
    ByVal value As String, ByVal outlineLevel As Long) As String

    Dim text As String
    Dim remainder As String
    Dim numbers As String
    Dim current As String
    Dim character As String
    Dim word As Variant
    Dim count As Long
    Dim index As Long

    text = Replace$(Replace$(Replace$(Replace$(value, vbTab, ""), vbCr, ""), vbLf, ""), Chr$(7), "")
    text = VTV2TrimSpaces(text)
    If Len(text) = 0 Then Exit Function
    For index = 1 To Len(text)
        character = Mid$(text, index, 1)
        If VTV2IsDigit(character) Then
            If VTV2CodeUnit(character) >= &HFF10& Then _
                character = ChrW(VTV2CodeUnit(character) - &HFF10& + 48)
            current = current & character
        Else
            If Len(current) > 0 Then
                numbers = numbers & IIf(Len(numbers) > 0, ".", "") & current
                count = count + 1
                current = ""
            End If
            remainder = remainder & character
        End If
    Next index
    If Len(current) > 0 Then
        numbers = numbers & IIf(Len(numbers) > 0, ".", "") & current
        count = count + 1
    End If
    If count = 0 Or count > IIf(outlineLevel > 1, outlineLevel, 1) Then Exit Function

    ' (?i:\b(?:chapter|section|part)\b) after the digits are gone.
    For Each word In Array("chapter", "section", "part")
        remainder = VTV2RemoveWholeWord(remainder, CStr(word))
    Next word
    For index = Len(remainder) To 1 Step -1
        character = Mid$(remainder, index, 1)
        If InStr(1, VTV2HeadingDecorations(), character, vbBinaryCompare) > 0 Or _
           VTV2IsSpace(character) Then
            remainder = Left$(remainder, index - 1) & Mid$(remainder, index + 1)
        End If
    Next index
    If Len(remainder) > 0 Then Exit Function
    VTV2HeadingListNumber = numbers
End Function

' Windows WordEquationNumbering.ParseHeadingNumberFromText: typed headings such
' such as "8. Title", "8-1 Title" or the CJK "chapter 8" form.
Private Function VTV2HeadingTextNumber( _
    ByVal value As String, ByVal outlineLevel As Long) As String

    Dim text As String
    Dim position As Long
    Dim afterNumber As Long
    Dim digitsEnd As Long
    Dim probe As Long
    Dim spaces As Long
    Dim character As String
    Dim number As String
    Dim component As String
    Dim boundaries As New Collection
    Dim numbers As New Collection
    Dim index As Long
    Dim parts() As String
    Dim count As Long

    text = Replace$(Replace$(Replace$(value, vbCr, ""), vbLf, ""), Chr$(7), "")
    text = VTV2TrimSpaces(text)
    If Len(text) = 0 Then Exit Function
    position = 1
    If Mid$(text, 1, 1) = ChrW(&H7B2C&) Then
        position = 2
        Do While position <= Len(text)
            If Not VTV2IsSpace(Mid$(text, position, 1)) Then Exit Do
            position = position + 1
        Loop
    End If
    ' (?<number>\d+(?:\s*[separator]\s*\d+)*): collect every component boundary
    ' so the regex backtracking can be replayed from the longest match down.
    digitsEnd = position
    Do While digitsEnd <= Len(text)
        If Not VTV2IsDigit(Mid$(text, digitsEnd, 1)) Then Exit Do
        digitsEnd = digitsEnd + 1
    Loop
    If digitsEnd = position Then Exit Function
    number = Mid$(text, position, digitsEnd - position)
    boundaries.Add digitsEnd
    numbers.Add number
    probe = digitsEnd
    Do
        afterNumber = probe
        Do While afterNumber <= Len(text)
            If Not VTV2IsSpace(Mid$(text, afterNumber, 1)) Then Exit Do
            afterNumber = afterNumber + 1
        Loop
        If afterNumber > Len(text) Then Exit Do
        If InStr(1, VTV2HeadingNumberSeparators(), Mid$(text, afterNumber, 1), vbBinaryCompare) = 0 Then Exit Do
        afterNumber = afterNumber + 1
        Do While afterNumber <= Len(text)
            If Not VTV2IsSpace(Mid$(text, afterNumber, 1)) Then Exit Do
            afterNumber = afterNumber + 1
        Loop
        digitsEnd = afterNumber
        Do While digitsEnd <= Len(text)
            If Not VTV2IsDigit(Mid$(text, digitsEnd, 1)) Then Exit Do
            digitsEnd = digitsEnd + 1
        Loop
        If digitsEnd = afterNumber Then Exit Do
        component = Mid$(text, afterNumber, digitsEnd - afterNumber)
        number = number & "." & component
        boundaries.Add digitsEnd
        numbers.Add number
        probe = digitsEnd
    Loop
    ' (?:\s*[CJK unit]|\s*[terminator]|\s+) after the number.
    For index = boundaries.Count To 1 Step -1
        probe = boundaries(index)
        spaces = 0
        Do While probe <= Len(text)
            If Not VTV2IsSpace(Mid$(text, probe, 1)) Then Exit Do
            probe = probe + 1
            spaces = spaces + 1
        Loop
        character = ""
        If probe <= Len(text) Then character = Mid$(text, probe, 1)
        If (Len(character) > 0 And InStr(1, VTV2HeadingNumberTerminators(), character, vbBinaryCompare) > 0) Or _
           spaces > 0 Then
            parts = Split(numbers(index), ".")
            count = UBound(parts) + 1
            If count = 0 Or count > IIf(outlineLevel > 1, outlineLevel, 1) Then Exit Function
            VTV2HeadingTextNumber = numbers(index)
            Exit Function
        End If
    Next index
End Function

' --- heading scope (Windows ResolveHeadingScopeAtPosition) -------------------

' Every heading paragraph of outline level 1..targetLevel outside tables and
' frames, in document order (Windows heading candidates): each item is
' Array(start, outline level, explicit number, has Word list numbering).
Public Function VTV2CollectHeadings( _
    ByVal doc As Document, ByVal targetLevel As Long) As Collection

    Set VTV2CollectHeadings = VTV2CollectHeadingsBetween( _
        doc, targetLevel, doc.Content.Start, doc.Content.End)
End Function

' The headings of VTV2CollectHeadings that start at or after rangeStart and
' before rangeEnd.
Private Function VTV2CollectHeadingsBetween( _
    ByVal doc As Document, _
    ByVal targetLevel As Long, _
    ByVal rangeStart As Long, _
    ByVal rangeEnd As Long) As Collection

    Dim result As New Collection
    Dim headingEntry As Variant
    Dim paragraphRange As Range
    Dim outlineLevel As Long
    Dim explicitNumber As String

    If targetLevel >= 1 Then
        ' Only headings matter; visit just them (VTOutlineHeadingParagraphs).
        ' Headings inside tables are excluded below, so Find alone suffices.
        For Each headingEntry In VTOutlineHeadingParagraphs( _
            doc, targetLevel, rangeEnd, False, rangeStart)
            outlineLevel = headingEntry(1)
            If outlineLevel >= 1 And outlineLevel <= targetLevel Then
                Set paragraphRange = doc.Range( _
                    Start:=headingEntry(0), End:=headingEntry(0)).Paragraphs(1).Range
                If Not VTRangeIsWithinTable(paragraphRange) Then
                    If paragraphRange.Frames.Count = 0 Then
                        explicitNumber = ""
                        On Error Resume Next
                        explicitNumber = VTV2HeadingListNumber( _
                            paragraphRange.ListFormat.ListString, outlineLevel)
                        On Error GoTo 0
                        If Len(explicitNumber) = 0 Then
                            explicitNumber = VTV2HeadingTextNumber( _
                                paragraphRange.Text, outlineLevel)
                        End If
                        result.Add Array(paragraphRange.Start, outlineLevel, explicitNumber, _
                            paragraphRange.ListFormat.ListType <> wdListNoNumbering)
                    End If
                End If
            End If
        Next headingEntry
    End If
    Set VTV2CollectHeadingsBetween = result
End Function

' The chapter/section number of the formula at position for a heading level of
' 1 or 2 (Windows ResolveHeadingScopeAtPosition): "3", "3.2", or "0" / "0.0"
' before any heading. scopeStart is the heading paragraph's start, or -1 when
' no heading applies. automatic is True when that heading carries Word list
' numbering; its prefix is then read live with STYLEREF, otherwise written as
' text (Windows ResolveLiteralHeadingPrefix).
Public Function VTV2HeadingScope( _
    ByVal headings As Collection, _
    ByVal position As Long, _
    ByVal targetLevel As Long, _
    ByRef scopeStart As Long, _
    ByRef automatic As Boolean) As String

    Dim usesExplicit As Boolean
    Dim index As Long
    Dim level As Long
    Dim chosen As Long
    Dim counters(1 To 9) As Long
    Dim deeper As Long
    Dim numberText As String
    Dim anchorNumber As String
    Dim anchorIndex As Long

    scopeStart = -1
    automatic = False
    If targetLevel < 1 Then Exit Function

    ' Explicit scope (Windows TryResolveExplicitHeadingScopeAtPosition): the
    ' last numbered heading of each level up to the formula, each deeper level
    ' only inside the scope chosen for the level above it.
    For level = 1 To targetLevel
        For index = headings.Count To 1 Step -1
            If headings(index)(1) = level And headings(index)(0) <= position Then
                If chosen > 0 Then
                    If headings(index)(0) <= headings(chosen)(0) Then Exit For
                End If
                If Len(headings(index)(2)) > 0 Then
                    chosen = index
                    numberText = headings(index)(2)
                    If level < targetLevel Then _
                        numberText = numberText & Replace$(String$(targetLevel - level, "x"), "x", ".0")
                    Exit For
                End If
            End If
        Next index
    Next level
    If chosen > 0 Then
        scopeStart = headings(chosen)(0)
        automatic = headings(chosen)(3)
        VTV2HeadingScope = numberText
        Exit Function
    End If

    ' Fallback (Windows GetHeadingNumberAnchors + ResolveEquationNumberScope):
    ' count unnumbered headings only in a document without explicit numbers.
    For index = 1 To headings.Count
        If Len(headings(index)(2)) > 0 Then usesExplicit = True
    Next index
    For index = 1 To headings.Count
        numberText = headings(index)(2)
        If Len(numberText) = 0 Then
            If usesExplicit Then GoTo NextAnchor
            level = headings(index)(1)
            counters(level) = counters(level) + 1
            For deeper = level + 1 To 9
                counters(deeper) = 0
            Next deeper
            For deeper = 1 To level
                numberText = numberText & IIf(deeper > 1, ".", "") & _
                    CStr(IIf(counters(deeper) > 1, counters(deeper), 1))
            Next deeper
        End If
        If headings(index)(1) < targetLevel Then _
            numberText = numberText & Replace$(String$(targetLevel - headings(index)(1), "x"), "x", ".0")
        If headings(index)(0) > position Then Exit For
        anchorIndex = index
        anchorNumber = numberText
NextAnchor:
    Next index
    If anchorIndex > 0 Then
        scopeStart = headings(anchorIndex)(0)
        automatic = headings(anchorIndex)(3)
        VTV2HeadingScope = anchorNumber
    Else
        VTV2HeadingScope = IIf(targetLevel = 1, "0", "0.0")
    End If
End Function

' The headings VTV2PlanInsertion reads (VTV2CollectHeadings). During a
' document import the headings before the paragraph that held the previous
' position come from the cache; the ones added since and every heading from
' the current paragraph on are read again.
Public Function VTV2PlanHeadings( _
    ByVal doc As Document, _
    ByVal targetLevel As Long, _
    ByVal position As Long) As Collection

    Dim cached As Collection
    Dim result As Collection
    Dim entry As Variant
    Dim boundary As Long
    Dim usable As Boolean

    If Not VT_WORD_V2_IMPORT_CACHE_ACTIVE Or targetLevel < 1 Then
        Set VTV2PlanHeadings = VTV2CollectHeadings(doc, targetLevel)
        Exit Function
    End If
    boundary = doc.Range(Start:=position, End:=position).Paragraphs(1).Range.Start
    If VTV2ImportCacheUsable(doc, position) Then
        If VT_WORD_V2_IMPORT_HEADINGS_LEVEL = targetLevel And _
           Not VT_WORD_V2_IMPORT_HEADINGS Is Nothing Then
            usable = (VT_WORD_V2_IMPORT_HEADINGS_END >= 0 And _
                VT_WORD_V2_IMPORT_HEADINGS_END <= boundary)
        End If
    End If
    If usable Then
        Set cached = VT_WORD_V2_IMPORT_HEADINGS
        For Each entry In VTV2CollectHeadingsBetween( _
            doc, targetLevel, VT_WORD_V2_IMPORT_HEADINGS_END, boundary)
            cached.Add entry
        Next entry
    Else
        Set cached = VTV2CollectHeadingsBetween( _
            doc, targetLevel, doc.Content.Start, boundary)
    End If
    Set VT_WORD_V2_IMPORT_HEADINGS = cached
    VT_WORD_V2_IMPORT_HEADINGS_END = boundary
    VT_WORD_V2_IMPORT_HEADINGS_LEVEL = targetLevel
    VTV2RememberImportPosition doc, position
    Set result = New Collection
    For Each entry In cached
        result.Add entry
    Next entry
    For Each entry In VTV2CollectHeadingsBetween( _
        doc, targetLevel, boundary, doc.Content.End)
        result.Add entry
    Next entry
    Set VTV2PlanHeadings = result
End Function

' --- numbering context for a new number (Windows PlanInsertion) --------------

' The document's numbering style: level 0 (continuous), 1 (chapter) or 2
' (section) and the separator "." or "-".
Public Sub VTV2DocumentFormat( _
    ByVal doc As Document, ByRef level As Long, ByRef separator As String)

    Dim numberingMode As String
    Dim separatorText As String

    VTResolveEquationNumbering doc, numberingMode, separatorText
    level = 0
    separator = ""
    If numberingMode = VT_WORD_NUMBERING_MODE_CHAPTER Then level = 1
    If numberingMode = VT_WORD_NUMBERING_MODE_SECTION Then level = 2
    If level > 0 Then
        separator = IIf(separatorText = ".", ".", "-")
    End If
End Sub

Public Function VTEquationStartsNumberScope( _
    ByVal target As Range, ByVal imageFormula As Boolean) As Boolean

    Dim documentObject As Document
    Dim shape As InlineShape
    Dim math As OMath
    Dim paragraph As Paragraph
    Dim formulaId As String
    Dim displayMode As String
    Dim numbered As Boolean
    Dim previousEnd As Long
    Dim targetLevel As Long
    Dim candidateLevel As Long
    Dim between As Range
    Dim exact As Range
    Dim roots As Collection
    Dim rootIndex As Long

    If target Is Nothing Then Exit Function
    Set documentObject = target.Document
    targetLevel = VTEquationNumberingRestartLevel(documentObject)
    If targetLevel < 1 Then Exit Function

    previousEnd = -1
    If imageFormula Then
        For Each shape In documentObject.InlineShapes
            If shape.Range.Start >= target.Start Then Exit For
            If VTTryParseFormulaReference( _
               shape.Title, formulaId, displayMode, numbered) Then
                If numbered And displayMode = "block" Then
                    previousEnd = shape.Range.Paragraphs(1).Range.End
                End If
            End If
        Next shape
    Else
        ' The last numbered equation before target decides; walk the
        ' SEQ-bearing equations backwards and stop at the first proven one.
        Set roots = VTNumberFieldNativeMathRoots( _
            documentObject, documentObject.Content.Start, target.Start)
        For rootIndex = roots.Count To 1 Step -1
            Set exact = roots(rootIndex)
            If exact.Start < target.Start Then
                If Not VTPureNativeNumberField(exact) Is Nothing Then
                    previousEnd = exact.Paragraphs(1).Range.End
                    Exit For
                End If
            End If
        Next rootIndex
    End If

    If previousEnd < 0 Then
        VTEquationStartsNumberScope = True
        Exit Function
    End If
    If previousEnd >= target.Start Then Exit Function
    Set between = documentObject.Range(previousEnd, target.Start)
    For Each paragraph In between.Paragraphs
        candidateLevel = paragraph.OutlineLevel
        If candidateLevel >= 1 And candidateLevel <= targetLevel Then
            VTEquationStartsNumberScope = True
            Exit Function
        End If
    Next paragraph
End Function

Public Function VTNativeHeadingLevelAtRange(ByVal target As Range) As Long
    If target Is Nothing Then Exit Function
    ' Chapter/section mode is a document contract, including before the first
    ' heading. The explicit zero scope (0 or 0.0) keeps the selected format
    ' visible instead of silently falling back to sequential numbering.
    VTNativeHeadingLevelAtRange = _
        VTEquationNumberingRestartLevel(target.Document)
End Function

' --- custom number formats (MathType's MTEquationNumber2) ----------------------
'
' MathType keeps a document's equation number format in the custom document
' property MTEquationNumber2: a pattern in which #C, #S and #E followed by 1, I,
' i, A or a are the chapter, section and equation numbers and every other
' character is literal, e.g. "(#C1-#E1)" -> (1-1). A custom format numbers the
' picture formulas by it; Word's own equations take the preset of its level.
' Parse, the dialog port and the refusals follow the Windows add-in
' (EquationNumberPattern.cs), which was checked against MathType 6.9 itself.

' The place of the equation number's SEQ field in a picture number's label
' (VTImageNumberLabel): U+FFFC OBJECT REPLACEMENT CHARACTER, refused in formats.
Public Function VTNumberSlot() As String
    VTNumberSlot = ChrW(&HFFFC&)
End Function

' Text written as \uXXXX escapes, so this module stays ASCII.
Private Function VTU(ByVal escaped As String) As String
    Dim position As Long
    Dim result As String

    position = 1
    Do While position <= Len(escaped)
        If Mid$(escaped, position, 2) = "\u" And position + 5 <= Len(escaped) Then
            result = result & ChrW(CLng(Val("&H" & Mid$(escaped, position + 2, 4) & "&")))
            position = position + 6
        Else
            result = result & Mid$(escaped, position, 1)
            position = position + 1
        End If
    Loop
    VTU = result
End Function

' The pattern as MathType's InsertEquationNumber reads it: Array("", text, "")
' for literal text, Array(part, "", style) for a number; a '#' that starts no
' token is literal.
Public Function VTNumberPatternSegments(ByVal pattern As String) As Collection
    Dim result As New Collection
    Dim literal As String
    Dim position As Long
    Dim isToken As Boolean

    position = 1
    Do While position <= Len(pattern)
        isToken = False
        If Mid$(pattern, position, 1) = "#" And position + 2 <= Len(pattern) Then
            isToken = InStr(1, VT_NUMBER_PATTERN_PARTS, Mid$(pattern, position + 1, 1), vbBinaryCompare) > 0 And _
                InStr(1, VT_NUMBER_PATTERN_STYLES, Mid$(pattern, position + 2, 1), vbBinaryCompare) > 0
        End If
        If isToken Then
            If Len(literal) > 0 Then
                result.Add Array("", literal, "")
                literal = ""
            End If
            result.Add Array(Mid$(pattern, position + 1, 1), "", Mid$(pattern, position + 2, 1))
            position = position + 3
        Else
            literal = literal & Mid$(pattern, position, 1)
            position = position + 1
        End If
    Loop
    If Len(literal) > 0 Then result.Add Array("", literal, "")
    Set VTNumberPatternSegments = result
End Function

Private Function VTNumberPatternHas(ByVal segments As Collection, ByVal part As String) As Boolean
    Dim segment As Variant
    For Each segment In segments
        If segment(0) = part Then
            VTNumberPatternHas = True
            Exit Function
        End If
    Next segment
End Function

' 2 with a section number, 1 with a chapter number, else 0.
Public Function VTNumberPatternLevel(ByVal pattern As String) As Long
    Dim segments As Collection
    Set segments = VTNumberPatternSegments(pattern)
    If VTNumberPatternHas(segments, "S") Then
        VTNumberPatternLevel = 2
    ElseIf VTNumberPatternHas(segments, "C") Then
        VTNumberPatternLevel = 1
    End If
End Function

' The literal text before the first number and after the last (a reference's
' brackets).
Public Sub VTNumberPatternBrackets( _
    ByVal pattern As String, ByRef opening As String, ByRef closing As String)

    Dim segments As Collection
    opening = ""
    closing = ""
    Set segments = VTNumberPatternSegments(pattern)
    If segments.Count = 0 Then Exit Sub
    If segments(1)(0) = "" Then opening = segments(1)(1)
    If segments.Count > 1 Then
        If segments(segments.Count)(0) = "" Then closing = segments(segments.Count)(1)
    End If
End Sub

' The separator Word's own equations use under a custom format: a dash when
' the format separates the equation number with one (- U+2013 U+2014 U+FF0D),
' else a full stop.
Public Function VTNumberPatternWordSeparator(ByVal pattern As String) As String
    Dim segments As Collection
    Dim index As Long
    Dim before As Variant

    VTNumberPatternWordSeparator = "."
    Set segments = VTNumberPatternSegments(pattern)
    For index = 2 To segments.Count
        If segments(index)(0) = "E" Then
            before = segments(index - 1)
            If before(0) <> "" Then Exit Function
            If InStr(1, before(1), "-", vbBinaryCompare) > 0 Or _
               InStr(1, before(1), ChrW(&H2013&), vbBinaryCompare) > 0 Or _
               InStr(1, before(1), ChrW(&H2014&), vbBinaryCompare) > 0 Or _
               InStr(1, before(1), ChrW(&HFF0D&), vbBinaryCompare) > 0 Then
                VTNumberPatternWordSeparator = "-"
            End If
            Exit Function
        End If
    Next index
End Function

' A number in a number style as Word's field switches show it: \* ROMAN,
' \* roman, \* ALPHABETIC (A..Z, then AA, BB, ...), \* alphabetic; 0 as 0.
Public Function VTFormatPatternNumber(ByVal value As Long, ByVal style As String) As String
    Dim amounts As Variant
    Dim numerals As Variant
    Dim index As Long
    Dim text As String

    If value <= 0 Or style = "1" Or Len(style) = 0 Then
        VTFormatPatternNumber = CStr(value)
        Exit Function
    End If
    Select Case style
        Case "I", "i"
            amounts = Array(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
            numerals = Array("M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I")
            For index = 0 To 12
                Do While value >= amounts(index)
                    text = text & numerals(index)
                    value = value - amounts(index)
                Loop
            Next index
        Case "A", "a"
            text = String$((value - 1) \ 26 + 1, Chr$(65 + (value - 1) Mod 26))
        Case Else
            text = CStr(value)
    End Select
    If style = "i" Or style = "a" Then text = LCase$(text)
    VTFormatPatternNumber = text
End Function

' The format switch word VisualTeX writes for a number style.
Public Function VTNumberStyleSwitchWord(ByVal style As String) As String
    Select Case style
        Case "I": VTNumberStyleSwitchWord = "ROMAN"
        Case "i": VTNumberStyleSwitchWord = "roman"
        Case "A": VTNumberStyleSwitchWord = "ALPHABETIC"
        Case "a": VTNumberStyleSwitchWord = "alphabetic"
        Case Else: VTNumberStyleSwitchWord = "ARABIC"
    End Select
End Function

' The number style of a SEQ instruction's \* switch ("1" for none or ARABIC),
' or "" for a switch VisualTeX does not write.
Public Function VTSequenceInstructionStyle(ByVal instruction As String) As String
    Dim position As Long
    Dim word As String
    Dim character As String

    VTSequenceInstructionStyle = "1"
    position = InStr(1, instruction, "\*", vbBinaryCompare)
    Do While position > 0
        word = LTrim$(Mid$(instruction, position + 2))
        If InStr(1, word, " ", vbBinaryCompare) > 0 Then word = Left$(word, InStr(1, word, " ", vbBinaryCompare) - 1)
        If StrComp(word, "MERGEFORMAT", vbTextCompare) <> 0 And _
           StrComp(word, "CHARFORMAT", vbTextCompare) <> 0 Then
            character = Left$(word, 1)
            Select Case LCase$(word)
                Case "arabic": VTSequenceInstructionStyle = "1"
                Case "roman": VTSequenceInstructionStyle = IIf(character = "R", "I", "i")
                Case "alphabetic": VTSequenceInstructionStyle = IIf(character = "A", "A", "a")
                Case Else: VTSequenceInstructionStyle = ""
            End Select
            Exit Function
        End If
        position = InStr(position + 2, instruction, "\*", vbBinaryCompare)
    Loop
End Function

' The five presets as MathType formats of their own.
Private Function VTPresetNumberPattern(ByVal numberingMode As String, ByVal separatorText As String) As String
    Select Case numberingMode
        Case VT_WORD_NUMBERING_MODE_CHAPTER
            VTPresetNumberPattern = "(#C1" & IIf(separatorText = "-", "-", ".") & "#E1)"
        Case VT_WORD_NUMBERING_MODE_SECTION
            VTPresetNumberPattern = "(#C1.#S1" & IIf(separatorText = "-", "-", ".") & "#E1)"
        Case Else
            VTPresetNumberPattern = "(#E1)"
    End Select
End Function

' The preset (index as in the Ribbon menu, 0..4) a pattern is, or -1.
Public Function VTNumberPatternPresetIndex(ByVal pattern As String) As Long
    Select Case pattern
        Case "(#E1)": VTNumberPatternPresetIndex = 0
        Case "(#C1.#E1)": VTNumberPatternPresetIndex = 1
        Case "(#C1-#E1)": VTNumberPatternPresetIndex = 2
        Case "(#C1.#S1.#E1)": VTNumberPatternPresetIndex = 3
        Case "(#C1.#S1-#E1)": VTNumberPatternPresetIndex = 4
        Case Else: VTNumberPatternPresetIndex = -1
    End Select
End Function

Private Sub VTPresetNumbering( _
    ByVal presetIndex As Long, ByRef numberingMode As String, ByRef separatorText As String)

    Select Case presetIndex
        Case 1, 2: numberingMode = VT_WORD_NUMBERING_MODE_CHAPTER
        Case 3, 4: numberingMode = VT_WORD_NUMBERING_MODE_SECTION
        Case Else: numberingMode = VT_WORD_NUMBERING_MODE_SEQUENCE
    End Select
    separatorText = IIf(presetIndex = 2 Or presetIndex = 4, "-", ".")
End Sub

' Mode and separator of a custom format: those of the preset of its level.
Private Sub VTCustomNumbering( _
    ByVal pattern As String, ByRef numberingMode As String, ByRef separatorText As String)

    Select Case VTNumberPatternLevel(pattern)
        Case 1: numberingMode = VT_WORD_NUMBERING_MODE_CHAPTER
        Case 2: numberingMode = VT_WORD_NUMBERING_MODE_SECTION
        Case Else: numberingMode = VT_WORD_NUMBERING_MODE_SEQUENCE
    End Select
    separatorText = "."
    If numberingMode <> VT_WORD_NUMBERING_MODE_SEQUENCE Then _
        separatorText = VTNumberPatternWordSeparator(pattern)
End Sub

' MathType's Format Equation Numbers dialog (MTEqnNumFormatDlg.InitFormatSettings
' + GetFormat, 1-based positions as in its source): the format it shows for a
' document holding this one, rebuilt from its boxes when it reads it as a
' Simple format, else the text as it is.
Public Function VTMathTypeDialogShows(ByVal pattern As String) As String
    Dim shown As String
    Call VTMathTypeDialogRead(pattern, shown)
    VTMathTypeDialogShows = shown
End Function

' True when the dialog reads the format as a Simple format (else it shows the
' Advanced page, and MathType marks the document MTCustomEquationNumber).
Private Function VTMathTypeDialogRead(ByVal pattern As String, ByRef shown As String) As Boolean
    Const enclosureStarts As String = "([{<"
    Const enclosureEnds As String = ")]}>"
    Dim enclosure As Boolean
    Dim enclosureIndex As Long
    Dim hasChapter As Boolean
    Dim hasSection As Boolean
    Dim hasEquation As Boolean
    Dim chapterStyle As Long
    Dim sectionStyle As Long
    Dim equationStyle As Long
    Dim separatorOn As Boolean
    Dim separatorText As String
    Dim simple As Boolean
    Dim pos1 As Long
    Dim pos2 As Long
    Dim part As Long
    Dim style As Long
    Dim token As String

    shown = ""
    If Len(pattern) > 0 Then pos1 = InStr(1, enclosureStarts, Left$(pattern, 1), vbBinaryCompare)
    If pos1 > 0 Then
        If Right$(pattern, 1) = Mid$(enclosureEnds, pos1, 1) Then
            enclosure = True
            enclosureIndex = pos1
            pos1 = 1
        End If
    End If
    pos1 = pos1 + 1
    Do While pos1 <= Len(pattern)
        pos2 = InStr(pos1, pattern, "#", vbBinaryCompare)
        If pos2 <= 0 Then
            If Not enclosure Or pos1 < Len(pattern) Then simple = False
            GoTo Decided
        End If
        token = Mid$(pattern, pos1, pos2 - pos1)
        If Not separatorOn And Len(token) > 0 Then
            separatorOn = True
            separatorText = token
        ElseIf StrComp(separatorText, token, vbBinaryCompare) <> 0 Then
            simple = False
            GoTo Decided
        End If
        pos2 = pos2 + 1
        part = 0
        If pos2 <= Len(pattern) Then part = InStr(1, VT_NUMBER_PATTERN_PARTS, Mid$(pattern, pos2, 1), vbBinaryCompare)
        If part <= 0 Then
            simple = False
            GoTo Decided
        End If
        pos2 = pos2 + 1
        style = 0
        If pos2 <= Len(pattern) Then style = InStr(1, VT_NUMBER_PATTERN_STYLES, Mid$(pattern, pos2, 1), vbBinaryCompare)
        If style <= 0 Then
            simple = False
            GoTo Decided
        End If
        Select Case part
            Case 1
                hasChapter = True
                chapterStyle = style
            Case 2
                hasSection = True
                sectionStyle = style
            Case Else
                hasEquation = True
                equationStyle = style
        End Select
        simple = True
        pos2 = pos2 + 1
        pos1 = pos2
    Loop

Decided:
    VTMathTypeDialogRead = simple
    If Not simple Then
        shown = pattern
        Exit Function
    End If
    If Not separatorOn Then separatorText = ""
    If enclosure Then shown = Mid$(enclosureStarts, enclosureIndex, 1)
    If hasChapter Then
        shown = shown & "#C" & Mid$(VT_NUMBER_PATTERN_STYLES, chapterStyle, 1)
        If hasSection Or hasEquation Then shown = shown & separatorText
    End If
    If hasSection Then
        shown = shown & "#S" & Mid$(VT_NUMBER_PATTERN_STYLES, sectionStyle, 1)
        If hasEquation Then shown = shown & separatorText
    End If
    If hasEquation Then shown = shown & "#E" & Mid$(VT_NUMBER_PATTERN_STYLES, equationStyle, 1)
    If enclosure Then shown = shown & Mid$(enclosureEnds, enclosureIndex, 1)
End Function

' Why a format cannot be a document's custom equation number format, or "".
' MathType users must see it as it is: a format MathType's dialog would show
' differently is refused.
Public Function VTNumberPatternProblem(ByVal pattern As String) As String
    Dim position As Long
    Dim code As Long
    Dim segments As Collection
    Dim segment As Variant
    Dim hashCount As Long
    Dim numberCount As Long
    Dim part As Variant
    Dim partCount As Long
    Dim shown As String

    If Len(pattern) = 0 Then
        VTNumberPatternProblem = VTU("\u7F16\u53F7\u683C\u5F0F\u4E3A\u7A7A\u3002")
        Exit Function
    End If
    If Len(pattern) > VT_NUMBER_PATTERN_MAX_LENGTH Then
        VTNumberPatternProblem = VTU("\u7F16\u53F7\u683C\u5F0F\u592A\u957F\u3002")
        Exit Function
    End If
    If VTV2IsSpace(Left$(pattern, 1)) Or VTV2IsSpace(Right$(pattern, 1)) Then
        VTNumberPatternProblem = VTU("\u7F16\u53F7\u683C\u5F0F\u4E0D\u80FD\u4EE5\u7A7A\u683C\u5F00\u5934\u6216\u7ED3\u5C3E\u3002")
        Exit Function
    End If
    For position = 1 To Len(pattern)
        code = AscW(Mid$(pattern, position, 1))
        If code < 0 Then code = code + 65536
        If code < 32 Or (code >= 127 And code <= 159) Or code = &HFFFC& Then
            VTNumberPatternProblem = VTU("\u7F16\u53F7\u683C\u5F0F\u4E2D\u6709\u63A7\u5236\u5B57\u7B26\u3002")
            Exit Function
        End If
        If code = 92 Then
            VTNumberPatternProblem = VTU("\u7F16\u53F7\u683C\u5F0F\u4E0D\u80FD\u542B \u005C\u3002")
            Exit Function
        End If
        If code = 35 Then hashCount = hashCount + 1
    Next position
    Set segments = VTNumberPatternSegments(pattern)
    For Each segment In segments
        If segment(0) <> "" Then numberCount = numberCount + 1
    Next segment
    If hashCount <> numberCount Then
        VTNumberPatternProblem = VTU("# \u53EA\u80FD\u5199\u6210 #C\u3001#S\u3001#E \u540E\u63A5 1\u3001I\u3001i\u3001A \u6216 a\u3002")
        Exit Function
    End If
    If Not VTNumberPatternHas(segments, "E") Then
        VTNumberPatternProblem = VTU("\u7F16\u53F7\u683C\u5F0F\u7F3A\u5C11\u516C\u5F0F\u53F7 #E\u3002")
        Exit Function
    End If
    For Each part In Array("C", "S", "E")
        partCount = 0
        For Each segment In segments
            If segment(0) = part Then partCount = partCount + 1
        Next segment
        If partCount > 1 Then
            VTNumberPatternProblem = VTU("\u6BCF\u79CD\u7F16\u53F7\u53EA\u80FD\u51FA\u73B0\u4E00\u6B21\u3002")
            Exit Function
        End If
    Next part
    ' VisualTeX counts a section within its chapter (Heading 1, then Heading 2).
    If VTNumberPatternHas(segments, "S") And Not VTNumberPatternHas(segments, "C") Then
        VTNumberPatternProblem = VTU("\u8282\u53F7 #S \u9700\u8981\u540C\u65F6\u6709\u7AE0\u53F7 #C\u3002")
        Exit Function
    End If
    If segments(segments.Count)(0) <> "" Then
        VTNumberPatternProblem = VTU("\u7F16\u53F7\u683C\u5F0F\u9700\u4EE5\u6587\u5B57\u7ED3\u5C3E\uFF08\u5982\u53F3\u62EC\u53F7\uFF09\u3002")
        Exit Function
    End If
    shown = VTMathTypeDialogShows(pattern)
    If StrComp(shown, pattern, vbBinaryCompare) <> 0 Then
        VTNumberPatternProblem = VTU("MathType \u4F1A\u628A\u8FD9\u4E2A\u683C\u5F0F\u663E\u793A\u4E3A ") & shown & VTU("\u3002")
    End If
End Function

' The document's MathType format (MTEquationNumber2) when VisualTeX can number
' by it: a preset (pattern "") or a custom format.
Private Function VTTryMathTypeEquationNumbering( _
    ByVal documentObject As Document, _
    ByRef numberingMode As String, _
    ByRef separatorText As String, _
    ByRef pattern As String) As Boolean

    Dim docProperty As Object
    Dim text As String
    Dim found As Boolean
    Dim presetIndex As Long

    On Error GoTo Unavailable
    For Each docProperty In documentObject.CustomDocumentProperties
        If StrComp(docProperty.Name, VT_WORD_MATHTYPE_FORMAT_PROPERTY, vbBinaryCompare) = 0 Then
            text = CStr(docProperty.Value)
            found = True
            Exit For
        End If
    Next docProperty
    On Error GoTo 0
    If Not found Or Len(text) = 0 Then Exit Function
    presetIndex = VTNumberPatternPresetIndex(text)
    If presetIndex >= 0 Then
        VTPresetNumbering presetIndex, numberingMode, separatorText
        pattern = ""
    ElseIf Len(VTNumberPatternProblem(text)) = 0 Then
        VTCustomNumbering text, numberingMode, separatorText
        pattern = text
    Else
        Exit Function
    End If
    VTTryMathTypeEquationNumbering = True
    Exit Function

Unavailable:
    Err.Clear
End Function

' Writes the format where MathType reads it, as MathType's Format Equation
' Numbers dialog writes it (MTEqnNumFormat.SetEqnNumFormat): every
' MTEquationNumber2 chunk and MTCustomEquationNumber removed, MTEquationNumber2
' = the format, MTCustomEquationNumber = "1" when the dialog shows it as an
' Advanced format. MathType's own Insert Equation Number then continues in it.
Public Sub VTWriteMathTypeNumberFormat( _
    ByVal documentObject As Document, _
    ByVal numberingMode As String, _
    ByVal separatorText As String, _
    ByVal pattern As String)

    Dim properties As Object
    Dim docProperty As Object
    Dim names As New Collection
    Dim propertyName As Variant
    Dim suffix As String
    Dim shown As String

    If Len(pattern) = 0 Then pattern = VTPresetNumberPattern(numberingMode, separatorText)
    Set properties = documentObject.CustomDocumentProperties
    For Each docProperty In properties
        If Left$(docProperty.Name, Len(VT_WORD_MATHTYPE_FORMAT_PROPERTY)) = VT_WORD_MATHTYPE_FORMAT_PROPERTY Then
            suffix = Trim$(Mid$(docProperty.Name, Len(VT_WORD_MATHTYPE_FORMAT_PROPERTY) + 1))
            If Len(suffix) = 0 Or (suffix Like String$(Len(suffix), "#")) Then names.Add docProperty.Name
        ElseIf StrComp(docProperty.Name, VT_WORD_MATHTYPE_CUSTOM_PROPERTY, vbBinaryCompare) = 0 Then
            names.Add docProperty.Name
        End If
    Next docProperty
    For Each propertyName In names
        properties(CStr(propertyName)).Delete
    Next propertyName
    properties.Add Name:=VT_WORD_MATHTYPE_FORMAT_PROPERTY, LinkToContent:=False, Type:=4, Value:=pattern
    If Not VTMathTypeDialogRead(pattern, shown) Then
        properties.Add Name:=VT_WORD_MATHTYPE_CUSTOM_PROPERTY, LinkToContent:=False, Type:=4, Value:="1"
    End If
End Sub

' A number written in a custom format the document does not record yet (it
' came from the user's default): the format is kept for the session and
' written where MathType reads it, so the document's numbers stay readable as
' they are written when the document is opened again.
Public Sub VTRecordCustomNumbering(ByVal documentObject As Document)
    Dim numberingMode As String
    Dim separatorText As String
    Dim pattern As String
    Dim recordedMode As String
    Dim recordedSeparator As String
    Dim recordedPattern As String

    If documentObject Is Nothing Then Exit Sub
    VTResolveEquationNumbering documentObject, numberingMode, separatorText, pattern
    If Len(pattern) = 0 Then Exit Sub
    VTRememberEquationNumbering documentObject, numberingMode, separatorText, pattern
    If VTTryMathTypeEquationNumbering(documentObject, recordedMode, recordedSeparator, recordedPattern) Then
        If StrComp(recordedPattern, pattern, vbBinaryCompare) = 0 Then Exit Sub
    End If
    VTWriteMathTypeNumberFormat documentObject, numberingMode, separatorText, pattern
End Sub

' The document's custom format, or "" for a preset.
Public Function VTEquationNumberingPattern(ByVal documentObject As Document) As String
    Dim numberingMode As String
    Dim separatorText As String
    Dim pattern As String

    VTResolveEquationNumbering documentObject, numberingMode, separatorText, pattern
    VTEquationNumberingPattern = pattern
End Function

' The format shown in the custom format box: the custom format, or the
' preset's own MathType format.
Public Function VTEquationNumberingPatternText(ByVal documentObject As Document) As String
    Dim numberingMode As String
    Dim separatorText As String
    Dim pattern As String

    VTResolveEquationNumbering documentObject, numberingMode, separatorText, pattern
    If Len(pattern) = 0 Then pattern = VTPresetNumberPattern(numberingMode, separatorText)
    VTEquationNumberingPatternText = pattern
End Function

' The equation number style of the document's picture numbers ("1" for a preset).
Public Function VTImageEquationNumberStyle(ByVal documentObject As Document) As String
    Dim segment As Variant
    Dim pattern As String

    VTImageEquationNumberStyle = "1"
    pattern = VTEquationNumberingPattern(documentObject)
    If Len(pattern) = 0 Then Exit Function
    For Each segment In VTNumberPatternSegments(pattern)
        If segment(0) = "E" Then VTImageEquationNumberStyle = segment(2)
    Next segment
End Function

' The literal text around a picture number's bare number (a reference's
' brackets): the custom format's opening and closing text, else ( and ).
Public Sub VTImageNumberBrackets( _
    ByVal documentObject As Document, ByRef opening As String, ByRef closing As String)

    Dim pattern As String

    opening = "("
    closing = ")"
    pattern = VTEquationNumberingPattern(documentObject)
    If Len(pattern) > 0 Then VTNumberPatternBrackets pattern, opening, closing
End Sub

' The text of a picture formula's number for a chapter or section number
' ("3", "3.2", "" in continuous numbering), with VTNumberSlot() where its
' current-value SEQ field goes: "(3" U+2010 slot ")" in a preset (the dash as
' U+2010, see VTEquationNumberingDisplaySeparator), the custom format's text
' with its chapter and section numbers otherwise.
Public Function VTImageNumberLabel( _
    ByVal documentObject As Document, ByVal headingPrefix As String) As String

    Dim pattern As String
    Dim parts() As String
    Dim chapterNumber As Long
    Dim sectionNumber As Long
    Dim segment As Variant
    Dim text As String

    pattern = VTEquationNumberingPattern(documentObject)
    If Len(pattern) = 0 Then
        If VTEquationNumberingRestartLevel(documentObject) > 0 Then
            VTImageNumberLabel = "(" & headingPrefix & _
                VTEquationNumberingDisplaySeparator(documentObject) & VTNumberSlot() & ")"
        Else
            VTImageNumberLabel = "(" & VTNumberSlot() & ")"
        End If
        Exit Function
    End If
    parts = Split(headingPrefix, ".")
    If UBound(parts) >= 0 Then chapterNumber = CLng(Val(parts(0)))
    If UBound(parts) >= 1 Then sectionNumber = CLng(Val(parts(1)))
    For Each segment In VTNumberPatternSegments(pattern)
        Select Case segment(0)
            Case "C": text = text & VTFormatPatternNumber(chapterNumber, segment(2))
            Case "S": text = text & VTFormatPatternNumber(sectionNumber, segment(2))
            Case "E": text = text & VTNumberSlot()
            Case Else: text = text & segment(1)
        End Select
    Next segment
    VTImageNumberLabel = text
End Function

' A line of text asked from the user in an AppleScript dialog (AskVisualTeXText
' in VisualTeXWord.scpt): VBA's InputBox on the Mac shows no Chinese and loses
' full-width text typed into it. "" when cancelled.
Private Function VTAskText( _
    ByVal titleText As String, ByVal promptText As String, ByVal defaultText As String) As String

    Dim response As String

    response = VTFileBridgeCall("AskVisualTeXText", VTBase64UrlEncodeUtf8( _
        titleText & ChrW(31) & promptText & ChrW(31) & defaultText & ChrW(31) & _
        VTU("\u786E\u5B9A") & ChrW(31) & VTU("\u53D6\u6D88")))
    If Len(response) > 0 Then VTAskText = VTBase64UrlDecodeUtf8(response)
End Function

' The Ribbon's custom format box: the format typed as MathType writes it,
' asked again with the reason while it cannot be used.
Public Sub VTPromptCustomEquationNumberingFormat()
    Dim answer As String
    Dim problem As String
    Dim promptText As String
    Dim presetIndex As Long

    On Error GoTo Failed
    If Documents.Count = 0 Then
        Err.Raise vbObjectError + 7401, "VisualTeX", "Open a Word document first."
    End If
    answer = VTEquationNumberingPatternText(ActiveDocument)
    Do
        promptText = VTU("#C \u7AE0\u53F7   #S \u8282\u53F7   #E \u516C\u5F0F\u53F7\uFF0C\u540E\u63A5 1\u3001I\u3001i\u3001A \u6216 a")
        If Len(problem) > 0 Then promptText = promptText & vbCr & vbCr & problem
        answer = VTAskText(VTU("\u81EA\u5B9A\u4E49\u7F16\u53F7\u683C\u5F0F"), promptText, answer)
        If Len(answer) = 0 Then Exit Sub
        problem = VTNumberPatternProblem(answer)
    Loop While Len(problem) > 0
    presetIndex = VTNumberPatternPresetIndex(answer)
    If presetIndex >= 0 Then
        VTApplyEquationNumberingFormatPreset presetIndex
    Else
        VTApplyEquationNumberingFormatPattern answer
    End If
    Exit Sub

Failed:
    VTShowError "equation numbering format", Err.Number, Err.Description
End Sub
