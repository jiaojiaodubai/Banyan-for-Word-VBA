Option Explicit

' ============================================================================
' Module  : testEndnoteScenario
' Purpose : Scenario matrix for note-citation bibliography placement and
'           footnote/endnote conversions, mirroring the WPS scenario suite
'           (test/endnote-scenarios.test.ts).
'
'           Word and WPS implementations differ, but the tested situations must
'           stay comparable:
'             - footnote (existing tests)
'             - section-end endnotes: bibliography before / after the notes
'             - document-end endnotes: bibliography before / after the notes
'             - footnote <-> section-end <-> document-end conversions
'
'           These tests are dialog-free and backend-free: they use Field
'           primitives and the mode/scope/cleanup functions, not
'           BibliographyAction (which asks the backend and shows MsgBox).
'
'           Run the FULL suite via test/Run-Tests.ps1.
' ============================================================================

Private m_failure As String

Public Function RunTests() As String
    Dim report As String
    m_failure = ""
    report = "testEndnoteScenario" & vbCrLf & String(40, "-") & vbCrLf
    report = report & ScenarioResult("section-end bibliography before notes", TestScenarioSectionEndBefore()) & vbCrLf
    report = report & ScenarioResult("section-end bibliography after notes", TestScenarioSectionEndAfter()) & vbCrLf
    report = report & ScenarioResult("document-end bibliography before notes", TestScenarioDocumentEndBefore()) & vbCrLf
    report = report & ScenarioResult("document-end bibliography after notes", TestScenarioDocumentEndAfter()) & vbCrLf
    report = report & ScenarioResult("footnote to section-end keeps main-text bibliography", TestScenarioFootnoteToSectionEnd()) & vbCrLf
    report = report & ScenarioResult("section-end to footnote keeps main-text bibliography", TestScenarioSectionEndToFootnote()) & vbCrLf
    report = report & ScenarioResult("section-end to document-end keeps main-text residue", TestScenarioSectionEndToDocumentEnd()) & vbCrLf
    report = report & ScenarioResult("document-end to section-end keeps global block until main-text replaces it", TestScenarioDocumentEndToSectionEnd()) & vbCrLf
    report = report & ScenarioResult("document-end to footnote removes note-story bibliography", TestScenarioDocumentEndToFootnote()) & vbCrLf
    If Len(m_failure) > 0 Then report = report & "[INFO] last failure detail: " & m_failure & vbCrLf
    ScenarioReset
    RunTests = report
End Function


' --- Scenario 1: section-end bibliography before notes -----------------------

Private Function TestScenarioSectionEndBefore() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfSection

    If Not ScenarioAddEndnote("scenario-sec-before-1") Then GoTo ErrHandler
    Dim anchor As Range
    Set anchor = ScenarioDocEnd()

    Dim scope As Collection
    Set scope = FieldNoteBibliographyScope(anchor)
    Dim ok As Boolean
    ok = (Not scope Is Nothing) And (CStr(scope("status")) = "ok") And (Not CBool(scope("strict")))
    If ok Then
        ok = ScenarioAddBibliography(anchor, "scenario-sec-before-bib", "before notes") And _
             (ScenarioMainBibliographyCount() = 1) And _
             (ScenarioEndnoteStoryBibliographyCount() = 0)
    End If
    TestScenarioSectionEndBefore = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "section-end before error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioSectionEndBefore = False
    ScenarioReset
End Function


' --- Scenario 2: section-end bibliography after notes ------------------------

Private Function TestScenarioSectionEndAfter() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfSection

    doc.Content.Text = "SCENARIO S1 BODY. "
    If Not ScenarioAddEndnote("scenario-sec-after-1") Then GoTo ErrHandler
    Dim breakOne As Field
    Set breakOne = ScenarioAddChapterBreakAtEnd()
    If breakOne Is Nothing Then GoTo ErrHandler
    doc.Content.InsertAfter "SCENARIO S2 BODY. "
    Dim breakTwo As Field
    Set breakTwo = ScenarioAddChapterBreakAtEnd()
    If breakTwo Is Nothing Then GoTo ErrHandler
    If Not ScenarioAddEndnote("scenario-sec-after-2") Then GoTo ErrHandler

    ' Anchor between the first chapter break and the S2 citation: the strict
    ' ChapterBreak rule must resolve to the second note only.
    Dim anchor As Range
    Set anchor = doc.Range(breakOne.Code.End + 1, breakOne.Code.End + 1)
    Dim scope As Collection
    Set scope = FieldNoteBibliographyScope(anchor)
    Dim ok As Boolean
    ok = (Not scope Is Nothing) And (CStr(scope("status")) = "ok") And CBool(scope("strict")) And _
         (scope("notePairs").Count = 1)
    If ok Then
        ok = ScenarioAddBibliography(anchor, "scenario-sec-after-bib", "after notes") And _
             (ScenarioMainBibliographyCount() = 1)
    End If
    TestScenarioSectionEndAfter = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "section-end after error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioSectionEndAfter = False
    ScenarioReset
End Function


' --- Scenario 3: document-end bibliography before notes ----------------------

Private Function TestScenarioDocumentEndBefore() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfDocument

    If Not ScenarioAddEndnote("scenario-doc-before-1") Then GoTo ErrHandler
    If Not ScenarioAddEndnote("scenario-doc-before-2") Then GoTo ErrHandler
    Dim anchor As Range
    Set anchor = ScenarioDocEnd()

    Dim scope As Collection
    Set scope = FieldNoteBibliographyScope(anchor)
    Dim ok As Boolean
    Dim scopeStatus As String
    If scope Is Nothing Then
        scopeStatus = "nothing"
    Else
        scopeStatus = CStr(scope("status"))
    End If
    ok = (Not scope Is Nothing) And (scopeStatus = "ok") And (Not CBool(scope("strict")))
    Dim globalBefore As Boolean
    globalBefore = FieldIsEndnoteGlobalMode()
    If ok Then
        ' Document-end endnotes must no longer force the endnote-area model.
        Dim addOk As Boolean
        addOk = ScenarioAddBibliography(anchor, "scenario-doc-before-bib", "before notes")
        ok = (Not globalBefore) And addOk And _
             (ScenarioMainBibliographyCount() = 1) And (ScenarioEndnoteStoryBibliographyCount() = 0)
    End If
    If Not ok Then
        m_failure = "document-end before scope=" & scopeStatus & " globalBefore=" & CStr(globalBefore) & _
                    " main=" & CStr(ScenarioMainBibliographyCount()) & _
                    " story=" & CStr(ScenarioEndnoteStoryBibliographyCount())
    End If
    TestScenarioDocumentEndBefore = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "document-end before error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioDocumentEndBefore = False
    ScenarioReset
End Function


' --- Scenario 4: document-end bibliography after notes -----------------------

Private Function TestScenarioDocumentEndAfter() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfDocument

    If Not ScenarioAddEndnote("scenario-doc-after-1") Then GoTo ErrHandler
    If Not ScenarioAddEndnote("scenario-doc-after-2") Then GoTo ErrHandler

    Dim ok As Boolean
    ok = ScenarioAddStoryBibliography("scenario-doc-after-bib", "after notes")
    If ok Then
        ok = FieldIsEndnoteGlobalMode() And (Not (FieldEndnoteStoryEndRange() Is Nothing))
        ok = ok And (ScenarioMainBibliographyCount() = 0)
        ok = ok And (ScenarioEndnoteStoryBibliographyCount() = 1)
    End If
    TestScenarioDocumentEndAfter = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "document-end after error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioDocumentEndAfter = False
    ScenarioReset
End Function


' --- Scenario 5: footnote -> section-end -------------------------------------

Private Function TestScenarioFootnoteToSectionEnd() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    If Not ScenarioAddFootnote("scenario-fn-to-sec-1") Then GoTo ErrHandler
    Dim anchor As Range
    Set anchor = ScenarioDocEnd()
    If Not ScenarioAddBibliography(anchor, "scenario-fn-to-sec-bib", "footnote bib") Then GoTo ErrHandler

    doc.Content.EndnoteOptions.Location = wdEndOfSection
    doc.Footnotes.Convert

    Dim ok As Boolean
    ok = (doc.Footnotes.Count = 0) And (doc.Endnotes.Count = 1)
    ok = ok And (ScenarioMainBibliographyCount() = 1)
    ok = ok And (ScenarioEndnoteStoryBibliographyCount() = 0)
    ok = ok And (FieldNoteKindInDocument() = FIELD_NOTE_KIND_ENDNOTE)
    TestScenarioFootnoteToSectionEnd = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "footnote to section-end error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioFootnoteToSectionEnd = False
    ScenarioReset
End Function


' --- Scenario 6: section-end -> footnote -------------------------------------

Private Function TestScenarioSectionEndToFootnote() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfSection
    If Not ScenarioAddEndnote("scenario-sec-to-fn-1") Then GoTo ErrHandler
    Dim anchor As Range
    Set anchor = ScenarioDocEnd()
    If Not ScenarioAddBibliography(anchor, "scenario-sec-to-fn-bib", "section bib") Then GoTo ErrHandler

    doc.Endnotes.Convert

    Dim ok As Boolean
    ok = (doc.Endnotes.Count = 0) And (doc.Footnotes.Count = 1)
    ok = ok And (ScenarioMainBibliographyCount() = 1)
    ok = ok And (ScenarioFootnoteStoryBibliographyCount() = 0)
    ok = ok And (FieldNoteKindInDocument() = FIELD_NOTE_KIND_FOOTNOTE)
    TestScenarioSectionEndToFootnote = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "section-end to footnote error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioSectionEndToFootnote = False
    ScenarioReset
End Function


' --- Scenario 7: section-end -> document-end ---------------------------------

Private Function TestScenarioSectionEndToDocumentEnd() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfSection
    If Not ScenarioAddEndnote("scenario-sec-to-doc-1") Then GoTo ErrHandler
    Dim anchor As Range
    Set anchor = ScenarioDocEnd()
    If Not ScenarioAddBibliography(anchor, "scenario-sec-to-doc-bib", "section bib") Then GoTo ErrHandler

    doc.Content.EndnoteOptions.Location = wdEndOfDocument

    Dim ok As Boolean
    Dim docMode As Boolean
    Dim globalMode As Boolean
    docMode = FieldIsEndnoteDocumentMode()
    globalMode = FieldIsEndnoteGlobalMode()
    ok = docMode And (Not globalMode)
    ok = ok And (ScenarioMainBibliographyCount() = 1)
    ok = ok And (ScenarioEndnoteStoryBibliographyCount() = 0)
    ok = ok And (doc.Endnotes.Count = 1)
    If Not ok Then
        Dim endnoteFields As String
        Dim codes As String
        Dim n As Long
        Dim f As Field
        endnoteFields = ""
        codes = ""
        For n = 1 To doc.Endnotes.Count
            endnoteFields = endnoteFields & CStr(n) & ":" & CStr(doc.Endnotes(n).Range.Fields.Count) & " "
            For Each f In doc.Endnotes(n).Range.Fields
                codes = codes & "[" & f.Code.Text & "]"
            Next f
        Next n
        m_failure = "section-end to doc-end docMode=" & CStr(docMode) & " global=" & CStr(globalMode) & _
                    " main=" & CStr(ScenarioMainBibliographyCount()) & _
                    " story=" & CStr(ScenarioEndnoteStoryBibliographyCount()) & _
                    " endnotes=" & CStr(doc.Endnotes.Count) & " noteFields=" & endnoteFields & _
                    " hasBibStory=" & CStr(FieldHasBibliographyInEndnoteStory()) & " codes=" & codes
    End If
    TestScenarioSectionEndToDocumentEnd = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "section-end to document-end error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioSectionEndToDocumentEnd = False
    ScenarioReset
End Function


' --- Scenario 8: document-end -> section-end ---------------------------------

Private Function TestScenarioDocumentEndToSectionEnd() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfDocument
    If Not ScenarioAddEndnote("scenario-doc-to-sec-1") Then GoTo ErrHandler
    If Not ScenarioAddStoryBibliography("scenario-doc-to-sec-bib", "global bib") Then GoTo ErrHandler

    Dim ok As Boolean
    ok = FieldIsEndnoteGlobalMode() And (ScenarioEndnoteStoryBibliographyCount() = 1)
    If ok Then
        doc.Content.EndnoteOptions.Location = wdEndOfSection
        ' The story block is still a valid global bibliography after the switch.
        ok = FieldIsEndnoteGlobalMode() And (ScenarioEndnoteStoryBibliographyCount() = 1)
    End If
    If ok Then
        ' Main-text model takes over: the story block is deleted, then a
        ' main-text block becomes the only bibliography.
        FieldDeleteBibliographyFieldsInNoteStories
        ok = (Not FieldIsEndnoteGlobalMode()) And (ScenarioEndnoteStoryBibliographyCount() = 0)
        If ok Then
            Dim anchor As Range
            Set anchor = ScenarioDocEnd()
            ok = ScenarioAddBibliography(anchor, "scenario-doc-to-sec-main-bib", "main bib") And _
                 (ScenarioMainBibliographyCount() = 1)
        End If
    End If
    TestScenarioDocumentEndToSectionEnd = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "document-end to section-end error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioDocumentEndToSectionEnd = False
    ScenarioReset
End Function


' --- Scenario 9: document-end -> footnote ------------------------------------

Private Function TestScenarioDocumentEndToFootnote() As Boolean
    On Error GoTo ErrHandler
    ScenarioReset
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.EndnoteOptions.Location = wdEndOfDocument
    If Not ScenarioAddEndnote("scenario-doc-to-fn-1") Then GoTo ErrHandler
    If Not ScenarioAddStoryBibliography("scenario-doc-to-fn-bib", "global bib") Then GoTo ErrHandler

    doc.Endnotes.Convert
    FieldDeleteBibliographyFieldsInNoteStories

    Dim ok As Boolean
    ok = (doc.Endnotes.Count = 0) And (doc.Footnotes.Count = 1)
    ok = ok And (ScenarioFootnoteStoryBibliographyCount() = 0)
    ok = ok And (FieldNoteKindInDocument() = FIELD_NOTE_KIND_FOOTNOTE)
    TestScenarioDocumentEndToFootnote = ok
    ScenarioReset
    Exit Function
ErrHandler:
    m_failure = "document-end to footnote error " & CStr(Err.Number) & ": " & Err.Description
    TestScenarioDocumentEndToFootnote = False
    ScenarioReset
End Function


' --- helpers ----------------------------------------------------------------

Private Sub ScenarioReset()
    On Error Resume Next
    Dim doc As Document
    If ActiveDocument Is Nothing Then Exit Sub
    Set doc = ActiveDocument

    Dim caret As Range
    Set caret = doc.Content.Duplicate
    caret.Collapse wdCollapseEnd
    caret.Select

    Do While doc.Fields.Count > 0
        doc.Fields(1).Locked = False
        doc.Fields(1).Delete
    Loop
    Do While doc.Endnotes.Count > 0
        doc.Endnotes(doc.Endnotes.Count).Delete
    Loop
    Do While doc.Footnotes.Count > 0
        doc.Footnotes(doc.Footnotes.Count).Delete
    Loop

    doc.Content.Text = "Banyan scenario test. "
    doc.Content.EndnoteOptions.Location = wdEndOfSection
    On Error GoTo 0
End Sub

Private Function ScenarioDocEnd() As Range
    Set ScenarioDocEnd = ActiveDocument.Content.Duplicate
    ScenarioDocEnd.Collapse wdCollapseEnd
End Function

Private Function ScenarioAddEndnote(ByVal id As String) As Boolean
    On Error GoTo ErrHandler
    Dim data As Object
    Set data = FieldCreatePlaceholderNoteCitationData(id)
    Dim created As Collection
    Set created = FieldCreateNoteCitationAtRange(ScenarioDocEnd(), data, FIELD_NOTE_KIND_ENDNOTE)
    ScenarioAddEndnote = (Not created Is Nothing)
    Exit Function
ErrHandler:
    m_failure = "add endnote error " & CStr(Err.Number) & ": " & Err.Description
    ScenarioAddEndnote = False
End Function

Private Function ScenarioAddFootnote(ByVal id As String) As Boolean
    On Error GoTo ErrHandler
    Dim data As Object
    Set data = FieldCreatePlaceholderNoteCitationData(id)
    Dim created As Collection
    Set created = FieldCreateNoteCitationAtRange(ScenarioDocEnd(), data, FIELD_NOTE_KIND_FOOTNOTE)
    ScenarioAddFootnote = (Not created Is Nothing)
    Exit Function
ErrHandler:
    m_failure = "add footnote error " & CStr(Err.Number) & ": " & Err.Description
    ScenarioAddFootnote = False
End Function

Private Function ScenarioAddChapterBreakAtEnd() As Field
    On Error GoTo ErrHandler
    Dim range As Range
    Set range = ActiveDocument.Content.Duplicate
    range.Collapse wdCollapseEnd
    Set ScenarioAddChapterBreakAtEnd = FieldCreateRawAddinField( _
        range, " ==========Banyan chapter break (Do not edit)========== ")
    Exit Function
ErrHandler:
    m_failure = "add chapter break error " & CStr(Err.Number) & ": " & Err.Description
    Set ScenarioAddChapterBreakAtEnd = Nothing
End Function

Private Function ScenarioAddBibliography(ByVal targetRange As Range, ByVal id As String, ByVal text As String) As Boolean
    On Error GoTo ErrHandler
    Dim fld As Field
    Set fld = FieldCreateRawAddinField(targetRange, "BANYAN_BIBLIOGRAPHY " & id)
    If fld Is Nothing Then Exit Function
    Dim data As Object
    Set data = New Dictionary
    data("id") = id
    data("type") = "bibliography-title"
    Set data("content") = FieldCreateRichText(text)
    ScenarioAddBibliography = FieldWriteData(fld, data)
    Exit Function
ErrHandler:
    m_failure = "add bibliography error " & CStr(Err.Number) & ": " & Err.Description
    ScenarioAddBibliography = False
End Function

Private Function ScenarioAddStoryBibliography(ByVal id As String, ByVal text As String) As Boolean
    On Error GoTo ErrHandler
    Dim endRange As Range
    Set endRange = FieldEndnoteStoryEndRange()
    If endRange Is Nothing Then Exit Function
    endRange.InsertParagraphAfter
    endRange.Collapse wdCollapseEnd
    ScenarioAddStoryBibliography = ScenarioAddBibliography(endRange, id, text)
    Exit Function
ErrHandler:
    m_failure = "add story bibliography error " & CStr(Err.Number) & ": " & Err.Description
    ScenarioAddStoryBibliography = False
End Function

Private Function ScenarioMainBibliographyCount() As Long
    On Error Resume Next
    ScenarioMainBibliographyCount = FieldCollectBibliographyFieldsInRange(ActiveDocument.Content).Count
    On Error GoTo 0
End Function

Private Function ScenarioEndnoteStoryBibliographyCount() As Long
    On Error Resume Next
    If ActiveDocument.Endnotes.Count = 0 Then Exit Function
    ScenarioEndnoteStoryBibliographyCount = _
        FieldCollectBibliographyFieldsInRange(ActiveDocument.StoryRanges(wdEndnotesStory)).Count
    On Error GoTo 0
End Function

Private Function ScenarioFootnoteStoryBibliographyCount() As Long
    On Error Resume Next
    If ActiveDocument.Footnotes.Count = 0 Then Exit Function
    ScenarioFootnoteStoryBibliographyCount = _
        FieldCollectBibliographyFieldsInRange(ActiveDocument.StoryRanges(wdFootnotesStory)).Count
    On Error GoTo 0
End Function

Private Function ScenarioResult(ByVal name As String, ByVal passed As Boolean) As String
    ScenarioResult = TestResult(name, passed)
    If Not passed Then
        ScenarioResult = ScenarioResult & vbCrLf & "[INFO] " & name & ": " & m_failure
        m_failure = ""
    End If
End Function

Private Function TestResult(ByVal name As String, ByVal passed As Boolean) As String
    If passed Then
        TestResult = "[PASS] " & name
    Else
        TestResult = "[FAIL] " & name
    End If
End Function
