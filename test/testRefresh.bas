Option Explicit

' Regression tests for bibliography id-diff refresh. No backend calls are made.

Private m_failure As String

Public Function RunTests() As String
    Dim report As String
    report = "testRefresh" & vbCrLf & String(40, "-") & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography id diff add/delete/reorder/update", TestBibliographyIdDiff()) & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography tail append preserves prefix", TestBibliographyTailAppend()) & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography local insert preserves existing sequence", TestBibliographyLocalInsert()) & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography LCS preserves multiple segments", TestBibliographyMultipleSegments()) & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography drops line without id", TestBibliographyBrokenLineDropped()) & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography leaves empty-data field alone", TestBibliographyEmptyData()) & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography duplicate id line is dropped", TestBibliographyDuplicateLineDropped()) & vbCrLf
    m_failure = ""
    report = report & TestResult("style-name change does not refresh", TestNonCitationStyleKeysDoNotRefresh()) & vbCrLf
    m_failure = ""
    report = report & TestResult("restyle applies new Word styles", TestRestyleBibliography()) & vbCrLf
    m_failure = ""
    report = report & TestResult("bibliography diff in endnote story", TestEndnoteStoryBibliography()) & vbCrLf
    m_failure = ""
    report = report & TestResult("refresh failure dialog gating", TestRefreshDialogGating()) & vbCrLf
    m_failure = ""
    report = report & TestResult("refresh dialog gating decision table", TestRefreshDialogGatingFor()) & vbCrLf
    m_failure = ""
    report = report & TestResult("refresh error envelope parsing", TestRefreshErrorResponseParsing()) & vbCrLf
    RunTests = report
End Function

Private Function TestRefreshDialogGating() As Boolean
    ' The dev gate imports modTest with DEV_MODE=True, so a failed refresh must
    ' never pop a dialog during tests; cancelled/ok results are silent too.
    Dim result As Object
    Set result = New Dictionary
    result("ok") = False
    result("cancelled") = False
    result("errorCode") = "network"
    result("message") = "offline"
    Dim ok As Boolean
    ok = Not RefreshShouldShowFailureDialog(result)

    result("cancelled") = True
    ok = ok And Not RefreshShouldShowFailureDialog(result)

    result("cancelled") = False
    result("ok") = True
    ok = ok And Not RefreshShouldShowFailureDialog(result)

    TestRefreshDialogGating = ok
End Function

Private Function TestRefreshDialogGatingFor() As Boolean
    Dim result As Object
    Set result = New Dictionary
    result("ok") = False
    result("cancelled") = False
    Dim ok As Boolean
    ok = RefreshShouldShowFailureDialogFor(result, False)
    ok = ok And Not RefreshShouldShowFailureDialogFor(result, True)
    result("cancelled") = True
    ok = ok And Not RefreshShouldShowFailureDialogFor(result, False)
    result("cancelled") = False
    result("ok") = True
    ok = ok And Not RefreshShouldShowFailureDialogFor(result, False)
    TestRefreshDialogGatingFor = ok
End Function

Private Function TestRefreshErrorResponseParsing() As Boolean
    Dim parsed As Object
    Set parsed = RefreshParseErrorResponse("{""ok"":false,""error"":{""code"":""http_409"",""message"":""busy""}}")
    Dim ok As Boolean
    ok = Not parsed Is Nothing
    If ok Then
        ok = (DictKeyString(parsed, "code") = "http_409")
        ok = ok And (DictKeyString(parsed, "message") = "busy")
    End If
    ok = ok And RefreshParseErrorResponse("not-json") Is Nothing
    ok = ok And RefreshParseErrorResponse("{""ok"":true,""data"":{}}") Is Nothing
    Dim styleError As Object
    Set styleError = RefreshParseErrorResponse("{""ok"":false,""error"":{""code"":""style_not_found"",""message"":""missing""}}")
    ok = ok And Not styleError Is Nothing
    If Not styleError Is Nothing Then
        ok = ok And (DictKeyString(styleError, "code") = "style_not_found")
    End If
    TestRefreshErrorResponseParsing = ok
End Function


Private Function TestBibliographyMultipleSegments() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()
    Dim pref As Object
    Set pref = TestBibliographyPreference()

    Dim initial As Collection
    Set initial = New Collection
    initial.Add TestBibliographyLine("title", "bibliography-title", "References")
    initial.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    initial.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    initial.Add TestBibliographyLine("C", "bibliography-entry", "Entry C")
    initial.Add TestBibliographyLine("D", "bibliography-entry", "Entry D")
    InsertTestBibliography initial, pref
    Dim fields As Collection
    Set fields = TestBibliographyFields(startPos)
    fields(2).Result.Text = "LOCAL A"
    fields(5).Result.Text = "LOCAL D"

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("title", "bibliography-title", "References")
    updated.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    updated.Add TestBibliographyLine("X", "bibliography-entry", "Entry X")
    updated.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    updated.Add TestBibliographyLine("C", "bibliography-entry", "Entry C")
    updated.Add TestBibliographyLine("Y", "bibliography-entry", "Entry Y")
    updated.Add TestBibliographyLine("D", "bibliography-entry", "Entry D")

    Dim target As Range
    Set target = ActiveDocument.Range(startPos, ActiveDocument.Content.End)
    Dim ok As Boolean
    ok = RefreshBibliographyLinesInRange(target, updated, pref)
    Set fields = TestBibliographyFields(startPos)
    ok = ok And (fields.Count = 7)
    If fields.Count = 7 Then
        Dim orderText As String
        orderText = TestFieldId(fields(1)) & "," & TestFieldId(fields(2)) & "," & _
                    TestFieldId(fields(3)) & "," & TestFieldId(fields(4)) & "," & _
                    TestFieldId(fields(5)) & "," & TestFieldId(fields(6)) & "," & TestFieldId(fields(7))
        ok = ok And (orderText = "title,A,X,B,C,Y,D")
        ok = ok And (fields(2).Result.Text = "LOCAL A")
        ok = ok And (fields(7).Result.Text = "LOCAL D")
        If orderText <> "title,A,X,B,C,Y,D" Then m_failure = "multi-segment order=" & orderText
        If fields(2).Result.Text <> "LOCAL A" Or fields(7).Result.Text <> "LOCAL D" Then _
            m_failure = "a retained segment was rebuilt"
    End If

    EndTestArea startPos
    TestBibliographyMultipleSegments = ok
    Exit Function

ErrHandler:
    m_failure = "multi-segment error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestBibliographyMultipleSegments = False
End Function

Private Function TestBibliographyIdDiff() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()

    Dim pref As Object
    Set pref = TestBibliographyPreference()
    Dim initial As Collection
    Set initial = New Collection
    initial.Add TestBibliographyLine("title", "bibliography-title", "References")
    initial.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    initial.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    initial.Add TestBibliographyLine("C", "bibliography-entry", "Entry C")
    InsertTestBibliography initial, pref

    Dim fields As Collection
    Set fields = TestBibliographyFields(startPos)
    fields(1).Result.Text = "LOCAL TITLE"

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("title", "bibliography-title", "References")
    updated.Add TestBibliographyLine("C", "bibliography-entry", "Entry C updated")
    Dim lineA As Object
    Set lineA = TestBibliographyLine("A", "bibliography-entry", "Entry A")
    lineA("revision") = 2
    updated.Add lineA
    updated.Add TestBibliographyLine("D", "bibliography-entry", "Entry D")

    Dim target As Range
    Set target = ActiveDocument.Range(startPos, ActiveDocument.Content.End)
    Dim ok As Boolean
    ok = RefreshBibliographyLinesInRange(target, updated, pref)
    If Not ok Then
        m_failure = "apply returned false"
        GoTo Finish
    End If

    Set fields = TestBibliographyFields(startPos)
    If fields.Count <> 4 Then m_failure = "field count=" & CStr(fields.Count)
    ok = ok And (fields.Count = 4)
    If fields.Count = 4 Then
        Dim orderText As String
        orderText = TestFieldId(fields(1)) & "," & TestFieldId(fields(2)) & "," & TestFieldId(fields(3)) & "," & TestFieldId(fields(4))
        If orderText <> "title,C,A,D" Then m_failure = "order=" & orderText
        ok = ok And (orderText = "title,C,A,D")
        If fields(1).Result.Text <> "LOCAL TITLE" Then m_failure = "retained LCS field was rendered"
        ok = ok And (fields(1).Result.Text = "LOCAL TITLE")
        If fields(2).Result.Text <> "Entry C updated" Then m_failure = "C result=" & fields(2).Result.Text
        ok = ok And (fields(2).Result.Text = "Entry C updated")
        If fields(3).Result.Text <> "Entry A" Then m_failure = "A result=" & fields(3).Result.Text
        ok = ok And (fields(3).Result.Text = "Entry A")
        If fields(4).Result.Text <> "Entry D" Then m_failure = "D result=" & fields(4).Result.Text
        ok = ok And (fields(4).Result.Text = "Entry D")
        Dim storedA As Object
        Set storedA = FieldReadData(fields(3))
        If storedA Is Nothing Then
            m_failure = "A data missing"
            ok = False
        Else
            If Not storedA.Exists("revision") Then m_failure = "A revision missing"
            ok = ok And storedA.Exists("revision")
            If storedA.Exists("revision") Then ok = ok And (CLng(storedA("revision")) = 2)
        End If
    End If
    ok = ok And (Not ActiveDocument.Bookmarks.Exists(FieldGetBibliographyBookmarkName("B")))
    ok = ok And ActiveDocument.Bookmarks.Exists(FieldGetBibliographyBookmarkName("A"))
    ok = ok And ActiveDocument.Bookmarks.Exists(FieldGetBibliographyBookmarkName("C"))
    ok = ok And ActiveDocument.Bookmarks.Exists(FieldGetBibliographyBookmarkName("D"))

    ' Data is now identical. The locally edited title proves a no-op refresh
    ' does not render a retained LCS line.
    ok = ok And (Not RefreshBibliographyLinesInRange(target, updated, pref))
    Set fields = TestBibliographyFields(startPos)
    If fields.Count = 4 Then ok = ok And (fields(1).Result.Text = "LOCAL TITLE")

Finish:
    EndTestArea startPos
    TestBibliographyIdDiff = ok
    Exit Function

ErrHandler:
    m_failure = "error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestBibliographyIdDiff = False
End Function

Private Function TestBibliographyTailAppend() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()
    Dim pref As Object
    Set pref = TestBibliographyPreference()

    Dim initial As Collection
    Set initial = New Collection
    initial.Add TestBibliographyLine("title", "bibliography-title", "References")
    initial.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    initial.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    InsertTestBibliography initial, pref
    Dim fields As Collection
    Set fields = TestBibliographyFields(startPos)
    fields(2).Result.Text = "LOCAL A"

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("title", "bibliography-title", "References")
    updated.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    updated.Add TestBibliographyLine("B", "bibliography-entry", "Entry B updated")
    updated.Add TestBibliographyLine("C", "bibliography-entry", "Entry C")

    Dim target As Range
    Set target = ActiveDocument.Range(startPos, ActiveDocument.Content.End)
    Dim ok As Boolean
    ok = RefreshBibliographyLinesInRange(target, updated, pref)
    Set fields = TestBibliographyFields(startPos)
    ok = ok And (fields.Count = 4)
    If fields.Count = 4 Then
        ok = ok And (TestFieldId(fields(1)) = "title")
        ok = ok And (TestFieldId(fields(2)) = "A")
        ok = ok And (TestFieldId(fields(3)) = "B")
        ok = ok And (TestFieldId(fields(4)) = "C")
        ok = ok And (fields(2).Result.Text = "LOCAL A")
        ok = ok And (fields(3).Result.Text = "Entry B updated")
        If fields(2).Result.Text <> "LOCAL A" Then m_failure = "unchanged prefix was rebuilt"
    End If

    EndTestArea startPos
    TestBibliographyTailAppend = ok
    Exit Function

ErrHandler:
    m_failure = "append error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestBibliographyTailAppend = False
End Function

Private Function TestBibliographyLocalInsert() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()
    Dim pref As Object
    Set pref = TestBibliographyPreference()

    Dim initial As Collection
    Set initial = New Collection
    initial.Add TestBibliographyLine("title", "bibliography-title", "References")
    initial.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    initial.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    initial.Add TestBibliographyLine("C", "bibliography-entry", "Entry C")
    InsertTestBibliography initial, pref
    Dim fields As Collection
    Set fields = TestBibliographyFields(startPos)
    fields(2).Result.Text = "LOCAL A"

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("title", "bibliography-title", "References")
    updated.Add TestBibliographyLine("X", "bibliography-entry", "Entry X")
    updated.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    updated.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    updated.Add TestBibliographyLine("C", "bibliography-entry", "Entry C")

    Dim target As Range
    Set target = ActiveDocument.Range(startPos, ActiveDocument.Content.End)
    Dim ok As Boolean
    ok = RefreshBibliographyLinesInRange(target, updated, pref)
    Set fields = TestBibliographyFields(startPos)
    ok = ok And (fields.Count = 5)
    If fields.Count = 5 Then
        Dim orderText As String
        orderText = TestFieldId(fields(1)) & "," & TestFieldId(fields(2)) & "," & _
                    TestFieldId(fields(3)) & "," & TestFieldId(fields(4)) & "," & TestFieldId(fields(5))
        ok = ok And (orderText = "title,X,A,B,C")
        ok = ok And (fields(3).Result.Text = "LOCAL A")
        If orderText <> "title,X,A,B,C" Then m_failure = "local insert order=" & orderText
        If fields(3).Result.Text <> "LOCAL A" Then m_failure = "retained sequence was rebuilt"
    End If

    EndTestArea startPos
    TestBibliographyLocalInsert = ok
    Exit Function

ErrHandler:
    m_failure = "local insert error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestBibliographyLocalInsert = False
End Function

' A bibliography line whose code lost its id is broken, not a line: the
' collection deletes it with its paragraph mark and the refresh carries on with
' the lines that are left. Only the code decides - the data id is not consulted.
Private Function TestBibliographyBrokenLineDropped() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()

    Dim pref As Object
    Set pref = TestBibliographyPreference()

    ' Test-only code override: typed code without an id, data with one.
    Dim brokenLine As Object
    Set brokenLine = TestBibliographyLine("broken", "bibliography-entry", "Broken entry")
    brokenLine("testCode") = "BANYAN_BIBLIOGRAPHY"

    Dim initial As Collection
    Set initial = New Collection
    initial.Add TestBibliographyLine("title", "bibliography-title", "References")
    initial.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    initial.Add brokenLine
    initial.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    InsertTestBibliography initial, pref

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("title", "bibliography-title", "References")
    updated.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    updated.Add TestBibliographyLine("B", "bibliography-entry", "Entry B updated")

    Dim target As Range
    Set target = ActiveDocument.Range(startPos, ActiveDocument.Content.End)
    Dim ok As Boolean
    ok = RefreshBibliographyLinesInRange(target, updated, pref)

    Dim fields As Collection
    Set fields = TestBibliographyFields(startPos)
    ok = ok And (fields.Count = 3)
    If fields.Count <> 3 Then m_failure = "field count=" & CStr(fields.Count)
    If fields.Count = 3 Then
        Dim orderText As String
        orderText = TestFieldId(fields(1)) & "," & TestFieldId(fields(2)) & "," & TestFieldId(fields(3))
        ok = ok And (orderText = "title,A,B")
        If orderText <> "title,A,B" Then m_failure = "order=" & orderText
        ok = ok And (fields(3).Result.Text = "Entry B updated")
        If fields(3).Result.Text <> "Entry B updated" Then m_failure = "B result=" & fields(3).Result.Text
        ' The dropped line leaves no empty paragraph behind.
        Dim areaText As String
        areaText = ActiveDocument.Range(startPos, ActiveDocument.Content.End).Text
        If InStr(areaText, vbCr & vbCr) > 0 Then
            m_failure = "blank line left: " & Replace(areaText, vbCr, "|")
            ok = False
        End If
    End If

Finish:
    EndTestArea startPos
    TestBibliographyBrokenLineDropped = ok
    Exit Function

ErrHandler:
    m_failure = "broken line error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestBibliographyBrokenLineDropped = False
End Function

Private Sub InsertTestBibliography(ByVal lines As Collection, ByVal pref As Object)
    Dim cursor As Range
    Set cursor = ActiveDocument.Content.Duplicate
    cursor.Collapse wdCollapseEnd

    Dim i As Long
    For i = 1 To lines.Count
        Dim data As Object
        Dim fld As Field
        Set data = lines(i)
        ' The line code normally carries the id; a test can override it (the
        ' "testCode" key) to write a broken line.
        Dim fieldCode As String
        fieldCode = "BANYAN_BIBLIOGRAPHY " & DictKeyString(data, "id")
        If data.Exists("testCode") Then fieldCode = DictKeyString(data, "testCode")
        Set fld = FieldCreateRawAddinField(cursor, fieldCode)
        FieldWriteData fld, data
        If FieldIsBibliographyTitle(data) Then
            FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyTitleStyle"), wdStyleTypeParagraph, data("content")
        Else
            FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyEntryStyle"), wdStyleTypeParagraph, data("content")
            FieldAddBookmarkToField fld, FieldGetBibliographyBookmarkName(DictKeyString(data, "id"))
        End If
        Set cursor = fld.Result.Duplicate
        cursor.Collapse wdCollapseEnd
        If i < lines.Count Then
            cursor.InsertParagraphAfter
            cursor.Collapse wdCollapseEnd
        End If
    Next i
End Sub

Private Function TestFieldId(ByVal fld As Field) As String
    Dim data As Object
    Set data = FieldReadData(fld)
    If Not data Is Nothing Then TestFieldId = DictKeyString(data, "id")
End Function

Private Function TestBibliographyFields(ByVal startPos As Long) As Collection
    Dim result As Collection
    Set result = New Collection
    Dim fld As Field
    For Each fld In ActiveDocument.Range(startPos, ActiveDocument.Content.End).Fields
        If FieldHasCodeKind(fld, FIELD_KIND_BIBLIOGRAPHY) Then result.Add fld
    Next fld
    Set TestBibliographyFields = result
End Function

' A field without stored data must be left untouched by the refresh.
Private Function TestBibliographyEmptyData() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()

    Dim pref As Object
    Set pref = TestBibliographyPreference()

    Dim cursor As Range
    Set cursor = ActiveDocument.Content.Duplicate
    cursor.Collapse wdCollapseEnd
    Dim fld As Field
    Set fld = FieldCreateRawAddinField(cursor, "BANYAN_BIBLIOGRAPHY empty-data")
    If fld Is Nothing Then GoTo Finish

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("empty-data", "bibliography-entry", "Entry")

    Dim target As Range
    Set target = ActiveDocument.Range(startPos, ActiveDocument.Content.End)
    Dim ok As Boolean
    ok = Not RefreshBibliographyLinesInRange(target, updated, pref)
    ok = ok And (Len(FieldDataText(fld)) = 0)

Finish:
    EndTestArea startPos
    TestBibliographyEmptyData = ok
    Exit Function

ErrHandler:
    m_failure = "empty-data error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestBibliographyEmptyData = False
End Function

' A bibliography line is generated by the style, never edited by hand: a pasted
' line duplicates an id, is dropped by the collection, and the refresh goes on
' with the lines that are left.
Private Function TestBibliographyDuplicateLineDropped() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()
    Dim pref As Object
    Set pref = TestBibliographyPreference()

    Dim initial As Collection
    Set initial = New Collection
    initial.Add TestBibliographyLine("title", "bibliography-title", "References")
    initial.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    initial.Add TestBibliographyLine("A", "bibliography-entry", "Entry A pasted")
    initial.Add TestBibliographyLine("B", "bibliography-entry", "Entry B")
    InsertTestBibliography initial, pref

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("title", "bibliography-title", "References")
    updated.Add TestBibliographyLine("A", "bibliography-entry", "Entry A")
    updated.Add TestBibliographyLine("B", "bibliography-entry", "Entry B updated")

    Dim target As Range
    Set target = ActiveDocument.Range(startPos, ActiveDocument.Content.End)
    Dim ok As Boolean
    ok = RefreshBibliographyLinesInRange(target, updated, pref)

    Dim fields As Collection
    Set fields = TestBibliographyFields(startPos)
    ok = ok And (fields.Count = 3)
    If fields.Count <> 3 Then m_failure = "field count=" & CStr(fields.Count)
    If fields.Count = 3 Then
        Dim orderText As String
        orderText = TestFieldId(fields(1)) & "," & TestFieldId(fields(2)) & "," & TestFieldId(fields(3))
        ok = ok And (orderText = "title,A,B")
        If orderText <> "title,A,B" Then m_failure = "order=" & orderText
        ok = ok And (fields(3).Result.Text = "Entry B updated")
        If fields(3).Result.Text <> "Entry B updated" Then m_failure = "B result=" & fields(3).Result.Text
        ' The dropped line leaves no empty paragraph behind.
        Dim areaText As String
        areaText = ActiveDocument.Range(startPos, ActiveDocument.Content.End).Text
        If InStr(areaText, vbCr & vbCr) > 0 Then
            m_failure = "blank line left: " & Replace(areaText, vbCr, "|")
            ok = False
        End If
    End If

    EndTestArea startPos
    TestBibliographyDuplicateLineDropped = ok
    Exit Function

ErrHandler:
    m_failure = "duplicate line error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestBibliographyDuplicateLineDropped = False
End Function

' A bibliography block can live in the endnote story (document-end endnotes).
' The whole-field range and the diff must stay in that story instead of
' addressing the main-text CP space.
Private Function TestEndnoteStoryBibliography() As Boolean
    On Error GoTo ErrHandler

    Dim pref As Object
    Set pref = TestBibliographyPreference()

    Dim endnote As Object
    Dim anchor As Range
    Set anchor = ActiveDocument.Content.Duplicate
    anchor.Collapse wdCollapseEnd
    Set endnote = ActiveDocument.Endnotes.Add(anchor)
    If endnote Is Nothing Then Exit Function

    Dim storyStart As Range
    Set storyStart = ActiveDocument.StoryRanges(wdEndnotesStory).Duplicate
    storyStart.Collapse wdCollapseEnd
    storyStart.InsertParagraphAfter

    Dim titleField As Field
    Set titleField = FieldCreateRawAddinField(storyStart, "BANYAN_BIBLIOGRAPHY test-endnote-title")
    If titleField Is Nothing Then GoTo Finish
    FieldWriteData titleField, TestBibliographyLine("test-endnote-title", "bibliography-title", "Old title")
    FieldRenderStyledFieldWithStyle titleField, DictKeyString(pref, "bibliographyTitleStyle"), _
                                    wdStyleTypeParagraph, TestRichText("Old title")

    Dim entryRange As Range
    Set entryRange = ActiveDocument.StoryRanges(wdEndnotesStory).Duplicate
    entryRange.Collapse wdCollapseEnd
    Dim entryField As Field
    Set entryField = FieldCreateRawAddinField(entryRange, "BANYAN_BIBLIOGRAPHY test-endnote-entry")
    If entryField Is Nothing Then GoTo Finish
    FieldWriteData entryField, TestBibliographyLine("test-endnote-entry", "bibliography-entry", "Old entry")
    FieldRenderStyledFieldWithStyle entryField, DictKeyString(pref, "bibliographyEntryStyle"), _
                                    wdStyleTypeParagraph, TestRichText("Old entry")

    Dim updated As Collection
    Set updated = New Collection
    updated.Add TestBibliographyLine("test-endnote-title", "bibliography-title", "New title")
    updated.Add TestBibliographyLine("test-endnote-entry", "bibliography-entry", "New entry")

    Dim storyRange As Range
    Set storyRange = ActiveDocument.StoryRanges(wdEndnotesStory).Duplicate
    Dim ok As Boolean
    ok = RefreshBibliographyLinesInRange(storyRange, updated, pref)

    Dim fields As Collection
    Set fields = FieldCollectBibliographyFieldsInRange(ActiveDocument.StoryRanges(wdEndnotesStory))
    ok = ok And (fields.Count = 2)
    If fields.Count = 2 Then
        ok = ok And (fields(1).Result.Text = "New title")
        ok = ok And (fields(2).Result.Text = "New entry")
        If fields(1).Result.Text <> "New title" Or fields(2).Result.Text <> "New entry" Then
            m_failure = "endnote story results=" & fields(1).Result.Text & "|" & fields(2).Result.Text
        End If
    Else
        m_failure = "endnote story field count=" & CStr(fields.Count)
    End If

    ' Structure replacement in the endnote story (different ids): exercises the
    ' story-safe ReplaceBibliography range.
    Dim replaced As Collection
    Set replaced = New Collection
    replaced.Add TestBibliographyLine("test-endnote-title2", "bibliography-title", "Title 2")
    replaced.Add TestBibliographyLine("test-endnote-entry2", "bibliography-entry", "Entry 2")
    ok = ok And RefreshBibliographyLinesInRange(ActiveDocument.StoryRanges(wdEndnotesStory), replaced, pref)

    Set fields = FieldCollectBibliographyFieldsInRange(ActiveDocument.StoryRanges(wdEndnotesStory))
    ok = ok And (fields.Count = 2)
    If fields.Count = 2 Then
        ok = ok And (fields(1).Result.Text = "Title 2")
        ok = ok And (fields(2).Result.Text = "Entry 2")
    End If

    ' Gap insertion in the endnote story: same title id, a new entry id.
    Dim patched As Collection
    Set patched = New Collection
    patched.Add TestBibliographyLine("test-endnote-title2", "bibliography-title", "Title 2")
    patched.Add TestBibliographyLine("test-endnote-entry3", "bibliography-entry", "Entry 3")
    patched.Add TestBibliographyLine("test-endnote-entry2", "bibliography-entry", "Entry 2")
    ok = ok And RefreshBibliographyLinesInRange(ActiveDocument.StoryRanges(wdEndnotesStory), patched, pref)

    Set fields = FieldCollectBibliographyFieldsInRange(ActiveDocument.StoryRanges(wdEndnotesStory))
    ok = ok And (fields.Count = 3)
    If fields.Count = 3 Then
        ok = ok And (fields(2).Result.Text = "Entry 3")
        ok = ok And (fields(3).Result.Text = "Entry 2")
    End If

Finish:
    FieldRemoveNoteSafely endnote
    TestEndnoteStoryBibliography = ok
    Exit Function

ErrHandler:
    m_failure = "endnote story bibliography error " & CStr(Err.Number) & ": " & Err.Description
    FieldRemoveNoteSafely endnote
    TestEndnoteStoryBibliography = False
End Function

Private Function TestRichText(ByVal text As String) As Object
    Dim content As Object
    Set content = New Dictionary
    content("text") = text
    Set content("marks") = New Collection
    Set TestRichText = content
End Function

Private Function TestCitationStyle() As Object
    Dim style As Object
    Set style = New Dictionary
    style("id") = "test-style"
    style("title") = "Test Style"
    style("citationType") = "intext-citation"
    Set TestCitationStyle = style
End Function

' Changing the Word style names must restyle the existing lines locally.
Private Function TestRestyleBibliography() As Boolean
    On Error GoTo ErrHandler
    Dim startPos As Long
    startPos = BeginTestArea()

    Dim pref As Object
    Set pref = TestBibliographyPreference()
    Dim originalTitleStyle As String
    Dim originalEntryStyle As String
    originalTitleStyle = DictKeyString(pref, "bibliographyTitleStyle")
    originalEntryStyle = DictKeyString(pref, "bibliographyEntryStyle")

    Dim lines As Collection
    Set lines = New Collection
    lines.Add TestBibliographyLine("style-a", "bibliography-title", "References")
    lines.Add TestBibliographyLine("style-b", "bibliography-entry", "Entry B")
    InsertTestBibliography lines, pref

    ' Test-only marker: it gives the restyled range a deterministic end.
    ' Production separates chapters with chapter-break fields, never plain text.
    Dim marker As Range
    Set marker = ActiveDocument.Content.Duplicate
    marker.Collapse wdCollapseEnd
    marker.InsertAfter vbCr
    marker.Collapse wdCollapseEnd
    marker.InsertAfter "Next chapter"
    Dim secondStart As Long
    secondStart = marker.Start

    ' A second block lives in the next chapter and must keep its styles.
    Dim otherLines As Collection
    Set otherLines = New Collection
    otherLines.Add TestBibliographyLine("style-c", "bibliography-title", "References")
    otherLines.Add TestBibliographyLine("style-d", "bibliography-entry", "Entry D")
    InsertTestBibliography otherLines, pref

    Dim fields As Collection
    Set fields = TestBibliographyFields(startPos)
    Dim ok As Boolean
    ok = (fields.Count = 4)
    If Not ok Then m_failure = "field count=" & CStr(fields.Count)
    If Not ok Then GoTo Finish

    Dim storedBefore As String
    storedBefore = FieldDataText(fields(1))

    Dim newTitleStyle As String
    Dim newEntryStyle As String
    newTitleStyle = "Banyan Test Bibliography Title 2"
    newEntryStyle = "Banyan Test Bibliography Entry 2"
    EnsureTestStyle newTitleStyle
    EnsureTestStyle newEntryStyle

    Dim newPref As Object
    Set newPref = New Dictionary
    newPref("bibliographyTitleStyle") = newTitleStyle
    newPref("bibliographyEntryStyle") = newEntryStyle

    ok = RestyleBibliography(ActiveDocument.Range(startPos, secondStart), newPref)
    Set fields = TestBibliographyFields(startPos)
    ok = ok And (fields.Count = 4)
    If fields.Count = 4 Then
        ok = ok And (fields(1).Result.Style.NameLocal = newTitleStyle)
        ok = ok And (fields(2).Result.Style.NameLocal = newEntryStyle)
        ok = ok And (fields(3).Result.Style.NameLocal = originalTitleStyle)
        ok = ok And (fields(4).Result.Style.NameLocal = originalEntryStyle)
        ok = ok And (FieldDataText(fields(1)) = storedBefore)
        ok = ok And ActiveDocument.Bookmarks.Exists(FieldGetBibliographyBookmarkName("style-b"))
        If fields(1).Result.Style.NameLocal <> newTitleStyle Then _
            m_failure = "target title style=" & fields(1).Result.Style.NameLocal
        If fields(2).Result.Style.NameLocal <> newEntryStyle Then _
            m_failure = "target entry style=" & fields(2).Result.Style.NameLocal
        If fields(3).Result.Style.NameLocal <> originalTitleStyle Then _
            m_failure = "outside title style=" & fields(3).Result.Style.NameLocal
        If fields(4).Result.Style.NameLocal <> originalEntryStyle Then _
            m_failure = "outside entry style=" & fields(4).Result.Style.NameLocal
    End If

Finish:
    EndTestArea startPos
    TestRestyleBibliography = ok
    Exit Function

ErrHandler:
    m_failure = "restyle error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    EndTestArea startPos
    TestRestyleBibliography = False
End Function

' The settings dialog can change the Word style names (bibliographyTitleStyle /
' bibliographyEntryStyle) without touching the citation style. That is a
' presentation switch, so RefreshForStyleChange must bail out before any work.
Private Function TestNonCitationStyleKeysDoNotRefresh() As Boolean
    On Error GoTo ErrHandler

    Dim before As Object
    Dim after As Object
    Set before = TestCitationStyle()
    Set after = TestCitationStyle()
    after("bibliographyTitleStyle") = "Some Other Title Style"
    after("bibliographyEntryStyle") = "Some Other Entry Style"

    ' Only the citation style (id/title/citationType) decides; a different one
    ' would run the refresh, which tests must not do.
    TestNonCitationStyleKeysDoNotRefresh = Not RefreshForStyleChange(before, after)
    Exit Function

ErrHandler:
    m_failure = "style-change error " & CStr(Err.Number) & " from " & Err.Source & ": " & Err.Description
    TestNonCitationStyleKeysDoNotRefresh = False
End Function

Private Function TestBibliographyLine(ByVal id As String, _
                                      ByVal lineType As String, _
                                      ByVal text As String) As Object
    Dim data As Object
    Set data = New Dictionary
    data("id") = id
    data("type") = lineType
    Set data("content") = FieldCreateRichText(text)
    Set TestBibliographyLine = data
End Function

Private Function TestBibliographyPreference() As Object
    Const TITLE_STYLE As String = "Banyan Test Bibliography Title"
    Const ENTRY_STYLE As String = "Banyan Test Bibliography Entry"
    EnsureTestStyle TITLE_STYLE
    EnsureTestStyle ENTRY_STYLE
    Dim pref As Object
    Set pref = New Dictionary
    pref("bibliographyTitleStyle") = TITLE_STYLE
    pref("bibliographyEntryStyle") = ENTRY_STYLE
    Set TestBibliographyPreference = pref
End Function

Private Sub EnsureTestStyle(ByVal styleName As String)
    On Error Resume Next
    Dim style As Style
    Set style = ActiveDocument.Styles(styleName)
    On Error GoTo 0
    If style Is Nothing Then ActiveDocument.Styles.Add Name:=styleName, Type:=wdStyleTypeParagraph
End Sub

Private Function BeginTestArea() As Long
    Dim cursor As Range
    Set cursor = ActiveDocument.Content.Duplicate
    cursor.Collapse wdCollapseEnd
    cursor.InsertAfter vbCr
    cursor.Collapse wdCollapseEnd
    BeginTestArea = cursor.Start
End Function

Private Sub EndTestArea(ByVal startPos As Long)
    On Error Resume Next
    If startPos > 0 Then ActiveDocument.Range(startPos, ActiveDocument.Content.End).Delete
    On Error GoTo 0
End Sub

Private Function TestResult(ByVal name As String, ByVal passed As Boolean) As String
    If passed Then
        TestResult = "[PASS] " & name
    Else
        TestResult = "[FAIL] " & name & IIf(Len(m_failure) > 0, ": " & m_failure, "")
    End If
End Function
