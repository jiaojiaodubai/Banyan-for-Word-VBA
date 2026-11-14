Option Explicit

' ============================================================================
' Module  : modBibliography
' Purpose : Insert/edit Banyan bibliography blocks, based on WPS bibliography.ts.
'
' Public API:
'   BibliographyAction()  - Ribbon command entry point
'
' Behaviour:
'   - Empty selection/caret: insert a bibliography for the current chapter.
'   - One selected bibliography-entry field: edit that entry via backend.
'   - Existing bibliography fields in the current chapter are replaced on insert.
' ============================================================================

Private Const FIELD_PLACEHOLDER_COLOR As String = "#ff0000"

Private m_i18nReady As Boolean


' --- Ribbon action ---

Public Sub BibliographyAction()
    EnsureBibliographyI10n

    On Error GoTo ErrHandler

    Dim mode As Collection
    Set mode = GetActionMode()
    If mode Is Nothing Then Exit Sub

    Dim actionType As String
    actionType = CStr(mode("type"))

    Dim pref As Object
    Dim inEndnoteStory As Boolean
    inEndnoteStory = (Selection.StoryType = wdEndnotesStory)

    If actionType = "edit" Then
        Dim editField As Field
        Set editField = mode("field")
        If editField.Result.StoryType = wdEndnotesStory Then
            Set pref = PreferenceGetDocument()
        Else
            Set pref = PreferenceEnsure()
        End If
        If pref Is Nothing Then
            MsgBox BText("noStyle", "Please set citation style in Preferences first."), vbExclamation
            Exit Sub
        End If
        FieldBeginBatchUpdate
        ProgressOpen BText("progressReason", "Processing bibliography...")
        EditBibliographyEntry editField, pref
        ProgressClose
        FieldEndBatchUpdate
        Exit Sub
    End If

    ' --- Add mode: story policy ---
    If Selection.StoryType = wdFootnotesStory Then
        MsgBox BText("wrongStory", "A bibliography cannot be inserted inside a footnote."), vbExclamation
        Exit Sub
    End If
    If Selection.StoryType <> wdMainTextStory And Not inEndnoteStory Then
        MsgBox BText("wrongStory", "A bibliography can only be inserted in the main text or, for endnotes, in the endnote area."), vbExclamation
        Exit Sub
    End If

    Dim isEndnote As Boolean
    isEndnote = (FieldNoteKindInDocument() = FIELD_NOTE_KIND_ENDNOTE)

    If inEndnoteStory Then
        If Not isEndnote Then
            MsgBox BText("wrongStory", "A bibliography can only be inserted in the main text or, for endnotes, in the endnote area."), vbExclamation
            Exit Sub
        End If
        ' The endnote story ends after the last note: this is the document-wide
        ' "bibliography after endnotes" model, regardless of endnote location.
        Set pref = PreferenceGetDocument()
        If pref Is Nothing Then
            MsgBox BText("noStyle", "Please set citation style in Preferences first."), vbExclamation
            Exit Sub
        End If
        FieldBeginBatchUpdate
        ProgressOpen BText("progressReason", "Processing bibliography...")
        AddEndnoteGlobalBibliography pref
        ProgressClose
        FieldEndBatchUpdate
        Exit Sub
    End If

    ' --- Add mode: main text ---

    Set pref = PreferenceEnsure()
    If pref Is Nothing Then
        MsgBox BText("noStyle", "Please set citation style in Preferences first."), vbExclamation
        Exit Sub
    End If

    Dim insertRange As Range
    Set insertRange = mode("range")

    Dim updateRange As Range
    Dim contexts As Collection

    If isEndnote Then
        ' Endnotes (section-end or document-end): the same tail/ChapterBreak rule decides which Word
        ' section's endnotes this main-text block covers.
        Dim scope As Collection
        Set scope = FieldNoteBibliographyScope(insertRange)
        If scope Is Nothing Then
            MsgBox BText("scopeUnknown", "Could not resolve the bibliography scope."), vbExclamation
            Exit Sub
        End If
        Dim scopeStatus As String
        scopeStatus = CStr(scope("status"))
        If scopeStatus = "noChapterBreak" Then
            MsgBox BText("scopeNoChapterBreak", _
                         "Insert a Banyan chapter break first: the endnote bibliography scope is delimited by chapter breaks."), vbExclamation
            Exit Sub
        ElseIf scopeStatus = "ambiguousSections" Then
            MsgBox Replace(BText("scopeAmbiguousSections", _
                                 "This chapter range contains several Word sections with endnote citations. Insert a Banyan chapter break at the section boundary and try again."), _
                           "{count}", CStr(scope("sectionCount"))), vbExclamation
            Exit Sub
        ElseIf scopeStatus = "noCitations" Then
            MsgBox BText("noCitationInRange", "No citation was found in the resolved section. Add citations first, or insert a chapter break to choose another section."), vbExclamation
            Exit Sub
        End If

        Set updateRange = scope("chapterRange")
        Set contexts = CollectScopeCitationContexts(scope)
        If contexts.Count = 0 Then
            MsgBox BText("noCitationInRange", "No citation was found in the resolved section. Add citations first, or insert a chapter break to choose another section."), vbExclamation
            Exit Sub
        End If
    Else
        Set updateRange = GetUpdateRange()
        If updateRange Is Nothing Then Exit Sub
        Set contexts = CollectCitationContexts(updateRange)
        If contexts.Count = 0 Then
            MsgBox BText("noCitationInRange", "No citation was found in the current section. Please add citations first."), vbExclamation
            Exit Sub
        End If
    End If

    Dim batchStarted As Boolean
    FieldBeginBatchUpdate
    batchStarted = True
    ProgressOpen BText("progressReason", "Processing bibliography...")
    AddBibliography insertRange, updateRange, contexts, pref
    ProgressClose
    If batchStarted Then FieldEndBatchUpdate
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.BibliographyAction"
    ProgressClose
    If batchStarted Then FieldEndBatchUpdate
    DiagnosticShowError BText("dialogTitle", "Banyan Bibliography"), _
                        Replace(BText("error", "An error occurred while handling bibliography: {message}"), _
                                "{message}", Err.Description), _
                        Err.Number, Err.Source, Err.Description, Erl
End Sub


' --- Action mode ---

Private Function GetActionMode() As Collection
    Dim selectedRange As Range
    Set selectedRange = Selection.Range.Duplicate

    If selectedRange.Fields.Count = 0 Then
        Dim caretField As Field
        Set caretField = FindAddinFieldAtCaret(selectedRange)
        If Not caretField Is Nothing Then
            Dim caretData As Object
            Set caretData = FieldReadData(caretField)
            If FieldIsBibliographyEntry(caretData) Then
                Set GetActionMode = MakeEditMode(caretField)
                Exit Function
            End If

            MsgBox BText("notBanyanBibliographyEntry", "Please select a Banyan created bibliography entry field."), vbExclamation
            Exit Function
        End If

        selectedRange.Collapse wdCollapseEnd
        Set GetActionMode = MakeAddMode(selectedRange)
        Exit Function
    End If

    If selectedRange.Fields.Count > 1 Then
        MsgBox BText("multipleFields", _
                     "Multiple fields detected. Select only one bibliography entry field or place the cursor where you want to insert bibliography."), _
               vbExclamation
        Exit Function
    End If

    Dim fld As Field
    Set fld = selectedRange.Fields(1)
    If fld.Type <> wdFieldAddin Then
        MsgBox BText("notBanyanBibliographyEntry", "Please select a Banyan created bibliography entry field."), vbExclamation
        Exit Function
    End If

    Dim data As Object
    Set data = FieldReadData(fld)
    If Not FieldIsBibliographyEntry(data) Then
        MsgBox BText("notBanyanBibliographyEntry", "Please select a Banyan created bibliography entry field."), vbExclamation
        Exit Function
    End If

    Set GetActionMode = MakeEditMode(fld)
End Function

Private Function FindAddinFieldAtCaret(ByVal selectedRange As Range) As Field
    On Error GoTo ErrHandler

    Dim caret As Long
    caret = selectedRange.End

    Dim paragraph As Range
    Set paragraph = selectedRange.Paragraphs(selectedRange.Paragraphs.Count).Range.Duplicate

    Dim fld As Field
    Dim data As Object
    For Each fld In paragraph.Fields
        If fld.Type = wdFieldAddin Then
            If RangeContainsPosition(fld.Result, caret) Then
                Set FindAddinFieldAtCaret = fld
                Exit Function
            End If
        End If
    Next fld
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.FindAddinFieldAtCaret"
    Set FindAddinFieldAtCaret = Nothing
End Function

Private Function MakeAddMode(ByVal targetRange As Range) As Collection
    Dim result As Collection
    Set result = New Collection
    result.Add "add", "type"
    result.Add targetRange, "range"
    Set MakeAddMode = result
End Function

Private Function MakeEditMode(ByVal fld As Field) As Collection
    Dim result As Collection
    Set result = New Collection
    result.Add "edit", "type"
    result.Add fld, "field"
    Set MakeEditMode = result
End Function

Private Function RangeContainsPosition(ByVal targetRange As Range, ByVal position As Long) As Boolean
    RangeContainsPosition = (targetRange.Start <= position And targetRange.End >= position)
End Function


' --- Add bibliography ---

Private Sub AddBibliography(ByVal insertRange As Range, _
                            ByVal updateRange As Range, _
                            ByVal contexts As Collection, _
                            ByVal pref As Object)
    On Error GoTo ErrHandler

    Dim pendingField As Field
    Set pendingField = CreatePendingBibliographyField(insertRange, pref)
    If pendingField Is Nothing Then Exit Sub

    Dim response As Object
    Set response = RequestRefresh(pref("style"), contexts, DictKeyBool(pref, "syncItems"))
    If response Is Nothing Then
        FieldRemoveFieldSafely pendingField
        MsgBox BText("refreshFailed", "Failed to fetch bibliography data."), vbExclamation
        Exit Sub
    End If

    Dim lines As Collection
    Set lines = ExtractBibliographyLines(response)
    If lines.Count = 0 Then
        FieldRemoveFieldSafely pendingField
        MsgBox BText("invalidBibliographyLine", "Invalid bibliography data returned by server."), vbExclamation
        Exit Sub
    End If

    DeleteExistingBibliography updateRange
    ' A main-text block switches the document to the section-scoped model: any
    ' note-story bibliography (including the endnote-area global block) is no
    ' longer the active block.
    FieldDeleteBibliographyFieldsInNoteStories
    InsertBibliography insertRange, lines, pref
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.AddBibliography"
    On Error Resume Next
    FieldRemoveFieldSafely pendingField
    On Error GoTo 0
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Private Function CreatePendingBibliographyField(ByVal targetRange As Range, ByVal pref As Object) As Field
    On Error GoTo ErrHandler

    Dim data As Object
    Set data = PendingBibliographyLine()

    Dim cursor As Range
    Set cursor = targetRange.Duplicate
    cursor.Collapse wdCollapseEnd

    Dim fld As Field
    Set fld = FieldCreateRawAddinField(cursor, FieldBibliographyCode(DictKeyString(data, "id")))
    If fld Is Nothing Then Exit Function

    FieldWriteData fld, data
    FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyTitleStyle"), wdStyleTypeParagraph, data("content")
    Set CreatePendingBibliographyField = fld
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.CreatePendingBibliographyField"
    Set CreatePendingBibliographyField = Nothing
End Function

Private Function PendingBibliographyLine() As Object
    Dim data As Object
    Set data = New Dictionary
    data("id") = FieldCreateId()
    data("type") = "bibliography-title"
    Set data("content") = FieldCreateRichText("{ BIBLIOGRAPHY }", FIELD_PLACEHOLDER_COLOR)

    Set PendingBibliographyLine = data
End Function

Private Sub DeleteExistingBibliography(ByVal targetRange As Range)
    On Error GoTo ErrHandler
    FieldDeleteBibliographyFieldsInRange targetRange
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.DeleteExistingBibliography"
End Sub

' Re-apply the current bibliography Word styles to the lines in targetRange.
' Local presentation pass: data, content and bookmarks stay untouched.
Public Function RestyleBibliography(ByVal targetRange As Range, ByVal pref As Object) As Boolean
    On Error GoTo ErrHandler
    If targetRange Is Nothing Or pref Is Nothing Then Exit Function

    Dim titleStyle As String
    Dim entryStyle As String
    titleStyle = DictKeyString(pref, "bibliographyTitleStyle")
    entryStyle = DictKeyString(pref, "bibliographyEntryStyle")

    Dim fld As Field
    Dim data As Object
    For Each fld In targetRange.Fields
        If FieldHasCodeKind(fld, FIELD_KIND_BIBLIOGRAPHY) Then
            Set data = FieldReadData(fld)
            If Not data Is Nothing Then
                If FieldIsBibliographyTitle(data) Then
                    FieldApplyStyleToField fld, titleStyle, wdStyleTypeParagraph
                ElseIf FieldIsBibliographyEntry(data) Then
                    FieldApplyStyleToField fld, entryStyle, wdStyleTypeParagraph
                End If
            End If
        End If
    Next fld

    RestyleBibliography = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.RestyleBibliography"
    RestyleBibliography = False
End Function

Private Sub InsertBibliography(ByVal targetRange As Range, ByVal lines As Collection, ByVal pref As Object)
    On Error GoTo ErrHandler

    Dim cursor As Range
    Set cursor = targetRange.Duplicate
    cursor.Collapse wdCollapseEnd

    Dim i As Long
    Dim line As Object
    Dim fld As Field
    Dim fieldCode As String

    For i = 1 To lines.Count
        Set line = lines(i)

        fieldCode = FieldBibliographyCode(DictKeyString(line, "id"))

        Set fld = FieldCreateRawAddinField(cursor, fieldCode)
        If fld Is Nothing Then Exit Sub

        FieldWriteData fld, line
        If FieldIsBibliographyTitle(line) Then
            FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyTitleStyle"), wdStyleTypeParagraph, line("content")
        ElseIf FieldIsBibliographyEntry(line) Then
            FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyEntryStyle"), wdStyleTypeParagraph, line("content")
            FieldAddBookmarkToField fld, FieldGetBibliographyBookmarkName(DictKeyString(line, "id"))
        End If

        Dim resultEnd As Range
        Set resultEnd = fld.Result.Duplicate
        resultEnd.Collapse wdCollapseEnd
        If i < lines.Count Then
            resultEnd.InsertParagraphAfter
            resultEnd.Collapse wdCollapseEnd
        End If
        cursor.SetRange resultEnd.Start, resultEnd.End
    Next i
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.InsertBibliography"
End Sub

Private Function ExtractBibliographyLines(ByVal response As Object) As Collection
    Dim result As Collection
    Set result = New Collection

    If Not DictHasKey(response, "bibliography") Then
        Set ExtractBibliographyLines = result
        Exit Function
    End If
    If Not DictIsCollection(response("bibliography")) Then
        Set ExtractBibliographyLines = result
        Exit Function
    End If

    Dim line As Variant
    For Each line In response("bibliography")
        If FieldIsBibliographyTitle(line) Or FieldIsBibliographyEntry(line) Then
            result.Add line
        End If
    Next line

    Set ExtractBibliographyLines = result
End Function


' --- Edit bibliography entry ---

Private Sub EditBibliographyEntry(ByVal fld As Field, ByVal pref As Object)
    Dim currentLine As Object
    Set currentLine = FieldReadData(fld)
    If Not FieldIsBibliographyEntry(currentLine) Then
        MsgBox BText("notBanyanBibliographyEntry", "Please select a Banyan created bibliography entry field."), vbExclamation
        Exit Sub
    End If

    Dim response As Object
    Set response = RequestBibliography(pref("style"), currentLine, pref)
    If response Is Nothing Then
        MsgBox BText("bibliographyFailed", "Failed to edit bibliography entry."), vbExclamation
        Exit Sub
    End If

    If Not DictHasKey(response, "line") Then
        MsgBox BText("invalidBibliographyLine", "Invalid bibliography data returned by server."), vbExclamation
        Exit Sub
    End If
    If Not FieldIsBibliographyEntry(response("line")) Then
        MsgBox BText("invalidBibliographyLine", "Invalid bibliography data returned by server."), vbExclamation
        Exit Sub
    End If

    Dim updatedLine As Object
    Set updatedLine = response("line")
    Dim contentChanged As Boolean
    contentChanged = Not FieldContentEquals(currentLine, updatedLine)

    FieldWriteData fld, updatedLine
    If contentChanged Then
        FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyEntryStyle"), wdStyleTypeParagraph, DictKeyObject(updatedLine, "content")
    End If
    FieldAddBookmarkToField fld, FieldGetBibliographyBookmarkName(DictKeyString(updatedLine, "id"))

    SaveReturnedExtraSource pref, response
End Sub

Private Sub SaveReturnedExtraSource(ByVal pref As Object, ByVal response As Object)
    On Error GoTo ErrHandler
    If Not DictHasKey(response, "extraSource") Then Exit Sub

    If DictKeyIsNull(response, "extraSource") Then
        pref("extraSource") = Null
    ElseIf DictKeyIsEmpty(response, "extraSource") Then
        pref("extraSource") = Null
    ElseIf DictKeyIsObject(response, "extraSource") Then
        If FieldIsCitationSource(DictKeyObject(response, "extraSource")) Then
            Set pref("extraSource") = DictKeyObject(response, "extraSource")
        Else
            pref("extraSource") = Null
        End If
    Else
        pref("extraSource") = Null
    End If

    PreferenceSave pref
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.SaveReturnedExtraSource"
End Sub


' --- Citation contexts ---

Private Function CollectCitationContexts(ByVal targetRange As Range) As Collection
    Dim byId As Object
    Set byId = New Dictionary

    AddIntextContexts targetRange, byId
    AddNoteContexts targetRange, byId

    Set CollectCitationContexts = ContextsFromById(byId)
End Function

' Strict ChapterBreak scope: in-text citations from the bounded chapter range
' and note citations from the single resolved Word section.
Private Function CollectScopeCitationContexts(ByVal scope As Collection) As Collection
    Dim byId As Object
    Set byId = New Dictionary

    Dim chapterRange As Range
    Set chapterRange = scope("chapterRange")
    AddIntextContexts chapterRange, byId

    Dim pairs As Collection
    Set pairs = scope("notePairs")
    AddNotePairsToContexts pairs, byId

    Set CollectScopeCitationContexts = ContextsFromById(byId)
End Function

Private Function CollectAllNoteCitationContexts() As Collection
    Dim byId As Object
    Set byId = New Dictionary
    AddNotePairsToContexts FieldCollectAllNoteCitations(), byId
    Set CollectAllNoteCitationContexts = ContextsFromById(byId)
End Function

Private Function ContextsFromById(ByVal byId As Object) As Collection
    Dim result As Collection
    Set result = New Collection

    Dim key As Variant
    For Each key In byId.Keys
        result.Add byId(key)
    Next key

    Set ContextsFromById = result
End Function

Private Sub AddIntextContexts(ByVal targetRange As Range, ByVal byId As Object)
    On Error GoTo ErrHandler

    Dim fd As Variant
    For Each fd In FieldCollectIntextCitationFieldsInRange(targetRange)
        Dim data As Object
        Set data = FieldReadData(fd("field"))
        If Not data Is Nothing Then
            Dim context As Object
            Set context = FieldCitationContext(fd("field"), data, CStr(fd("id")), "")
            AddContextById byId, context
        End If
    Next fd
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.AddIntextContexts"
End Sub

Private Sub AddNoteContexts(ByVal targetRange As Range, ByVal byId As Object)
    AddNotePairsToContexts FieldCollectNoteCitationsInRange(targetRange), byId
End Sub

Private Sub AddNotePairsToContexts(ByVal pairs As Collection, ByVal byId As Object)
    On Error GoTo ErrHandler

    Dim fd As Variant
    For Each fd In pairs
        Dim data As Object
        Set data = FieldReadData(fd("field"))
        If Not data Is Nothing Then
            Dim context As Object
            Set context = FieldCitationContext(fd("field"), data, CStr(fd("id")), CStr(fd("kind")))
            AddContextById byId, context
        End If
    Next fd
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.AddNotePairsToContexts"
End Sub

Private Sub AddContextById(ByVal byId As Object, ByVal context As Object)
    If context Is Nothing Then Exit Sub
    If Not DictHasKey(context, "id") Then Exit Sub

    Dim contextId As String
    contextId = DictKeyString(context, "id")
    If Len(contextId) = 0 Then Exit Sub

    If byId.Exists(contextId) Then byId.Remove contextId
    byId.Add contextId, context
End Sub


' --- Endnote-area global bibliography ---------------------------------------

' Insert the document-wide bibliography after the last endnote. Word treats the
' inserted paragraphs as part of the last note; this is the only native way to
' show a bibliography after the endnote pool.
Private Sub AddEndnoteGlobalBibliography(ByVal pref As Object)
    On Error GoTo ErrHandler

    Dim contexts As Collection
    Set contexts = CollectAllNoteCitationContexts()
    If contexts.Count = 0 Then
        MsgBox BText("noCitationInRange", "No note citation was found in the document. Please add citations first."), vbExclamation
        Exit Sub
    End If

    Dim response As Object
    Set response = RequestRefresh(pref("style"), contexts, DictKeyBool(pref, "syncItems"))
    If response Is Nothing Then
        MsgBox BText("refreshFailed", "Failed to fetch bibliography data."), vbExclamation
        Exit Sub
    End If

    Dim lines As Collection
    Set lines = ExtractBibliographyLines(response)
    If lines.Count = 0 Then
        MsgBox BText("invalidBibliographyLine", "Invalid bibliography data returned by server."), vbExclamation
        Exit Sub
    End If

    ' Validate the insertion target BEFORE deleting anything: a missing endnote
    ' story must not leave the document without its bibliography.
    Dim cursor As Range
    Set cursor = FieldEndnoteStoryEndRange()
    If cursor Is Nothing Then
        MsgBox BText("endnoteStoryMissing", "The document has no endnote area to insert the bibliography into."), vbExclamation
        Exit Sub
    End If

    ' Switch to the global model: no main-text block and no note-story block.
    FieldDeleteBibliographyFieldsInRange ActiveDocument.Content
    FieldDeleteBibliographyFieldsInNoteStories

    ' Re-read the end of the story after deletion (the old block may have been
    ' the last paragraphs), then start the new block on a fresh paragraph.
    Set cursor = FieldEndnoteStoryEndRange()
    If cursor Is Nothing Then Exit Sub
    cursor.InsertParagraphAfter
    cursor.Collapse wdCollapseEnd
    InsertBibliography cursor, lines, pref
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.AddEndnoteGlobalBibliography"
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub


' --- HTTP ---

Private Function RequestRefresh(ByVal style As Object, _
                                ByVal contexts As Collection, _
                                ByVal syncItems As Boolean) As Object
    On Error GoTo ErrHandler

    Dim body As Object
    Set body = New Dictionary
    body("documentId") = GetDocumentId()
    Set body("style") = FieldAsStyleIdentifier(style)
    Set body("contexts") = contexts
    body("syncItems") = syncItems

    Dim respText As String
    respText = HttpPost(HttpBuildUrl("refresh"), JsonStringify(body))
    If Len(respText) = 0 Then Exit Function

    Dim envelope As Object
    Set envelope = JsonParse(respText)
    If envelope Is Nothing Then Exit Function
    If Not EnvelopeOk(envelope) Then
        ShowHttpEnvelopeError envelope
        Exit Function
    End If

    If Not DictHasKey(envelope, "data") Then Exit Function
    If Not DictIsDictionary(envelope("data")) Then Exit Function

    Dim data As Object
    Set data = envelope("data")
    If Not DictHasKey(data, "bibliography") Then Exit Function
    If Not DictIsCollection(data("bibliography")) Then Exit Function

    Set RequestRefresh = data
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.RequestRefresh"
    Set RequestRefresh = Nothing
End Function

Private Function RequestBibliography(ByVal style As Object, _
                                     ByVal line As Object, _
                                     ByVal pref As Object) As Object
    On Error GoTo ErrHandler

    Dim body As Object
    Set body = New Dictionary
    body("documentId") = GetDocumentId()
    Set body("style") = FieldAsStyleIdentifier(style)
    Set body("line") = line
    CopyOptionalExtraSource body, pref

    Dim respText As String
    respText = HttpPost(HttpBuildUrl("bibliography"), JsonStringify(body))
    If Len(respText) = 0 Then Exit Function

    Dim envelope As Object
    Set envelope = JsonParse(respText)
    If envelope Is Nothing Then Exit Function
    If Not EnvelopeOk(envelope) Then
        ShowHttpEnvelopeError envelope
        Exit Function
    End If

    If Not DictKeyIsDict(envelope, "data") Then Exit Function

    Set RequestBibliography = DictKeyObject(envelope, "data")
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.RequestBibliography"
    Set RequestBibliography = Nothing
End Function

Private Sub CopyOptionalExtraSource(ByVal body As Object, ByVal pref As Object)
    On Error GoTo ErrHandler

    If Not DictKeyIsObject(pref, "extraSource") Then Exit Sub
    If Not FieldIsCitationSource(DictKeyObject(pref, "extraSource")) Then Exit Sub

    Set body("extraSource") = DictKeyObject(pref, "extraSource")
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.CopyOptionalExtraSource"
End Sub

Private Function EnvelopeOk(ByVal envelope As Object) As Boolean
    On Error GoTo ErrHandler
    If Not envelope.Exists("ok") Then Exit Function
    EnvelopeOk = DictKeyBool(envelope, "ok")
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.EnvelopeOk"
    EnvelopeOk = False
End Function

Private Sub ShowHttpEnvelopeError(ByVal envelope As Object)
    On Error GoTo ErrHandler
    If envelope.Exists("error") Then
        Dim errObj As Object
        Set errObj = envelope("error")
        If Not errObj Is Nothing Then
            If errObj.Exists("code") Then
                If DictKeyString(errObj, "code") = "cancelled" Then Exit Sub
            End If
            MsgBox "HTTP error: [" & DictKeyString(errObj, "code") & "] " & DictKeyString(errObj, "message"), vbExclamation
        End If
    End If
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modBibliography.ShowHttpEnvelopeError"
End Sub


' --- Local i18n ---

Private Sub EnsureBibliographyI10n()
    If m_i18nReady Then Exit Sub

    I10nRegisterTable msoLanguageIDSimplifiedChinese, "bibliography", _
        "dialogTitle", "Banyan 参考文献表", _
        "wrongStory", "参考文献表只能插入正文，或（尾注文档）尾注区域中。", _
        "insertInEndnoteArea", "本文档的尾注位于文档末尾。请把光标放在最后一个尾注之后（尾注区域），再插入参考文献表。", _
        "scopeUnknown", "无法解析参考文献表的收集范围。", _
        "scopeNoChapterBreak", "请先插入 Banyan 章节分隔符：小节末尾尾注的参考文献范围由章节分隔符界定。", _
        "scopeAmbiguousSections", "当前章节范围内有 {count} 个 Word 小节包含尾注引注。请在小节边界插入 Banyan 章节分隔符后再插入。", _
        "endnoteStoryMissing", "文档没有尾注区域，无法在尾注之后插入参考文献表。", _
        "multipleFields", "检测到多个域，请只选择一个书目条目域或将光标放在要插入书目的位置。", _
        "notBanyanBibliographyEntry", "请选择 Banyan 创建的书目条目域。", _
        "noStyle", "请先在设置中选择引用样式。", _
        "noCitationInRange", "当前章节没有检测到引注，请先添加引注。", _
        "refreshFailed", "获取参考文献表数据失败。", _
        "bibliographyFailed", "编辑参考文献条目失败。", _
        "invalidBibliographyLine", "服务器返回的书目数据无效。", _
        "error", "操作参考文献表时发生错误：{message}", _
        "progressReason", "正在处理参考文献表..."

    I10nRegisterTable msoLanguageIDEnglishUS, "bibliography", _
        "dialogTitle", "Banyan Bibliography", _
        "wrongStory", "A bibliography can only be inserted in the main text or, for endnotes, in the endnote area.", _
        "insertInEndnoteArea", "This document's endnotes are at the end of the document. Place the cursor after the last endnote (in the endnote area) and insert the bibliography there.", _
        "scopeUnknown", "Could not resolve the bibliography scope.", _
        "scopeNoChapterBreak", "Insert a Banyan chapter break first: the endnote bibliography scope is delimited by chapter breaks.", _
        "scopeAmbiguousSections", "This chapter range contains {count} Word sections with endnote citations. Insert a Banyan chapter break at the section boundary and try again.", _
        "endnoteStoryMissing", "The document has no endnote area to insert the bibliography into.", _
        "multipleFields", "Multiple fields detected. Select only one bibliography entry field or place the cursor where you want to insert bibliography.", _
        "notBanyanBibliographyEntry", "Please select a Banyan created bibliography entry field.", _
        "noStyle", "Please set citation style in Preferences first.", _
        "noCitationInRange", "No citation was found in the current section. Please add citations first.", _
        "refreshFailed", "Failed to fetch bibliography data.", _
        "bibliographyFailed", "Failed to edit bibliography entry.", _
        "invalidBibliographyLine", "Invalid bibliography data returned by server.", _
        "error", "An error occurred while handling bibliography: {message}", _
        "progressReason", "Processing bibliography..."

    m_i18nReady = True
End Sub

Private Function BText(ByVal key As String, ByVal fallback As String) As String
    EnsureBibliographyI10n
    BText = T("bibliography." & key, fallback)
End Function


' --- Small helpers ---

