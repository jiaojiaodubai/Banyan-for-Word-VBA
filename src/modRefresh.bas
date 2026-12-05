Option Explicit

' ============================================================================
' Module  : modRefresh
' Purpose : Refresh Banyan citation and bibliography ADDIN fields.
'
'           Mirrors WPS moulds/refresh.ts:
'             - collect current chapter citation contexts
'             - POST /banyan/refresh
'             - write returned field JSON to Field.Data
'             - render returned RichText content into Field.Result
'             - refresh an existing bibliography block when present
' ============================================================================

Private m_i18nReady As Boolean

' Aggregated state for one refresh action. HTTP failures are not raised as VBA
' errors, so the top-level entry point collects them here and shows one dialog.
Private m_refreshErrorCode As String
Private m_refreshErrorMessage As String
Private m_refreshErrorDetail As String
Private m_refreshErrorCount As Long
Private m_refreshCancelled As Boolean
Private m_refreshWarnings As Collection
Private m_refreshWarningKeys As Object
Private m_refreshWarningsCount As Long


' --- Ribbon action ---

' --- RefreshAction - User-facing refresh with one aggregated error dialog. ---
Public Sub RefreshAction()
    EnsureRefreshI10n

    Dim result As Object
    Set result = RefreshCore(False)

    If RefreshShouldShowFailureDialog(result) Then
        RefreshShowFailureDialog result
    ElseIf DictKeyBool(result, "ok") Then
        Dim warningCount As Long
        warningCount = DictKeyLong(result, "warningCount", 0)
        If warningCount > 0 Then
            Application.StatusBar = CStr(warningCount) & RText("msgWarningsStatusSuffix", " inaccessible item(s); use Document Items to review")
        End If
    End If
End Sub


' --- RefreshSilent - Dialog-free refresh for automation and tests. ---
' Returns a Dictionary:
'   ok, cancelled, errorCode, message, detail, failedRequests,
'   warnings (JSON text), warningCount
'
' When targetRange is given, only that range is refreshed (the pre-M1
' AutomationRefresh semantics). Without it, the refreshAll preference decides
' between the chapter loop and the current selection's chapter.
Public Function RefreshSilent(Optional ByVal syncItemsOverride As Variant, _
                              Optional ByVal targetRange As Range) As Object
    If targetRange Is Nothing Then
        If IsMissing(syncItemsOverride) Then
            Set RefreshSilent = RefreshCore(True)
        Else
            Set RefreshSilent = RefreshCore(True, syncItemsOverride)
        End If
    Else
        If IsMissing(syncItemsOverride) Then
            Set RefreshSilent = RefreshCore(True, , targetRange)
        Else
            Set RefreshSilent = RefreshCore(True, syncItemsOverride, targetRange)
        End If
    End If
End Function


' --- RefreshCore - Shared refresh body (no dialog is shown here). ---
Private Function RefreshCore(ByVal silent As Boolean, _
                             Optional ByVal syncItemsOverride As Variant, _
                             Optional ByVal targetRange As Range) As Object
    EnsureRefreshI10n
    RefreshResetState

    Dim result As Object
    Dim originalRange As Range
    On Error Resume Next
    Set originalRange = Selection.Range.Duplicate
    On Error GoTo ErrHandler

    Dim batchStarted As Boolean
    FieldBeginBatchUpdate
    batchStarted = True

    If Not silent Then
        ProgressOpen RText("progressReason", "Refreshing Banyan fields...")
    End If

    Dim globalEndnoteMode As Boolean
    globalEndnoteMode = FieldIsEndnoteGlobalMode()

    Dim pref As Object
    If globalEndnoteMode Then
        Set pref = PreferenceGetDocument()
    Else
        Set pref = PreferenceEnsure()
    End If
    If pref Is Nothing Then
        RefreshRecordError "no-style", RText("msgNoStyle", "This document has no citation style selected."), ""
        GoTo CleanUp
    End If

    Dim syncItems As Boolean
    If IsMissing(syncItemsOverride) Then
        syncItems = DictKeyBool(pref, "syncItems")
    Else
        syncItems = CBool(syncItemsOverride)
    End If

    If Not targetRange Is Nothing Then
        ' Single explicit range (automation/perf path): no chapter loop.
        RefreshInRange targetRange, syncItems
    ElseIf globalEndnoteMode Or DictKeyBool(pref, "refreshAll") Then
        RefreshAll syncItems
    Else
        Dim selectionRange As Range
        Set selectionRange = GetUpdateRangeForSelection()
        If Not selectionRange Is Nothing Then
            RefreshInRange selectionRange, syncItems
        End If
    End If

CleanUp:
    If Not silent Then
        ProgressClose
    End If
    RestoreRefreshSelection originalRange
    If batchStarted Then FieldEndBatchUpdate

    Set result = RefreshMakeResult()
    Set RefreshCore = result
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshCore"
    RefreshRecordError "vba", Err.Description, DiagnosticErrorText(Err.Number, Err.Source, Err.Description, Erl)
    Resume CleanUp
End Function


' --- Refresh state recording -------------------------------------------------

Private Function RefreshMakeResult() As Object
    Dim result As Object
    Set result = New Dictionary
    result("ok") = (m_refreshErrorCount = 0 And Not m_refreshCancelled)
    result("cancelled") = m_refreshCancelled
    result("errorCode") = m_refreshErrorCode
    result("message") = m_refreshErrorMessage
    result("detail") = m_refreshErrorDetail
    result("failedRequests") = m_refreshErrorCount
    result("warnings") = RefreshWarningsJson()
    result("warningCount") = m_refreshWarningsCount
    Set RefreshMakeResult = result
End Function


Private Sub RefreshResetState()
    m_refreshErrorCode = ""
    m_refreshErrorMessage = ""
    m_refreshErrorDetail = ""
    m_refreshErrorCount = 0
    m_refreshCancelled = False
    Set m_refreshWarnings = New Collection
    Set m_refreshWarningKeys = New Dictionary
    m_refreshWarningsCount = 0
End Sub

Private Sub RefreshRecordError(ByVal code As String, ByVal message As String, ByVal detail As String)
    m_refreshErrorCount = m_refreshErrorCount + 1
    If Len(m_refreshErrorCode) = 0 Then
        m_refreshErrorCode = code
        m_refreshErrorMessage = message
        m_refreshErrorDetail = detail
    End If
    Debug.Print "[Banyan][Refresh] error " & CStr(m_refreshErrorCount) & ": [" & code & "] " & message
End Sub

Private Sub RefreshRecordCancelled()
    m_refreshCancelled = True
    Debug.Print "[Banyan][Refresh] cancelled by user"
End Sub

Private Sub RefreshRecordWarnings(ByVal warnings As Object)
    If warnings Is Nothing Then Exit Sub
    If m_refreshWarnings Is Nothing Then Set m_refreshWarnings = New Collection
    If m_refreshWarningKeys Is Nothing Then Set m_refreshWarningKeys = New Dictionary

    ' One refresh action can span several chapters, each with its own /refresh
    ' response; merge warnings across requests instead of keeping the last one.
    ' De-duplicate by reason + URI (or context when there is no URI) so the
    ' document-items UI sees one entry per affected item.
    Dim warning As Variant
    Dim warningObject As Object
    Dim warningKey As String
    For Each warning In warnings
        If IsObject(warning) Then
            Set warningObject = warning
            warningKey = DictKeyString(warningObject, "code") & "|" & _
                         DictKeyString(warningObject, "reason")
            If Len(DictKeyString(warningObject, "uri")) > 0 Then
                warningKey = warningKey & "|" & DictKeyString(warningObject, "uri")
            Else
                warningKey = warningKey & "|ctx:" & DictKeyString(warningObject, "contextId")
            End If
            If Not m_refreshWarningKeys.Exists(warningKey) Then
                m_refreshWarningKeys.Add warningKey, True
                m_refreshWarnings.Add warningObject
            End If
        End If
    Next warning

    m_refreshWarningsCount = m_refreshWarnings.Count
    If m_refreshWarningsCount > 0 Then
        Debug.Print "[Banyan][Refresh] warnings=" & CStr(m_refreshWarningsCount) & _
                    " " & Left$(RefreshWarningsJson(), 500)
    End If
End Sub

Private Function RefreshWarningsJson() As String
    If m_refreshWarnings Is Nothing Then Exit Function
    If m_refreshWarnings.Count = 0 Then Exit Function
    RefreshWarningsJson = JsonStringify(m_refreshWarnings)
End Function

' --- Error presentation ------------------------------------------------------

Public Function RefreshShouldShowFailureDialog(ByVal result As Object) As Boolean
    RefreshShouldShowFailureDialog = RefreshShouldShowFailureDialogFor(result, modTest.IsDevMode())
End Function

' Pure decision table: extracted so tests can exercise the ok/cancelled/dev
' combinations without depending on the ambient DEV_MODE constant.
Public Function RefreshShouldShowFailureDialogFor(ByVal result As Object, _
                                                  ByVal devMode As Boolean) As Boolean
    If result Is Nothing Then Exit Function
    If DictKeyBool(result, "ok") Then Exit Function
    If DictKeyBool(result, "cancelled") Then Exit Function
    If devMode Then Exit Function
    RefreshShouldShowFailureDialogFor = True
End Function

Private Sub RefreshShowFailureDialog(ByVal result As Object)
    Dim code As String
    Dim message As String
    Dim detailText As String
    code = DictKeyString(result, "errorCode")
    message = DictKeyString(result, "message")
    detailText = DictKeyString(result, "detail")

    If Len(message) = 0 Then
        message = RText("msgGeneric", "The refresh did not complete.")
    End If
    Dim suggestion As String
    suggestion = RefreshSuggestion(code, message)
    If Len(suggestion) > 0 Then
        If StrComp(suggestion, message, vbBinaryCompare) <> 0 Then
            message = message & vbCrLf & suggestion
        End If
    End If

    DiagnosticShowMessage RText("dialogTitle", "Banyan Refresh") & " (" & code & ")", _
                           message, detailText, vbExclamation
End Sub

Private Function RefreshSuggestion(ByVal code As String, ByVal message As String) As String
    Select Case LCase$(code)
        Case "timeout"
            RefreshSuggestion = RText("msgTimeout", "The refresh is taking longer than the client budget. The generation may still be running in Zotero; wait a moment and retry.")
        Case "network", "connect", "transport"
            RefreshSuggestion = RText("msgNetwork", "Cannot reach Zotero. Make sure Zotero is running, then retry.")
        Case "http_409"
            RefreshSuggestion = RText("msgBusy", "Another refresh is still running. Wait a moment and retry.")
        Case "http_429"
            RefreshSuggestion = RText("msgRateLimit", "Too many requests. Wait a moment and retry.")
        Case "style_not_found"
            RefreshSuggestion = RText("msgStyle", "The style failed to generate. Check the style script or reinstall the built-in style.")
        Case "invalid_params"
            RefreshSuggestion = RText("msgInvalidParams", "The request was rejected. Check the document/style state, then retry.")
        Case "internal_error"
            RefreshSuggestion = RText("msgInternal", "Zotero reported an internal error. Check the Zotero debug log, then retry.")
        Case "no-style"
            RefreshSuggestion = RText("msgNoStyle", "This document has no citation style selected.")
        Case Else
            RefreshSuggestion = RText("msgGenericSuggestion", "The refresh did not complete. Retry; if it happens again, check the Zotero debug log.")
    End Select
End Function


' --- Request failure helpers -------------------------------------------------

Private Function RefreshTransportCode() As String
    Select Case HttpGetLastErrorKind()
        Case "timeout"
            RefreshTransportCode = "timeout"
        Case "connect"
            RefreshTransportCode = "connect"
        Case "http"
            RefreshTransportCode = "http"
        Case Else
            RefreshTransportCode = "network"
    End Select
End Function

Private Function RefreshLocalizedFailureMessage(ByVal code As String) As String
    Select Case LCase$(code)
        Case "timeout"
            RefreshLocalizedFailureMessage = RText("msgTimeout", "The refresh is taking longer than the client budget. The generation may still be running in Zotero; wait a moment and retry.")
        Case "network", "connect", "transport"
            RefreshLocalizedFailureMessage = RText("msgNetwork", "Cannot reach Zotero. Make sure Zotero is running, then retry.")
        Case "http_409"
            RefreshLocalizedFailureMessage = RText("msgBusy", "Another refresh is still running. Wait a moment and retry.")
        Case "style_not_found"
            RefreshLocalizedFailureMessage = RText("msgStyle", "The style failed to generate. Check the style script or reinstall the built-in style.")
        Case "invalid_params"
            RefreshLocalizedFailureMessage = RText("msgInvalidParams", "The request was rejected. Check the document/style state, then retry.")
        Case "internal_error"
            RefreshLocalizedFailureMessage = RText("msgInternal", "Zotero reported an internal error. Check the Zotero debug log, then retry.")
        Case "no-style"
            RefreshLocalizedFailureMessage = RText("msgNoStyle", "This document has no citation style selected.")
        Case Else
            RefreshLocalizedFailureMessage = RText("msgGeneric", "The refresh did not complete.")
    End Select
End Function

' --- Last-request error classification ------------------------------------
' Parse a server error envelope from a non-2xx response body. Returns a
' Dictionary {code,message}, or Nothing when the body is not an error envelope.
Public Function RefreshParseErrorResponse(ByVal respText As String) As Object
    On Error GoTo ErrHandler
    If Len(respText) = 0 Then Exit Function

    Dim envelope As Object
    Set envelope = JsonParse(respText)
    If Not DictIsDictionary(envelope) Then Exit Function
    If Not envelope.Exists("error") Then Exit Function

    Dim errorObject As Object
    Set errorObject = DictKeyObject(envelope, "error")
    If Not DictIsDictionary(errorObject) Then Exit Function

    Dim result As Object
    Set result = New Dictionary
    result("code") = DictKeyString(errorObject, "code")
    result("message") = DictKeyString(errorObject, "message")
    Set RefreshParseErrorResponse = result
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshParseErrorResponse"
    Set RefreshParseErrorResponse = Nothing
End Function

Private Sub RefreshRecordLastRequestFailure()
    On Error GoTo ErrHandler

    Dim code As String
    Dim message As String
    Dim parsed As Object
    Set parsed = RefreshParseErrorResponse(HttpGetLastErrorBody())

    If Not parsed Is Nothing Then
        code = DictKeyString(parsed, "code")
        message = DictKeyString(parsed, "message")
    ElseIf HttpGetLastErrorStatus() > 0 Then
        code = "http_" & CStr(HttpGetLastErrorStatus())
    Else
        code = RefreshTransportCode()
    End If

    If LCase$(code) = "cancelled" Then
        RefreshRecordCancelled
        Exit Sub
    End If
    If Len(message) = 0 Then message = RefreshLocalizedFailureMessage(code)
    If Len(code) = 0 Then code = "network"
    RefreshRecordError code, message, HttpGetLastError()
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshRecordLastRequestFailure"
    RefreshRecordError "network", RefreshLocalizedFailureMessage("network"), HttpGetLastError()
End Sub

' --- Public refresh API ---

Public Function RefreshInRange(ByVal targetRange As Range, _
                               Optional ByVal syncItemsOverride As Variant) As Boolean
    On Error GoTo ErrHandler

    If targetRange Is Nothing Then Exit Function

    Dim batchStarted As Boolean
    FieldBeginBatchUpdate
    batchStarted = True

    Dim globalEndnoteMode As Boolean
    globalEndnoteMode = FieldIsEndnoteGlobalMode()

    Dim pref As Object
    If globalEndnoteMode Then
        ' The endnote-area bibliography is document-wide: chapter overrides do
        ' not apply, so read the global document preference.
        Set pref = PreferenceGetDocument()
    Else
        Set pref = PreferenceEnsure()
    End If
    If pref Is Nothing Then
        RefreshLogWarn "No style found, stopping refresh."
        GoTo CleanUp
    End If

    Dim syncItems As Boolean
    If IsMissing(syncItemsOverride) Then
        syncItems = DictKeyBool(pref, "syncItems")
    Else
        syncItems = CBool(syncItemsOverride)
    End If

    Dim style As Object
    Set style = pref("style")

    Select Case DictKeyString(style, "citationType")
        Case "intext-citation"
            RefreshInRange = RefreshIntextRange(targetRange, pref, syncItems)
        Case "note-citation"
            If globalEndnoteMode Then
                RefreshInRange = RefreshEndnoteGlobal(pref, syncItems)
            ElseIf FieldIsEndnoteSectionMode() Then
                RefreshInRange = RefreshEndnoteSectionRange(targetRange, pref, syncItems)
            Else
                RefreshInRange = RefreshNoteRange(targetRange, pref, syncItems)
            End If
    End Select
    GoTo CleanUp

CleanUp:
    If batchStarted Then FieldEndBatchUpdate
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshInRange"
    RefreshRecordError "vba", Err.Description, DiagnosticErrorText(Err.Number, Err.Source, Err.Description, Erl)
    If batchStarted Then FieldEndBatchUpdate
    RefreshInRange = False
End Function

Public Sub RefreshAll(Optional ByVal syncItemsOverride As Variant)
    On Error GoTo ErrHandler

    Dim originalRange As Range
    Set originalRange = Selection.Range.Duplicate

    Dim batchStarted As Boolean
    FieldBeginBatchUpdate
    batchStarted = True

    Dim globalEndnoteMode As Boolean
    globalEndnoteMode = FieldIsEndnoteGlobalMode()

    Dim prefs As Object
    If globalEndnoteMode Then
        Set prefs = PreferenceGetDocument()
    Else
        Set prefs = PreferenceEnsure()
    End If
    If prefs Is Nothing Then
        RefreshLogWarn "No style found, stopping refresh all."
        GoTo CleanUp
    End If

    ' Align with WPS: check style exists before proceeding
    Dim style As Object
    Set style = prefs("style")
    If style Is Nothing Then GoTo CleanUp

    Dim syncItems As Boolean
    If IsMissing(syncItemsOverride) Then
        syncItems = DictKeyBool(prefs, "syncItems")
    Else
        syncItems = CBool(syncItemsOverride)
    End If

    ' Endnotes collected at the document (or last section) end behave as one
    ' global pool: one request, one bibliography block. Chapter-scoped refresh
    ' would overwrite that single block with the last chapter's lines.
    If globalEndnoteMode Then
        RefreshEndnoteGlobal prefs, syncItems
        GoTo CleanUp
    End If

    ' Start from document end, work backwards chapter by chapter
    ' to avoid index drift from forward modifications.
    Dim cursor As Range
    Set cursor = ActiveDocument.Content.Duplicate
    cursor.Collapse wdCollapseEnd
    cursor.Select

    Dim previousRangeKey As String
    Dim hasPreviousRangeKey As Boolean

    Do
        Dim targetRange As Range
        Set targetRange = GetUpdateRange()
        If targetRange Is Nothing Then Exit Do

        Dim currentRangeKey As String
        currentRangeKey = RefreshRangeKey(targetRange)
        If hasPreviousRangeKey Then
            If currentRangeKey = previousRangeKey Then
                RefreshLogWarn "RefreshAll detected repeated update range, aborting: " & currentRangeKey
                Exit Do
            End If
        End If
        previousRangeKey = currentRangeKey
        hasPreviousRangeKey = True

        RefreshInRange targetRange, syncItems

        Dim prevBreak As Collection
        Set prevBreak = FindPreviousChapterBreak()
        If prevBreak Is Nothing Then Exit Do

        Dim prevField As Field
        Set prevField = prevBreak("field")
        MoveCaretBeforeField prevField
    Loop

    ' A style conversion can leave a bibliography inside a note story; that is
    ' never valid outside the endnote global mode.
    If DictKeyString(style, "citationType") = "intext-citation" Then
        FieldDeleteBibliographyFieldsInNoteStories
    End If
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshAll"
    RefreshRecordError "vba", Err.Description, DiagnosticErrorText(Err.Number, Err.Source, Err.Description, Erl)
    Resume CleanUp

CleanUp:
    RestoreRefreshSelection originalRange
    If batchStarted Then FieldEndBatchUpdate
End Sub

Public Function RefreshForStyleChange(ByVal previousStyle As Object, ByVal nextStyle As Object) As Boolean
    On Error GoTo ErrHandler

    If SameStyle(previousStyle, nextStyle) Then Exit Function
    RefreshResetState

    Dim originalRange As Range
    On Error Resume Next
    Set originalRange = Selection.Range.Duplicate
    On Error GoTo ErrHandler

    Dim batchStarted As Boolean
    FieldBeginBatchUpdate
    batchStarted = True

    ProgressOpen RText("progressReason", "Refreshing Banyan fields...")

    Dim endnoteInvolved As Boolean
    endnoteInvolved = (FieldNoteKindInDocument() = FIELD_NOTE_KIND_ENDNOTE)
    If DictKeyString(nextStyle, "citationType") = "note-citation" Then
        If FieldNoteKindForNewNote() = FIELD_NOTE_KIND_ENDNOTE Then endnoteInvolved = True
    End If

    Dim targetRange As Range

    If Not previousStyle Is Nothing Then
        If DictKeyString(previousStyle, "citationType") <> DictKeyString(nextStyle, "citationType") Then
            If endnoteInvolved Then
                ' Endnotes are a document-wide pool; a chapter-scoped migration
                ' would leave the other chapters' fields in the old type.
                If DictKeyString(nextStyle, "citationType") = "note-citation" Then
                    FieldMigrateIntextCitationsToNotes ActiveDocument.Content, FieldNoteKindForNewNote()
                Else
                    FieldMigrateNoteCitationsToIntext ActiveDocument.Content
                    FieldDeleteBibliographyFieldsInNoteStories
                End If
            Else
                Set targetRange = GetUpdateRange()
                If targetRange Is Nothing Then GoTo CleanUp
                If DictKeyString(nextStyle, "citationType") = "note-citation" Then
                    FieldMigrateIntextCitationsToNotes targetRange
                Else
                    FieldMigrateNoteCitationsToIntext targetRange
                End If
            End If
        End If
    End If

    If endnoteInvolved Then
        ' One document-wide pass keeps the endnote numbering and bibliography
        ' scope consistent with the chosen note mode.
        RefreshAll
        RefreshForStyleChange = True
    Else
        Set targetRange = GetUpdateRange()
        If targetRange Is Nothing Then GoTo CleanUp
        RefreshForStyleChange = RefreshInRange(targetRange)
    End If

CleanUp:
    ProgressClose
    RestoreRefreshSelection originalRange
    If batchStarted Then FieldEndBatchUpdate
    Dim finalResult As Object
    Set finalResult = RefreshMakeResult()
    If RefreshShouldShowFailureDialog(finalResult) Then RefreshShowFailureDialog finalResult
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshForStyleChange"
    RefreshRecordError "vba", Err.Description, DiagnosticErrorText(Err.Number, Err.Source, Err.Description, Erl)
    ProgressClose
    RestoreRefreshSelection originalRange
    If batchStarted Then FieldEndBatchUpdate
    Dim errorResult As Object
    Set errorResult = RefreshMakeResult()
    If RefreshShouldShowFailureDialog(errorResult) Then RefreshShowFailureDialog errorResult
    RefreshForStyleChange = False
End Function

Private Sub RestoreRefreshSelection(ByVal originalRange As Range)
    On Error Resume Next
    If Not originalRange Is Nothing Then originalRange.Select
    On Error GoTo 0
End Sub

Private Function RefreshRangeKey(ByVal targetRange As Range) As String
    On Error GoTo ErrHandler
    RefreshRangeKey = CStr(targetRange.Start) & ":" & CStr(targetRange.End)
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshRangeKey"
    RefreshRangeKey = ""
End Function

Private Sub MoveCaretBeforeField(ByVal fld As Field)
    On Error GoTo ErrHandler
    If fld Is Nothing Then Exit Sub

    Dim docStart As Long
    docStart = ActiveDocument.Content.Start

    Dim position As Long
    position = FieldNavigationStart(fld) - 1

    Dim caret As Range
    Do While position > docStart
        Set caret = ActiveDocument.Range(position, position)
        If caret.Fields.Count = 0 Then
            caret.Select
            Exit Sub
        End If
        position = position - 1
    Loop

    Set caret = ActiveDocument.Range(docStart, docStart)
    caret.Select
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.MoveCaretBeforeField"
End Sub

Private Function FieldNavigationStart(ByVal fld As Field) As Long
    On Error GoTo ResultOnly

    Dim resultStart As Long
    Dim codeStart As Long
    resultStart = fld.Result.Start
    codeStart = fld.Code.Start

    If codeStart < resultStart Then
        FieldNavigationStart = codeStart
    Else
        FieldNavigationStart = resultStart
    End If
    Exit Function

ResultOnly:
    On Error Resume Next
    FieldNavigationStart = fld.Result.Start
    On Error GoTo 0
End Function

Private Sub RefreshLogWarn(ByVal message As String)
    Debug.Print "[Banyan][Refresh] " & message
End Sub


' --- In-text refresh ---

Private Function RefreshIntextRange(ByVal targetRange As Range, _
                                    ByVal pref As Object, _
                                    ByVal syncItems As Boolean) As Boolean
    Dim pairs As Collection
    Set pairs = FieldCollectIntextCitationFieldsInRange(targetRange)
    If pairs.Count = 0 Then
        RefreshLogWarn "No in-text citations found; deleting existing bibliography and stopping refresh."
        RefreshIntextRange = DeleteExistingBibliography(targetRange)
        Exit Function
    End If

    ' Cache what this request phase reads ("json" + "data") for the update loop.
    Dim contexts As Collection
    Set contexts = New Collection

    Dim fd As Variant
    Dim data As Object
    Dim localJson As String
    For Each fd In pairs
        Dim sourceField As Field
        Set sourceField = fd("field")
        Set data = FieldReadDataText(sourceField, localJson)
        fd.Add localJson, "json"
        fd.Add data, "data"
        If data Is Nothing Then
            RefreshLogWarn "Could not read data of in-text citation " & CStr(fd("id")) & ", skipping."
        Else
            Dim context As Object
            Set context = FieldCitationContext(sourceField, data, CStr(fd("id")), "")
            contexts.Add context
        End If
    Next fd

    If contexts.Count = 0 Then
        RefreshLogWarn "No readable in-text citation data; skipping this chapter."
        Exit Function
    End If

    Dim respond As Object
    Set respond = RequestRefresh(pref("style"), contexts, syncItems)
    If respond Is Nothing Then
        RefreshLogWarn "Could not get response from /refresh, skipping this chapter."
        Exit Function
    End If

    Dim responseIndex As Object
    Set responseIndex = BuildCitationResponseIndex(respond("citations"))

    Dim didUpdateCitation As Boolean
    Dim citationId As String
    Dim updatedData As Object
    Dim targetField As Field
    Dim nextJson As String
    For Each fd In pairs
        citationId = CStr(fd("id"))
        Set updatedData = FindCitationById(responseIndex, citationId)
        If updatedData Is Nothing Then
            RefreshLogWarn "No updated data found for citation with id " & citationId & ", skipping."
        ElseIf Not FieldIsIntextCitation(updatedData) Then
            RefreshLogWarn "Updated data for citation with id " & citationId & " is not a valid in-text citation, skipping."
        Else
            Set targetField = fd("field")

            ' Skip when the response matches the text read before the request.
            nextJson = JsonStringify(updatedData)
            If Len(nextJson) = 0 Then
                RefreshLogWarn "Could not serialize updated data for citation with id " & citationId & ", skipping."
            ElseIf Not FieldTextEquals(CStr(fd("json")), nextJson) Then
                If ApplyIntextCitationData(targetField, updatedData, citationId, fd("data")) Then didUpdateCitation = True
            End If
        End If
    Next fd

    RefreshIntextRange = (didUpdateCitation Or RefreshBibliographyInRange(targetRange, respond, pref))
    ' An in-text style cannot legally own a bibliography inside a note story.
    FieldDeleteBibliographyFieldsInNoteStories
    Set responseIndex = Nothing
End Function


' --- Note refresh ---

' Footnote mode: one request per chapter, then the chapter bibliography.
Private Function RefreshNoteRange(ByVal targetRange As Range, _
                                  ByVal pref As Object, _
                                  ByVal syncItems As Boolean) As Boolean
    Dim pairs As Collection
    Set pairs = FieldCollectNoteCitationsInRange(targetRange)
    If pairs.Count = 0 Then
        RefreshLogWarn "No note citations found; deleting existing bibliography and stopping refresh."
        RefreshNoteRange = DeleteExistingBibliography(targetRange)
        FieldDeleteBibliographyFieldsInNoteStories
        Exit Function
    End If

    Dim respond As Object
    Dim didUpdateCitation As Boolean
    didUpdateCitation = RefreshNoteCitationsWithRequest(pairs, pref, syncItems, respond)
    If respond Is Nothing Then
        RefreshLogWarn "Could not get response from /refresh, skipping this chapter."
        RefreshNoteRange = False
        Exit Function
    End If

    RefreshNoteRange = (didUpdateCitation Or RefreshBibliographyInRange(targetRange, respond, pref))
    ' A bibliography inside a footnote is never valid (Word conversion cleanup).
    FieldDeleteBibliographyFieldsInNoteStories
End Function

' Section-end endnote mode, chapter-scoped. The chapter request updates all note
' citations in the range; every main-text bibliography block then gets its own
' scope request so its lines match the Word section chosen by the strict
' ChapterBreak rule.
Private Function RefreshEndnoteSectionRange(ByVal targetRange As Range, _
                                            ByVal pref As Object, _
                                            ByVal syncItems As Boolean) As Boolean
    Dim pairs As Collection
    Set pairs = FieldCollectNoteCitationsInRange(targetRange)

    Dim respond As Object
    Dim didUpdateCitation As Boolean
    If pairs.Count > 0 Then
        didUpdateCitation = RefreshNoteCitationsWithRequest(pairs, pref, syncItems, respond)
    End If

    Dim bibliographyChanged As Boolean
    bibliographyChanged = RefreshSectionBibliographyBlocks(targetRange, pref, syncItems)

    ' Section-end mode has no legal note-story bibliography.
    FieldDeleteBibliographyFieldsInNoteStories

    RefreshEndnoteSectionRange = (didUpdateCitation Or bibliographyChanged)
End Function

' Document-wide endnote bibliography mode: one request for every note citation,
' one endnote-story bibliography block. Main-text bibliography remnants are left
' untouched until the user inserts the endnote-area block (requirement 7).
Private Function RefreshEndnoteGlobal(ByVal pref As Object, _
                                      ByVal syncItems As Boolean) As Boolean
    Dim pairs As Collection
    Set pairs = FieldCollectAllNoteCitations()

    Dim respond As Object
    Dim didUpdateCitation As Boolean
    If pairs.Count > 0 Then
        didUpdateCitation = RefreshNoteCitationsWithRequest(pairs, pref, syncItems, respond)
    End If

    Dim endnoteStory As Range
    On Error Resume Next
    Set endnoteStory = ActiveDocument.StoryRanges(wdEndnotesStory)
    On Error GoTo 0

    Dim bibliographyChanged As Boolean

    If pairs.Count = 0 Then
        ' Nothing cites anymore: the endnote-area block is stale.
        If Not endnoteStory Is Nothing Then
            bibliographyChanged = (FieldDeleteBibliographyFieldsInRange(endnoteStory) > 0)
        End If
    ElseIf respond Is Nothing Then
        RefreshLogWarn "Could not get response from /refresh; leaving endnote bibliography untouched."
    ElseIf Not endnoteStory Is Nothing Then
        If FieldCollectBibliographyFieldsInRange(endnoteStory).Count > 0 Then
            bibliographyChanged = RefreshBibliographyInRange(endnoteStory, respond, pref)
        End If
    End If

    ' Footnote-area bibliographies are always invalid.
    FieldDeleteBibliographyFieldsInNoteStories FIELD_NOTE_KIND_FOOTNOTE

    RefreshEndnoteGlobal = (didUpdateCitation Or bibliographyChanged)
End Function

' Shared request + apply phase for note citations. Fills outRespond only when
' the request succeeded; returns whether a field was actually updated.
Private Function RefreshNoteCitationsWithRequest(ByVal pairs As Collection, _
                                                 ByVal pref As Object, _
                                                 ByVal syncItems As Boolean, _
                                                 ByRef outRespond As Object) As Boolean
    On Error GoTo ErrHandler

    Set outRespond = Nothing

    Dim contexts As Collection
    Set contexts = New Collection

    Dim fd As Variant
    Dim data As Object
    Dim localJson As String
    For Each fd In pairs
        Dim sourceField As Field
        Set sourceField = fd("field")
        Set data = FieldReadDataText(sourceField, localJson)
        fd.Add localJson, "json"
        fd.Add data, "data"
        If data Is Nothing Then
            RefreshLogWarn "Could not read data of note citation " & CStr(fd("id")) & ", skipping."
        Else
            Dim context As Object
            Set context = FieldCitationContext(sourceField, data, CStr(fd("id")), CStr(fd("kind")))
            If Not context Is Nothing Then contexts.Add context
        End If
    Next fd

    If contexts.Count = 0 Then
        RefreshLogWarn "No readable note citation data; skipping this chapter."
        Exit Function
    End If

    Dim respond As Object
    Set respond = RequestRefresh(pref("style"), contexts, syncItems)
    If respond Is Nothing Then Exit Function
    Set outRespond = respond

    Dim responseIndex As Object
    Set responseIndex = BuildCitationResponseIndex(respond("citations"))

    Dim didUpdateCitation As Boolean
    Dim i As Long
    Dim pair As Collection
    Dim citationId As String
    Dim updatedData As Object
    Dim targetNote As Object
    Dim targetField As Field
    Dim nextJson As String
    ' Rebuilding a note recreates live ranges: walk the list backwards.
    For i = pairs.Count To 1 Step -1
        Set pair = pairs(i)
        citationId = CStr(pair("id"))
        Set updatedData = FindCitationById(responseIndex, citationId)
        If updatedData Is Nothing Then
            RefreshLogWarn "No updated data found for citation with id " & citationId & ", skipping."
        ElseIf Not FieldIsNoteCitation(updatedData) Then
            RefreshLogWarn "Updated data for citation with id " & citationId & " is not a valid note citation, skipping."
        Else
            Set targetNote = pair("note")
            Set targetField = pair("field")

            nextJson = JsonStringify(updatedData)
            If Len(nextJson) = 0 Then
                RefreshLogWarn "Could not serialize updated data for citation with id " & citationId & ", skipping."
            ElseIf Not FieldTextEquals(CStr(pair("json")), nextJson) Then
                If ApplyNoteCitationData(targetNote, targetField, updatedData, citationId, pair("data"), CStr(pair("kind"))) Then
                    didUpdateCitation = True
                End If
            End If
        End If
    Next i

    Set responseIndex = Nothing
    RefreshNoteCitationsWithRequest = didUpdateCitation
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshNoteCitationsWithRequest"
    RefreshNoteCitationsWithRequest = False
End Function


' --- Section bibliography scope refresh -------------------------------------

' Refresh every main-text bibliography block in targetRange with its own scope
' lines. A block is a title line plus its entries; blocks are processed from the
' end so earlier block positions stay stable while later ones are edited.
Private Function RefreshSectionBibliographyBlocks(ByVal targetRange As Range, _
                                                  ByVal pref As Object, _
                                                  ByVal syncItems As Boolean) As Boolean
    On Error GoTo ErrHandler

    Dim blocks As Collection
    Set blocks = CollectBibliographyBlocksInRange(targetRange)
    If blocks.Count = 0 Then Exit Function

    Dim changed As Boolean
    Dim i As Long
    For i = blocks.Count To 1 Step -1
        Dim block As Collection
        Set block = blocks(i)
        If RefreshOneBibliographyBlock(block("range"), block("anchor"), pref, syncItems) Then changed = True
    Next i

    RefreshSectionBibliographyBlocks = changed
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshSectionBibliographyBlocks"
    RefreshSectionBibliographyBlocks = False
End Function

Private Function RefreshOneBibliographyBlock(ByVal blockRange As Range, _
                                             ByVal anchor As Range, _
                                             ByVal pref As Object, _
                                             ByVal syncItems As Boolean) As Boolean
    On Error GoTo ErrHandler

    Dim scope As Collection
    Set scope = FieldNoteBibliographyScope(anchor)
    If scope Is Nothing Then Exit Function

    Dim status As String
    status = CStr(scope("status"))

    If status = "noChapterBreak" Then
        RefreshLogWarn "Bibliography block skipped: document has no Banyan ChapterBreak to delimit its scope."
        Exit Function
    End If
    If status = "ambiguousSections" Then
        RefreshLogWarn "Bibliography block skipped: " & CStr(scope("sectionCount")) & _
                       " Word sections with note citations share one ChapterBreak range."
        Exit Function
    End If
    If status = "noCitations" Then
        ' The bounded chapter has no citations: the old block is stale.
        RefreshOneBibliographyBlock = (FieldDeleteBibliographyFieldsInRange(blockRange) > 0)
        Exit Function
    End If

    Dim contexts As Collection
    Set contexts = New Collection
    Dim pairs As Collection
    Set pairs = scope("notePairs")
    Dim pair As Variant
    For Each pair In pairs
        Dim data As Object
        Set data = FieldReadData(pair("field"))
        If Not data Is Nothing Then
            Dim context As Object
            Set context = FieldCitationContext(pair("field"), data, CStr(pair("id")), CStr(pair("kind")))
            If Not context Is Nothing Then contexts.Add context
        End If
    Next pair

    If contexts.Count = 0 Then
        RefreshLogWarn "Bibliography block skipped: its scope has no readable citation data."
        Exit Function
    End If

    Dim respond As Object
    Set respond = RequestRefresh(pref("style"), contexts, syncItems)
    If respond Is Nothing Then
        RefreshLogWarn "Bibliography block skipped: /refresh failed."
        Exit Function
    End If

    Dim lines As Collection
    Set lines = respond("bibliography")
    RefreshOneBibliographyBlock = RefreshBibliographyLinesInRange(blockRange, lines, pref)
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshOneBibliographyBlock"
    RefreshOneBibliographyBlock = False
End Function

' Group the bibliography fields in targetRange into blocks. Each title field
' starts one block; a block runs to the next title (or the end of the range).
' Without titles, the whole range is one block anchored at its first field.
Private Function CollectBibliographyBlocksInRange(ByVal targetRange As Range) As Collection
    Dim result As Collection
    Set result = New Collection

    Dim titleFields As Collection
    Set titleFields = CollectBibliographyTitleFieldsInRange(targetRange)

    If titleFields.Count = 0 Then
        Dim fields As Collection
        Set fields = FieldCollectBibliographyFieldsInRange(targetRange)
        If fields.Count > 0 Then
            Dim onlyBlock As Collection
            Set onlyBlock = New Collection
            onlyBlock.Add targetRange, "range"
            onlyBlock.Add fields(1).Result, "anchor"
            result.Add onlyBlock
        End If
        Set CollectBibliographyBlocksInRange = result
        Exit Function
    End If

    Dim i As Long
    For i = 1 To titleFields.Count
        Dim titleField As Field
        Set titleField = titleFields(i)

        Dim blockStart As Long
        blockStart = titleField.Result.Paragraphs(1).Range.Start

        Dim blockEnd As Long
        blockEnd = targetRange.End
        If i < titleFields.Count Then
            blockEnd = titleFields(i + 1).Result.Paragraphs(1).Range.Start
        End If
        If blockEnd < blockStart Then blockEnd = blockStart

        Dim block As Collection
        Set block = New Collection
        block.Add ActiveDocument.Range(blockStart, blockEnd), "range"
        block.Add titleField.Result.Duplicate, "anchor"
        result.Add block
    Next i

    Set CollectBibliographyBlocksInRange = result
End Function

Private Function CollectBibliographyTitleFieldsInRange(ByVal targetRange As Range) As Collection
    Dim result As Collection
    Set result = New Collection

    Dim fld As Field
    For Each fld In targetRange.Fields
        If fld.Type = wdFieldAddin Then
            If FieldHasCodeKind(fld, FIELD_KIND_BIBLIOGRAPHY) Then
                Dim data As Object
                Set data = FieldReadData(fld)
                If FieldIsBibliographyTitle(data) Then result.Add fld
            End If
        End If
    Next fld

    Set CollectBibliographyTitleFieldsInRange = result
End Function


' --- Citation data application ---

' Persist response data on an in-text citation field; render only when the rich
' text changed. currentData is the local data cached by the request phase and is
' used for the comparison only - the response object is what gets stored.
Private Function ApplyIntextCitationData(ByVal targetField As Field, _
                                         ByVal updatedData As Object, _
                                         ByVal citationId As String, _
                                         ByVal currentData As Object) As Boolean
    On Error GoTo ErrHandler

    Dim contentChanged As Boolean
    If currentData Is Nothing Then
        ' Unreadable local data: the response decides data and result alike.
        contentChanged = True
    Else
        contentChanged = Not FieldRichTextEquals( _
            DictKeyObject(currentData, "content"), DictKeyObject(updatedData, "content"))
    End If

    If Not FieldWriteData(targetField, updatedData) Then
        RefreshLogWarn "Failed to write updated data for citation with id " & citationId & ", skipping render."
        Exit Function
    End If

    If contentChanged Then
        FieldRenderStyledFieldWithData targetField, updatedData, DictKeyObject(updatedData, "content")
    End If
    ApplyIntextCitationData = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.ApplyIntextCitationData"
    ApplyIntextCitationData = False
End Function

' Persist response data on a note citation field. The reference decides first:
' a change replaces the field (and the footnote), otherwise only the data is
' written. currentData is the local data cached by the request phase and is used
' for the comparison only - the response object is what gets stored.
Private Function ApplyNoteCitationData(ByVal targetNote As Object, _
                                       ByVal targetField As Field, _
                                       ByVal updatedData As Object, _
                                       ByVal citationId As String, _
                                       ByVal currentData As Object, _
                                       ByVal noteKind As String) As Boolean
    On Error GoTo ErrHandler

    Dim presentationChanged As Boolean
    If currentData Is Nothing Then
        presentationChanged = True
    Else
        ' Reference first: it is the shorter rich-text object, so a difference
        ' is found (and acted on) sooner than in the content.
        presentationChanged = Not FieldRichTextEquals( _
            DictKeyObject(currentData, "reference"), DictKeyObject(updatedData, "reference"))
        If Not presentationChanged Then
            presentationChanged = Not FieldRichTextEquals( _
                DictKeyObject(currentData, "content"), DictKeyObject(updatedData, "content"))
        End If
    End If

    If presentationChanged Then
        ' Content changes require a clean field replacement; reference changes
        ' additionally require note recreation.
        Dim rebuilt As Collection
        Set rebuilt = FieldRebuildNoteCitationAtRange(targetNote, targetField, updatedData, noteKind)
        If rebuilt Is Nothing Then
            RefreshLogWarn "Failed to rebuild note citation with id " & citationId & ", skipping."
            Exit Function
        End If
        ' Rebuilding creates the note at the current selection and Word/WPS leave the
        ' caret inside it; bring it back so the rest of the refresh keeps a main-text anchor.
        FieldRestoreCaretAfterNote rebuilt("note")
    ElseIf Not FieldWriteData(targetField, updatedData) Then
        ' A source-only change is persisted without touching the field result
        ' or the footnote structure.
        RefreshLogWarn "Failed to write updated data for note citation with id " & citationId & "."
        Exit Function
    End If

    ApplyNoteCitationData = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.ApplyNoteCitationData"
    ApplyNoteCitationData = False
End Function


' --- Bibliography refresh ---

Private Function RefreshBibliographyInRange(ByVal targetRange As Range, _
                                            ByVal respond As Object, _
                                            ByVal pref As Object) As Boolean
    On Error GoTo ErrHandler

    If Not DictHasKey(respond, "bibliography") Then Exit Function
    If Not DictIsCollection(DictKeyObject(respond, "bibliography")) Then Exit Function
    If DictKeyObject(respond, "bibliography").Count = 0 Then Exit Function

    Dim lines As Collection
    Set lines = New Collection

    Dim line As Variant
    For Each line In respond("bibliography")
        If FieldIsBibliographyTitle(line) Or FieldIsBibliographyEntry(line) Then
            lines.Add line
        End If
    Next line

    If lines.Count = 0 Then Exit Function

    RefreshBibliographyInRange = RefreshBibliographyLinesInRange(targetRange, lines, pref)
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshBibliographyInRange"
    RefreshBibliographyInRange = False
End Function

Public Function RefreshBibliographyLinesInRange(ByVal targetRange As Range, _
                                                 ByVal lines As Collection, _
                                                 ByVal pref As Object) As Boolean
    On Error GoTo ErrHandler
    If targetRange Is Nothing Or lines Is Nothing Or pref Is Nothing Then Exit Function
    If lines.Count = 0 Then Exit Function

    Dim fields As Collection
    Set fields = CollectBibliographyFieldsInRange(targetRange)
    If fields.Count = 0 Then Exit Function

    Dim currentIds As Collection
    Dim nextPositions As Object
    If Not BuildBibliographyIndexes(fields, lines, currentIds, nextPositions) Then Exit Function

    Dim structureChanged As Boolean
    structureChanged = BibliographyStructureChanged(currentIds, lines)

    Dim matchedOld As Collection
    Dim matchedNext As Collection
    FindBibliographyMatches currentIds, nextPositions, matchedOld, matchedNext

    If structureChanged Then
        If matchedOld.Count = 0 Then
            RefreshBibliographyLinesInRange = ReplaceBibliography(fields, lines, pref)
            Exit Function
        End If
        If Not PatchBibliographyGaps(fields, lines, pref, matchedOld, matchedNext) Then Exit Function
    End If

    Dim didChange As Boolean
    Dim i As Long
    For i = 1 To matchedOld.Count
        Dim nextData As Object
        Set nextData = lines(CLng(matchedNext(i)))
        If UpdateBibliographyField(fields(CLng(matchedOld(i))), nextData, pref) Then
            didChange = True
            If FieldIsBibliographyEntry(nextData) Then
                FieldAddBookmarkToField fields(CLng(matchedOld(i))), _
                    FieldGetBibliographyBookmarkName(DictKeyString(nextData, "id"))
            End If
        End If
    Next i

    RefreshBibliographyLinesInRange = (structureChanged Or didChange)
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshBibliographyLinesInRange"
    RefreshBibliographyLinesInRange = False
End Function

Private Function BuildBibliographyIndexes(ByVal fields As Collection, _
                                           ByVal lines As Collection, _
                                           ByRef currentIds As Collection, _
                                           ByRef nextPositions As Object) As Boolean
    On Error GoTo ErrHandler
    Set currentIds = New Collection
    Set nextPositions = New Dictionary

    Dim i As Long
    Dim data As Object
    Dim lineId As String
    For i = 1 To lines.Count
        Set data = lines(i)
        lineId = Trim$(DictKeyString(data, "id"))
        If Len(lineId) = 0 Or nextPositions.Exists(lineId) Then Exit Function
        nextPositions(lineId) = i
    Next i

    Dim currentIdIndex As Object
    Set currentIdIndex = New Dictionary
    For i = 1 To fields.Count
        lineId = BibliographyFieldId(fields(i))
        If Len(lineId) = 0 Or currentIdIndex.Exists(lineId) Then Exit Function
        currentIdIndex(lineId) = True
        currentIds.Add lineId
    Next i

    BuildBibliographyIndexes = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.BuildBibliographyIndexes"
    BuildBibliographyIndexes = False
End Function

' The id of a bibliography line from its code; "" when the code carries none
' (the collection drops such lines - this keeps the diff guard honest).
Private Function BibliographyFieldId(ByVal fld As Field) As String
    On Error GoTo ErrHandler

    Dim kind As String
    Dim id As String
    If Not FieldParseCode(fld.Code.Text, kind, id) Then Exit Function
    If kind <> FIELD_KIND_BIBLIOGRAPHY Then Exit Function

    BibliographyFieldId = id
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.BibliographyFieldId"
    BibliographyFieldId = ""
End Function

Private Sub FindBibliographyMatches(ByVal currentIds As Collection, _
                                    ByVal nextPositions As Object, _
                                    ByRef matchedOld As Collection, _
                                    ByRef matchedNext As Collection)
    Set matchedOld = New Collection
    Set matchedNext = New Collection

    Dim commonCount As Long
    Dim i As Long
    For i = 1 To currentIds.Count
        If nextPositions.Exists(CStr(currentIds(i))) Then commonCount = commonCount + 1
    Next i
    If commonCount = 0 Then Exit Sub

    Dim sequence() As Long
    Dim oldIndexes() As Long
    Dim previous() As Long
    Dim tails() As Long
    Dim tailSequenceIndexes() As Long
    ReDim sequence(1 To commonCount)
    ReDim oldIndexes(1 To commonCount)
    ReDim previous(1 To commonCount)
    ReDim tails(1 To commonCount)
    ReDim tailSequenceIndexes(1 To commonCount)

    Dim sequenceIndex As Long
    For i = 1 To currentIds.Count
        Dim lineId As String
        lineId = CStr(currentIds(i))
        If nextPositions.Exists(lineId) Then
            sequenceIndex = sequenceIndex + 1
            sequence(sequenceIndex) = CLng(nextPositions(lineId))
            oldIndexes(sequenceIndex) = i
        End If
    Next i

    Dim lisLength As Long
    For sequenceIndex = 1 To commonCount
        Dim low As Long
        Dim high As Long
        low = 1
        high = lisLength
        Do While low <= high
            Dim middle As Long
            middle = (low + high) \ 2
            If tails(middle) < sequence(sequenceIndex) Then
                low = middle + 1
            Else
                high = middle - 1
            End If
        Loop

        Dim lengthAtItem As Long
        lengthAtItem = low
        tails(lengthAtItem) = sequence(sequenceIndex)
        tailSequenceIndexes(lengthAtItem) = sequenceIndex
        If lengthAtItem > 1 Then previous(sequenceIndex) = tailSequenceIndexes(lengthAtItem - 1)
        If lengthAtItem > lisLength Then lisLength = lengthAtItem
    Next sequenceIndex

    Dim reverseOld() As Long
    Dim reverseNext() As Long
    ReDim reverseOld(1 To lisLength)
    ReDim reverseNext(1 To lisLength)
    sequenceIndex = tailSequenceIndexes(lisLength)
    For i = lisLength To 1 Step -1
        reverseOld(i) = oldIndexes(sequenceIndex)
        reverseNext(i) = sequence(sequenceIndex)
        sequenceIndex = previous(sequenceIndex)
    Next i
    For i = 1 To lisLength
        matchedOld.Add reverseOld(i)
        matchedNext.Add reverseNext(i)
    Next i
End Sub

Private Function BibliographyStructureChanged(ByVal currentIds As Collection, _
                                               ByVal lines As Collection) As Boolean
    If currentIds.Count <> lines.Count Then
        BibliographyStructureChanged = True
        Exit Function
    End If

    Dim i As Long
    For i = 1 To lines.Count
        If CStr(currentIds(i)) <> DictKeyString(lines(i), "id") Then
            BibliographyStructureChanged = True
            Exit Function
        End If
    Next i
End Function

Private Function UpdateBibliographyField(ByVal fld As Field, _
                                          ByVal nextData As Object, _
                                          ByVal pref As Object) As Boolean
    On Error GoTo ErrHandler
    Dim nextJson As String
    nextJson = JsonStringify(nextData)
    If Len(nextJson) = 0 Then Exit Function

    ' One read: the text decides the no-op case, then gets parsed if not.
    Dim currentJson As String
    currentJson = FieldDataText(fld)
    If Len(currentJson) = 0 Then Exit Function
    If FieldTextEquals(currentJson, nextJson) Then Exit Function

    Dim currentData As Object
    Set currentData = JsonParse(currentJson)
    If currentData Is Nothing Then Exit Function
    Dim renderChanged As Boolean
    renderChanged = Not FieldContentEquals(currentData, nextData)

    If Not FieldWriteData(fld, nextData) Then Exit Function
    UpdateBibliographyField = True

    If renderChanged Then
        If FieldIsBibliographyTitle(nextData) Then
            FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyTitleStyle"), wdStyleTypeParagraph, nextData("content")
        Else
            FieldRenderStyledFieldWithStyle fld, DictKeyString(pref, "bibliographyEntryStyle"), wdStyleTypeParagraph, nextData("content")
        End If
        UpdateBibliographyField = True
    End If
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.UpdateBibliographyField"
    UpdateBibliographyField = False
End Function

Private Function CreateBibliographyFieldAtRange(ByVal targetRange As Range, _
                                                 ByVal data As Object) As Field
    Set CreateBibliographyFieldAtRange = FieldCreateRawAddinField( _
        targetRange, FieldBibliographyCode(DictKeyString(data, "id")))
End Function

' Whole-field range (begin marker + code + result + end marker) inside the
' field's OWN story. fld.Result.Document.Range would address the MAIN TEXT CP
' space and corrupt endnote/footnote bibliography diffing.
Private Function BibliographyWholeFieldRange(ByVal fld As Field) As Range
    On Error GoTo ErrHandler

    Dim rng As Range
    Set rng = fld.Code.Duplicate

    Dim startPos As Long
    startPos = fld.Code.Start - 1
    If startPos < 0 Then startPos = 0

    rng.SetRange startPos, fld.Result.End + 1
    Set BibliographyWholeFieldRange = rng
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.BibliographyWholeFieldRange"
    Set BibliographyWholeFieldRange = Nothing
End Function

Private Function PatchBibliographyGaps(ByVal fields As Collection, _
                                       ByVal lines As Collection, _
                                       ByVal pref As Object, _
                                       ByVal matchedOld As Collection, _
                                       ByVal matchedNext As Collection) As Boolean
    On Error GoTo ErrHandler
    Dim gap As Long
    For gap = matchedOld.Count To 0 Step -1
        Dim previousOld As Long
        Dim previousNext As Long
        Dim followingOld As Long
        Dim followingNext As Long
        If gap = 0 Then
            previousOld = 0
            previousNext = 0
        Else
            previousOld = CLng(matchedOld(gap))
            previousNext = CLng(matchedNext(gap))
        End If
        If gap = matchedOld.Count Then
            followingOld = fields.Count + 1
            followingNext = lines.Count + 1
        Else
            followingOld = CLng(matchedOld(gap + 1))
            followingNext = CLng(matchedNext(gap + 1))
        End If

        Dim oldGapCount As Long
        Dim nextGapCount As Long
        oldGapCount = followingOld - previousOld - 1
        nextGapCount = followingNext - previousNext - 1
        If oldGapCount = 0 And nextGapCount = 0 Then GoTo NextGap

        Dim gapStart As Long
        Dim gapEnd As Long
        If previousOld = 0 Then
            gapStart = BibliographyWholeFieldRange(fields(1)).Start
        Else
            gapStart = BibliographyWholeFieldRange(fields(previousOld)).End
        End If
        If followingOld = fields.Count + 1 Then
            gapEnd = BibliographyWholeFieldRange(fields(fields.Count)).End
        Else
            gapEnd = BibliographyWholeFieldRange(fields(followingOld)).Start
        End If

        Dim cursor As Range
        Set cursor = fields(1).Result.Duplicate
        cursor.SetRange gapStart, gapEnd
        cursor.Delete
        cursor.Collapse wdCollapseStart
        If Not InsertBibliographyLines(cursor, lines, previousNext + 1, followingNext - 1, pref, _
                                       previousOld > 0, _
                                       followingOld <= fields.Count And nextGapCount > 0) Then Exit Function
NextGap:
    Next gap

    PatchBibliographyGaps = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.PatchBibliographyGaps"
    PatchBibliographyGaps = False
End Function

Private Function ReplaceBibliography(ByVal fields As Collection, _
                                     ByVal lines As Collection, _
                                     ByVal pref As Object) As Boolean
    On Error GoTo ErrHandler
    Dim caret As Range
    Set caret = BibliographyWholeFieldRange(fields(1))
    caret.Collapse wdCollapseStart

    Dim blockEnd As Range
    Set blockEnd = BibliographyWholeFieldRange(fields(fields.Count))
    Dim wholeBlock As Range
    Set wholeBlock = caret.Duplicate
    wholeBlock.SetRange caret.Start, blockEnd.End
    wholeBlock.Delete
    If Not InsertBibliographyLines(caret, lines, 1, lines.Count, pref, False, False) Then Exit Function
    ReplaceBibliography = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.ReplaceBibliography"
    ReplaceBibliography = False
End Function

Private Function InsertBibliographyLines(ByVal cursor As Range, _
                                         ByVal lines As Collection, _
                                         ByVal firstIndex As Long, _
                                         ByVal lastIndex As Long, _
                                         ByVal pref As Object, _
                                         ByVal separatorBeforeFirst As Boolean, _
                                         ByVal separatorAfterLast As Boolean) As Boolean
    On Error GoTo ErrHandler
    Dim i As Long
    For i = firstIndex To lastIndex
        If separatorBeforeFirst Or i > firstIndex Then
            cursor.InsertAfter vbCr
            cursor.Collapse wdCollapseEnd
        End If

        Dim data As Object
        Dim fld As Field
        Set data = lines(i)
        Set fld = CreateBibliographyFieldAtRange(cursor, data)
        If fld Is Nothing Then Exit Function
        If Not InitializeBibliographyField(fld, data, pref) Then Exit Function
        If FieldIsBibliographyEntry(data) Then
            FieldAddBookmarkToField fld, FieldGetBibliographyBookmarkName(DictKeyString(data, "id"))
        End If
        Set cursor = BibliographyWholeFieldRange(fld)
        cursor.Collapse wdCollapseEnd
    Next i
    If separatorAfterLast Then
        cursor.InsertAfter vbCr
        cursor.Collapse wdCollapseEnd
    End If
    InsertBibliographyLines = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.InsertBibliographyLines"
    InsertBibliographyLines = False
End Function

Private Function InitializeBibliographyField(ByVal fld As Field, _
                                              ByVal data As Object, _
                                              ByVal pref As Object) As Boolean
    On Error GoTo ErrHandler
    If Not FieldWriteData(fld, data) Then Exit Function
    If FieldIsBibliographyTitle(data) Then
        InitializeBibliographyField = FieldRenderStyledFieldWithStyle( _
            fld, DictKeyString(pref, "bibliographyTitleStyle"), wdStyleTypeParagraph, data("content"))
    Else
        InitializeBibliographyField = FieldRenderStyledFieldWithStyle( _
            fld, DictKeyString(pref, "bibliographyEntryStyle"), wdStyleTypeParagraph, data("content"))
    End If
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.InitializeBibliographyField"
    InitializeBibliographyField = False
End Function

Private Function DeleteExistingBibliography(ByVal targetRange As Range) As Boolean
    On Error GoTo ErrHandler
    DeleteExistingBibliography = (FieldDeleteBibliographyFieldsInRange(targetRange) > 0)
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.DeleteExistingBibliography"
    RefreshLogWarn "Failed to delete existing bibliography: " & Err.Description
    DeleteExistingBibliography = False
End Function

Private Function CollectBibliographyFieldsInRange(ByVal targetRange As Range) As Collection
    Set CollectBibliographyFieldsInRange = CollectBibliographyFieldsInRangeCore(targetRange, True)
End Function

' A bibliography line is generated by the style and never edited by hand, so a
' line whose id is missing (its code was broken) or already taken (the user
' pasted one) is not a line at all: delete it and keep going with the rest.
' Deleting moves everything that follows, hence the re-collect; the second pass
' keeps illegal lines as they are, so a failed deletion ends in the downstream id
' guard instead of a wrong diff.
Private Function CollectBibliographyFieldsInRangeCore(ByVal targetRange As Range, _
                                                      ByVal dropIllegal As Boolean) As Collection
    Dim result As Collection
    Set result = New Collection

    Dim seenIds As Object
    Set seenIds = New Dictionary
    Dim illegal As Collection

    Dim fld As Field
    Dim kind As String
    Dim id As String
    For Each fld In targetRange.Fields
        If fld.Type = wdFieldAddin Then
            If FieldParseCode(fld.Code.Text, kind, id) Then
                If kind = FIELD_KIND_BIBLIOGRAPHY Then
                    If Len(id) = 0 Or seenIds.Exists(id) Then
                        If dropIllegal Then
                            If illegal Is Nothing Then Set illegal = New Collection
                            illegal.Add fld
                        Else
                            result.Add fld
                        End If
                    Else
                        seenIds(id) = True
                        result.Add fld
                    End If
                End If
            End If
        End If
    Next fld

    If Not illegal Is Nothing Then
        DeleteBibliographyLines illegal
        Set CollectBibliographyFieldsInRangeCore = CollectBibliographyFieldsInRangeCore(targetRange, False)
        Exit Function
    End If

    Set CollectBibliographyFieldsInRangeCore = result
End Function

' Delete whole lines. The paragraph mark that ends the line belongs to it, so
' the paragraph range is what goes away - deleting the field alone would leave
' an empty line behind.
Private Sub DeleteBibliographyLines(ByVal fields As Collection)
    On Error GoTo ErrHandler

    Dim i As Long
    Dim fld As Field
    Dim lineParagraph As Paragraph
    For i = fields.Count To 1 Step -1
        Set fld = fields(i)
        If fld.Locked Then fld.Locked = False
        Set lineParagraph = fld.Result.Paragraphs(1)
        If Not lineParagraph Is Nothing Then lineParagraph.Range.Delete
    Next i
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.DeleteBibliographyLines"
End Sub

' --- Context collection (shared with the document-items report) ---

' Collect the same contexts /refresh would send, one entry per readable
' in-text or note citation. Used by modDocumentItems; does not contact Zotero.
Public Function RefreshCollectDocumentContexts() As Collection
    On Error GoTo ErrHandler
    Dim contexts As Collection
    Set contexts = New Collection

    Dim pairs As Collection
    Dim fd As Variant
    Dim field As Field
    Dim data As Object
    Dim localJson As String
    Dim context As Object

    Set pairs = FieldCollectIntextCitationFieldsInRange(ActiveDocument.Content)
    For Each fd In pairs
        Set field = fd("field")
        Set data = FieldReadDataText(field, localJson)
        If Not data Is Nothing Then
            Set context = FieldCitationContext(field, data, CStr(fd("id")), "")
            If Not context Is Nothing Then contexts.Add context
        End If
    Next fd

    Set pairs = FieldCollectAllNoteCitations()
    For Each fd In pairs
        Set field = fd("field")
        Set data = FieldReadDataText(field, localJson)
        If Not data Is Nothing Then
            Set context = FieldCitationContext(field, data, CStr(fd("id")), CStr(fd("kind")))
            If Not context Is Nothing Then contexts.Add context
        End If
    Next fd

    Set RefreshCollectDocumentContexts = contexts
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RefreshCollectDocumentContexts"
    Set RefreshCollectDocumentContexts = New Collection
End Function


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
    If Len(respText) = 0 Then
        ' Transport/HTTP failure: prefer the server's error envelope (non-2xx
        ' bodies are preserved by modHttp), then fall back to status/transport.
        RefreshRecordLastRequestFailure
        Exit Function
    End If

    Dim envelope As Object
    Set envelope = JsonParse(respText)
    If envelope Is Nothing Then
        RefreshRecordError "protocol", _
                           RText("msgProtocol", "Cannot parse the refresh response."), _
                           Left$(respText, 500)
        Exit Function
    End If
    If Not EnvelopeOk(envelope) Then
        Dim failureCode As String
        Dim failureMessage As String
        failureCode = "http"
        failureMessage = ""
        If envelope.Exists("error") Then
            If DictIsDictionary(envelope("error")) Then
                failureCode = DictKeyString(envelope("error"), "code")
                failureMessage = DictKeyString(envelope("error"), "message")
            End If
        End If
        If failureCode = "cancelled" Then
            RefreshRecordCancelled
        Else
            If Len(failureMessage) = 0 Then
                failureMessage = RefreshLocalizedFailureMessage(failureCode)
            End If
            RefreshRecordError failureCode, failureMessage, HttpGetLastError()
        End If
        Exit Function
    End If
    If Not DictHasKey(envelope, "data") Then
        RefreshRecordError "protocol", RText("msgProtocol", "Cannot parse the refresh response."), Left$(respText, 500)
        Exit Function
    End If
    If Not DictIsDictionary(envelope("data")) Then
        RefreshRecordError "protocol", RText("msgProtocol", "Cannot parse the refresh response."), Left$(respText, 500)
        Exit Function
    End If

    Dim data As Object
    Set data = envelope("data")
    If Not DictHasKey(data, "citations") Then
        RefreshRecordError "protocol", RText("msgProtocol", "Cannot parse the refresh response."), Left$(respText, 500)
        Exit Function
    End If
    If Not DictHasKey(data, "bibliography") Then
        RefreshRecordError "protocol", RText("msgProtocol", "Cannot parse the refresh response."), Left$(respText, 500)
        Exit Function
    End If
    If Not DictIsCollection(data("citations")) Then
        RefreshRecordError "protocol", RText("msgProtocol", "Cannot parse the refresh response."), Left$(respText, 500)
        Exit Function
    End If
    If Not DictIsCollection(data("bibliography")) Then
        RefreshRecordError "protocol", RText("msgProtocol", "Cannot parse the refresh response."), Left$(respText, 500)
        Exit Function
    End If

    ' Warnings are non-fatal: record them for the front-end/automation and keep
    ' applying the (complete) refresh payload.
    If DictHasKey(data, "warnings") Then
        If DictIsCollection(DictKeyObject(data, "warnings")) Then
            RefreshRecordWarnings DictKeyObject(data, "warnings")
        End If
    End If

    Set RequestRefresh = data
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.RequestRefresh"
    Set RequestRefresh = Nothing
End Function

Private Function EnvelopeOk(ByVal envelope As Object) As Boolean
    On Error GoTo ErrHandler
    If Not envelope.Exists("ok") Then Exit Function
    EnvelopeOk = DictKeyBool(envelope, "ok")
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.EnvelopeOk"
    EnvelopeOk = False
End Function


' --- Context and lookup helpers ---

Private Function FindCitationById(ByVal citationIndex As Object, ByVal citationId As String) As Object
    On Error GoTo ErrHandler

    If citationIndex Is Nothing Then Exit Function
    If citationIndex.Exists(citationId) Then Set FindCitationById = citationIndex(citationId)
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.FindCitationById"
    Set FindCitationById = Nothing
End Function

Private Function BuildCitationResponseIndex(ByVal citations As Collection) As Object
    On Error GoTo ErrHandler

    Dim result As Object
    Set result = New Dictionary

    Dim item As Variant
    For Each item In citations
        If DictIsDictionary(item) Then
            If DictHasKey(item, "id") Then
                Dim citationId As String
                citationId = DictKeyString(item, "id")
                If Len(citationId) > 0 Then Set result(citationId) = item
            End If
        End If
    Next item

    Set BuildCitationResponseIndex = result
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.BuildCitationResponseIndex"
    Set BuildCitationResponseIndex = Nothing
End Function

Private Function SameStyleOptions(ByVal previousStyle As Object, ByVal nextStyle As Object) As Boolean
    On Error GoTo ErrHandler

    Dim hasPrevious As Boolean
    Dim hasNext As Boolean
    hasPrevious = DictKeyIsObject(previousStyle, "options")
    hasNext = DictKeyIsObject(nextStyle, "options")
    If Not hasPrevious And Not hasNext Then
        SameStyleOptions = True
        Exit Function
    End If
    If hasPrevious <> hasNext Then Exit Function

    Dim previousOptions As Object
    Dim nextOptions As Object
    Set previousOptions = DictKeyObject(previousStyle, "options")
    Set nextOptions = DictKeyObject(nextStyle, "options")
    If previousOptions.Count <> nextOptions.Count Then Exit Function

    Dim key As Variant
    For Each key In previousOptions.Keys
        If Not nextOptions.Exists(CStr(key)) Then Exit Function
        If CStr(previousOptions(key)) <> CStr(nextOptions(key)) Then Exit Function
    Next key

    SameStyleOptions = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.SameStyleOptions"
    SameStyleOptions = False
End Function

Private Function SameStyle(ByVal previousStyle As Object, ByVal nextStyle As Object) As Boolean
    On Error GoTo ErrHandler
    If previousStyle Is Nothing Then Exit Function
    If nextStyle Is Nothing Then Exit Function

    SameStyle = (DictKeyString(previousStyle, "id") = DictKeyString(nextStyle, "id") And _
                 DictKeyString(previousStyle, "title") = DictKeyString(nextStyle, "title") And _
                 DictKeyString(previousStyle, "citationType") = DictKeyString(nextStyle, "citationType") And _
                 SameStyleOptions(previousStyle, nextStyle))
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modRefresh.SameStyle"
    SameStyle = False
End Function


' --- Type helpers ---


' --- Local i18n ---

Private Sub EnsureRefreshI10n()
    If m_i18nReady Then Exit Sub

    I10nRegisterTable msoLanguageIDSimplifiedChinese, "refresh", _
        "dialogTitle", "Banyan 刷新", _
        "error", "刷新 Banyan 内容失败：{message}", _
        "progressReason", "正在刷新 Banyan 内容...", _
        "msgTimeout", "刷新等待超时。生成可能仍在 Zotero 中进行，请稍后重试。", _
        "msgNetwork", "无法连接 Zotero。请确认 Zotero 正在运行，然后重试。", _
        "msgBusy", "上一次刷新尚未结束，请稍后重试。", _
        "msgWarningsStatusSuffix", " 个条目不可访问，可在“文档条目检查”中处理。", _
        "msgRateLimit", "请求过于频繁，请稍后重试。", _
        "msgStyle", "样式生成失败。请检查样式脚本，或重新安装内置样式。", _
        "msgInvalidParams", "请求被拒绝。请检查文档与样式状态后重试。", _
        "msgInternal", "Zotero 报告内部错误。请查看 Zotero 调试日志后重试。", _
        "msgNoStyle", "本文档还没有选择引用样式。", _
        "msgProtocol", "无法解析刷新响应。", _
        "msgGeneric", "刷新未完成。", _
        "msgGenericSuggestion", "刷新未完成。请重试；若再次发生，请查看 Zotero 调试日志。"

    I10nRegisterTable msoLanguageIDEnglishUS, "refresh", _
        "dialogTitle", "Banyan Refresh", _
        "error", "Failed to refresh Banyan fields: {message}", _
        "progressReason", "Refreshing Banyan fields...", _
        "msgTimeout", "The refresh is taking longer than the client budget. The generation may still be running in Zotero; wait a moment and retry.", _
        "msgNetwork", "Cannot reach Zotero. Make sure Zotero is running, then retry.", _
        "msgBusy", "Another refresh is still running. Wait a moment and retry.", _
        "msgWarningsStatusSuffix", " inaccessible item(s); use Document Items to review.", _
        "msgRateLimit", "Too many requests. Wait a moment and retry.", _
        "msgStyle", "The style failed to generate. Check the style script or reinstall the built-in style.", _
        "msgInvalidParams", "The request was rejected. Check the document/style state, then retry.", _
        "msgInternal", "Zotero reported an internal error. Check the Zotero debug log, then retry.", _
        "msgNoStyle", "This document has no citation style selected.", _
        "msgProtocol", "Cannot parse the refresh response.", _
        "msgGeneric", "The refresh did not complete.", _
        "msgGenericSuggestion", "The refresh did not complete. Retry; if it happens again, check the Zotero debug log."

    m_i18nReady = True
End Sub

Private Function RText(ByVal key As String, ByVal fallback As String) As String
    EnsureRefreshI10n
    RText = T("refresh." & key, fallback)
End Function
