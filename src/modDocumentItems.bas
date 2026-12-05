Option Explicit

' ============================================================================
' Module  : modDocumentItems
' Purpose : Open the plugin-owned (Zotero) document-items repair dialog and
'           apply its action list to the document. Mode B from the design:
'           the word processor waits for the dialog, then writes decisions/
'           relinks fields immediately; field data remains the durable source.
'
' Dependencies : modHttp, modJson, modDict, modRefresh, modField,
'                modDiagnostics, modI10n.
' ============================================================================

Private m_i10nReady As Boolean


' --- Ribbon action -----------------------------------------------------------

Public Sub DocumentItemsAction()
    On Error GoTo ErrHandler
    EnsureDocumentItemsI10n

    Dim contexts As Collection
    Set contexts = RefreshCollectDocumentContexts()
    If contexts Is Nothing Or contexts.Count = 0 Then
        DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                              DText("empty", "No Banyan citations were found in this document."), "", vbInformation
        Exit Sub
    End If

    Dim body As Object
    Set body = New Dictionary
    body("documentId") = GetDocumentId()
    Set body("contexts") = contexts

    Application.StatusBar = DText("waiting", "Waiting for the Banyan document-items dialog...")
    DoEvents
    Dim respText As String
    respText = HttpPost(HttpBuildUrl("document-items/repair"), JsonStringify(body), Empty, 1800000)
    Application.StatusBar = False
    If Len(respText) = 0 Then
        If HttpGetLastErrorKind() = "timeout" Then
            DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                                  DText("dialogTimeout", "The document-items dialog did not finish in time. Close it and retry; your choices were not applied."), _
                                  HttpGetLastError(), vbExclamation
        Else
            ReportDocumentItemsHttpFailure respText
        End If
        Exit Sub
    End If

    Dim data As Object
    Set data = DocumentItemsResponseData(respText)
    If data Is Nothing Then
        DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                              DText("protocol", "Cannot parse the dialog result."), _
                              Left$(respText, 500), vbExclamation
        Exit Sub
    End If

    Dim actions As Object
    Set actions = DictKeyObject(data, "actions")
    If DictIsCollection(actions) Then
        DocumentItemsApplyActions actions, contexts
    End If
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    DiagnosticsReraiseIfDev "modDocumentItems.DocumentItemsAction"
    DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                          DText("failed", "Could not check document items."), _
                          DiagnosticErrorText(Err.Number, Err.Source, Err.Description, Erl), _
                          vbExclamation
End Sub


' --- Apply the dialog actions -------------------------------------------------

Private Sub DocumentItemsApplyActions(ByVal actions As Collection, ByVal contexts As Collection)
    On Error GoTo ErrHandler

    Dim importUris As Collection
    Set importUris = New Collection
    Dim changed As Boolean
    Dim action As Object
    Dim kind As String
    Dim uri As String

    For Each action In actions
        kind = DictKeyString(action, "kind")
        If kind = "document-only" Then
            uri = DictKeyString(action, "uri")
            If Len(uri) > 0 Then
                DocumentItemsWriteDecision uri, "document-only"
                changed = True
            End If
        ElseIf kind = "import" Then
            Dim uris As Object
            Set uris = DictKeyObject(action, "uris")
            If DictIsCollection(uris) Then
                Dim one As Variant
                For Each one In uris
                    If Len(CStr(one)) > 0 Then importUris.Add CStr(one)
                Next one
            End If
        End If
    Next action
    If importUris.Count > 0 Then
        If DocumentItemsImportUris(importUris, contexts) Then changed = True
    End If
    If Not changed Then Exit Sub

    ' The dialog is the explicit user repair action; run the normal refresh so
    ' failures are visible and warnings reach the status bar.
    RefreshAction
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    DiagnosticsReraiseIfDev "modDocumentItems.DocumentItemsApplyActions"
    DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                          DText("failed", "Could not apply document item changes."), _
                          DiagnosticErrorText(Err.Number, Err.Source, Err.Description, Erl), _
                          vbExclamation
End Sub


Private Function DocumentItemsImportUris(ByVal uris As Collection, ByVal contexts As Collection) As Boolean
    On Error GoTo ErrHandler
    Dim body As Object
    Set body = New Dictionary
    body("documentId") = GetDocumentId()
    Set body("contexts") = contexts
    Set body("uris") = uris

    Dim respText As String
    respText = HttpPost(HttpBuildUrl("document-items/import"), JsonStringify(body))
    If Len(respText) = 0 Then
        If HttpGetLastErrorKind() = "timeout" Then
            DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                                  DText("dialogTimeout", "The document-items dialog did not finish in time. Close it and retry; your choices were not applied."), _
                                  HttpGetLastError(), vbExclamation
        Else
            ReportDocumentItemsHttpFailure respText
        End If
        Exit Sub
    End If

    Dim data As Object
    Set data = DocumentItemsResponseData(respText)
    If data Is Nothing Then
        DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                              DText("protocol", "Cannot parse the import result."), _
                              Left$(respText, 500), vbExclamation
        Exit Sub
    End If

    Dim imported As Object
    Set imported = DictKeyObject(data, "imported")
    If Not DictIsCollection(imported) Then Exit Sub

    Dim mapping As Object
    Set mapping = New Dictionary
    Dim row As Object
    For Each row In imported
        Dim oldUri As String
        oldUri = DictKeyString(row, "oldUri")
        If Len(oldUri) > 0 Then Set mapping(oldUri) = row
    Next row

    If mapping.Count = 0 Then
        DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                              DText("nothingImported", "No item could be imported."), "", vbInformation
        Exit Function
    End If
    DocumentItemsRelinkFields mapping
    DocumentItemsImportUris = True
    Exit Function

ErrHandler:
    DiagnosticsReraiseIfDev "modDocumentItems.DocumentItemsImportUris"
End Function


' --- Field rewriting ----------------------------------------------------------

Private Sub DocumentItemsRelinkFields(ByVal imported As Object)
    On Error GoTo ErrHandler
    If imported Is Nothing Then Exit Sub

    Dim pairs As Collection
    FieldBeginBatchUpdate
    Set pairs = FieldCollectIntextCitationFieldsInRange(ActiveDocument.Content)
    DocumentItemsRelinkPairs pairs, imported
    Set pairs = FieldCollectAllNoteCitations()
    DocumentItemsRelinkPairs pairs, imported
    FieldEndBatchUpdate
    Exit Sub

ErrHandler:
    On Error Resume Next
    FieldEndBatchUpdate
    On Error GoTo 0
    DiagnosticsReraiseIfDev "modDocumentItems.DocumentItemsRelinkFields"
End Sub


Private Sub DocumentItemsRelinkPairs(ByVal pairs As Collection, ByVal imported As Object)
    On Error GoTo ErrHandler
    If pairs Is Nothing Then Exit Sub

    Dim fd As Variant
    Dim field As Field
    Dim data As Object
    Dim source As Object
    Dim cites As Variant
    Dim cite As Object
    Dim item As Object
    Dim uri As String
    Dim row As Object
    Dim changed As Boolean
    Dim localJson As String

    For Each fd In pairs
        Set field = fd("field")
        Set data = FieldReadDataText(field, localJson)
        If Not data Is Nothing Then
            Set source = DictKeyObject(data, "source")
            If Not source Is Nothing Then
                Set cites = DictKeyObject(source, "cites")
                If DictIsCollection(cites) Then
                    changed = False
                    For Each cite In cites
                        Set item = DictKeyObject(cite, "item")
                        If Not item Is Nothing Then
                            uri = DictKeyString(item, "z:uri")
                            If Len(uri) > 0 Then
                                If imported.Exists(uri) Then
                                    Set row = imported(uri)
                                    ' Restore keeps the URI: write only a changed identity.
                                    If DictKeyString(row, "newUri") <> uri Then
                                        item("z:uri") = DictKeyString(row, "newUri")
                                        item("id") = CStr(DictKeyString(row, "itemId"))
                                        changed = True
                                    End If
                                End If
                            End If
                        End If
                    Next cite
                    If changed Then field.Data = JsonStringify(data)
                End If
            End If
        End If
    Next fd
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modDocumentItems.DocumentItemsRelinkPairs"
End Sub


' --- Decision persistence -----------------------------------------------------

Private Sub DocumentItemsWriteDecision(ByVal uri As String, _
                                       ByVal decision As String)
    On Error GoTo ErrHandler
    Dim pairs As Collection
    FieldBeginBatchUpdate
    Set pairs = FieldCollectIntextCitationFieldsInRange(ActiveDocument.Content)
    DocumentItemsWriteDecisionPairs pairs, uri, decision
    Set pairs = FieldCollectAllNoteCitations()
    DocumentItemsWriteDecisionPairs pairs, uri, decision
    FieldEndBatchUpdate
    Exit Sub

ErrHandler:
    On Error Resume Next
    FieldEndBatchUpdate
    On Error GoTo 0
    DiagnosticsReraiseIfDev "modDocumentItems.DocumentItemsWriteDecision"
End Sub


Private Sub DocumentItemsWriteDecisionPairs(ByVal pairs As Collection, _
                                            ByVal uri As String, _
                                            ByVal decision As String)
    On Error GoTo ErrHandler
    If pairs Is Nothing Then Exit Sub

    Dim fd As Variant
    Dim field As Field
    Dim data As Object
    Dim source As Object
    Dim decisions As Object
    Dim cites As Variant
    Dim cite As Object
    Dim item As Object
    Dim localJson As String
    Dim changed As Boolean

    For Each fd In pairs
        Set field = fd("field")
        Set data = FieldReadDataText(field, localJson)
        If Not data Is Nothing Then
            Set source = DictKeyObject(data, "source")
            If Not source Is Nothing Then
                Set cites = DictKeyObject(source, "cites")
                If DictIsCollection(cites) Then
                    changed = False
                    For Each cite In cites
                        Set item = DictKeyObject(cite, "item")
                        If Not item Is Nothing Then
                            If DictKeyString(item, "z:uri") = uri Then changed = True
                        End If
                    Next cite
                    If changed Then
                        Set decisions = DictKeyObject(source, "decisions")
                            If Not DictIsDictionary(decisions) Then
                                Set decisions = New Dictionary
                                Set source("decisions") = decisions
                            End If
                            decisions(uri) = decision
                        field.Data = JsonStringify(data)
                    End If
                End If
            End If
        End If
    Next fd
    Exit Sub

ErrHandler:
    DiagnosticsReraiseIfDev "modDocumentItems.DocumentItemsWriteDecisionPairs"
End Sub


' --- Helpers ------------------------------------------------------------------

Private Sub ReportDocumentItemsHttpFailure(ByVal respText As String)
    Dim parsed As Object
    Set parsed = RefreshParseErrorResponse(HttpGetLastErrorBody())
    If Not parsed Is Nothing Then
        DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                              DictKeyString(parsed, "message"), HttpGetLastError(), vbExclamation
    ElseIf HttpGetLastErrorStatus() > 0 Then
        DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                              DText("requestFailed", "Zotero rejected the document-items request."), _
                              HttpGetLastError(), vbExclamation
    Else
        DiagnosticShowMessage DText("title", "Banyan - Document Items"), _
                              DText("network", "Could not connect to Zotero."), HttpGetLastError(), vbExclamation
    End If
End Sub

Private Function DocumentItemsResponseData(ByVal respText As String) As Object
    Dim envelope As Object
    Set envelope = JsonParse(respText)
    If envelope Is Nothing Then Exit Function
    If Not DictKeyBool(envelope, "ok") Then Exit Function
    Set DocumentItemsResponseData = DictKeyObject(envelope, "data")
End Function

Private Function DText(ByVal key As String, ByVal fallback As String) As String
    EnsureDocumentItemsI10n
    DText = T("documentItems." & key, fallback)
End Function

Private Sub EnsureDocumentItemsI10n()
    If m_i10nReady Then Exit Sub
    I10nRegisterTable msoLanguageIDSimplifiedChinese, "documentItems", _
        "title", "Banyan - 文档条目检查", _
        "empty", "文档中没有 Banyan 引注。", _
        "waiting", "等待 Banyan 文档条目对话框…", _
        "network", "无法连接 Zotero。", _
        "requestFailed", "Zotero 拒绝了请求。", _
        "protocol", "无法解析对话框结果。", _
        "failed", "文档条目操作失败。", _
        "dialogTimeout", "文档条目对话框未在限定时间内完成。请关闭后重试；刚才的选择没有生效。", _
        "nothingImported", "没有可导入的条目。", _
        "nothingImported", "没有可导入的跨库条目。"
    I10nRegisterTable msoLanguageIDEnglishUS, "documentItems", _
        "title", "Banyan - Document Items", _
        "empty", "No Banyan citations were found in this document.", _
        "waiting", "Waiting for the Banyan document-items dialog...", _
        "network", "Could not connect to Zotero.", _
        "requestFailed", "Zotero rejected the request.", _
        "protocol", "Cannot parse the dialog result.", _
        "failed", "Could not check document items.", _
        "dialogTimeout", "The document-items dialog did not finish in time. Close it and retry; your choices were not applied.", _
        "nothingImported", "No item could be imported."
    m_i10nReady = True
End Sub
