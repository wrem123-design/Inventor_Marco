Attribute VB_Name = "swap_part_number"
Option Explicit

' 사용 방법:
' 1. 조립도(.iam)를 연다.
' 2. 이름을 바꿀 부품 또는 하위 조립품 1개만 선택한다.
' 3. 매크로를 실행한다.
' 4. 바꿀 대상의 끝 3자리 번호를 입력한다. 예: 013
' 5. 현재 선택한 파일과 대상 파일의 실제 파일명을 서로 교환한다.
' 6. 확장자가 같은 파일끼리만 교환한다. (.ipt 는 .ipt 끼리, .iam 은 .iam 끼리)

Public Sub SwapSelectedFileName()
    On Error GoTo HandleRunError

    Dim asmDoc As Inventor.AssemblyDocument
    Set asmDoc = GetActiveAssemblyDocument()

    If asmDoc Is Nothing Then
        MsgBox "조립도(.iam)를 연 상태에서 다시 실행해주세요.", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    Dim sourceDoc As Inventor.Document
    Set sourceDoc = GetSelectedOccurrenceDocument(asmDoc)

    If sourceDoc Is Nothing Then
        MsgBox "조립도에서 부품 또는 하위 조립품을 1개만 선택해주세요.", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    If Not IsSupportedModelDocument(sourceDoc) Then
        MsgBox "이 매크로는 .ipt 와 .iam 파일만 지원합니다.", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    Dim sourcePath As String
    sourcePath = sourceDoc.FullFileName

    If sourcePath = "" Then
        MsgBox "선택한 파일이 아직 저장되지 않았습니다. 먼저 저장 후 다시 실행해주세요.", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    Dim sourceFolder As String
    sourceFolder = GetFolderPath(sourcePath)

    Dim sourceExt As String
    sourceExt = GetFileExtension(sourcePath)

    Dim sourceBaseName As String
    sourceBaseName = GetFileNameWithoutExtension(sourcePath)

    Dim basePrefix As String
    Dim currentSuffix As String
    If Not SplitTrailingSuffix(sourceBaseName, basePrefix, currentSuffix) Then
        MsgBox "파일명 형식이 올바르지 않습니다." & vbCrLf & _
               "예시: S260040-TTC1002-024.ipt", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    Dim requestedSuffix As String
    requestedSuffix = InputBox( _
        "선택한 파일: " & Mid$(sourcePath, InStrRev(sourcePath, "\") + 1) & vbCrLf & vbCrLf & _
        "서로 바꿀 대상의 끝 3자리 번호를 입력하세요." & vbCrLf & _
        "예시: 013", _
        "파일명 서로 바꾸기", _
        currentSuffix)

    requestedSuffix = Trim$(requestedSuffix)

    If requestedSuffix = "" Then
        Exit Sub
    End If

    If Not IsThreeDigitNumber(requestedSuffix) Then
        MsgBox "3자리 숫자만 입력해주세요. 예: 013", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    If requestedSuffix = currentSuffix Then
        MsgBox "현재 번호와 같은 번호입니다. 변경할 내용이 없습니다.", vbInformation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    Dim targetPath As String
    targetPath = sourceFolder & basePrefix & requestedSuffix & sourceExt

    Dim sourceDrawingPath As String
    sourceDrawingPath = sourceFolder & sourceBaseName & ".idw"

    Dim targetDrawingPath As String
    targetDrawingPath = sourceFolder & basePrefix & requestedSuffix & ".idw"

    Dim targetDoc As Inventor.Document
    Set targetDoc = FindReferencedDocumentByPath(asmDoc, targetPath, sourceDoc)

    If targetDoc Is Nothing Then
        MsgBox "현재 조립도에서 대상 파일을 찾지 못했습니다." & vbCrLf & _
               targetPath, vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    If StrComp(LCase$(GetFileExtension(targetDoc.FullFileName)), LCase$(sourceExt), vbTextCompare) <> 0 Then
        MsgBox "같은 확장자끼리만 교환할 수 있습니다." & vbCrLf & _
               "선택 파일: " & sourceExt & vbCrLf & _
               "대상 파일: " & GetFileExtension(targetDoc.FullFileName), vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    If IsFileReadOnly(sourcePath) Or IsFileReadOnly(targetPath) Then
        MsgBox "대상 파일 중 하나가 읽기 전용입니다. 읽기 전용을 해제한 뒤 다시 실행해주세요.", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    If (FileExists(sourceDrawingPath) And IsFileReadOnly(sourceDrawingPath)) Or _
       (FileExists(targetDrawingPath) And IsFileReadOnly(targetDrawingPath)) Then
        MsgBox "연결된 .idw 도면 파일 중 하나가 읽기 전용입니다. 읽기 전용을 해제한 뒤 다시 실행해주세요.", vbExclamation, "파일명 서로 바꾸기"
        Exit Sub
    End If

    Call SaveIfDirty(asmDoc)
    Call SaveIfDirty(sourceDoc)
    Call SaveIfDirty(targetDoc)

    Dim tempPath As String
    tempPath = BuildTemporarySwapPath(sourceFolder, sourceExt)

    Call SwapDocumentFileNames(sourceDoc, targetDoc, sourcePath, targetPath, tempPath)
    Call SwapRelatedDrawingFiles(sourceDrawingPath, targetDrawingPath, sourcePath, targetPath)

    asmDoc.Update
    Call SaveIfDirty(asmDoc)

    MsgBox "파일명 교환이 완료되었습니다." & vbCrLf & vbCrLf & _
           Mid$(sourcePath, InStrRev(sourcePath, "\") + 1) & vbCrLf & _
           "<->" & vbCrLf & _
           Mid$(targetPath, InStrRev(targetPath, "\") + 1), vbInformation, "파일명 서로 바꾸기"
    Exit Sub

HandleRunError:
    MsgBox "매크로 실행 중 오류가 발생했습니다." & vbCrLf & _
           "오류 번호: " & Err.Number & vbCrLf & _
           "오류 내용: " & Err.Description, vbCritical, "파일명 서로 바꾸기"
End Sub

Private Function GetActiveAssemblyDocument() As Inventor.AssemblyDocument
    If ThisApplication.ActiveDocument Is Nothing Then
        Exit Function
    End If

    If ThisApplication.ActiveDocument.DocumentType <> kAssemblyDocumentObject Then
        Exit Function
    End If

    Set GetActiveAssemblyDocument = ThisApplication.ActiveDocument
End Function

Private Function GetSelectedOccurrenceDocument(ByVal asmDoc As Inventor.AssemblyDocument) As Inventor.Document
    If asmDoc.SelectSet.Count <> 1 Then
        Exit Function
    End If

    Dim selectedObj As Object
    Set selectedObj = asmDoc.SelectSet.Item(1)

    On Error Resume Next

    If TypeOf selectedObj Is Inventor.ComponentOccurrence Then
        Set GetSelectedOccurrenceDocument = selectedObj.Definition.Document
    ElseIf TypeOf selectedObj Is Inventor.ComponentOccurrenceProxy Then
        Set GetSelectedOccurrenceDocument = selectedObj.Definition.Document
    End If

    On Error GoTo 0
End Function

Private Function IsSupportedModelDocument(ByVal doc As Inventor.Document) As Boolean
    IsSupportedModelDocument = (doc.DocumentType = kPartDocumentObject Or doc.DocumentType = kAssemblyDocumentObject)
End Function

Private Function SplitTrailingSuffix(ByVal baseName As String, ByRef prefix As String, ByRef suffix As String) As Boolean
    Dim dashPos As Long
    dashPos = InStrRev(baseName, "-")

    If dashPos <= 0 Then
        SplitTrailingSuffix = False
        Exit Function
    End If

    prefix = Left$(baseName, dashPos)
    suffix = Mid$(baseName, dashPos + 1)
    SplitTrailingSuffix = IsThreeDigitNumber(suffix)
End Function

Private Function IsThreeDigitNumber(ByVal value As String) As Boolean
    If Len(value) <> 3 Then
        Exit Function
    End If

    IsThreeDigitNumber = (value Like "###")
End Function

Private Function FindReferencedDocumentByPath(ByVal asmDoc As Inventor.AssemblyDocument, ByVal wantedPath As String, ByVal excludeDoc As Inventor.Document) As Inventor.Document
    Dim refDoc As Inventor.Document
    Dim excludeKey As String

    excludeKey = LCase$(excludeDoc.FullFileName)

    For Each refDoc In asmDoc.AllReferencedDocuments
        If LCase$(refDoc.FullFileName) <> excludeKey Then
            If StrComp(LCase$(refDoc.FullFileName), LCase$(wantedPath), vbTextCompare) = 0 Then
                Set FindReferencedDocumentByPath = refDoc
                Exit Function
            End If
        End If
    Next refDoc
End Function

Private Sub SwapDocumentFileNames(ByVal sourceDoc As Inventor.Document, ByVal targetDoc As Inventor.Document, ByVal sourcePath As String, ByVal targetPath As String, ByVal tempPath As String)
    sourceDoc.SaveAs tempPath, False
    targetDoc.SaveAs sourcePath, False
    sourceDoc.SaveAs targetPath, False
End Sub

Private Sub SwapRelatedDrawingFiles(ByVal sourceDrawingPath As String, ByVal targetDrawingPath As String, ByVal sourceModelPath As String, ByVal targetModelPath As String)
    Dim sourceExists As Boolean
    sourceExists = FileExists(sourceDrawingPath)

    Dim targetExists As Boolean
    targetExists = FileExists(targetDrawingPath)

    If Not sourceExists And Not targetExists Then
        Exit Sub
    End If

    Dim sourceDrawingDoc As Inventor.DrawingDocument
    Dim targetDrawingDoc As Inventor.DrawingDocument

    If sourceExists Then
        Set sourceDrawingDoc = OpenDrawingDocument(sourceDrawingPath)
        Call ReplaceDrawingModelReference(sourceDrawingDoc, sourceModelPath, targetModelPath)
    End If

    If targetExists Then
        Set targetDrawingDoc = OpenDrawingDocument(targetDrawingPath)
        Call ReplaceDrawingModelReference(targetDrawingDoc, targetModelPath, sourceModelPath)
    End If

    Dim tempDrawingPath As String

    If sourceExists And targetExists Then
        tempDrawingPath = BuildTemporarySwapPath(GetFolderPath(sourceDrawingPath), ".idw")
        sourceDrawingDoc.SaveAs tempDrawingPath, False
        targetDrawingDoc.SaveAs sourceDrawingPath, False
        sourceDrawingDoc.SaveAs targetDrawingPath, False
    ElseIf sourceExists Then
        sourceDrawingDoc.SaveAs targetDrawingPath, False
    ElseIf targetExists Then
        targetDrawingDoc.SaveAs sourceDrawingPath, False
    End If
End Sub

Private Sub ReplaceDrawingModelReference(ByVal drawDoc As Inventor.DrawingDocument, ByVal oldModelPath As String, ByVal newModelPath As String)
    Dim refFile As Inventor.FileDescriptor

    For Each refFile In drawDoc.File.ReferencedFileDescriptors
        If StrComp(LCase$(refFile.FullFileName), LCase$(oldModelPath), vbTextCompare) = 0 Then
            refFile.ReplaceReference newModelPath
        End If
    Next refFile

    drawDoc.Update
    Call SaveIfDirty(drawDoc)
End Sub

Private Function OpenDrawingDocument(ByVal fullPath As String) As Inventor.DrawingDocument
    Dim openDoc As Inventor.Document
    Set openDoc = GetOpenDocumentByPath(fullPath)

    If openDoc Is Nothing Then
        Set openDoc = ThisApplication.Documents.Open(fullPath, False)
    End If

    Set OpenDrawingDocument = openDoc
End Function

Private Function GetOpenDocumentByPath(ByVal fullPath As String) As Inventor.Document
    Dim doc As Inventor.Document

    For Each doc In ThisApplication.Documents
        If StrComp(LCase$(doc.FullFileName), LCase$(fullPath), vbTextCompare) = 0 Then
            Set GetOpenDocumentByPath = doc
            Exit Function
        End If
    Next doc
End Function

Private Sub SaveIfDirty(ByVal doc As Inventor.Document)
    If doc.Dirty Then
        doc.Save
    End If
End Sub

Private Function GetFolderPath(ByVal fullPath As String) As String
    GetFolderPath = Left$(fullPath, InStrRev(fullPath, "\"))
End Function

Private Function GetFileExtension(ByVal fullPath As String) As String
    GetFileExtension = Mid$(fullPath, InStrRev(fullPath, "."))
End Function

Private Function GetFileNameWithoutExtension(ByVal fullPath As String) As String
    Dim fileNameOnly As String
    fileNameOnly = Mid$(fullPath, InStrRev(fullPath, "\") + 1)
    GetFileNameWithoutExtension = Left$(fileNameOnly, InStrRev(fileNameOnly, ".") - 1)
End Function

Private Function BuildTemporarySwapPath(ByVal folderPath As String, ByVal extensionText As String) As String
    Randomize

    Dim tempPath As String
    tempPath = folderPath & "__swap_tmp_" & Format$(Now, "yymmdd_hhnnss") & extensionText

    Do While Len(Dir$(tempPath)) > 0
        tempPath = folderPath & "__swap_tmp_" & Format$(Now, "yymmdd_hhnnss") & "_" & CStr(Int(Rnd() * 1000)) & extensionText
    Loop

    BuildTemporarySwapPath = tempPath
End Function

Private Function IsFileReadOnly(ByVal fullPath As String) As Boolean
    If Len(Dir$(fullPath)) = 0 Then
        IsFileReadOnly = True
        Exit Function
    End If

    IsFileReadOnly = ((GetAttr(fullPath) And vbReadOnly) = vbReadOnly)
End Function

Private Function FileExists(ByVal fullPath As String) As Boolean
    FileExists = (Len(Dir$(fullPath)) > 0)
End Function

