Attribute VB_Name = "duplicate_selected_to_root"
Option Explicit

' 사용 방법:
' 1. 조립도(.iam)를 연다.
' 2. 바꿀 부품(.ipt) 또는 하위 조립품(.iam) 1개를 선택한다.
' 3. 매크로를 실행한다.
' 4. 현재 파일명을 기본값으로 가진 입력창에서 새 파일명을 입력한다.
' 5. 선택한 파일과 같은 폴더에 새 파일을 복제 생성하고, 선택한 항목만 새 파일로 교체한다.

Public Sub DuplicateSelectedOccurrenceToRoot()
    On Error GoTo HandleRunError

    Dim asmDoc As Inventor.AssemblyDocument
    Set asmDoc = GetActiveAssemblyDocument()

    If asmDoc Is Nothing Then
        MsgBox "조립도(.iam)를 연 상태에서 다시 실행해주세요.", vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    Dim occurrence As Inventor.ComponentOccurrence
    Set occurrence = GetSelectedOccurrence(asmDoc)

    If occurrence Is Nothing Then
        MsgBox "조립도에서 부품 또는 하위 조립품을 1개만 선택해주세요.", vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    Dim sourceDoc As Inventor.Document
    Set sourceDoc = occurrence.Definition.Document

    If sourceDoc Is Nothing Then
        MsgBox "선택한 항목의 문서를 찾을 수 없습니다.", vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    If Not IsSupportedModelDocument(sourceDoc) Then
        MsgBox "이 매크로는 .ipt 와 .iam 파일만 지원합니다.", vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    If sourceDoc.FullFileName = "" Then
        MsgBox "선택한 파일이 아직 저장되지 않았습니다. 먼저 저장 후 다시 실행해주세요.", vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    Dim sourcePath As String
    sourcePath = sourceDoc.FullFileName

    Dim targetFolder As String
    targetFolder = GetFolderPath(sourcePath)

    Dim sourceFileName As String
    sourceFileName = GetFileNameFromPath(sourcePath)

    Dim sourceExt As String
    sourceExt = GetFileExtension(sourcePath)

    Dim requestedName As String
    requestedName = InputBox( _
        "선택 파일: " & sourceFileName & vbCrLf & vbCrLf & _
        "새 파일명을 입력하세요." & vbCrLf & _
        "새 파일은 선택한 파일과 같은 폴더에 생성됩니다.", _
        "선택 부품 새 이름으로 복제", _
        sourceFileName)

    requestedName = Trim$(requestedName)

    If requestedName = "" Then
        Exit Sub
    End If

    Dim normalizedFileName As String
    normalizedFileName = NormalizeRequestedFileName(requestedName, sourceExt)

    If normalizedFileName = "" Then
        MsgBox "파일명에 사용할 수 없는 문자가 있거나 확장자가 다릅니다." & vbCrLf & _
               "같은 확장자의 파일명만 입력해주세요.", vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    Dim targetPath As String
    targetPath = targetFolder & normalizedFileName

    If StrComp(LCase$(targetPath), LCase$(sourcePath), vbTextCompare) = 0 Then
        MsgBox "현재 파일명과 같습니다. 변경할 내용이 없습니다.", vbInformation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    If FileExists(targetPath) Then
        MsgBox "같은 이름의 파일이 이미 대상 폴더에 존재합니다." & vbCrLf & _
               targetPath, vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    If IsFileReadOnly(sourcePath) Then
        MsgBox "원본 파일이 읽기 전용입니다. 읽기 전용을 해제한 뒤 다시 실행해주세요.", vbExclamation, "선택 부품 새 이름으로 복제"
        Exit Sub
    End If

    Call SaveIfDirty(sourceDoc)
    Call SaveIfDirty(asmDoc)

    sourceDoc.SaveAs targetPath, True
    occurrence.Replace targetPath, False

    asmDoc.Update
    Call SaveIfDirty(asmDoc)

    MsgBox "새 파일 생성 및 교체가 완료되었습니다." & vbCrLf & vbCrLf & _
           "원본 유지: " & sourceFileName & vbCrLf & _
           "새 파일: " & normalizedFileName, vbInformation, "선택 부품 새 이름으로 복제"
    Exit Sub

HandleRunError:
    MsgBox "매크로 실행 중 오류가 발생했습니다." & vbCrLf & _
           "오류 번호: " & Err.Number & vbCrLf & _
           "오류 내용: " & Err.Description, vbCritical, "선택 부품 새 이름으로 복제"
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

Private Function GetSelectedOccurrence(ByVal asmDoc As Inventor.AssemblyDocument) As Inventor.ComponentOccurrence
    If asmDoc.SelectSet.Count <> 1 Then
        Exit Function
    End If

    Dim selectedObj As Object
    Set selectedObj = asmDoc.SelectSet.Item(1)

    If TypeOf selectedObj Is Inventor.ComponentOccurrence Then
        Set GetSelectedOccurrence = selectedObj
        Exit Function
    End If

    If TypeOf selectedObj Is Inventor.ComponentOccurrenceProxy Then
        Set GetSelectedOccurrence = selectedObj.NativeObject
    End If
End Function

Private Function IsSupportedModelDocument(ByVal doc As Inventor.Document) As Boolean
    IsSupportedModelDocument = (doc.DocumentType = kPartDocumentObject Or doc.DocumentType = kAssemblyDocumentObject)
End Function

Private Function NormalizeRequestedFileName(ByVal requestedName As String, ByVal requiredExt As String) As String
    Dim invalidChars As Variant
    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    Dim i As Long
    For i = LBound(invalidChars) To UBound(invalidChars)
        If InStr(1, requestedName, CStr(invalidChars(i)), vbBinaryCompare) > 0 Then
            Exit Function
        End If
    Next i

    If Right$(requestedName, 1) = "." Then
        Exit Function
    End If

    Dim requestedExt As String
    requestedExt = ""

    If InStrRev(requestedName, ".") > 0 Then
        requestedExt = Mid$(requestedName, InStrRev(requestedName, "."))
        If StrComp(LCase$(requestedExt), LCase$(requiredExt), vbTextCompare) <> 0 Then
            Exit Function
        End If
    Else
        requestedName = requestedName & requiredExt
    End If

    NormalizeRequestedFileName = requestedName
End Function

Private Function GetFolderPath(ByVal fullPath As String) As String
    GetFolderPath = Left$(fullPath, InStrRev(fullPath, "\"))
End Function

Private Function GetFileExtension(ByVal fullPath As String) As String
    GetFileExtension = Mid$(fullPath, InStrRev(fullPath, "."))
End Function

Private Function GetFileNameFromPath(ByVal fullPath As String) As String
    GetFileNameFromPath = Mid$(fullPath, InStrRev(fullPath, "\") + 1)
End Function

Private Sub SaveIfDirty(ByVal doc As Inventor.Document)
    If doc.Dirty Then
        doc.Save
    End If
End Sub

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