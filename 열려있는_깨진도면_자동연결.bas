Attribute VB_Name = "IDW_IPT_LINK"
Dim 실패목록 As Collection
Dim 성공수 As Long
Dim 실패수 As Long
Dim 불필요수 As Long

Sub 도면모형파일연결()
    Dim 현재문서 As Inventor.Document
    
    ' 초기화
    Set 실패목록 = New Collection
    성공수 = 0
    실패수 = 0
    불필요수 = 0
    
    For Each 현재문서 In ThisApplication.Documents
        If TypeOf 현재문서 Is Inventor.DrawingDocument Then
            Call ReplaceIDWref(현재문서)
        End If
    Next

    Call 결과팝업
End Sub

Private Sub ReplaceIDWref(ByRef 도면파일 As Inventor.DrawingDocument)
    On Error GoTo 핸들러
    
    Dim 타겟위치 As String
    Dim 파일이름 As String
    Dim 참조파일 As Inventor.FileDescriptor
    Dim 참조이름 As String
    Dim 최종경로 As String
    
    파일이름 = 도면파일.FullFileName
    타겟위치 = Left(파일이름, InStrRev(파일이름, "\"))
    파일이름 = 이름추출(파일이름)
    
    참조이름 = 타겟위치 & 파일이름

    Set 참조파일 = 도면파일.file.ReferencedFileDescriptors(1)
    
    최종경로 = Left(참조이름, Len(참조이름) - 3) & Right(참조파일.FullFileName, 3)
    
    ' 파일이 존재하는지 체크
    If Dir(최종경로) = "" Then
        실패목록.Add 도면파일.DisplayName
        실패수 = 실패수 + 1
        Exit Sub
    End If

    ' 이미 올바른 파일을 참조 중인지 체크
    If LCase(참조파일.FullFileName) = LCase(최종경로) Then
        불필요수 = 불필요수 + 1
        Exit Sub
    End If

    ' 변경 수행
    Call 참조파일.ReplaceReference(최종경로)
    도면파일.Update
    성공수 = 성공수 + 1
    Exit Sub

핸들러:
    실패수 = 실패수 + 1
    실패목록.Add 도면파일.DisplayName
End Sub

Private Function 이름추출(풀네임 As String) As String
    이름추출 = Right(풀네임, Len(풀네임) - InStrRev(풀네임, "\"))
End Function

Private Sub 결과팝업()
    Dim msg As String
    Dim i As Variant

    msg = "# IDW 참조 파일 처리 결과" & vbCrLf & vbCrLf & _
          "# 성공 : " & 성공수 & "개" & vbCrLf & _
          "# 불필요(이미 정상 연결) : " & 불필요수 & "개" & vbCrLf & _
          "# 실패 : " & 실패수 & "개" & vbCrLf & vbCrLf
    
    If 실패수 > 0 Then
        msg = msg & "# 실패한 파일 목록:" & vbCrLf
        For Each i In 실패목록
            msg = msg & "- " & i & vbCrLf
        Next
    End If

    MsgBox msg, vbInformation
End Sub




