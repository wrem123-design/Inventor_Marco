Attribute VB_Name = "idw_Print"
Sub 열려있는_모든도면_전체인쇄()
    ' 현재 인벤터에 열려있는 모든 문서를 하나씩 확인하기 위한 변수
    Dim oDoc As Document
    Dim idwDocs As Collection
    Dim answer As VbMsgBoxResult
    Dim i As Long
    
    Set idwDocs = New Collection
    
    ' 열려있는 문서 중 .idw만 수집
    For Each oDoc In ThisApplication.Documents
        If oDoc.DocumentType = kDrawingDocumentObject Then
            If Len(oDoc.FullFileName) >= 4 Then
                If LCase(Right(oDoc.FullFileName, 4)) = ".idw" Then
                    idwDocs.Add oDoc
                End If
            End If
        End If
    Next
    
    If idwDocs.Count = 0 Then
        MsgBox "현재 열려있는 .idw 문서가 없습니다.", vbInformation
        Exit Sub
    End If
    
    answer = MsgBox("현재 열려있는 문서는 총 " & idwDocs.Count & "개입니다. 출력하시겠습니까?", vbQuestion + vbYesNo, "출력 확인")
    If answer <> vbYes Then Exit Sub
    
    ' 확인 후 .idw 문서만 출력
    For i = 1 To idwDocs.Count
        Set oDoc = idwDocs(i)
        
        Dim oPrintMgr As PrintManager
        Set oPrintMgr = oDoc.PrintManager
        
        oPrintMgr.PrintRange = kPrintAllSheets
        oPrintMgr.SubmitPrint
    Next i
    
    MsgBox "열려있는 .idw 문서 인쇄 완료!", vbInformation
End Sub
