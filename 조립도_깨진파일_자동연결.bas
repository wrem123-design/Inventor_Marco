Attribute VB_Name = "auto_file_connect_v2"
' auto_file_connect_v2
' 규칙 요약:
' 1. 현재 열린 조립도(.iam)와 같은 폴더의 .ipt / .iam 파일만 연결 대상으로 사용한다.
' 2. 먼저 같은 이름, 미러 대응 이름, 파일명 마지막 "-" 뒤 3자리 코드(예: 042, C01, F02_MIR) 순으로 자동 연결을 시도한다.
' 3. 후보가 여러 개면 "확장자 일치 + _MIR 일치" -> "확장자 일치" -> "_MIR 일치" 순으로 우선 선택한다.
' 4. 연결된 하위 조립도(.iam)가 있으면 자동으로 열어서 같은 규칙으로 재귀 처리한다.
' 5. 자동 연결 후에도 남은 미연결 항목은 같은 폴더 안의 같은 확장자 후보만 추천한다.
' 6. 파일명에 ";"가 들어간 구매품은 수동 추천 대상에서 제외한다.
' 7. 수동 추천 팝업에서 번호를 입력하면 연결, 0은 건너뜀, 취소/빈값은 수동 추천 종료이다.

Sub auto_file_connect_v2()
    On Error GoTo 실행오류
    
    Dim invApp As Inventor.Application
    Set invApp = ThisApplication
    
    If invApp.ActiveDocument Is Nothing Or invApp.ActiveDocument.DocumentType <> kAssemblyDocumentObject Then
        MsgBox "조립 파일(.iam)을 열고 실행해주세요.", vbExclamation, "오류"
        Exit Sub
    End If
    
    Dim doc As AssemblyDocument
    Set doc = invApp.ActiveDocument
    
    Dim visitedDocs As Object
    Set visitedDocs = CreateObject("Scripting.Dictionary")
    
    Dim usedResolvedTargets As Object
    Set usedResolvedTargets = CreateObject("Scripting.Dictionary")
    
    Dim unresolvedRefs As Collection
    Set unresolvedRefs = New Collection
    
    Dim autoCounter As Long
    Dim manualCounter As Long
    Dim processedAssemblies As Long
    Dim openedAssemblies As Long
    Dim skippedPurchaseCount As Long
    Dim logText As String
    
    autoCounter = 0
    manualCounter = 0
    processedAssemblies = 0
    openedAssemblies = 0
    skippedPurchaseCount = 0
    logText = "--- 재연결 로그 ---" & vbCrLf
    
    Call ProcessAssemblyRecursive(invApp, doc, visitedDocs, unresolvedRefs, usedResolvedTargets, autoCounter, processedAssemblies, openedAssemblies, skippedPurchaseCount, logText)
    manualCounter = ResolveUnresolvedReferences(unresolvedRefs, usedResolvedTargets, logText)
    
    doc.Update
    
    MsgBox BuildResultMessage(autoCounter, manualCounter, processedAssemblies, openedAssemblies, skippedPurchaseCount, unresolvedRefs.Count, logText), vbInformation, "작업 완료"
    Exit Sub
    
실행오류:
    MsgBox "매크로 실행 중 오류가 발생했습니다." & vbCrLf & _
           "오류번호: " & Err.Number & vbCrLf & _
           "오류내용: " & Err.Description, vbCritical, "실행 오류"
End Sub

Private Sub ProcessAssemblyRecursive(ByVal invApp As Inventor.Application, ByVal doc As AssemblyDocument, ByVal visitedDocs As Object, ByVal unresolvedRefs As Collection, ByVal usedResolvedTargets As Object, ByRef autoCounter As Long, ByRef processedAssemblies As Long, ByRef openedAssemblies As Long, ByRef skippedPurchaseCount As Long, ByRef logText As String)
    On Error GoTo 처리오류
    
    Dim docKey As String
    docKey = LCase(doc.FullFileName)
    
    If visitedDocs.Exists(docKey) Then
        Exit Sub
    End If
    
    visitedDocs.Add docKey, True
    processedAssemblies = processedAssemblies + 1
    
    Dim docPath As String
    docPath = Left(doc.FullFileName, InStrRev(doc.FullFileName, "\"))
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim folder As Object
    Set folder = fso.GetFolder(docPath)
    
    Dim refFile As FileDescriptor
    For Each refFile In doc.File.ReferencedFileDescriptors
        If refFile.ReferenceMissing Then
            If Not TryReconnectReference(folder, refFile, usedResolvedTargets, autoCounter, logText) Then
                Call RegisterUnresolvedReference(doc, folder.Path, refFile, unresolvedRefs, skippedPurchaseCount, logText)
            End If
        End If
    Next refFile
    
    doc.Update
    
    For Each refFile In doc.File.ReferencedFileDescriptors
        If Not refFile.ReferenceMissing Then
            If LCase(Right(refFile.FullFileName, 4)) = ".iam" Then
                Dim childDoc As AssemblyDocument
                Set childDoc = GetOrOpenAssemblyDocument(invApp, refFile.FullFileName, openedAssemblies, logText)
                
                If Not childDoc Is Nothing Then
                    Call ProcessAssemblyRecursive(invApp, childDoc, visitedDocs, unresolvedRefs, usedResolvedTargets, autoCounter, processedAssemblies, openedAssemblies, skippedPurchaseCount, logText)
                End If
            End If
        End If
    Next refFile
    
    Exit Sub
    
처리오류:
    logText = logText & "오류: " & doc.DisplayName & " 처리 중 오류 발생 (" & Err.Number & " - " & Err.Description & ")" & vbCrLf
    Err.Clear
End Sub

Private Function TryReconnectReference(ByVal folder As Object, ByVal refFile As FileDescriptor, ByVal usedResolvedTargets As Object, ByRef autoCounter As Long, ByRef logText As String) As Boolean
    Dim oldFullPath As String
    oldFullPath = refFile.FullFileName
    
    Dim oldFileName As String
    oldFileName = Mid(oldFullPath, InStrRev(oldFullPath, "\") + 1)
    
    Dim oldFileExt As String
    oldFileExt = LCase(Right(oldFileName, 4))
    
    If oldFileExt <> ".ipt" And oldFileExt <> ".iam" Then
        TryReconnectReference = False
        Exit Function
    End If
    
    Dim oldSuffix As String
    Dim oldIsMirror As Boolean
    
    If Not TryGetSuffixInfo(oldFileName, oldSuffix, oldIsMirror) Then
        TryReconnectReference = False
        Exit Function
    End If
    
    Dim bestMatch As String
    bestMatch = FindFilePathByName(folder, oldFileName)
    
    If bestMatch = "" And oldIsMirror Then
        bestMatch = FindRenamedMirrorMatch(folder, oldFileName, oldFileExt)
    End If
    
    Dim matchingFiles As Collection
    Set matchingFiles = FindMatchingFiles(folder, oldSuffix)
    
    If bestMatch = "" Then
        bestMatch = SelectBestMatch(matchingFiles, oldFileExt, oldIsMirror)
    End If
    
    If bestMatch <> "" Then
        On Error Resume Next
        refFile.ReplaceReference bestMatch
        
        If Err.Number = 0 Then
            autoCounter = autoCounter + 1
            usedResolvedTargets(LCase(bestMatch)) = True
            
            Dim bestMatchFileName As String
            bestMatchFileName = Mid(bestMatch, InStrRev(bestMatch, "\") + 1)
            
            logText = logText & "자동연결 성공: " & oldFileName & " -> " & bestMatchFileName
            If matchingFiles.Count > 1 Then
                logText = logText & " (후보 " & matchingFiles.Count & "개 중 선택)"
            End If
            logText = logText & vbCrLf
            
            TryReconnectReference = True
        Else
            Dim errorFileName As String
            errorFileName = Mid(bestMatch, InStrRev(bestMatch, "\") + 1)
            logText = logText & "자동연결 실패: " & errorFileName & " 파일 참조 중 오류 발생" & vbCrLf
            TryReconnectReference = False
        End If
        
        Err.Clear
        On Error GoTo 0
    Else
        logText = logText & "자동연결 후보 없음: " & oldFileName & vbCrLf
        TryReconnectReference = False
    End If
End Function

Private Sub RegisterUnresolvedReference(ByVal doc As AssemblyDocument, ByVal folderPath As String, ByVal refFile As FileDescriptor, ByVal unresolvedRefs As Collection, ByRef skippedPurchaseCount As Long, ByRef logText As String)
    Dim oldFileName As String
    oldFileName = Mid(refFile.FullFileName, InStrRev(refFile.FullFileName, "\") + 1)
    
    If IsPurchaseFileName(oldFileName) Then
        skippedPurchaseCount = skippedPurchaseCount + 1
        logText = logText & "수동추천 제외(구매품): " & oldFileName & vbCrLf
        Exit Sub
    End If
    
    Dim unresolvedItem As Collection
    Set unresolvedItem = New Collection
    
    unresolvedItem.Add refFile
    unresolvedItem.Add folderPath
    unresolvedItem.Add oldFileName
    unresolvedItem.Add doc.DisplayName
    unresolvedItem.Add doc
    
    unresolvedRefs.Add unresolvedItem
    logText = logText & "수동확인 대상 추가: " & oldFileName & " [" & doc.DisplayName & "]" & vbCrLf
End Sub

Private Function ResolveUnresolvedReferences(ByVal unresolvedRefs As Collection, ByVal usedResolvedTargets As Object, ByRef logText As String) As Long
    Dim resolvedCount As Long
    resolvedCount = 0
    
    If unresolvedRefs.Count = 0 Then
        ResolveUnresolvedReferences = 0
        Exit Function
    End If
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim unresolvedItem As Variant
    For Each unresolvedItem In unresolvedRefs
        Dim unresolvedData As Collection
        Set unresolvedData = unresolvedItem
        
        Dim refFile As FileDescriptor
        Set refFile = unresolvedData(1)
        
        If Not refFile.ReferenceMissing Then
            GoTo 다음항목
        End If
        
        Dim folderPath As String
        folderPath = CStr(unresolvedData(2))
        
        If Not fso.FolderExists(folderPath) Then
            logText = logText & "수동추천 실패: 폴더 없음 - " & folderPath & vbCrLf
            GoTo 다음항목
        End If
        
        Dim folder As Object
        Set folder = fso.GetFolder(folderPath)
        
        Dim oldFileName As String
        oldFileName = CStr(unresolvedData(3))
        
        Dim oldFileExt As String
        oldFileExt = LCase(Right(oldFileName, 4))
        
        Dim ownerName As String
        ownerName = CStr(unresolvedData(4))
        
        Dim ownerDoc As AssemblyDocument
        Set ownerDoc = unresolvedData(5)
        
        Dim candidates As Collection
        Set candidates = GetRankedCandidates(folder, oldFileName, oldFileExt, usedResolvedTargets)
        
        If candidates.Count = 0 Then
            logText = logText & "수동추천 후보 없음: " & oldFileName & " [" & ownerName & "]" & vbCrLf
            GoTo 다음항목
        End If
        
        Dim selectedPath As String
        selectedPath = PromptCandidateSelection(ownerName, oldFileName, candidates)
        
        If selectedPath = "__STOP__" Then
            logText = logText & "수동추천 중단: 사용자 취소" & vbCrLf
            Exit For
        ElseIf selectedPath = "" Then
            logText = logText & "수동추천 건너뜀: " & oldFileName & " [" & ownerName & "]" & vbCrLf
            GoTo 다음항목
        End If
        
        On Error Resume Next
        refFile.ReplaceReference selectedPath
        
        If Err.Number = 0 Then
            ownerDoc.Update
            resolvedCount = resolvedCount + 1
            usedResolvedTargets(LCase(selectedPath)) = True
            logText = logText & "수동연결 성공: " & oldFileName & " -> " & Mid(selectedPath, InStrRev(selectedPath, "\") + 1) & " [" & ownerName & "]" & vbCrLf
        Else
            logText = logText & "수동연결 실패: " & oldFileName & " -> " & Mid(selectedPath, InStrRev(selectedPath, "\") + 1) & " (" & Err.Number & " - " & Err.Description & ")" & vbCrLf
        End If
        
        Err.Clear
        On Error GoTo 0
        
다음항목:
    Next unresolvedItem
    
    ResolveUnresolvedReferences = resolvedCount
End Function

Private Function GetRankedCandidates(ByVal folder As Object, ByVal oldFileName As String, ByVal oldFileExt As String, ByVal usedTargetPaths As Object) As Collection
    Dim rankedCandidates As Collection
    Set rankedCandidates = New Collection
    
    Dim exactSamePath As String
    exactSamePath = FindFilePathByName(folder, oldFileName)
    
    Dim searchFile As Object
    For Each searchFile In folder.Files
        Dim candidateFileName As String
        candidateFileName = searchFile.Name
        
        Dim candidateExt As String
        candidateExt = LCase(Right(candidateFileName, 4))
        
        If candidateExt = oldFileExt Then
            If Not IsPurchaseFileName(candidateFileName) Then
                If Not usedTargetPaths.Exists(LCase(searchFile.Path)) Then
                    If LCase(searchFile.Path) <> LCase(exactSamePath) Then
                        Dim score As Long
                        score = CalculateCandidateScore(oldFileName, candidateFileName)
                        Call AddCandidateSorted(rankedCandidates, searchFile.Path, candidateFileName, score)
                    End If
                End If
            End If
        End If
    Next searchFile
    
    Set GetRankedCandidates = rankedCandidates
End Function

Private Sub AddCandidateSorted(ByVal rankedCandidates As Collection, ByVal filePath As String, ByVal fileName As String, ByVal score As Long)
    Dim candidateInfo As Collection
    Set candidateInfo = New Collection
    
    candidateInfo.Add filePath
    candidateInfo.Add fileName
    candidateInfo.Add score
    
    If rankedCandidates.Count = 0 Then
        rankedCandidates.Add candidateInfo
        Exit Sub
    End If
    
    Dim i As Long
    For i = 1 To rankedCandidates.Count
        Dim existingCandidate As Collection
        Set existingCandidate = rankedCandidates(i)
        
        If CLng(existingCandidate(3)) < score Then
            rankedCandidates.Add candidateInfo, , i
            Exit Sub
        End If
    Next i
    
    rankedCandidates.Add candidateInfo
End Sub

Private Function PromptCandidateSelection(ByVal ownerName As String, ByVal oldFileName As String, ByVal candidates As Collection) As String
    Const MAX_CANDIDATES As Long = 10
    
    Dim prompt As String
    prompt = "조립도: " & ownerName & vbCrLf & _
             "미연결 파일: " & oldFileName & vbCrLf & vbCrLf & _
             "남은 후보 중에서 연결할 파일 번호를 입력하세요." & vbCrLf & _
             "0 = 건너뜀, 취소/빈값 = 수동추천 종료" & vbCrLf & vbCrLf
    
    Dim displayCount As Long
    displayCount = candidates.Count
    If displayCount > MAX_CANDIDATES Then
        displayCount = MAX_CANDIDATES
    End If
    
    Dim i As Long
    For i = 1 To displayCount
        Dim displayCandidate As Collection
        Set displayCandidate = candidates(i)
        
        prompt = prompt & CStr(i) & ". " & CStr(displayCandidate(2)) & vbCrLf
    Next i
    
    Do
        Dim userInput As String
        userInput = InputBox(prompt, "미연결 파일 선택")
        
        If userInput = "" Then
            PromptCandidateSelection = "__STOP__"
            Exit Function
        End If
        
        If Not IsNumeric(userInput) Then
            MsgBox "숫자를 입력해주세요.", vbExclamation, "입력 오류"
        Else
            Dim selectedIndex As Long
            selectedIndex = CLng(userInput)
            
            If selectedIndex = 0 Then
                PromptCandidateSelection = ""
                Exit Function
            ElseIf selectedIndex >= 1 And selectedIndex <= displayCount Then
                Dim selectedCandidate As Collection
                Set selectedCandidate = candidates(selectedIndex)
                
                PromptCandidateSelection = CStr(selectedCandidate(1))
                Exit Function
            Else
                MsgBox "목록 범위 내 번호를 입력해주세요.", vbExclamation, "입력 오류"
            End If
        End If
    Loop
End Function

Private Function CalculateCandidateScore(ByVal oldFileName As String, ByVal candidateFileName As String) As Long
    Dim oldExt As String
    Dim candidateExt As String
    oldExt = LCase(Right(oldFileName, 4))
    candidateExt = LCase(Right(candidateFileName, 4))
    
    Dim oldNameOnly As String
    Dim candidateNameOnly As String
    oldNameOnly = UCase(GetNameWithoutExtension(oldFileName))
    candidateNameOnly = UCase(GetNameWithoutExtension(candidateFileName))
    
    Dim oldBaseName As String
    Dim candidateBaseName As String
    oldBaseName = UCase(GetBaseNameWithoutSuffix(oldFileName))
    candidateBaseName = UCase(GetBaseNameWithoutSuffix(candidateFileName))
    
    Dim oldIsMirror As Boolean
    Dim candidateIsMirror As Boolean
    oldIsMirror = HasMirrorMarker(oldFileName)
    candidateIsMirror = HasMirrorMarker(candidateFileName)
    
    Dim score As Long
    score = 0
    
    If candidateExt = oldExt Then
        score = score + 50
    End If
    
    If candidateIsMirror = oldIsMirror Then
        score = score + 20
    End If
    
    If oldBaseName <> "" And candidateBaseName <> "" Then
        If oldBaseName = candidateBaseName Then
            score = score + 120
        Else
            score = score + (CommonPrefixLength(oldBaseName, candidateBaseName) * 5)
            score = score + (CountSamePositionMatches(oldBaseName, candidateBaseName) * 2)
            
            If InStr(1, candidateBaseName, oldBaseName, vbTextCompare) > 0 Or InStr(1, oldBaseName, candidateBaseName, vbTextCompare) > 0 Then
                score = score + 15
            End If
        End If
    End If
    
    score = score + (CommonPrefixLength(oldNameOnly, candidateNameOnly) * 2)
    score = score + CountSamePositionMatches(oldNameOnly, candidateNameOnly)
    
    CalculateCandidateScore = score
End Function

Private Function CommonPrefixLength(ByVal textA As String, ByVal textB As String) As Long
    Dim limitLen As Long
    limitLen = Len(textA)
    If Len(textB) < limitLen Then
        limitLen = Len(textB)
    End If
    
    Dim idx As Long
    For idx = 1 To limitLen
        If Mid(textA, idx, 1) <> Mid(textB, idx, 1) Then
            CommonPrefixLength = idx - 1
            Exit Function
        End If
    Next idx
    
    CommonPrefixLength = limitLen
End Function

Private Function CountSamePositionMatches(ByVal textA As String, ByVal textB As String) As Long
    Dim limitLen As Long
    limitLen = Len(textA)
    If Len(textB) < limitLen Then
        limitLen = Len(textB)
    End If
    
    Dim matchCount As Long
    matchCount = 0
    
    Dim idx As Long
    For idx = 1 To limitLen
        If Mid(textA, idx, 1) = Mid(textB, idx, 1) Then
            matchCount = matchCount + 1
        End If
    Next idx
    
    CountSamePositionMatches = matchCount
End Function

Private Function BuildResultMessage(ByVal autoCounter As Long, ByVal manualCounter As Long, ByVal processedAssemblies As Long, ByVal openedAssemblies As Long, ByVal skippedPurchaseCount As Long, ByVal unresolvedCount As Long, ByVal logText As String) As String
    Dim remainingCount As Long
    remainingCount = unresolvedCount - manualCounter
    If remainingCount < 0 Then
        remainingCount = 0
    End If
    
    BuildResultMessage = "자동 연결: " & autoCounter & "개" & vbCrLf & _
                         "수동 추천 연결: " & manualCounter & "개" & vbCrLf & _
                         "수동 확인 남음: " & remainingCount & "개" & vbCrLf & _
                         "구매품 제외: " & skippedPurchaseCount & "개" & vbCrLf & _
                         "처리한 조립도: " & processedAssemblies & "개" & vbCrLf & _
                         "자동으로 연 하위 조립도: " & openedAssemblies & "개" & vbCrLf & vbCrLf & _
                         logText & vbCrLf & _
                         "* 변경 내용은 필요 시 저장해주세요."
End Function

Private Function FindFilePathByName(ByVal folder As Object, ByVal targetFileName As String) As String
    Dim searchFile As Object
    For Each searchFile In folder.Files
        If LCase(searchFile.Name) = LCase(targetFileName) Then
            FindFilePathByName = searchFile.Path
            Exit Function
        End If
    Next searchFile
    
    FindFilePathByName = ""
End Function

Private Function FindRenamedMirrorMatch(ByVal folder As Object, ByVal oldMirrorFileName As String, ByVal oldFileExt As String) As String
    Dim originalFileName As String
    originalFileName = RemoveMirrorMarkerFromFileName(oldMirrorFileName)
    
    If originalFileName = oldMirrorFileName Then
        FindRenamedMirrorMatch = ""
        Exit Function
    End If
    
    Dim originalNameOnly As String
    originalNameOnly = GetNameWithoutExtension(originalFileName)
    
    Dim originalSuffix As String
    Dim originalIsMirror As Boolean
    
    If Not TryGetSuffixInfo(originalFileName, originalSuffix, originalIsMirror) Then
        FindRenamedMirrorMatch = ""
        Exit Function
    End If
    
    Dim originalCandidates As Collection
    Set originalCandidates = FindMatchingFiles(folder, originalSuffix)
    
    Dim bestOriginalPath As String
    bestOriginalPath = SelectBestMatch(originalCandidates, oldFileExt, False)
    
    If bestOriginalPath = "" Then
        FindRenamedMirrorMatch = ""
        Exit Function
    End If
    
    Dim bestOriginalFileName As String
    bestOriginalFileName = Mid(bestOriginalPath, InStrRev(bestOriginalPath, "\") + 1)
    
    Dim mirrorTargetName As String
    mirrorTargetName = AddMirrorMarkerToFileName(bestOriginalFileName)
    
    FindRenamedMirrorMatch = FindFilePathByName(folder, mirrorTargetName)
End Function

Private Function FindMatchingFiles(ByVal folder As Object, ByVal targetSuffix As String) As Collection
    Dim matchingFiles As Collection
    Set matchingFiles = New Collection
    
    Dim searchFile As Object
    For Each searchFile In folder.Files
        Dim checkFileName As String
        checkFileName = searchFile.Name
        
        Dim checkFileExt As String
        checkFileExt = LCase(Right(checkFileName, 4))
        
        If checkFileExt = ".ipt" Or checkFileExt = ".iam" Then
            Dim checkSuffix As String
            Dim checkIsMirror As Boolean
            
            If TryGetSuffixInfo(checkFileName, checkSuffix, checkIsMirror) Then
                If checkSuffix = targetSuffix Then
                    matchingFiles.Add searchFile.Path
                End If
            End If
        End If
    Next searchFile
    
    Set FindMatchingFiles = matchingFiles
End Function

Private Function SelectBestMatch(ByVal matchingFiles As Collection, ByVal oldFileExt As String, ByVal oldIsMirror As Boolean) As String
    Dim bestSameExtSameMirror As String
    Dim bestSameExt As String
    Dim bestSameMirror As String
    Dim firstMatch As String
    
    bestSameExtSameMirror = ""
    bestSameExt = ""
    bestSameMirror = ""
    firstMatch = ""
    
    If matchingFiles.Count = 0 Then
        SelectBestMatch = ""
        Exit Function
    End If
    
    Dim j As Long
    For j = 1 To matchingFiles.Count
        Dim candidateFilePath As String
        candidateFilePath = matchingFiles(j)
        
        If firstMatch = "" Then
            firstMatch = candidateFilePath
        End If
        
        Dim candidateFileName As String
        candidateFileName = Mid(candidateFilePath, InStrRev(candidateFilePath, "\") + 1)
        
        Dim candidateExt As String
        candidateExt = LCase(Right(candidateFileName, 4))
        
        Dim candidateSuffix As String
        Dim candidateIsMirror As Boolean
        
        If TryGetSuffixInfo(candidateFileName, candidateSuffix, candidateIsMirror) Then
            If candidateExt = oldFileExt Then
                If candidateIsMirror = oldIsMirror Then
                    If bestSameExtSameMirror = "" Then
                        bestSameExtSameMirror = candidateFilePath
                    End If
                End If
                
                If bestSameExt = "" Then
                    bestSameExt = candidateFilePath
                End If
            End If
            
            If candidateIsMirror = oldIsMirror Then
                If bestSameMirror = "" Then
                    bestSameMirror = candidateFilePath
                End If
            End If
        End If
    Next j
    
    If bestSameExtSameMirror <> "" Then
        SelectBestMatch = bestSameExtSameMirror
    ElseIf bestSameExt <> "" Then
        SelectBestMatch = bestSameExt
    ElseIf bestSameMirror <> "" Then
        SelectBestMatch = bestSameMirror
    Else
        SelectBestMatch = firstMatch
    End If
End Function

Private Function TryGetSuffixInfo(ByVal fileName As String, ByRef suffix As String, ByRef isMirror As Boolean) As Boolean
    suffix = ""
    isMirror = False
    
    If Len(fileName) < 5 Then
        TryGetSuffixInfo = False
        Exit Function
    End If
    
    Dim nameOnly As String
    nameOnly = Left(fileName, Len(fileName) - 4)
    
    Dim lastHyphenPos As Long
    lastHyphenPos = InStrRev(nameOnly, "-")
    
    If lastHyphenPos = 0 Then
        TryGetSuffixInfo = False
        Exit Function
    End If
    
    Dim suffixRaw As String
    suffixRaw = Mid(nameOnly, lastHyphenPos + 1)
    suffix = UCase(suffixRaw)
    
    Dim mirrorPos As Long
    mirrorPos = InStr(1, suffix, "_MIR", vbTextCompare)
    
    If mirrorPos > 0 Then
        isMirror = True
        suffix = Left(suffix, mirrorPos - 1)
    End If
    
    TryGetSuffixInfo = IsValidSuffix(suffix)
End Function

Private Function IsValidSuffix(ByVal suffix As String) As Boolean
    IsValidSuffix = (Len(suffix) = 3)
    
    If Not IsValidSuffix Then
        Exit Function
    End If
    
    Dim idx As Long
    Dim ch As String
    
    For idx = 1 To 3
        ch = Mid(suffix, idx, 1)
        If Not ((ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "Z")) Then
            IsValidSuffix = False
            Exit Function
        End If
    Next idx
End Function

Private Function GetOrOpenAssemblyDocument(ByVal invApp As Inventor.Application, ByVal filePath As String, ByRef openedAssemblies As Long, ByRef logText As String) As AssemblyDocument
    Dim foundDoc As Document
    
    On Error Resume Next
    Set foundDoc = invApp.Documents.ItemByName(filePath)
    On Error GoTo 0
    
    If foundDoc Is Nothing Then
        On Error Resume Next
        Set foundDoc = invApp.Documents.Open(filePath, False)
        
        If Err.Number = 0 Then
            openedAssemblies = openedAssemblies + 1
            logText = logText & "하위 조립도 열기: " & filePath & vbCrLf
        Else
            logText = logText & "하위 조립도 열기 실패: " & filePath & " (" & Err.Number & " - " & Err.Description & ")" & vbCrLf
            Err.Clear
        End If
        On Error GoTo 0
    End If
    
    If Not foundDoc Is Nothing Then
        If foundDoc.DocumentType = kAssemblyDocumentObject Then
            Set GetOrOpenAssemblyDocument = foundDoc
        End If
    End If
End Function

Private Function GetNameWithoutExtension(ByVal fileName As String) As String
    If Len(fileName) > 4 Then
        GetNameWithoutExtension = Left(fileName, Len(fileName) - 4)
    Else
        GetNameWithoutExtension = fileName
    End If
End Function

Private Function GetBaseNameWithoutSuffix(ByVal fileName As String) As String
    Dim nameOnly As String
    nameOnly = GetNameWithoutExtension(fileName)
    
    Dim lastHyphenPos As Long
    lastHyphenPos = InStrRev(nameOnly, "-")
    
    If lastHyphenPos > 0 Then
        GetBaseNameWithoutSuffix = Left(nameOnly, lastHyphenPos - 1)
    Else
        GetBaseNameWithoutSuffix = nameOnly
    End If
End Function

Private Function RemoveMirrorMarkerFromFileName(ByVal fileName As String) As String
    Dim ext As String
    ext = Right(fileName, 4)
    
    Dim nameOnly As String
    nameOnly = GetNameWithoutExtension(fileName)
    
    If Len(nameOnly) >= 4 Then
        If UCase(Right(nameOnly, 4)) = "_MIR" Then
            RemoveMirrorMarkerFromFileName = Left(nameOnly, Len(nameOnly) - 4) & ext
            Exit Function
        End If
    End If
    
    RemoveMirrorMarkerFromFileName = fileName
End Function

Private Function AddMirrorMarkerToFileName(ByVal fileName As String) As String
    Dim ext As String
    ext = Right(fileName, 4)
    
    Dim nameOnly As String
    nameOnly = GetNameWithoutExtension(fileName)
    
    If HasMirrorMarker(fileName) Then
        AddMirrorMarkerToFileName = fileName
    Else
        AddMirrorMarkerToFileName = nameOnly & "_MIR" & ext
    End If
End Function

Private Function HasMirrorMarker(ByVal fileName As String) As Boolean
    HasMirrorMarker = (InStr(1, UCase(fileName), "_MIR", vbTextCompare) > 0)
End Function

Private Function IsPurchaseFileName(ByVal fileName As String) As Boolean
    IsPurchaseFileName = (InStr(1, fileName, ";", vbBinaryCompare) > 0)
End Function













