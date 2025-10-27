Attribute VB_Name = "ConditionalFileSave"
Option Explicit

' 매크로 실행 메인 함수
' A2 값에 따라 조건부로 파일을 저장하는 매크로
Sub SaveFileConditionally()
    Dim ws As Worksheet
    Dim a1Value As String
    Dim a2Value As String
    Dim sheetName As String
    Dim savePathonly As String

    ' savePathonly 경로 설정 (실제 경로로 변경 필요)
    ' 예: "C:\Users\YourName\Documents\Reports\"
    savePathonly = "C:\Reports\"

    ' 경로 끝에 백슬래시가 없으면 추가
    If Right(savePathonly, 1) <> "\" Then
        savePathonly = savePathonly & "\"
    End If

    ' 폴더가 존재하지 않으면 생성
    If Dir(savePathonly, vbDirectory) = "" Then
        MkDir savePathonly
    End If

    ' 활성 시트 설정
    Set ws = ActiveSheet
    sheetName = ws.Name

    ' A1, A2 값 읽기
    a1Value = Trim(ws.Range("A1").Value)
    a2Value = Trim(ws.Range("A2").Value)

    ' 시나리오 1: A2가 "3-"로 시작하고 "Level"로 끝나며 시트명이 "보고서"
    If Left(a2Value, 2) = "3-" And Right(a2Value, 5) = "Level" And sheetName = "보고서" Then
        Call SaveScenario1(a1Value, a2Value, savePathonly)

    ' 시나리오 2: A2가 "KEPC-"로 시작
    ElseIf Left(a2Value, 5) = "KEPC-" Then
        Call SaveScenario2(ws, savePathonly)

    Else
        MsgBox "조건에 맞지 않습니다." & vbCrLf & _
               "A2 값: " & a2Value & vbCrLf & _
               "시트명: " & sheetName, vbInformation, "파일 저장"
    End If
End Sub

' 시나리오 1: "3-"로 시작하고 "Level"로 끝나는 경우
Private Sub SaveScenario1(a1Value As String, a2Value As String, savePath As String)
    Dim fileName As String
    Dim fullPath As String
    Dim wb As Workbook
    Dim fileExists As Boolean
    Dim timestamp As String

    Set wb = ActiveWorkbook

    ' 파일명 생성: A1 & "_" & A2
    fileName = CleanFileName(a1Value & "_" & a2Value)
    fullPath = savePath & fileName & ".xlsx"

    ' 파일이 존재하는지 확인
    fileExists = (Dir(fullPath) <> "")

    If fileExists Then
        ' 타임스탬프 추가: _YYMMDD-HHMMSS
        timestamp = Format(Now, "YYMMDD-HHMMSS")
        fullPath = savePath & fileName & "_" & timestamp & ".xlsx"
    End If

    ' 파일 저장
    On Error GoTo ErrorHandler
    wb.SaveCopyAs fullPath

    MsgBox "파일이 저장되었습니다:" & vbCrLf & fullPath, vbInformation, "저장 완료"
    Exit Sub

ErrorHandler:
    MsgBox "파일 저장 중 오류가 발생했습니다:" & vbCrLf & Err.Description, vbCritical, "오류"
End Sub

' 시나리오 2: "KEPC-"로 시작하는 경우
Private Sub SaveScenario2(ws As Worksheet, savePath As String)
    Dim lastRow As Long
    Dim i As Long
    Dim cellValue As String
    Dim firstChar As String
    Dim prefix As String
    Dim fileName As String
    Dim fullPath As String
    Dim wb As Workbook
    Dim originalFileName As String
    Dim processedFiles As Collection

    Set wb = ActiveWorkbook
    Set processedFiles = New Collection

    ' 원래 파일명 (확장자 제외)
    originalFileName = Replace(wb.Name, ".xlsx", "")
    originalFileName = Replace(originalFileName, ".xlsm", "")
    originalFileName = Replace(originalFileName, ".xls", "")

    ' B컬럼의 마지막 행 찾기
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    ' B2부터 마지막 행까지 순회
    For i = 2 To lastRow
        cellValue = Trim(ws.Range("B" & i).Value)

        If Len(cellValue) > 0 Then
            ' 첫 번째 문자 추출
            firstChar = UCase(Left(cellValue, 1))

            ' 첫 글자에 따라 prefix 결정
            Select Case firstChar
                Case "T"
                    prefix = "Top"
                Case "P"
                    prefix = "Plant"
                Case "S"
                    prefix = "SSC"
                Case "F"
                    prefix = "FCI"
                Case Else
                    prefix = ""
            End Select

            ' prefix가 있는 경우에만 파일 저장
            If prefix <> "" Then
                ' 중복 체크 (같은 prefix로 이미 저장했는지)
                On Error Resume Next
                processedFiles.Add prefix, prefix

                If Err.Number = 0 Then
                    ' 처음 이 prefix로 저장하는 경우
                    fileName = "Query-" & prefix & "-" & originalFileName
                    fullPath = savePath & fileName & ".xlsx"

                    ' 파일 저장
                    On Error GoTo ErrorHandler
                    wb.SaveCopyAs fullPath

                    MsgBox "파일이 저장되었습니다:" & vbCrLf & fullPath, vbInformation, "저장 완료 (B" & i & ")"
                End If

                On Error GoTo 0
            End If
        End If
    Next i

    If processedFiles.Count = 0 Then
        MsgBox "저장할 파일이 없습니다. B열에 T, P, S, F로 시작하는 값이 없습니다.", vbExclamation, "알림"
    End If

    Exit Sub

ErrorHandler:
    MsgBox "파일 저장 중 오류가 발생했습니다 (행: " & i & "):" & vbCrLf & Err.Description, vbCritical, "오류"
    Resume Next
End Sub

' 파일명에서 사용할 수 없는 문자 제거
Private Function CleanFileName(fileName As String) As String
    Dim invalidChars As String
    Dim i As Integer
    Dim result As String

    invalidChars = "\/:*?""<>|"
    result = fileName

    For i = 1 To Len(invalidChars)
        result = Replace(result, Mid(invalidChars, i, 1), "_")
    Next i

    CleanFileName = result
End Function

' 경로가 존재하는지 확인하고 없으면 생성하는 함수
Private Function EnsurePathExists(path As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(path) Then
        On Error Resume Next
        MkDir path
        If Err.Number <> 0 Then
            EnsurePathExists = False
            Exit Function
        End If
        On Error GoTo 0
    End If

    EnsurePathExists = True
End Function
