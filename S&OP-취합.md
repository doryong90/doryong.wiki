Option Explicit


Sub ConsolidateFourFiles()

    Dim fDlg As FileDialog, folderPath As String
    Dim destWs As Worksheet, nextRow As Long
    Dim patterns, i As Long

    '① 폴더 선택
    Set fDlg = Application.FileDialog(msoFileDialogFolderPicker)
    If fDlg.Show <> -1 Then Exit Sub
    folderPath = fDlg.SelectedItems(1) & "\"

    '② 취합 시트 & 헤더 준비
    Set destWs = ThisWorkbook.Worksheets("취합")
    destWs.Cells.Clear

    ' 헤더 작성
    destWs.Range("A1").Resize(, 14).Value = _
        Array("레코드 구분자", "총괄", "매출 추적 본부", "팀", "사업유형", "사업유형2", _
              "사업유형3", "WBS명", "코드", "아이템관리명", _
              "구분1", "구분2", "구분3", "합계")

    For i = 1 To 12
        destWs.Cells(1, 14 + i).Value = "합계 : " & i
    Next i

    nextRow = 2

    patterns = Array("*사업계획*.xlsx", "*실적*.xlsx", "*WBS*.xlsx", "*ZF*.xlsx")
    For i = LBound(patterns) To UBound(patterns)
        Call ProcessSingleRaw(folderPath, CStr(patterns(i)), destWs, nextRow)
    Next i

    MsgBox "완료! 총 " & nextRow - 2 & "개 행이 취합되었습니다.", vbInformation
End Sub

Private Sub ProcessSingleRaw(folderPath As String, _
                             pattern As String, _
                             destWs As Worksheet, _
                             ByRef nextRow As Long)

    Dim fName As String: fName = Dir(folderPath & pattern)
    If fName = "" Then
        MsgBox "찾지 못한 파일: " & pattern, vbExclamation
        Exit Sub
    End If

    Dim wb As Workbook
    Dim ws As Worksheet
    On Error GoTo CleanExit

    Set wb = Workbooks.Open(folderPath & fName, ReadOnly:=True)
    Set ws = wb.Worksheets(1)

   
    Dim hdrRow As Long
    hdrRow = ws.Columns(1).Find("레코드 구분자", LookIn:=xlValues, LookAt:=xlWhole).Row

    Dim mStartCol As Long, c As Long, lastCol As Long
    Dim monthStartVal As Integer
    lastCol = ws.Cells(hdrRow, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If IsNumeric(ws.Cells(hdrRow - 1, c).Value) Then
            If ws.Cells(hdrRow - 1, c).Value >= 1 And ws.Cells(hdrRow - 1, c).Value <= 12 Then
                mStartCol = c
                monthStartVal = ws.Cells(hdrRow - 1, c).Value
                Exit For
            End If
        End If
    Next c
    If mStartCol = 0 Then
        MsgBox fName & " → 월 시작 열을 찾을 수 없습니다.", vbCritical
        GoTo CleanExit
    End If

    Dim cat As String
    Select Case True
        Case InStr(pattern, "사업계획") > 0: cat = "사업계획"
        Case InStr(pattern, "실적") > 0: cat = "실적"
        Case InStr(pattern, "WBS") > 0: cat = "WBS"
        Case InStr(pattern, "ZF") > 0: cat = "ZF"
    End Select

    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim r As Long, base() As Variant, m As Long, sumVal As Double, t As Long
    Dim monthCount As Long: monthCount = (lastCol - mStartCol + 1) \ 2

    For r = hdrRow + 1 To lastRow
        If Len(Trim(ws.Cells(r, 1).Value)) = 0 Then Exit For

        If UCase(ws.Cells(r, 1).Value) Like "*합계*" Or _
           UCase(ws.Cells(r, 2).Value) = "총계" Then GoTo SkipRow

        ReDim base(1 To 10)
        For c = 1 To 9: base(c) = ws.Cells(r, c).Value: Next c

        If cat = "WBS" Or cat = "ZF" Then
            base(10) = ws.Cells(r, 10).Value
        Else
            base(10) = ""
        End If

        For t = 0 To 1
            sumVal = 0
            destWs.Cells(nextRow, 1).Resize(, 10).Value = base
            destWs.Cells(nextRow, 11).Value = cat
            destWs.Cells(nextRow, 12).Value = IIf(t = 0, "매출", "매총1")

            If cat = "사업계획" Then
                destWs.Cells(nextRow, 13).Value = "사업계획 " & destWs.Cells(nextRow, 12).Value
            Else
                destWs.Cells(nextRow, 13).Value = "실적추정 " & destWs.Cells(nextRow, 12).Value
            End If

            For m = 0 To monthCount - 1
                Dim 월 As Integer: 월 = (monthStartVal + m - 1) Mod 12 + 1
                Dim 열위치 As Integer: 열위치 = 14 + 월

                Dim 값 As Double
                If t = 0 Then
                    값 = ws.Cells(r, mStartCol + m * 2).Value
                Else
                    If cat = "WBS" Then
                        Dim 매출 As Double, 원가 As Double
                        매출 = ws.Cells(r, mStartCol + m * 2).Value
                        원가 = ws.Cells(r, mStartCol + m * 2 + 1).Value
                        값 = 매출 - 원가
                    Else
                        값 = ws.Cells(r, mStartCol + m * 2 + 1).Value
                    End If
                End If

                destWs.Cells(nextRow, 열위치).Value = 값
                sumVal = sumVal + 값
            Next m

            destWs.Cells(nextRow, 14).Value = sumVal
            nextRow = nextRow + 1
        Next t

SkipRow:
    Next r

CleanExit:
    If Not wb Is Nothing Then wb.Close False

End Sub


