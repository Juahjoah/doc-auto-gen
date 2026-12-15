Attribute VB_Name = "AttendanceConverter"
Option Explicit

'==============================================================
' 출입기록 -> 근태(사번/일자/출근시간/퇴근시간) 변환 매크로  (v3: 변수명 Int 충돌 수정)
'
' 실행 방법
'   ConvertAttendance   : 원본 파일을 골라서 변환 (결과는 이 파일의 '근태결과' 시트)
'   ConvertActiveSheet  : 지금 보고 있는 시트(원본을 붙여넣은 시트)를 변환
'
' 규칙
'   - 결과 열이 "O" 인 기록만 사용
'   - 출근시간 = 그날 모드에 "출근"이 들어간 기록 중 가장 이른 시각
'   - 퇴근시간 = 그날 모드에 "퇴근"이 들어간 기록 중 가장 늦은 시각
'   - 출근/퇴근 기록이 없으면 그날 첫/마지막 기록으로 대신함 (USE_FALLBACK)
'   - 시간은 HHMM(초 버림), 일자는 YYYYMMDD, 사번은 4자리(앞자리 0 채움), 모두 텍스트
'==============================================================

'----- 설정 (필요하면 여기만 고치세요) -----
Private Const COL_DATE As String = "발생일자"
Private Const COL_TIME As String = "발생시각"
Private Const COL_EMP As String = "사원번호"
Private Const COL_MODE As String = "모드"
Private Const COL_RESULT As String = "결과"

Private Const KEY_IN As String = "출근"
Private Const KEY_OUT As String = "퇴근"
Private Const RESULT_OK As String = "O"          ' 빈 문자열("")이면 결과 열로 거르지 않음
Private Const USE_FALLBACK As Boolean = True     ' False면 출근/퇴근 모드 기록만 사용
Private Const EMP_DIGITS As Long = 4
Private Const RESULT_SHEET As String = "근태결과"
Private Const CSV_HEADER As Boolean = True       ' CSV 첫 줄에 제목 넣기

'----- 실행 1: 파일 선택 -----
Public Sub ConvertAttendance()
    Dim f As Variant, stage As String
    Dim src As Workbook, wb As Workbook, data As Variant, wasOpen As Boolean
    On Error GoTo EH

    stage = "1. 파일 선택 창"
    f = Application.GetOpenFilename( _
        "Excel/CSV 파일 (*.xlsx;*.xls;*.xlsm;*.csv),*.xlsx;*.xls;*.xlsm;*.csv", , _
        "원본 출입기록 파일을 선택하세요")
    If VarType(f) = vbBoolean Then
        MsgBox "파일을 선택하지 않아 종료합니다.", vbInformation
        Exit Sub
    End If

    stage = "2. 원본 파일 열기"
    ' 이미 열려 있는 파일이면 그대로 사용 (닫지 않음)
    For Each wb In Workbooks
        If StrComp(wb.FullName, CStr(f), vbTextCompare) = 0 Then Set src = wb: wasOpen = True: Exit For
    Next wb
    If src Is Nothing Then Set src = Workbooks.Open(Filename:=CStr(f), ReadOnly:=True)

    stage = "3. 원본 데이터 읽기"
    data = src.Worksheets(1).UsedRange.Value
    If Not wasOpen Then src.Close SaveChanges:=False
    ThisWorkbook.Activate

    stage = "4. 변환"
    ProcessData data, ThisWorkbook
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "멈춘 단계: " & stage & vbCrLf & "오류 " & Err.Number & ": " & Err.Description, vbCritical, "근태 변환 오류"
End Sub

'----- 실행 2: 현재 시트 -----
Public Sub ConvertActiveSheet()
    On Error GoTo EH
    If ActiveSheet.Name = RESULT_SHEET Then
        MsgBox "원본 데이터가 있는 시트를 선택한 뒤 실행하세요.", vbExclamation
        Exit Sub
    End If
    ProcessData ActiveSheet.UsedRange.Value, ActiveWorkbook
    Exit Sub
EH:
    MsgBox "오류 " & Err.Number & ": " & Err.Description & vbCrLf & _
           "(읽기 전용/제한된 보기 파일이면 시트를 추가하지 못할 수 있습니다. 편집 사용을 누른 뒤 다시 시도하세요.)", _
           vbCritical, "근태 변환 오류"
End Sub

'----- 본 처리 -----
Private Sub ProcessData(ByVal data As Variant, ByVal target As Workbook)
    If Not IsArray(data) Then
        MsgBox "데이터가 없습니다.", vbExclamation
        Exit Sub
    End If

    Dim nR As Long, cD As Long, cT As Long, cE As Long, cM As Long, cR As Long
    nR = UBound(data, 1)
    cD = FindCol(data, COL_DATE)
    cT = FindCol(data, COL_TIME)
    cE = FindCol(data, COL_EMP)
    cM = FindCol(data, COL_MODE)
    cR = FindCol(data, COL_RESULT)

    If cD = 0 Or cE = 0 Then
        MsgBox "첫 줄에서 '" & COL_DATE & "' 또는 '" & COL_EMP & "' 열을 찾지 못했습니다." & vbCrLf & _
               "(CSV라면 글자가 깨져 열 이름을 못 읽었을 수 있습니다. 엑셀로 열어 xlsx로 저장 후 다시 시도하세요.)", vbExclamation
        Exit Sub
    End If

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim r As Long, emp As String, md As String, k As String
    Dim dt As Double, ok As Boolean, v As Variant, skipped As Long

    For r = 2 To nR
        ' 결과 필터
        If cR > 0 And RESULT_OK <> "" Then
            If IsError(data(r, cR)) Then GoTo NextRow
            If UCase(Trim(CStr(data(r, cR)))) <> UCase(RESULT_OK) Then GoTo NextRow
        End If

        If IsError(data(r, cE)) Or IsError(data(r, cD)) Then skipped = skipped + 1: GoTo NextRow
        emp = NormEmp(data(r, cE))
        If emp = "" Then GoTo NextRow

        If cT > 0 Then
            If IsError(data(r, cT)) Then skipped = skipped + 1: GoTo NextRow
            dt = ToSerial(data(r, cD), data(r, cT), True, ok)
        Else
            dt = ToSerial(data(r, cD), Empty, False, ok)
        End If
        If Not ok Then skipped = skipped + 1: GoTo NextRow

        md = ""
        If cM > 0 Then
            If Not IsError(data(r, cM)) Then md = CStr(data(r, cM))
        End If

        k = emp & "|" & Format(CDate(Int(dt)), "yyyymmdd")
        If Not dict.Exists(k) Then dict.Add k, Array(-1#, -1#, -1#, -1#)
        v = dict(k)   ' 0:출근모드 최소, 1:퇴근모드 최대, 2:전체 최소, 3:전체 최대

        If InStr(md, KEY_IN) > 0 Then
            If v(0) < 0 Or dt < v(0) Then v(0) = dt
        End If
        If InStr(md, KEY_OUT) > 0 Then
            If dt > v(1) Then v(1) = dt
        End If
        If v(2) < 0 Or dt < v(2) Then v(2) = dt
        If dt > v(3) Then v(3) = dt

        dict(k) = v
NextRow:
    Next r

    If dict.Count = 0 Then
        MsgBox "변환할 기록이 없습니다.", vbExclamation
        Exit Sub
    End If

    ' 정렬 (사번 -> 일자)
    Dim keys As Variant, n As Long, i As Long
    keys = dict.keys
    QuickSort keys, LBound(keys), UBound(keys)
    n = dict.Count

    Dim outArr() As String, tIn As Double, tOut As Double, note As String, p As Variant
    ReDim outArr(1 To n + 1, 1 To 5)
    outArr(1, 1) = "사번": outArr(1, 2) = "일자": outArr(1, 3) = "출근시간"
    outArr(1, 4) = "퇴근시간": outArr(1, 5) = "비고"

    For i = 0 To n - 1
        v = dict(keys(i))
        p = Split(keys(i), "|")
        tIn = -1: tOut = -1: note = ""

        If v(0) >= 0 Then
            tIn = v(0)
        ElseIf USE_FALLBACK Then
            tIn = v(2): note = "출근=첫기록"
        End If

        If v(1) >= 0 Then
            tOut = v(1)
        ElseIf USE_FALLBACK Then
            If v(3) > tIn Then tOut = v(3): note = AddNote(note, "퇴근=마지막기록")
        End If

        ' 출근을 대체값으로 잡았는데 퇴근보다 늦거나 같으면 출근 없음 처리
        If v(0) < 0 And tIn >= 0 And tOut >= 0 And tIn >= tOut Then
            tIn = -1: note = "출근없음"
        End If

        If tIn < 0 And InStr(note, "출근없음") = 0 Then note = AddNote(note, "출근없음")
        If tOut < 0 Then note = AddNote(note, "퇴근없음")

        outArr(i + 2, 1) = p(0)
        outArr(i + 2, 2) = p(1)
        outArr(i + 2, 3) = HHMM(tIn)
        outArr(i + 2, 4) = HHMM(tOut)
        outArr(i + 2, 5) = note
    Next i

    ' 결과 시트에 쓰기 (텍스트 서식 먼저 지정 -> 앞자리 0 유지)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = target.Worksheets(RESULT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = target.Worksheets.Add(After:=target.Worksheets(target.Worksheets.Count))
        ws.Name = RESULT_SHEET
    End If
    ws.Cells.Clear
    ws.Range("A1").Resize(n + 1, 5).NumberFormat = "@"
    ws.Range("A1").Resize(n + 1, 5).Value = outArr
    ws.Range("A1:E1").Font.Bold = True
    ws.Columns("A:E").AutoFit
    ws.Activate

    Dim msg As String
    msg = n & "건(사번x일자)을 변환했습니다."
    If skipped > 0 Then msg = msg & vbCrLf & "날짜/시간을 읽지 못해 건너뛴 줄: " & skipped
    msg = msg & vbCrLf & vbCrLf & "CSV 파일로도 저장할까요?"
    If MsgBox(msg, vbYesNo + vbQuestion, "근태 변환 완료") = vbYes Then ExportCsv outArr, n
End Sub

'----- CSV 저장 (사번/일자/출근/퇴근 4개 열만) -----
Private Sub ExportCsv(ByRef outArr() As String, ByVal n As Long)
    Dim fn As Variant, ff As Integer, i As Long
    fn = Application.GetSaveAsFilename( _
        InitialFileName:="근태_" & Format(Now, "yyyymmdd_hhnnss") & ".csv", _
        FileFilter:="CSV 파일 (*.csv),*.csv")
    If VarType(fn) = vbBoolean Then Exit Sub

    ff = FreeFile
    Open CStr(fn) For Output As #ff
    For i = IIf(CSV_HEADER, 1, 2) To n + 1
        Print #ff, outArr(i, 1) & "," & outArr(i, 2) & "," & outArr(i, 3) & "," & outArr(i, 4)
    Next i
    Close #ff
    MsgBox "저장했습니다: " & fn, vbInformation
End Sub

'----- 도우미 -----
Private Function FindCol(ByVal data As Variant, ByVal header As String) As Long
    Dim c As Long
    For c = 1 To UBound(data, 2)
        If Not IsError(data(1, c)) Then
            If Replace(Trim(CStr(data(1, c))), " ", "") = header Then FindCol = c: Exit Function
        End If
    Next c
End Function

Private Function NormEmp(ByVal v As Variant) As String
    Dim s As String
    s = Trim(CStr(v))
    If s <> "" And IsAllDigits(s) And Len(s) < EMP_DIGITS Then
        s = Right(String(EMP_DIGITS, "0") & s, EMP_DIGITS)
    End If
    NormEmp = s
End Function

' 일자 + 시각을 엑셀 일련값(Double)으로. 실제 날짜/시간 값과 텍스트 모두 처리
Private Function ToSerial(ByVal d As Variant, ByVal t As Variant, ByVal hasTime As Boolean, ByRef ok As Boolean) As Double
    Dim dv As Double, tv As Double, s As String
    ok = False
    On Error GoTo Fail

    ' 일자
    If VarType(d) = vbDate Or (VarType(d) <> vbString And IsNumeric(d)) Then
        dv = CDbl(d)
    Else
        s = Trim(CStr(d))
        If Len(s) = 8 And IsAllDigits(s) Then
            dv = CDbl(DateSerial(CInt(Left(s, 4)), CInt(Mid(s, 5, 2)), CInt(Right(s, 2))))
        ElseIf IsDate(s) Then
            dv = CDbl(CDate(s))
        Else
            Exit Function
        End If
    End If

    If Not hasTime Then
        ToSerial = dv: ok = True: Exit Function   ' 일자 칸에 시각까지 들어있는 경우
    End If
    dv = Int(dv)

    ' 시각
    If VarType(t) = vbDate Or (VarType(t) <> vbString And IsNumeric(t)) Then
        tv = CDbl(t) - Int(CDbl(t))
    Else
        s = Replace(Trim(CStr(t)), ":", "")
        If (Len(s) = 4 Or Len(s) = 6) And IsAllDigits(s) Then
            tv = CDbl(TimeSerial(CInt(Left(s, 2)), CInt(Mid(s, 3, 2)), IIf(Len(s) = 6, CInt(Right(s, 2)), 0)))
        ElseIf IsDate(Trim(CStr(t))) Then
            tv = CDbl(CDate(Trim(CStr(t))))
            tv = tv - Int(tv)
        Else
            Exit Function
        End If
    End If

    ToSerial = dv + tv
    ok = True
    Exit Function
Fail:
    ok = False
End Function

Private Function HHMM(ByVal x As Double) As String
    If x < 0 Then HHMM = "": Exit Function
    Dim secs As Long
    secs = Int((x - Int(x)) * 86400# + 0.5)     ' 부동소수 오차 보정
    HHMM = Format(secs \ 3600, "00") & Format((secs Mod 3600) \ 60, "00")
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid(s, i, 1) < "0" Or Mid(s, i, 1) > "9" Then Exit Function
    Next i
    IsAllDigits = True
End Function

Private Function AddNote(ByVal a As String, ByVal b As String) As String
    If a = "" Then AddNote = b Else AddNote = a & ", " & b
End Function

Private Sub QuickSort(ByRef arr As Variant, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pivot As String, tmp As Variant
    i = lo: j = hi
    pivot = arr((lo + hi) \ 2)
    Do While i <= j
        Do While arr(i) < pivot: i = i + 1: Loop
        Do While arr(j) > pivot: j = j - 1: Loop
        If i <= j Then
            tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSort arr, lo, j
    If i < hi Then QuickSort arr, i, hi
End Sub
