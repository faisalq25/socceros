Option Explicit

Private IsUpdating As Boolean

Private Const DAILY_TABLE As String = "tblIRDailySummary"
Private Const MASTER_TABLE As String = "Table4"
Private Const LIFE_TABLE As String = "tblLifetimeIR"

Private Const TRACKER_SHEET As String = "IR Bearing Posting Tracker"

' =========================================
' INITIALIZE
' =========================================

Private Sub UserForm_Initialize()

    Dim lo As ListObject
    Dim dict As Object
    Dim i As Long
    Dim dt As String
    Dim v As Variant

    Set dict = CreateObject("Scripting.Dictionary")

    cmbDate.Clear
    lstBrand.Clear
    lstRunningIR.Clear

    lstBrand.ColumnCount = 4

    Set lo = GetTableByName(DAILY_TABLE)

    If lo Is Nothing Then
        MsgBox "tblIRDailySummary tidak ditemukan.", vbExclamation
        Exit Sub
    End If

    If lo.DataBodyRange Is Nothing Then Exit Sub

    For i = 1 To lo.DataBodyRange.rows.Count

        v = lo.DataBodyRange.Cells(i, 1).Value

        If Not IsError(v) Then

            If IsDate(v) Then

                dt = Format$(CDate(v), "dd-mmm-yyyy")

                If Not dict.Exists(dt) Then
                    dict.Add dt, True
                    cmbDate.AddItem dt
                End If

            End If

        End If

    Next i

End Sub

' =========================================
' DATE SELECTION
' =========================================

Private Sub cmbDate_Change()

    Dim lo As ListObject
    Dim i As Long
    Dim dt As Date
    Dim v As Variant
    Dim rev As Variant

    lstBrand.Clear
    lstRunningIR.Clear

    If cmbDate.ListIndex < 0 Then Exit Sub

    dt = CDate(cmbDate.Value)

    Set lo = GetTableByName(DAILY_TABLE)

    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    For i = 1 To lo.DataBodyRange.rows.Count

        v = lo.DataBodyRange.Cells(i, 1).Value

        If Not IsError(v) Then

            If IsDate(v) Then

                If CLng(Int(CDbl(CDate(v)))) = _
                   CLng(Int(CDbl(dt))) Then

                    lstBrand.AddItem

                    lstBrand.List(lstBrand.ListCount - 1, 0) = _
                        lo.DataBodyRange.Cells(i, 4).Value

                    lstBrand.List(lstBrand.ListCount - 1, 1) = _
                        lo.DataBodyRange.Cells(i, 5).Value

                    lstBrand.List(lstBrand.ListCount - 1, 2) = _
                        lo.DataBodyRange.Cells(i, 6).Value

                    rev = lo.DataBodyRange.Cells(i, 9).Value

                    If Not IsError(rev) Then
                        If IsNumeric(rev) Then
                            lstBrand.List(lstBrand.ListCount - 1, 3) = _
                                Format$(CDbl(rev), "#,##0")
                        Else
                            lstBrand.List(lstBrand.ListCount - 1, 3) = "N/A"
                        End If
                    Else
                        lstBrand.List(lstBrand.ListCount - 1, 3) = "N/A"
                    End If

                End If

            End If

        End If

    Next i

End Sub

' =========================================
' UPDATE IR
' =========================================

Private Sub cmdUpdateIR_Click()

    UpdateSelectedComponent "IR"

End Sub

' =========================================
' UPDATE BEARING
' =========================================

Private Sub cmdUpdateBearing_Click()

    UpdateSelectedComponent "BEARING"

End Sub

' =========================================
' MAIN UPDATE PROCEDURE
' =========================================

Private Sub UpdateSelectedComponent(ByVal componentType As String)

    Dim loDaily As ListObject
    Dim loMaster As ListObject
    Dim loLife As ListObject

    Dim dt As Date
    Dim machineName As String
    Dim irNo As String
    Dim revFinal As Double

    Dim dailyRow As Long
    Dim lifetimeRow As Long
    Dim dateColumn As Long

    Dim runningCount As Long
    Dim i As Long

    Dim trackerKey As String
    Dim trackerStatus As String

    Dim oldValue As Variant
    Dim oldScreen As Boolean
    Dim oldEvents As Boolean
    Dim oldCalc As XlCalculation

    Dim settingsSaved As Boolean
    Dim writeCompleted As Boolean
    Dim errorMessage As String

    If IsUpdating Then
        MsgBox "Proses update sedang berjalan.", vbExclamation
        Exit Sub
    End If

    If cmbDate.ListIndex < 0 Then
        MsgBox "Pilih tanggal terlebih dahulu.", vbExclamation
        Exit Sub
    End If

    If lstBrand.ListIndex < 0 Then
        MsgBox "Pilih Brand terlebih dahulu.", vbExclamation
        Exit Sub
    End If

    On Error GoTo ErrorHandler

    IsUpdating = True

    Me.cmdUpdateIR.Enabled = False
    Me.cmdUpdateBearing.Enabled = False

    If ThisWorkbook.ReadOnly Then
        Err.Raise vbObjectError + 100, , _
            "Workbook dibuka ReadOnly."
    End If

    Set loDaily = GetTableByName(DAILY_TABLE)
    Set loMaster = GetTableByName(MASTER_TABLE)
    Set loLife = GetTableByName(LIFE_TABLE)

    If loDaily Is Nothing Or _
       loMaster Is Nothing Or _
       loLife Is Nothing Then

        Err.Raise vbObjectError + 101, , _
            "Tabel Lifetime tidak ditemukan."

    End If

    dt = CDate(cmbDate.Value)

    machineName = NormalizeMachine( _
        CStr(lstBrand.List(lstBrand.ListIndex, 0)))

    ' =====================================
    ' CHECK POSTING BLOCK
    ' =====================================

    If IsIRPostingBlocked(dt, machineName) Then

        Err.Raise vbObjectError + 102, , _
            "Tanggal dan mesin masih diblokir." & vbCrLf & _
            "Periksa IR Posting Blocks."

    End If

    ' =====================================
    ' FIND DAILY SUMMARY
    ' =====================================

    dailyRow = FindSelectedSummaryRow(loDaily, dt)

    If dailyRow = 0 Then
        Err.Raise vbObjectError + 103, , _
            "Daily Summary tidak ditemukan atau ambigu."
    End If

    If Not IsNumeric( _
        loDaily.DataBodyRange.Cells(dailyRow, 9).Value) Then

        Err.Raise vbObjectError + 104, , _
            "Revolution Final tidak numerik."

    End If

    revFinal = CDbl( _
        loDaily.DataBodyRange.Cells(dailyRow, 9).Value)

    ' =====================================
    ' CHECK IR POSTED STATUS
    ' =====================================

    If componentType = "IR" Then

        If UCase$(Trim$(CStr( _
            loDaily.DataBodyRange.Cells(dailyRow, 10).Value))) = "YES" Then

            Err.Raise vbObjectError + 105, , _
                "IR sudah Posted To Lifetime = YES."

        End If

    End If

    ' =====================================
    ' FIND RUNNING IR
    ' =====================================

    runningCount = 0
    irNo = ""

    For i = 1 To loMaster.ListRows.Count

        If NormalizeMachine(CStr( _
            loMaster.DataBodyRange.Cells( _
                i, colIdx(loMaster, "MACHINE")).Value)) = _
                machineName Then

            If UCase$(Trim$(CStr( _
                loMaster.DataBodyRange.Cells( _
                    i, colIdx(loMaster, "STATUS")).Value))) = _
                    "RUNNING" Then

                runningCount = runningCount + 1

                irNo = Trim$(CStr( _
                    loMaster.DataBodyRange.Cells( _
                        i, colIdx(loMaster, "NO IR")).Value))

            End If

        End If

    Next i

    If runningCount <> 1 Then

        Err.Raise vbObjectError + 106, , _
            "Jumlah IR RUNNING = " & runningCount & _
            ". Harus tepat satu."

    End If

    ' =====================================
    ' FIND TARGET
    ' =====================================

    dateColumn = FindDateColumn(loLife, dt)

    If dateColumn = 0 Then
        Err.Raise vbObjectError + 107, , _
            "Kolom tanggal tidak ditemukan."
    End If

    lifetimeRow = FindLifetimeComponentRow( _
        loLife, machineName, irNo, componentType)

    If lifetimeRow = 0 Then

        Err.Raise vbObjectError + 108, , _
            "Baris komponen " & componentType & _
            " tidak ditemukan atau tidak unik."

    End If

    ' =====================================
    ' POSTING TRACKER
    ' =====================================

    trackerKey = BuildPostingKey( _
        dt, machineName, irNo, _
        CStr(lstBrand.List(lstBrand.ListIndex, 1)), _
        CStr(lstBrand.List(lstBrand.ListIndex, 2)), _
        componentType)

    trackerStatus = GetPostingStatus(trackerKey)

    If trackerStatus = "YES" Then

        Err.Raise vbObjectError + 109, , _
            componentType & " sudah pernah di-update."

    End If

    ' =====================================
    ' PROTECT EXISTING VALUE
    ' =====================================

    oldValue = loLife.DataBodyRange.Cells( _
        lifetimeRow, dateColumn).Value2

    If IsError(oldValue) Then

        Err.Raise vbObjectError + 110, , _
            "Cell Lifetime mengandung Excel error."

    End If

    If Len(Trim$(CStr(oldValue))) > 0 Then

        If Not IsNumeric(oldValue) Then

            Err.Raise vbObjectError + 111, , _
                "Cell Lifetime berisi data tidak numerik."

        End If

        If Abs(CDbl(oldValue) - revFinal) > 0.000001 Then

            Err.Raise vbObjectError + 112, , _
                "Kolom tanggal sudah berisi Revolution berbeda." & _
                vbCrLf & _
                "Pemeriksaan diperlukan sebelum ditimpa."

        End If

    End If

    ' =====================================
    ' SAVE EXCEL SETTINGS
    ' =====================================

    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldCalc = Application.Calculation

    settingsSaved = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' =====================================
    ' WRITE SELECTED COMPONENT ONLY
    ' =====================================

    loLife.DataBodyRange.Cells( _
        lifetimeRow, dateColumn).Value2 = revFinal

    writeCompleted = True

    ' =====================================
    ' SAVE POSTING TRACKER
    ' =====================================

    SavePostingStatus trackerKey, componentType, revFinal

    If componentType = "IR" Then

        loDaily.DataBodyRange.Cells( _
            dailyRow, 10).Value = "YES"

    End If

    Application.Calculation = oldCalc
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen

    settingsSaved = False

    MsgBox _
        "UPDATE " & componentType & " BERHASIL" & vbCrLf & _
        "Machine: " & machineName & vbCrLf & _
        "No IR: " & irNo & vbCrLf & _
        "Revolution: " & Format$(revFinal, "#,##0"), _
        vbInformation

    GoTo CleanExit

ErrorHandler:

    errorMessage = Err.Description

    On Error Resume Next

    If settingsSaved Then
        Application.Calculation = oldCalc
        Application.EnableEvents = oldEvents
        Application.ScreenUpdating = oldScreen
    End If

    On Error GoTo 0

    MsgBox _
        "UPDATE " & componentType & " GAGAL" & vbCrLf & _
        errorMessage, vbCritical

CleanExit:

    Me.cmdUpdateIR.Enabled = True
    Me.cmdUpdateBearing.Enabled = True

    IsUpdating = False

End Sub

' =========================================
' FIND LIFETIME COMPONENT ROW
' =========================================

Private Function FindLifetimeComponentRow( _
    ByVal lo As ListObject, _
    ByVal machineName As String, _
    ByVal irNo As String, _
    ByVal componentType As String) As Long

    Dim i As Long
    Dim colMachine As Long
    Dim colIR As Long
    Dim colComponent As Long

    Dim targetMachine As String
    Dim targetIR As String
    Dim targetComponent As String

    Dim matchCount As Long
    Dim foundRow As Long

    colMachine = colIdx(lo, "MACHINE")
    colIR = colIdx(lo, "NO IR")
    colComponent = colIdx(lo, "KOMPONEN")

    If colMachine = 0 Or _
       colIR = 0 Or _
       colComponent = 0 Then

        Err.Raise vbObjectError + 120, , _
            "Header MACHINE, NO IR, atau KOMPONEN tidak ditemukan."

    End If

    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.rows.Count

        targetMachine = NormalizeMachine( _
            CStr(lo.DataBodyRange.Cells(i, colMachine).Value))

        targetIR = NormalizeIRNo( _
            CStr(lo.DataBodyRange.Cells(i, colIR).Value))

        targetComponent = UCase$(Trim$( _
            CStr(lo.DataBodyRange.Cells(i, colComponent).Value)))

        If targetMachine = NormalizeMachine(machineName) And _
           targetIR = NormalizeIRNo(irNo) Then

            If componentType = "BEARING" Then

                If targetComponent = "BEARING" Then
                    matchCount = matchCount + 1
                    foundRow = i
                End If

            ElseIf componentType = "IR" Then

                If targetComponent <> "BEARING" And _
                   Len(targetComponent) > 0 Then

                    matchCount = matchCount + 1
                    foundRow = i

                End If

            End If

        End If

    Next i

    If matchCount = 1 Then
        FindLifetimeComponentRow = foundRow
    End If

End Function

' =========================================
' FIND SELECTED SUMMARY ROW
' =========================================

Private Function FindSelectedSummaryRow( _
    ByVal lo As ListObject, _
    ByVal dt As Date) As Long

    Dim i As Long
    Dim matchCount As Long
    Dim foundRow As Long

    Dim machineName As String
    Dim itemCode As String
    Dim brandName As String

    machineName = NormalizeMachine( _
        CStr(lstBrand.List(lstBrand.ListIndex, 0)))

    itemCode = Trim$(CStr( _
        lstBrand.List(lstBrand.ListIndex, 1)))

    brandName = Trim$(CStr( _
        lstBrand.List(lstBrand.ListIndex, 2)))

    For i = 1 To lo.ListRows.Count

        If CLng(Int(CDbl( _
            lo.DataBodyRange.Cells(i, 1).Value))) = _
            CLng(Int(CDbl(dt))) Then

            If NormalizeMachine(CStr( _
                lo.DataBodyRange.Cells(i, 4).Value)) = _
                machineName Then

                If Trim$(CStr( _
                    lo.DataBodyRange.Cells(i, 5).Value)) = _
                    itemCode Then

                    If Trim$(CStr( _
                        lo.DataBodyRange.Cells(i, 6).Value)) = _
                        brandName Then

                        matchCount = matchCount + 1
                        foundRow = i

                    End If

                End If

            End If

        End If

    Next i

    If matchCount = 1 Then
        FindSelectedSummaryRow = foundRow
    End If

End Function

' =========================================
' POSTING TRACKER
' =========================================

Private Function BuildPostingKey( _
    ByVal dt As Date, _
    ByVal machineName As String, _
    ByVal irNo As String, _
    ByVal itemCode As String, _
    ByVal brandName As String, _
    ByVal componentType As String) As String

    BuildPostingKey = _
        Format$(dt, "yyyymmdd") & "|" & _
        NormalizeMachine(machineName) & "|" & _
        NormalizeIRNo(irNo) & "|" & _
        UCase$(Trim$(itemCode)) & "|" & _
        UCase$(Trim$(brandName)) & "|" & _
        UCase$(componentType)

End Function

Private Function GetPostingStatus( _
    ByVal postingKey As String) As String

    Dim ws As Worksheet
    Dim i As Long
    Dim lastRow As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(TRACKER_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    lastRow = ws.Cells(ws.rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRow

        If CStr(ws.Cells(i, 1).Value) = postingKey Then

            GetPostingStatus = UCase$(Trim$( _
                CStr(ws.Cells(i, 4).Value)))

            Exit Function

        End If

    Next i

End Function

Private Sub SavePostingStatus( _
    ByVal postingKey As String, _
    ByVal componentType As String, _
    ByVal revFinal As Double)

    Dim ws As Worksheet
    Dim nextRow As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(TRACKER_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then

        Set ws = ThisWorkbook.Worksheets.Add
        ws.name = TRACKER_SHEET

        ws.Range("A1:E1").Value = Array( _
            "Posting Key", _
            "Component", _
            "Revolution", _
            "Posted", _
            "Timestamp")

    End If

    nextRow = ws.Cells(ws.rows.Count, "A") _
        .End(xlUp).Row + 1

    ws.Cells(nextRow, 1).Value = postingKey
    ws.Cells(nextRow, 2).Value = componentType
    ws.Cells(nextRow, 3).Value = revFinal
    ws.Cells(nextRow, 4).Value = "YES"
    ws.Cells(nextRow, 5).Value = Now

End Sub

' =========================================
' CHANGE STATUS
' =========================================

Private Sub cmdChangeStatus_Click()

    Dim mach As String

    If lstBrand.ListIndex < 0 Then
        MsgBox "Pilih data terlebih dahulu.", vbExclamation
        Exit Sub
    End If

    mach = CStr(lstBrand.List(lstBrand.ListIndex, 0))

    frmIRStatus2.LoadMachine mach
    frmIRStatus2.Show

End Sub

' =========================================
' IR RUNNING + POSISI PU
' =========================================

Private Sub lstBrand_Click()

    Dim loIR As ListObject
    Dim i As Long

    Dim machineName As String
    Dim irNo As String
    Dim ukuran As String
    Dim posisiPU As String

    Dim colMachine As Long
    Dim colIR As Long
    Dim colUkuran As Long
    Dim colStatus As Long
    Dim colPU As Long

    lstRunningIR.Clear

    If lstBrand.ListIndex = -1 Then Exit Sub

    machineName = NormalizeMachine( _
        CStr(lstBrand.List(lstBrand.ListIndex, 0)))

    Set loIR = GetTableByName("Table4")

    If loIR Is Nothing Then
        MsgBox "Table4 tidak ditemukan.", vbExclamation
        Exit Sub
    End If

    If loIR.DataBodyRange Is Nothing Then Exit Sub

    colMachine = colIdx(loIR, "MACHINE")
    colIR = colIdx(loIR, "NO IR")
    colUkuran = colIdx(loIR, "UKURAN")
    colStatus = colIdx(loIR, "STATUS")
    colPU = colIdx(loIR, "PU")

    If colMachine = 0 Or _
       colIR = 0 Or _
       colUkuran = 0 Or _
       colStatus = 0 Or _
       colPU = 0 Then

        MsgBox _
            "Kolom MACHINE, NO IR, UKURAN, STATUS, " & _
            "atau PU tidak ditemukan pada Table4.", _
            vbCritical

        Exit Sub

    End If

    For i = 1 To loIR.DataBodyRange.rows.Count

        If NormalizeMachine(CStr( _
            loIR.DataBodyRange.Cells(i, colMachine).Value)) = _
            machineName Then

            If UCase$(Trim$(CStr( _
                loIR.DataBodyRange.Cells(i, colStatus).Value))) = _
                "RUNNING" Then

                irNo = Trim$(CStr( _
                    loIR.DataBodyRange.Cells(i, colIR).Value))

                ukuran = Trim$(CStr( _
                    loIR.DataBodyRange.Cells(i, colUkuran).Value))

                posisiPU = Trim$(CStr( _
                    loIR.DataBodyRange.Cells(i, colPU).Value))

                If posisiPU = "" Then
                    posisiPU = "PU BELUM DIISI"
                End If

                lstRunningIR.AddItem _
                    irNo & " | " & _
                    ukuran & " | " & _
                    posisiPU

            End If

        End If

    Next i

End Sub

' =========================================
' CANCEL
' =========================================

Private Sub cmdCancel_Click()

    If IsUpdating Then
        MsgBox "Proses update sedang berjalan.", vbExclamation
        Exit Sub
    End If

    Unload Me

End Sub

' =========================================
' NORMALIZATION
' =========================================

Private Function NormalizeMachine( _
    ByVal v As String) As String

    v = UCase$(Trim$(v))
    v = Replace$(v, " ", "")
    v = Replace$(v, "-", "")

    Select Case v

        Case "KCH1", "KC1"
            NormalizeMachine = "KC1"

        Case "KCH2", "KC2"
            NormalizeMachine = "KC2"

        Case "LMNC", "LEMANIC"
            NormalizeMachine = "LEMANIC"

        Case "RVRA", "RIVIERA"
            NormalizeMachine = "RIVIERA"

        Case Else
            NormalizeMachine = v

    End Select

End Function

Private Function NormalizeIRNo( _
    ByVal v As String) As String

    NormalizeIRNo = Replace$( _
        UCase$(Trim$(v)), " ", "")

End Function

' =========================================
' FIND DATE COLUMN
' =========================================

Private Function FindDateColumn( _
    ByVal loLife As ListObject, _
    ByVal dt As Date) As Long

    Dim i As Long
    Dim hdr As Variant

    For i = 1 To loLife.ListColumns.Count

        hdr = loLife.HeaderRowRange.Cells(1, i).Value

        If IsDate(hdr) Then

            If CLng(Int(CDbl(CDate(hdr)))) = _
                CLng(Int(CDbl(dt))) Then

                FindDateColumn = i
                Exit Function

            End If

        End If

    Next i

End Function

' =========================================
' REFRESH RUNNING IR
' =========================================

Public Sub RefreshRunningIR()

    Call lstBrand_Click

End Sub
