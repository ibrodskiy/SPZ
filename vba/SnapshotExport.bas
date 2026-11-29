Attribute VB_Name = "SnapshotExport"
Option Explicit

' ============================================================================
'  GENERATED FILE - DO NOT EDIT.
'  Source: vba/src/SnapshotExport.src.bas (Russian, readable).
'  Rebuild: python tools/build_vba.py
'  Russian strings inside R(...) are UTF-16 hex codes decoded by ChrW.
' ============================================================================

' ============================================================================
'  Sborka snimka dannyh (shema v1) iz rabochey knigi i sohranenie v JSON.
'
'  Chto delaet modul:
'    PreExportCheck       - proveryaet dannye i vozvraschaet spisok problem
'                           (pusto = mozhno vygruzhat);
'    BuildSnapshotJson    - sobiraet JSON strokoy;
'    ExportSnapshotToFile - proverka, dialog vybora fayla, zapis UTF-8
'                           bez BOM, itogovoe soobschenie;
'    SaveSnapshotToFile   - to zhe bez dialoga (dlya avtomaticheskoy proverki).
'
'  Vnimanie: v JSON popadayut kody dostupa sotrudnikov. Fayl snimka nelzya
'  kommitit v git, peresylat po pochte i skladyvat v obschie papki.
'  Vse FIO v shablone - vymyshlennye demonstracionnye dannye.
' ============================================================================

' ---------------------------- listy knigi -----------------------------------
Private mSheetSettings As String
Private mSheetKinds As String
Private mSheetPositionTrainings As String
Private mSheetDocuments As String
Private mSheetDocumentPositions As String
Private mSheetEmployees As String
Private mSheetRecords As String
Private mSheetAcks As String

' ---------------------------- kolonki ---------------------------------------
' Sotrudniki
Private Const EMP_ID As Long = 1
Private Const EMP_CODE As Long = 2
Private Const EMP_NAME As Long = 3
Private Const EMP_POSITION As Long = 4
Private Const EMP_STATUS As Long = 6
Private Const EMP_EMAIL As Long = 7

' Vidy_obucheniya
Private Const KIND_NAME As Long = 1
Private Const KIND_PERIOD As Long = 2
Private Const KIND_PERPETUAL As Long = 3
Private Const KIND_THRESHOLD As Long = 4
Private Const KIND_ACTUAL As Long = 5

' Dokumenty
Private Const DOC_NAME As Long = 1
Private Const DOC_NUMBER As Long = 2
Private Const DOC_FOR_ALL As Long = 3
Private Const DOC_ACTUAL As Long = 4
Private Const DOC_DUE As Long = 5

' Zapisi
Private Const REC_EMPLOYEE As Long = 1
Private Const REC_KIND As Long = 3
Private Const REC_PASSED As Long = 6
Private Const REC_LAST_DATE As Long = 7
Private Const REC_CLARIFICATION As Long = 12
Private Const REC_SCHEDULED As Long = 14
Private Const REC_PLACE As Long = 15
Private Const REC_PUBLISH As Long = 16

' Oznakomlenie
Private Const ACK_EMPLOYEE As Long = 1
Private Const ACK_DOCUMENT As Long = 3
Private Const ACK_FLAG As Long = 4
Private Const ACK_DATE As Long = 5
Private Const ACK_PUBLISH As Long = 8

' ---------------------------- pravila shemy ---------------------------------
Private Const SCHEMA_VERSION As Long = 1
Private Const CODE_ALPHABET As String = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"
Private Const MIN_THRESHOLD As Long = 1
Private Const MAX_THRESHOLD As Long = 365
Private Const MIN_STALE As Long = 1
Private Const MAX_STALE As Long = 60
Private Const MAX_PROBLEMS As Long = 40

' ---------------------------- tipy ------------------------------------------
' Type obyazan stoyat v razdele obyavleniy - do pervoy procedury, inache VBA
' soobschaet "User-defined type not defined" na kazhdom ispolzovanii tipa.
Private Type SettingsData
    DefaultThreshold As Long
    StaleDays As Long
    SchemaVersion As Long
    ResponsibleName As String
    ResponsibleEmail As String
    ResponsiblePhone As String
    SiteUrl As String
End Type

' ---------------------------- sostoyanie vyzova ------------------------------
Private mSettings As SettingsData
Private mKinds As Variant
Private mPositions As Variant
Private mDocuments As Variant
Private mDocumentPositions As Variant
Private mEmployees As Variant
Private mRecords As Variant
Private mAcks As Variant

Private mEmployeesCount As Long
Private mTrainingsCount As Long
Private mDocumentsCount As Long

Private mRecordsUsed As Long
Private mAcksUsed As Long

Private mProblems As String
Private mProblemCount As Long

' ---------------------------- teksty ----------------------------------------
' Vse russkie stroki zapisany zdes kak argumenty funkcii R. Ona sobiraet stroku
' iz 16-richnyh kodov UTF-16, a tools/build_vba.py zamenyaet argumenty kodami.
' Poetomu sobrannyy modul sostoit tolko iz ASCII i korrektno importiruetsya
' v redaktor VBA na lyuboy lokali Windows.
Private mYes As String
Private mNo As String
Private mDismissed As String
Private mTitleCheck As String
Private mTitleExport As String

' Sobiraet vse russkie teksty modulya. Vyzyvaetsya pered rabotoy s knigoy.
Private Sub InitText()
    If Len(mYes) > 0 Then Exit Sub

    mSheetSettings = R("041D0430044104420440043E0439043A0438")
    mSheetKinds = R("041204380434044B005F043E0431044304470435043D0438044F")
    mSheetPositionTrainings = R("0414043E043B0436043D043E04410442044C005F041E0431044304470435043D0438044F")
    mSheetDocuments = R("0414043E043A0443043C0435043D0442044B")
    mSheetDocumentPositions = R("0414043E043A0443043C0435043D0442005F0414043E043B0436043D043E044104420438")
    mSheetEmployees = R("0421043E0442044004430434043D0438043A0438")
    mSheetRecords = R("04170430043F043804410438")
    mSheetAcks = R("041E0437043D0430043A043E043C043B0435043D04380435")

    mYes = R("04140430")
    mNo = R("041D04350442")
    mDismissed = R("04230432043E043B0435043D")

    mTitleCheck = R("041F0440043E043204350440043A04300020043F043504400435043400200432044B0433044004430437043A043E0439")
    mTitleExport = R("0412044B0433044004430437043A043000200441043D0438043C043A0430")
End Sub

''' Sobiraet stroku iz 16-richnyh kodov UTF-16: "041D0430" -> "Na".
Private Function R(ByVal hexCodes As String) As String
    Dim index As Long
    Dim result As String

    For index = 1 To Len(hexCodes) Step 4
        result = result & ChrW(CLng("&H" & Mid$(hexCodes, index, 4)))
    Next index

    R = result
End Function

' ============================================================================
'  Publichnye procedury
' ============================================================================

''' Sohranyaet snimok v vybrannyy fayl: snachala proverka dannyh, potom zapis.
Public Sub ExportSnapshotToFile()
    Dim problems As String
    Dim warnings As String
    Dim json As String
    Dim chosen As Variant
    Dim targetPath As String

    problems = PreExportCheck()
    If Len(problems) > 0 Then
        MsgBox R("0412044B0433044004430437043A04300020043E0442043C0435043D0435043D0430002E002004180441043F044004300432044C044204350020043F0440043E0431043B0435043C044B003A") & vbCrLf & vbCrLf & problems, _
               vbExclamation, R("041F0440043E043204350440043A04300020043F043504400435043400200432044B0433044004430437043A043E0439")
        Exit Sub
    End If

    chosen = Application.GetSaveAsFilename( _
        InitialFileName:=DefaultExportPath(), _
        FileFilter:="JSON (*.json), *.json", _
        Title:=R("0421043E044504400430043D04380442044C00200441043D0438043C043E043A002004340430043D043D044B0445"))

    If VarType(chosen) = vbBoolean Then Exit Sub
    If Len(CStr(chosen)) = 0 Then Exit Sub

    targetPath = CStr(chosen)
    json = BuildSnapshotJson()
    WriteUtf8NoBom targetPath, json

    warnings = GetExportWarnings()
    MsgBox R("0421043D0438043C043E043A00200441043E044504400430043D0451043D002E") & vbCrLf & vbCrLf & _
           R("0421043E0442044004430434043D0438043A043E0432003A0020") & mEmployeesCount & vbCrLf & _
           R("041E0431044304470435043D04380439003A0020") & mTrainingsCount & vbCrLf & _
           R("0414043E043A0443043C0435043D0442043E0432003A0020") & mDocumentsCount & vbCrLf & vbCrLf & _
           R("042404300439043B003A0020") & targetPath & vbCrLf & vbCrLf & _
           R("04120020044404300439043B04350020043504410442044C0020043A043E0434044B00200434043E044104420443043F0430003A0020043D04350020043F0435044004350441044B043B0430043904420435002004350433043E002004380020043D043500200434043E043104300432043B044F043904420435002004320020006700690074002E") & _
           IIf(Len(warnings) > 0, vbCrLf & vbCrLf & R("041E043104400430044204380442043500200432043D0438043C0430043D04380435003A") & vbCrLf & warnings, ""), _
           vbInformation, R("0412044B0433044004430437043A043000200441043D0438043C043A0430")
End Sub

''' Sohranyaet snimok v ukazannyy fayl bez dialogov (udobno dlya avtomaticheskoy proverki).
Public Sub SaveSnapshotToFile(ByVal filePath As String)
    Dim json As String
    json = BuildSnapshotJson()
    WriteUtf8NoBom filePath, json
End Sub

''' Sobiraet JSON snimka. Pustaya stroka problem ne trebuetsya - vyzyvayte posle PreExportCheck.
Public Function BuildSnapshotJson() As String
    Dim employeesJson As String
    Dim employeeJson As String
    Dim i As Long
    Dim first As Boolean

    LoadData

    mEmployeesCount = 0
    mTrainingsCount = 0
    mDocumentsCount = 0
    first = True

    For i = 1 To UBound(mEmployees, 1)
        If IsWorkingEmployee(i) Then
            employeeJson = BuildEmployeeJson(i)
            If first Then
                employeesJson = employeeJson
                first = False
            Else
                employeesJson = employeesJson & "," & vbCrLf & employeeJson
            End If
            mEmployeesCount = mEmployeesCount + 1
        End If
    Next i

    BuildSnapshotJson = "{" & vbCrLf & _
        "  ""schema_version"": " & SCHEMA_VERSION & "," & vbCrLf & _
        "  ""generated_at"": " & JsonString(GeneratedAtIso()) & "," & vbCrLf & _
        "  ""settings"": {" & vbCrLf & _
        "    ""default_threshold"": " & mSettings.DefaultThreshold & "," & vbCrLf & _
        "    ""stale_days"": " & mSettings.StaleDays & "," & vbCrLf & _
        "    ""responsible"": {" & vbCrLf & _
        "      ""name"": " & JsonString(mSettings.ResponsibleName) & "," & vbCrLf & _
        "      ""email"": " & JsonString(mSettings.ResponsibleEmail) & "," & vbCrLf & _
        "      ""phone"": " & JsonString(mSettings.ResponsiblePhone) & vbCrLf & _
        "    }," & vbCrLf & _
        "    ""site_url"": " & JsonString(mSettings.SiteUrl) & vbCrLf & _
        "  }," & vbCrLf & _
        "  ""employees"": [" & vbCrLf & employeesJson & vbCrLf & "  ]" & vbCrLf & "}"
End Function

''' Proverka dannyh pered vygruzkoy. Vozvraschaet tekst problem; pustaya stroka - vse v poryadke.
Public Function PreExportCheck() As String
    Dim missing As String

    mProblems = ""
    mProblemCount = 0

    missing = MissingSheets()
    If Len(missing) > 0 Then
        PreExportCheck = missing
        Exit Function
    End If

    LoadData

    CheckSettings
    CheckKinds
    CheckEmployees
    CheckRecords
    CheckAcks

    If mProblemCount >= MAX_PROBLEMS Then
        mProblems = mProblems & R("201400202026043800200434044004430433043804350020043F0440043E0431043B0435043C044B00200028043F043E043A043004370430043D044B0020043F043504400432044B04350020") & MAX_PROBLEMS & ")." & vbCrLf
    End If

    PreExportCheck = mProblems
End Function

''' Nekritichnye zamechaniya: vygruzku ne blokiruyut, pokazyvayutsya v itogovom soobschenii.
Public Function GetExportWarnings() As String
    Dim result As String

    LoadData

    If Len(mSettings.ResponsibleName) = 0 Then
        result = result & R("20140020041D0430044104420440043E0439043A0438003A0020043D0435002004370430043F043E043B043D0435043D043E002004240418041E0020043E04420432043504420441044204320435043D043D043E0433043E002E") & vbCrLf
    End If
    If Len(mSettings.ResponsibleEmail) = 0 Then
        result = result & R("20140020041D0430044104420440043E0439043A0438003A0020043D0435002004370430043F043E043B043D0435043D00200065006D00610069006C0020043E04420432043504420441044204320435043D043D043E0433043E002E") & vbCrLf
    End If
    If Len(mSettings.ResponsiblePhone) = 0 Then
        result = result & R("20140020041D0430044104420440043E0439043A0438003A0020043D0435002004370430043F043E043B043D0435043D002004420435043B04350444043E043D0020043E04420432043504420441044204320435043D043D043E0433043E002E") & vbCrLf
    End If
    If Len(mSettings.SiteUrl) = 0 Then
        result = result & R("20140020041D0430044104420440043E0439043A0438003A0020043D0435002004370430043F043E043B043D0435043D002004300434044004350441002004410430043904420430002E") & vbCrLf
    End If

    GetExportWarnings = result
End Function

' ============================================================================
'  Zagruzka dannyh knigi
' ============================================================================

Private Sub LoadData()
    InitText
    mSettings = LoadSettings()
    mKinds = ReadSheet(mSheetKinds, 2, 100, 6)
    mPositions = ReadSheet(mSheetPositionTrainings, 2, 500, 2)
    mDocuments = ReadSheet(mSheetDocuments, 2, 200, 6)
    mDocumentPositions = ReadSheet(mSheetDocumentPositions, 2, 500, 2)
    mEmployees = ReadSheet(mSheetEmployees, 2, 301, 7)
    mRecords = ReadSheet(mSheetRecords, 2, 2001, 17)
    mAcks = ReadSheet(mSheetAcks, 2, 3001, 8)

    ' Kolonki "Publikovat" - formuly: pereschityvaem, chtoby ne chitat ustarevshie znacheniya.
    On Error Resume Next
    Application.Calculate
    On Error GoTo 0

    mRecordsUsed = UsedRows(mRecords, REC_EMPLOYEE)
    mAcksUsed = UsedRows(mAcks, ACK_EMPLOYEE)
End Sub

''' Nomer posledney zapolnennoy stroki v massive po ukazannoy kolonke.
Private Function UsedRows(ByRef data As Variant, ByVal columnIndex As Long) As Long
    Dim i As Long

    For i = UBound(data, 1) To 1 Step -1
        If Len(CellText(data, i, columnIndex)) > 0 Then
            UsedRows = i
            Exit Function
        End If
    Next i

    UsedRows = 0
End Function

Private Function LoadSettings() As SettingsData
    Dim result As SettingsData
    Dim sheet As Worksheet

    Set sheet = GetSheet(mSheetSettings)

    result.DefaultThreshold = NumberOrZero(sheet.Range("B2").Value)
    result.StaleDays = NumberOrZero(sheet.Range("B7").Value)
    result.SchemaVersion = NumberOrZero(sheet.Range("B8").Value)
    result.ResponsibleName = Trim$(CStrOrEmpty(sheet.Range("B3").Value))
    result.ResponsibleEmail = Trim$(CStrOrEmpty(sheet.Range("B4").Value))
    result.ResponsiblePhone = Trim$(CStrOrEmpty(sheet.Range("B5").Value))
    result.SiteUrl = Trim$(CStrOrEmpty(sheet.Range("B6").Value))

    LoadSettings = result
End Function

Private Function ReadSheet(ByVal sheetName As String, ByVal firstRow As Long, ByVal lastRow As Long, ByVal lastColumn As Long) As Variant
    Dim sheet As Worksheet

    Set sheet = GetSheet(sheetName)
    ReadSheet = sheet.Range(sheet.Cells(firstRow, 1), sheet.Cells(lastRow, lastColumn)).Value
End Function

Private Function GetSheet(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If GetSheet Is Nothing Then
        Err.Raise vbObjectError + 513, "SnapshotExport", R("041D04350020043D0430043904340435043D0020043B043804410442002000AB") & sheetName & R("00BB002E")
    End If
End Function

Private Function MissingSheets() As String
    InitText
    Dim names As Variant
    Dim i As Long
    Dim result As String

    names = Array(mSheetSettings, mSheetKinds, mSheetPositionTrainings, mSheetDocuments, _
                  mSheetDocumentPositions, mSheetEmployees, mSheetRecords, mSheetAcks)

    For i = LBound(names) To UBound(names)
        If Not SheetExists(CStr(names(i))) Then
            result = result & R("2014002004120020043A043D0438043304350020043D043504420020043B0438044104420430002000AB") & CStr(names(i)) & R("00BB002E") & vbCrLf
        End If
    Next i

    MissingSheets = result
End Function

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim sheet As Worksheet

    On Error Resume Next
    Set sheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    SheetExists = Not (sheet Is Nothing)
End Function

' ============================================================================
'  Sotrudnik: otbor
' ============================================================================

Private Function IsWorkingEmployee(ByVal employeeIndex As Long) As Boolean
    Dim employeeName As String
    Dim status As String

    employeeName = CellText(mEmployees, employeeIndex, EMP_NAME)
    status = CellText(mEmployees, employeeIndex, EMP_STATUS)

    IsWorkingEmployee = (Len(employeeName) > 0 And Len(status) > 0 And status <> mDismissed)
End Function

Private Function FindEmployee(ByVal employeeId As String) As Long
    Dim i As Long

    If Len(employeeId) = 0 Then
        FindEmployee = 0
        Exit Function
    End If

    For i = 1 To UBound(mEmployees, 1)
        If CellText(mEmployees, i, EMP_ID) = employeeId Then
            FindEmployee = i
            Exit Function
        End If
    Next i

    FindEmployee = 0
End Function

' ============================================================================
'  Sotrudnik: JSON
' ============================================================================

Private Function BuildEmployeeJson(ByVal employeeIndex As Long) As String
    Dim employeeId As String
    Dim code As String
    Dim employeeName As String
    Dim position As String
    Dim email As String
    Dim trainingsJson As String
    Dim documentsJson As String
    Dim trainingsCount As Long
    Dim documentsCount As Long

    employeeId = CellText(mEmployees, employeeIndex, EMP_ID)
    code = CellText(mEmployees, employeeIndex, EMP_CODE)
    employeeName = CellText(mEmployees, employeeIndex, EMP_NAME)
    position = CellText(mEmployees, employeeIndex, EMP_POSITION)
    email = CellText(mEmployees, employeeIndex, EMP_EMAIL)

    trainingsJson = BuildTrainingsJson(employeeIndex, trainingsCount)
    documentsJson = BuildDocumentsJson(employeeIndex, documentsCount)
    mTrainingsCount = mTrainingsCount + trainingsCount
    mDocumentsCount = mDocumentsCount + documentsCount

    BuildEmployeeJson = "    {" & vbCrLf & _
        "      ""id"": " & JsonString(employeeId) & "," & vbCrLf & _
        "      ""code"": " & JsonString(code) & "," & vbCrLf & _
        "      ""name"": " & JsonString(employeeName) & "," & vbCrLf & _
        "      ""position"": " & JsonString(position) & "," & vbCrLf & _
        "      ""email"": " & JsonString(email) & "," & vbCrLf & _
        "      ""trainings"": [" & vbCrLf & trainingsJson & vbCrLf & "      ]," & vbCrLf & _
        "      ""documents"": [" & vbCrLf & documentsJson & vbCrLf & "      ]" & vbCrLf & _
        "    }"
End Function

''' Obucheniya sotrudnika: obyazatelnye po dolzhnosti + zapisi s "Publikovat = Da".
Private Function BuildTrainingsJson(ByVal employeeIndex As Long, ByRef itemCount As Long) As String
    Dim employeeId As String
    Dim position As String
    Dim names() As String
    Dim recordRows() As Long
    Dim total As Long
    Dim i As Long
    Dim kindIndex As Long
    Dim kindName As String
    Dim result As String
    Dim item As String

    employeeId = CellText(mEmployees, employeeIndex, EMP_ID)
    position = CellText(mEmployees, employeeIndex, EMP_POSITION)

    total = 0
    ReDim names(1 To 1)
    ReDim recordRows(1 To 1)

    For i = 1 To UBound(mPositions, 1)
        If CellText(mPositions, i, 1) = position Then
            kindName = CellText(mPositions, i, 2)
            kindIndex = FindKind(kindName)
            If kindIndex > 0 Then
                If IsYes(mKinds(kindIndex, KIND_ACTUAL)) Then
                    AddTrainingName names, recordRows, total, kindName, 0
                End If
            End If
        End If
    Next i

    For i = 1 To mRecordsUsed
        If CellText(mRecords, i, REC_EMPLOYEE) = employeeId Then
            If CellText(mRecords, i, REC_PUBLISH) = mYes Then
                kindName = CellText(mRecords, i, REC_KIND)
                kindIndex = FindKind(kindName)
                If kindIndex > 0 Then
                    AddTrainingName names, recordRows, total, kindName, i
                End If
            End If
        End If
    Next i

    For i = 1 To total
        item = BuildTrainingJson(names(i), recordRows(i))
        If Len(result) > 0 Then
            result = result & "," & vbCrLf
        End If
        result = result & item
    Next i

    itemCount = total
    BuildTrainingsJson = result
End Function

Private Sub AddTrainingName(ByRef names() As String, ByRef recordRows() As Long, _
                            ByRef total As Long, ByVal trainingName As String, ByVal recordRow As Long)
    Dim index As Long

    index = IndexOfName(names, total, trainingName)
    If index = 0 Then
        total = total + 1
        ReDim Preserve names(1 To total)
        ReDim Preserve recordRows(1 To total)
        names(total) = trainingName
        recordRows(total) = recordRow
    ElseIf recordRows(index) = 0 And recordRow > 0 Then
        recordRows(index) = recordRow
    End If
End Sub

Private Function IndexOfName(ByRef names() As String, ByVal total As Long, ByVal itemName As String) As Long
    Dim i As Long

    For i = 1 To total
        If names(i) = itemName Then
            IndexOfName = i
            Exit Function
        End If
    Next i

    IndexOfName = 0
End Function

Private Function BuildTrainingJson(ByVal kindName As String, ByVal recordRow As Long) As String
    Dim kindIndex As Long
    Dim perpetual As Boolean
    Dim threshold As Long
    Dim periodMonths As Long
    Dim recordPassed As Boolean
    Dim recordClarification As Boolean
    Dim lastDate As Date
    Dim hasLastDate As Boolean
    Dim scheduledDate As Date
    Dim hasScheduledDate As Boolean
    Dim place As String
    Dim validUntilJson As String
    Dim lastDateJson As String
    Dim scheduledDateJson As String
    Dim passedJson As String
    Dim clarificationJson As String

    kindIndex = FindKind(kindName)
    perpetual = IsYes(mKinds(kindIndex, KIND_PERPETUAL))
    periodMonths = NumberOrZero(mKinds(kindIndex, KIND_PERIOD))
    threshold = KindThreshold(kindIndex)

    If recordRow > 0 Then
        recordPassed = (CellText(mRecords, recordRow, REC_PASSED) = mYes)
        recordClarification = (CellText(mRecords, recordRow, REC_CLARIFICATION) = mYes)
        hasLastDate = TryDateValue(mRecords(recordRow, REC_LAST_DATE), lastDate)
        hasScheduledDate = TryDateValue(mRecords(recordRow, REC_SCHEDULED), scheduledDate)
        place = CellText(mRecords, recordRow, REC_PLACE)
    End If

    ' "Proydeno" znachimo tolko dlya bessrochnyh obucheniy.
    passedJson = "false"
    If perpetual And recordPassed Then
        passedJson = "true"
    End If

    clarificationJson = "false"
    If recordClarification Then
        clarificationJson = "true"
    End If

    lastDateJson = "null"
    If hasLastDate Then
        lastDateJson = JsonString(IsoDate(lastDate))
    End If

    validUntilJson = "null"
    If Not perpetual Then
        If hasLastDate And periodMonths > 0 Then
            validUntilJson = JsonString(IsoDate(AddMonthsDate(lastDate, periodMonths)))
        End If
    End If

    scheduledDateJson = "null"
    If hasScheduledDate Then
        scheduledDateJson = JsonString(IsoDate(scheduledDate))
    End If

    BuildTrainingJson = "        {" & vbCrLf & _
        "          ""name"": " & JsonString(kindName) & "," & vbCrLf & _
        "          ""perpetual"": " & BoolJson(perpetual) & "," & vbCrLf & _
        "          ""passed"": " & passedJson & "," & vbCrLf & _
        "          ""last_date"": " & lastDateJson & "," & vbCrLf & _
        "          ""valid_until"": " & validUntilJson & "," & vbCrLf & _
        "          ""threshold_days"": " & threshold & "," & vbCrLf & _
        "          ""needs_clarification"": " & clarificationJson & "," & vbCrLf & _
        "          ""scheduled_date"": " & scheduledDateJson & "," & vbCrLf & _
        "          ""scheduled_place"": " & JsonString(place) & vbCrLf & _
        "        }"
End Function

''' Dokumenty sotrudnika: obyazatelnye + stroki "Oznakomleniya" s "Publikovat = Da".
Private Function BuildDocumentsJson(ByVal employeeIndex As Long, ByRef itemCount As Long) As String
    Dim employeeId As String
    Dim position As String
    Dim names() As String
    Dim ackRows() As Long
    Dim total As Long
    Dim i As Long
    Dim documentName As String
    Dim result As String
    Dim item As String

    employeeId = CellText(mEmployees, employeeIndex, EMP_ID)
    position = CellText(mEmployees, employeeIndex, EMP_POSITION)

    total = 0
    ReDim names(1 To 1)
    ReDim ackRows(1 To 1)

    ' dokumenty, naznachennye dolzhnosti
    For i = 1 To UBound(mDocumentPositions, 1)
        If CellText(mDocumentPositions, i, 2) = position Then
            documentName = CellText(mDocumentPositions, i, 1)
            If FindDocument(documentName) > 0 Then
                If IsActualDocument(documentName) And Not IsDocumentForAll(documentName) Then
                    AddDocumentName names, ackRows, total, documentName, 0
                End If
            End If
        End If
    Next i

    ' dokumenty dlya vseh dolzhnostey
    For i = 1 To UBound(mDocuments, 1)
        documentName = CellText(mDocuments, i, DOC_NAME)
        If Len(documentName) > 0 Then
            If IsYes(mDocuments(i, DOC_ACTUAL)) And IsYes(mDocuments(i, DOC_FOR_ALL)) Then
                AddDocumentName names, ackRows, total, documentName, 0
            End If
        End If
    Next i

    ' oznakomleniya sotrudnika
    For i = 1 To mAcksUsed
        If CellText(mAcks, i, ACK_EMPLOYEE) = employeeId Then
            If CellText(mAcks, i, ACK_PUBLISH) = mYes Then
                documentName = CellText(mAcks, i, ACK_DOCUMENT)
                If FindDocument(documentName) > 0 Then
                    AddDocumentName names, ackRows, total, documentName, i
                End If
            End If
        End If
    Next i

    For i = 1 To total
        item = BuildDocumentJson(names(i), ackRows(i))
        If Len(result) > 0 Then
            result = result & "," & vbCrLf
        End If
        result = result & item
    Next i

    itemCount = total
    BuildDocumentsJson = result
End Function

Private Sub AddDocumentName(ByRef names() As String, ByRef ackRows() As Long, _
                            ByRef total As Long, ByVal documentName As String, ByVal ackRow As Long)
    Dim index As Long

    index = IndexOfName(names, total, documentName)
    If index = 0 Then
        total = total + 1
        ReDim Preserve names(1 To total)
        ReDim Preserve ackRows(1 To total)
        names(total) = documentName
        ackRows(total) = ackRow
    ElseIf ackRows(index) = 0 And ackRow > 0 Then
        ackRows(index) = ackRow
    End If
End Sub

Private Function BuildDocumentJson(ByVal documentName As String, ByVal ackRow As Long) As String
    Dim documentIndex As Long
    Dim number As String
    Dim acknowledged As Boolean
    Dim ackDate As Date
    Dim hasAckDate As Boolean
    Dim dueDate As Date
    Dim hasDueDate As Boolean
    Dim ackDateJson As String
    Dim dueDateJson As String
    Dim acknowledgedJson As String

    documentIndex = FindDocument(documentName)
    number = CellText(mDocuments, documentIndex, DOC_NUMBER)

    If ackRow > 0 Then
        acknowledged = (CellText(mAcks, ackRow, ACK_FLAG) = mYes)
        hasAckDate = TryDateValue(mAcks(ackRow, ACK_DATE), ackDate)
    End If

    hasDueDate = TryDateValue(mDocuments(documentIndex, DOC_DUE), dueDate)

    acknowledgedJson = "false"
    If acknowledged Then
        acknowledgedJson = "true"
    End If

    ackDateJson = "null"
    If hasAckDate Then
        ackDateJson = JsonString(IsoDate(ackDate))
    End If

    dueDateJson = "null"
    If hasDueDate Then
        dueDateJson = JsonString(IsoDate(dueDate))
    End If

    BuildDocumentJson = "        {" & vbCrLf & _
        "          ""name"": " & JsonString(documentName) & "," & vbCrLf & _
        "          ""number"": " & JsonString(number) & "," & vbCrLf & _
        "          ""acknowledged"": " & acknowledgedJson & "," & vbCrLf & _
        "          ""ack_date"": " & ackDateJson & "," & vbCrLf & _
        "          ""due_date"": " & dueDateJson & vbCrLf & _
        "        }"
End Function

' ============================================================================
'  Spravochniki: poisk
' ============================================================================

Private Function FindKind(ByVal kindName As String) As Long
    Dim i As Long

    If Len(kindName) = 0 Then
        FindKind = 0
        Exit Function
    End If

    For i = 1 To UBound(mKinds, 1)
        If CellText(mKinds, i, KIND_NAME) = kindName Then
            FindKind = i
            Exit Function
        End If
    Next i

    FindKind = 0
End Function

Private Function FindDocument(ByVal documentName As String) As Long
    Dim i As Long

    If Len(documentName) = 0 Then
        FindDocument = 0
        Exit Function
    End If

    For i = 1 To UBound(mDocuments, 1)
        If CellText(mDocuments, i, DOC_NAME) = documentName Then
            FindDocument = i
            Exit Function
        End If
    Next i

    FindDocument = 0
End Function

Private Function IsActualDocument(ByVal documentName As String) As Boolean
    Dim index As Long

    index = FindDocument(documentName)
    If index = 0 Then Exit Function
    IsActualDocument = IsYes(mDocuments(index, DOC_ACTUAL))
End Function

Private Function IsDocumentForAll(ByVal documentName As String) As Boolean
    Dim index As Long

    index = FindDocument(documentName)
    If index = 0 Then Exit Function
    IsDocumentForAll = IsYes(mDocuments(index, DOC_FOR_ALL))
End Function

''' Porog obucheniya: svoy porog vida, inache obschiy porog iz "Nastroek".
Private Function KindThreshold(ByVal kindIndex As Long) As Long
    Dim threshold As Long

    threshold = NumberOrZero(mKinds(kindIndex, KIND_THRESHOLD))
    If threshold >= MIN_THRESHOLD And threshold <= MAX_THRESHOLD Then
        KindThreshold = threshold
    Else
        KindThreshold = mSettings.DefaultThreshold
    End If
End Function

' ============================================================================
'  Proverki pered vygruzkoy
' ============================================================================

Private Sub AddProblem(ByVal message As String)
    If mProblemCount >= MAX_PROBLEMS Then Exit Sub
    mProblemCount = mProblemCount + 1
    mProblems = mProblems & R("20140020") & message & vbCrLf
End Sub

Private Sub CheckSettings()
    If mSettings.DefaultThreshold < MIN_THRESHOLD Or mSettings.DefaultThreshold > MAX_THRESHOLD Then
        AddProblem R("041D0430044104420440043E0439043A0438003A0020043E04310449043804390020043F043E0440043E0433002000AB0421043A043E0440043E002004410440043E043A00BB00200434043E043B04360435043D00200431044B0442044C002004460435043B044B043C0020044704380441043B043E043C0020043E04420020003100200434043E0020003300360035002E")
    End If

    If mSettings.StaleDays < MIN_STALE Or mSettings.StaleDays > MAX_STALE Then
        AddProblem R("041D0430044104420440043E0439043A0438003A002000AB041F0440043504340443043F04400435043604340435043D043804350020043E00200441044204300440044B0445002004340430043D043D044B044500BB00200434043E043B0436043D043E00200431044B0442044C002004460435043B044B043C0020044704380441043B043E043C0020043E04420020003100200434043E002000360030002E")
    End If

    If mSettings.SchemaVersion <> SCHEMA_VERSION Then
        AddProblem R("041D0430044104420440043E0439043A0438003A002004320435044004410438044F0020044104450435043C044B002004340430043D043D044B044500200434043E043B0436043D043000200431044B0442044C0020") & SCHEMA_VERSION & "."
    End If
End Sub

Private Sub CheckKinds()
    Dim i As Long
    Dim rowNumber As Long
    Dim kindName As String
    Dim period As Long
    Dim thresholdValue As Variant
    Dim threshold As Long

    For i = 1 To UBound(mKinds, 1)
        kindName = CellText(mKinds, i, KIND_NAME)
        If Len(kindName) > 0 Then
            rowNumber = i + 1

            If IsYes(mKinds(i, KIND_ACTUAL)) Then
                If Not IsYes(mKinds(i, KIND_PERPETUAL)) Then
                    period = NumberOrZero(mKinds(i, KIND_PERIOD))
                    If period < 1 Then
                        AddProblem R("041204380434044B005F043E0431044304470435043D0438044F002C0020044104420440043E043A04300020") & rowNumber & R("003A00200434043B044F0020043F043504400438043E04340438044704350441043A043E0433043E0020043E0431044304470435043D0438044F0020043D043500200443043A043004370430043D04300020043F043504400438043E043404380447043D043E04410442044C002004320020043C04350441044F044604300445002E")
                    End If
                End If

                thresholdValue = mKinds(i, KIND_THRESHOLD)
                If Not IsBlank(thresholdValue) Then
                    threshold = NumberOrZero(thresholdValue)
                    If threshold < MIN_THRESHOLD Or threshold > MAX_THRESHOLD Then
                        AddProblem R("041204380434044B005F043E0431044304470435043D0438044F002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043F043E0440043E0433002000AB0421043A043E0440043E002004410440043E043A00BB00200434043E043B04360435043D00200431044B0442044C002004460435043B044B043C0020044704380441043B043E043C0020043E04420020003100200434043E0020003300360035002E")
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Sub CheckEmployees()
    Dim i As Long
    Dim rowNumber As Long
    Dim employeeId As String
    Dim code As String
    Dim employeeName As String
    Dim position As String
    Dim status As String
    Dim seenIds As Collection
    Dim seenCodes As Collection
    Dim duplicate As Boolean

    Set seenIds = New Collection
    Set seenCodes = New Collection

    For i = 1 To UBound(mEmployees, 1)
        employeeName = CellText(mEmployees, i, EMP_NAME)
        position = CellText(mEmployees, i, EMP_POSITION)
        status = CellText(mEmployees, i, EMP_STATUS)

        If Len(employeeName) > 0 Or Len(position) > 0 Or Len(status) > 0 Then
            rowNumber = i + 1
            employeeId = CellText(mEmployees, i, EMP_ID)
            code = CellText(mEmployees, i, EMP_CODE)

            If Len(employeeName) = 0 Then
                AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D0435002004370430043F043E043B043D0435043D043E002004240418041E002E")
            End If

            If Len(position) = 0 Then
                AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D0435002004370430043F043E043B043D0435043D043000200434043E043B0436043D043E04410442044C002E")
            End If

            If Len(status) = 0 Then
                AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D0435002004370430043F043E043B043D0435043D0020044104420430044204430441002E")
            End If

            If Len(employeeId) = 0 Then
                AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D0435002004370430043F043E043B043D0435043D00200432043D0443044204400435043D043D0438043900202116002E")
            ElseIf Not IsValidEmployeeId(employeeId) Then
                AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A00200432043D0443044204400435043D043D043804390020211600200434043E043B04360435043D00200431044B0442044C00200432043804340430002000450030003000300031002E")
            Else
                duplicate = False
                On Error Resume Next
                seenIds.Add 1, "id:" & employeeId
                If Err.Number <> 0 Then duplicate = True: Err.Clear
                On Error GoTo 0
                If duplicate Then
                    AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A00200432043D0443044204400435043D043D04380439002021160020043F043E04320442043E0440044F043504420441044F002E")
                End If
            End If

            ' uvolennym kod dostupa ne nuzhen - oni ne publikuyutsya
            If status <> mDismissed Then
                If Len(code) = 0 Then
                    AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D0435002004370430043F043E043B043D0435043D0020043A043E043400200434043E044104420443043F0430002E")
                ElseIf Not IsValidCode(code) Then
                    AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043A043E043400200434043E044104420443043F04300020043D0435043204350440043D043E0433043E00200444043E0440043C043004420430002E")
                Else
                    duplicate = False
                    On Error Resume Next
                    seenCodes.Add 1, "code:" & NormalizeCode(code)
                    If Err.Number <> 0 Then duplicate = True: Err.Clear
                    On Error GoTo 0
                    If duplicate Then
                        AddProblem R("0421043E0442044004430434043D0438043A0438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043A043E043400200434043E044104420443043F04300020043F043E04320442043E0440044F043504420441044F002E")
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Sub CheckRecords()
    Dim i As Long
    Dim rowNumber As Long
    Dim employeeId As String
    Dim employeeIndex As Long
    Dim kindName As String
    Dim kindIndex As Long
    Dim value As Variant

    For i = 1 To mRecordsUsed
        employeeId = CellText(mRecords, i, REC_EMPLOYEE)
        kindName = CellText(mRecords, i, REC_KIND)

        If Len(employeeId) > 0 Or Len(kindName) > 0 Then
            rowNumber = i + 1
            employeeIndex = FindEmployee(employeeId)

            If employeeIndex = 0 Then
                AddProblem R("04170430043F043804410438002C0020044104420440043E043A04300020") & rowNumber & R("003A00200432043D0443044204400435043D043D04380439002021160020043E0442044104430442044104420432044304350442002004320020043B0438044104420435002000AB0421043E0442044004430434043D0438043A043800BB002E")
            ElseIf IsWorkingEmployee(employeeIndex) Then
                If Len(kindName) = 0 Then
                    AddProblem R("04170430043F043804410438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D043500200443043A043004370430043D00200432043804340020043E0431044304470435043D0438044F002E")
                Else
                    kindIndex = FindKind(kindName)
                    If kindIndex = 0 Then
                        AddProblem R("04170430043F043804410438002C0020044104420440043E043A04300020") & rowNumber & R("003A00200432043804340020043E0431044304470435043D0438044F0020043E04420441044304420441044204320443043504420020043200200441043F044004300432043E0447043D0438043A0435002000AB041204380434044B005F043E0431044304470435043D0438044F00BB002E")
                    End If
                End If

                value = mRecords(i, REC_LAST_DATE)
                If Not IsBlank(value) Then
                    If Not IsDateValue(value) Then
                        AddProblem R("04170430043F043804410438002C0020044104420440043E043A04300020") & rowNumber & R("003A002004340430044204300020043F043E0441043B04350434043D043504390020043F0440043E043204350440043A04380020043D04350020044F0432043B044F043504420441044F0020043404300442043E0439002E")
                    End If
                End If

                value = mRecords(i, REC_SCHEDULED)
                If Not IsBlank(value) Then
                    If Not IsDateValue(value) Then
                        AddProblem R("04170430043F043804410438002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D04300437043D043004470435043D043D0430044F0020043F0440043E043204350440043A04300020043D04350020044F0432043B044F043504420441044F0020043404300442043E0439002E")
                    End If
                End If

                value = mRecords(i, REC_PASSED)
                If Not IsBlank(value) Then
                    If Not IsYesNo(value) Then
                        AddProblem R("04170430043F043804410438002C0020044104420440043E043A04300020") & rowNumber & R("003A002004320020043A043E043B043E043D043A0435002000AB041F0440043E043904340435043D043E00BB00200434043E043F0443044104420438043C043E00200442043E043B044C043A043E002000AB0414043000BB00200438043B0438002000AB041D0435044200BB002E")
                    End If
                End If

                value = mRecords(i, REC_CLARIFICATION)
                If Not IsBlank(value) Then
                    If Not IsYesNo(value) Then
                        AddProblem R("04170430043F043804410438002C0020044104420440043E043A04300020") & rowNumber & R("003A002004320020043A043E043B043E043D043A0435002000AB0422044004350431044304350442002004430442043E0447043D0435043D0438044F00BB00200434043E043F0443044104420438043C043E00200442043E043B044C043A043E002000AB0414043000BB00200438043B0438002000AB041D0435044200BB002E")
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Sub CheckAcks()
    Dim i As Long
    Dim rowNumber As Long
    Dim employeeId As String
    Dim documentName As String
    Dim value As Variant

    For i = 1 To mAcksUsed
        employeeId = CellText(mAcks, i, ACK_EMPLOYEE)
        documentName = CellText(mAcks, i, ACK_DOCUMENT)

        If Len(employeeId) > 0 Or Len(documentName) > 0 Then
            rowNumber = i + 1

            If FindEmployee(employeeId) = 0 Then
                AddProblem R("041E0437043D0430043A043E043C043B0435043D04380435002C0020044104420440043E043A04300020") & rowNumber & R("003A00200432043D0443044204400435043D043D04380439002021160020043E0442044104430442044104420432044304350442002004320020043B0438044104420435002000AB0421043E0442044004430434043D0438043A043800BB002E")
            End If

            If Len(documentName) = 0 Then
                AddProblem R("041E0437043D0430043A043E043C043B0435043D04380435002C0020044104420440043E043A04300020") & rowNumber & R("003A0020043D043500200443043A043004370430043D00200434043E043A0443043C0435043D0442002E")
            ElseIf FindDocument(documentName) = 0 Then
                AddProblem R("041E0437043D0430043A043E043C043B0435043D04380435002C0020044104420440043E043A04300020") & rowNumber & R("003A00200434043E043A0443043C0435043D04420020043E04420441044304420441044204320443043504420020043200200441043F044004300432043E0447043D0438043A0435002000AB0414043E043A0443043C0435043D0442044B00BB002E")
            End If

            value = mAcks(i, ACK_DATE)
            If Not IsBlank(value) Then
                If Not IsDateValue(value) Then
                    AddProblem R("041E0437043D0430043A043E043C043B0435043D04380435002C0020044104420440043E043A04300020") & rowNumber & R("003A002004340430044204300020043E0437043D0430043A043E043C043B0435043D0438044F0020043D04350020044F0432043B044F043504420441044F0020043404300442043E0439002E")
                End If
            End If

            value = mAcks(i, ACK_FLAG)
            If Not IsBlank(value) Then
                If Not IsYesNo(value) Then
                    AddProblem R("041E0437043D0430043A043E043C043B0435043D04380435002C0020044104420440043E043A04300020") & rowNumber & R("003A002004320020043A043E043B043E043D043A0435002000AB041E0437043D0430043A043E043C043B0435043D00BB00200434043E043F0443044104420438043C043E00200442043E043B044C043A043E002000AB0414043000BB00200438043B0438002000AB041D0435044200BB002E")
                End If
            End If
        End If
    Next i
End Sub

' ============================================================================
'  JSON
' ============================================================================

Private Function JsonString(ByVal value As String) As String
    Dim i As Long
    Dim code As Long
    Dim symbol As String
    Dim result As String

    result = """"

    For i = 1 To Len(value)
        symbol = Mid$(value, i, 1)
        code = AscW(symbol)
        If code < 0 Then code = code + 65536

        Select Case code
            Case 34
                result = result & "\"""
            Case 92
                result = result & "\\"
            Case 8
                result = result & "\b"
            Case 9
                result = result & "\t"
            Case 10
                result = result & "\n"
            Case 12
                result = result & "\f"
            Case 13
                result = result & "\r"
            Case Is < 32
                result = result & "\u" & Right$("000" & Hex$(code), 4)
            Case Else
                result = result & symbol
        End Select
    Next i

    JsonString = result & """"
End Function

Private Function BoolJson(ByVal value As Boolean) As String
    If value Then
        BoolJson = "true"
    Else
        BoolJson = "false"
    End If
End Function

' ============================================================================
'  Daty i vremya
' ============================================================================

''' Data kak stroka GGGG-MM-DD. Sobiraetsya iz chisla, mesyaca i dnya, bez opory na lokal.
Private Function IsoDate(ByVal value As Date) As String
    IsoDate = Format$(Year(value), "0000") & "-" & Format$(Month(value), "00") & "-" & Format$(Day(value), "00")
End Function

Private Function IsoDateTime(ByVal value As Date) As String
    IsoDateTime = IsoDate(value) & "T" & _
        Format$(Hour(value), "00") & ":" & _
        Format$(Minute(value), "00") & ":" & _
        Format$(Second(value), "00")
End Function

''' Tekuschee vremya v UTC po ISO. Esli WMI nedostupen - lokalnoe vremya bez smescheniya
''' (Validate.gs prinimaet oba varianta).
Private Function GeneratedAtIso() As String
    Dim utcNow As Date
    Dim hasUtc As Boolean

    hasUtc = TryGetUtcNow(utcNow)
    If hasUtc Then
        GeneratedAtIso = IsoDateTime(utcNow) & "Z"
    Else
        GeneratedAtIso = IsoDateTime(Now)
    End If
End Function

Private Function TryGetUtcNow(ByRef result As Date) As Boolean
    Dim service As Object
    Dim items As Object
    Dim item As Object

    TryGetUtcNow = False

    On Error GoTo done
    Set service = GetObject("winmgmts:\\.\root\cimv2")
    Set items = service.ExecQuery("SELECT Year, Month, Day, Hour, Minute, Second FROM Win32_UTCTime")

    For Each item In items
        result = DateSerial(CLng(item.Year), CLng(item.Month), CLng(item.Day)) + _
                 TimeSerial(CLng(item.Hour), CLng(item.Minute), CLng(item.Second))
        TryGetUtcNow = True
        Exit For
    Next item

done:
    Set items = Nothing
    Set service = Nothing
End Function

''' EDATE: pribavlyaet mesyacy, podrezaya den do konca mesyaca.
Private Function AddMonthsDate(ByVal startDate As Date, ByVal months As Long) As Date
    Dim totalMonths As Long
    Dim yearPart As Long
    Dim monthPart As Long
    Dim dayPart As Long
    Dim lastDay As Long

    totalMonths = Year(startDate) * 12 + (Month(startDate) - 1) + months
    yearPart = totalMonths \ 12
    monthPart = totalMonths Mod 12 + 1
    dayPart = Day(startDate)

    lastDay = Day(DateSerial(yearPart, monthPart + 1, 0))
    If dayPart > lastDay Then dayPart = lastDay

    AddMonthsDate = DateSerial(yearPart, monthPart, dayPart)
End Function

' ============================================================================
'  Yacheyki
' ============================================================================

Private Function CellText(ByRef data As Variant, ByVal rowIndex As Long, ByVal columnIndex As Long) As String
    Dim value As Variant

    value = data(rowIndex, columnIndex)
    If IsError(value) Then Exit Function
    If IsEmpty(value) Then Exit Function

    CellText = Trim$(CStr(value))
End Function

Private Function NumberOrZero(ByVal value As Variant) As Long
    If IsError(value) Then Exit Function
    If IsEmpty(value) Then Exit Function
    If Not IsNumeric(value) Then Exit Function

    NumberOrZero = CLng(value)
End Function

Private Function CStrOrEmpty(ByVal value As Variant) As String
    If IsError(value) Then Exit Function
    If IsEmpty(value) Then Exit Function
    If VarType(value) = vbNull Then Exit Function

    CStrOrEmpty = CStr(value)
End Function

Private Function IsBlank(ByVal value As Variant) As Boolean
    If IsError(value) Then Exit Function
    If IsEmpty(value) Then
        IsBlank = True
        Exit Function
    End If
    If VarType(value) = vbString Then
        If Len(Trim$(CStr(value))) = 0 Then IsBlank = True
    End If
End Function

''' Vozvraschaet True, esli v yacheyke nastoyaschaya data. Pustaya yacheyka - tozhe False.
Private Function TryDateValue(ByVal value As Variant, ByRef result As Date) As Boolean
    Dim number As Double

    TryDateValue = False

    If IsError(value) Then Exit Function
    If IsEmpty(value) Then Exit Function

    If VarType(value) = vbDate Then
        result = CDate(value)
        TryDateValue = True
        Exit Function
    End If

    If IsNumeric(value) Then
        number = CDbl(value)
        If number > 0 And number < 2958466 Then
            result = CDate(number)
            TryDateValue = True
            Exit Function
        End If
    End If
End Function

''' Proveryaet, chto v yacheyke nastoyaschaya data, ne zabiraya samo znachenie.
Private Function IsDateValue(ByVal value As Variant) As Boolean
    Dim probe As Date

    IsDateValue = TryDateValue(value, probe)
End Function

Private Function IsYes(ByVal value As Variant) As Boolean
    If IsError(value) Then Exit Function
    If IsEmpty(value) Then Exit Function
    IsYes = (UCase$(Trim$(CStr(value))) = UCase$(mYes))
End Function

Private Function IsYesNo(ByVal value As Variant) As Boolean
    Dim normalized As String

    normalized = UCase$(Trim$(CStr(value)))
    IsYesNo = (normalized = UCase$(mYes) Or normalized = UCase$(mNo))
End Function

' ============================================================================
'  Kody dostupa
' ============================================================================

Private Function NormalizeCode(ByVal value As String) As String
    Dim i As Long
    Dim symbol As String
    Dim result As String

    For i = 1 To Len(value)
        symbol = Mid$(value, i, 1)
        If symbol <> " " And symbol <> "-" And AscW(symbol) <> 160 And symbol <> vbTab Then
            result = result & UCase$(symbol)
        End If
    Next i

    NormalizeCode = result
End Function

Private Function IsValidCode(ByVal value As String) As Boolean
    Dim normalized As String
    Dim i As Long

    normalized = NormalizeCode(value)
    If Len(normalized) <> 10 Then Exit Function

    For i = 1 To Len(normalized)
        If InStr(1, CODE_ALPHABET, Mid$(normalized, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next i

    IsValidCode = True
End Function

Private Function IsValidEmployeeId(ByVal value As String) As Boolean
    Dim i As Long

    If Len(value) < 5 Or Len(value) > 7 Then Exit Function
    If UCase$(Left$(value, 1)) <> "E" Then Exit Function

    For i = 2 To Len(value)
        If Mid$(value, i, 1) < "0" Or Mid$(value, i, 1) > "9" Then Exit Function
    Next i

    IsValidEmployeeId = True
End Function

' ============================================================================
'  Fayl
' ============================================================================

''' Put po umolchaniyu: secrets\snapshot.json ryadom s knigoy, esli papka secrets est.
Private Function DefaultExportPath() As String
    Dim basePath As String
    Dim separator As String
    Dim secretsPath As String

    basePath = ThisWorkbook.Path
    If Len(basePath) = 0 Then basePath = Environ$("USERPROFILE")
    If Len(basePath) = 0 Then basePath = CurDir$

    separator = Application.PathSeparator
    secretsPath = basePath & separator & "secrets"

    If FolderExists(secretsPath) Then
        DefaultExportPath = secretsPath & separator & "snapshot.json"
    Else
        DefaultExportPath = basePath & separator & "snapshot.json"
    End If
End Function

Private Function FolderExists(ByVal folderPath As String) As Boolean
    If Len(folderPath) = 0 Then Exit Function
    If Len(Dir$(folderPath, vbDirectory)) = 0 Then Exit Function
    FolderExists = True
End Function

''' Pishet tekst v fayl v UTF-8 bez BOM: ADODB.Stream dobavlyaet BOM, ego otrezaem.
Private Sub WriteUtf8NoBom(ByVal filePath As String, ByVal content As String)
    Dim textStream As Object
    Dim binaryStream As Object
    Dim outStream As Object
    Dim header As Variant
    Dim hasBom As Boolean

    On Error GoTo failed

    Set textStream = CreateObject("ADODB.Stream")
    textStream.Type = 2
    textStream.Charset = "utf-8"
    textStream.Open
    textStream.WriteText content
    textStream.Position = 0

    Set binaryStream = CreateObject("ADODB.Stream")
    binaryStream.Type = 1
    binaryStream.Open
    textStream.CopyTo binaryStream
    binaryStream.Position = 0

    If binaryStream.Size >= 3 Then
        header = binaryStream.Read(3)
        hasBom = (header(0) = &HEF&) And (header(1) = &HBB&) And (header(2) = &HBF&)
    End If

    If hasBom Then
        binaryStream.Position = 3
    Else
        binaryStream.Position = 0
    End If

    Set outStream = CreateObject("ADODB.Stream")
    outStream.Type = 1
    outStream.Open
    binaryStream.CopyTo outStream
    outStream.SaveToFile filePath, 2
    outStream.Close
    binaryStream.Close
    textStream.Close

    Exit Sub

failed:
    On Error Resume Next
    If Not outStream Is Nothing Then outStream.Close
    If Not binaryStream Is Nothing Then binaryStream.Close
    If Not textStream Is Nothing Then textStream.Close
    Err.Raise vbObjectError + 514, "SnapshotExport", R("041D04350020044304340430043B043E0441044C002004370430043F0438044104300442044C0020044404300439043B003A0020") & filePath
End Sub
