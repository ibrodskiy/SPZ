Attribute VB_Name = "SnapshotExport"
Option Explicit

' ============================================================================
'  Сборка снимка данных (схема v1) из рабочей книги и сохранение в JSON.
'  >>> СБОРКА
'  ЭТО ИСХОДНИК МОДУЛЯ. Рабочий файл для редактора VBA собирается командой
'      python tools/build_vba.py
'  Она заменяет строковый аргумент функции R на 16-ричные коды UTF-16,
'  переводит комментарии в транслит и пишет vba/SnapshotExport.bas
'  в чистом ASCII с переводами строк CRLF.
'
'  Править нужно только этот файл и пересобирать. Собранный .bas в редакторе
'  VBA не редактировать: кириллица там превращается в «?», а правки затрутся
'  при следующей сборке.
'  <<< СБОРКА
'
'  Что делает модуль:
'    PreExportCheck       — проверяет данные и возвращает список проблем
'                           (пусто = можно выгружать);
'    BuildSnapshotJson    — собирает JSON строкой;
'    ExportSnapshotToFile — проверка, диалог выбора файла, запись UTF-8
'                           без BOM, итоговое сообщение;
'    SaveSnapshotToFile   — то же без диалога (для автоматической проверки).
'
'  Внимание: в JSON попадают коды доступа сотрудников. Файл снимка нельзя
'  коммитить в git, пересылать по почте и складывать в общие папки.
'  Все ФИО в шаблоне — вымышленные демонстрационные данные.
' ============================================================================

' ---------------------------- листы книги -----------------------------------
Private mSheetSettings As String
Private mSheetKinds As String
Private mSheetPositionTrainings As String
Private mSheetDocuments As String
Private mSheetDocumentPositions As String
Private mSheetEmployees As String
Private mSheetRecords As String
Private mSheetAcks As String

' ---------------------------- колонки ---------------------------------------
' Сотрудники
Private Const EMP_ID As Long = 1
Private Const EMP_CODE As Long = 2
Private Const EMP_NAME As Long = 3
Private Const EMP_POSITION As Long = 4
Private Const EMP_STATUS As Long = 6
Private Const EMP_EMAIL As Long = 7

' Виды_обучения
Private Const KIND_NAME As Long = 1
Private Const KIND_PERIOD As Long = 2
Private Const KIND_PERPETUAL As Long = 3
Private Const KIND_THRESHOLD As Long = 4
Private Const KIND_ACTUAL As Long = 5

' Документы
Private Const DOC_NAME As Long = 1
Private Const DOC_NUMBER As Long = 2
Private Const DOC_FOR_ALL As Long = 3
Private Const DOC_ACTUAL As Long = 4
Private Const DOC_DUE As Long = 5

' Записи
Private Const REC_EMPLOYEE As Long = 1
Private Const REC_KIND As Long = 3
Private Const REC_PASSED As Long = 6
Private Const REC_LAST_DATE As Long = 7
Private Const REC_CLARIFICATION As Long = 12
Private Const REC_SCHEDULED As Long = 14
Private Const REC_PLACE As Long = 15
Private Const REC_PUBLISH As Long = 16

' Ознакомление
Private Const ACK_EMPLOYEE As Long = 1
Private Const ACK_DOCUMENT As Long = 3
Private Const ACK_FLAG As Long = 4
Private Const ACK_DATE As Long = 5
Private Const ACK_PUBLISH As Long = 8

' ---------------------------- правила схемы ---------------------------------
Private Const SCHEMA_VERSION As Long = 1
Private Const CODE_ALPHABET As String = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"
Private Const MIN_THRESHOLD As Long = 1
Private Const MAX_THRESHOLD As Long = 365
Private Const MIN_STALE As Long = 1
Private Const MAX_STALE As Long = 60
Private Const MAX_PROBLEMS As Long = 40

' ---------------------------- типы ------------------------------------------
' Type обязан стоять в разделе объявлений — до первой процедуры, иначе VBA
' сообщает «User-defined type not defined» на каждом использовании типа.
Private Type SettingsData
    DefaultThreshold As Long
    StaleDays As Long
    SchemaVersion As Long
    ResponsibleName As String
    ResponsibleEmail As String
    ResponsiblePhone As String
    SiteUrl As String
End Type

' ---------------------------- состояние вызова ------------------------------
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

' ---------------------------- тексты ----------------------------------------
' Все русские строки записаны здесь как аргументы функции R. Она собирает строку
' из 16-ричных кодов UTF-16, а tools/build_vba.py заменяет аргументы кодами.
' Поэтому собранный модуль состоит только из ASCII и корректно импортируется
' в редактор VBA на любой локали Windows.
Private mYes As String
Private mNo As String
Private mDismissed As String
Private mTitleCheck As String
Private mTitleExport As String

' Собирает все русские тексты модуля. Вызывается перед работой с книгой.
Private Sub InitText()
    If Len(mYes) > 0 Then Exit Sub

    mSheetSettings = R("Настройки")
    mSheetKinds = R("Виды_обучения")
    mSheetPositionTrainings = R("Должность_Обучения")
    mSheetDocuments = R("Документы")
    mSheetDocumentPositions = R("Документ_Должности")
    mSheetEmployees = R("Сотрудники")
    mSheetRecords = R("Записи")
    mSheetAcks = R("Ознакомление")

    mYes = R("Да")
    mNo = R("Нет")
    mDismissed = R("Уволен")

    mTitleCheck = R("Проверка перед выгрузкой")
    mTitleExport = R("Выгрузка снимка")
End Sub

''' Собирает строку из 16-ричных кодов UTF-16: "041D0430" -> "На".
Private Function R(ByVal hexCodes As String) As String
    Dim index As Long
    Dim result As String

    For index = 1 To Len(hexCodes) Step 4
        result = result & ChrW(CLng("&H" & Mid$(hexCodes, index, 4)))
    Next index

    R = result
End Function

' ============================================================================
'  Публичные процедуры
' ============================================================================

''' Сохраняет снимок в выбранный файл: сначала проверка данных, потом запись.
Public Sub ExportSnapshotToFile()
    Dim problems As String
    Dim warnings As String
    Dim json As String
    Dim chosen As Variant
    Dim targetPath As String

    problems = PreExportCheck()
    If Len(problems) > 0 Then
        MsgBox R("Выгрузка отменена. Исправьте проблемы:") & vbCrLf & vbCrLf & problems, _
               vbExclamation, R("Проверка перед выгрузкой")
        Exit Sub
    End If

    chosen = Application.GetSaveAsFilename( _
        InitialFileName:=DefaultExportPath(), _
        FileFilter:="JSON (*.json), *.json", _
        Title:=R("Сохранить снимок данных"))

    If VarType(chosen) = vbBoolean Then Exit Sub
    If Len(CStr(chosen)) = 0 Then Exit Sub

    targetPath = CStr(chosen)
    json = BuildSnapshotJson()
    WriteUtf8NoBom targetPath, json

    warnings = GetExportWarnings()
    MsgBox R("Снимок сохранён.") & vbCrLf & vbCrLf & _
           R("Сотрудников: ") & mEmployeesCount & vbCrLf & _
           R("Обучений: ") & mTrainingsCount & vbCrLf & _
           R("Документов: ") & mDocumentsCount & vbCrLf & vbCrLf & _
           R("Файл: ") & targetPath & vbCrLf & vbCrLf & _
           R("В файле есть коды доступа: не пересылайте его и не добавляйте в git.") & _
           IIf(Len(warnings) > 0, vbCrLf & vbCrLf & R("Обратите внимание:") & vbCrLf & warnings, ""), _
           vbInformation, R("Выгрузка снимка")
End Sub

''' Сохраняет снимок в указанный файл без диалогов (удобно для автоматической проверки).
Public Sub SaveSnapshotToFile(ByVal filePath As String)
    Dim json As String
    json = BuildSnapshotJson()
    WriteUtf8NoBom filePath, json
End Sub

''' Собирает JSON снимка. Пустая строка проблем не требуется — вызывайте после PreExportCheck.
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

''' Проверка данных перед выгрузкой. Возвращает текст проблем; пустая строка — всё в порядке.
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
        mProblems = mProblems & R("— …и другие проблемы (показаны первые ") & MAX_PROBLEMS & ")." & vbCrLf
    End If

    PreExportCheck = mProblems
End Function

''' Некритичные замечания: выгрузку не блокируют, показываются в итоговом сообщении.
Public Function GetExportWarnings() As String
    Dim result As String

    LoadData

    If Len(mSettings.ResponsibleName) = 0 Then
        result = result & R("— Настройки: не заполнено ФИО ответственного.") & vbCrLf
    End If
    If Len(mSettings.ResponsibleEmail) = 0 Then
        result = result & R("— Настройки: не заполнен email ответственного.") & vbCrLf
    End If
    If Len(mSettings.ResponsiblePhone) = 0 Then
        result = result & R("— Настройки: не заполнен телефон ответственного.") & vbCrLf
    End If
    If Len(mSettings.SiteUrl) = 0 Then
        result = result & R("— Настройки: не заполнен адрес сайта.") & vbCrLf
    End If

    GetExportWarnings = result
End Function

' ============================================================================
'  Загрузка данных книги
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

    ' Колонки «Публиковать» — формулы: пересчитываем, чтобы не читать устаревшие значения.
    On Error Resume Next
    Application.Calculate
    On Error GoTo 0

    mRecordsUsed = UsedRows(mRecords, REC_EMPLOYEE)
    mAcksUsed = UsedRows(mAcks, ACK_EMPLOYEE)
End Sub

''' Номер последней заполненной строки в массиве по указанной колонке.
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
        Err.Raise vbObjectError + 513, "SnapshotExport", R("Не найден лист «") & sheetName & R("».")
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
            result = result & R("— В книге нет листа «") & CStr(names(i)) & R("».") & vbCrLf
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
'  Сотрудник: отбор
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
'  Сотрудник: JSON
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

''' Обучения сотрудника: обязательные по должности + записи с «Публиковать = Да».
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

    ' «Пройдено» значимо только для бессрочных обучений.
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

''' Документы сотрудника: обязательные + строки «Ознакомления» с «Публиковать = Да».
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

    ' документы, назначенные должности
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

    ' документы для всех должностей
    For i = 1 To UBound(mDocuments, 1)
        documentName = CellText(mDocuments, i, DOC_NAME)
        If Len(documentName) > 0 Then
            If IsYes(mDocuments(i, DOC_ACTUAL)) And IsYes(mDocuments(i, DOC_FOR_ALL)) Then
                AddDocumentName names, ackRows, total, documentName, 0
            End If
        End If
    Next i

    ' ознакомления сотрудника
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
'  Справочники: поиск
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

''' Порог обучения: свой порог вида, иначе общий порог из «Настроек».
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
'  Проверки перед выгрузкой
' ============================================================================

Private Sub AddProblem(ByVal message As String)
    If mProblemCount >= MAX_PROBLEMS Then Exit Sub
    mProblemCount = mProblemCount + 1
    mProblems = mProblems & R("— ") & message & vbCrLf
End Sub

Private Sub CheckSettings()
    If mSettings.DefaultThreshold < MIN_THRESHOLD Or mSettings.DefaultThreshold > MAX_THRESHOLD Then
        AddProblem R("Настройки: общий порог «Скоро срок» должен быть целым числом от 1 до 365.")
    End If

    If mSettings.StaleDays < MIN_STALE Or mSettings.StaleDays > MAX_STALE Then
        AddProblem R("Настройки: «Предупреждение о старых данных» должно быть целым числом от 1 до 60.")
    End If

    If mSettings.SchemaVersion <> SCHEMA_VERSION Then
        AddProblem R("Настройки: версия схемы данных должна быть ") & SCHEMA_VERSION & "."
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
                        AddProblem R("Виды_обучения, строка ") & rowNumber & R(": для периодического обучения не указана периодичность в месяцах.")
                    End If
                End If

                thresholdValue = mKinds(i, KIND_THRESHOLD)
                If Not IsBlank(thresholdValue) Then
                    threshold = NumberOrZero(thresholdValue)
                    If threshold < MIN_THRESHOLD Or threshold > MAX_THRESHOLD Then
                        AddProblem R("Виды_обучения, строка ") & rowNumber & R(": порог «Скоро срок» должен быть целым числом от 1 до 365.")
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
                AddProblem R("Сотрудники, строка ") & rowNumber & R(": не заполнено ФИО.")
            End If

            If Len(position) = 0 Then
                AddProblem R("Сотрудники, строка ") & rowNumber & R(": не заполнена должность.")
            End If

            If Len(status) = 0 Then
                AddProblem R("Сотрудники, строка ") & rowNumber & R(": не заполнен статус.")
            End If

            If Len(employeeId) = 0 Then
                AddProblem R("Сотрудники, строка ") & rowNumber & R(": не заполнен внутренний №.")
            ElseIf Not IsValidEmployeeId(employeeId) Then
                AddProblem R("Сотрудники, строка ") & rowNumber & R(": внутренний № должен быть вида E0001.")
            Else
                duplicate = False
                On Error Resume Next
                seenIds.Add 1, "id:" & employeeId
                If Err.Number <> 0 Then duplicate = True: Err.Clear
                On Error GoTo 0
                If duplicate Then
                    AddProblem R("Сотрудники, строка ") & rowNumber & R(": внутренний № повторяется.")
                End If
            End If

            ' уволенным код доступа не нужен — они не публикуются
            If status <> mDismissed Then
                If Len(code) = 0 Then
                    AddProblem R("Сотрудники, строка ") & rowNumber & R(": не заполнен код доступа.")
                ElseIf Not IsValidCode(code) Then
                    AddProblem R("Сотрудники, строка ") & rowNumber & R(": код доступа неверного формата.")
                Else
                    duplicate = False
                    On Error Resume Next
                    seenCodes.Add 1, "code:" & NormalizeCode(code)
                    If Err.Number <> 0 Then duplicate = True: Err.Clear
                    On Error GoTo 0
                    If duplicate Then
                        AddProblem R("Сотрудники, строка ") & rowNumber & R(": код доступа повторяется.")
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
                AddProblem R("Записи, строка ") & rowNumber & R(": внутренний № отсутствует в листе «Сотрудники».")
            ElseIf IsWorkingEmployee(employeeIndex) Then
                If Len(kindName) = 0 Then
                    AddProblem R("Записи, строка ") & rowNumber & R(": не указан вид обучения.")
                Else
                    kindIndex = FindKind(kindName)
                    If kindIndex = 0 Then
                        AddProblem R("Записи, строка ") & rowNumber & R(": вид обучения отсутствует в справочнике «Виды_обучения».")
                    End If
                End If

                value = mRecords(i, REC_LAST_DATE)
                If Not IsBlank(value) Then
                    If Not IsDateValue(value) Then
                        AddProblem R("Записи, строка ") & rowNumber & R(": дата последней проверки не является датой.")
                    End If
                End If

                value = mRecords(i, REC_SCHEDULED)
                If Not IsBlank(value) Then
                    If Not IsDateValue(value) Then
                        AddProblem R("Записи, строка ") & rowNumber & R(": назначенная проверка не является датой.")
                    End If
                End If

                value = mRecords(i, REC_PASSED)
                If Not IsBlank(value) Then
                    If Not IsYesNo(value) Then
                        AddProblem R("Записи, строка ") & rowNumber & R(": в колонке «Пройдено» допустимо только «Да» или «Нет».")
                    End If
                End If

                value = mRecords(i, REC_CLARIFICATION)
                If Not IsBlank(value) Then
                    If Not IsYesNo(value) Then
                        AddProblem R("Записи, строка ") & rowNumber & R(": в колонке «Требует уточнения» допустимо только «Да» или «Нет».")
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
                AddProblem R("Ознакомление, строка ") & rowNumber & R(": внутренний № отсутствует в листе «Сотрудники».")
            End If

            If Len(documentName) = 0 Then
                AddProblem R("Ознакомление, строка ") & rowNumber & R(": не указан документ.")
            ElseIf FindDocument(documentName) = 0 Then
                AddProblem R("Ознакомление, строка ") & rowNumber & R(": документ отсутствует в справочнике «Документы».")
            End If

            value = mAcks(i, ACK_DATE)
            If Not IsBlank(value) Then
                If Not IsDateValue(value) Then
                    AddProblem R("Ознакомление, строка ") & rowNumber & R(": дата ознакомления не является датой.")
                End If
            End If

            value = mAcks(i, ACK_FLAG)
            If Not IsBlank(value) Then
                If Not IsYesNo(value) Then
                    AddProblem R("Ознакомление, строка ") & rowNumber & R(": в колонке «Ознакомлен» допустимо только «Да» или «Нет».")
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
'  Даты и время
' ============================================================================

''' Дата как строка ГГГГ-ММ-ДД. Собирается из числа, месяца и дня, без опоры на локаль.
Private Function IsoDate(ByVal value As Date) As String
    IsoDate = Format$(Year(value), "0000") & "-" & Format$(Month(value), "00") & "-" & Format$(Day(value), "00")
End Function

Private Function IsoDateTime(ByVal value As Date) As String
    IsoDateTime = IsoDate(value) & "T" & _
        Format$(Hour(value), "00") & ":" & _
        Format$(Minute(value), "00") & ":" & _
        Format$(Second(value), "00")
End Function

''' Текущее время в UTC по ISO. Если WMI недоступен — локальное время без смещения
''' (Validate.gs принимает оба варианта).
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

''' EDATE: прибавляет месяцы, подрезая день до конца месяца.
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
'  Ячейки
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

''' Возвращает True, если в ячейке настоящая дата. Пустая ячейка — тоже False.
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

''' Проверяет, что в ячейке настоящая дата, не забирая само значение.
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
'  Коды доступа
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
'  Файл
' ============================================================================

''' Путь по умолчанию: secrets\snapshot.json рядом с книгой, если папка secrets есть.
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

''' Пишет текст в файл в UTF-8 без BOM: ADODB.Stream добавляет BOM, его отрезаем.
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
    Err.Raise vbObjectError + 514, "SnapshotExport", R("Не удалось записать файл: ") & filePath
End Sub
