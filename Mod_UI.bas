Attribute VB_Name = "Mod_UI"
Option Explicit

' ============================================================
' Модуль: Mod_UI
' Назначение: UI-слой проекта "Препроцессор структуры БД Pilot".
'             Создание кнопок на листе "Препроцессор", форматирование
'             листов, защита служебных листов, а также обработчики
'             нажатий кнопок, делегирующие работу профильным модулям.
' Зависимости: Mod_Util, Mod_Folders, Mod_Structure, Mod_Assembler,
'              Mod_Prompt, Mod_Docs.
' ============================================================

' ------------------------------------------------------------
' Восстановление UI: кнопки, оформление, защита листов.
' W-UI-REORG-01 (+FIX): 10 основных кнопок на "Препроцессор" (со строки 2)
'                       + 4 служебные на новом листе "Справка".
' ------------------------------------------------------------
Public Sub RestoreUI()
    Dim ws As Worksheet
    Dim wsAny As Worksheet
    Dim wsHelp As Worksheet
    Dim shpBtn As Shape
    Dim shpSrvBtn As Shape
    Dim i As Long
    Dim rowBtn As Long
    Dim rowSrv As Long
    Dim mainCaptions As Variant
    Dim mainActions As Variant
    Dim mainTips As Variant
    Dim srvCaptions As Variant
    Dim srvActions As Variant
    Dim srvTips As Variant
    Dim wsSrv As Worksheet
    Dim pass As String
    Dim n As Long
    Dim srv As Variant

    On Error GoTo ErrHandler

    ' Проверка наличия листа "Препроцессор"
    Set ws = Nothing
    For Each wsAny In ThisWorkbook.Worksheets
        If StrComp(wsAny.Name, "Препроцессор", vbTextCompare) = 0 Then
            Set ws = wsAny
            Exit For
        End If
    Next wsAny
    If ws Is Nothing Then
        MsgBox "Лист Препроцессор не найден", vbExclamation
        Exit Sub
    End If

    ' Создание служебных листов, если их нет
    Call EnsureSheet_Readme(ThisWorkbook)
    Call Mod_Util.EnsureSettingsSheet

    ' ============================================================
    ' 1. Лист "Справка" + служебные кнопки (открытие папок/логов и пр.)
    ' ============================================================
    Set wsHelp = Nothing
    For Each wsAny In ThisWorkbook.Worksheets
        If StrComp(wsAny.Name, "Справка", vbTextCompare) = 0 Then
            Set wsHelp = wsAny
            Exit For
        End If
    Next wsAny

    If wsHelp Is Nothing Then
        Set wsHelp = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsHelp.Name = "Справка"
    Else
        wsHelp.Cells.Clear
        Do While wsHelp.Shapes.Count > 0
            wsHelp.Shapes(1).Delete
        Loop
    End If

    wsHelp.Columns("B").ColumnWidth = 40
    wsHelp.Columns("C").ColumnWidth = 80
    wsHelp.Columns("C").Font.Italic = True
    wsHelp.Columns("C").Font.Color = RGB(89, 89, 89)

    ' Служебные кнопки (4 шт.): открытие папки логов, восстановление UI,
    ' отчёт об обнаружении, обновление Readme.
    srvCaptions = Array( _
        "Открыть папку Логи", _
        "Восстановить кнопки и оформление", _
        "Показать, что нашёл Препроцессор", _
        "Обновить Readme")
    srvActions = Array( _
        "OpenLogsFolder_Click", _
        "RestoreUI_Click", _
        "ShowDiscoveryReport_Click", _
        "UpdateReadme_Click")
    srvTips = Array( _
        "Открывает папку 05_Логи в проводнике Windows", _
        "Восстанавливает кнопки, элементы управления и оформление листов", _
        "Показывает карту найденных шагов и файлов", _
        "Формирует актуальный файл Readme.md")

    rowSrv = 2
    For i = LBound(srvCaptions) To UBound(srvCaptions)
        wsHelp.Rows(rowSrv).RowHeight = 24
        Set shpSrvBtn = wsHelp.Shapes.AddFormControl( _
            xlButtonControl, _
            wsHelp.Cells(rowSrv, 2).Left, _
            wsHelp.Cells(rowSrv, 2).Top, _
            200, 22)
        shpSrvBtn.Placement = xlMove
        shpSrvBtn.Name = "btnSrv_" & CStr(i + 1)
        shpSrvBtn.OnAction = CStr(srvActions(i))
        With shpSrvBtn.TextFrame
            .Characters.Text = CStr(srvCaptions(i))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        shpSrvBtn.Line.ForeColor.RGB = RGB(0, 0, 0)
        shpSrvBtn.Line.Weight = 1
        wsHelp.Cells(rowSrv, 3).Value = CStr(srvTips(i))
        wsHelp.Cells(rowSrv, 3).WrapText = True
        wsHelp.Cells(rowSrv, 3).VerticalAlignment = xlTop
        rowSrv = rowSrv + 2
    Next i

    ' ============================================================
    ' 2. Лист "Препроцессор" + 10 основных кнопок (строго со строки 2)
    ' ============================================================
    Do While ws.Shapes.Count > 0
        ws.Shapes(1).Delete
    Loop

    ws.Columns("B").ColumnWidth = 40
    ws.Columns("C").ColumnWidth = 80
    ws.Columns("C").Font.Italic = True
    ws.Columns("C").Font.Color = RGB(89, 89, 89)

    mainCaptions = Array( _
        "Создать папки проекта", _
        "Проверить исходные данные", _
        "Собрать плоскую таблицу", _
        "Сгенерировать аналитические промты (00_1, 00_4)", _
        "Сформировать таблицы (00_2 / 00_3)", _
        "Разобрать ответ ИИ", _
        "Сделать промт следующего шага", _
        "Собрать типы и атрибуты (черновик)", _
        "Собрать типы и атрибуты (строгая)", _
        "Сделать промт исправления ошибок")
    mainActions = Array( _
        "CreateProjectFolders_Click", _
        "CheckSourceFiles_Click", _
        "BuildFlatStructure_Click", _
        "GenerateAnalyticalPrompts_Click", _
        "CommandGenerateTables", _
        "CommandParseAiResponse", _
        "MakeNextStepPrompt_Click", _
        "AssembleDraft_Click", _
        "AssembleStrict_Click", _
        "MakeFixPrompt_Click")
    mainTips = Array( _
        "Создаёт корневую структуру папок проекта", _
        "Проверяет наличие и формат файлов в папках исходных данных", _
        "Собирает плоскую таблицу из исходной схемы и подготавливает её для анализа", _
        "Генерирует промты 00_1 и 00_4. Пропускает существующие.", _
        "Генерирует промт 00_2 или 00_3. Схема выгружается в компактный CSV-фрагмент для экономии токенов ИИ. Файлы сохраняются в '05_Фрагменты шагов'.", _
        "Разбирает ответ ИИ и обновляет лист «Паттерны»", _
        "Формирует промт следующего шага и создаёт папку этого шага", _
        "Собирает сводную таблицу и реестры в черновом режиме", _
        "Собирает сводную таблицу и реестры в строгом режиме", _
        "Формирует промт исправления ошибок для текущего шага")

    rowBtn = 2
    For i = LBound(mainCaptions) To UBound(mainCaptions)
        ws.Rows(rowBtn).RowHeight = 24
        Set shpBtn = ws.Shapes.AddFormControl( _
            xlButtonControl, _
            ws.Cells(rowBtn, 2).Left, _
            ws.Cells(rowBtn, 2).Top, _
            200, 22)
        shpBtn.Placement = xlMove
        shpBtn.Name = "btnMain_" & CStr(i + 1)
        shpBtn.OnAction = CStr(mainActions(i))
        With shpBtn.TextFrame
            .Characters.Text = CStr(mainCaptions(i))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        shpBtn.Line.ForeColor.RGB = RGB(0, 0, 0)
        shpBtn.Line.Weight = 1
        ws.Cells(rowBtn, 3).Value = CStr(mainTips(i))
        ws.Cells(rowBtn, 3).WrapText = True
        ws.Cells(rowBtn, 3).VerticalAlignment = xlTop
        rowBtn = rowBtn + 2
    Next i

    ' ============================================================
    ' 3. Форматирование всех листов книги
    ' PRE-04c-fix: лист «Паттерны» пропускается — его раскладка
    ' настраивается только Mod_Patterns.EnsurePatternsSheet.
    ' ============================================================
    For Each wsAny In ThisWorkbook.Worksheets
        If StrComp(wsAny.Name, "Препроцессор", vbTextCompare) <> 0 And _
           StrComp(wsAny.Name, "Паттерны", vbTextCompare) <> 0 Then
            On Error Resume Next
            wsAny.Unprotect Password:="pilot"
            On Error GoTo ErrHandler
            wsAny.Rows(1).Font.Bold = True
            On Error Resume Next
            wsAny.Cells.EntireColumn.AutoFit
            On Error GoTo ErrHandler
            On Error Resume Next
            wsAny.Activate
            wsAny.Range("A2").Select
            ActiveWindow.FreezePanes = False
            ActiveWindow.FreezePanes = True
            On Error GoTo ErrHandler
        End If
    Next wsAny

    ' Защита служебных листов
    pass = "pilot"
    srv = Array("_Реестр_типов", "_Реестр_покрытия", "_Ошибки", "_Предупреждения")
    For n = LBound(srv) To UBound(srv)
        Set wsSrv = Nothing
        For Each wsAny In ThisWorkbook.Worksheets
            If StrComp(wsAny.Name, CStr(srv(n)), vbTextCompare) = 0 Then
                Set wsSrv = wsAny
                Exit For
            End If
        Next wsAny
        If Not wsSrv Is Nothing Then
            On Error Resume Next
            wsSrv.Protect Password:=pass
            On Error GoTo ErrHandler
        End If
    Next n

    ' Активируем лист "Препроцессор"
    On Error Resume Next
    ws.Activate
    On Error GoTo ErrHandler

    ' Упорядочить листы: Препроцессор, Настройки, Readme, остальные
    ' (лист "Справка" остаётся в конце книги — соответствует ТЗ)
    Call ReorderSheets(ThisWorkbook)

    Mod_Util.WriteLog "UI восстановлен: 10 основных кнопок + 4 служебные на листе 'Справка'"
    Exit Sub

ErrHandler:
    Mod_Util.WriteLog "Ошибка в RestoreUI: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' Создать папки проекта (кнопка 1, лист «Препроцессор»)
' ------------------------------------------------------------
Public Sub CreateProjectFolders_Click()
    On Error GoTo ErrHandler

    Call Mod_Folders.CreateProjectFolders
    Mod_Util.WriteLog "CreateProjectFolders_Click: папки созданы"
    Exit Sub

ErrHandler:
    Mod_Util.WriteError "F003", "CreateProjectFolders_Click: " & Err.Description
    MsgBox "Ошибка F003: " & Err.Description, vbCritical, "Папки проекта"
    Err.Clear
End Sub

' ------------------------------------------------------------
' Проверить исходные данные (кнопка 2, лист «Препроцессор»)
' ------------------------------------------------------------
Public Sub CheckSourceFiles_Click()
    Dim ok As Boolean

    On Error GoTo ErrHandler

    ok = Mod_Folders.CheckSourceFolders
    If ok Then
        MsgBox "Все исходные файлы найдены.", vbInformation, "Проверка исходных данных"
    Else
        MsgBox "Есть проблемы. Смотрите лог 05_Логи.", vbExclamation, "Проверка исходных данных"
    End If
    Exit Sub

ErrHandler:
    Mod_Util.WriteError "F004", "CheckSourceFiles_Click: " & Err.Description
    MsgBox "Ошибка F004: " & Err.Description, vbCritical, "Проверка исходных данных"
    Err.Clear
End Sub

' ------------------------------------------------------------
' Собрать плоскую таблицу из Схемы (кнопка 3, лист «Препроцессор»)
' ------------------------------------------------------------
Public Sub BuildFlatStructure_Click()
    On Error GoTo ErrHandler
    Mod_Structure.BuildFlatStructure
    Mod_Util.WriteLog "Адаптированная структура собрана"
    MsgBox "Адаптированная структура собрана"
    Exit Sub
ErrHandler:
    Mod_Util.WriteLog "Ошибка в BuildFlatStructure_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' Повторный анализ преобразованного (обработчик без кнопки)
' ------------------------------------------------------------
Public Sub RecheckFlatTable_Click()
    On Error GoTo ErrHandler
    Mod_Util.WriteLog "Повторный анализ: функция появится в W4."
    MsgBox "Функция появится в W4"
    Exit Sub
ErrHandler:
    Mod_Util.WriteLog "Ошибка в RecheckFlatTable_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' Собрать типы и атрибуты, черновик (кнопка 8, лист «Препроцессор»)
' ------------------------------------------------------------
Public Sub AssembleDraft_Click()
    On Error GoTo ErrHandler
    Mod_Assembler.ValidateAndAssemble True
    Mod_Util.WriteLog "Сводная собрана (черновик)"
    MsgBox "Сводная собрана (черновик)"
    Exit Sub
ErrHandler:
    Mod_Util.WriteLog "Ошибка в AssembleDraft_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' Собрать типы и атрибуты, строгая (кнопка 9, лист «Препроцессор»)
' ------------------------------------------------------------
Public Sub AssembleStrict_Click()
    On Error GoTo ErrHandler
    Mod_Assembler.ValidateAndAssemble False
    Mod_Util.WriteLog "Сводная собрана (строгая)"
    MsgBox "Сводная собрана (строгая)"
    Exit Sub
ErrHandler:
    Mod_Util.WriteLog "Ошибка в AssembleStrict_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' Сделать промт следующего шага (кнопка 7, лист «Препроцессор»)
' ------------------------------------------------------------
Public Sub MakeNextStepPrompt_Click()
    On Error GoTo ErrHandler
    ' Работа выполняется в Mod_Prompt (разделы 9 и 13 спецификации)
    Call Mod_Prompt.MakeNextStepPrompt
    Mod_Util.WriteLog "MakeNextStepPrompt_Click: запуск формирования промта следующего шага"
    Exit Sub
ErrHandler:
    Mod_Util.WriteError "P002", "MakeNextStepPrompt_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' Сделать промт исправления ошибок (кнопка 10, лист «Препроцессор»)
' ------------------------------------------------------------
Public Sub MakeFixPrompt_Click()
    On Error GoTo ErrHandler
    ' Работа выполняется в Mod_Prompt (раздел 13 спецификации)
    Call Mod_Prompt.MakeFixPrompt
    Mod_Util.WriteLog "MakeFixPrompt_Click: запуск формирования промта исправления"
    Exit Sub
ErrHandler:
    Mod_Util.WriteError "P003", "MakeFixPrompt_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' W-ANALYTIC-05 / W-ANALYTIC-06: команды кнопок 5-6 реализованы
' в Mod_Prompt (CommandGenerateTables, CommandParseAiResponse).
' Заглушки из этого модуля удалены: неквалифицированный OnAction
' ("CommandGenerateTables") при двух одноимённых Public Sub в разных
' модулях даёт runtime-ошибку "Ambiguous name detected".
' ------------------------------------------------------------

' ------------------------------------------------------------
' Показать, что нашёл Препроцессор (кнопка 3, лист «Справка»)
' ------------------------------------------------------------
' W-UI-DISCOVERY-FIX: вспомогательные функции для безопасного построения
' отчёта об обнаружении. Раньше ошибка "Invalid procedure call or argument"
' (Err.Number = 5) возникала из-за:
'   * обращения к несуществующей папке/файлу (Dir/GetAttr/FileDateTime),
'   * обращения к листу, отсутствующему в книге,
'   * работы с пустым диапазоном (LastRow <= 1).
' Все эти операции теперь выполняются только после явных проверок.

' Возвращает True, если папка существует на диске.
Private Function FolderExists(ByVal folderPath As String) As Boolean
    Dim attr As Long
    If Len(folderPath) = 0 Then Exit Function
    On Error Resume Next
    attr = GetAttr(folderPath)
    On Error GoTo 0
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    FolderExists = ((attr And vbDirectory) = vbDirectory)
End Function

' Ищет самый свежий .xlsx в папке (пропуская временные файлы ~$...).
' Возвращает полное имя файла или "" , если подходящих файлов нет.
Private Function NewestXlsxFile(ByVal folderPath As String) As String
    Dim fName As String
    Dim best As String
    Dim bestDate As Date
    Dim tmpDate As Date

    NewestXlsxFile = ""
    If Not FolderExists(folderPath) Then Exit Function
    fName = Dir(folderPath & "\*.xlsx")
    Do While Len(fName) > 0
        If Left(fName, 2) <> "~$" Then
            On Error Resume Next
            tmpDate = FileDateTime(folderPath & "\" & fName)
            If Err.Number = 0 Then
                If best = "" Then
                    best = fName
                    bestDate = tmpDate
                ElseIf tmpDate > bestDate Then
                    best = fName
                    bestDate = tmpDate
                End If
            Else
                Err.Clear
            End If
            On Error GoTo 0
        End If
        fName = Dir()
    Loop
    NewestXlsxFile = best
End Function

' Проверяет наличие листа с указанным именем в книге.
Private Function SheetExistsInBook(ByVal wb As Workbook, _
                                   ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If Err.Number <> 0 Then
        Err.Clear
        SheetExistsInBook = False
    Else
        SheetExistsInBook = (Not ws Is Nothing)
    End If
End Function

' Возвращает номер последней непустой строки на листе (по столбцу 1).
' Для пустого диапазона возвращает 0 (а не 1 по умолчанию у xlUp).
Private Function LastUsedRowOfSheet(ByVal ws As Worksheet) As Long
    Dim lr As Long
    On Error Resume Next
    lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    On Error GoTo 0
    If Err.Number <> 0 Then
        Err.Clear
        LastUsedRowOfSheet = 0
    ElseIf lr < 1 Then
        LastUsedRowOfSheet = 0
    Else
        ' Пустой лист: xlUp указывает на строку 1, но ячейка A1 пуста.
        If Len(Trim(CStr(ws.Cells(lr, 1).value))) = 0 Then
            LastUsedRowOfSheet = 0
        Else
            LastUsedRowOfSheet = lr
        End If
    End If
End Function

Public Sub ShowDiscoveryReport_Click()
    Const MSG_NO_REPORT As String = _
        "Отчет об обнаружении не найден. Сначала выполните анализ схемы."

    Dim root As String
    Dim prepPath As String
    Dim reportFile As String
    Dim reportWb As Workbook
    Dim wsRep As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim report As String
    Dim lineText As String
    Dim wasOpen As Boolean

    On Error GoTo ErrHandler

    root = Mod_Util.GetProjectRoot()
    If root = "" Then
        MsgBox MSG_NO_REPORT, vbExclamation
        Exit Sub
    End If

    ' --- Проверка 1: файл отчёта действительно существует -------------
    ' Отчёт строится по результатам анализа схемы (BuildFlatStructure):
    ' книга "Адаптированная_структура_*.xlsx" в папке "02_Подготовка схемы"
    ' (W-PROMPT-00-SCHEMA-FIX; ранее — "Плоская_таблица_*.xlsx").
    prepPath = root & "\02_Подготовка схемы"
    If Not FolderExists(prepPath) Then
        MsgBox MSG_NO_REPORT, vbExclamation
        Exit Sub
    End If

    reportFile = NewestXlsxFile(prepPath)
    If reportFile = "" Then
        ' Файла результатов нет - анализ схемы ещё не выполнялся.
        MsgBox MSG_NO_REPORT, vbExclamation
        Exit Sub
    End If
    If Dir(prepPath & "\" & reportFile) = "" Then
        MsgBox MSG_NO_REPORT, vbExclamation
        Exit Sub
    End If

    ' --- Открытие книги отчёта (без дублирующего открытия) ------------
    wasOpen = False
    On Error Resume Next
    Set reportWb = Workbooks(reportFile)
    On Error GoTo ErrHandler
    If Not reportWb Is Nothing Then
        wasOpen = True
    Else
        Set reportWb = Workbooks.Open(prepPath & "\" & reportFile, _
                                      ReadOnly:=True, UpdateLinks:=0, _
                                      AddToMru:=False)
    End If
    If reportWb Is Nothing Then
        MsgBox MSG_NO_REPORT, vbExclamation
        Exit Sub
    End If

    ' --- Проверка 2: лист, к которому идёт обращение, существует ------
    ' W-PROMPT-00-SCHEMA-FIX: лист переименован в "Адаптированная_структура";
    ' старое имя "Плоская_таблица" принимается для книг, созданных до
    ' переименования.
    If SheetExistsInBook(reportWb, "Адаптированная_структура") Then
        Set wsRep = reportWb.Worksheets("Адаптированная_структура")
    ElseIf SheetExistsInBook(reportWb, "Плоская_таблица") Then
        Set wsRep = reportWb.Worksheets("Плоская_таблица")
    Else
        If Not wasOpen Then reportWb.Close SaveChanges:=False
        MsgBox MSG_NO_REPORT, vbExclamation
        Exit Sub
    End If

    ' --- Проверка 3: диапазон не пуст (LastRow > 1) -------------------
    lastRow = LastUsedRowOfSheet(wsRep)
    If lastRow <= 1 Then
        If Not wasOpen Then reportWb.Close SaveChanges:=False
        MsgBox MSG_NO_REPORT, vbExclamation
        Exit Sub
    End If

    ' --- Формирование текста отчёта -----------------------------------
    report = "Отчет об обнаружении (" & reportFile & "):" & vbCrLf & vbCrLf
    For r = 1 To lastRow
        lineText = Trim(CStr(wsRep.Cells(r, 1).value))
        If Len(lineText) > 0 Then
            report = report & lineText & vbCrLf
        End If
    Next r

    ' Защита от переполнения MsgBox (обрезка очень длинного отчёта).
    If Len(report) > 3000 Then
        report = Left(report, 3000) & vbCrLf & "... (см. полный отчёт в файле)"
    End If

    If Not wasOpen Then reportWb.Close SaveChanges:=False

    MsgBox report, vbInformation
    Mod_Util.WriteLog "Показан отчёт обнаружения: " & reportFile
    Exit Sub

CleanUp:
    ' Закрываем книгу отчёта, если открывали её сами.
    On Error Resume Next
    If Not reportWb Is Nothing Then
        If Not wasOpen Then reportWb.Close SaveChanges:=False
    End If
    On Error GoTo 0
    Exit Sub

ErrHandler:
    Mod_Util.WriteLog "Ошибка в ShowDiscoveryReport_Click: " & Err.Description
    MsgBox MSG_NO_REPORT, vbExclamation
    Err.Clear
    GoTo CleanUp
End Sub

' ------------------------------------------------------------
' Открыть папку Логи (кнопка 1, лист «Справка»)
' ------------------------------------------------------------
Public Sub OpenLogsFolder_Click()
    Dim p As String
    On Error GoTo ErrHandler
    p = Mod_Util.GetLogsFolder()
    
    ' FIX-16: Проверка честного статуса открытия папки
    If Mod_Util.OpenFolderInExplorer(p) Then
        Mod_Util.WriteLog "Открыта папка логов: " & p
    Else
        Mod_Util.WriteLog "Не удалось открыть папку логов (путь пуст или недоступен): " & p
        MsgBox "Не удалось открыть папку: " & p, vbExclamation, "Открытие папки"
    End If
    
    Exit Sub
ErrHandler:
    Mod_Util.WriteLog "Ошибка в OpenLogsFolder_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

' ------------------------------------------------------------
' Обновить Readme (кнопка 4, лист «Справка»)
' ------------------------------------------------------------
Public Sub UpdateReadme_Click()
    On Error GoTo ErrHandler
    Call Mod_Docs.UpdateReadme
    Mod_Util.WriteLog "UpdateReadme_Click: документ обновлён"
    Exit Sub
ErrHandler:
    Mod_Util.WriteError "D003", "UpdateReadme_Click: ошибка обновления документа. Ошибка: " & Err.Description
    MsgBox "Ошибка D003: не удалось обновить документ.", vbCritical, "Документация"
    Err.Clear
End Sub

' ------------------------------------------------------------
' Восстановить кнопки и оформление (кнопка 2, лист «Справка»)
' ------------------------------------------------------------
Public Sub RestoreUI_Click()
    On Error GoTo ErrHandler
    RestoreUI
    Mod_Util.WriteLog "UI восстановлен вручную"
    Exit Sub
ErrHandler:
    Mod_Util.WriteLog "Ошибка в RestoreUI_Click: " & Err.Description
    MsgBox "Ошибка: " & Err.Description, vbExclamation
    Err.Clear
End Sub

Private Sub EnsureSheet_Readme(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim wsAny As Worksheet

    ' Проверка: есть ли лист "Readme"
    Set ws = Nothing
    For Each wsAny In wb.Worksheets
        If StrComp(wsAny.name, "Readme", vbTextCompare) = 0 Then
            Set ws = wsAny
            Exit For
        End If
    Next wsAny

    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.name = "Readme"
        ws.Range("A1").value = "Препроцессор структуры БД Pilot - инструкция"
        ws.Range("A2").value = "Инструкция формируется процедурой Mod_Docs.UpdateReadme."
        ws.Range("A3").value = "Нажмите кнопку ""Обновить Readme"" для пересборки."
        ws.Range("A1").Font.Bold = True
        ws.Columns("A").ColumnWidth = 100
        ws.Rows("2:3").WrapText = True
        Mod_Util.WriteLog "EnsureSheet_Readme: лист 'Readme' создан"
    Else
        Mod_Util.WriteLog "EnsureSheet_Readme: лист 'Readme' уже существует"
    End If
End Sub

'===============================================================
' Переставляет листы в порядке: Препроцессор, Настройки, Readme
'===============================================================
Private Sub ReorderSheets(ByVal wb As Workbook)
    Dim order As Variant
    Dim i As Long
    Dim ws As Worksheet
    Dim anchor As Worksheet

    order = Array("Препроцессор", "Настройки", "Readme")

    Set anchor = Nothing
    For i = LBound(order) To UBound(order)
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Worksheets(CStr(order(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If anchor Is Nothing Then
                ws.Move Before:=wb.Worksheets(1)
            Else
                ws.Move After:=anchor
            End If
            Set anchor = ws
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' W-AV-REFACTOR, п.4: безопасное удаление файла.
' Единая точка удаления файлов проекта: проверяет существование через Dir(),
' выполняет Kill под защитой обработки ошибок и возвращает результат.
' Возвращает True, если файла уже нет или он успешно удалён;
' False — если удалить не удалось (файл занят, нет прав и т.п.).
' ---------------------------------------------------------------------------
Public Function DeleteFileIfExists(ByVal filePath As String) As Boolean
    DeleteFileIfExists = True
    If Len(Dir(filePath)) = 0 Then Exit Function
    
    On Error Resume Next
    Kill filePath
    If Err.Number <> 0 Then
        DeleteFileIfExists = False
        Err.Clear
    End If
    On Error GoTo 0
End Function
