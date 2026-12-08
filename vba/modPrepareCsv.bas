Attribute VB_Name = "modPrepareCsv"
Option Explicit

' =====================================================================
'  ПРЕОБРАЗОВАТЕЛЬ ОТЧЁТОВ ТЕЛЕФОНИИ -> CSV ДЛЯ ПАЙПЛАЙНА (версия 3)
'  Excel 2016+. Без внешних зависимостей (WinHttp входит в состав Windows).
'  Вывод: UTF-8 (с BOM), разделитель полей — ";".
'
'  СПРАВОЧНИКИ — ЕДИНЫЙ ИСТОЧНИК В РЕПОЗИТОРИИ
'   Файл dictionaries.csv в GitHub-репозитории проекта, формат:
'     dict;id;name;extra
'     projects;1;ГЦЖС;
'     districts;113;Строгино;СЗАО
'     operators;17;op_login;Иванова Анна
'   Теги: projects, session_flags, results, transfers, lines, districts, operators.
'   Для operators в колонке name лежит ЛОГИН (ключ), ФИО — в extra.
'   Макрос СКАЧИВАЕТ dictionaries.csv при конвертации (адрес — константа DICT_URL
'   ниже) и кэширует рядом с книгой; без интернета работает с кэшем.
'   Новое значение в отчёте -> лист «Ошибки» (id=0) -> человек добавляет строку
'   в dictionaries.csv через редактор GitHub в браузере -> «2. Конвертация» ещё раз.
'   Справочных листов в книге НЕТ — книга хранит только этот модуль.
'
'  РАБОЧИЙ ЦИКЛ (три кнопки):
'   1. «Импорт»      — выбрать оба файла отчётов -> листы «Вход_*» (контроль «до»)
'   2. «Конвертация» — справочники из репозитория, тексты -> id, УТП -> код
'                      -> листы «Итог_*» (контроль «после»); вне словарей -> «Ошибки»
'   3. «Экспорт CSV» — incoming_ДАТА.csv + accepted_ДАТА.csv (РОВНО 2 файла)
'
'  КНИГА: этот модуль + листы, создаваемые автоматически:
'   Вход_поступившие, Вход_принятые, Итог_поступившие, Итог_принятые, Ошибки,
'   Рассогласования УТП. На «Ошибки» в 4-й колонке — готовые строки
'   для вставки в dictionaries.csv (id подставляются автоматически).
'  Версия 3.2: + скорость (ручной пересчёт/события отключаются на время
'   этапов), + лист «Рассогласования УТП», + подсказки-строки на «Ошибки».
' =====================================================================

' АДРЕС СПРАВОЧНИКОВ: подставьте свой (см. репозиторий -> файл -> Raw)
Private Const DICT_URL As String = "https://raw.githubusercontent.com/loky1109/SK_dash/main/dictionaries.csv"
Private Const DICT_CACHE As String = "dictionaries_cache.csv"

Private Const SH_REPORT As String = "Отчёт"
Private Const SH_IN_INCOMING As String = "Вход_поступившие"
Private Const SH_IN_ACCEPTED As String = "Вход_принятые"
Private Const SH_OUT_INCOMING As String = "Итог_поступившие"
Private Const SH_OUT_ACCEPTED As String = "Итог_принятые"
Private Const SH_ERRORS As String = "Ошибки"
Private Const SH_CONFLICTS As String = "Рассогласования УТП"

' Ускорение длительных этапов: выключаем перерисовку, события и
' автопересчёт формул на время работы; ВСЕГДА возвращать обратно (False)
' и при ошибке — иначе Excel «зависнет» без обновления экрана.
Private Sub SpeedUp(ByVal on_ As Boolean)
    If on_ Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
        Application.Cursor = xlWait
    Else
        Application.Cursor = xlDefault
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
End Sub

' ---------------------------------------------------------------------
' ЭТАП 1. ИМПОРТ
' ---------------------------------------------------------------------
Public Sub Step1_Import()
    Dim fIn As String, fAcc As String, log As String
    
    fIn = PickFile("Шаг 1. Выберите файл «ВСЕ - Поступившие»")
    If fIn = "" Then Exit Sub
    fAcc = PickFile("Шаг 2. Выберите файл «ВСЕ - Принятые»")
    If fAcc = "" Then Exit Sub
    
    On Error GoTo Fatal
    SpeedUp True
    
    log = ImportIncoming(fIn)
    log = log & ImportAccepted(fAcc)
    ClearSheet SH_OUT_INCOMING
    ClearSheet SH_OUT_ACCEPTED
    ClearSheet SH_ERRORS
    
    SpeedUp False
    
    MsgBox "Импорт завершён:" & vbCrLf & vbCrLf & log & vbCrLf & _
           "Данные на листах «Вход_*» — проверьте их глазами." & vbCrLf & _
           "Затем нажмите «2. Конвертация».", vbInformation
    Exit Sub
Fatal:
    SpeedUp False
    MsgBox "Сбой на этапе импорта: " & Err.Description, vbCritical
End Sub

' --- Поступившие: отбор и чистка нужных столбцов -> лист «Вход_поступившие» ---
Private Function ImportIncoming(ByVal path As String) As String
    Dim data As Variant, map As Object
    Dim lr As Long, lc As Long, r As Long, n As Long, i As Long
    Dim cId As Long, cSess As Long, cProj As Long, cFlag As Long, cStart As Long
    Dim cRes As Long, cTalk As Long, cQueue As Long, cTransfer As Long
    Dim out() As Variant, ds As String, badDates As Long
    Dim h As Variant
    
    data = LoadReportData(path, lr, lc)
    If Not IsArray(data) Then
        ImportIncoming = "«Поступившие»: файл пуст или лист «Отчёт» не найден — ПРОПУЩЕН." & vbCrLf
        Exit Function
    End If
    Set map = HeaderMap(data)
    cId = FindCol(map, Array("id звонка"))
    cSess = FindCol(map, Array("родительская сессия"))
    cProj = FindCol(map, Array("проект"))
    cFlag = FindCol(map, Array("признак родительской сессии"))
    cStart = FindCol(map, Array("время поступления звонка в ivr", "дата и время поступления звонка"))
    cRes = FindCol(map, Array("результат звонка"))
    cTalk = FindCol(map, Array("длительность диалога, сек"))
    cQueue = FindCol(map, Array("длительность ожидания в очереди, сек"))
    cTransfer = FindCol(map, Array("направление передачи"))
    
    If cId = 0 Or cStart = 0 Then
        ImportIncoming = "«Поступившие»: не найдены обязательные столбцы ([ID звонка], [дата/время поступления]) — ПРОПУЩЕН." & vbCrLf
        Exit Function
    End If
    
    n = UBound(data, 1) - 1
    ReDim out(1 To n + 1, 1 To 9)
    h = Array("call_id", "session_id", "project", "session_flag", "call_start", _
              "result", "talk_sec", "queue_sec", "transfer")
    For i = 0 To UBound(h): out(1, i + 1) = h(i): Next
    
    For r = 2 To UBound(data, 1)
        ds = DateIso(data, cStart, r)
        If ds = "" Then badDates = badDates + 1
        out(r, 1) = Txt(data, cId, r)
        out(r, 2) = Txt(data, cSess, r)
        out(r, 3) = Txt(data, cProj, r)
        out(r, 4) = Txt(data, cFlag, r)
        out(r, 5) = ds
        out(r, 6) = Txt(data, cRes, r)
        out(r, 7) = NumVal(data, cTalk, r)
        out(r, 8) = NumVal(data, cQueue, r)
        out(r, 9) = Txt(data, cTransfer, r)
    Next r
    
    WriteOut SH_IN_INCOMING, out
    ImportIncoming = "«Поступившие»: строк " & n & _
                     IIf(badDates > 0, ", пустых/нераспознанных дат: " & badDates, "") & "." & vbCrLf
End Function

' --- Принятые: отбор и чистка -> лист «Вход_принятые»
'     (ФИО оператора сохраняем как служебную колонку operator_name — в CSV не попадёт) ---
Private Function ImportAccepted(ByVal path As String) As String
    Dim data As Variant, map As Object
    Dim lr As Long, lc As Long, r As Long, n As Long, i As Long
    Dim cId As Long, cSess As Long, cProj As Long, cFlag As Long, cStart As Long
    Dim cLogin As Long, cFio As Long, cTalk As Long, cQueue As Long, cAcw As Long
    Dim cTransfer As Long, cDist As Long, cLine As Long
    Dim cService As Long, cTopic As Long, cSub As Long
    Dim out() As Variant, ds As String, badDates As Long
    Dim h As Variant
    
    data = LoadReportData(path, lr, lc)
    If Not IsArray(data) Then
        ImportAccepted = "«Принятые»: файл пуст или лист «Отчёт» не найден — ПРОПУЩЕН." & vbCrLf
        Exit Function
    End If
    Set map = HeaderMap(data)
    cId = FindCol(map, Array("id звонка"))
    cSess = FindCol(map, Array("родительская сессия"))
    cProj = FindCol(map, Array("проект"))
    cFlag = FindCol(map, Array("признак родительской сессии"))
    cStart = FindCol(map, Array("дата и время поступления звонка", "время поступления звонка в ivr"))
    cLogin = FindCol(map, Array("логин оператора"))
    cFio = FindCol(map, Array("фио оператора"))
    cTalk = FindCol(map, Array("длительность диалога, сек"))
    cQueue = FindCol(map, Array("длительность ожидания в очереди, сек"))
    cAcw = FindCol(map, Array("длительность поствызывной обработки, сек"))
    cTransfer = FindCol(map, Array("направление передачи"))
    cDist = FindCol(map, Array("район"))
    cLine = FindCol(map, Array("направление"))
    cService = FindCol(map, Array("услуга"))
    cTopic = FindCol(map, Array("тематика"))
    cSub = FindCol(map, Array("подтематика"))
    
    If cId = 0 Or cStart = 0 Then
        ImportAccepted = "«Принятые»: не найдены обязательные столбцы ([ID звонка], [дата/время поступления]) — ПРОПУЩЕН." & vbCrLf
        Exit Function
    End If
    
    n = UBound(data, 1) - 1
    ReDim out(1 To n + 1, 1 To 16)
    h = Array("call_id", "session_id", "project", "session_flag", "call_start", _
              "operator_login", "operator_name", "talk_sec", "queue_sec", "transfer", _
              "acw_sec", "district", "line", "service", "topic", "subtopic")
    For i = 0 To UBound(h): out(1, i + 1) = h(i): Next
    
    For r = 2 To UBound(data, 1)
        ds = DateIso(data, cStart, r)
        If ds = "" Then badDates = badDates + 1
        out(r, 1) = Txt(data, cId, r)
        out(r, 2) = Txt(data, cSess, r)
        out(r, 3) = Txt(data, cProj, r)
        out(r, 4) = Txt(data, cFlag, r)
        out(r, 5) = ds
        out(r, 6) = Txt(data, cLogin, r)
        out(r, 7) = Txt(data, cFio, r)
        out(r, 8) = NumVal(data, cTalk, r)
        out(r, 9) = NumVal(data, cQueue, r)
        out(r, 10) = Txt(data, cTransfer, r)
        out(r, 11) = NumVal(data, cAcw, r)
        out(r, 12) = Txt(data, cDist, r)
        out(r, 13) = Txt(data, cLine, r)
        out(r, 14) = Txt(data, cService, r)
        out(r, 15) = Txt(data, cTopic, r)
        out(r, 16) = Txt(data, cSub, r)
    Next r
    
    WriteOut SH_IN_ACCEPTED, out
    ImportAccepted = "«Принятые»: строк " & n & _
                     IIf(badDates > 0, ", пустых/нераспознанных дат: " & badDates, "") & "." & vbCrLf
End Function

' ---------------------------------------------------------------------
' ЭТАП 2. КОНВЕРТАЦИЯ (справочники из репозитория, тексты -> id, УТП -> код)
' ---------------------------------------------------------------------
Public Sub Step2_Convert()
    Dim errs As Collection, confl As Collection, dicts As Object
    Dim nConflicts As Long, nOrphans As Long, nMalformed As Long
    Dim nIn As Long, nAcc As Long, nErr As Long
    Dim fromCache As Boolean
    
    If IsSheetEmpty(SH_IN_INCOMING) And IsSheetEmpty(SH_IN_ACCEPTED) Then
        MsgBox "Листы «Вход_*» пусты — сначала выполните «1. Импорт».", vbExclamation
        Exit Sub
    End If
    
    On Error GoTo Fatal
    SpeedUp True
    
    Set errs = New Collection
    Set confl = New Collection
    Set dicts = LoadDictionaries(fromCache)
    nConflicts = 0: nOrphans = 0: nMalformed = 0
    
    If Not IsSheetEmpty(SH_IN_INCOMING) Then nIn = ConvertIncoming(errs, dicts)
    If Not IsSheetEmpty(SH_IN_ACCEPTED) Then nAcc = ConvertAccepted(errs, dicts, confl, nConflicts, nOrphans, nMalformed)
    WriteErrors errs, dicts
    WriteConflicts confl
    nErr = errs.Count
    
    SpeedUp False
    
    MsgBox "Конвертация завершена:" & vbCrLf & vbCrLf & _
           "Поступившие: " & nIn & " строк" & vbCrLf & _
           "Принятые: " & nAcc & " строк" & vbCrLf & _
           "Рассогласований УТП (ветка обнулена): " & nConflicts & _
           IIf(nConflicts > 0, " — см. лист «" & SH_CONFLICTS & "»", "") & vbCrLf & _
           "Пустых услуг с «осиротевшей» тематикой: " & nOrphans & vbCrLf & _
           "Не распознан формат УТП: " & nMalformed & vbCrLf & _
           "Значений вне словарей: " & nErr & IIf(nErr > 0, " — см. лист «Ошибки» (id=0)", "") & vbCrLf & vbCrLf & _
           "Результат на листах «Итог_*» — проверьте числа глазами." & vbCrLf & _
           "Затем нажмите «3. Экспорт CSV»." & _
           IIf(fromCache, vbCrLf & vbCrLf & "ВНИМАНИЕ: справочники загружены из локальной копии (репозиторий недоступен).", ""), _
           IIf(nErr > 0 Or nMalformed > 0, vbExclamation, vbInformation)
    Exit Sub
Fatal:
    SpeedUp False
    MsgBox "Сбой на этапе конвертации: " & Err.Description, vbCritical
End Sub

' --- Поступившие -> Итог_поступившие (числовые ID) ---
Private Function ConvertIncoming(ByVal errs As Collection, ByVal dicts As Object) As Long
    Dim data As Variant, map As Object
    Dim dProj As Object, dFlags As Object, dResults As Object, dTransfer As Object
    Dim out() As Variant, r As Long, n As Long, i As Long
    Dim c() As Long, h As Variant
    
    data = ReadSheet(SH_IN_INCOMING)
    Set map = HeaderMap(data)
    Set dProj = DictByTag(dicts, "projects")
    Set dFlags = DictByTag(dicts, "session_flags")
    Set dResults = DictByTag(dicts, "results")
    Set dTransfer = DictByTag(dicts, "transfers")
    
    ReDim c(1 To 9)
    c(1) = FindCol(map, Array("call_id"))
    c(2) = FindCol(map, Array("session_id"))
    c(3) = FindCol(map, Array("project"))
    c(4) = FindCol(map, Array("session_flag"))
    c(5) = FindCol(map, Array("call_start"))
    c(6) = FindCol(map, Array("result"))
    c(7) = FindCol(map, Array("talk_sec"))
    c(8) = FindCol(map, Array("queue_sec"))
    c(9) = FindCol(map, Array("transfer"))
    
    n = UBound(data, 1) - 1
    ReDim out(1 To n + 1, 1 To 9)
    h = Array("call_id", "session_id", "project_id", "session_flag_id", "call_start", _
              "result_id", "talk_sec", "queue_sec", "transfer_id")
    For i = 0 To UBound(h): out(1, i + 1) = h(i): Next
    
    For r = 2 To UBound(data, 1)
        out(r, 1) = Txt(data, c(1), r)
        out(r, 2) = Txt(data, c(2), r)
        out(r, 3) = LookupId(dProj, Txt(data, c(3), r), SH_OUT_INCOMING, "project", errs)
        out(r, 4) = LookupId(dFlags, Txt(data, c(4), r), SH_OUT_INCOMING, "session_flag", errs)
        out(r, 5) = FmtCell(data(r, c(5)))
        out(r, 6) = LookupId(dResults, Txt(data, c(6), r), SH_OUT_INCOMING, "result", errs)
        out(r, 7) = NumVal(data, c(7), r)
        out(r, 8) = NumVal(data, c(8), r)
        out(r, 9) = LookupId(dTransfer, Txt(data, c(9), r), SH_OUT_INCOMING, "transfer", errs)
    Next r
    
    WriteOut SH_OUT_INCOMING, out
    ConvertIncoming = n
End Function

' --- Принятые -> Итог_принятые (ID + utp_code + is_lp) ---
Private Function ConvertAccepted(ByVal errs As Collection, ByVal dicts As Object, ByVal confl As Collection, _
        ByRef nConflicts As Long, ByRef nOrphans As Long, ByRef nMalformed As Long) As Long
    Dim data As Variant, map As Object
    Dim dProj As Object, dFlags As Object, dTransfer As Object, dDist As Object, dLines As Object, dOps As Object
    Dim out() As Variant, r As Long, n As Long, i As Long
    Dim c() As Long, h As Variant
    Dim svc As String, tp As String, sb As String
    Dim utpCode As Long, isLP As Boolean, stat As String, errMsg As String
    
    data = ReadSheet(SH_IN_ACCEPTED)
    Set map = HeaderMap(data)
    Set dProj = DictByTag(dicts, "projects")
    Set dFlags = DictByTag(dicts, "session_flags")
    Set dTransfer = DictByTag(dicts, "transfers")
    Set dDist = DictByTag(dicts, "districts")
    Set dLines = DictByTag(dicts, "lines")
    Set dOps = DictByTag(dicts, "operators")
    
    ReDim c(1 To 16)
    c(1) = FindCol(map, Array("call_id"))
    c(2) = FindCol(map, Array("session_id"))
    c(3) = FindCol(map, Array("project"))
    c(4) = FindCol(map, Array("session_flag"))
    c(5) = FindCol(map, Array("call_start"))
    c(6) = FindCol(map, Array("operator_login"))
    c(7) = FindCol(map, Array("operator_name"))
    c(8) = FindCol(map, Array("talk_sec"))
    c(9) = FindCol(map, Array("queue_sec"))
    c(10) = FindCol(map, Array("transfer"))
    c(11) = FindCol(map, Array("acw_sec"))
    c(12) = FindCol(map, Array("district"))
    c(13) = FindCol(map, Array("line"))
    c(14) = FindCol(map, Array("service"))
    c(15) = FindCol(map, Array("topic"))
    c(16) = FindCol(map, Array("subtopic"))
    
    n = UBound(data, 1) - 1
    ReDim out(1 To n + 1, 1 To 14)
    h = Array("call_id", "session_id", "project_id", "session_flag_id", "call_start", _
              "operator_id", "talk_sec", "queue_sec", "transfer_id", "acw_sec", _
              "district_id", "line_id", "utp_code", "is_lp")
    For i = 0 To UBound(h): out(1, i + 1) = h(i): Next
    
    For r = 2 To UBound(data, 1)
        svc = Txt(data, c(14), r)
        tp = Txt(data, c(15), r)
        sb = Txt(data, c(16), r)
        utpCode = EncodeUtp(svc, tp, sb, isLP, stat, errMsg)
        If stat = "conflict" Then
            nConflicts = nConflicts + 1
            confl.Add Array(Txt(data, c(1), r), svc, tp, sb, errMsg)
        End If
        If stat = "orphan" Then nOrphans = nOrphans + 1
        If stat = "malformed" Then
            nMalformed = nMalformed + 1
            errs.Add Array(SH_OUT_ACCEPTED, "utp", errMsg)
        End If
        
        out(r, 1) = Txt(data, c(1), r)
        out(r, 2) = Txt(data, c(2), r)
        out(r, 3) = LookupId(dProj, Txt(data, c(3), r), SH_OUT_ACCEPTED, "project", errs)
        out(r, 4) = LookupId(dFlags, Txt(data, c(4), r), SH_OUT_ACCEPTED, "session_flag", errs)
        out(r, 5) = FmtCell(data(r, c(5)))
        out(r, 6) = LookupId(dOps, Txt(data, c(6), r), SH_OUT_ACCEPTED, "operator_login", errs)
        out(r, 7) = NumVal(data, c(8), r)
        out(r, 8) = NumVal(data, c(9), r)
        out(r, 9) = LookupId(dTransfer, Txt(data, c(10), r), SH_OUT_ACCEPTED, "transfer", errs)
        out(r, 10) = NumVal(data, c(11), r)
        out(r, 11) = LookupId(dDist, Txt(data, c(12), r), SH_OUT_ACCEPTED, "district", errs)
        out(r, 12) = LookupId(dLines, Txt(data, c(13), r), SH_OUT_ACCEPTED, "line", errs)
        out(r, 13) = utpCode
        out(r, 14) = IIf(isLP, 1, 0)
    Next r
    
    WriteOut SH_OUT_ACCEPTED, out
    ConvertAccepted = n
End Function

' ---------------------------------------------------------------------
' КОДИРОВАНИЕ УТП
'  Правила (приоритет родителя строго сверху вниз):
'   - Услуга пуста -> вся ветка считается пустой (тематика — артефакт
'     отмены выбора), код = 0.                                    [orphan]
'   - Тематика от другой услуги -> тематика и подтематика обнуляются,
'     остаётся код услуги.                                      [conflict]
'   - Подтематика не от своей тематики -> обнуляется только она. [conflict]
'   - Формат текста не распознан -> код 0 + запись на «Ошибки».  [malformed]
'     ИСКЛЮЧЕНИЕ: подтематика без номерного кода в начале считается
'     ПУСТОЙ (молча, без «Ошибки») — так исторически встречаются
'     не-справочные значения в этом поле.
'  Код: услуга * 1 000 000 + тематика * 1000 + подтематика.
'  ЛП: суффикс « (ЛП)» в услуге ИЛИ тематика в диапазоне 11-20.
' ---------------------------------------------------------------------
Private Function EncodeUtp(ByVal svc As String, ByVal topic As String, ByVal subN As String, _
        ByRef isLP As Boolean, ByRef stat As String, ByRef errMsg As String) As Long
    Dim sn As Long, tn As Long, pn As Long
    Dim tu As Long, tt As Long, pu As Long, pt As Long
    Dim hasS As Boolean, hasT As Boolean, hasP As Boolean
    
    EncodeUtp = 0
    isLP = False
    stat = ""
    errMsg = ""
    svc = Trim(svc): topic = Trim(topic): subN = Trim(subN)

    hasS = ParseService(svc, sn, isLP)
    If Not hasS Then
        If svc <> "" Then
            stat = "malformed"
            errMsg = "Услуга: не распознан формат '" & svc & "'"
        ElseIf topic <> "" Or subN <> "" Then
            stat = "orphan"   ' услуга пуста, тематика осталась — артефакт
        End If
        Exit Function
    End If
    
    EncodeUtp = sn * 1000000
    hasT = ParseLevel2(topic, tu, tt)
    If hasT Then
        If tu <> sn Then
            stat = "conflict"  ' тематика не от этой услуги — обнуляем ветку
            errMsg = "Тематика " & topic & " относится к услуге " & tu & _
                     ", а звонок заведён на услугу " & sn
        Else
            EncodeUtp = EncodeUtp + tt * 1000
            If tt >= 11 And tt <= 20 Then isLP = True
            hasP = ParseLevel3(subN, pu, pt, pn)
            If hasP Then
                If pu <> sn Or pt <> tt Then
                    stat = "conflict"  ' подтематика не от этой тематики
                    errMsg = "Подтематика " & subN & " относится к " & pu & "." & pt & _
                             ", а в звонке заведена тематика " & sn & "." & tt
                Else
                    EncodeUtp = EncodeUtp + pn
                End If
            End If
            ' подтематика без номерного кода -> считаем поле пустым (молча)
        End If
    ElseIf topic <> "" Then
        stat = "malformed"
        errMsg = "Тематика: не распознан формат '" & topic & "'"
    End If
End Function

' "201. Название (ЛП)" -> номер; False если номер не найден
Private Function ParseService(ByVal s As String, ByRef num As Long, ByRef isLP As Boolean) As Boolean
    Dim p As Long, pref As String
    ParseService = False
    isLP = False
    If s = "" Then Exit Function
    p = InStr(s, ".")
    If p <= 1 Then Exit Function
    pref = Trim(Left(s, p - 1))
    If pref = "" Then Exit Function
    If Not pref Like String(Len(pref), "#") Then Exit Function
    num = CLng(pref)
    If Right(s, 5) = " (ЛП)" Then isLP = True
    ParseService = True
End Function

' "201.02 - Название" -> (201, 02); False если формат не тот
Private Function ParseLevel2(ByVal s As String, ByRef u As Long, ByRef t As Long) As Boolean
    Dim p As Long, parts() As String
    ParseLevel2 = False
    If s = "" Then Exit Function
    p = InStr(s, " - ")
    If p = 0 Then Exit Function
    parts = Split(Trim(Left(s, p - 1)), ".")
    If UBound(parts) <> 1 Then Exit Function
    If Not IsAllDigits(parts(0)) Or Not IsAllDigits(parts(1)) Then Exit Function
    u = CLng(parts(0)): t = CLng(parts(1))
    ParseLevel2 = True
End Function

' "201.02.03 - Название" -> (201, 02, 03); False если формат не тот
Private Function ParseLevel3(ByVal s As String, ByRef u As Long, ByRef t As Long, ByRef subN As Long) As Boolean
    Dim p As Long, parts() As String
    ParseLevel3 = False
    If s = "" Then Exit Function
    p = InStr(s, " - ")
    If p = 0 Then Exit Function
    parts = Split(Trim(Left(s, p - 1)), ".")
    If UBound(parts) <> 2 Then Exit Function
    If Not IsAllDigits(parts(0)) Or Not IsAllDigits(parts(1)) Or Not IsAllDigits(parts(2)) Then Exit Function
    u = CLng(parts(0)): t = CLng(parts(1)): subN = CLng(parts(2))
    ParseLevel3 = True
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    IsAllDigits = (s <> "") And (s Like String(Len(s), "#"))
End Function

' ---------------------------------------------------------------------
' СПРАВОЧНИКИ ИЗ РЕПОЗИТОРИЯ (dictionaries.csv)
' ---------------------------------------------------------------------

' Скачивает dictionaries.csv (при сбое — берёт локальный кэш рядом с книгой).
' Возвращает мастер-словарь: тег -> Dictionary(ключ_регистронезависимый -> id)
Private Function LoadDictionaries(ByRef fromCache As Boolean) As Object
    Dim body As String, cachePath As String
    cachePath = ThisWorkbook.Path & "\" & DICT_CACHE
    
    body = DownloadText(DICT_URL)
    If body = "" Then
        body = ReadLocalFile(cachePath)
        If body = "" Then
            Err.Raise vbObjectError + 1002, , _
                "Не удалось получить справочники:" & vbCrLf & _
                "— нет доступа к " & DICT_URL & vbCrLf & _
                "— и нет локальной копии " & cachePath & vbCrLf & vbCrLf & _
                "Проверьте интернет и адрес репозитория в константе DICT_URL."
        End If
        fromCache = True
    Else
        SaveLocalFile cachePath, body
    End If
    Set LoadDictionaries = ParseDictionaries(body)
End Function

' HTTP GET -> текст; "" при любой ошибке
Private Function DownloadText(ByVal url As String) As String
    On Error GoTo Fail
    Dim req As Object, stm As Object
    Set req = CreateObject("WinHttp.WinHttpRequest.5.1")
    req.Open "GET", url, False
    req.setTimeouts 15000, 15000, 15000, 15000
    req.Send
    If req.Status <> 200 Then GoTo Fail
    ' Читаем байты и декодируем как UTF-8 (независимо от заголовков сервера)
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write req.ResponseBody
    stm.Position = 0
    stm.Type = 2
    stm.Charset = "utf-8"
    DownloadText = stm.ReadText
    stm.Close
    Exit Function
Fail:
    DownloadText = ""
End Function

Private Function ReadLocalFile(ByVal path As String) As String
    On Error GoTo Fail
    Dim stm As Object, b() As Byte, enc As String
    ' Читаем сырые байты и определяем кодировку:
    ' валидный UTF-8 -> utf-8 (BOM при декодировании отбрасывается сам);
    ' иначе -> windows-1251 (экспорт CSV из Excel)
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.LoadFromFile path
    If stm.Size = 0 Then stm.Close: GoTo Fail
    b = stm.Read
    stm.Close
    If IsValidUtf8(b) Then enc = "utf-8" Else enc = "windows-1251"
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write b
    stm.Position = 0
    stm.Type = 2
    stm.Charset = enc
    ReadLocalFile = stm.ReadText
    stm.Close
    Exit Function
Fail:
    ReadLocalFile = ""
End Function

' Строгая проверка: массив байт — корректный UTF-8 (BOM допустим)
Private Function IsValidUtf8(ByRef b() As Byte) As Boolean
    Dim i As Long, n As Long, c As Long
    n = UBound(b) + 1
    i = 0
    Do While i < n
        c = b(i)
        If c < 128 Then
            i = i + 1
        ElseIf c >= 194 And c <= 223 Then      ' 2 байта (C0/C1 запрещены)
            If i + 1 >= n Then Exit Function
            If (b(i + 1) And 192) <> 128 Then Exit Function
            i = i + 2
        ElseIf c >= 224 And c <= 239 Then      ' 3 байта
            If i + 2 >= n Then Exit Function
            If (b(i + 1) And 192) <> 128 Then Exit Function
            If (b(i + 2) And 192) <> 128 Then Exit Function
            i = i + 3
        ElseIf c >= 240 And c <= 244 Then      ' 4 байта
            If i + 3 >= n Then Exit Function
            If (b(i + 1) And 192) <> 128 Then Exit Function
            If (b(i + 2) And 192) <> 128 Then Exit Function
            If (b(i + 3) And 192) <> 128 Then Exit Function
            i = i + 4
        Else
            Exit Function
        End If
    Loop
    IsValidUtf8 = True
End Function

Private Sub SaveLocalFile(ByVal path As String, ByVal body As String)
    On Error Resume Next
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText body
    stm.SaveToFile path, 2
    stm.Close
End Sub

' Разбор dictionaries.csv: тег -> Dictionary(ключ -> id)
' Ключ — всегда колонка name (для operators там лежит логин)
Private Function ParseDictionaries(ByVal body As String) As Object
    Dim master As Object, lines() As String, i As Long
    Dim fields() As String, tag As String, key As String
    Dim d As Object
    
    Set master = CreateObject("Scripting.Dictionary")
    master.CompareMode = 1
    lines = Split(body, vbLf)
    
    For i = LBound(lines) To UBound(lines)
        Dim ln As String
        ln = Trim(Replace(lines(i), vbCr, ""))
        If ln = "" Then GoTo NextLine
        If Left(ln, 1) = "#" Then GoTo NextLine   ' комментарии
        fields = ParseCsvLine(ln)
        If UBound(fields) < 2 Then GoTo NextLine
        If LCase(fields(0)) = "dict" Then GoTo NextLine   ' заголовок
        If Not IsAllDigits(Trim(fields(1))) Then GoTo NextLine
        
        tag = CanonTag(LCase(Trim(fields(0))))
        key = UCase(Trim(fields(2)))
        If key = "" Then GoTo NextLine
        
        If Not master.Exists(tag) Then
            Set d = CreateObject("Scripting.Dictionary")
            d.CompareMode = 1
            master.Add tag, d
        End If
        Set d = master(tag)
        If Not d.Exists(key) Then d.Add key, CLng(Trim(fields(1)))
NextLine:
    Next i
    
    Set ParseDictionaries = master
End Function

' Приведение тега словаря к канонической форме (ед./мн. число, синонимы)
Private Function CanonTag(ByVal t As String) As String
    Select Case t
        Case "projects", "project": CanonTag = "projects"
        Case "session_flags", "session_flag": CanonTag = "session_flags"
        Case "results", "result": CanonTag = "results"
        Case "transfers", "transfer": CanonTag = "transfers"
        Case "lines", "line": CanonTag = "lines"
        Case "districts", "district": CanonTag = "districts"
        Case "operators", "operator", "operator_login": CanonTag = "operators"
        Case Else: CanonTag = t
    End Select
End Function

' Словарь по тегу; отсутствующий тег = пустой словарь (всё уйдёт на «Ошибки»)
Private Function DictByTag(ByVal master As Object, ByVal tag As String) As Object
    Dim d As Object
    If master.Exists(tag) Then
        Set DictByTag = master(tag)
    Else
        Set d = CreateObject("Scripting.Dictionary")
        d.CompareMode = 1
        Set DictByTag = d
    End If
End Function

' Разбор строки CSV (разделитель ";", кавычки) -> 0-based массив полей
Private Function ParseCsvLine(ByVal line As String) As Variant
    Dim out() As String, n As Long, i As Long, ch As String
    Dim inQ As Boolean, cur As String
    n = 0: cur = "": inQ = False
    ReDim out(0 To 0)
    For i = 1 To Len(line)
        ch = Mid(line, i, 1)
        If inQ Then
            If ch = """" Then
                If i < Len(line) Then
                    If Mid(line, i + 1, 1) = """" Then
                        cur = cur & """"
                        i = i + 1
                    Else
                        inQ = False
                    End If
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            Select Case ch
                Case ";"
                    out(n) = cur
                    n = n + 1
                    ReDim Preserve out(0 To n)
                    cur = ""
                Case """"
                    inQ = True
                Case Else
                    cur = cur & ch
            End Select
        End If
    Next i
    out(n) = cur
    ParseCsvLine = out
End Function

' Пустое значение -> 0 без ошибки; значение вне словаря -> 0 + запись на «Ошибки»
Private Function LookupId(ByVal d As Object, ByVal val As String, _
                          ByVal sheetCtx As String, ByVal field As String, _
                          ByVal errs As Collection) As Long
    val = Trim(val)
    If val = "" Then
        LookupId = 0
    ElseIf d.Exists(val) Then
        LookupId = CLng(d(val))
    Else
        LookupId = 0
        errs.Add Array(sheetCtx, field, val)
    End If
End Function

' ---------------------------------------------------------------------
' ЛИСТ «ОШИБКИ»
' ---------------------------------------------------------------------
Private Sub WriteErrors(ByVal errs As Collection, ByVal dicts As Object)
    Dim ws As Worksheet, i As Long, lastRow As Long, r As Long
    Dim out() As Variant, e As Variant
    Dim nextIds As Object, tag As String, v As String, nid As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(SH_ERRORS)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = SH_ERRORS
    End If
    ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("Лист", "Поле", "Значение", "Строка для dictionaries.csv")
    If errs.Count = 0 Then GoTo Finish
    ReDim out(1 To errs.Count, 1 To 3)
    For i = 1 To errs.Count
        e = errs(i)
        out(i, 1) = e(0)
        out(i, 2) = e(1)
        out(i, 3) = e(2)
    Next i
    ws.Range("A2").Resize(errs.Count, 3).Value = out
    ws.Range("A1:C" & errs.Count + 1).RemoveDuplicates Columns:=Array(1, 2, 3), Header:=xlYes
    
    ' Готовые строки для вставки в dictionaries.csv (после дедупликации,
    ' чтобы id не расходовались впустую). extra (ФИО/округ) дописывает человек.
    Set nextIds = BuildNextIds(dicts)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastRow
        tag = TagForField(CStr(ws.Cells(r, 2).Value))
        If tag <> "" Then
            If Not nextIds.Exists(tag) Then nextIds.Add tag, 1
            v = CStr(ws.Cells(r, 3).Value)
            nid = CLng(nextIds(tag))
            nextIds(tag) = nid + 1
            If InStr(v, ";") > 0 Then v = """" & Replace(v, """", """""") & """"
            ws.Cells(r, 4).Value = tag & ";" & nid & ";" & v & ";"
        End If
    Next r
Finish:
    ws.Columns("A:D").AutoFit
End Sub

' Следующие свободные id по каждому словарю (максимум + 1)
Private Function BuildNextIds(ByVal dicts As Object) As Object
    Dim res As Object, tag As Variant, d As Object, k As Variant, mx As Long
    Set res = CreateObject("Scripting.Dictionary")
    For Each tag In dicts.Keys
        mx = 0
        Set d = dicts(tag)
        For Each k In d.Keys
            If CLng(d(k)) > mx Then mx = CLng(d(k))
        Next k
        res.Add CStr(tag), mx + 1
    Next tag
    Set BuildNextIds = res
End Function

' Имя поля отчёта -> тег словаря ("" = не из словаря, подсказка не нужна)
Private Function TagForField(ByVal field As String) As String
    Select Case LCase(Trim(field))
        Case "project": TagForField = "projects"
        Case "session_flag": TagForField = "session_flags"
        Case "result": TagForField = "results"
        Case "transfer": TagForField = "transfers"
        Case "operator_login": TagForField = "operators"
        Case "district": TagForField = "districts"
        Case "line": TagForField = "lines"
        Case Else: TagForField = ""
    End Select
End Function

' Лист с рассогласованиями УТП: какой звонок, какие значения, в чём конфликт
Private Sub WriteConflicts(ByVal confl As Collection)
    Dim ws As Worksheet, i As Long
    Dim out() As Variant, e As Variant
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(SH_CONFLICTS)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = SH_CONFLICTS
    End If
    ws.Cells.Clear
    ws.Range("A1:E1").Value = Array("call_id", "Услуга", "Тематика", "Подтематика", "Причина")
    If confl.Count = 0 Then GoTo Finish
    ReDim out(1 To confl.Count, 1 To 5)
    For i = 1 To confl.Count
        e = confl(i)
        out(i, 1) = e(0)
        out(i, 2) = e(1)
        out(i, 3) = e(2)
        out(i, 4) = e(3)
        out(i, 5) = e(4)
    Next i
    ws.Range("A2").Resize(confl.Count, 5).Value = out
Finish:
    ws.Columns("A:E").AutoFit
End Sub

' ---------------------------------------------------------------------
' ЭТАП 3. ЭКСПОРТ CSV (ровно 2 файла: факты, без справочников)
' ---------------------------------------------------------------------
Public Sub Step3_ExportCsv()
    Dim outDir As String, suffix As String
    
    If IsSheetEmpty(SH_OUT_INCOMING) Or IsSheetEmpty(SH_OUT_ACCEPTED) Then
        MsgBox "Листы «Итог_*» пусты — сначала выполню «2. Конвертацию».", vbInformation
        Step2_Convert
        If IsSheetEmpty(SH_OUT_INCOMING) Or IsSheetEmpty(SH_OUT_ACCEPTED) Then
            MsgBox "Экспортировать нечего — данные отсутствуют.", vbExclamation
            Exit Sub
        End If
    End If
    
    outDir = PickFolder("Выберите папку для CSV-файлов")
    If outDir = "" Then Exit Sub
    suffix = Format(Date, "yyyy-mm-dd")
    
    On Error GoTo Fatal
    Application.Cursor = xlWait
    
    ExportSheetCsv SH_OUT_INCOMING, outDir & "\incoming_" & suffix & ".csv"
    ExportSheetCsv SH_OUT_ACCEPTED, outDir & "\accepted_" & suffix & ".csv"
    
    Application.Cursor = xlDefault
    MsgBox "Готово! 2 файла сохранены в:" & vbCrLf & outDir & vbCrLf & vbCrLf & _
           "incoming_" & suffix & ".csv" & vbCrLf & _
           "accepted_" & suffix & ".csv" & vbCrLf & vbCrLf & _
           "Теперь загрузите их на Hugging Face.", vbInformation
    Exit Sub
Fatal:
    Application.Cursor = xlDefault
    MsgBox "Сбой на этапе экспорта: " & Err.Description, vbCritical
End Sub

' Лист -> CSV (все строки, значения через FmtCell)
Private Sub ExportSheetCsv(ByVal sheetName As String, ByVal outPath As String)
    Dim ws As Worksheet, lr As Long, lc As Long, r As Long, c As Long
    Dim lines As Collection, f() As Variant
    Set ws = ThisWorkbook.Sheets(sheetName)
    lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lc = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Set lines = New Collection
    For r = 1 To lr
        ReDim f(1 To lc)
        For c = 1 To lc
            f(c) = FmtCell(ws.Cells(r, c).Value)
        Next c
        lines.Add CsvLine(f)
    Next r
    WriteUtf8 outPath, lines
End Sub

' ---------------------------------------------------------------------
' УТИЛИТЫ
' ---------------------------------------------------------------------

' Значение ячейки в строку для CSV: даты -> ISO, числа -> точка, остальное как есть
Private Function FmtCell(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) Then
        FmtCell = Format(CDate(v), "yyyy-mm-dd hh:mm:ss")
    ElseIf IsNumeric(v) Then
        FmtCell = Replace(CStr(CDbl(v)), ",", ".")
    Else
        FmtCell = CStr(v)
    End If
End Function

' Чтение листа в двумерный массив (1-я строка — заголовки); Empty если пусто
Private Function ReadSheet(ByVal sheetName As String) As Variant
    Dim ws As Worksheet, lr As Long, lc As Long
    Set ws = ThisWorkbook.Sheets(sheetName)
    lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lc = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lr >= 2 And lc >= 1 Then
        ReadSheet = ws.Range(ws.Cells(1, 1), ws.Cells(lr, lc)).Value
    End If
End Function

' Есть ли на листе данные ниже шапки; отсутствующий лист считается пустым
Private Function IsSheetEmpty(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        IsSheetEmpty = True
    Else
        IsSheetEmpty = (ws.Cells(ws.Rows.Count, 1).End(xlUp).Row < 2)
    End If
End Function

' Запись массива на лист (создаёт лист при отсутствии, полностью очищает)
Private Sub WriteOut(ByVal sheetName As String, ByVal out As Variant)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = sheetName
    End If
    ws.Cells.Clear
    ws.Range(ws.Cells(1, 1), ws.Cells(UBound(out, 1), UBound(out, 2))).Value = out
End Sub

Private Sub ClearSheet(ByVal sheetName As String)
    On Error Resume Next
    ThisWorkbook.Sheets(sheetName).Cells.Clear
    On Error GoTo 0
End Sub

' Текстовое поле: обрезка пробелов, пусто -> ""
Private Function Txt(ByVal data As Variant, ByVal col As Long, ByVal r As Long) As String
    Dim v As Variant
    If col = 0 Then Exit Function
    v = data(r, col)
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim(CStr(v))
End Function

' Числовое поле: пусто/не число -> 0
Private Function NumVal(ByVal data As Variant, ByVal col As Long, ByVal r As Long) As Variant
    Dim v As Variant
    NumVal = 0
    If col = 0 Then Exit Function
    v = data(r, col)
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then NumVal = CDbl(v)
End Function

' Дата-время в ISO 8601; "" если не распознано
Private Function DateIso(ByVal data As Variant, ByVal col As Long, ByVal r As Long) As String
    Dim v As Variant, d As Date
    If col = 0 Then Exit Function
    v = data(r, col)
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) Then
        d = CDate(v)
    Else
        d = ParseRuDateTime(Trim(CStr(v)))
        If d = CDate(0) Then Exit Function
    End If
    DateIso = Format(d, "yyyy-mm-dd hh:mm:ss")
End Function

' Разбирает "dd.mm.yyyy hh:mm:ss"; при неудаче возвращает CDate(0) (30.12.1899 — недостижимая дата)
Private Function ParseRuDateTime(ByVal s As String) As Date
    Dim p() As String, dp() As String, tp() As String
    Dim d As Date, t As Date
    Dim hh As Long, mm As Long, ss As Long
    On Error GoTo Fail
    p = Split(s, " ")
    dp = Split(p(0), ".")
    If UBound(dp) <> 2 Then GoTo Fail
    d = DateSerial(CInt(dp(2)), CInt(dp(1)), CInt(dp(0)))
    If UBound(p) >= 1 And InStr(p(1), ":") > 0 Then
        tp = Split(p(1), ":")
        hh = CInt(tp(0))
        If UBound(tp) >= 1 Then mm = CInt(tp(1))
        If UBound(tp) >= 2 Then ss = CInt(tp(2))
        t = TimeSerial(hh, mm, ss)
    End If
    ParseRuDateTime = d + t
    Exit Function
Fail:
    ParseRuDateTime = CDate(0)
End Function

' Открывает файл отчёта, возвращает содержимое листа «Отчёт»
Private Function LoadReportData(ByVal path As String, ByRef lastRow As Long, ByRef lastCol As Long) As Variant
    Dim wb As Workbook, ws As Worksheet
    Set wb = Workbooks.Open(Filename:=path, ReadOnly:=True, UpdateLinks:=False)
    Set ws = wb.Sheets(SH_REPORT)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow >= 2 And lastCol >= 1 Then
        LoadReportData = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
    End If
    wb.Close SaveChanges:=False
End Function

' Словарь: нормализованный заголовок -> номер колонки
Private Function HeaderMap(ByVal data As Variant) As Object
    Dim d As Object, c As Long, h As String
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    For c = 1 To UBound(data, 2)
        h = LCase(Application.WorksheetFunction.Trim(CStr(data(1, c))))
        If h <> "" And Not d.Exists(h) Then d.Add h, c
    Next c
    Set HeaderMap = d
End Function

' Ищет колонку по списку синонимов заголовка; 0 = не найдена
Private Function FindCol(ByVal map As Object, ByVal aliases As Variant) As Long
    Dim i As Long, h As String
    For i = LBound(aliases) To UBound(aliases)
        h = LCase(Application.WorksheetFunction.Trim(CStr(aliases(i))))
        If map.Exists(h) Then
            FindCol = map(h)
            Exit Function
        End If
    Next i
    FindCol = 0
End Function

' Строка CSV: разделитель ";", поля с разделителем/кавычками/переводами строк в кавычках
Private Function CsvLine(ByVal fields As Variant) As String
    Dim i As Long, s As String, out As String
    out = ""
    For i = LBound(fields) To UBound(fields)
        s = CStr(fields(i))
        If InStr(s, ";") > 0 Or InStr(s, """") > 0 Or InStr(s, vbCr) > 0 Or InStr(s, vbLf) > 0 Then
            s = """" & Replace(s, """", """""") & """"
        End If
        out = out & s & ";"
    Next i
    CsvLine = Left(out, Len(out) - 1)
End Function

' Пишет коллекцию строк в файл в кодировке UTF-8 (с BOM)
Private Sub WriteUtf8(ByVal path As String, ByVal lines As Collection)
    Dim stm As Object, s As String, i As Long
    For i = 1 To lines.Count
        s = s & lines(i) & vbCrLf
    Next i
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText s
    stm.SaveToFile path, 2
    stm.Close
End Sub

Private Function PickFile(ByVal title As String) As String
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = title
        .Filters.Clear
        .Filters.Add "Excel", "*.xlsx; *.xls", 1
        .AllowMultiSelect = False
        If .Show = -1 Then PickFile = .SelectedItems(1)
    End With
End Function

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = title
        If .Show = -1 Then PickFolder = .SelectedItems(1)
    End With
End Function
