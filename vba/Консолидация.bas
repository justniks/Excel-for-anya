Attribute VB_Name = "modКонсолидация"
'==============================================================================
'  КОНСОЛИДАЦИЯ РСБУ НА ОСНОВЕ ОСВ — единый модуль макросов
'
'  Как установить:
'    1. Откройте книгу «Консолидация_РСБУ.xlsm» (сохраните xlsx как «с поддержкой
'       макросов» — .xlsm).
'    2. Alt+F11 -> Insert -> Module. Скопируйте СЮДА весь этот код (вставка через
'       буфер сохраняет кириллицу при любой локали).
'    3. Alt+F8 -> запустите «Консолидация_СобратьВсё».
'
'  Конвейер (всё запускается одной кнопкой):
'    СобратьОСВ        — папка с файлами ОСВ  -> лист «Данные»
'    РазметитьДанные   — счета -> строки отчётности (по «Маппинг») -> «Разметка»
'    АвтоВзаиморасчёты — внутригрупповые расчёты по контрагенту   -> «Элиминации» (ВЗР)
'    РассчитатьНДолю   — чистые активы дочек, гудвилл, НДоля       -> «Элиминации» (ИНВ/НДОЛЯ)
'    Свод и формы пересчитываются формулами (SUMIF).
'
'  Ручные элиминации (РЕАЛ/ПРИБ/ПРОЧ) на листе «Элиминации» не стираются.
'==============================================================================
Option Explicit

' --- Имена листов ---
Private Const SH_PARAM As String = "Параметры"
Private Const SH_MAP   As String = "Маппинг"
Private Const SH_DATA  As String = "Данные"
Private Const SH_RAZ   As String = "Разметка"
Private Const SH_ELIM  As String = "Элиминации"
Private Const SH_NCI   As String = "НеконтрДоля"
Private Const SH_SVOD  As String = "Свод"

' --- Колонки листа «Данные» ---
Private Const D_CO As Long = 1   ' Компания
Private Const D_ACC As Long = 2  ' Счёт
Private Const D_NAME As Long = 3 ' Наименование
Private Const D_CP As Long = 4   ' Контрагент
Private Const D_SKD As Long = 5  ' Сальдо кон. Дт
Private Const D_SKK As Long = 6  ' Сальдо кон. Кт
Private Const D_OD As Long = 7   ' Оборот Дт
Private Const D_OK As Long = 8   ' Оборот Кт

' --- Настройки счетов (через запятую, поддерживаются префиксы: 62 = 62, 62.01 ...) ---
Private Const SETTLEMENT As String = "60,62,66,67,76,75" ' взаиморасчёты для автоэлиминации ВГО
Private Const EQUITY     As String = "80,81,82,83,84,99" ' капитал (чистые активы дочек)
Private Const INVEST_ACC As String = "58"                ' вложения в дочерние общества

' --- Кэш маппинга (заполняется ЗагрузитьМаппинг) ---
Private gAcc() As String, gCode() As String, gBase() As String, gSign() As String
Private gCnt As Long
Private gFormByCode As Object

'==============================================================================
'  ГЛАВНАЯ ПРОЦЕДУРА
'==============================================================================
Public Sub Консолидация_СобратьВсё()
    Dim prevCalc As XlCalculation
    On Error GoTo Handler
    Application.ScreenUpdating = False
    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    ЗагрузитьМаппинг
    СобратьОСВ
    РазметитьДанные
    ОчиститьАвтоЭлиминации
    АвтоВзаиморасчёты
    РассчитатьНДолю
    РасставитьНомера

    Application.Calculation = xlCalculationAutomatic
    Application.CalculateFull
    Application.ScreenUpdating = True

    MsgBox "Консолидация завершена." & vbCrLf & _
           "Контроль баланса (Актив − Пассив) = " & _
           Format(КонтрольБаланса(), "# ##0.00"), vbInformation, "Готово"
    Exit Sub
Handler:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    MsgBox "Ошибка: " & Err.Description, vbCritical, "Консолидация"
End Sub

'==============================================================================
'  1. СБОР ОСВ ИЗ ПАПКИ -> лист «Данные»
'==============================================================================
Public Sub СобратьОСВ()
    Dim pr As Worksheet: Set pr = WS(SH_PARAM)
    Dim dat As Worksheet: Set dat = WS(SH_DATA)

    Dim folder As String: folder = Trim(CStr(pr.Range("B3").Value))
    If Len(folder) = 0 Then Err.Raise vbObjectError, , "Не указана папка с ОСВ (Параметры!B3)."
    If Right$(folder, 1) <> Application.PathSeparator Then folder = folder & Application.PathSeparator

    If LastRow(dat, D_CO) > 1 Then dat.Rows("2:" & LastRow(dat, D_CO)).Delete

    Dim outRow As Long: outRow = 2
    Dim r As Long: r = 7 ' данные компаний начинаются под шапкой (строка 6)
    Do While Len(Trim(CStr(pr.Cells(r, 1).Value))) > 0
        ЧитатьФайлОСВ folder & Trim(CStr(pr.Cells(r, 5).Value)), _
                      Trim(CStr(pr.Cells(r, 1).Value)), dat, outRow
        r = r + 1
    Loop
    dat.Columns.AutoFit
End Sub

Private Sub ЧитатьФайлОСВ(ByVal path As String, ByVal coName As String, _
                          ByVal dat As Worksheet, ByRef outRow As Long)
    If Len(Dir(path)) = 0 Then
        MsgBox "Файл ОСВ не найден:" & vbCrLf & path, vbExclamation
        Exit Sub
    End If
    Dim wb As Workbook
    Set wb = Workbooks.Open(Filename:=path, ReadOnly:=True)
    On Error GoTo CloseWb
    Dim ws As Worksheet: Set ws = wb.Worksheets(1)

    Dim h As Long: h = НайтиШапку(ws)
    Dim cAcc As Long, cName As Long, cCp As Long
    Dim cSkd As Long, cSkk As Long, cOd As Long, cOk As Long
    cAcc = КолонкаПоЗаголовку(ws, h, "счет|счёт")
    cName = КолонкаПоЗаголовку(ws, h, "наимен")
    cCp = КолонкаПоЗаголовку(ws, h, "контрагент")
    cSkd = КолонкаПоЗаголовку(ws, h, "сальдокондт|саль до кон деб|конечноедебет|кондебет")
    cSkk = КолонкаПоЗаголовку(ws, h, "сальдоконкт|сальдо кон кред|конечноекредит|конкредит")
    cOd = КолонкаПоЗаголовку(ws, h, "оборотдт|оборотыдт|обороддебет|оборотдебет")
    cOk = КолонкаПоЗаголовку(ws, h, "обороткт|оборотыкт|оборотыкредит|обороткредит")
    If cAcc = 0 Or cSkd = 0 Or cSkk = 0 Then
        MsgBox "В файле не распознаны колонки (Счёт/Сальдо кон. Дт/Кт):" & vbCrLf & path & _
               vbCrLf & "Используйте Power Query для нормализации выгрузки 1С.", vbExclamation
        GoTo CloseWb
    End If

    Dim last As Long: last = LastRow(ws, cAcc)
    Dim r As Long, acc As String
    For r = h + 1 To last
        acc = Trim(CStr(ws.Cells(r, cAcc).Value))
        If Len(acc) > 0 And LCase$(Left$(acc, 5)) <> "итого" Then
            dat.Cells(outRow, D_CO).Value = coName
            dat.Cells(outRow, D_ACC).Value = acc
            If cName > 0 Then dat.Cells(outRow, D_NAME).Value = ws.Cells(r, cName).Value
            If cCp > 0 Then dat.Cells(outRow, D_CP).Value = ws.Cells(r, cCp).Value
            dat.Cells(outRow, D_SKD).Value = ЧистоеЧисло(ws.Cells(r, cSkd).Value)
            dat.Cells(outRow, D_SKK).Value = ЧистоеЧисло(ws.Cells(r, cSkk).Value)
            If cOd > 0 Then dat.Cells(outRow, D_OD).Value = ЧистоеЧисло(ws.Cells(r, cOd).Value)
            If cOk > 0 Then dat.Cells(outRow, D_OK).Value = ЧистоеЧисло(ws.Cells(r, cOk).Value)
            outRow = outRow + 1
        End If
    Next r
CloseWb:
    wb.Close SaveChanges:=False
End Sub

'==============================================================================
'  2. РАЗМЕТКА: счета -> строки отчётности -> лист «Разметка»
'==============================================================================
Public Sub РазметитьДанные()
    Dim dat As Worksheet: Set dat = WS(SH_DATA)
    Dim raz As Worksheet: Set raz = WS(SH_RAZ)
    If gCnt = 0 Then ЗагрузитьМаппинг
    If LastRow(raz, 1) > 1 Then raz.Rows("2:" & LastRow(raz, 1)).Delete

    Dim dLast As Long: dLast = LastRow(dat, D_CO)
    Dim outRow As Long: outRow = 2
    Dim r As Long, acc As String
    Dim codes() As String, vals() As Double, n As Long, k As Long
    For r = 2 To dLast
        acc = Trim(CStr(dat.Cells(r, D_ACC).Value))
        If Len(acc) > 0 Then
            n = РазложитьСчёт(acc, _
                    ЧистоеЧисло(dat.Cells(r, D_SKD).Value), ЧистоеЧисло(dat.Cells(r, D_SKK).Value), _
                    ЧистоеЧисло(dat.Cells(r, D_OD).Value), ЧистоеЧисло(dat.Cells(r, D_OK).Value), _
                    codes, vals)
            For k = 1 To n
                raz.Cells(outRow, 1).Value = dat.Cells(r, D_CO).Value
                raz.Cells(outRow, 2).Value = codes(k)
                raz.Cells(outRow, 3).Value = vals(k)
                outRow = outRow + 1
            Next k
        End If
    Next r
End Sub

'==============================================================================
'  3. АВТОЭЛИМИНАЦИЯ ВНУТРИГРУППОВЫХ ВЗАИМОРАСЧЁТОВ -> «Элиминации» (тип ВЗР)
'==============================================================================
Public Sub АвтоВзаиморасчёты()
    Dim dat As Worksheet: Set dat = WS(SH_DATA)
    Dim el As Worksheet: Set el = WS(SH_ELIM)
    Dim grp As Object: Set grp = ГруппаКомпаний()
    If gCnt = 0 Then ЗагрузитьМаппинг

    Dim outRow As Long: outRow = НачалоВставки(el)
    Dim dLast As Long: dLast = LastRow(dat, D_CO)
    Dim r As Long, acc As String, cp As String, co As String
    Dim codes() As String, vals() As Double, n As Long, k As Long
    For r = 2 To dLast
        acc = Trim(CStr(dat.Cells(r, D_ACC).Value))
        cp = Trim(CStr(dat.Cells(r, D_CP).Value))
        co = Trim(CStr(dat.Cells(r, D_CO).Value))
        If ВходитПрефикс(acc, SETTLEMENT) And grp.Exists(cp) And StrComp(cp, co, vbTextCompare) <> 0 Then
            n = РазложитьСчёт(acc, _
                    ЧистоеЧисло(dat.Cells(r, D_SKD).Value), ЧистоеЧисло(dat.Cells(r, D_SKK).Value), _
                    ЧистоеЧисло(dat.Cells(r, D_OD).Value), ЧистоеЧисло(dat.Cells(r, D_OK).Value), _
                    codes, vals)
            For k = 1 To n
                ЗаписатьЭлиминацию el, outRow, "ВЗР", _
                    "Внутригр. расчёты " & co & " <-> " & cp & ", сч. " & acc, _
                    codes(k), ФормаПоКоду(codes(k)), -vals(k), co, cp
                outRow = outRow + 1
            Next k
        End If
    Next r
End Sub

'==============================================================================
'  4. НЕКОНТРОЛИРУЮЩАЯ ДОЛЯ + ЭЛИМИНАЦИЯ ИНВЕСТИЦИЙ ПРОТИВ КАПИТАЛА + ГУДВИЛЛ
'==============================================================================
Public Sub РассчитатьНДолю()
    Dim dat As Worksheet: Set dat = WS(SH_DATA)
    Dim el As Worksheet: Set el = WS(SH_ELIM)
    Dim nci As Worksheet: Set nci = WS(SH_NCI)
    If gCnt = 0 Then ЗагрузитьМаппинг
    If LastRow(nci, 1) > 1 Then nci.Rows("2:" & LastRow(nci, 1)).Delete

    Dim grp As Object: Set grp = ГруппаКомпаний()
    Dim parent As String: parent = ИмяМатеринской()
    Dim outEl As Long: outEl = НачалоВставки(el)
    Dim outNci As Long: outNci = 2

    Dim key As Variant, cname As String
    Dim share As Double, na As Double, invest As Double
    Dim nciPct As Double, nciAmt As Double, gw As Double, profit As Double, nciProfit As Double
    For Each key In grp.Keys
        cname = CStr(key)
        If StrComp(cname, parent, vbTextCompare) <> 0 Then
            share = grp(cname)
            na = ЧистыеАктивы(dat, cname)
            invest = ВложенияВДочку(dat, parent, cname)
            nciPct = 100 - share
            nciAmt = na * nciPct / 100#
            gw = invest - na * share / 100#
            profit = ПрибыльДочки(cname)
            nciProfit = profit * nciPct / 100#

            nci.Cells(outNci, 1).Value = cname
            nci.Cells(outNci, 2).Value = share
            nci.Cells(outNci, 3).Value = nciPct
            nci.Cells(outNci, 4).Value = na
            nci.Cells(outNci, 5).Value = nciAmt
            nci.Cells(outNci, 6).Value = profit
            nci.Cells(outNci, 7).Value = nciProfit
            outNci = outNci + 1

            ЗаписатьЭлиминацию el, outEl, "ИНВ", "Элиминация вложений в " & cname, _
                               "1170", "ББ", -invest, parent, cname: outEl = outEl + 1
            If gw <> 0 Then
                ЗаписатьЭлиминацию el, outEl, "ИНВ", "Гудвилл по " & cname, _
                                   "1120", "ББ", gw, parent, cname: outEl = outEl + 1
            End If
            ЗаписатьЭлиминацию el, outEl, "ИНВ", "Списание капитала " & cname, _
                               "1390", "ББ", -na, cname, "": outEl = outEl + 1
            If nciAmt <> 0 Then
                ЗаписатьЭлиминацию el, outEl, "НДОЛЯ", "Неконтролирующая доля в " & cname, _
                                   "1395", "ББ", nciAmt, cname, "": outEl = outEl + 1
            End If
            If nciProfit <> 0 Then
                ЗаписатьЭлиминацию el, outEl, "НДОЛЯ", "НДоля в прибыли " & cname, _
                                   "2460", "ОФР", nciProfit, cname, "": outEl = outEl + 1
            End If
        End If
    Next key
End Sub

'==============================================================================
'  ВСПОМОГАТЕЛЬНЫЕ ПРОЦЕДУРЫ И ФУНКЦИИ
'==============================================================================
Private Sub ЗагрузитьМаппинг()
    Dim mp As Worksheet: Set mp = WS(SH_MAP)
    Dim last As Long: last = LastRow(mp, 1)
    gCnt = last - 1
    If gCnt < 1 Then Err.Raise vbObjectError, , "Лист «Маппинг» пуст."
    ReDim gAcc(1 To gCnt): ReDim gCode(1 To gCnt)
    ReDim gBase(1 To gCnt): ReDim gSign(1 To gCnt)
    Set gFormByCode = NewDict()
    Dim i As Long
    For i = 1 To gCnt
        gAcc(i) = Trim(CStr(mp.Cells(i + 1, 1).Value))
        gCode(i) = Trim(CStr(mp.Cells(i + 1, 2).Value))
        gBase(i) = Trim(CStr(mp.Cells(i + 1, 5).Value))
        gSign(i) = Trim(CStr(mp.Cells(i + 1, 6).Value))
        gFormByCode(gCode(i)) = Trim(CStr(mp.Cells(i + 1, 4).Value))
    Next i
End Sub

' Раскладывает счёт по строкам отчётности. Возвращает количество совпадений.
Private Function РазложитьСчёт(ByVal acc As String, ByVal skd As Double, ByVal skk As Double, _
                              ByVal od As Double, ByVal ok As Double, _
                              ByRef codes() As String, ByRef vals() As Double) As Long
    ReDim codes(1 To gCnt): ReDim vals(1 To gCnt)
    Dim i As Long, n As Long, v As Double
    For i = 1 To gCnt
        If СчётСовпадает(acc, gAcc(i)) Then
            v = БазаЗначение(skd, skk, od, ok, gBase(i)) * Знак(gSign(i))
            If v <> 0 Then
                n = n + 1
                codes(n) = gCode(i)
                vals(n) = v
            End If
        End If
    Next i
    РазложитьСчёт = n
End Function

Private Function ЧистыеАктивы(ByVal dat As Worksheet, ByVal cname As String) As Double
    Dim r As Long, last As Long: last = LastRow(dat, D_CO)
    Dim s As Double
    For r = 2 To last
        If StrComp(Trim(CStr(dat.Cells(r, D_CO).Value)), cname, vbTextCompare) = 0 Then
            If ВходитПрефикс(Trim(CStr(dat.Cells(r, D_ACC).Value)), EQUITY) Then
                s = s + ЧистоеЧисло(dat.Cells(r, D_SKK).Value) - ЧистоеЧисло(dat.Cells(r, D_SKD).Value)
            End If
        End If
    Next r
    ЧистыеАктивы = s
End Function

Private Function ВложенияВДочку(ByVal dat As Worksheet, ByVal parent As String, _
                                ByVal sub_ As String) As Double
    Dim r As Long, last As Long: last = LastRow(dat, D_CO)
    Dim s As Double
    For r = 2 To last
        If StrComp(Trim(CStr(dat.Cells(r, D_CO).Value)), parent, vbTextCompare) = 0 Then
            If СчётСовпадает(Trim(CStr(dat.Cells(r, D_ACC).Value)), INVEST_ACC) Then
                If StrComp(Trim(CStr(dat.Cells(r, D_CP).Value)), sub_, vbTextCompare) = 0 Then
                    s = s + ЧистоеЧисло(dat.Cells(r, D_SKD).Value)
                End If
            End If
        End If
    Next r
    ВложенияВДочку = s
End Function

Private Function ПрибыльДочки(ByVal cname As String) As Double
    Dim raz As Worksheet: Set raz = WS(SH_RAZ)
    Dim r As Long, last As Long: last = LastRow(raz, 1)
    Dim s As Double, code As String
    For r = 2 To last
        If StrComp(Trim(CStr(raz.Cells(r, 1).Value)), cname, vbTextCompare) = 0 Then
            code = Trim(CStr(raz.Cells(r, 2).Value))
            If ФормаПоКоду(code) = "ОФР" Then s = s + ЧистоеЧисло(raz.Cells(r, 3).Value)
        End If
    Next r
    ПрибыльДочки = s
End Function

Private Sub ОчиститьАвтоЭлиминации()
    Dim el As Worksheet: Set el = WS(SH_ELIM)
    Dim r As Long, t As String
    For r = НачалоВставки(el) - 1 To 2 Step -1
        t = Trim(CStr(el.Cells(r, 2).Value))
        If t = "ВЗР" Or t = "ИНВ" Or t = "НДОЛЯ" Then el.Rows(r).Delete
    Next r
End Sub

Private Sub РасставитьНомера()
    Dim el As Worksheet: Set el = WS(SH_ELIM)
    Dim r As Long, last As Long: last = НачалоВставки(el) - 1
    For r = 2 To last
        el.Cells(r, 1).Value = r - 1
    Next r
End Sub

Private Sub ЗаписатьЭлиминацию(ByVal el As Worksheet, ByVal r As Long, ByVal typ As String, _
                              ByVal descr As String, ByVal code As String, ByVal form As String, _
                              ByVal amount As Double, ByVal co As String, ByVal cp As String)
    el.Cells(r, 1).Value = r - 1
    el.Cells(r, 2).Value = typ
    el.Cells(r, 3).Value = descr
    el.Cells(r, 4).Value = code
    el.Cells(r, 5).Value = form
    el.Cells(r, 6).Value = amount
    el.Cells(r, 7).Value = co
    el.Cells(r, 8).Value = cp
End Sub

Private Function КонтрольБаланса() As Double
    Dim sv As Worksheet: Set sv = WS(SH_SVOD)
    Dim r As Long, last As Long: last = LastRow(sv, 1)
    Dim a As Double, p As Double, sect As String, g As Double
    For r = 2 To last
        If Trim(CStr(sv.Cells(r, 3).Value)) = "ББ" Then
            sect = Trim(CStr(sv.Cells(r, 4).Value))
            g = ЧистоеЧисло(sv.Cells(r, 7).Value)
            If sect Like "I.*" Or sect Like "II.*" Then
                a = a + g
            ElseIf sect Like "III.*" Or sect Like "IV.*" Or sect Like "V.*" Then
                p = p + g
            End If
        End If
    Next r
    КонтрольБаланса = a - p
End Function

'--- Параметры группы ---
Private Function ГруппаКомпаний() As Object
    Dim pr As Worksheet: Set pr = WS(SH_PARAM)
    Dim d As Object: Set d = NewDict()
    Dim r As Long: r = 7
    Do While Len(Trim(CStr(pr.Cells(r, 1).Value))) > 0
        d(Trim(CStr(pr.Cells(r, 1).Value))) = ЧистоеЧисло(pr.Cells(r, 4).Value)
        r = r + 1
    Loop
    Set ГруппаКомпаний = d
End Function

Private Function ИмяМатеринской() As String
    Dim pr As Worksheet: Set pr = WS(SH_PARAM)
    Dim r As Long: r = 7
    Do While Len(Trim(CStr(pr.Cells(r, 1).Value))) > 0
        If LCase$(Trim(CStr(pr.Cells(r, 3).Value))) = "да" Then
            ИмяМатеринской = Trim(CStr(pr.Cells(r, 1).Value)): Exit Function
        End If
        r = r + 1
    Loop
    ' если флаг не распознан — материнской считаем первую компанию
    ИмяМатеринской = Trim(CStr(pr.Cells(7, 1).Value))
End Function

Private Function ФормаПоКоду(ByVal code As String) As String
    If gFormByCode Is Nothing Then ЗагрузитьМаппинг
    If gFormByCode.Exists(code) Then ФормаПоКоду = gFormByCode(code)
End Function

'--- Низкоуровневые утилиты ---
Private Function WS(ByVal nm As String) As Worksheet
    On Error Resume Next
    Set WS = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If WS Is Nothing Then Err.Raise vbObjectError, , "Не найден лист: " & nm
End Function

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = vbTextCompare
End Function

Private Function LastRow(ByVal ws As Worksheet, ByVal col As Long) As Long
    LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Private Function НачалоВставки(ByVal ws As Worksheet) As Long
    Dim c As Long, lr As Long, m As Long
    For c = 1 To 8
        lr = LastRow(ws, c)
        If lr > m Then m = lr
    Next c
    If m < 1 Then m = 1
    НачалоВставки = m + 1
End Function

Private Function СчётСовпадает(ByVal acc As String, ByVal rule As String) As Boolean
    acc = Trim(acc): rule = Trim(rule)
    СчётСовпадает = (acc = rule) Or (acc Like rule & ".*")
End Function

Private Function ВходитПрефикс(ByVal acc As String, ByVal csvList As String) As Boolean
    Dim p() As String, i As Long
    p = Split(csvList, ",")
    For i = LBound(p) To UBound(p)
        If СчётСовпадает(acc, Trim(p(i))) Then ВходитПрефикс = True: Exit Function
    Next i
End Function

' База: СК=сальдо(Дт-Кт), ДС=сальдо деб., КС=сальдо кред., ОД=оборот деб., ОК=оборот кред., ОБ=оборот(Дт-Кт)
Private Function БазаЗначение(ByVal skd As Double, ByVal skk As Double, _
                             ByVal od As Double, ByVal ok As Double, ByVal base As String) As Double
    Select Case Trim(base)
        Case "СК": БазаЗначение = skd - skk
        Case "ДС": БазаЗначение = skd
        Case "КС": БазаЗначение = skk
        Case "ОД": БазаЗначение = od
        Case "ОК": БазаЗначение = ok
        Case "ОБ": БазаЗначение = od - ok
        Case Else: БазаЗначение = skd - skk
    End Select
End Function

Private Function Знак(ByVal s As String) As Double
    If Trim(s) = "-" Then Знак = -1 Else Знак = 1
End Function

Private Function ЧистоеЧисло(ByVal v As Variant) As Double
    If IsNumeric(v) Then ЧистоеЧисло = CDbl(v): Exit Function
    Dim s As String: s = Trim(CStr(v))
    s = Replace(s, Chr$(160), "")  ' неразрывный пробел
    s = Replace(s, " ", "")
    s = Replace(s, ",", ".")
    ЧистоеЧисло = Val(s)           ' Val не зависит от региональных настроек
End Function

' Поиск строки-шапки в файле ОСВ (первая строка, где в столбце A текст начинается на «Сч»)
Private Function НайтиШапку(ByVal ws As Worksheet) As Long
    Dim r As Long, s As String
    For r = 1 To 50
        s = Trim(CStr(ws.Cells(r, 1).Value))
        If LCase$(Left$(s, 2)) = "сч" Then НайтиШапку = r: Exit Function
    Next r
    НайтиШапку = 1
End Function

' Поиск номера колонки по списку кандидатов (через |). Сравнение без регистра,
' пробелов, точек и с заменой ё->е.
Private Function КолонкаПоЗаголовку(ByVal ws As Worksheet, ByVal hRow As Long, _
                                   ByVal candidates As String) As Long
    Dim lastCol As Long: lastCol = ws.Cells(hRow, ws.Columns.Count).End(xlToLeft).Column
    Dim p() As String: p = Split(candidates, "|")
    Dim c As Long, i As Long, h As String, cand As String
    For c = 1 To lastCol
        h = Норм(CStr(ws.Cells(hRow, c).Value))
        For i = LBound(p) To UBound(p)
            cand = Норм(p(i))
            If Len(cand) > 0 And InStr(h, cand) > 0 Then КолонкаПоЗаголовку = c: Exit Function
        Next i
    Next c
End Function

Private Function Норм(ByVal s As String) As String
    s = LCase$(Trim(s))
    s = Replace(s, "ё", "е")
    s = Replace(s, " ", "")
    s = Replace(s, ".", "")
    s = Replace(s, ",", "")
    Норм = s
End Function
