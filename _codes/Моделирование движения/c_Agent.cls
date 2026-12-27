VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_Agent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit


Public matrix As c_Matrix
Public position As c_Point
Public id As String
Public shp As Visio.Shape
Public speed As Single             ' Скорость перемещения м/мин
Public power As Double             ' Скорость обследования помещений
Public path As Collection          ' Коллекция точек маршрута (c_Point, c_Point, ...)
Public target As c_WorkPlace
Public cellSize As Double          ' Размер ячейки матрицы в мм (используется, если seed не передан явно)


Public Function Activate(ByRef a_matrix As c_Matrix, ByRef a_shp As Visio.Shape, _
                         ByRef pnt As c_Point, _
                         ByVal a_id As String, ByVal a_speed As Single, ByVal a_power As Double) As c_Agent
    Set matrix = a_matrix
    Set shp = a_shp
    Set position = pnt
    Set path = New Collection
    id = a_id
    speed = a_speed
    power = a_power
    
Set Activate = Me
End Function

Public Function SetWorkPlace(ByRef a_target As c_WorkPlace) As c_Agent
    Set target = a_target
    
Set SetWorkPlace = Me
End Function


Public Function FindPath(ByRef pnt As c_Point, ByVal seed As Double) As c_Agent
' Находит кратчайший маршрут между Me.position и точкой pnt по сетке матрицы.
' Позиция агента и цель сопоставляются ячейкам матрицы через c_Matrix.GetCellXY,
' после чего между ячейками ищется маршрут алгоритмом A* (функция FindPathInCells).
' pnt - точка, в которую нужно прийти (в миллиметрах)
' seed - размер ячейки матрицы (в миллиметрах)
Dim startCell As Variant            ' Номера ячейки агента: 0 - X, 1 - Y
Dim targetCell As Variant           ' Номера ячейки цели: 0 - X, 1 - Y
Dim startX As Long                  ' Номер ячейки агента по X
Dim startY As Long                  ' Номер ячейки агента по Y
Dim targetX As Long                 ' Номер ячейки цели по X
Dim targetY As Long                 ' Номер ячейки цели по Y
Dim freeX As Long                   ' Ближайшая проходимая ячейка по X
Dim freeY As Long                   ' Ближайшая проходимая ячейка по Y
Dim cellPath As Collection          ' Маршрут по ячейкам (строки вида "x:y")
Dim path_tmp As Collection          ' Маршрут по точкам (коллекция c_Point)

    '--- 1. Проверяем исходные данные: должны быть заданы и матрица, и точка
    If pnt Is Nothing Or matrix Is Nothing Then
        Set FindPath = Me
        Exit Function
    End If

    '--- 2. Получаем координаты ячеек агента и цели
    startCell = matrix.GetCellXY(Me.position, seed)
    targetCell = matrix.GetCellXY(pnt, seed)

    '--- 3. Если хотя бы одна точка вне матрицы - маршрут не строим
    If startCell(0) = -1 Or targetCell(0) = -1 Then
        Set Me.path = New Collection
        Set FindPath = Me
        Exit Function
    End If

    '--- 4. Запоминаем номера ячеек в обычные переменные
    startX = startCell(0)
    startY = startCell(1)
    targetX = targetCell(0)
    targetY = targetCell(1)

    '--- 5. Если цель оказалась в стене (или в огне) - ищем ближайшую проходимую ячейку рядом
    If IsCellPassable(targetX, targetY) = False Then
        If FindNearestPassableCell(targetX, targetY, freeX, freeY) = False Then
            Set Me.path = New Collection
            Set FindPath = Me
            Exit Function
        End If
        targetX = freeX
        targetY = freeY
    End If

    '--- 6. Если агент и цель попали в одну ячейку - идем прямо в точку цели
    If startX = targetX And startY = targetY Then
        Set path_tmp = New Collection
        path_tmp.Add pnt
        Set Me.path = path_tmp
        Set FindPath = Me
        Exit Function
    End If

    '--- 7. Поиск маршрута по ячейкам (алгоритм изолирован в отдельной функции)
    Set cellPath = FindPathInCells(startX, startY, targetX, targetY)
    If cellPath Is Nothing Then
        ' Маршрут не найден - агент остается без маршрута
        Set Me.path = New Collection
        Set FindPath = Me
        Exit Function
    End If

    '--- 8. Переводим ячейки в точки (миллиметры) и убираем лишние изломы
    Set path_tmp = CellsToPoints(cellPath, seed)
    Set path_tmp = SmoothPath(path_tmp, seed)

    '--- 9. Последняя точка - сама цель, а не центр её ячейки
    path_tmp.Add pnt

    '--- 10. Запоминаем маршрут и возвращаем ссылку на себя
    Set Me.path = path_tmp
Set FindPath = Me
End Function


Public Function FindNearestWorkPlace(ByRef work_places_col As Collection, Optional ByVal seed As Double = 0) As c_Agent
' Находит ближайшее к Агенту рабочее место из переданной коллекции
' и устанавливает маршрут к нему (Me.target и Me.path).
' Поиск выполняется волновым алгоритмом (алгоритм Ли): от ячейки агента
' по 8-связной сетке матрицы шаг за шагом расширяются "волны", и как только
' волна дошла до ячейки с рабочим местом - поиск сразу прекращается.
' Поэтому ближайшим считается место с минимальным числом шагов по сетке,
' а не место, ближайшее по прямой линии.
' work_places_col - коллекция рабочих мест (c_WorkPlace)
' seed - размер ячейки матрицы (в миллиметрах); если не передан, берётся из Me.cellSize
Dim startCell As Variant            ' Номера ячейки, в которой стоит агент: 0 - X, 1 - Y
Dim startX As Long                  ' Номер ячейки агента по X
Dim startY As Long                  ' Номер ячейки агента по Y
Dim freeX As Long                   ' Ближайшая проходимая ячейка по X
Dim freeY As Long                   ' Ближайшая проходимая ячейка по Y
Dim cellPath As Collection          ' Маршрут по ячейкам до ближайшего места
Dim bestWorkPlace As c_WorkPlace    ' Самое близкое рабочее место
Dim path_tmp As Collection          ' Маршрут по точкам для ближайшего места

    '--- 1. Уточняем размер ячейки: параметр или сохранённое в агенте свойство
    If seed <= 0 Then seed = Me.cellSize
    If seed <= 0 Then
        Debug.Print "[" & id & "] FindNearestWorkPlace: не задан размер ячейки (seed)"
        Set FindNearestWorkPlace = Me
        Exit Function
    End If

    '--- 2. Проверяем исходные данные: должна быть матрица, позиция и список мест
    If matrix Is Nothing Or work_places_col Is Nothing Then
        Set FindNearestWorkPlace = Me
        Exit Function
    End If
    If work_places_col.count = 0 Or Me.position Is Nothing Then
        Set FindNearestWorkPlace = Me
        Exit Function
    End If

    '--- 3. Определяем ячейку, в которой стоит агент
    startCell = matrix.GetCellXY(Me.position, seed)
    If startCell(0) = -1 Then
        Set FindNearestWorkPlace = Me
        Exit Function
    End If
    startX = startCell(0)
    startY = startCell(1)

    '--- 4. Если агент оказался в стене (или в огне) - стартуем с ближайшей проходимой ячейки
    If IsCellPassable(startX, startY) = False Then
        If FindNearestPassableCell(startX, startY, freeX, freeY) = False Then
            Set FindNearestWorkPlace = Me
            Exit Function
        End If
        startX = freeX
        startY = freeY
    End If

    '--- 5. Волновой поиск ближайшего рабочего места:
    '--- возвращается маршрут по ячейкам и само найденное место
    Set cellPath = FindNearestWorkPlaceByWave(startX, startY, work_places_col, seed, bestWorkPlace)
    If cellPath Is Nothing Or bestWorkPlace Is Nothing Then
        '--- Ни одно место не достижимо - агент остаётся без цели
        Set FindNearestWorkPlace = Me
        Exit Function
    End If

    '--- 6. Формируем маршрут по точкам (миллиметры)
    If cellPath.count = 1 Then
        '--- Рабочее место в той же ячейке, что и агент - идём прямо в его точку
        Set path_tmp = New Collection
        path_tmp.Add bestWorkPlace.position
    Else
        '--- Переводим маршрут в точки и сглаживаем изломы "лесенки"
        Set path_tmp = CellsToPoints(cellPath, seed)
        Set path_tmp = SmoothPath(path_tmp, seed)
        '--- Последняя точка - сама точка рабочего места, а не центр её ячейки
        path_tmp.Add bestWorkPlace.position
    End If

    '--- 7. Устанавливаем свойства агента: цель и маршрут к ней
    Set Me.target = bestWorkPlace
    Set Me.path = path_tmp

Set FindNearestWorkPlace = Me
End Function


Private Function FindNearestWorkPlaceByWave(ByVal startX As Long, ByVal startY As Long, _
                                            ByRef work_places_col As Collection, ByVal seed As Double, _
                                            ByRef outWorkPlace As c_WorkPlace) As Collection
' Волновой алгоритм (алгоритм Ли) поиска ближайшего рабочего места.
' Ячейка агента образует нулевую волну; затем волна шаг за шагом
' распространяется на проходимые соседние ячейки (8 связей). Как только
' обрабатываемая ячейка содержит рабочее место - поиск немедленно
' прекращается, поэтому найденное место - ближайшее по числу шагов по сетке.
' Возвращает маршрут по ячейкам (строки вида "x:y") от старта до найденного
' места либо Nothing, если ни одно место не достижимо.
' outWorkPlace - найденное (ближайшее) рабочее место
Dim w As Long                       ' Количество ячеек матрицы по горизонтали
Dim h As Long                       ' Количество ячеек матрицы по вертикали
Dim wpIndex() As Long               ' Номер рабочего места в ячейке (-1 - места нет)
Dim wpList() As c_WorkPlace         ' Список рабочих мест, участвующих в поиске
Dim wpCount As Long                 ' Сколько рабочих мест участвует в поиске
Dim queue() As Long                 ' Очередь волны (плоские индексы ячеек)
Dim qHead As Long                   ' Указатель чтения из очереди
Dim qTail As Long                   ' Указатель записи в очередь
Dim dist() As Long                  ' Номер волны для ячейки (-1 - волна не дошла)
Dim parent() As Long                ' Плоский индекс родительской ячейки
Dim curIdx As Long                  ' Плоский индекс текущей ячейки волны
Dim cX As Long                      ' Координата текущей ячейки по X
Dim cY As Long                      ' Координата текущей ячейки по Y
Dim nX As Long                      ' Координата соседа по X
Dim nY As Long                      ' Координата соседа по Y
Dim dX As Long                      ' Смещение по X при переборе соседей
Dim dY As Long                      ' Смещение по Y при переборе соседей
Dim item As Variant                 ' Элемент перебираемой коллекции
Dim wp As c_WorkPlace               ' Очередное перебираемое рабочее место
Dim wpCell As Variant               ' Номера ячейки рабочего места
Dim wpX As Long                     ' Номер ячейки рабочего места по X
Dim wpY As Long                     ' Номер ячейки рабочего места по Y
Dim freeX As Long                   ' Ближайшая проходимая ячейка по X
Dim freeY As Long                   ' Ближайшая проходимая ячейка по Y
Dim foundIdx As Long                ' Номер найденного места в списке wpList
Dim foundCell As Long               ' Плоский индекс ячейки найденного места
Dim i As Long                       ' Счетчик цикла по X
Dim j As Long                       ' Счетчик цикла по Y
Dim idx As Long                     ' Рабочий индекс при восстановлении маршрута
Dim chain() As String               ' Маршрут в обратном порядке (от места к старту)
Dim n As Long                       ' Длина найденного маршрута
Dim result As Collection            ' Результат - маршрут от старта до места

    '--- 1. Размеры матрицы (индексы ячеек от 0 до DimensionX / DimensionY)
    w = matrix.DimensionX + 1
    h = matrix.DimensionY + 1

    '--- 2. Инициализация служебных таблиц
    ReDim wpIndex(0 To w - 1, 0 To h - 1)
    ReDim dist(0 To w - 1, 0 To h - 1)
    ReDim parent(0 To w - 1, 0 To h - 1)
    ReDim wpList(0 To work_places_col.count)    ' Список мест - с запасом по размеру коллекции
    For i = 0 To w - 1
        For j = 0 To h - 1
            wpIndex(i, j) = -1      ' В ячейке нет рабочего места
            dist(i, j) = -1         ' Волна до ячейки ещё не дошла
            parent(i, j) = -1       ' Родительской ячейки пока нет
        Next j
    Next i

    '--- 3. Раскладываем рабочие места по ячейкам матрицы
    wpCount = 0
    For Each item In work_places_col
        Set wp = Nothing
        '--- Работаем только с рабочими местами, остальные элементы коллекции пропускаем
        If TypeName(item) = "c_WorkPlace" Then Set wp = item

        If Not wp Is Nothing Then
            '--- Пропускаем места, с которых уже снята вся работа (work_value = 0),
            '--- и места, у которых не заданы координаты
            If wp.work_value > 0 And Not wp.position Is Nothing Then

                '--- Переводим точку рабочего места в ячейку матрицы
                wpCell = matrix.GetCellXY(wp.position, seed)
                If wpCell(0) <> -1 Then
                    wpX = wpCell(0)
                    wpY = wpCell(1)

                    '--- Точка попала в стену или огонь - берём ближайшую проходимую ячейку
                    If IsCellPassable(wpX, wpY) = False Then
                        If FindNearestPassableCell(wpX, wpY, freeX, freeY) Then
                            wpX = freeX
                            wpY = freeY
                        Else
                            wpX = -1        ' Проходимой ячейки рядом нет - место недостижимо
                        End If
                    End If

                    '--- Регистрируем место в ячейке (первое место в ячейке считается главным)
                    If wpX <> -1 Then
                        If wpIndex(wpX, wpY) = -1 Then
                            Set wpList(wpCount) = wp
                            wpIndex(wpX, wpY) = wpCount
                            wpCount = wpCount + 1
                        End If
                    End If
                End If
            End If
        End If
    Next item

    '--- 4. Ни одного рабочего места в матрице - поиск не имеет смысла
    If wpCount = 0 Then
        Set FindNearestWorkPlaceByWave = Nothing
        Exit Function
    End If

    '--- 5. Стартовая ячейка образует нулевую волну и помещается в очередь
    ReDim queue(0 To w * h - 1)
    qHead = 0
    qTail = 1
    queue(0) = startY * w + startX
    dist(startX, startY) = 0
    parent(startX, startY) = -1
    foundIdx = -1

    '--- 6. Основной цикл волнового алгоритма: пока очередь не опустеет
    Do While qHead < qTail

        ' 6.1. Берём из очереди очередную ячейку текущей волны
        curIdx = queue(qHead)
        qHead = qHead + 1
        cX = curIdx Mod w
        cY = curIdx \ w

        ' 6.2. В ячейке есть рабочее место - волна дошла до ближайшего, выходим сразу
        If wpIndex(cX, cY) >= 0 Then
            foundIdx = wpIndex(cX, cY)
            foundCell = curIdx
            Exit Do
        End If

        ' 6.3. Перебор 8 соседей и порождение следующей волны
        For dY = -1 To 1
            For dX = -1 To 1

                ' Текущую ячейку (смещение 0,0) пропускаем
                If dX <> 0 Or dY <> 0 Then
                    nX = cX + dX
                    nY = cY + dY

                    ' Сосед должен быть проходимым и ещё не захваченным волной
                    If IsCellPassable(nX, nY) Then
                        If dist(nX, nY) < 0 Then

                            ' Диагональный шаг запрещен, если он срезает угол стены
                            If (dX = 0 Or dY = 0) Or _
                               (IsCellPassable(cX + dX, cY) And IsCellPassable(cX, cY + dY)) Then

                                ' Номер волны соседа - на единицу больше текущего
                                dist(nX, nY) = dist(cX, cY) + 1
                                parent(nX, nY) = curIdx
                                queue(qTail) = nY * w + nX
                                qTail = qTail + 1
                            End If
                        End If
                    End If
                End If
            Next dX
        Next dY
    Loop

    '--- 7. Волна не дошла ни до одного рабочего места - выходим
    If foundIdx < 0 Then
        Set FindNearestWorkPlaceByWave = Nothing
        Exit Function
    End If

    '--- 8. Запоминаем найденное (ближайшее) рабочее место
    Set outWorkPlace = wpList(foundIdx)

    '--- 9. Восстановление маршрута по ссылкам parent (от места к старту)
    n = 0
    idx = foundCell
    Do
        ReDim Preserve chain(0 To n)
        chain(n) = CStr(idx Mod w) & ":" & CStr(idx \ w)
        n = n + 1
        idx = parent(idx Mod w, idx \ w)
    Loop While idx >= 0

    '--- 10. Разворачиваем цепочку в прямом порядке (от старта к месту)
    Set result = New Collection
    For i = n - 1 To 0 Step -1
        result.Add chain(i)
    Next i

    '--- 11. Возвращаем маршрут по ячейкам
    Set FindNearestWorkPlaceByWave = result
End Function


'==================== Поиск маршрута по сетке матрицы ================================

Private Function FindPathInCells(ByVal startX As Long, ByVal startY As Long, _
                                 ByVal targetX As Long, ByVal targetY As Long) As Collection
' Поиск кратчайшего маршрута по 8-связной сетке методом A*.
' Возвращает коллекцию строк вида "x:y" от стартовой ячейки до целевой,
' либо Nothing, если маршрут не найден.
' Интерфейс функции выбран так, чтобы алгоритм можно было заменить на другой
' (Дейкстра, волновой алгоритм и т.д.) без изменения вызывающего кода
Dim w As Long                       ' Количество ячеек по горизонтали
Dim h As Long                       ' Количество ячеек по вертикали
Dim gScore() As Double              ' Стоимость пути от старта до ячейки
Dim fScore() As Double              ' Оценка полной стоимости пути через ячейку
Dim parent() As Long                ' Плоский индекс родительской ячейки
Dim visitState() As Byte            ' Состояние ячейки: 0 - не рассматривалась, 1 - в открытом списке, 2 - закрыта
Dim openArr() As Long               ' Открытый список (плоские индексы ячеек)
Dim openCount As Long               ' Сколько элементов сейчас в открытом списке
Dim curIdx As Long                  ' Плоский индекс выбранной (текущей) ячейки
Dim cX As Long                      ' Координата текущей ячейки по X
Dim cY As Long                      ' Координата текущей ячейки по Y
Dim nX As Long                      ' Координата соседа по X
Dim nY As Long                      ' Координата соседа по Y
Dim dX As Long                      ' Смещение по X при переборе соседей
Dim dY As Long                      ' Смещение по Y при переборе соседей
Dim stepCost As Double              ' Стоимость шага в соседнюю ячейку
Dim tentative As Double             ' Новая (проверяемая) стоимость пути до соседа
Dim bestI As Long                   ' Позиция минимального элемента в открытом списке
Dim bestVal As Long                 ' Плоский индекс лучшей ячейки
Dim i As Long                       ' Счетчик цикла
Dim arrived As Boolean              ' Признак того, что цель достигнута
Dim idx As Long                     ' Рабочий индекс при восстановлении маршрута
Dim chain() As String               ' Маршрут в обратном порядке (от цели к старту)
Dim n As Long                       ' Длина найденного маршрута
Dim result As Collection            ' Результат - маршрут от старта до цели

    '--- 1. Размеры матрицы (индексы ячеек от 0 до DimensionX / DimensionY)
    w = matrix.DimensionX + 1
    h = matrix.DimensionY + 1

    '--- 2. Инициализация служебных таблиц
    ReDim gScore(0 To w - 1, 0 To h - 1)
    ReDim fScore(0 To w - 1, 0 To h - 1)
    ReDim parent(0 To w - 1, 0 To h - 1)
    ReDim visitState(0 To w - 1, 0 To h - 1)
    ReDim openArr(0 To w * h - 1)
    openCount = 0

    '--- 3. Стартовая ячейка помещается в открытый список
    gScore(startX, startY) = 0
    fScore(startX, startY) = Heuristic(startX, startY, targetX, targetY)
    parent(startX, startY) = -1
    visitState(startX, startY) = 1
    openArr(openCount) = startY * w + startX
    openCount = openCount + 1

    '--- 4. Основной цикл A*: перебираем открытый список до его опустошения
    Do While openCount > 0

        ' 4.1. Ищем в открытом списке ячейку с минимальной оценкой f
        '      (линейный поиск - простая замена приоритетной очереди)
        bestI = 0
        bestVal = openArr(0)
        For i = 1 To openCount - 1
            If fScore(openArr(i) Mod w, openArr(i) \ w) < _
               fScore(bestVal Mod w, bestVal \ w) Then
                bestI = i
                bestVal = openArr(i)
            End If
        Next i

        ' 4.2. Извлекаем её из открытого списка (перестановкой с последним элементом)
        curIdx = bestVal
        openArr(bestI) = openArr(openCount - 1)
        openCount = openCount - 1
        cX = curIdx Mod w
        cY = curIdx \ w

        ' 4.3. Цель достигнута - выходим из цикла поиска
        If cX = targetX And cY = targetY Then
            arrived = True
            Exit Do
        End If

        ' 4.4. Ячейка закрывается, второй раз её не рассматриваем
        visitState(cX, cY) = 2

        ' 4.5. Перебор 8 соседей текущей ячейки
        For dY = -1 To 1
            For dX = -1 To 1

                ' Текущую ячейку (смещение 0,0) пропускаем
                If dX <> 0 Or dY <> 0 Then
                    nX = cX + dX
                    nY = cY + dY

                    ' Сосед должен быть проходимым
                    If IsCellPassable(nX, nY) Then

                        ' Закрытые ячейки не пересматриваем
                        If visitState(nX, nY) <> 2 Then

                            ' Диагональный шаг запрещен, если он срезает угол стены
                            If (dX = 0 Or dY = 0) Or _
                               (IsCellPassable(cX + dX, cY) And IsCellPassable(cX, cY + dY)) Then

                                ' Стоимость шага: 1 по ортогонали, корень из 2 по диагонали
                                If dX <> 0 And dY <> 0 Then
                                    stepCost = Sqr(2)
                                Else
                                    stepCost = 1
                                End If
                                tentative = gScore(cX, cY) + stepCost

                                ' Ячейка ещё не обрабатывалась - это первый путь до неё
                                If visitState(nX, nY) = 0 Then
                                    visitState(nX, nY) = 1
                                    gScore(nX, nY) = tentative
                                    fScore(nX, nY) = tentative + Heuristic(nX, nY, targetX, targetY)
                                    parent(nX, nY) = curIdx
                                    openArr(openCount) = nY * w + nX
                                    openCount = openCount + 1

                                ' Иначе - сравниваем новый путь с уже найденным
                                ElseIf tentative < gScore(nX, nY) Then
                                    gScore(nX, nY) = tentative
                                    fScore(nX, nY) = tentative + Heuristic(nX, nY, targetX, targetY)
                                    parent(nX, nY) = curIdx
                                End If
                            End If
                        End If
                    End If
                End If
            Next dX
        Next dY
    Loop

    '--- 5. Маршрут не найден - выходим
    If arrived = False Then
        Set FindPathInCells = Nothing
        Exit Function
    End If

    '--- 6. Восстановление маршрута по ссылкам parent (от цели к старту)
    n = 0
    idx = targetY * w + targetX
    Do
        ReDim Preserve chain(0 To n)
        chain(n) = CStr(idx Mod w) & ":" & CStr(idx \ w)
        n = n + 1
        idx = parent(idx Mod w, idx \ w)
    Loop While idx >= 0

    '--- 7. Разворачиваем цепочку в прямом порядке (от старта к цели)
    Set result = New Collection
    For i = n - 1 To 0 Step -1
        result.Add chain(i)
    Next i

    '--- 8. Возвращаем маршрут
    Set FindPathInCells = result
End Function


Private Function Heuristic(ByVal X As Long, ByVal Y As Long, _
                           ByVal targetX As Long, ByVal targetY As Long) As Double
' Оценка расстояния до цели по 8-связной сетке (octile-расстояние).
' Допустимая эвристика: никогда не переоценивает длину оставшегося пути
Dim dX As Long                      ' Разница координат по X
Dim dY As Long                      ' Разница координат по Y
Dim mn As Long                      ' Минимальная из разниц

    dX = Abs(X - targetX)
    dY = Abs(Y - targetY)
    If dX < dY Then
        mn = dX
    Else
        mn = dY
    End If

    ' Диагональный шаг дешевле двух ортогональных, отсюда Sqr(2)
    Heuristic = mn * Sqr(2) + (dX - mn) + (dY - mn)
End Function


Private Function IsCellPassable(ByVal X As Long, ByVal Y As Long) As Boolean
' Возвращает Истина, если по ячейке можно пройти:
' она есть в матрице, не является стеной и не занята огнем
    '--- Ячейка вне матрицы - не проходима
    If matrix.IsCellInMatrix(X, Y) = False Then Exit Function

    '--- Стена - не проходима
    If matrix.GetOpenSpaceLayerValue(X, Y) = CellState.csWall Then Exit Function

    '--- Горящая ячейка - не проходима
    If matrix.GetOpenSpaceLayerValue(X, Y) = CellState.csFire Then Exit Function

    IsCellPassable = True
End Function


Private Function FindNearestPassableCell(ByVal X As Long, ByVal Y As Long, _
                                         ByRef outX As Long, ByRef outY As Long) As Boolean
' Ищет ближайшую проходимую ячейку к указанной (расширяющимися кольцами).
' Возвращает Истина, если такая ячейка найдена, и её координаты в outX / outY
Dim radius As Long                  ' Радиус текущего кольца поиска (в ячейках)
Dim i As Long                       ' Координата перебираемой ячейки по X
Dim j As Long                       ' Координата перебираемой ячейки по Y

    '--- 1. Проверяем саму ячейку
    If IsCellPassable(X, Y) Then
        outX = X
        outY = Y
        FindNearestPassableCell = True
        Exit Function
    End If

    '--- 2. Расширяем кольца поиска, пока не выйдем за пределы матрицы
    For radius = 1 To matrix.DimensionX + matrix.DimensionY
        For i = X - radius To X + radius
            For j = Y - radius To Y + radius
                ' Перебираем только ячейки на границе текущего кольца
                If i = X - radius Or i = X + radius Or j = Y - radius Or j = Y + radius Then
                    If IsCellPassable(i, j) Then
                        outX = i
                        outY = j
                        FindNearestPassableCell = True
                        Exit Function
                    End If
                End If
            Next j
        Next i
    Next radius

    '--- 3. Проходимых ячеек вокруг не нашлось
    FindNearestPassableCell = False
End Function


'==================== Геометрия маршрута ============================================

Private Function CellsToPoints(ByRef cellPath As Collection, ByVal seed As Double) As Collection
' Перевод маршрута из ячеек в коллекцию точек (центры ячеек) в миллиметрах
Dim result As Collection            ' Результат - коллекция c_Point
Dim pnt As c_Point                  ' Очередная точка маршрута
Dim xy() As String                  ' Пара координат ячейки, разобранная из строки "x:y"
Dim i As Long                       ' Счетчик цикла по ячейкам маршрута

    Set result = New Collection

    For i = 1 To cellPath.count
        xy = Split(cellPath(i), ":")
        Set pnt = New c_Point

        ' Центр ячейки - так же, как в c_MatrixBuilder.Attack: (индекс + 0.5) * зерно
        pnt.SetData (CLng(xy(0)) + 0.5) * seed, (CLng(xy(1)) + 0.5) * seed
        result.Add pnt
    Next i

    Set CellsToPoints = result
End Function


Private Function SmoothPath(ByRef points As Collection, ByVal seed As Double) As Collection
' Сглаживание "лесенки": пропускаем промежуточные точки,
' если между ними есть прямая видимость по сетке
Dim result As Collection            ' Результат - сглаженная коллекция точек
Dim i As Long                       ' Индекс текущей опорной точки
Dim j As Long                       ' Индекс проверяемой точки
Dim furthest As Long                ' Самая дальняя видимая точка

    Set result = New Collection
    If points.count = 0 Then
        Set SmoothPath = result
        Exit Function
    End If

    '--- Первая точка маршрута берётся всегда
    i = 1
    result.Add points(1)

    '--- Идём по маршруту, перепрыгивая через максимально далёкие видимые точки
    Do While i < points.count
        furthest = i
        For j = i + 1 To points.count
            If IsLineClear(points(i), points(j), seed) Then furthest = j
        Next j

        '--- Хотя бы один шаг должны сделать в любом случае
        If furthest = i Then furthest = i + 1

        result.Add points(furthest)
        i = furthest
    Loop

    Set SmoothPath = result
End Function


Private Function IsLineClear(ByRef p1 As c_Point, ByRef p2 As c_Point, ByVal seed As Double) As Boolean
' Проверка, что отрезок между двумя точками не пересекает непроходимых ячеек
Dim dist As Double                  ' Длина проверяемого отрезка
Dim steps As Long                   ' Количество проверяемых точек на отрезке
Dim i As Long                       ' Счетчик цикла
Dim X As Double                     ' Координата проверяемой точки по X
Dim Y As Double                     ' Координата проверяемой точки по Y

    dist = p1.Distance(p2)

    '--- Шаг дискретизации - половина ячейки, чтобы не перескочить стену
    steps = Int(dist / (seed / 2)) + 1

    For i = 1 To steps
        X = p1.X + (p2.X - p1.X) * (i / steps)
        Y = p1.Y + (p2.Y - p1.Y) * (i / steps)

        '--- Точка переводится в ячейку тем же правилом, что и в GetCellXY
        If IsCellPassable(Int(X / seed), Int(Y / seed)) = False Then
            IsLineClear = False
            Exit Function
        End If
    Next i

IsLineClear = True
End Function

Public Function SetPath(ByRef a_path As Collection) As c_Agent
' Установка маршрута
    Set path = a_path
    
Set SetPath = Me
End Function

Public Sub Action(ByVal tick_size As Single)
' Выполнение логики действий агента
' tick_size - протяженность шага моделирвоания, в секундах
Dim tick_length As Single    ' Путь преодоленный агентом за тик
Dim next_pnt As c_Point
Dim dist As Double
Dim x_diff As Double
Dim y_diff As Double
Dim part_of_dist As Double

    tick_length = speed * (tick_size / 60)
    
    ' Если агент еще не пришел
    If path.count > 0 Then
        Set next_pnt = Me.path.item(1)
        dist = Me.position.Distance(next_pnt)
        If dist < tick_length Then
            ' Проверить
            Do While dist < tick_length
                Set Me.position = next_pnt
                tick_length = tick_length - dist
                Me.path.Remove 1
                If path.count > 0 Then
                    Set next_pnt = Me.path.item(1)
                    dist = Me.position.Distance(next_pnt)
                Else
                    SetCellVal shp, "PinX", millimeters_to_inches(position.X)
                    SetCellVal shp, "PinY", millimeters_to_inches(position.Y)
                    Exit Sub
                End If
            Loop
        End If
        ' ToDo: переместить в направлении next_pnt на расстояние tick_length
        x_diff = next_pnt.X - position.X
        y_diff = next_pnt.Y - position.Y
        part_of_dist = tick_length / dist
        position.X = position.X + x_diff * part_of_dist
        position.Y = position.Y + y_diff * part_of_dist
'        Debug.Print position.Y
        SetCellVal shp, "PinX", millimeters_to_inches(position.X)
        SetCellVal shp, "PinY", millimeters_to_inches(position.Y)
    
    ' Если агенту не нужно никуда идти:
    Else
        ' Он либо выполняет действие либо не делает ничего (предполагается, что принимать решение о направлении агента куда либо будет внешний алгоритм)
        If Not Me.target Is Nothing Then
            WorkAtPlace tick_size
        End If
    End If
End Sub

Public Sub WorkAtPlace(ByVal tick_size As Single)
' Агент выполняет какую то работу на месте
    
    If Me.target.TryFinishWork(tick_size, Me.power) Then
        ' Цель здесь НЕ сбрасываем: target = Nothing делает только внешняя логика AgentsPlay
        ' после того, как рабочее место будет удалено из коллекции work_places
        Debug.Print "[" & id & "] Работа окончена"
    Else
        Debug.Print "[" & id & "] Работа не окончена: " & Me.target.work_value
    End If
End Sub
