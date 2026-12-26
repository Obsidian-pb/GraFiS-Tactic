VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_Matrix"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Public fuelValueLayer As Variant                            'Запас горючего - текущий. Если равен 0 , клетка гаснет и больше не загорается.
'Public lowerBurnBoundLayer As Variant                       'Нижняя граница при которой клетка начинает распространять горение на соседние (а так же вообще брабатывается)
'Public maximumBurnPowerLayer As Variant                     'Максимальная мощность горения (после которой увеличение мощности прекращается)

Private dimensionByX As Long                                        'Размерность матрицы по ширине (x)
Private dimensionByY As Long                                        'Размерность матрицы по высоте (y)

Private openSpaceLayer As Variant                               'Матрица ограждающих конструкций
Private currentgPowerLayer As Variant                        'Текущая мощность горения (в пределе от 0 до maximumBurnPower) запас горючего
Private gettedPowerInOneStepLayer As Variant                 'Энергия полученная клеткой за один шаг расчета (в конце шага суммируется с текущей мощностью)


Const cellPowerModificator As Double = 1
Const lowerBurnBound As Double = 7                          'Нижняя граница при которой клетка начинает распространять горение на соседние (а так же вообще обрабатывается)
Const maximumBurnPower As Double = 100                      'Максимальная мощность горения (после которой увеличение мощности прекращается)

Public firedCells As Collection                             'Коллекция горящих клеток
Public fireMaxCells As Collection                           'Коллекция горящих на максимум клеток (собственно зона горения)
Public chargedCells As Collection                           'Коллекция клеток получивших в данном шаге энергию
Public startedFireCells As Collection                       'Коллекция клеток, которые только загораются, но их мощность еще не максимальна
Public activeFiredCells As Collection                       'Коллекция активных горящих клеток - тех, что участвуют в расчете - позволяет ускорить расчет в тактической модели, но в физической неприменимо, т.к. не позволяет уитывать гаснущие при тушении клетки
Public fireFrontCells As Collection                         'Коллекция клеток фронта пожара - клеток горящих по максимуму и находящихся на границе зоны распространения огня
Public keyCornerCells As Collection                         'Коллекция ключевых клеток - клеток в которых есть и огонь и стена и не поностью горящие клетки
Public firePerimeterCells As Collection                     'Коллекция клеток периметра


'---------------------процедуры создания матрицы------------------------------
Public Sub CreateMatrix(ByVal dimX As Long, dimY As Long)
'Инициируем матрицу:
    dimensionByX = dimX
    dimensionByY = dimY
    
    '---Инициируем слои в соответствии с переданным размером матрицы
    ReDim currentgPowerLayer(dimX, dimY) As Double
    ReDim gettedPowerInOneStepLayer(dimX, dimY) As Double
    ReDim openSpaceLayer(dimX, dimY) As Byte
    
    '---Инициируем коллекции клеток
    Set firedCells = New Collection
    Set fireMaxCells = New Collection
    Set chargedCells = New Collection
    Set startedFireCells = New Collection
    Set activeFiredCells = New Collection
    Set fireFrontCells = New Collection
    Set keyCornerCells = New Collection
    Set firePerimeterCells = New Collection
End Sub

Public Sub DropState()
'Сбрасываем текущее состояние матрицы:
    
    '---Инициируем слои в соответствии с переданным размером матрицы
    ReDim currentgPowerLayer(Me.DimensionX, Me.DimensionY) As Double
    ReDim gettedPowerInOneStepLayer(Me.DimensionX, Me.DimensionY) As Double
'    ReDim openSpaceLayer(dimX, dimY) As Byte
    
    '---Инициируем коллекции клеток
    Set firedCells = New Collection
    Set fireMaxCells = New Collection
    Set chargedCells = New Collection
    Set startedFireCells = New Collection
    Set activeFiredCells = New Collection
    Set fireFrontCells = New Collection
    Set keyCornerCells = New Collection
    Set firePerimeterCells = New Collection
End Sub

Public Sub SetOpenSpace(ByRef outerMatrix As Variant)
'Сохраняем слой ограждающих конструкций
    openSpaceLayer = outerMatrix
End Sub








Public Sub SetCellValue(ByVal X As Long, ByVal Y As Long, ByVal layer As MatrixLayerType, ByVal value As Variant)
'Устанавливаем значение для клетки с указанными координатами в указанном слое
    On Error GoTo EX

    Select Case layer
        Case Is = MatrixLayerType.mtrOpenSpaceLayer
            openSpaceLayer(X, Y) = value
        Case Is = MatrixLayerType.mtrCurrentgPowerLayer
            currentgPowerLayer(X, Y) = value
        Case Is = MatrixLayerType.mtrGettedPowerInOneStepLayer
            gettedPowerInOneStepLayer(X, Y) = value
    End Select
Exit Sub
EX:
    Debug.Print "Error: x=" & X & ", y=" & Y & ", layer=" & layer & ", value=" & value
End Sub

Public Sub SetFireCell(ByVal X As Long, ByVal Y As Long, Optional value As Double)
'Создаем новую точку горения
    
    'Если указанная точка находится за пределами матрицы - выходим из процедуры
    If X < 0 Or Y < 0 Or X > DimensionX Or Y > DimensionY Then Exit Sub
    
    'Если указанная точка является стеной - выходим из процедуры
    If openSpaceLayer(X, Y) = CellState.csWall Then Exit Sub
    
    On Error Resume Next
    'Указываем данные новой точки
    If value = 0 Then
        currentgPowerLayer(X, Y) = maximumBurnPower
        'добавляем в коллекцию фронта пожара
        fireFrontCells.Add CreateNewCell(X, Y), X & ":" & Y
        'добавляем в коллекцию площади пожара
        fireMaxCells.Add CreateNewCell(X, Y), X & ":" & Y
    Else
        currentgPowerLayer(X, Y) = value
        activeFiredCells.Add CreateNewCell(X, Y), X & ":" & Y
    End If
    
    'Добавляем запись о горящей точке в коллекцию
    firedCells.Add CreateNewCell(X, Y)
End Sub

Public Sub SetFiredCell(ByVal X As Long, ByVal Y As Long, Optional value As Double)
'Создаем новую горящую клетку (площадь пожара)
    
    'Если указанная точка находится за пределами матрицы - выходим из процедуры
    If X < 0 Or Y < 0 Or X > DimensionX Or Y > DimensionY Then Exit Sub
    
    'Если указанная точка является стеной - выходим из процедуры
    If openSpaceLayer(X, Y) = CellState.csWall Then Exit Sub
    
    On Error Resume Next
    'Указываем данные новой точки
    If value = 0 Then
        currentgPowerLayer(X, Y) = maximumBurnPower
'        'добавляем в коллекцию фронта пожара
'        fireFrontCells.Add CreateNewCell(x, y), x & ":" & y
        'добавляем в коллекцию площади пожара
        fireMaxCells.Add CreateNewCell(X, Y), X & ":" & Y
    Else
        currentgPowerLayer(X, Y) = value
        activeFiredCells.Add CreateNewCell(X, Y), X & ":" & Y
    End If
    
    'Указываем, что данная клетка горит
    openSpaceLayer(X, Y) = CellState.csFire
    
    'Добавляем запись о горящей точке в коллекцию
    firedCells.Add CreateNewCell(X, Y)
End Sub



'-----------------------------То что связано с распространением горения--------------------------------
Public Sub RizeCellFire(ByVal X As Long, ByVal Y As Long, ByVal value As Double)
'Увеличиваемтекущую мощность горения данной клетки
    currentgPowerLayer(X, Y) = currentgPowerLayer(X, Y) + value
    If currentgPowerLayer(X, Y) > maximumBurnPower Then currentgPowerLayer(X, Y) = maximumBurnPower
End Sub



'-------------------------------Свойства--------------------------------------------
Public Property Get DimensionX() As Long
    DimensionX = dimensionByX
End Property
Public Property Get DimensionY() As Long
    DimensionY = dimensionByY
End Property
Public Property Get GetMaximumBurnPower() As Long
    GetMaximumBurnPower = maximumBurnPower
End Property


Public Function GetFirePower(ByVal X As Long, ByVal Y As Long) As Double
'Возвращаем мощность горения клетки, при этом, если она ниже порогового значения распространения, возвращаем ноль
Dim tmpFirePower As Double
    
    tmpFirePower = currentgPowerLayer(X, Y)
    GetFirePower = IIf(tmpFirePower < lowerBurnBound, 0, tmpFirePower)
    
End Function
Public Function GetActualFirePower(ByVal X As Long, ByVal Y As Long) As Double
'В отличие от GetFirePower возвращаем реальную мощность горения клетки, даже если она ниже порогового значения распространения
    GetActualFirePower = currentgPowerLayer(X, Y)
End Function


Public Function GetPowerInOneStep(ByVal X As Long, ByVal Y As Long) As Double
    GetPowerInOneStep = gettedPowerInOneStepLayer(X, Y)
End Function


Public Function GetOpenSpaceLayerValue(ByVal X As Long, ByVal Y As Long) As Byte
    GetOpenSpaceLayerValue = openSpaceLayer(X, Y)
'Здесь нужно будет предусмотреть разовую проверку и запоминание статуса ячейки - иначе резуо падает скорость моделирования и вообще весь смысл этой затеи пропадает:
'GetOpenSpaceLayerValue = testWall2(x * 200 / 25.4, y * 200 / 25.4, 0)
End Function
Public Function GetOpenSpaceLayer() As Variant
'Возвращаем матрицу ограждающих конструкций
    GetOpenSpaceLayer = openSpaceLayer
End Function
'<<<!!!!!ТЕСТОВЫЙ БЛОК
Private Function testWall2(ByVal X As Double, ByVal Y As Double, ByVal tolerance As Double) As Boolean
Dim shpN As Visio.Shape
Dim sel As Visio.Selection

'    Set sel = Application.ActivePage.SpatialSearch(x, y, VisSpatialRelationCodes.visSpatialOverlap, 100, visSpatialFrontToBack)
    Set sel = Application.ActivePage.SpatialSearch(X, Y, VisSpatialRelationCodes.visSpatialContainedIn, 0, visSpatialFrontToBack) '- ?????????? ? ?????????? ??????
    
    For Each shpN In sel
        Debug.Print shpN.Name
        If isWallInner(shpN) Then
            testWall2 = True
            Exit Function
        End If
    Next shpN
testWall2 = False
End Function
Public Function isWallInner(ByRef aO_Shape As Visio.Shape) As Boolean
'??????? ?????????? ??????, ???? ?????? - ?????, ? ????????? ?????? - ????
Dim shapeType As Integer
'---?????????, ???????? ?? ?????? ??????? ???????????
    If aO_Shape.CellExists("User.ShapeClass", 0) = False Or aO_Shape.CellExists("User.ShapeType", 0) = False Then
        isWallInner = False
        Exit Function
    End If

'---?????????, ???????? ?? ?????? ??????? ?????
    shapeType = aO_Shape.Cells("User.ShapeType").result(visNumber)
    If aO_Shape.Cells("User.ShapeClass").result(visNumber) = 3 And _
        (shapeType = 44 Or shapeType = 6) Then
        isWallInner = True
        Exit Function
    End If
isWallInner = False
End Function
'!!!!!ТЕСТОВЫЙ БЛОК>>>

Public Function IsInner(ByVal X As Long, ByVal Y As Long) As Boolean
'Возвращет Истина, если вокруг клетки только горящие (или стены), Ложь, если есть хоть одна не полностью горящая
    IsInner = True
    'по диагонали
    If IsCellCanFire(X - 1, Y - 1) Then
        IsInner = False
        Exit Function
    End If
    If IsCellCanFire(X + 1, Y - 1) Then
        IsInner = False
        Exit Function
    End If
    If IsCellCanFire(X - 1, Y + 1) Then
        IsInner = False
        Exit Function
    End If
    If IsCellCanFire(X + 1, Y + 1) Then
        IsInner = False
        Exit Function
    End If
    'по ортогонали
    If IsCellCanFire(X, Y - 1) Then
        IsInner = False
        Exit Function
    End If
    If IsCellCanFire(X, Y + 1) Then
        IsInner = False
        Exit Function
    End If
    If IsCellCanFire(X - 1, Y) Then
        IsInner = False
        Exit Function
    End If
    If IsCellCanFire(X + 1, Y) Then
        IsInner = False
        Exit Function
    End If
End Function

Public Function IsNotPerimeter(ByVal X As Long, ByVal Y As Long) As Boolean
'Возвращет Истина, если вокруг клетки только горящие, Ложь, если есть хоть одна не полностью горящая
    IsNotPerimeter = False
    'по диагонали 'по ортогонали
    If IsCellMaxFire(X - 1, Y - 1) And _
            IsCellMaxFire(X + 1, Y - 1) And _
            IsCellMaxFire(X - 1, Y + 1) And _
            IsCellMaxFire(X + 1, Y + 1) And _
            IsCellMaxFire(X, Y - 1) And _
            IsCellMaxFire(X, Y + 1) And _
            IsCellMaxFire(X - 1, Y) And _
            IsCellMaxFire(X + 1, Y) Then
        
        IsNotPerimeter = True
    End If
    
End Function

Public Function IsTripleStateCell(ByVal X As Long, ByVal Y As Long) As Boolean
'Возвращает Истина, если ячейка находится на границе трех сред - огня, стен и свободного пространства (имеет све их в окружении)
'Поскольку рассматривается и так горящая клетка, на горение прилегающиен е проверяются
Dim havingWall As Boolean
Dim havingOpenSpace As Boolean
    
    'Проверяем наличие стен
    If IsCellsAroundExists(X, Y, 1) Then havingWall = True
    
    'Проверяем не является ли клетка внутренней
    havingOpenSpace = Not IsInner(X, Y)
    
    IsTripleStateCell = havingWall And havingOpenSpace

End Function


Public Function IsCellsAroundExists(ByVal X As Long, ByVal Y As Long, ByVal value As Integer) As Boolean
'Возвращаем Истина, если клетки вокруг, в слое ограждающих конструкций имеют указанное значение (хоть одна), иначе, Ложь
    'по диагонали
    If IsCellsAreType(X - 1, Y - 1, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
    If IsCellsAreType(X + 1, Y - 1, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
    If IsCellsAreType(X - 1, Y + 1, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
    If IsCellsAreType(X + 1, Y + 1, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
    'по ортогонали
    If IsCellsAreType(X, Y - 1, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
    If IsCellsAreType(X, Y + 1, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
    If IsCellsAreType(X - 1, Y, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
    If IsCellsAreType(X + 1, Y, value) Then
        IsCellsAroundExists = True
        Exit Function
    End If
IsCellsAroundExists = False
End Function
Private Function IsCellsAreType(ByVal X As Long, ByVal Y As Long, ByVal value As Integer) As Boolean
'Проверяем какого типа данная ячейка (для слоя ограждающих конструкций)
    'Проверяем, входит ли клетка в пределы матрицы
    If X < 0 Or Y < 0 Or X > DimensionX Or Y > DimensionY Then
        IsCellsAreType = False
        Exit Function
    End If
    
    IsCellsAreType = openSpaceLayer(X, Y) = value
End Function

'Private Function IsCellsAroundNotMaxFire(ByVal x As Long, ByVal y As Long) As Boolean
''Проверяем, имеются ли в окружении клетки не горящие на полную мощность
'    'по диагонали
'    If IsCellNotMaxFire(x - 1, y - 1) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'    If IsCellNotMaxFire(x + 1, y - 1) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'    If IsCellNotMaxFire(x - 1, y + 1) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'    If IsCellNotMaxFire(x + 1, y + 1) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'    'по ортогонали
'    If IsCellNotMaxFire(x, y - 1) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'    If IsCellNotMaxFire(x, y + 1) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'    If IsCellNotMaxFire(x - 1, y) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'    If IsCellNotMaxFire(x + 1, y) Then
'        IsCellsAroundNotMaxFire = True
'        Exit Function
'    End If
'IsCellsAroundNotMaxFire = False
'End Function
'Private Function IsCellNotMaxFire(ByVal x As Long, ByVal y As Long) As Boolean
''Возвращает Истина, если клетка горит не на полную мощность (либо вообще не горит) и Ложь, если нет
'    'Проверяем, входит ли клетка в пределы матрицы
'    If x < 0 Or y < 0 Or x > DimensionX Or y > DimensionY Then
'        IsCellNotMaxFire = False
'        Exit Function
'    End If
'
'    IsCellNotMaxFire = currentgPowerLayer(x, y) < maximumBurnPower
'End Function

Public Function IsCellOutOfArea(ByVal X As Long, ByVal Y As Long) As Boolean
'Проверяем, выходит ли клетка за пределы границы расчета
    If TypeName(openSpaceLayer(X, Y)) = "Empty" Then
        IsCellOutOfArea = True
        Exit Function
    End If
IsCellOutOfArea = False
End Function

Public Function IsCellCanFire(ByVal X As Long, ByVal Y As Long) As Boolean
'Возвращает Истина, если клетка может гореть и Ложь, если нет
    
    'Проверяем, входит ли клетка в пределы матрицы
'    If x < 0 Or y < 0 Or x > DimensionX Or y > DimensionY Then
'        IsCellCanFire = False
'        Exit Function
'    End If
    If IsCellInMatrix(X, Y) = False Then
        IsCellCanFire = False
        Exit Function
    End If
    
    'Проверяем, не является ли клетка стеной
    If openSpaceLayer(X, Y) = CellState.csWall Then
        IsCellCanFire = False
        Exit Function
    End If
    
    'Проверяем мощность горения клетки
    If currentgPowerLayer(X, Y) < maximumBurnPower Then
        IsCellCanFire = True
    Else
        IsCellCanFire = False
    End If
    
End Function

Public Function IsCellInMatrix(ByVal X As Long, ByVal Y As Long) As Boolean
'Проверка на нахождение клетки с такими координатами в матрице
    If X < 0 Or Y < 0 Or X > DimensionX Or Y > DimensionY Then
        IsCellInMatrix = False
        Exit Function
    End If
IsCellInMatrix = True
End Function


Public Function isWall(ByVal X As Long, ByVal Y As Long) As Boolean
'Проверяем, находится ли в указанной клетке стена
    On Error GoTo EX
    If openSpaceLayer(X, Y) = 1 Then
        isWall = True
    Else
        isWall = False
    End If
Exit Function
EX:
    isWall = True
End Function

Public Function IsCellMaxFire(ByVal X As Long, ByVal Y As Long) As Boolean
'Проверяем, горит ли клетка на полную мощность
    On Error GoTo EX
    IsCellMaxFire = currentgPowerLayer(X, Y) = maximumBurnPower
Exit Function
EX:
    IsCellMaxFire = False
End Function

Public Function IsOuterActiveCell(ByVal X As Long, ByVal Y As Long) As Boolean
'Проверяем, является ли клетка внешней активной, т.е. еще не горит на полную мщность и находится за пределами площади горения
Dim val As Double
    
    On Error GoTo EX
    
    val = GetFirePower(X, Y)
    IsOuterActiveCell = val > 0 And val < maximumBurnPower
        
Exit Function
EX:
    
End Function

Public Function GetCellXY(ByRef pnt As c_Point, ByVal seed As Double) As Variant
Dim res(1) As Long                 ' Результат: res(0) - номер ячейки по X, res(1) - по Y
Dim x_inner As Long                ' Номер ячейки по горизонтали
Dim y_inner As Long                ' Номер ячейки по вертикали

    '--- 1. Защита от некорректного размера ячейки (деление на ноль и отрицательный размер)
    If seed <= 0 Then
        GetCellXY = Array(-1, -1)  ' Признак ошибки - обе координаты -1
        Exit Function
    End If

    '--- 2. Защита от неинициализированной точки
    If pnt Is Nothing Then
        GetCellXY = Array(-1, -1)
        Exit Function
    End If

    '--- 3. Перевод миллиметров в номера ячеек (пол вниз, нумерация от нуля)
    x_inner = Int(pnt.X / seed)
    y_inner = Int(pnt.Y / seed)

    '--- 4. Проверка, что полученная ячейка реально существует в матрице
    If IsCellInMatrix(x_inner, y_inner) = False Then
        GetCellXY = Array(-1, -1)
        Exit Function
    End If

    '--- 5. Собираем результат
    res(0) = x_inner
    res(1) = y_inner
    GetCellXY = res

End Function

'-----------------------------Инструменты-------------------------------------------
Private Function CreateNewCell(ByVal X As Long, ByVal Y As Long) As c_Cell
'Создаем новую клетку
Dim cell As c_Cell
    
    Set cell = New c_Cell
    Set cell.ParentMatrix = Me
    cell.X = X
    cell.Y = Y
    
Set CreateNewCell = cell
End Function

