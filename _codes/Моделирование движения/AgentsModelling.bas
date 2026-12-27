Attribute VB_Name = "AgentsModelling"
Option Explicit


Private Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Integer
End Type
 
Private Declare Sub GetSystemTime Lib "kernel32" (st As SYSTEMTIME)

Public work_places As Collection
Public work_places_left As Collection       ' Осталось не распределено рабочих мест
Public agents As Collection


'Public Const SLEEPTIME = 0.2          ' Задержка между тиками (секунды)
'Public Const MAX_ITERS = 300          ' Байпасс: гарантированный выход из цикла после стольки итераций
'Public Const ITER_TIME = 1           ' Количество секунд в одной итерации (тике)

'Public Const MOVE_SPEED = 20          ' Скорость движения инспектора, м/мин
'Public Const INSP_SPEED = 100          ' Скорость обследвоания, м.кв./мин
'Public Const ANIM_STEPS = 20          ' Visual sub-steps of the inspector movement per iteration
'Public Const ANIM_DELAY = SLEEPTIME   ' Duration of the visual glide per iteration, seconds


Public Sub AgentsPlay(ByVal sleeptime As Single, ByVal max_iters As Long, ByVal iter_time As Single, Optional start_iter As Long = 0)

' Timer variables
Dim cur_time As Double
Dim prev_time As Double
Dim i As Long                    ' Iteration counter (Long, so the safety limit is reachable)

' Execution variables
Dim shp As Visio.Shape
'Dim work_places As Collection
'Dim agents As Collection
Dim work_place As c_WorkPlace
Dim profilactic As c_Agent
Dim profilactic2 As c_Agent
Dim wp_id As String
Dim pnt As c_Point

' Simulation state variables
Dim modeller As c_Modeller
Dim matrix As c_Matrix
Dim work_place_count As Integer
Dim work_place_ready As Integer

    
    ' Активация переменных
    Set work_places = New Collection
    Set work_places_left = New Collection
    Set agents = New Collection
    
    Set modeller = GetFireSquareTModeller
    Set matrix = modeller.GetMatrix
    
    
    
'    If start_iter = 0 Then
    ' Находим все фигуры Агентов и рабочих мест
    For Each shp In ActivePage.Shapes
        If IsGFSShape(shp) Then
        
            ' Если фигура - Профилактик (агент)
            If IsGFSShapeWithIP(shp, indexPers.ipProfilactic) Then
                Set profilactic = New c_Agent
                Set pnt = New c_Point
                pnt.SetData CellVal(shp, "PinX", visMillimeters), CellVal(shp, "PinY", visMillimeters)
                     
                
                profilactic.Activate matrix, shp, pnt, CellVal(shp, "Prop.number", visUnitsString), CellVal(shp, "Prop.speed") * 1000, CellVal(shp, "Prop.insp_speed")
                AddUniqueCollectionItem agents, profilactic
            End If
            
            ' Если фигура - Рабочее место
            If IsGFSShapeWithIP(shp, indexPers.ipWorkPlace) Then
                Set work_place = New c_WorkPlace
                Set pnt = New c_Point
                pnt.SetData CellVal(shp, "PinX", visMillimeters), CellVal(shp, "PinY", visMillimeters)
                
                work_place.Activate shp, pnt, CellVal(shp, "Prop.area")
                AddUniqueCollectionItem work_places, work_place
                AddUniqueCollectionItem work_places_left, work_place
            End If
        End If
    Next shp
'    End If

    work_place_count = work_places.count

'    Debug.Print "Рабочих мест: " & work_places.count & ", Профилактиков: " & agents.count
    F_InsertExtSquare.lblIter.Caption = "Рабочих мест: " & work_places.count & ", Профилактиков: " & agents.count

    i = start_iter
    work_place_ready = 0
    Do
        
        ' Pause
        If F_InsertExtSquare.paused = True Then
            F_InsertExtSquare.curIter = i
            Exit Sub
        End If
        
        cur_time = NowSeconds()
        If cur_time - prev_time >= sleeptime Then
            
            ' Тело программы
            '==========================================================
            For Each profilactic In agents
                If profilactic.path.count = 0 And profilactic.target Is Nothing Then
                    profilactic.FindNearestWorkPlace work_places_left, modeller.GRAIN
                    If Not profilactic.target Is Nothing Then
                        RemoveFromCollectionByKey work_places_left, profilactic.target.id
                    End If
                End If
                
                ' Действие профилактика
                profilactic.Action iter_time
                
                ' Если после действия Рабочее место было выполнено, удаляем его у агента
                If Not profilactic.target Is Nothing Then
                    If profilactic.target.work_value = 0 Then
                        wp_id = profilactic.target.id
                        F_InsertExtSquare.lblState.Caption = i * iter_time & " сек: Помещение [" & wp_id & "] обследовано"
                        RemoveFromCollectionByKey work_places, wp_id
                        Set profilactic.target = Nothing
                        work_place_ready = work_place_ready + 1
                        ' проверяем что у всех остальных Агентов не осталось этой же цели
'                        For Each profilactic2 In agents
'                            If Not profilactic2.target Is Nothing Then
'                                If profilactic2.target.id = wp_id Then
'                                    Set profilactic2.target = Nothing
'                                    Set profilactic.path = New Collection
'                                End If
'                            End If
'                        Next profilactic2
                    End If
                End If

                If work_places.count = 0 Then Exit Do

            Next profilactic
            
            
            
            Debug.Print i & ") Прошло " & i * iter_time & " сек. Ждем " & iter_time * max_iters & " сек."
            F_InsertExtSquare.lblIter.Caption = i & ") Прошло " & Round(i * iter_time / 60, 1) & " мин. Обследовано " & work_place_ready & " помещений из " & work_place_count
            '==========================================================
        
        
            prev_time = cur_time
            i = i + 1
        End If
        
        ' Safety net: stop the run if it takes longer than the allowed limit.
        ' Every iteration makes progress, so this branch should never be taken
        If max_iters > 0 Then
            If i > max_iters Then
                Exit Do
            End If
        End If
        
        
        DoEvents
        
    Loop
    
    ' Final output: elapsed simulation time and inspected nodes
    Debug.Print "=== Simulation finished ==="
'    If done Then
'        Debug.Print "Все помещения проверены."
'    Else
'        Debug.Print "Безопасный выход: достигнут лимит итераций, Не все помещения были проверены."
'    End If
    Debug.Print "Итерации: " & i & "; Прошло времени: " & Format$(i * iter_time, "0") & " s (" & _
                Format$(i * iter_time / 60, "0.0") & " мин)"
'    Debug.Print "Проверено помещений: " & inspected_count & " of " & G.Nodes.count
End Sub



Private Function NowSeconds() As Double
' Current system time in seconds, measured from the start of the day
Dim t As SYSTEMTIME

    GetSystemTime t
    NowSeconds = t.wMilliseconds / 1000 + t.wSecond + t.wMinute * 60
End Function


