VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_WorkPlace"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public position As c_Point
Public id As String
'Public power As Double
Public work_value As Double
Public shp As Visio.Shape


Public Function Activate(ByRef a_shp As Visio.Shape, ByRef pnt As c_Point, _
                        ByVal a_work_value As Double) As c_Agent
    Set shp = a_shp
    Set position = pnt
    id = CellVal(a_shp, "Prop.number", visUnitsString)
'    power = a_power
    work_value = a_work_value
    
    SetCellVal shp, "Prop.area_left", CellVal(a_shp, "Prop.area")
End Function

Public Function TryFinishWork(ByVal tick_size As Single, ByVal power As Double) As Boolean
' Здесь выполняется работа - можно менять параметры работы
Dim tick_power As Double

    tick_power = power * (tick_size / 60)
    work_value = work_value - tick_power
    SetCellVal shp, "Prop.area_left", work_value
    
    If work_value < 0 Then
        work_value = 0
        TryFinishWork = True
        Exit Function
    End If
    
TryFinishWork = False
End Function
