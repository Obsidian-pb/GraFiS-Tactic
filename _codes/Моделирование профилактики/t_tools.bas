Attribute VB_Name = "t_tools"
Option Explicit






'--------------------------------Работа со слоями-------------------------------------
Public Function GetLayerNumber(ByVal layerName As String) As Integer
Dim layer As Visio.layer

    For Each layer In Application.ActivePage.Layers
        If layer.Name = layerName Then
            GetLayerNumber = GetLayerNamberFix(layerName)
            Exit Function
        End If
    Next layer
    
    Set layer = Application.ActivePage.Layers.Add(layerName)
    GetLayerNumber = layer.Index - 1
End Function

Private Function GetLayerNamberFix(ByVal layerName As String) As Integer
Dim layer As Visio.layer
Dim i As Integer
    
'    По неизвестной причине так работает стабильнее...
    For i = 1 To Application.ActivePage.Layers.count
        If Application.ActivePage.Layers(i).Name = layerName Then
            GetLayerNamberFix = i - 1
            Exit Function
        End If
'        i = i + 1
    Next i
End Function

Public Sub ClearLayer(ByVal layerName As String)
'Удаляем фигуры указанного слоя
    On Error Resume Next
    Dim vsoSelection As Visio.Selection
    Set vsoSelection = Application.ActivePage.CreateSelection(visSelTypeByLayer, visSelModeSkipSuper, layerName)
    vsoSelection.Delete
End Sub

Public Function meters_to_inches(ByVal val As Double) As Double
' Converts meters to inches (Visio internal units, exact ratio 1 inch = 0.0254 m)
    meters_to_inches = val / 0.0254
End Function

Public Function inches_to_meters(ByVal val As Double) As Double
' Converts inches (Visio internal units) to meters
    inches_to_meters = val * 0.0254
End Function
