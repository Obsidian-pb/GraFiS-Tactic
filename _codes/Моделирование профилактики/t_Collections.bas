Attribute VB_Name = "t_Collections"
Option Explicit

'--------------------------------Коллекции-------------------------------------

Public Sub AddUniqueCollectionItem(ByRef oldCollection As Collection, ByVal item As Variant, Optional ByVal key As String = "")
    On Error GoTo EX
    
    If key = "" Then
        oldCollection.Add item, CStr(item.ID)
    Else
        oldCollection.Add item, CStr(key)
    End If

Exit Sub
EX:
'    Debug.Print "Item with key='" & item.ID & "' is already exists!)"
End Sub

'Public Sub AddUniqueCollectionItems(ByRef oldCollection As Collection, ByRef newCollection As Collection)
''Добавляем новые элементы новой коллекции в старую
'Dim GenPointItem As c_Point
'
'    '---Перебираем все элементы в новой коллекции и добавляем их в старую
'    For Each GenPointItem In newCollection
'       AddUniqueCollectionItem oldCollection, GenPointItem
'    Next GenPointItem
'End Sub

Public Function IsKeyInCollection(ByRef coll As Collection, key As String) As Boolean
'Check item's key existance in collection
Dim item As Object

    On Error GoTo EX
    
    Set item = coll.item(key)
    If Not item Is Nothing Then
        IsKeyInCollection = True
    Else
        IsKeyInCollection = False
    End If
    
Exit Function
EX:
    IsKeyInCollection = False
End Function
