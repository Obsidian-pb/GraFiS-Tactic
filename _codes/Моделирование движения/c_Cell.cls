VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_Cell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit


Private matrix As c_Matrix

Public X As Long
Public Y As Long




Public Property Set ParentMatrix(ByRef matrixObject As c_Matrix)
'Свойство присвоения ссылки на матрицу
    Set matrix = matrixObject
End Property

Public Property Get IsCellMaxFire() As Boolean
    IsCellMaxFire = matrix.IsCellMaxFire(X, Y)
End Property

Public Function NCell(ByVal Dir As Directions) As c_Cell
Dim tmpCell As c_Cell
Dim dX As Long
Dim dY As Long
    
    If Dir = s Then Set NCell = Me
    
    Select Case Dir
        Case Is = l
            dX = X - 1
            dY = Y
        Case Is = lu
            dY = Y + 1
            dX = X - 1
        Case Is = u
            dX = X
            dY = Y + 1
        Case Is = ru
            dY = Y + 1
            dX = X + 1
        Case Is = r
            dX = X + 1
            dY = Y
        Case Is = rd
            dY = Y - 1
            dX = X + 1
        Case Is = d
            dX = X
            dY = Y - 1
        Case Is = ld
            dY = Y - 1
            dX = X - 1
        Case Else

    End Select
    
    Set tmpCell = New c_Cell
    tmpCell.X = dX
    tmpCell.Y = dY
    Set tmpCell.ParentMatrix = matrix
    Set NCell = tmpCell
    
End Function


