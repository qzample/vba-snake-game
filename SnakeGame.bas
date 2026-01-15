Attribute VB_Name = "SnakeGame"
Option Explicit

Enum Direct
    Up
    Down
    Left
    Right
End Enum

Dim snake As New Collection
Dim btnCollection As New Collection
Dim food As Range
Dim direction As Direct
Dim ws As Worksheet

Sub DrawSnake()
    Dim part As Range
    For Each part In snake
        part.Interior.Color = RGB(0, 0, 0)
    Next part
    GenerateFood
End Sub

Public Sub MoveSnake()
    Dim newHeadRow As Integer
    Dim newHeadColumn As Integer
    Dim newTailRow As Integer
    Dim newTailColumn As Integer
    Dim oldHead As Range
    Set oldHead = snake(snake.Count)
    Select Case direction
        Case Direct.Up
            newHeadRow = oldHead.Row - 1
            newHeadColumn = oldHead.Column
        Case Direct.Down
            newHeadRow = oldHead.Row + 1
            newHeadColumn = oldHead.Column
        Case Direct.Left
            newHeadRow = oldHead.Row
            newHeadColumn = oldHead.Column - 1
        Case Direct.Right
            newHeadRow = oldHead.Row
            newHeadColumn = oldHead.Column + 1
    End Select
    ' detect whether it has collided with a wall
    If newHeadRow > 12 Or newHeadRow < 1 Or newHeadColumn < 1 Or newHeadColumn > 11 Then
        MsgBox "collided with a wall, you lost"
        Destroy
    End If
    If newHeadRow = food.Row And newHeadColumn = food.Column Then
        ' add food as body and continue
        snake.Add food
        Set food = Nothing
    Else
        ' add the new head, and remove the old tail
        Dim bodyItem As Range
        For Each bodyItem In snake
            If newHeadRow = bodyItem.Row And newHeadColumn = bodyItem.Column Then
                MsgBox "collided with yourself, you lost"
                Destroy
            End If
        Next bodyItem
        
        snake(1).Interior.Color = xlNone
        snake.Remove 1
        snake.Add ws.Cells(newHeadRow, newHeadColumn)
    End If
    DrawSnake
    Application.OnTime Now + TimeSerial(0, 0, 1), "MoveSnake"
End Sub

Sub Up()
    direction = Direct.Up
End Sub

Sub Down()
    direction = Direct.Down
End Sub

Sub Left()
    direction = Direct.Left
End Sub

Sub Right()
    direction = Direct.Right
End Sub

Sub AddActiveXButton()
    Dim upBtn As Shape
    Dim downBtn As Shape
    Dim leftBtn As Shape
    Dim rightBtn As Shape
    Set upBtn = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=300, Top:=50, Width:=30, Height:=30)
    Set downBtn = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=300, Top:=100, Width:=30, Height:=30)
    Set leftBtn = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=250, Top:=75, Width:=30, Height:=30)
    Set rightBtn = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=350, Top:=75, Width:=30, Height:=30)
    upBtn.Name = "UpButton"
    upBtn.TextFrame.Characters.Text = "Up"
    upBtn.OnAction = "Up"
    btnCollection.Add upBtn
    
    downBtn.Name = "DownButton"
    downBtn.TextFrame.Characters.Text = "Down"
    downBtn.OnAction = "Down"
    btnCollection.Add downBtn
    
    leftBtn.Name = "LeftButton"
    leftBtn.TextFrame.Characters.Text = "Left"
    leftBtn.OnAction = "Left"
    btnCollection.Add leftBtn
    
    rightBtn.Name = "RightButton"
    rightBtn.TextFrame.Characters.Text = "Right"
    rightBtn.OnAction = "Right"
    btnCollection.Add rightBtn
End Sub

Sub GenerateFood()
    If Not food Is Nothing Then
        Exit Sub
    End If
    Set food = ws.Cells(Int(12 * Rnd) + 1, Int(11 * Rnd) + 1)
    Dim part As Range
    For Each part In snake
        If food.Row = part.Row And food.Column = part.Column Then
            GenerateFood
            Exit For
        End If
    Next part
    food.Interior.Color = RGB(255, 0, 0)
End Sub

Sub Destroy()
    Dim item As Shape
    For Each item In btnCollection
        item.Delete
    Next item
    For Each item In ws.Shapes
        If item.Type = msoFormControl Then
            item.Visible = True
        End If
    Next item
    End
End Sub

Sub InitGame()
    Dim rng As Range
    Dim shp As Shape
    Set ws = Worksheets("Sheet1")
    Set rng = ws.Range("A1:K12")
    rng.Interior.Color = xlNone
    rng.RowHeight = 3 * 5.3
    rng.ColumnWidth = 3
    For Each shp In ws.Shapes
        If shp.Type = msoFormControl Then
            shp.Visible = False
        End If
    Next shp
    With rng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = RGB(0, 0, 0)
    End With
    
    With rng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = RGB(0, 0, 0)
    End With
    
    With rng.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = RGB(0, 0, 0)
    End With
    
    With rng.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = RGB(0, 0, 0)
    End With
    
    ' set the snake tail location
    snake.Add ws.Range("E6")
    ' set the snake head location
    ' keep head the last index of snake collection
    snake.Add ws.Range("F6")
    ' set the direction
    direction = Direct.Right
    AddActiveXButton
    GenerateFood
    Application.OnTime Now + TimeSerial(0, 0, 1), "MoveSnake"
End Sub
