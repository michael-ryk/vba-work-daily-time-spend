Option Explicit

Sub DailyTimeSpentCondFormat()
'
' DailyTimeSpentCondFormat Macro
'

    Const ColumnWeek = "D:D"
    Const ColumnDay = "E:E"
    Const ColumnDone = "A:M"
    Const ColumnTask = "G:I"
    Const CellStatus = "M"
    Const CellGoal = "G"

' === Clear all current conditional formatting styles from sheet ===
    Cells.FormatConditions.Delete

' === Mark current Week number ===
    With Range(ColumnWeek).FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
        Formula1:="=TEXT(TODAY(),""yy"") & ""-w"" & TEXT(WEEKNUM(TODAY())-1,""00"")")
        .Font.Bold = True
        .Font.Color = RGB(156, 0, 6)
        .Interior.Color = RGB(255, 240, 240)
        .StopIfTrue = False
    End With

' === Mark current day ===
    With Range(ColumnDay).FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
        Formula1:="=TODAY()")
        .Font.Bold = True
        .Font.Color = RGB(156, 0, 6)
        .Interior.Color = RGB(255, 240, 240)
        .StopIfTrue = False
    End With

' === Grey out all Done rows ===
    With Range(ColumnDone).FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=$" & CellStatus & "1=""Done""")
        .Font.Strikethrough = True
        .Font.Color = RGB(217, 217, 217)
        .StopIfTrue = False
    End With

' === Colors for each goal ===

    
    With Range(ColumnTask).FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=$" & CellGoal & "1=""InfinityLabs_Study""")
        .Interior.Color = RGB(246, 248, 252)
        .StopIfTrue = False
    End With

    With Range(ColumnTask).FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=$" & CellGoal & "1=""Time_Waste""")
        .Interior.Color = RGB(255, 204, 204)
        .StopIfTrue = False
    End With

    With Range(ColumnTask).FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=$" & CellGoal & "1=""Life_Needs""")
        .Interior.Color = RGB(255, 242, 204)
        .StopIfTrue = False
    End With

    With Range(ColumnTask).FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=$" & CellGoal & "1=""Various_Learn""")
        .Interior.Color = RGB(189, 215, 238)
        .StopIfTrue = False
    End With

    With Range(ColumnTask).FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=$" & CellGoal & "1=""Organize""")
        .Interior.Color = RGB(252, 228, 214)
        .StopIfTrue = False
    End With

    With Range(ColumnTask).FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=$" & CellGoal & "1=""Sport""")
        .Interior.Color = RGB(226, 239, 218)
        .StopIfTrue = False
    End With
    
    'Range("A1").Select
    
End Sub
