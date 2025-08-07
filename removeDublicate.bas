Attribute VB_Name = "removeDublicate"
Option Compare Text
Option Explicit

Sub removingDuplicatesByCreatingNewSheet() 'Удалять пустые строки в программе нельзя - очень затратная операция

'Переменные
Dim sheetSource As Worksheet, sheetSourceName As String, colNumName As Long, startTime As String, tempSheetName As String, tempSheet As Worksheet, _
rowsCount As Long, rowsCountA  As Long, i As Long, j As Long, rowCount As Long
rowCount = 0

'Время старта
startTime = "Время старта: " & Now



'Отключение среды Эксель
Application.Calculation = xlManual
Application.ScreenUpdating = False
Application.EnableCancelKey = xlDisabled
Application.EnableEvents = False
Application.DisplayAlerts = False 'Отключение запросов, например, на удаление листа

'Задание и подготовка рабочего листа
Set sheetSource = ActiveWorkbook.ActiveSheet
'If sheetSource.Visible = False Then MsgBox ("Указанный лист скрыт, сделайте лист видимым или введите другой номер листа"): Exit Sub
If sheetSource.FilterMode Then sheetSource.ShowAllData
If ActiveWindow.FreezePanes = True Then ActiveWindow.FreezePanes = False
sheetSource.Columns.EntireColumn.Hidden = False
sheetSource.Rows.EntireRow.Hidden = False

'Тело
'ActiveWorkbook.Sheets.Add(After:=Worksheets(sheetSource.name), Count:=1, Type:=xlWorksheet).name = tempSheetName
Set tempSheet = ActiveWorkbook.Sheets.Add(After:=Worksheets(sheetSource.name), Count:=1, Type:=xlWorksheet)
colNumName = colReq()
rowsCount = sheetSource.Cells(Rows.Count, colNumName).End(xlUp).row
' Проверка по первому столбцу
rowsCountA = sheetSource.Cells(Rows.Count, 1).End(xlUp).row
If rowsCountA > rowsCount Then rowsCount = rowsCountA

For i = 1 To rowsCount
If sheetSource.Cells(i, colNumName).Value <> "dublicate" And sheetSource.Cells(i, colNumName).Value <> "" And Not IsEmpty(sheetSource.Cells(i, colNumName)) Then
    Call copyRow(sheetSource, tempSheet, i)
    For j = i + 1 To rowsCount
        If Trim(sheetSource.Cells(i, colNumName).Value) = Trim(sheetSource.Cells(j, colNumName).Value) Then
        sheetSource.Cells(j, colNumName) = "dublicate"
        rowCount = rowCount + 1
        End If
    Next j
Else:
If sheetSource.Cells(i, colNumName).Value = "" Or IsEmpty(sheetSource.Cells(i, colNumName)) Then
sheetSource.Cells(i, colNumName) = ChrW(7) + ChrW(13)
Call copyRow(sheetSource, tempSheet, i)
End If
End If
Next i
Call deleteRename(sheetSource, tempSheet)
'Включение среды Эксель
Application.ScreenUpdating = True
Application.Calculation = xlAutomatic
Application.EnableCancelKey = xlInterrupt
Application.EnableEvents = False
Application.CutCopyMode = False
Application.DisplayAlerts = True

'Сообщения, время финиша
MsgBox (startTime & vbCrLf & "Время окончания: " & Now)
MsgBox ("Всего удалено совпадений: " & rowCount)

End Sub

'Запрос номера или имени столбца
Function colReq() As Variant
Dim colNameReq As Variant
'Имя столбца, вводимое вручную
'colReq = 1: Exit Function

    'Вечный модуль, - пока не будет введен корректный путь , либо закрыт макрос
    On Error Resume Next
        Do
'        MsgBox Err.Description
            If Err <> 0 Then Err.Clear: MsgBox "Введенно не верно имя (номер) столбца"
            colNameReq = Application.InputBox(prompt:="Вставьте имя стобца, либо введите его номер слева направо", Title:="Задание столбца", Type:=1 + 2)
            If colNameReq = False Then Exit Function
            If colNameReq Like "*[A-Za-z]*" Then colNameReq = Range(colNameReq & "1").Column
            colReq = colNameReq
        Loop While Err <> 0
    On Error GoTo 0
 End Function
 
 Sub deleteRename(oldSheet As Worksheet, newSheet As Worksheet)
 Dim oldSheetName As String
 oldSheetName = oldSheet.name
 oldSheet.Delete
 newSheet.name = oldSheetName
 
 End Sub
 
 Sub copyRow(sheetSource As Worksheet, tempSheet As Worksheet, i As Long)
    If i <> 1 Then
    sheetSource.Rows(i).Copy tempSheet.Rows(Rows.Count).End(xlUp).Offset(1, 0)
    Else: sheetSource.Rows(i).Copy tempSheet.Rows(Rows.Count).End(xlUp).Offset(0, 0)
    End If
End Sub
