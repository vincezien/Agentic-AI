Option Explicit

Dim ws As Worksheet
Dim lastrow As Long
Dim Skills As String

Private Sub UserForm_Initialize()
    ' Initialize form
    optMale.Value = True
    cmbCourse.AddItem "BSCS"
    cmbCourse.AddItem "BSIT"
End Sub

Private Sub cmdAdd_Click()
    ' Add new student record
    Set ws = ThisWorkbook.Sheets("StudentData")
    lastrow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ws.Cells(lastrow, 1).Value = txtStudentID.Value
    ws.Cells(lastrow, 2).Value = txtFirstname.Value
    ws.Cells(lastrow, 3).Value = txtMiddlename.Value
    ws.Cells(lastrow, 4).Value = txtLastname.Value
    ws.Cells(lastrow, 5).Value = IIf(optMale.Value, "Male", "Female")
    
    ' Skills checkboxes
    Skills = ""
    If chkProgramming.Value Then Skills = Skills & "Programming "
    If chkNetworking.Value Then Skills = Skills & "Networking "
    If chkDatabase.Value Then Skills = Skills & "Database "
    ws.Cells(lastrow, 6).Value = Skills
    
    ws.Cells(lastrow, 7).Value = cmbCourse.Value
    ws.Cells(lastrow, 8).Value = txtYearLevel.Value
    
    MsgBox "Data saved successfully!"
    ClearForm
End Sub

Private Sub cmdSearch_Click()
    ' Search for student data
    Set ws = ThisWorkbook.Sheets("StudentData")
    Dim foundCell As Range
    Set foundCell = ws.Columns(1).Find(What:=txtStudentID.Value, LookIn:=xlValues, LookAt:=xlWhole)
    
    If foundCell Is Nothing Then
        MsgBox "Student ID not found!"
    Else
        txtFirstname.Value = ws.Cells(foundCell.Row, 2).Value
        txtMiddlename.Value = ws.Cells(foundCell.Row, 3).Value
        txtLastname.Value = ws.Cells(foundCell.Row, 4).Value
        If ws.Cells(foundCell.Row, 5).Value = "Male" Then
            optMale.Value = True
        Else
            optFemale.Value = True
        End If
        cmbCourse.Value = ws.Cells(foundCell.Row, 7).Value
        txtYearLevel.Value = ws.Cells(foundCell.Row, 8).Value
    End If
End Sub

Private Sub cmdUpdate_Click()
    ' Update student data
    Set ws = ThisWorkbook.Sheets("StudentData")
    Dim foundCell As Range
    Set foundCell = ws.Columns(1).Find(What:=txtStudentID.Value, LookIn:=xlValues, LookAt:=xlWhole)
    
    If foundCell Is Nothing Then
        MsgBox "Student ID not found!"
    Else
        ws.Cells(foundCell.Row, 2).Value = txtFirstname.Value
        ws.Cells(foundCell.Row, 3).Value = txtMiddlename.Value
        ws.Cells(foundCell.Row, 4).Value = txtLastname.Value
        ws.Cells(foundCell.Row, 5).Value = IIf(optMale.Value, "Male", "Female")
        ws.Cells(foundCell.Row, 6).Value = Skills
        ws.Cells(foundCell.Row, 7).Value = cmbCourse.Value
        ws.Cells(foundCell.Row, 8).Value = txtYearLevel.Value
        MsgBox "Data updated successfully!"
        ClearForm
    End If
End Sub

Private Sub cmdDelete_Click()
    ' Delete student data
    Set ws = ThisWorkbook.Sheets("StudentData")
    Dim foundCell As Range
    Set foundCell = ws.Columns(1).Find(What:=txtStudentID.Value, LookIn:=xlValues, LookAt:=xlWhole)
    
    If foundCell Is Nothing Then
        MsgBox "Student ID not found!"
    Else
        ws.Rows(foundCell.Row).Delete
        MsgBox "Data deleted successfully!"
        ClearForm
    End If
End Sub

Sub ClearForm()
    ' Clear all form fields
    txtStudentID.Value = ""
    txtFirstname.Value = ""
    txtMiddlename.Value = ""
    txtLastname.Value = ""
    optMale.Value = True
    chkProgramming.Value = False
    chkNetworking.Value = False
    chkDatabase.Value = False
    cmbCourse.Value = ""
    txtYearLevel.Value = ""
End Sub
