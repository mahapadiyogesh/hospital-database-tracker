VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmHospital 
   Caption         =   "Hospital Management System"
   ClientHeight    =   6060
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   12912
   OleObjectBlob   =   "frmHospital.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmHospital"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub GenerateAppID()

    Dim ws As Worksheet
    Dim lr As Long

    Set ws = Sheets("Appointments")
    lr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If lr < 2 Then
        txtAppID.Value = "A001"
    Else
        txtAppID.Value = "A" & Format(lr, "000")
    End If

End Sub
Private Sub cmdAddAppointment_Click()
 Dim ws As Worksheet
    Dim r As Long

    Set ws = Sheets("Appointments")
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(r, 1).Value = "A" & Format(r - 1, "000")
    ws.Cells(r, 2).Value = cboPatientID.Value
    ws.Cells(r, 3).Value = txtDoctor.Value
    ws.Cells(r, 4).Value = txtAppDate.Value
    ws.Cells(r, 5).Value = cboStatus.Value

    MsgBox "Appointment Added"
End Sub

Private Sub cmdAddDoctor_Click()
Dim ws As Worksheet
    Dim r As Long

    Set ws = Sheets("Doctors")
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(r, 1).Value = txtDoctorID.Value
    ws.Cells(r, 2).Value = txtDoctorName.Value
    ws.Cells(r, 3).Value = txtDepartment.Value
    ws.Cells(r, 4).Value = txtDoctorMobile.Value
    ws.Cells(r, 5).Value = cboAvailable.Value

    MsgBox "Doctor Added Successfully", vbInformation

    txtDoctorName = ""
    txtDepartment = ""
    txtDoctorMobile = ""
    cboAvailable = ""
End Sub

Private Sub cmdAddPatient_Click()
 Dim ws As Worksheet
    Dim r As Long

    Set ws = Sheets("Patients")
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(r, 1).Value = txtPatientID.Value
    ws.Cells(r, 2).Value = txtPatientName.Value
    ws.Cells(r, 3).Value = txtAge.Value
    ws.Cells(r, 4).Value = cboGender.Value
    ws.Cells(r, 5).Value = txtContact.Value
    ws.Cells(r, 6).Value = txtDisease.Value
    ws.Cells(r, 7).Value = txtAdmissionDate.Value
    ws.Cells(r, 8).Value = txtDischargeDate.Value
    ws.Cells(r, 9).Value = txtRoomNo.Value

    MsgBox "Patient Added Successfully", vbInformation

    ' Clear fields
    txtPatientName = ""
    txtAge = ""
    cboGender = ""
    txtContact = ""
    txtDisease = ""
    txtAdmissionDate = ""
    txtDischargeDate = ""
    txtRoomNo = ""
End Sub

Private Sub cmdSearch_Click()
Dim ws As Worksheet
    Dim lastRow As Long, i As Long

    Set ws = Sheets("Patients")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    lstPatients.Clear

    For i = 2 To lastRow
        If InStr(1, ws.Cells(i, 1).Value, txtSearch.Value, vbTextCompare) > 0 _
        Or InStr(1, ws.Cells(i, 2).Value, txtSearch.Value, vbTextCompare) > 0 Then

            lstPatients.AddItem ws.Cells(i, 1).Value
            lstPatients.List(lstPatients.ListCount - 1, 1) = ws.Cells(i, 2).Value
            lstPatients.List(lstPatients.ListCount - 1, 2) = ws.Cells(i, 3).Value
            lstPatients.List(lstPatients.ListCount - 1, 3) = ws.Cells(i, 6).Value
        End If
    Next i
End Sub


Private Sub MultiPage1_Change()

    If MultiPage1.Value = 1 Then   ' Doctor Page

        Dim ws As Worksheet
        Dim lastRow As Long

        Set ws = Sheets("Doctors")
        lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

        If lastRow < 2 Then
            txtDoctorID.Value = "D001"
        Else
            txtDoctorID.Value = "D" & Format(lastRow, "000")
        End If

    End If

End Sub

Private Sub txtAdmissionDate_Change()
txtAdmissionDate.Value = Date
End Sub

Private Sub txtDischargeDate_Change()
txtDischargeDate.Value = Date

End Sub

Private Sub UserForm_Initialize()
Dim ws As Worksheet, i As Long

    Set ws = Sheets("Patients")

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        cboPatientID.AddItem ws.Cells(i, 1).Value
    Next i

    cboStatus.AddItem "Pending"
    cboStatus.AddItem "Completed"
    cboAvailable.AddItem "Yes"
    cboAvailable.AddItem "No"

End Sub
