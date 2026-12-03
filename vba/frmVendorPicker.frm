VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00C00208} frmVendorPicker
   Caption         =   "Select vendors to export"
   ClientHeight    =   4200
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   5400
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmVendorPicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'==============================================================================
' frmVendorPicker - simple vendor picker (human in the loop)
'
' To keep the repo to plain text (no .frx binary), the controls are created at
' runtime in UserForm_Initialize:
'   lstVendors  MSForms.ListBox       multi-select, 3 columns: ID | Name | Rows
'   btnAll      MSForms.CommandButton "Select all"
'   btnOK       MSForms.CommandButton "Export"
'   btnCancel   MSForms.CommandButton "Cancel"
' Import: VBE > File > Import File... (UserForm shell with the standard class id
' is recreated; no tenant or user data inside).
' Usage from modFollowUp: AddVendor ... for each vendor, .Show vbModal, then
' read Confirmed and SelectedVendorIds.
'==============================================================================
Option Explicit

Private WithEvents btnOK As MSForms.CommandButton
Private WithEvents btnCancel As MSForms.CommandButton
Private WithEvents btnAll As MSForms.CommandButton
Private lstVendors As MSForms.ListBox

Private mConfirmed As Boolean

Public Property Get Confirmed() As Boolean
    Confirmed = mConfirmed
End Property

' VendorIDs ticked by the user (empty collection if none).
Public Property Get SelectedVendorIds() As Collection
    Dim c As New Collection, i As Long
    For i = 0 To lstVendors.ListCount - 1
        If lstVendors.Selected(i) Then c.Add CStr(lstVendors.List(i, 0))
    Next i
    Set SelectedVendorIds = c
End Property

' Call before Show - one call per vendor with pending rows. The first member access
' creates the form, so UserForm_Initialize (which builds the controls) has already
' run by the time this executes and the item can be added straight to the list.
Public Sub AddVendor(vendorId As String, vendorName As String, rowCount As Long)
    Dim n As Long
    lstVendors.AddItem vendorId
    n = lstVendors.ListCount - 1
    lstVendors.List(n, 1) = vendorName
    lstVendors.List(n, 2) = rowCount & " row(s)"
End Sub

Private Sub UserForm_Initialize()
    Me.Caption = "Select vendors to export"
    Me.Width = 380: Me.Height = 300

    Set lstVendors = Me.Controls.Add("Forms.ListBox.1", "lstVendors", True)
    With lstVendors
        .Left = 12: .Top = 12: .Width = 350: .Height = 200
        .ColumnCount = 3
        .ColumnWidths = "50 pt;220 pt;60 pt"
        .MultiSelect = fmMultiSelectMulti
    End With

    Set btnAll = Me.Controls.Add("Forms.CommandButton.1", "btnAll", True)
    btnAll.Caption = "Select all": btnAll.Left = 12: btnAll.Top = 224: btnAll.Width = 80: btnAll.Height = 24
    Set btnOK = Me.Controls.Add("Forms.CommandButton.1", "btnOK", True)
    btnOK.Caption = "Export": btnOK.Left = 200: btnOK.Top = 224: btnOK.Width = 80: btnOK.Height = 24
    btnOK.Default = True
    Set btnCancel = Me.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    btnCancel.Caption = "Cancel": btnCancel.Left = 286: btnCancel.Top = 224: btnCancel.Width = 76: btnCancel.Height = 24
    btnCancel.Cancel = True

End Sub

Private Sub btnAll_Click()
    Dim i As Long
    For i = 0 To lstVendors.ListCount - 1
        lstVendors.Selected(i) = True
    Next i
End Sub

Private Sub btnOK_Click()
    If SelectedVendorIds.Count = 0 Then
        MsgBox "Tick at least one vendor, or press Cancel.", vbInformation
        Exit Sub
    End If
    mConfirmed = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    mConfirmed = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then mConfirmed = False   ' window X = cancel
End Sub
