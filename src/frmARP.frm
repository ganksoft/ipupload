VERSION 5.00
Begin VB.Form frmARP 
   Caption         =   "ARP Setup"
   ClientHeight    =   2160
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4440
   LinkTopic       =   "Form1"
   ScaleHeight     =   2160
   ScaleWidth      =   4440
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdARP 
      Caption         =   "&ARP"
      Default         =   -1  'True
      Height          =   495
      Left            =   600
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   2760
      TabIndex        =   3
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtIP 
      Height          =   285
      Left            =   240
      TabIndex        =   1
      Top             =   1080
      Width           =   3975
   End
   Begin VB.TextBox txtMAC 
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   3975
   End
   Begin VB.Frame Frame2 
      Caption         =   "Dreamcast Hardware Address"
      Height          =   615
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   4215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dreamcast IP Address"
      Height          =   615
      Left            =   120
      TabIndex        =   4
      Top             =   840
      Width           =   4215
   End
End
Attribute VB_Name = "frmARP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdARP_Click()
    txtMAC.Text = Replace(txtMAC.Text, ":", "-")
    If Len(txtMAC.Text) <> 17 Then
        MsgBox "Hardware address should be in the following format:" & vbCrLf & "XX-XX-XX-XX-XX-XX"
    Else
        Shell "ARP.EXE -s " & txtIP.Text & " " & txtMAC.Text
        RegSetStringValue frmMain.mlHKey, "DCMAC", txtMAC.Text
    End If
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Dim psMAC As String
    
    RegQueryStringValue frmMain.mlHKey, "DCMAC", psMAC
    txtMAC.Text = psMAC
    txtIP.Text = frmMain.txtIP.Text
End Sub
