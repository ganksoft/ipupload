VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "XXX"
   ClientHeight    =   6000
   ClientLeft      =   -120
   ClientTop       =   285
   ClientWidth     =   8985
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   400
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   599
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdARP 
      Caption         =   "&ARP..."
      Height          =   375
      Left            =   5880
      TabIndex        =   19
      Top             =   1110
      Width           =   1215
   End
   Begin VB.TextBox txtRecv 
      BackColor       =   &H8000000B&
      Enabled         =   0   'False
      Height          =   285
      Left            =   7800
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   240
      Width           =   975
   End
   Begin VB.TextBox txtScreen 
      Height          =   285
      Left            =   5400
      TabIndex        =   4
      Top             =   240
      Width           =   2055
   End
   Begin VB.CommandButton cmdScreen 
      Caption         =   "Screen Sho&t"
      Height          =   375
      Left            =   6480
      TabIndex        =   8
      Top             =   720
      Width           =   1215
   End
   Begin MSWinsockLib.Winsock Winsock1 
      Left            =   1920
      Top             =   1560
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
   Begin VB.Timer Timer1 
      Left            =   1440
      Top             =   1560
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "&Clear"
      Height          =   375
      Left            =   5280
      TabIndex        =   7
      Top             =   720
      Width           =   1215
   End
   Begin VB.TextBox txtFile 
      Height          =   285
      Left            =   240
      TabIndex        =   5
      Top             =   960
      Width           =   3495
   End
   Begin VB.CommandButton cmdOpen 
      Caption         =   "&Open..."
      Height          =   375
      Left            =   4080
      TabIndex        =   6
      Top             =   720
      Width           =   1215
   End
   Begin VB.ComboBox cmbBaud 
      Height          =   315
      ItemData        =   "Form1.frx":030A
      Left            =   4080
      List            =   "Form1.frx":0314
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   240
      Width           =   975
   End
   Begin VB.ComboBox cmbPort 
      Height          =   315
      ItemData        =   "Form1.frx":0327
      Left            =   2760
      List            =   "Form1.frx":0337
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   240
      Width           =   975
   End
   Begin VB.TextBox txtPort 
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Text            =   "4711"
      Top             =   240
      Width           =   495
   End
   Begin VB.Frame Frame2 
      Caption         =   "Port"
      Height          =   615
      Left            =   1800
      TabIndex        =   13
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtIP 
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Text            =   "255.255.255.255"
      Top             =   240
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   360
      Top             =   1560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSCommLib.MSComm MSComm1 
      Left            =   840
      Top             =   1560
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
      InputLen        =   1
      RThreshold      =   1
      SThreshold      =   1
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "&Send"
      Default         =   -1  'True
      Height          =   375
      Left            =   7680
      TabIndex        =   9
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dreamcast IP"
      Height          =   615
      Left            =   120
      TabIndex        =   12
      Top             =   0
      Width           =   1575
   End
   Begin VB.Frame Frame3 
      Caption         =   "COM Port"
      Height          =   615
      Left            =   2640
      TabIndex        =   14
      Top             =   0
      Width           =   1215
   End
   Begin VB.Frame Frame4 
      Caption         =   "Baud Rate"
      Height          =   615
      Left            =   3960
      TabIndex        =   15
      Top             =   0
      Width           =   1215
   End
   Begin VB.Frame Frame5 
      Caption         =   "File To Upload"
      Height          =   615
      Left            =   120
      TabIndex        =   16
      Top             =   720
      Width           =   3735
   End
   Begin VB.Frame Frame6 
      Caption         =   "Screen Shot Base Directory"
      Height          =   615
      Left            =   5280
      TabIndex        =   17
      Top             =   0
      Width           =   2295
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4335
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      OLEDropMode     =   1  'Manual
      ScrollBars      =   3  'Both
      TabIndex        =   10
      Top             =   1560
      Width           =   8775
   End
   Begin VB.Frame Frame7 
      Caption         =   "Received"
      Height          =   615
      Left            =   7680
      TabIndex        =   18
      Top             =   0
      Width           =   1215
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuOpen 
         Caption         =   "&Open..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mlHKey As Long
Dim mbInit As Boolean
Dim msOut As String
Dim msFile As String
Dim mlMode As Long
Dim msShotDir As String

Const cSCREEN_SHOT = 1
Const cNORMAL = 0
Const cSCREEN_BASE = "SHOT"

Private Sub cmbPort_Click()
    If mbInit Then
        If MSComm1.PortOpen Then MSComm1.PortOpen = False
        InitCOMPort
        SaveRegEntries
    End If
End Sub

Private Sub cmbBaud_Click()
    If mbInit Then
        If MSComm1.PortOpen Then MSComm1.PortOpen = False
        InitCOMPort
        SaveRegEntries
    End If
End Sub

Private Sub cmdARP_Click()
    frmARP.Show
End Sub

Private Sub cmdClear_Click()
    Text1.Text = ""
    msOut = ""
End Sub

Private Sub cmdOpen_Click()
    mnuOpen_Click
End Sub

Private Sub cmdScreen_Click()
    Dim psShot As String
    Dim psFile As String
    Dim plNum As Long
    Dim psLast As String
    
    If mlMode = cNORMAL Then
        cmdScreen.Caption = "Cance&l"
        mlMode = cSCREEN_SHOT
        MSComm1.RThreshold = 0
        Timer1.Enabled = False
    
        Do
            DoEvents
            psShot = psShot & MSComm1.Input
        Loop Until InStr(psShot, "~~START~~") Or mlMode = cNORMAL Or MSComm1.PortOpen = False
        psShot = ""
        MSComm1.InputLen = 320 * 3
        Do
            DoEvents
            psShot = psShot & MSComm1.Input
            txtRecv.Text = Len(psShot) & " bytes"
        Loop Until InStr(psShot, "~~END~~") Or mlMode = cNORMAL
        If mlMode <> cNORMAL Then
            psShot = Left(psShot, Len(psShot) - Len("~~END~~"))
            
            psFile = Dir(msShotDir & "\" & cSCREEN_BASE & "*.bmp")
            Do While Len(psFile) > 0
                psLast = psFile
                psFile = Dir
            Loop
            
            If Len(psLast) = 0 Then
                plNum = 0
            Else
                plNum = Mid(psLast, Len(cSCREEN_BASE) + 1, 4)
            End If
            
            psFile = msShotDir & "\" & cSCREEN_BASE & Format(plNum + 1, "0###")
            
            Open psFile For Binary Access Write As #1
            Put #1, , psShot
            Close #1
            MsgBox "Screenshot finished."
        End If
        MSComm1.InputLen = 1
        MSComm1.RThreshold = 1
    Else
        cmdScreen.Caption = "Screen Sho&t"
        mlMode = cNORMAL
    End If
End Sub

Private Sub cmdSend_Click()
    cmdClear_Click
    msFile = txtFile.Text
    SendFile
End Sub

Private Sub Form_Initialize()
    Me.Caption = cAPPNAME & " " & cVERSION
    mlMode = cNORMAL
    mbInit = True
End Sub

Private Sub Form_Load()
    Dim plResult As Long
    Dim psIP As String
    
    On Error GoTo Handler
    
    plResult = RegCreateKey(HKEY_CURRENT_USER, cREG_KEY, mlHKey)
    If Not plResult Then MsgBox "Could not create registry key!", vbCritical, "Error!"
    
    RegQueryStringValue mlHKey, "DCIP", psIP
    txtIP.Text = psIP
    
    plResult = RegQueryStringValue(mlHKey, "DCPort", psIP)
    If Not plResult Then psIP = cDEF_PORT
    txtPort.Text = psIP
    
    plResult = RegQueryStringValue(mlHKey, "COMPort", psIP)
    If Not plResult Then psIP = "0"
    cmbPort.ListIndex = psIP
    
    plResult = RegQueryStringValue(mlHKey, "Baud", psIP)
    If Not plResult Then psIP = "0"
    cmbBaud.ListIndex = psIP
    
    plResult = RegQueryStringValue(mlHKey, "DCMAC", psIP)
    If plResult Then Shell "ARP.EXE -s " & txtIP.Text & " " & psIP
    
    plResult = RegQueryStringValue(mlHKey, "LastFile", psIP)
    If Not plResult Then psIP = ""
    txtFile.Text = psIP
    msFile = psIP
    
    plResult = RegQueryStringValue(mlHKey, "ShotDir", msShotDir)
    If Not plResult Then msShotDir = ".\"
    txtScreen.Text = msShotDir
      
    InitCOMPort
    
    Timer1.Interval = 100
    Timer1.Enabled = True

    Exit Sub
    
Handler:
    MsgBox Err.Description, vbCritical, "Error!"
End Sub

Private Sub Form_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
    DragDrop Data
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mlMode = cSCREEN_SHOT Then
        MsgBox "Please end your screen capture before quitting.", vbInformation, cAPPNAME
        Cancel = True
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    mlMode = cNORMAL
    Timer1.Enabled = False
    
    SaveRegEntries
    
    MSComm1.RTSEnable = False
    If MSComm1.PortOpen Then MSComm1.PortOpen = False
End Sub

Private Sub Label1_Click()

End Sub

Private Sub mnuAbout_Click()
    frmAbout.Show 1, Me
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuOpen_Click()
    Dim psFile As String
    
    CommonDialog1.Filter = "ELF Binaries (*.elf)|*.elf"
    CommonDialog1.DialogTitle = "Choose your DC program..."
    CommonDialog1.Flags = cdlOFNFileMustExist Or cdlOFNHideReadOnly
    CommonDialog1.ShowOpen
    psFile = CommonDialog1.FileName
    
    If psFile <> "" Then
        txtFile.Text = psFile
        msFile = psFile
    End If
End Sub

Private Sub MSComm1_OnComm()
    Select Case MSComm1.CommEvent
        Case comEvReceive:
            If mlMode = cNORMAL Then
                msOut = msOut & MSComm1.Input
                Timer1.Enabled = True
'                Text1.Text = Text1.Text & MSComm1.Input
 '               Text1.SelStart = Len(Text1.Text)
            ElseIf mlMode = cSCREEN_SHOT Then
            End If
    End Select
End Sub

Private Sub Text1_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
    DragDrop Data
End Sub

Private Sub Timer1_Timer()
    Text1.Text = msOut
    Text1.SelStart = Len(msOut)
    Timer1.Enabled = False
End Sub

Private Sub txtFile_Change()
    SaveRegEntries
End Sub

Private Sub txtIP_Change()
    SaveRegEntries
End Sub

Private Sub txtPort_Change()
    SaveRegEntries
End Sub

Private Sub Winsock1_Connect()
    Dim X() As Byte
    
    Open msFile For Binary Access Read As #1
    ReDim X(LOF(1))
    
    Get #1, , X

    Winsock1.SendData X
    
    Close #1
End Sub

Private Sub Winsock1_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
    MsgBox Description, vbCritical, "Uploader"
    Winsock1.Close
End Sub

Private Sub Winsock1_SendComplete()
    Winsock1.Close
End Sub

Private Sub InitCOMPort()
    Dim psIP As String
    
    On Error GoTo Handler
    
    MSComm1.CommPort = cmbPort.ListIndex + 1
    psIP = cmbBaud.List(cmbBaud.ListIndex)
    MSComm1.Settings = psIP & ",N,8,1"
    MSComm1.RTSEnable = True
    MSComm1.PortOpen = True
    Exit Sub
    
Handler:
    MsgBox Err.Description, vbCritical, "Error!"
End Sub

Sub SaveRegEntries()
    If mbInit Then
        RegSetStringValue mlHKey, "DCIP", txtIP.Text
        RegSetStringValue mlHKey, "DCPort", txtPort.Text
        RegSetStringValue mlHKey, "COMPort", cmbPort.ListIndex
        RegSetStringValue mlHKey, "Baud", cmbBaud.ListIndex
        RegSetStringValue mlHKey, "LastFile", txtFile.Text
        RegSetStringValue mlHKey, "ShotDir", txtScreen.Text
    End If
End Sub

Private Sub DragDrop(Data As DataObject)
    If Data.GetFormat(vbCFFiles) Then
        If Data.Files.Count = 1 And InStr(1, UCase(Data.Files.Item(1)), "ELF") Then
            msFile = Data.Files.Item(1)
            SendFile
        End If
    Else
        MsgBox "Unsupported drop type."
    End If
End Sub

Private Sub SendFile()
    On Error GoTo Handler
    
    If Winsock1.State = sckClosed Then
        If txtIP.Text <> "" And IsNumeric(txtPort.Text) Then
            Winsock1.Connect txtIP.Text, txtPort.Text
        Else
            MsgBox "Please enter the IP address and port to connect to.", vbInformation, "Error"
        End If
    End If
    Exit Sub
    
Handler:
    MsgBox Err.Description, vbCritical, "Error!"
End Sub
