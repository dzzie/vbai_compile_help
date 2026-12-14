VERSION 5.00
Begin VB.Form frmHost
   Caption         =   "filterList TestHost"
   ClientHeight    =   7200
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10200
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   10200
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrQuit
      Enabled         =   0   'False
      Interval        =   50
      Left            =   9600
      Top             =   6720
   End
   Begin TestHost.ucFilterList fl
      Height          =   6495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   11456
   End
   Begin VB.Label lblStatus
      Caption         =   "status"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   6840
      Width           =   9375
   End
End
Attribute VB_Name = "frmHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Test host for ucFilterList. Registers a CDriver instance in the ROT so an
'external script (test\fl.ps1) can drive the control and read timing back.

Private Const ROT_NAME As String = "filterList.TestHost"

Private rot As New CRemotelyScriptable
Private drv As CDriver

Private Sub Form_Load()
    Dim ok As Boolean, ec As Long
    Dim mp As Long
    'the public flag patch only affects instances created AFTER it, so patch first
    mp = rot.makeAllPublic(Me)
    Set drv = New CDriver
    Set drv.host = Me
    fl.Automation = True 'no modal popups while being scripted
    ok = rot.RegisterObj(drv, ROT_NAME, 0, ec)
    lblStatus.Caption = "ROT " & ROT_NAME & IIf(ok, " registered", " FAILED err=" & ec) & " makePublic=" & mp & " hr=0x" & Hex$(rot.LastHResult) & "   pid=" & GetCurrentProcessId()
    Me.Caption = "filterList TestHost - " & lblStatus.Caption
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    fl.Move 120, 120, Me.ScaleWidth - 240, Me.ScaleHeight - 600
    lblStatus.Move 120, Me.ScaleHeight - 360, Me.ScaleWidth - 240
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    rot.removeAll
    Set drv = Nothing
End Sub

Private Sub tmrQuit_Timer()
    tmrQuit.Enabled = False
    Unload Me
End Sub
