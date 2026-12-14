VERSION 5.00
Begin VB.Form frmHost
   Caption         =   "AppHost"
   ClientHeight    =   4200
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6600
   LinkTopic       =   "Form1"
   ScaleHeight     =   4200
   ScaleWidth      =   6600
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrQuit
      Enabled         =   0   'False
      Interval        =   50
      Left            =   6000
      Top             =   3600
   End
   Begin VB.ListBox lstOut
      Height          =   3180
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   6375
   End
   Begin VB.TextBox txtInput
      Height          =   330
      Left            =   120
      TabIndex        =   0
      Top             =   3480
      Width           =   5655
   End
End
Attribute VB_Name = "frmHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Minimal ROT-drivable host. Replace txtInput/lstOut with the control or form under test.
'Demo behavior: typing text + Enter in txtInput appends it to lstOut.
'The caption doubles as a status channel (labels are windowless, a script cant read them).

Private Const ROT_NAME As String = "vbai.AppHost"   'change per project; client matches by substring

Private rot As New CRemotelyScriptable
Private drv As CDriver

Private Sub Form_Load()
    Dim ok As Boolean, ec As Long, n As Long
    'ORDER MATTERS: the public flag patch only affects instances created AFTER it
    n = rot.makeAllPublic(Me)
    Set drv = New CDriver
    Set drv.host = Me
    ok = rot.RegisterObj(drv, ROT_NAME, 0, ec)
    Me.Caption = "AppHost - ROT " & ROT_NAME & IIf(ok, " registered", " FAILED err=" & ec) & _
                 " patched=" & n & " hr=0x" & Hex$(rot.LastHResult) & " pid=" & GetCurrentProcessId()
End Sub

Private Sub txtInput_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        lstOut.AddItem txtInput.Text
        txtInput.Text = Empty
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    rot.removeAll
    Set drv = Nothing
End Sub

'Unload cant run inside an incoming COM call, so CDriver.Quit just arms this timer
Private Sub tmrQuit_Timer()
    tmrQuit.Enabled = False
    Unload Me
End Sub
