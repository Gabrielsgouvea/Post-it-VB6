VERSION 5.00
Begin VB.Form frmPostit 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   3390
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4125
   LinkTopic       =   "Form1"
   ScaleHeight     =   3390
   ScaleWidth      =   4125
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSalvar 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Height          =   390
      Left            =   -45
      Picture         =   "frmPostit.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   -15
      Width           =   435
   End
   Begin VB.CommandButton cmdSair 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "X"
      Height          =   315
      Left            =   3675
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   450
   End
   Begin VB.TextBox txtPost 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   2835
      Left            =   135
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   405
      Width           =   3840
   End
End
Attribute VB_Name = "frmPostit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
    (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Private Const WM_NCLBUTTONDOWN = &HA1
Private Const HTCAPTION = 2
Private Sub Form_Load()
Show 'Cria um título em nosso post-it
FontSize = 11
Font.Bold = True

CurrentX = 1100: CurrentY = 50
ForeColor = &HFF0000
Print "POST-IT"

CurrentX = 1105: CurrentY = 60
ForeColor = vbBlue
Print "POST-IT"

CurrentX = 1115: CurrentY = 70
ForeColor = vbGreen
Print "POST-IT"

CurrentX = 1120: CurrentY = 70
ForeColor = vbGreen
Print "POST-IT"

CurrentX = 1125: CurrentY = 80
ForeColor = vbGreen
Print "POST-IT"

On Error GoTo err 'Se nao achar o arquivo postit.pst...(cont)
Open App.Path & "\postit.pst" For Input As #1 'Se achar, le o conteudo do arquivo
     txtPost.Text = Input(LOF(1), 1)
Close 1
Exit Sub
err: '(cont)...cria um
     Open App.Path & "\postit.pst" For Output As #1
     Close 1
End Sub
Private Sub cmdSalvar_Click() 'salva o texto em um arquivo postit.pst
Open App.Path & "\postit.pst" For Output As #1
     Print #1, txtPost.Text
Close 1
End Sub

Private Sub cmdSair_Click()
End
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
        ReleaseCapture
        SendMessage hWnd, WM_NCLBUTTONDOWN, HTCAPTION, 0&
    End If
End Sub
