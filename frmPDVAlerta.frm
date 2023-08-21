VERSION 5.00
Begin VB.Form MSGAlerta 
   BackColor       =   &H00400000&
   BorderStyle     =   0  'None
   Caption         =   "Alerta"
   ClientHeight    =   2490
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8520
   DrawStyle       =   1  'Dash
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   2490
   ScaleWidth      =   8520
   ShowInTaskbar   =   0   'False
   Begin VB.Label lblMensagem 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   1455
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   8175
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8175
   End
End
Attribute VB_Name = "MSGAlerta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private pTitulo As String
Private pMensagem As String

Public Property Let titulo(ByVal vNewValue As String)
       pTitulo = vNewValue
End Property

Public Property Let Mensagem(ByVal vNewValue As String)
       pMensagem = vNewValue
End Property

Private Sub Form_Load()
        S_CenterFormsSon HBSLoc, MSGAlerta, 800
        lblTitulo.Caption = pTitulo
        lblMensagem.Caption = pMensagem
        
        Call SetWindowPos(Me.hwnd, -1, 0, 0, 0, 0, &H1 Or &H2)
End Sub


