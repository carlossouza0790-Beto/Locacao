VERSION 5.00
Begin VB.Form SplashApresentacao 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4245
   ClientLeft      =   255
   ClientTop       =   1410
   ClientWidth     =   7380
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "Splash_Apresentacao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4245
   ScaleWidth      =   7380
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4290
      Left            =   30
      TabIndex        =   0
      Top             =   -60
      Width           =   7345
      Begin VB.Timer SplashTimer 
         Interval        =   100
         Left            =   1320
         Top             =   1920
      End
      Begin VB.Label LabelLicenca 
         BackStyle       =   0  'Transparent
         Caption         =   "Produto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2040
         TabIndex        =   9
         Top             =   3120
         Width           =   2415
      End
      Begin VB.Label lblWarning 
         BackStyle       =   0  'Transparent
         Caption         =   "internacionais, conforme descrito no comando Sobre..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   1200
         TabIndex        =   8
         Top             =   4040
         Width           =   6135
      End
      Begin VB.Label lblWarning 
         BackStyle       =   0  'Transparent
         Caption         =   "Este programa é protegido por leis de direitos autorais (copyrigth) e tratados"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   1200
         TabIndex        =   7
         Top             =   3860
         Width           =   6135
      End
      Begin VB.Line Line1 
         X1              =   2040
         X2              =   7320
         Y1              =   2400
         Y2              =   2400
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Este produto está licenciado para:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2040
         TabIndex        =   6
         Top             =   2160
         Width           =   4935
      End
      Begin VB.Label Label1 
         BackColor       =   &H00800000&
         Height          =   4215
         Left            =   0
         TabIndex        =   5
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label LabelEmpresa 
         BackStyle       =   0  'Transparent
         Caption         =   "Empresa"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2040
         TabIndex        =   2
         Top             =   2790
         Width           =   2415
      End
      Begin VB.Label lblWarning 
         BackStyle       =   0  'Transparent
         Caption         =   "Copyright(C) 2002-05 Zuardina Consultoria && Projetos.  Todos os direitos reservados."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   1200
         TabIndex        =   1
         Top             =   3660
         Width           =   6135
      End
      Begin VB.Label LabelContato 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contato"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2025
         TabIndex        =   3
         Top             =   2460
         Width           =   675
      End
      Begin VB.Label lblCompanyProduct 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Administrador Completo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   435
         Left            =   2085
         TabIndex        =   4
         Top             =   1545
         Width           =   4245
      End
   End
End
Attribute VB_Name = "SplashApresentacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ReadyToUnload As Boolean
Private TimerExpired As Boolean

Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cX As Long, ByVal cY As Long, ByVal wFlags As Long) As Long
Private Const SWP_NOMOVE = &H2
Private Const SWP_NOSIZE = &H1
Private Const HWND_TOPMOST = -1

Private Sub HideSplash()
        HBSLoc.Enabled = True
        Unload Me
End Sub

Public Sub ReadyToWork()
       ReadyToUnload = True
       If TimerExpired Then HideSplash
End Sub

Public Sub ShowSplash()
         On Error GoTo errShowSplash
         
       SplashTimer.Interval = 3000
       Left = (Screen.Width - Width) / 2
       Top = (Screen.Height - Height) / 2
       SetWindowPos hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE + SWP_NOSIZE
       SplashApresentacao.Show vbModal
       
errShowSplash:
             Exit Sub
End Sub

Private Sub Form_Load()
          LabelContato.Caption = F_ReadINI("C:\Windows\ADMF32.ini", "Company", "Contato")
          LabelEmpresa.Caption = F_ReadINI("C:\Windows\ADMF32.ini", "Company", "Nome")
          LabelLicenca.Caption = "57187589-R33C-C34C-999999999"
          
          Me.ReadyToWork
End Sub

Private Sub SplashTimer_Timer()
        TimerExpired = True
        SplashTimer.Enabled = False
        If ReadyToUnload Then HideSplash
End Sub

