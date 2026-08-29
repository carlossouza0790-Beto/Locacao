VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form ToolsCompactaBase 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Compacta Banco de Dados"
   ClientHeight    =   4065
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6330
   Icon            =   "Tools_Compacta.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4065
   ScaleWidth      =   6330
   Begin VB.Frame Frame1 
      Height          =   3375
      Left            =   0
      TabIndex        =   0
      Top             =   600
      Width           =   6255
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   615
         Left            =   360
         Picture         =   "Tools_Compacta.frx":212A
         ScaleHeight     =   615
         ScaleWidth      =   495
         TabIndex        =   5
         Top             =   240
         Width           =   495
      End
      Begin MSComCtl2.Animation AnimationCompacta 
         Height          =   1095
         Left            =   2160
         TabIndex        =   6
         Top             =   1920
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1931
         _Version        =   393216
         FullWidth       =   105
         FullHeight      =   73
      End
      Begin VB.Label Label3 
         Caption         =   "Só depois faça a compactação da base de dados."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   3
         Top             =   1440
         Width           =   5535
      End
      Begin VB.Label Label2 
         Caption         =   "Verifique se o sistema não está sendo usado por outros usuários."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   2
         Top             =   1080
         Width           =   5655
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Atenção "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   495
         Left            =   960
         TabIndex        =   1
         Top             =   240
         Width           =   5055
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   15
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":29F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":2D18
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":303C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":349C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":38FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":4750
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":4BA4
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":4FF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":58DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":5D30
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":84E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":8DC0
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":8F1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":AC28
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Compacta.frx":AD74
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toobotoes 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   6330
      _ExtentX        =   11165
      _ExtentY        =   1058
      ButtonWidth     =   1032
      ButtonHeight    =   1005
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "KeyCompacta"
            Object.ToolTipText     =   "Compactar Base de Dados"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "KeySair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "ToolsCompactaBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'
'Private Sub SCompactDatabase()
'          Dim DatabaseOriginal As String
'          Dim DatabaseTemp As String
'
'          Let DatabaseOriginal = IniPathDataBase
'          Let DatabaseTemp = App.Path & "\Zuardina.mdb"
'
'          'Descobrimos se o Arquivo Temp existe...
'          If Dir$(DatabaseTemp) <> vbNullString Then Kill DatabaseTemp
'
'          'Testando a base aberta
'          'on error GoTo errSCompactDatabase
'          dbDatabase.Close
'          Set dbDatabase = DBEngine.Workspaces(0).OpenDatabase(IniPathDataBase, True)
'
'          'fecha a base
'          dbDatabase.Close
'          Workspaces(0).Close
'          Set dbDatabase = Nothing
'
'          'ativa movi
'          AnimationCompacta.Visible = True
'          AnimationCompacta.Open App.Path & "/Findcomp.avi"
'          AnimationCompacta.Play 10
'
'          'Reparando a base
'          RepairDatabase DatabaseOriginal
'
'          ' compactando a base
'          DBEngine.CompactDatabase DatabaseOriginal, DatabaseTemp
'
'          'Se Arquivo Original existir...
'          If Dir$(DatabaseOriginal) <> vbNullString Then
'             Kill DatabaseOriginal
'             Name DatabaseTemp As DatabaseOriginal
'          End If
'
'          'desativa o movi
'          AnimationCompacta.Stop
'          AnimationCompacta.Visible = False
'
'          MsgBox "Compactação do Banco de Dados executada com sucesso", _
'                     vbOKOnly + vbInformation, _
'                     "Reparação e Compactação"
'
'          Set dbDatabase = DBEngine.Workspaces(0).OpenDatabase(IniPathDataBase)
'          Exit Sub
'
'errSCompactDatabase:
'                 Select Case Err.Number
'                           Case 3420
'                                   Resume Next
'                           Case 3356
'                                  S_ErroBox "Existem usuário conectado com a Base", _
'                                                "Avise o(s) usuário(s) para sair do sistema", _
'                                                "Recuperação e Compactação Interrompida"
'                                  Exit Sub
'                 End Select
'End Sub
'
'Private Sub Form_Load()
'          S_CentralizaWin MDIAlfamar, FerCompactaBase, 800
'          If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'          Show
'
'          S_EndOFMessage
'End Sub
'
'Private Sub Toobotoes_ButtonClick(ByVal Button As MSComctlLib.Button)
'          Select Case Button.Key
'                   Case "KeySair":   Unload FerCompactaBase
'                   Case "KeyCompacta": SCompactDatabase
'          End Select
'          Button.Value = tbrUnpressed
'End Sub
