VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Begin VB.Form FinanceiroControleCheque 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Controle de Cheque"
   ClientHeight    =   5010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9900
   Icon            =   "Financeiro_ControleCheque.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5010
   ScaleWidth      =   9900
   Begin MSComctlLib.ListView ListViewCheques 
      Height          =   3645
      Left            =   -9840
      TabIndex        =   29
      Top             =   960
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   6429
      View            =   3
      LabelEdit       =   1
      Sorted          =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   14737632
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.Frame FrameControleCheque 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   3735
      Left            =   0
      TabIndex        =   15
      Top             =   840
      Width           =   9855
      Begin VB.TextBox txtNroCheque 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   6
         TabIndex        =   0
         Top             =   480
         Width           =   1815
      End
      Begin VB.TextBox txtQuemPassou 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   2
         Top             =   840
         Width           =   5415
      End
      Begin VB.TextBox txtNominalQuem 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   3
         Top             =   1200
         Width           =   5415
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   12
         TabIndex        =   4
         Top             =   1560
         Width           =   1815
      End
      Begin VB.TextBox txtTitulo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   20
         TabIndex        =   6
         Top             =   1920
         Width           =   1815
      End
      Begin VB.TextBox txtBancoCliente 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   7
         Top             =   2280
         Width           =   5415
      End
      Begin VB.TextBox txtBancoCheque 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   8
         Top             =   2640
         Width           =   5415
      End
      Begin VB.TextBox txtObservacao 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   11
         Top             =   3360
         Width           =   5415
      End
      Begin VB.TextBox txtAgencia 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3600
         MaxLength       =   20
         TabIndex        =   9
         Top             =   3000
         Width           =   1815
      End
      Begin VB.TextBox txtNroConta 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   7440
         MaxLength       =   20
         TabIndex        =   10
         Top             =   3000
         Width           =   1575
      End
      Begin VB.TextBox txtIDCheque 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   240
         TabIndex        =   16
         Top             =   1800
         Visible         =   0   'False
         Width           =   735
      End
      Begin rdActiveDate.ActiveDate actPreDatado 
         Height          =   315
         Left            =   7440
         TabIndex        =   5
         Top             =   1560
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FontName        =   "MS Sans Serif"
         FontSize        =   8,25
      End
      Begin rdActiveDate.ActiveDate actDataCheque 
         Height          =   315
         Left            =   7440
         TabIndex        =   1
         Top             =   480
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FontName        =   "MS Sans Serif"
         FontSize        =   8,25
      End
      Begin VB.Image imaEmpresa 
         Height          =   480
         Index           =   1000
         Left            =   120
         Picture         =   "Financeiro_ControleCheque.frx":08CA
         Top             =   240
         Width           =   480
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Número do Cheque:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   1440
         TabIndex        =   28
         Top             =   480
         Width           =   2070
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   1
         Left            =   6900
         TabIndex        =   27
         Top             =   480
         Width           =   480
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Quem passou o cheque ?"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   2
         Left            =   1155
         TabIndex        =   26
         Top             =   840
         Width           =   2295
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nominal a quem ?"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   3
         Left            =   1830
         TabIndex        =   25
         Top             =   1200
         Width           =   1620
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor do cheque:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   4
         Left            =   1920
         TabIndex        =   24
         Top             =   1560
         Width           =   1530
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Pre-datado para:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   5
         Left            =   5850
         TabIndex        =   23
         Top             =   1620
         Width           =   1530
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Título:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   6
         Left            =   2910
         TabIndex        =   22
         Top             =   1920
         Width           =   540
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco do Cliente:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   7
         Left            =   1875
         TabIndex        =   21
         Top             =   2280
         Width           =   1575
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco do Cheque:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   8
         Left            =   1785
         TabIndex        =   20
         Top             =   2640
         Width           =   1665
      End
      Begin VB.Label labCheque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Observação:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   11
         Left            =   2280
         TabIndex        =   19
         Top             =   3360
         Width           =   1170
      End
      Begin VB.Label labCheque 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Agência:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   9
         Left            =   2655
         TabIndex        =   18
         Top             =   3000
         Width           =   795
      End
      Begin VB.Label labCheque 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BackStyle       =   0  'Transparent
         Caption         =   "Número da Conta:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   10
         Left            =   5760
         TabIndex        =   17
         Top             =   3000
         Width           =   1620
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   240
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   14
      Top             =   3600
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSComctlLib.ImageList ImageListClientes 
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
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":1194
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":15E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":1904
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":1C20
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":2074
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":7C98
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":8AEC
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":AC28
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":B07C
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":11324
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":11778
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":11BCC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   1482
      ButtonWidth     =   1508
      ButtonHeight    =   1429
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageListClientes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   16
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeiro"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeiro Registro"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para o Registro anterior."
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Registro"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Registro"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos  [F4]."
            ImageIndex      =   5
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos   [F5]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um cliente"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um cliente"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova entrada de cliente"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Grade"
            Key             =   "keyGrid"
            Object.ToolTipText     =   "Grade para visualizar clientes"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair do Cadastro de Cliente"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   4635
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_ControleCheque.frx":11D34
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos   [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_ControleCheque.frx":12610
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir   [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_ControleCheque.frx":1474C
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar   [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_ControleCheque.frx":14BA8
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para nova entrada  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_ControleCheque.frx":1AE50
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sai do cadastro de Clientes"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Financeiro_ControleCheque.frx":1B2A4
            Object.ToolTipText     =   "  atual. / Quantidade de registro."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FinanceiroControleCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim CountAll As Integer
'
'Dim rstCheques As New ADODB.Recordset
'Dim rstGrid As New ADODB.Recordset
'
'Dim SqlViewCheques As String
'Dim SqlViewGrid As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim LiChequeID As ListItem
'
'Private Sub SSearchIDGrid()
'        Dim Criterio As String
'
'        Let Criterio = "ID_Cheque=" & Trim(Mid((ListViewCheques.SelectedItem.Key), 4, Len(ListViewCheques.SelectedItem.Key) - 3))
'
'        With rstCheques
'                If .RecordCount > 0 Then .MoveLast: .MoveFirst
'                .Find Criterio
'                If Not .EOF Then
'                   ListViewCheques.Visible = False
'                   SToLoad
'               End If
'        End With
'End Sub
'
'Private Sub SToGrid()
'          SListViewCheques
'          With ListViewCheques
'                 .Visible = Not .Visible
'                 If .Visible Then
'                    .SetFocus
'                    SendKeys "{Down}"
'                 Else
'                     txtNroCheque.SetFocus
'                 End If
'          End With
'End Sub
'
'Private Sub SToExit()
'          Unload Me
'End Sub
'
'Private Sub SOpenTable(argForm As String, argView As String, argFlag As Boolean)
'          If argFlag Then rstCheques.Close
'          Set rstCheques = CreateObject("ADODB.RecordSet")
'          Set rstCheques.ActiveConnection = CnnConexao
'          rstCheques.Open SqlViewCheques, , adOpenKeyset, adCmdTable
'End Sub
'
'Private Sub SPosicionamento()
'          With rstCheques
'                 If Not .BOF Or Not .EOF Then
'                    If IniPositioningFirstRegister Then
'                       If .RecordCount > 0 Then .MoveFirst: SToLoad
'                    ElseIf IniPositioningLastRegister Then
'                            If .RecordCount > 0 Then .MoveLast: SToLoad
'                    Else
'                        SToNew
'                   End If
'                 End If
'          End With
'End Sub
'
'Private Sub SListViewCheques()
'        Dim CountForBar As Integer
'        Dim CountCol As Integer
'
'        Let SqlViewGrid = "Select Financeiro_ControleCheques.ID_Cheque, Financeiro_ControleCheques.NroCheque, Financeiro_ControleCheques.Data, Financeiro_ControleCheques.QuemPassou, Financeiro_ControleCheques.Valor, Financeiro_ControleCheques.Titulo " & _
'                                "From Financeiro_ControleCheques " & _
'                                "WHERE (((Financeiro_ControleCheques.FlagExclusao)=False))"
'        rstGrid.Close
'        Set rstGrid = CreateObject("ADODB.RecordSet")
'        Set rstGrid.ActiveConnection = CnnConexao
'        rstGrid.Open SqlViewGrid, , adOpenKeyset, adCmdTable
'
'        S_Message "Cria o cabecalho..."
'                       With ListViewCheques
'                              .ColumnHeaders.Clear
'                              .ListItems.Clear
'                              .ColumnHeaders.Add , , "ID", 0
'                              .ColumnHeaders.Add , , "Nro Cheque", 1500, lvwColumnRight
'                              .ColumnHeaders.Add , , "Data", 1500, lvwColumnRight
'                              .ColumnHeaders.Add , , "Quem Passou", 2000, lvwColumnLeft
'                              .ColumnHeaders.Add , , "Valor", 1500, lvwColumnRight
'                              .ColumnHeaders.Add , , "Título", 3000, lvwColumnLeft
'                       End With
'
'        S_Message "Carga de registro..."
'                        With rstGrid
'                               If .RecordCount > 0 Then .MoveLast: .MoveFirst
'                               Let CountForBar = 0
'                               Do While Not rstGrid.EOF
'                                           Let CountForBar = CountForBar + 1
'                                           Set LiChequeID = ListViewCheques.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
'                                           LiChequeID.SubItems(1) = IIf(IsNull(!NroCheque), vbNullString, !NroCheque)
'                                           LiChequeID.SubItems(2) = IIf(IsNull(!Data), vbNullString, !Data)
'                                           LiChequeID.SubItems(3) = IIf(IsNull(!QuemPassou), vbNullString, !QuemPassou)
'                                           LiChequeID.SubItems(4) = CDbl(IIf(IsNull(!Valor), "0", !Valor))
'                                           LiChequeID.SubItems(5) = IIf(IsNull(!Titulo), vbNullString, !Titulo)
'
'                                           .MoveNext
'                               Loop
'                        End With
'
'                        S_ListViewColor Me, ListViewCheques, PictureBg
'
'        S_EndOFMessage
'End Sub
'
'Private Function FCheques(aField As String) As Boolean
'        Dim Flag As Boolean
'
'        Let Flag = True
'
'        Select Case aField
'               Case "Titulo"
'                    If Trim(txtTitulo.Text) = vbNullString Then
'                       S_ErroBox "Campo Vazio...", _
'                                 "Não foi informado o Título do Pagamento/Recebimento.", _
'                                 "Validação de Campos."
'                       Flag = False
'                    End If
'               Case "Valor"
'                    If Trim(txtNroCheque.Text) = vbNullString Then
'                       S_ErroBox "Campo Vazio...", _
'                                 "Não foi informado o valor do Cheque.", _
'                                 "Validação de Campos."
'                       Flag = False
'                    End If
'               Case "NroCheque"
'                    If Trim(txtNroCheque.Text) = vbNullString Then
'                       S_ErroBox "Campo Vazio...", _
'                                 "Não foi informado o Número do Cheque.  Este campo é de preenchimento obrigatório.", _
'                                 "Validação de Campos."
'                       Flag = False
'                    End If
'               Case "DataCheque"
'                    If Trim(actDataCheque.Text) = vbNullString Then
'                       S_ErroBox "Data Vazia...", _
'                                 "Não foi informada nenhuma data para campo...", _
'                                 "Validação de Campos."
'                       Flag = True
'                    ElseIf Is_Holidays(actDataCheque.Text) Then
'                           S_ErroBox "Feriado...", _
'                                     "A data informada é um feriado...", _
'                                     "Validação de Campos."
'                           Flag = False
'
'                           ' feriado
'                           If IniHolidayAfter Then
'                              actDataCheque.Text = F_NewDate(actDataCheque.Text, "+")
'                           ElseIf IniHolidayBefore Then
'                                  actDataCheque.Text = F_NewDate(actDataCheque.Text, "-")
'                           ElseIf IniHolidayToAccept Then
'                                  Flag = True
'                           End If
'                    ElseIf Is_EndOFWeek(actDataCheque.Text) Then
'                           S_ErroBox "Final de Semana...", _
'                                     "A data informada está num Final de Semana...", _
'                                     "Validação de Campos."
'                           Flag = False
'
'                           ' final de semana
'                           If IniHolidayAfter Then
'                              actDataCheque.Text = F_EndOFWeek(actDataCheque.Text, "+")
'                           ElseIf IniHolidayBefore Then
'                                  actDataCheque.Text = F_EndOFWeek(actDataCheque.Text, "-")
'                           ElseIf IniHolidayToAccept Then
'                                  Flag = True
'                           End If
'                    ElseIf CDate(actDataCheque.Text) < CDate(actDataCheque.Text) Then
'                           S_ErroBox "Data Fora do padrão...", _
'                                     "A data informada está é menor que a data de Lançamento...", _
'                                     "Validação de Campos."
'                            Flag = False
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case aField
'                  Case "Titulo": txtTitulo.SetFocus
'                  Case "Valor": txtValor.SetFocus
'                  Case "NroCheque": txtNroCheque.SetFocus
'                  Case "DataCheqque": actDataCheque.SetFocus
'           End Select
'        End If
'
'        FCheques = Flag
'End Function
'
'Private Sub SToLastRegister()
'         If F_MoveRegister(rstCheques, MOVE_LAST, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'         If F_MoveRegister(rstCheques, MOVE_NEXT, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'         If F_MoveRegister(rstCheques, MOVE_PREVIOUS, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToFirstRegister()
'         If F_MoveRegister(rstCheques, MOVE_FIRST, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SReportPrinter()
''        Select Case SSTabCheques.Tab
''               Case 0: S_Reports "Mov_Cheque.rpt", "Financeiro_ControleCheques"
''               Case 1: S_Reports "Mov_Cartao.rpt", "Financeiro_ControleCartoes"
''        End Select
'End Sub
'
'Private Sub SToSearch()
'        S_EndOFMessage
'End Sub
'
'Private Sub SToExclude()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToExclude
'        End If
'
'        Dim Flag As Boolean
'
'        If Trim(txtIDCheque.Text) = vbNullString Then
'           S_ErroBox "Sem Cheque ativo...", _
'                    "Para poder excluir é necessário que o Cliente esteja ativo em tela.", _
'                    "Exclusão cancelada..."
'           S_EndOFMessage
'           Exit Sub
'        End If
'
'        If MsgBox("Deseja realmente Excluir este Cheque ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Financeiro_ControleCheques", txtIDCheque.Text, "Cheque") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                           SToNew
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SOpenTable "Financeiro_ControleCheques", SqlViewCheques, True
'
'GoSToExclude:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToExclude:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToSave()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToSave
'        End If
'
'        Dim a As Integer
'
'        S_Message "Consistindo dos dados para gravação..."
'                        If Not FCheques("NroCheque") Then GoTo GoSToSave
'                        If Not FCheques("DataCheque") Then GoTo GoSToSave
'                        If Not FCheques("Valor") Then GoTo GoSToSave
'                        If Not FCheques("Titulo") Then GoTo GoSToSave
'
'            S_Message "Gravando..."
'                        With rstCheques
'                              If Trim(txtIDCheque.Text) = vbNullString Then
'                                  .AddNew
'                              Else
'                                  If .RecordCount > 0 Then .MoveLast: .MoveFirst
'                                  .Find "ID_Cheque=" & txtIDCheque.Text
'                                  If Not .EOF Then
'                                     If MsgBox("Cheque já existe, Deseja altera-lo ?", _
'                                        vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
'                                        "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                 Else
'                                     .AddNew
'                                 End If
'                              End If
'
'                             'aba 0
'                             !NroCheque = IIf(Trim(txtNroCheque.Text) = vbNullString, Null, txtNroCheque.Text)
'                             !Data = IIf(Trim(actDataCheque.Text) = vbNullString, Null, actDataCheque.Text)
'                             !QuemPassou = IIf(Trim(txtQuemPassou.Text) = vbNullString, Null, txtQuemPassou.Text)
'                             !NominalQuem = IIf(Trim(txtNominalQuem.Text) = vbNullString, Null, txtNominalQuem.Text)
'                             !Valor = IIf(Trim(txtValor.Text) = vbNullString, Null, txtValor.Text)
'                             !Predatado = IIf(Trim(actPreDatado.Text) = vbNullString, Null, actPreDatado.Text)
'                             !Titulo = IIf(Trim(txtTitulo.Text) = vbNullString, Null, txtTitulo.Text)
'                             !BancoCliente = IIf(Trim(txtBancoCliente.Text) = vbNullString, Null, txtBancoCliente.Text)
'                             !BancoCheque = IIf(Trim(txtBancoCheque.Text) = vbNullString, Null, txtBancoCheque.Text)
'                             !Agencia = IIf(txtAgencia.Text = vbNullString, Null, txtAgencia.Text)
'                             !NroConta = IIf(Trim(txtNroConta.Text) = vbNullString, Null, txtNroConta.Text)
'                             !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
'                             If IsNull(!DataCadastro) Then !DataCadastro = Date
'                             .Update
'                             Rem ***
'                       End With
'                       SListViewCheques
'                       SPosicionamento
'
'GoSToSave:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToSave:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToSave", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToNew()
'        Dim Controles As Control
'
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToNew
'        End If
'
'        S_Message "Limpando campos para novas entradas..."
'                        For Each Controles In Me.Controls
'                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
'                        Next
'                        actDataCheque.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
'                        actPreDatado.Text = vbNullString
'
'                        txtNroCheque.SetFocus
'                        S_ShotCutKey IniToShowShortcutKeyboardKeys, rstCheques.AbsolutePosition, rstCheques.RecordCount, Me
'
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToNew:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToNew", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToLoad()
'           If IniToEnvironmentTratamentoDeErros Then
'              'on error GoTo 0
'           Else
'               'on error GoTo errGoSToLoad
'           End If
'
'        SToNew
'
'        With rstCheques
'                If .BOF Then Exit Sub
'                If .EOF Then Exit Sub
'
'                S_Message "Carregando do informação do banco de dados..."
'                                txtIDCheque.Text = !ID_Cheque
'                                If Not IsNull(!NroCheque) Then txtNroCheque.Text = !NroCheque
'                                If Not IsNull(!Data) Then actDataCheque.Text = !Data
'                                If Not IsNull(!QuemPassou) Then txtQuemPassou.Text = !QuemPassou
'                                If Not IsNull(!NominalQuem) Then txtNominalQuem.Text = !NominalQuem
'                                If Not IsNull(!Valor) Then txtValor.Text = Format(!Valor, cMaskCurrency)
'                                If Not IsNull(!Predatado) Then actPreDatado.Text = !Predatado
'                                If Not IsNull(!Titulo) Then txtTitulo.Text = !Titulo
'                                If Not IsNull(!BancoCliente) Then txtBancoCliente.Text = !BancoCliente
'                                If Not IsNull(!BancoCheque) Then txtBancoCheque.Text = !BancoCheque
'                                If Not IsNull(!Agencia) Then txtAgencia.Text = !Agencia
'                                If Not IsNull(!NroConta) Then txtNroConta.Text = !NroConta
'                                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
'        End With
'
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToLoad:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub actDataCheque_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actDataCheque_GotFocus()
'        actDataCheque.SelLength = Len(actDataCheque.Text)
'        actDataCheque.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub actDataCheque_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FCheques("DataCheque") Then txtQuemPassou.SetFocus
'        End If
'End Sub
'
'Private Sub actDataCheque_LostFocus()
'        actDataCheque.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub actPreDatado_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actPreDatado_GotFocus()
'        actPreDatado.SelLength = Len(actPreDatado.Text)
'        actPreDatado.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub actPreDatado_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtTitulo.SetFocus
'End Sub
'
'Private Sub actPreDatado_LostFocus()
'        actPreDatado.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub Form_KeyPress(KeyAscii As Integer)
'        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
'        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
'        Let lSave = True
'End Sub
'
'Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
'        Select Case KeyCode
'               'Case vbKeyF4: SToReport
'               Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'               Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'               Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'               Case vbKeyF8
'                       If IniToShowGridMain Then ListViewCheques.Visible = False
'                       If StatusBarShotCut.Panels(4).Enabled Then SToNew
'               Case vbKeyF10: If IniToShowGridMain And rstCheques.RecordCount > 0 Then SToGrid
'               Case vbKeyHome: If Shift = 1 Then SToNextRegister
'               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
'               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
'               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
'               Case vbKeyEscape: SToExit
'        End Select
'End Sub
'
'Private Sub Form_Load()
'        ''on error GoTo errCliente
'
'        S_Message "Acionando Janela de Cheques..."
'                        S_CentralizaWin GestaoEmpresarial, Me, 800
'                        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                        Show
'
'        S_Message "Verificando se existe arquivo..."
'                        If Not F_ResearchTables("Financeiro_ControleCheques") Then GoTo GoForm_Load
'
'        S_Message "Estabelecendo conexão com o servidor de dados..."
'                        Let SqlViewCheques = "Select * From Financeiro_ControleCheques Where ((Financeiro_ControleCheques.FlagExclusao)=False)"
'                        Let SqlViewGrid = "Select Financeiro_ControleCheques.ID_Cheque, Financeiro_ControleCheques.NroCheque, Financeiro_ControleCheques.Data, Financeiro_ControleCheques.QuemPassou, Financeiro_ControleCheques.Valor, Financeiro_ControleCheques.Titulo " & _
'                                                "From Financeiro_ControleCheques " & _
'                                                "WHERE (((Financeiro_ControleCheques.FlagExclusao)=False))"
'
'        S_Message "Abrindo Tabela de Cheques..."
'                        Set rstCheques = CreateObject("ADODB.RecordSet")
'                        Set rstCheques.ActiveConnection = CnnConexao
'                        rstCheques.Open SqlViewCheques, , adOpenKeyset, adCmdTable
'        S_Message "Carregando a grade..."
'                        Set rstGrid = CreateObject("ADODB.RecordSet")
'                        Set rstGrid.ActiveConnection = CnnConexao
'                        rstGrid.Open SqlViewGrid, , adOpenKeyset, adCmdTable
'
'        S_Message "Configuraçao local..."
'                        If IniRegisterSuportShortcutKey Then
'                           If Not StatusBarShotCut.Visible Then Me.Height = Me.Height + StatusBarShotCut.Height
'                        Else
'                            Me.Height = Me.Height - StatusBarShotCut.Height
'                        End If
'                        StatusBarShotCut.Visible = IniToShowShortcutKeyboardKeys
'                        S_ShotCutKey IniToShowShortcutKeyboardKeys, rstCheques.AbsolutePosition, rstCheques.RecordCount, Me
'                        Let lSave = False: S_Buttom "IO", lSave, Me
'
'        S_Message "Carregar grade"
'                   If IniToShowGridMain And rstCheques.RecordCount > 0 Then
'                      With ListViewCheques
'                            .Left = FrameControleCheque.Left: .Top = 840: .Width = FrameControleCheque.Width
'                      End With
'                      SListViewCheques
'                   Else
'                        S_Message "Posicionamento de registro..."
'                                        SPosicionamento
'
'                   End If
'
'        S_EndOFMessage
'        Exit Sub
'
'errCliente:
''        Select Case F_Err(Err.Number, Me.Caption, "Load")
''                 Case cErrResumeNext: Resume Next
''                 Case cErrResume: Resume
''                 Case cErrExit: Exit Sub
''                 Case cErrEnd: End
''        End Select
'        S_EndOFMessage
'        Exit Sub
'
'GoForm_Load:
'                S_ErroBox "Tabela não existe...", "A tabela Chequese não existe no banco de dados atual...", "Verificação de Tabelas..."
'
'                S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                S_EndOFMessage
'End Sub
'
'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'        'on error Resume Next
'
'        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
'
'        If IniRegisterRecordAny And lSave Then SToSave
'
'        rstCheques.Close
'        rstGrid.Close
'
'        Set rstCheques = Nothing
'        Set rstGrid = Nothing
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewCheques_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewCheques, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewCheques_DblClick()
'          SSearchIDGrid
'End Sub
'
'Private Sub SSTabCheques_Click(PreviousTab As Integer)
'          Let SqlViewGrid = "SELECT Financeiro_ControleCheques.ID_Cheque, Financeiro_ControleCheques.NroCheque, Financeiro_ControleCheques.Data, Financeiro_ControleCheques.QuemPassou, Financeiro_ControleCheques.Valor, Financeiro_ControleCheques.Titulo " & _
'                                  "From Financeiro_ControleCheques " & _
'                                  "WHERE (((Financeiro_ControleCheques.FlagExclusao)=False))"
'          rstGrid.Close
'          Set rstGrid = CreateObject("ADODB.RecordSet")
'          Set rstGrid.ActiveConnection = CnnConexao
'          rstGrid.Open SqlViewGrid, , adOpenKeyset, adCmdTable
'
'          SListViewCheques
'          S_EndOFMessage
'End Sub
'
'Private Sub ListViewCheques_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then SSearchIDGrid
'End Sub
'
'Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
'        Select Case Button.Key
'               Case "keyExit": SToExit
'               Case "keyNew"
'                       If IniToShowGridMain Then ListViewCheques.Visible = False
'                       SToNew
'               Case "keySave": SToSave
'               Case "keyExclude": SToExclude
'               Case "keySearch": SToSearch
'               'Case "keyReport": SToReport
'               Case "keyLast": SToLastRegister
'               Case "keyNext": SToNextRegister
'               Case "keyPrevious": SToPreviousRegister
'               Case "keyFirst": SToFirstRegister
'        End Select
'End Sub
'
'Private Sub txtagencia_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtagencia_GotFocus()
'        txtAgencia.SelLength = txtAgencia.MaxLength
'        txtAgencia.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtagencia_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtNroConta.SetFocus
'End Sub
'
'Private Sub txtagencia_LostFocus()
'        txtAgencia.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtBancoCheque_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtBancoCheque_GotFocus()
'        txtBancoCheque.SelLength = txtBancoCheque.MaxLength
'        txtBancoCheque.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtBancoCheque_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtAgencia.SetFocus
'End Sub
'
'Private Sub txtBancoCheque_LostFocus()
'        txtBancoCheque.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtBancoCliente_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtBancoCliente_GotFocus()
'        txtBancoCliente.SelLength = txtBancoCliente.MaxLength
'        txtBancoCliente.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtBancoCliente_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtBancoCheque.SetFocus
'End Sub
'
'Private Sub txtBancoCliente_LostFocus()
'        txtBancoCliente.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtNominalQuem_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtNominalQuem_GotFocus()
'        txtNominalQuem.SelLength = txtNominalQuem.MaxLength
'        txtNominalQuem.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtNominalQuem_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtValor.SetFocus
'End Sub
'
'Private Sub txtNominalQuem_LostFocus()
'        txtNominalQuem.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtNroCheque_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtNroCheque_GotFocus()
'        txtNroCheque.SelLength = txtNroCheque.MaxLength
'        txtNroCheque.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtNroCheque_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FCheques("NroCheque") Then
'              With rstCheques
'                     If .RecordCount > 0 Then .MoveFirst
'                     .Find "NroCheque='" & txtNroCheque.Text & "'"
'                     If Not .EOF Then SToLoad
'                     actDataCheque.SetFocus
'              End With
'           End If
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtNroCheque_LostFocus()
'        txtNroCheque.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtNroConta_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtNroConta_GotFocus()
'        txtNroConta.SelLength = txtNroConta.MaxLength
'        txtNroConta.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtNroConta_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
'End Sub
'
'Private Sub txtNroConta_LostFocus()
'        txtNroConta.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtObservacao_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtObservacao_GotFocus()
'        txtObservacao.SelLength = txtObservacao.MaxLength
'        txtObservacao.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If IniRegisterFieldLast Then SToSave
'        End If
'End Sub
'
'Private Sub txtObservacao_LostFocus()
'        txtObservacao.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtQuemPassou_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtQuemPassou_GotFocus()
'        txtQuemPassou.SelLength = txtQuemPassou.MaxLength
'        txtQuemPassou.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtQuemPassou_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtNominalQuem.SetFocus
'End Sub
'
'Private Sub txtQuemPassou_LostFocus()
'        txtQuemPassou.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtTitulo_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtTitulo_GotFocus()
'        txtTitulo.SelLength = txtTitulo.MaxLength
'        txtTitulo.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtTitulo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FCheques("Titulo") Then txtBancoCliente.SetFocus
'        End If
'End Sub
'
'Private Sub txtTitulo_LostFocus()
'        txtTitulo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtValor_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtValor_GotFocus()
'        txtValor.SelLength = txtValor.MaxLength
'        txtValor.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtValor_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FCheques("Valor") Then actPreDatado.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtValor_LostFocus()
'        txtValor.BackColor = IniColorLostFocus
'        txtValor.Text = Format(txtValor.Text, cMaskCurrency)
'End Sub
'
'Private Sub txtValorCartao_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
