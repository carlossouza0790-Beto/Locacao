VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form VendasGruposESubGrupo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Grupos e Sub-Grupos"
   ClientHeight    =   6300
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9420
   Icon            =   "Vendas_GruposESubGrupo.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6300
   ScaleWidth      =   9420
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   1920
      ScaleHeight     =   315
      ScaleWidth      =   795
      TabIndex        =   25
      Top             =   960
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Height          =   5055
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   9375
      Begin VB.PictureBox PictureCentroCusto 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         DrawStyle       =   1  'Dash
         ForeColor       =   &H80000008&
         Height          =   1335
         Left            =   1560
         ScaleHeight     =   1305
         ScaleWidth      =   6585
         TabIndex        =   18
         Top             =   1680
         Visible         =   0   'False
         Width           =   6615
         Begin VB.CommandButton CommandCentroCusto 
            BackColor       =   &H0000FFFF&
            Caption         =   "Grupo"
            Height          =   735
            Index           =   0
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   480
            Width           =   1815
         End
         Begin VB.CommandButton CommandCentroCusto 
            BackColor       =   &H0000FFFF&
            Caption         =   "SubGrupo"
            Height          =   735
            Index           =   1
            Left            =   2400
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   480
            Width           =   1815
         End
         Begin VB.CommandButton CommandCentroCusto 
            BackColor       =   &H0000FFFF&
            Caption         =   "Cancela"
            Height          =   735
            Index           =   2
            Left            =   4440
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   480
            Width           =   1815
         End
         Begin VB.Label LabelCentroCusto 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            Caption         =   "Escolha entre Grupo e SubGrupo para Exclusão."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   22
            Top             =   120
            Width           =   6135
         End
      End
      Begin VB.Frame FrameCentroCusto 
         Caption         =   "SubGrupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3495
         Index           =   1
         Left            =   3480
         TabIndex        =   15
         Top             =   1440
         Width           =   5775
         Begin MSComctlLib.ListView ListViewSubGrupo 
            Height          =   3135
            Left            =   120
            TabIndex        =   17
            Top             =   240
            Width           =   5535
            _ExtentX        =   9763
            _ExtentY        =   5530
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
            NumItems        =   0
         End
      End
      Begin VB.Frame FrameCentroCusto 
         Caption         =   "Grupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3495
         Index           =   0
         Left            =   120
         TabIndex        =   14
         Top             =   1440
         Width           =   3255
         Begin MSComctlLib.ListView ListViewGrupo 
            Height          =   3135
            Left            =   120
            TabIndex        =   16
            Top             =   240
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   5530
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
      End
      Begin VB.OptionButton OptionCentroCusto 
         Caption         =   "Debito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   7920
         TabIndex        =   13
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton OptionCentroCusto 
         Caption         =   "Crédito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   6600
         TabIndex        =   12
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtAutomatico 
         Height          =   285
         Left            =   0
         TabIndex        =   11
         Top             =   1440
         Visible         =   0   'False
         Width           =   630
      End
      Begin VB.TextBox txtIDSubGrupo 
         Height          =   285
         Left            =   0
         TabIndex        =   10
         Top             =   1080
         Visible         =   0   'False
         Width           =   630
      End
      Begin VB.TextBox txtCodigoSubGrupo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   300
         Left            =   720
         MaxLength       =   20
         TabIndex        =   2
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox txtDescricaoSubGrupo 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   300
         Left            =   3000
         MaxLength       =   40
         TabIndex        =   3
         Top             =   1080
         Width           =   6255
      End
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   3000
         MaxLength       =   40
         TabIndex        =   1
         Top             =   480
         Width           =   6255
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   720
         MaxLength       =   20
         TabIndex        =   0
         Top             =   480
         Width           =   2055
      End
      Begin VB.TextBox txtIDGrupo 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   5
         Top             =   720
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código do SubGrupo:"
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
         Left            =   720
         TabIndex        =   9
         Top             =   840
         Width           =   1950
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição do SubGrupo"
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
         Left            =   3120
         TabIndex        =   8
         Top             =   840
         Width           =   2175
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição da Grupo:"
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
         Left            =   3000
         TabIndex        =   7
         Top             =   240
         Width           =   1860
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Vendas_GruposESubGrupo.frx":08CA
         Top             =   240
         Width           =   480
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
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
         Left            =   720
         TabIndex        =   6
         Top             =   240
         Width           =   825
      End
   End
   Begin MSComctlLib.ImageList imaTree 
      Left            =   0
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":1194
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":11F2
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageListIcones 
      Left            =   8400
      Top             =   360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":1250
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":16A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":19C0
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":1CDC
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":2130
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":7D54
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":8BA8
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":ACE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":B138
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_GruposESubGrupo.frx":113E0
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   810
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   9420
      _ExtentX        =   16616
      _ExtentY        =   1429
      ButtonWidth     =   1402
      ButtonHeight    =   1376
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageListIcones"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeiro"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeiro Grupo e/ou SubGrupo.  [Page Up]"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para o Grupo e/ou SubGrupo anterior. [Home]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Grupo e/ou SubGrupo. [End]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Grupo e/ou SubGrupo. [Page Down]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos Grupos e/ou SubGrupos. [F4]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Grupos e/ou SubGrupos. [F5]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um Grupo e/ou SubGrupo. [F6]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Grupo e/ou SubGrupo.  [F7]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Grupo e/ou SubGrupo.  [F8]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) de Grupo e/ou SubGrupo.  [ESC]"
            ImageIndex      =   10
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   24
      Top             =   5925
      Width           =   9420
      _ExtentX        =   16616
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_GruposESubGrupo.frx":11834
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Grupos e/ou SubGrupos.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_GruposESubGrupo.frx":12110
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Grupo e/ou SubGrupo.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_GruposESubGrupo.frx":1424C
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Grupo e/ou SubGrupo.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_GruposESubGrupo.frx":146A8
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para um novo Grupos e/ou SubGrupo.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Vendas_GruposESubGrupo.frx":1A950
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Grupos e/ou SubGrupos.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Vendas_GruposESubGrupo.frx":1ADA4
            Object.ToolTipText     =   "Grupo e/ou SubGrupo atual. / Quantidade de Grupos e/ou SubGrupos."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "VendasGruposESubGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstGrupo As New ADODB.Recordset
Dim rstSubGrupo As New ADODB.Recordset
Dim rstConsulta As New ADODB.Recordset

Dim SqlViewGrupo As String
Dim SqlViewSubGrupo As String
Dim SqlViewConsulta As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim Nos As Node
Dim xGrupo As String
Dim LiGrupoID As ListItem
Dim LiSubGrupoID As ListItem

Private Sub FindGroupSubGroup(argItem As Integer)
        Dim sIDGrupo As Integer
        Dim Criterio As String
        
        Let Criterio = "ID_Grupo=" & argItem
        
        If rstGrupo.RecordCount > 0 Then rstGrupo.MoveFirst
        rstGrupo.Find Criterio
        If Not rstGrupo.EOF Then SToLoad argItem, "Grupo"
        'If Not rstGrupo.EOF Then SToLoad Trim(Mid$((ListViewGrupo.SelectedItem.Key), 4, Len(ListViewGrupo.SelectedItem.Key) - 3)), "Grupo"
        
        Rem *** PROCURA O SUB GRUPO E SET UMA VIEW PARA CARREGA LIST VIEW DO SUB GRUPO ***
        Let sIDGrupo = Trim(Mid$((ListViewGrupo.SelectedItem.Key), 4, Len(ListViewGrupo.SelectedItem.Key) - 3))
        
        Let SqlViewSubGrupo = "SELECT * " & _
                              "From Cadastro_SubGrupos " & _
                              "Where (((Cadastro_SubGrupos.ID_Grupo)=" & sIDGrupo & _
                              ") And ((Cadastro_SubGrupos.FlagExclusao) = False)) " & _
                              "ORDER BY Cadastro_SubGrupos.Codigo"
                              
        rstSubGrupo.Close
        rstSubGrupo.Open SqlViewSubGrupo, CnnConexao, adOpenKeyset, adCmdTable
        SListViewSubGrupo
        Rem ******************************************************************************
End Sub

Private Sub SOpenTable(argForm As String, argView As String, argFlag As Boolean)
          ''on error GoTo ErrSOpenTabe
          
          Select Case argForm
                   Case "SubGrupo"
                           If argFlag Then rstSubGrupo.Close
                           Set rstSubGrupo = CreateObject("ADODB.RecordSet")
                           Set rstSubGrupo.ActiveConnection = CnnConexao
                           rstSubGrupo.Open SqlViewSubGrupo, CnnConexao, adOpenKeyset, adCmdTable
                   Case "Grupo"
                           Set rstGrupo = CreateObject("ADODB.RecordSet")
                           Set rstGrupo.ActiveConnection = CnnConexao
                           If argFlag Then rstGrupo.Close
                           rstGrupo.Open SqlViewGrupo, CnnConexao, adOpenKeyset, adCmdTable
          End Select
          
ErrSOpenTabel:
                  'Select Case F_Err(Err.Number)
                 '          Case cErrResumeNext: Resume Next
                '           Case cErrResume: Resume
               '            Case cErrExit:  Exit Sub
              '             Case cErrEnd: End
             '     End Select
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToReport()
          ReDim pToReportOption(0 To 1, 0 To 1)
          pToReportOption(0, 0) = "Grupo": pToReportOption(0, 1) = 2
          pToReportOption(1, 0) = "SubGrupo": pToReportOption(1, 1) = 2
          S_Reports "Lis_GrupoSubGrupo", "Cadastro_GrupoSubGrupo", cOpcaoInDireta, IIf(Trim(txtIDGrupo.Text) = vbNullString, 0, txtIDGrupo.Text)
End Sub

Private Sub SListViewGrupo()
        Dim CountForBar As Integer
        
        S_Message "Cria o cabecalho..."
                  With ListViewGrupo
                       .ColumnHeaders.Clear
                       .ListItems.Clear
                       .ColumnHeaders.Add , , "ID", 0
                       .ColumnHeaders.Add , , "Código", 800, lvwColumnRight
                       .ColumnHeaders.Add , , "Grupo", 2000, lvwColumnLeft
                       .SortKey = 1
                  End With
          
                  If rstGrupo.RecordCount = 0 Then
                     S_EndOFMessage
                     Exit Sub
                  End If
        
                  S_Message "Carga de registro..."
                           If rstGrupo.RecordCount > 0 Then rstGrupo.MoveFirst
                           Do While Not rstGrupo.EOF
                                    Let CountForBar = CountForBar + 1
                                    Set LiGrupoID = ListViewGrupo.ListItems.Add(, "ID" & Str(rstGrupo!ID_Grupo), rstGrupo!ID_Grupo)
                                    LiGrupoID.SubItems(1) = IIf(IsNull(rstGrupo!Codigo), vbNullString, rstGrupo!Codigo)
                                    LiGrupoID.SubItems(2) = IIf(IsNull(rstGrupo!Descricao), vbNullString, rstGrupo!Descricao)
                                    
                                    rstGrupo.MoveNext
                           Loop
                           
                  S_ListViewColor Me, ListViewGrupo, PictureBg
        S_EndOFMessage
End Sub

Private Sub SListViewSubGrupo()
        Dim CountForBar As Integer
        
        S_Message "Cria o cabecalho..."
                  With ListViewSubGrupo
                       .ColumnHeaders.Clear
                       .ListItems.Clear
                       .ColumnHeaders.Add , , "ID", 0
                       .ColumnHeaders.Add , , "Código", 800, lvwColumnRight
                       .ColumnHeaders.Add , , "SubGrupo", 4000, lvwColumnLeft
                       .SortKey = 1
                  End With
                  
                  If rstSubGrupo.RecordCount = 0 Then
                     S_EndOFMessage
                     Exit Sub
                  End If
        
                  S_Message "Carga de registro..."
                            If rstSubGrupo.RecordCount > 0 Then rstSubGrupo.MoveFirst
                            Do While Not rstSubGrupo.EOF
                                     Let CountForBar = CountForBar + 1
                                     Set LiSubGrupoID = ListViewSubGrupo.ListItems.Add(, "ID" & Str(rstSubGrupo!ID_SubGrupo), rstSubGrupo!ID_SubGrupo)
                                     LiSubGrupoID.SubItems(1) = IIf(IsNull(rstSubGrupo!Codigo), vbNullString, rstSubGrupo!Codigo)
                                     LiSubGrupoID.SubItems(2) = IIf(IsNull(rstSubGrupo!SubGrupo), vbNullString, rstSubGrupo!SubGrupo)
                                     
                                    rstSubGrupo.MoveNext
                            Loop
                            
        S_ListViewColor Me, ListViewSubGrupo, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToNew(aTipo As String)
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                        Select Case aTipo
                               Case "Grupo"
                                    txtCodigo.Text = vbNullString
                                    txtDescricao.Text = vbNullString
                                    txtIDGrupo.Text = vbNullString
                                    
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtDescricaoSubGrupo.Text = vbNullString
                                    txtIDSubGrupo.Text = vbNullString
                                    OptionCentroCusto(1).Value = 1
                                    
                                    txtCodigo.SetFocus
                                    
                                    Let lSave = False: S_Buttom "IO", lSave, Me
                                    S_ShotCutKey IniToShowBarOfShortcut, rstGrupo.AbsolutePosition, rstGrupo.RecordCount, Me
                               Case "SubGrupo"
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtDescricaoSubGrupo.Text = vbNullString
                                    txtIDSubGrupo.Text = vbNullString
                                    
                                    txtCodigoSubGrupo.SetFocus
                                    S_ShotCutKey IniToShowBarOfShortcut, rstSubGrupo.AbsolutePosition, rstSubGrupo.RecordCount, Me
                        End Select
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToSave(aTipo As String)
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
        Select Case aTipo
               Case "SubGrupo"
                    If Not FGrupo("CodigoSub") Then Exit Sub
                    
                    S_Message "Gravando..."
                                   With rstSubGrupo
                                          If Trim(txtIDSubGrupo.Text) = vbNullString Then
                                              .AddNew
                                          Else
                                              If .RecordCount > 0 Then .MoveFirst
                                              .Find "ID_SubGrupo=" & txtIDSubGrupo.Text
                                              If Not .EOF Then
                                                 If MsgBox("SUB GRUPO já existe, Deseja altera-lo ?", _
                                                               vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                                               "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                              End If
                                          End If
                    
                                          !ID_Grupo = txtIDGrupo.Text
                                          !Codigo = txtCodigoSubGrupo.Text
                                          !SubGrupo = txtDescricaoSubGrupo.Text
                                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                                          .Update
                    
                                          .Requery
                                          SListViewSubGrupo
                                  End With
                                  SToNew "SubGrupo"
               Case "Grupo"
                    If Not FGrupo("Grupo") Then Exit Sub
                                
                    S_Message "Gravando..."
                                   With rstGrupo
                                        If Trim(txtIDGrupo.Text) = vbNullString Then
                                           .AddNew
                                        Else
                                            If .RecordCount > 0 Then .MoveFirst
                                            .Find "ID_Grupo=" & txtIDGrupo.Text
                                            If Not .EOF Then
                                               If MsgBox("GRUPO já existe, Deseja altera-lo ?", _
                                                            vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                                            "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                            End If
                                        End If
                    
                                        !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                                        !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                                        !Tipo = OptionCentroCusto(0).Value
                                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                                        
                                        .Update
                                
                                        'atualiza o ID
                                        txtIDGrupo.Text = !ID_Grupo
                                        
                                        .Requery
                                  End With
                                  SListViewGrupo
        End Select
        
GoSToSave:
        Let lSave = False: S_Buttom "IO", lSave, Me
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToFirstRegister()
         If F_MoveRegister(rstGrupo, MOVE_FIRST, Me) Then SToLoad rstGrupo!ID_Grupo, "Grupo"
End Sub

Private Sub SToPreviousRegister()
         If F_MoveRegister(rstGrupo, MOVE_PREVIOUS, Me) Then SToLoad rstGrupo!ID_Grupo, "Grupo"
End Sub

Private Sub SToNextRegister()
         If F_MoveRegister(rstGrupo, MOVE_NEXT, Me) Then SToLoad rstGrupo!ID_Grupo, "Grupo"
End Sub

Private Sub SToLastRegister()
         If F_MoveRegister(rstGrupo, MOVE_LAST, Me) Then SToLoad rstGrupo!ID_Grupo, "Grupo"
End Sub

Private Sub SToSearch()
          pToSearchGenerality(1) = "Cadastro_Grupos"
          pToSearchGenerality(2) = Me.Name
          pToSearchGenerality(3) = "Yes"
        
          ToolsSearch.Show
          
          S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToExclude
        End If

        PictureCentroCusto.Top = (Me.Height - PictureCentroCusto.Height) / 2
        PictureCentroCusto.Left = (Me.Width - PictureCentroCusto.Width) / 2
        PictureCentroCusto.Visible = True

        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToLoad(aID As Integer, aTipo As String)
           If IniToEnvironmentTratamentoDeErros Then
              'on error GoTo 0
           Else
               'on error GoTo errGoSToLoad
           End If

        S_Message "Iniciliando carga do Grupo/SubGrupo"
                        Select Case aTipo
                               Case "Grupo"
                                       With rstGrupo
                                              txtIDGrupo.Text = !ID_Grupo
                                              If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                                              If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
                                              If !Tipo Then
                                                 OptionCentroCusto(0).Value = True
                                              Else
                                                 OptionCentroCusto(1).Value = True
                                              End If
                                                   
                                              FrameCentroCusto(1).Caption = "Grupo: " & !Descricao & "/SubGrupos:"
                                              S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
                                      End With
                               Case "SubGrupo"
                                      With rstSubGrupo
                                            txtIDSubGrupo.Text = !ID_SubGrupo
                                            txtCodigoSubGrupo.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                            txtDescricaoSubGrupo.Text = IIf(IsNull(!SubGrupo), vbNullString, !SubGrupo)
                                            
                                            S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
                                      End With
                        End Select
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Function FGrupo(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistência dos dados..."
        Select Case Aba
               Case "Codigo"
                    If Trim(txtCodigo.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Código não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
               Case "CodigoSub"
                    If Trim(txtCodigoSubGrupo.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Código não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                    If Len(txtCodigoSubGrupo.Text) > 2 Then txtCodigoSubGrupo.Text = Format(F_OnlyNumbers(txtCodigoSubGrupo.Text), "@.@@")
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Descrição não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
              Case "DescricaoSub"
                    If Trim(txtDescricaoSubGrupo.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Descrição não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Codigo": txtCodigo.SetFocus
                  Case "CodigoSub": txtCodigoSubGrupo.SetFocus
                  Case "Descricao": txtDescricao.SetFocus
                  Case "DescricaoSub": txtDescricaoSubGrupo.SetFocus
           End Select
        End If
        
        FGrupo = Flag
        S_EndOFMessage
End Function

Private Sub CommandCentroCusto_Click(Index As Integer)
        Select Case Index
               Case 2
                    PictureCentroCusto.Visible = False
               Case 1
                    If Trim(txtIDSubGrupo.Text) = vbNullString Then
                       S_ErroBox "Sem Grupo ativa...", _
                                 "Para poder excluir é necessário que a Grupo esteja ativo em tela.", _
                                 "Exclusão cancelada..."
                       GoTo GoCommandCentroCusto
                    End If
        
                    S_Message "Excluindo registro..."
                                    If F_ExcludeRegister("Cadastro_SubGrupos", txtIDSubGrupo.Text, "SubGrupo") Then
                                       MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                                       SToNew "SubGrupo"
                                    Else
                                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                                    End If
                                    SOpenTable "SubGrupo", SqlViewSubGrupo, True
                                    SListViewSubGrupo
                                    SToNew "Grupo"
               Case 0
                    If Trim(txtIDGrupo.Text) = vbNullString Then
                       S_ErroBox "Sem Grupo ativo...", _
                                 "Para poder excluir é necessário que o Grupo esteja ativo em tela.", _
                                 "Exclusão cancelada..."
                       GoTo GoCommandCentroCusto
                    End If
                                
                    If MsgBox("Deseja realmente Excluir este Grupo ?", _
                              vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                              "Pedido de Exclusão...") = vbNo Then Exit Sub
                                
                    S_Message "Excluindo registro..."
                                    If F_ExcludeRegister("Cadastro_Grupos", txtIDGrupo.Text, "Grupo") Then
                                       MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                                       SToNew "Grupo"
                                    Else
                                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                                    End If
                                    SOpenTable "Grupo", SqlViewGrupo, True
                                    SListViewGrupo
                                    SListViewSubGrupo
                                    SToNew "Grupo"
        End Select
        
GoCommandCentroCusto:
        PictureCentroCusto.Visible = False
        S_EndOFMessage
End Sub

Private Sub CommandCentroCusto_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        Dim a As Integer
        
        For a = 0 To CommandCentroCusto.Count - 1
            CommandCentroCusto(a).BackColor = &HFFFF&
        Next
        CommandCentroCusto(Index).BackColor = &HC0FFFF
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF4: SToReport
                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave "Grupo"
                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew "Grupo"
                  Case vbKeyEscape: SToExit
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        S_Message "Acionando Janela da Tabela de Grupo..."
                    S_CenterFormsSon GestaoEmpresarial, Me, 800
                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                    Show
        
        S_Message "Verificando se existe arquivo..."
                    lResearchTables = F_ResearchTables("Cadastro_Grupos")
                    If Not lResearchTables Then
                       S_ErroBox "Tabela não existe...", _
                                 "A tabela Grupo não existe no banco de dados atual...", _
                                 "Verificação de Tabelas..."
                       S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
                       Exit Sub
                    End If
        
        S_Message "Estabelecendo conexâo com o Servidor de Dados"
                        Let SqlViewSubGrupo = "Select * " & _
                                                       "From Cadastro_SubGrupos " & _
                                                       "Where ((Cadastro_SubGrupos.FlagExclusao)=False) " & _
                                                       "Order by Cadastro_SubGrupos.SubGrupo"
                        Let SqlViewGrupo = "Select * " & _
                                                  "From Cadastro_Grupos " & _
                                                  "Where ((Cadastro_Grupos.FlagExclusao)=False) " & _
                                                  "Order by Cadastro_Grupos.Descricao"
                        Let SqlViewConsulta = "Select Cadastro_Grupos.ID_Grupo, Cadastro_Grupos.Descricao " & _
                                                      "From Cadastro_Grupos " & _
                                                      "Where ((Cadastro_Grupos.FlagExclusao)=False) " & _
                                                      "Order by Cadastro_Grupos.Descricao"

        S_Message "Abrindo tabela de Sub Grupo"
                  Set rstSubGrupo = CreateObject("ADODB.RecordSet")
                  Set rstSubGrupo.ActiveConnection = CnnConexao
                  rstSubGrupo.Open SqlViewSubGrupo, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela de Grupo"
                  Set rstGrupo = CreateObject("ADODB.RecordSet")
                  Set rstGrupo.ActiveConnection = CnnConexao
                  rstGrupo.Open SqlViewGrupo, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela Para Consultas"
                  Set rstConsulta = CreateObject("ADODB.RecordSet")
                  Set rstConsulta.ActiveConnection = CnnConexao
                  rstConsulta.Open SqlViewConsulta, CnnConexao, adOpenKeyset, adCmdTable
        
        S_Message "Configuraçao local..."
                    Let lSave = False: S_Buttom "IO", lSave, Me
                    S_ShotCutKey IniToShowBarOfShortcut, rstGrupo.AbsolutePosition, rstGrupo.RecordCount, Me
                    Let pRecordCountActual = rstGrupo.RecordCount
        
        SListViewGrupo
        
        S_EndOFMessage
        Exit Sub
        
errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        'on error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If lResearchTables Then
            rstGrupo.Close
            Set rstGrupo = Nothing
            rstSubGrupo.Close
            Set rstSubGrupo = Nothing
            rstConsulta.Close
        End If
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\mdiGestaoEmpresarial.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewGrupo_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewGrupo, ColumnHeader.Index - 1
End Sub

Private Sub ListViewGrupo_Click()
          FindGroupSubGroup Trim(Mid$((ListViewGrupo.SelectedItem.Key), 4, Len(ListViewGrupo.SelectedItem.Key) - 3))
End Sub

Private Sub ListViewSubGrupo_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewSubGrupo, ColumnHeader.Index - 1
End Sub

Private Sub ListViewSubGrupo_DblClick()
        Dim Criterio As String
        
        Let Criterio = "ID_SubGrupo=" & Trim(Mid$((ListViewSubGrupo.SelectedItem.Key), 4, Len(ListViewSubGrupo.SelectedItem.Key) - 3))
        
        If rstSubGrupo.RecordCount > 0 Then rstSubGrupo.MoveFirst
        rstSubGrupo.Find Criterio
        If Not rstSubGrupo.EOF Then SToLoad Trim(Mid$((ListViewSubGrupo.SelectedItem.Key), 4, Len(ListViewSubGrupo.SelectedItem.Key) - 3)), "SubGrupo"
End Sub

Private Sub OptionCentroCusto_Click(Index As Integer)
        OptionCentroCusto(0).FontBold = False
        OptionCentroCusto(1).FontBold = False
        OptionCentroCusto(Index).FontBold = OptionCentroCusto(Index).Value
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew "Grupo"
               Case "keySave": SToSave "Grupo"
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch
               Case "keyReport": SToReport
               Case "keyLast": SToLastRegister
               Case "keyNext": SToNextRegister
               Case "keyPrevious": SToPreviousRegister
               Case "keyFirst": SToFirstRegister
        End Select
End Sub

Private Sub txtAutomatico_Change()
          If Trim(txtAutomatico.Text) <> vbNullString Then FindGroupSubGroup txtAutomatico.Text
End Sub

Private Sub txtCodigoSubGrupo_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtCodigoSubGrupo_GotFocus()
        txtCodigoSubGrupo.SelLength = txtCodigoSubGrupo.MaxLength
        txtCodigoSubGrupo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigoSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FGrupo("CodigoSub") Then
               With rstSubGrupo
                      If .RecordCount > 0 Then .MoveFirst
                      .Filter = "ID_Grupo=" & txtIDGrupo.Text & " and Codigo='" & txtCodigoSubGrupo.Text & "'"
                      If .RecordCount > 0 Then SToLoad rstSubGrupo!ID_SubGrupo, "SubGrupo"
                      .Filter = vbNullString
'                      .Find "ID_Grupo=" & txtIDGrupo.Text & " and Codigo='" & txtCodigoSubGrupo.Text & "'"
'                      If Not .EOF Then SToLoad rstSubGrupo!ID_SubGrupo, "SubGrupo"
               End With
               txtDescricaoSubGrupo.SetFocus
            End If
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = "Tabela de Centro Custo: " & txtCodigo.Text & " - " & txtDescricao.Text
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtCodigo_GotFocus()
        txtCodigo.SelLength = txtCodigo.MaxLength
        txtCodigo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FGrupo("Codigo") Then
               If rstGrupo.RecordCount > 0 Then rstGrupo.MoveFirst
               rstGrupo.Find "Codigo='" & txtCodigo.Text & "'"
               If Not rstGrupo.EOF Then SToLoad rstGrupo!ID_Grupo, "Grupo"
       
               txtDescricao.SetFocus
            End If
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
        txtCodigoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
        txtDescricaoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
End Sub

Private Sub txtCodigo_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
        txtCodigoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
        txtDescricaoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
End Sub

Private Sub txtDescricao_GotFocus()
        txtDescricao.SelLength = txtDescricao.MaxLength
        txtDescricao.BackColor = IniColorGoFocus
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FGrupo("Descricao") Then
              SToSave "Grupo"
              If txtCodigoSubGrupo.Enabled Then txtCodigoSubGrupo.SetFocus
           End If
        End If
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricaoSubGrupo_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricaoSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FGrupo("DescricaoSub") Then SToSave "SubGrupo"
        End If
End Sub

Private Sub txtDescricaoSubGrupo_LostFocus()
        txtDescricaoSubGrupo.SelLength = txtDescricaoSubGrupo.MaxLength
        txtDescricaoSubGrupo.BackColor = IniColorLostFocus
End Sub
