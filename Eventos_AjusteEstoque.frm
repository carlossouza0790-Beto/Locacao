VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosAjusteEstoque 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ajuste de Estoque"
   ClientHeight    =   8130
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   13140
   Icon            =   "Eventos_AjusteEstoque.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8130
   ScaleWidth      =   13140
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      ForeColor       =   &H00808000&
      Height          =   6375
      Left            =   120
      TabIndex        =   10
      Top             =   960
      Width           =   11295
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Height          =   300
         Index           =   1
         Left            =   1680
         Picture         =   "Eventos_AjusteEstoque.frx":3AFA
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   1800
         Width           =   375
      End
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   10440
         TabIndex        =   17
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   2040
         TabIndex        =   16
         Top             =   1800
         Width           =   7455
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   300
         Left            =   2040
         MaxLength       =   50
         TabIndex        =   15
         Top             =   840
         Width           =   7215
      End
      Begin VB.TextBox TxtIDEstoqueAjuste 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   360
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H000000C0&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   3720
         MaxLength       =   20
         TabIndex        =   13
         Top             =   360
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox TxtProduto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   120
         MaxLength       =   18
         TabIndex        =   12
         Top             =   1800
         Width           =   1575
      End
      Begin VB.TextBox txtEstoqueAtual 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9600
         TabIndex        =   11
         ToolTipText     =   "Estoque Atual"
         Top             =   1800
         Width           =   735
      End
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   7440
         TabIndex        =   19
         Top             =   360
         Width           =   1785
         _ExtentX        =   3149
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridEstoque 
         Height          =   3975
         Left            =   0
         TabIndex        =   20
         Top             =   2280
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   7011
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   14737632
         ForeColorSel    =   12582912
         FocusRect       =   2
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin SimpleCombo.Combo CboTipoLancamento 
         Height          =   315
         Left            =   2040
         TabIndex        =   21
         Top             =   1200
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         AutoDropDown    =   0   'False
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   3
         Left            =   10440
         TabIndex        =   29
         Top             =   1560
         Width           =   570
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   2
         Left            =   2040
         TabIndex        =   28
         Top             =   1560
         Width           =   1080
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Peça"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   27
         Top             =   1560
         Width           =   540
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Observação:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   4
         Left            =   720
         TabIndex        =   26
         Top             =   840
         Width           =   1260
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   10
         Left            =   6840
         TabIndex        =   25
         Top             =   360
         Width           =   555
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   0
         Left            =   1200
         TabIndex        =   24
         Top             =   360
         Width           =   750
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Atual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   9
         Left            =   9600
         TabIndex        =   23
         Top             =   1560
         Width           =   540
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Lançamento:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   5
         Left            =   720
         TabIndex        =   22
         Top             =   1320
         Width           =   1290
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   11640
      ScaleHeight     =   5415
      ScaleWidth      =   1335
      TabIndex        =   0
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   840
         TabIndex        =   1
         ToolTipText     =   "Ir para o próximo registro."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":4D6C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   840
         TabIndex        =   2
         ToolTipText     =   "Ir para o último registro."
         Top             =   0
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":4F44
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Pesquisa"
         Top             =   1320
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Pesquisar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":514D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Exclusão do Ajuste de Estoque"
         Top             =   2040
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Excluir    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":5356
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Gravar ou Alterar Ajuste de Estoque"
         Top             =   2760
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Gravar   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":553D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Incluir um novo Ajuste de Estoque"
         Top             =   3480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Incluir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":56C8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Ir para o primeiro registro."
         Top             =   0
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":58AD
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Voltar para o registro anterior."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":5AB9
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "Sair do modulo Ajuste de Estoque"
         Top             =   4200
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Sair      "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_AjusteEstoque.frx":5C93
         BackColor       =   14215660
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   30
      Top             =   0
      Width           =   13140
      _ExtentX        =   23178
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Eventos_AjusteEstoque.frx":5E87
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   11160
      TabIndex        =   31
      Top             =   7560
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   873
      Caption         =   "Reg.:"
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Eventos_AjusteEstoque.frx":5EA3
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   4
      Left            =   0
      TabIndex        =   32
      ToolTipText     =   "Sair do modulo Ajuste de Estoque"
      Top             =   0
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1085
      Caption         =   "Sair      "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Eventos_AjusteEstoque.frx":6055
      BackColor       =   14215660
   End
   Begin VB.Image Image2 
      Height          =   315
      Left            =   120
      Picture         =   "Eventos_AjusteEstoque.frx":6249
      Top             =   7680
      Width           =   5700
   End
End
Attribute VB_Name = "EventosAjusteEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstProdutos As New ADODB.Recordset
Dim rstMovimentacao As New ADODB.Recordset
Dim rstMovimentacaoItens As New ADODB.Recordset
Dim AxSaidas As Integer
Dim axSaidasAjustes As Integer
Dim AxEntradas As Integer
Dim SqlViewProdutos As String
Dim sqlViewMovimentacao  As String
Dim sqlViewMovimentacaoItens As String
Dim FlagEstoque As Boolean
Dim CountLine As Integer

Private Sub SCombos()
    S_Message "Carregando Combo de Clientes..."
        Dim rstCombo As New ADODB.Recordset
        Dim cmdCombo As New ADODB.Command

        Set cmdCombo.ActiveConnection = CnnConexao
            cmdCombo.CommandText = "Pesquisa_TipoLancamento"
        Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
        With rstCombo
             If .RecordCount > 0 Then
                .MoveFirst
                CboTipoLancamento.DataArray = .GetRows(.RecordCount)
                CboTipoLancamento.id = 1
             End If
             .Close
        End With
        Set cmdCombo = Nothing
        Set rstCombo = Nothing
End Sub

Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_FIRST, Me) Then SToLoad
End Sub
Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstMovimentacao
               .Requery
                If .RecordCount > 0 Then
                    Select Case IniRegisterPositioning
                           Case Is = 0
                                If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                SToLoad
                           Case Is = 1
                                If .RecordCount > 0 Then .MoveFirst: .MoveLast
                                SToLoad
                           Case Is = 2
                                SToNew
                    End Select
                Else
                    SToNew
                End If
         End With
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "Ajuste"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String
          
          Let Busca = InputBox("Informe o número da Entrada.", "Busca pelo número da Entrada.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstMovimentacao
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Movimento=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Lançamento de Entrada foi encontrado com o número informado.", _
                                   "Refaça a busca ou chame o relatório e verifique se existe.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é Entrada de Estoque.", _
                       "Busca cancelada..."
         End If
         
        S_EndOFMessage
End Sub


Private Sub SToExclude()
        Dim rstExclueItens As New ADODB.Recordset

        If Trim(TxtIDEstoqueAjuste.Text) = vbNullString Then
           S_ErroBox "Sem Codigo ativo...", _
                     "Para poder excluir é necessário que a Codigo do Ajuste de Estoque esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
        End If

        If MsgBox("Deseja realmente Excluir este Ajuste de Estoque ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                   With rstMovimentacao
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Movimento=" & TxtIDEstoqueAjuste.Text
                        If Not .EOF Then
                          !FlagExclusao = True
                          !LoginExclusao = "teste"
                          !DataExclusao = Date
                          !HoraExclusao = time
                          .Update

                          .Requery

                        End If

                        'Exclui os iten e removimenta o estoque
                        Dim SqlViewExclueItens As String
                        
                        Let SqlViewExclueItens = "Select * From Eventos_MovimentacaoItens " & _
                                                 "Where Eventos_MovimentacaoItens.FlagExclusao=False " & _
                                                 "And Eventos_MovimentacaoItens.ID_Movimento=" & TxtIDEstoqueAjuste.Text
                        rstExclueItens.Open SqlViewExclueItens, CnnConexao, adOpenKeyset, adCmdTable
                                                 
                        With rstExclueItens
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                         'Ajuste de Entrada
                                         If CboTipoLancamento.Text = "ENTRADA" Then
                                                CnnConexao.Execute "Update Cadastro_Peças " & _
                                                                    "Set Entradas = Entradas - " & !quantidade & _
                                                                    " where ID_Peça = " & !ID_Produto
                                         Else 'Ajuste de Saida
                                                CnnConexao.Execute "Update Cadastro_Peças " & _
                                                                    "Set Saidas = Saidas - " & !quantidade & _
                                                                    " where ID_Peça = " & !ID_Produto
                                         End If
                                         !FlagExclusao = True
                                         !LoginExclusao = UsuarioLogado
                                         !DataExclusao = Date
                                         !HoraExclusao = time
                                         .Update

                                         .MoveNext
                                Loop
                             End If
                        End With
                   End With

        SToNew
        MsgBox "Exclusão feita com sucesso...", vbOKOnly, "Exclusão do Movimento"

GoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
            SendKeysA 34, True
        Next
        
        Let CountLine = 0
        For CountLine = 1 To aGrade.Cols - 1
            SendKeys "{LEFT}", True
        Next
        aGrade.Col = 1
End Sub

Private Function F_BuscaNasGrades(argCodigo As String)
        Dim LinhaAtualGrade As Integer
        Dim LinhaAtual As Integer
        Dim ColunaAtual As Integer
        Dim pContadorLoop As Integer

        With MSHFlexGridEstoque
               Let LinhaAtual = .Row
               Let ColunaAtual = .Col

               If LinhaAtual > 1 Then
                  Let LinhaAtualGrade = 1
                  .Col = 1
                  Let pContadorLoop = 0
                  For pContadorLoop = LinhaAtualGrade To .Rows - LinhaAtual
                       .Row = pContadorLoop
                       If .Text = argCodigo Then F_BuscaNasGrades = .Row: Exit Function
                  Next
                  F_BuscaNasGrades = 0
               End If

               Let .Row = LinhaAtual
               Let .Col = ColunaAtual
        End With
End Function

Private Sub SMarcarCelularAtiva(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
        Dim Forloop As Integer
        Dim SimNao As Boolean
        Dim CorAUsar
        Let SimNao = True

        Let CorAUsar = IIf(F_EImpar(Linha), &HE0E0E0, &H80000005)
        For Forloop = 0 To Grade.Cols - 1
            Grade.Col = Forloop
            Grade.CellBackColor = CorAUsar
        Next
        Grade.Col = Coluna: Grade.CellBackColor = RGB(255, 255, 0)
End Sub

Private Sub SGradeTitulo()
        S_Message "Cria o cabecalho..."
                    With MSHFlexGridEstoque
                           .Clear: .Rows = 2: .Cols = 6:  .Row = 0
                           .Col = 0: .Text = "ID": .ColWidth(0) = 0
                           .Col = 1: .Text = "Produto": .ColWidth(1) = 1900
                           .Col = 2: .Text = "Descrição": .ColWidth(2) = 7750
                           .Col = 3: .Text = "Quantidade": .ColWidth(3) = 1500
                           .Col = 4: .ColWidth(4) = 0
                           .Col = 5: .ColWidth(5) = 0
                     End With

        S_EndOFMessage
End Sub

Private Sub SToReport()

End Sub

Private Sub SToLoad()
         Dim rstItens As New ADODB.Recordset
         Dim SqlViewItens As String
         Dim i As Integer

         On Error GoTo GoSToLoad
         SToNew

         If rstMovimentacao.RecordCount = 0 Then GoTo GoSToLoad

         TxtIDEstoqueAjuste.Text = F_Zero(rstMovimentacao!ID_Movimento, 5)
         actData.Text = IIf(IsNull(rstMovimentacao!data), vbNullString, rstMovimentacao!data)
         txtObservacao.Text = IIf(IsNull(rstMovimentacao!Observacao), vbNullString, rstMovimentacao!Observacao)
         CboTipoLancamento.id = IIf(rstMovimentacao!Tipo = "S", 2, 1)
         Let SqlViewItens = "Select * from Eventos_MovimentacaoItens where Eventos_MovimentacaoItens.Id_Movimento = " & TxtIDEstoqueAjuste.Text & " and Eventos_MovimentacaoItens.FlagExclusao = False"
         rstItens.Open SqlViewItens, CnnConexao, adOpenKeyset, adCmdTable
         If rstItens.RecordCount = 0 Then GoTo GoSToLoad
         MSHFlexGridEstoque.Clear
         SGradeTitulo
         rstItens.MoveLast
         rstItens.MoveFirst
         For i = 0 To rstItens.RecordCount - 1
                MSHFlexGridEstoque.Row = MSHFlexGridEstoque.Rows - 1
                MSHFlexGridEstoque.Col = 0: MSHFlexGridEstoque.Text = rstItens!ID_Produto
                MSHFlexGridEstoque.Col = 1: MSHFlexGridEstoque.Text = FDescricaoItem(rstItens!ID_Produto, False)
                MSHFlexGridEstoque.Col = 2: MSHFlexGridEstoque.Text = FDescricaoItem(rstItens!ID_Produto, True)
                MSHFlexGridEstoque.Col = 3: MSHFlexGridEstoque.Text = IIf(IsNull(rstItens!quantidade), 0, rstItens!quantidade)
                MSHFlexGridEstoque.Col = 4: MSHFlexGridEstoque.Text = IIf(IsNull(rstItens!quantidade), 0, rstItens!quantidade)
                MSHFlexGridEstoque.Col = 5: MSHFlexGridEstoque.Text = rstItens!Id_MovimentoItem

                rstItens.MoveNext
                MSHFlexGridEstoque.AddItem vbNullString
          Next

GoSToLoad:
         S_EndOFMessage

End Sub

Private Sub SToSave()
          Dim CountLine As Integer
          Dim axIDmovimentacao As Long
          Dim TipoLancamento As String
          
          'não há itens lancados na grid
          MSHFlexGridEstoque.Row = 1
          MSHFlexGridEstoque.Col = 0
          If MSHFlexGridEstoque.Text = vbNullString Then GoTo GoSToSave
          
          If TxtIDEstoqueAjuste.Text <> vbNullString Then
               S_ErroBox "Ajuste de Estoque não pode ser alterado", _
                        "Exclua o lançamento e lance-o novamente", _
                        "Consistencia de Dados"
               Exit Sub
          End If
          If CboTipoLancamento.id = 0 Then
              S_ErroBox "Não foi informado o tipo de ajuste de estoque.", _
                        "Informe se o ajuste de estoque é Entrada ou Saida", _
                        "Consistencia de Dados"
               Exit Sub
          End If

          If MsgBox("Confirma Lançamento de Ajuste?", _
                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                       "Pedido de Gravação...") = vbNo Then GoTo GoSToSave

          TipoLancamento = IIf(CboTipoLancamento.Text = "ENTRADA", "E", "S")
          S_Message "Gravando Cabeça"
                      If TxtIDEstoqueAjuste.Text = vbNullString Then   'inclusao
                          rstMovimentacao.AddNew
                      End If
                      rstMovimentacao!data = actData.Text
                      rstMovimentacao!ID_Empresa = EmpresaID
                      rstMovimentacao!Tipo = TipoLancamento
                      rstMovimentacao!Observacao = txtObservacao.Text
                      rstMovimentacao!DataCadastro = actData.Text
                      rstMovimentacao!AjusteEstoque = True
                      rstMovimentacao.Update
                      axIDmovimentacao = rstMovimentacao!ID_Movimento

          S_Message "Gravando"
                        Dim QuantAnterior As Integer
                        With MSHFlexGridEstoque
                               For CountLine = 1 To .Rows - 1
                                   Let QuantAnterior = 0

                                    'procura o equipamento
                                    .Row = CountLine
                                    .Col = 0
                                    If Trim(.Text) <> vbNullString Then
                                           'movimentação de itens
                                           If TxtIDEstoqueAjuste.Text = vbNullString Then   'inclusao
                                               rstMovimentacaoItens.AddNew
                                           Else
                                              'alteração
                                              .Col = 3: QuantAnterior = CDbl(.Text)
                                              .Col = 5
                                               rstMovimentacaoItens.Find "ID_MovimentoItem=" & .Text
                                               If Not rstMovimentacaoItens.EOF Then
                                                   rstMovimentacaoItens.AddNew
                                               End If
                                           End If
                                           rstMovimentacaoItens!ID_Movimento = axIDmovimentacao
                                           rstMovimentacaoItens!Tipo = TipoLancamento
                                           rstMovimentacaoItens!data = actData.Text
                                           
                                           .Col = 0
                                           rstMovimentacaoItens!ID_Produto = .Text
                                           .Col = 3
                                           If QuantAnterior > 0 Then
                                               rstMovimentacaoItens!quantidade = CDbl(.Text) + (CDbl(.Text) - QuantAnterior)
                                           Else
                                               rstMovimentacaoItens!quantidade = CDbl(.Text)
                                           End If
                                           
                                           rstMovimentacaoItens!Tipo = TipoLancamento
                                           If Not IsNull(actData.Text) Then rstMovimentacaoItens!DataCadastro = actData.Text
                                           rstMovimentacaoItens.Update

                                          'Peças
                                           .Col = 0
                                          
                                           
                                            'Atualiza o Estoque pela Movimentação
                                           Dim rstEntradas As New ADODB.Recordset
                                           Dim cmdEntradas As New ADODB.Command
                                    
                                           Set cmdEntradas.ActiveConnection = CnnConexao
                                               cmdEntradas.CommandText = "SPReturn_PecaEntradas"
                                           Set rstEntradas = cmdEntradas.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
                                           AxEntradas = 0
                                           With rstEntradas
                                                    If .RecordCount > 0 Then
                                                      .MoveLast: .MoveFirst
                                                      AxEntradas = IIf(Not IsNull(!Entradas), !Entradas, 0)
                                                    End If
                                                    .Close
                                           End With
                                          
                                           Dim rstSaidas As New ADODB.Recordset
                                           Dim cmdSaidas As New ADODB.Command
                          
                                           Set cmdSaidas.ActiveConnection = CnnConexao
                                               cmdSaidas.CommandText = "SPReturn_PecaSaidas"
                                           Set rstSaidas = cmdSaidas.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
                                           AxSaidas = 0
                                           With rstSaidas
                                                If .RecordCount > 0 Then
                                                   .MoveLast: .MoveFirst
                                                   AxSaidas = IIf(Not IsNull(!Saidas), !Saidas, 0)
                                                End If
                                                .Close
                                           End With
                                           
                                           'Saidas Por Ajustes
                                           Set cmdSaidas.ActiveConnection = CnnConexao
                                               cmdSaidas.CommandText = "SPReturn_PecaSaidasAjustes"
                                           Set rstSaidas = cmdSaidas.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
                                           axSaidasAjustes = 0
                                           With rstSaidas
                                               If .RecordCount > 0 Then
                                                  .MoveLast: .MoveFirst
                                                  axSaidasAjustes = IIf(Not IsNull(!SaidasAjustes), !SaidasAjustes, 0)
                                               End If
                                               .Close
                                           End With
                                           AxSaidas = AxSaidas + axSaidasAjustes
                                           
                                           CnnConexao.Execute "Update Cadastro_Peças " & _
                                                              "Set EstoqueEntrada = " & AxEntradas & _
                                                              ", EstoqueSaida = " & AxSaidas & _
                                                              " Where Cadastro_Peças.ID_Peça =" & .TextMatrix(.Row, 0)
                                                              
                                    End If

                               Next
                       End With
                       TxtIDEstoqueAjuste.Text = axIDmovimentacao
                       MsgBox "Ajuste De Estoque Concluido...", vbExclamation, "Atualização com sucesso.                 "
                       SToNew
                       actData.SetFocus
GoSToSave:
             S_EndOFMessage
End Sub

Private Sub SToNew()
        TxtIDEstoqueAjuste.Text = vbNullString
        txtObservacao.Text = vbNullString
        TxtProduto.Text = vbNullString
        actData.SetFocus
        SGradeTitulo
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub ActData_Change()
          LockButton True
End Sub

Private Sub actData_GotFocus()
        actData.SelLength = Len(actData.Text)
        actData.BackColor = IniColorGoFocus
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub actData_LostFocus()
        actData.BackColor = IniColorLostFocus
End Sub

Private Sub butTable_Click(Index As Integer)
      With ToolsSensitiveSearchCadastros
           .PassVarWhoField = "Produtos"
           .PassVarWhoForm = Me.Name
           .Show
        End With

        S_EndOFMessage
End Sub


Private Sub CboTipoLancamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If CboTipoLancamento.id = 0 Then CboTipoLancamento.id = 0
           TxtProduto.SetFocus
        End If
           
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF5: SToSearch
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errCliente

        S_Message "Janela da Eventos - Ajuste de Estoque"
                  Let VersaoWin = "V1.0.0.0 - "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Ajuste de Estoque.", "Ajuste de Estoque", False, True
                  Show
        
        S_Message "Verificando se existe arquivo..."
                        FlagEstoque = F_ResearchTables("Cadastro_Peças")
    
        S_Message "Verificando se existe arquivo..."
                        If Not FlagEstoque Then
                           S_ErroBox "Tabela não existe...", _
                                     "A tabela de Produtos não existe no banco de dados atual...", _
                                     "Verificação de Tabelas..."
                           Exit Sub
                        End If

        S_Message "Estabelecendo conexão com o servidor de dados..."
                        Let SqlViewProdutos = "Select * From  Cadastro_Peças " & _
                                             "Where Cadastro_Peças.FlagExclusao=False"

                        Let sqlViewMovimentacao = "Select * From  Eventos_Movimentacao " & _
                                                  "Where Eventos_Movimentacao.FlagExclusao =False " & _
                                                  " and AjusteEstoque = true"
                        Let sqlViewMovimentacaoItens = "Select * From  Eventos_MovimentacaoItens " & _
                                                       "Where Eventos_MovimentacaoItens.FlagExclusao=False"

        S_Message "Abrindo tabela de Produtos..."
                  rstProdutos.Open SqlViewProdutos, CnnConexao, adOpenKeyset, adCmdTable
                  rstMovimentacao.Open sqlViewMovimentacao, CnnConexao, adOpenKeyset, adCmdTable
                  rstMovimentacaoItens.Open sqlViewMovimentacaoItens, CnnConexao, adOpenKeyset, adCmdTable
                  
        S_Message "Configuração local..."
                        S_LockButton Me, False
                        S_ShotCutKeyBaseboard rstMovimentacao.AbsolutePosition, rstMovimentacao.RecordCount, Me
                       
        S_Message "Titulos da Grade"
                        SGradeTitulo
                        SCombos
                        
                        actData.Text = Date
                        actData.SetFocus

        S_EndOFMessage

errCliente:
          Exit Sub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error Resume Next
        If FlagEstoque Then
           rstMovimentacao.Close
           Set rstMovimentacao = Nothing
           rstMovimentacaoItens.Close
           Set rstMovimentacaoItens = Nothing
           rstProdutos.Close
           Set rstProdutos = Nothing
        End If
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
               Case 6: SToExclude
               Case 5: SToSearch
               Case 4: SToReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
End Sub

Private Sub MSHFlexGridEstoque_Click()
          SMarcarCelularAtiva MSHFlexGridEstoque.Col, MSHFlexGridEstoque.Row, MSHFlexGridEstoque
End Sub

Private Sub MSHFlexGridEstoque_DblClick()
        Dim QuantidadeAtual As Integer
        Dim IDProduto As Integer
        Dim IDItens As Integer
        
        If MSHFlexGridEstoque.Rows - 1 = 1 Then
               S_ErroBox "Você está na última linha", _
                         "Você não poderá excluir a última linha disponivel.", _
                         "Validação da Grade"
               Exit Sub
        End If

        If MsgBox("Deseja Realmente Excluir este Item ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridEstoque

        If Trim(TxtIDEstoqueAjuste.Text) = vbNullString Then
           MSHFlexGridEstoque.RemoveItem MSHFlexGridEstoque.Row
        Else
           With MSHFlexGridEstoque
                .Col = 0: Let IDProduto = .Text
                .Col = 4: Let QuantidadeAtual = .Text
                .Col = 6: Let IDItens = IIf(Trim(.Text) = vbNullString, 0, .Text)

                .Col = 5
                If Trim(.Text) <> vbNullString Then
                    If CboTipoLancamento.Text = "ENTRADA" Then
                            CnnConexao.Execute "Update Cadastro_Peças " & _
                                                "Set EstoqueEntrada = EstoqueEntrada - " & QuantidadeAtual & _
                                                " where ID_Produto = " & IDProduto
                    Else
                            CnnConexao.Execute "Update Cadastro_Peças " & _
                                                "Set EstoqueSaida = EstoqueSaida - " & QuantidadeAtual & _
                                                " where ID_Produto = " & IDProduto
                    End If
                    CnnConexao.Execute "Update Eventos_MovimentacaoItens " & _
                                        "Set Eventos_MovimentacaoItens.FlagExclusao=True, " & _
                                        "Eventos_MovimentacaoItens.LoginExclusao= '" & UsuarioLogado & "'" & _
                                        "Eventos_MovimentacaoItens.DataExclusao=" & Date & _
                                        ", Eventos_MovimentacaoItens.HoraExclusao=#" & Format(Now, "Long Time") & _
                                        "# Where Eventos_MovimentacaoItens.ID_MovimentoItem=" & IDItens
                End If

               .RemoveItem .Row
           End With
        End If

GoMSHFlexGridEstoque:
                    S_EndOFMessage
End Sub

Private Sub MSHFlexGridEstoque_SelChange()

        On Error GoTo ErrorMSHFlexGrid
        Dim rstGridEstoque As New ADODB.Recordset
        Dim SqlViewGridEstoque As String

        MSHFlexGridEstoque.Col = 0
        If Trim(MSHFlexGridEstoque.Text) = vbNullString Then Exit Sub
        If MSHFlexGridEstoque.Text = "ID" Then Exit Sub
         
        SqlViewGridEstoque = "Select * From Cadastro_Peças " & _
                             "Where Cadastro_Peças.FlagExclusao=False " & _
                             "and Cadastro_Peças.ID_Produto=" & MSHFlexGridEstoque.Text
        rstGridEstoque.Open SqlViewGridEstoque, CnnConexao, adOpenKeyset, adCmdTable
        rstGridEstoque.Close
        Set rstGridEstoque = Nothing

        MSHFlexGridEstoque.Col = 1
        
ErrorMSHFlexGrid:
       S_EndOFMessage
End Sub

Private Function FDescricaoItem(ArgDescricao As Integer, ArgTipo As Boolean) As String
        Dim rstProdutos As New ADODB.Recordset
        
        SqlView = "Select ID_Peça, Codigo, Descricao from Cadastro_Peças Where FlagExclusao = False and ID_Peça = " & ArgDescricao
        rstProdutos.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
        
        If rstProdutos.RecordCount = 0 Then FDescricaoItem = "none"
        If ArgTipo Then
           FDescricaoItem = IIf(IsNull(rstProdutos!Descricao), "none", rstProdutos!Descricao)
        Else
           FDescricaoItem = IIf(IsNull(rstProdutos!Codigo), "none", rstProdutos!Codigo)
        End If
        rstProdutos.Close
        Set rstProdutos = Nothing
End Function

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID da Movimentação..."
                       If Trim(txtAutomatico.Text) <> vbNullString Then
                          With rstMovimentacao
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "ID_Movimento=" & txtAutomatico.Text
                                 If Not .EOF Then SToLoad
                          End With
                       End If

        S_EndOFMessage
End Sub

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then CboTipoLancamento.SetFocus
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtProduto_Change()
         TxtProduto.SelLength = TxtProduto.MaxLength
        TxtProduto.BackColor = IniColorGoFocus

End Sub

Private Sub txtProduto_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
                 If rstProdutos.BOF And rstProdutos.EOF Then Exit Sub
                 rstProdutos.MoveLast:  rstProdutos.MoveFirst
                 rstProdutos.Find "Codigo='" & TxtProduto.Text & "'"
                 If Not rstProdutos.EOF Then
                     txtDescricao.Text = IIf(IsNull(rstProdutos!Descricao), "none", rstProdutos!Descricao)
                     txtEstoqueAtual.Text = rstProdutos!EstoqueInicial + rstProdutos!EstoqueEntrada - rstProdutos!EstoqueSaida
                 Else
                     
                    S_ErroBox "Produto não Encontrado", _
                              "Não foi localizado nenhum produto com este código.  Verifique a validade do código...", _
                              "Validação do Produto..."
                              TxtProduto.SelLength = TxtProduto.MaxLength
                    TxtProduto.SetFocus
                    Exit Sub
                End If
                TxtQuantidade.SetFocus
        End If
End Sub

Private Sub TxtQuantidade_GotFocus()
        TxtQuantidade.SelLength = TxtQuantidade.MaxLength
        TxtQuantidade.BackColor = IniColorGoFocus
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
        
        If KeyAscii = vbKeyReturn Then
                If Val(TxtQuantidade.Text) = 0 Then
                   TxtQuantidade.SetFocus
                Else
                     Dim ProdAnt As String
                     Dim Axcont As Integer
                     Dim CelulaAnterior As Integer
                
                    On Error GoTo errSHFlexGridProdutosKeyPress
                
                    With MSHFlexGridEstoque
                            ' preciso verificar se o produto já foi lançado na grid
                             Let CelulaAnterior = .Row
                             ProdAnt = TxtProduto.Text
                             For Axcont = 1 To .Rows - 2
                                .Row = Axcont
                                .Col = 1
                                If .Text = ProdAnt Then
                                      S_ErroBox "Produto já lançado !!!", "Verifique o codigo", "Validação de dados"
                                      TxtProduto.SetFocus
                                      Exit Sub
                                End If
                             Next
                     End With
                     
                     With MSHFlexGridEstoque
                            .Row = .Rows - 1
                            .Col = 0: .Text = rstProdutos!ID_Peça
                            .Col = 1: .Text = rstProdutos!Codigo
                            .Col = 2: .Text = IIf(IsNull(rstProdutos!Descricao), vbNullString, rstProdutos!Descricao)
                            .Col = 3: .Text = IIf(IsNull(TxtQuantidade.Text), 0, TxtQuantidade.Text)
                            .AddItem vbNullString
                            .Row = .Rows - 1
                    End With
                    
                End If
                TxtProduto.Text = vbNullString
                txtDescricao.Text = vbNullString
                TxtQuantidade.Text = vbNullString
                txtEstoqueAtual.Text = vbNullString
                TxtProduto.SetFocus
    ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
    End If
    
errSHFlexGridProdutosKeyPress:
    S_EndOFMessage
End Sub

Private Sub TxtQuantidade_LostFocus()
        TxtQuantidade.BackColor = IniColorLostFocus
End Sub




