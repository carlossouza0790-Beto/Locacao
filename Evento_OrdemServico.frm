VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosOrdemServico 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ordem de Serviço"
   ClientHeight    =   7800
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14040
   Icon            =   "Evento_OrdemServico.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   14040
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      Height          =   2895
      Left            =   9600
      TabIndex        =   22
      Top             =   0
      Width           =   2295
      Begin VB.TextBox vrtElaborado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         ForeColor       =   &H00000080&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   23
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   1800
         Width           =   2055
      End
      Begin VB.Label LabelData 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Atual"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   120
         TabIndex        =   27
         ToolTipText     =   "Data atual do orçamento."
         Top             =   960
         Width           =   2070
      End
      Begin VB.Label LabelOrdemServico 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   26
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Ordem Serviço Nº:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   25
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Elaborado:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   13
         Left            =   600
         TabIndex        =   24
         Top             =   1440
         Width           =   1185
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2895
      Left            =   120
      TabIndex        =   9
      Top             =   0
      Width           =   9375
      Begin VB.TextBox txtIDOrdemServico 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   31
         Top             =   120
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         MaxLength       =   80
         TabIndex        =   15
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   1680
         Width           =   7215
      End
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   14
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   1320
         Width           =   7215
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   13
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   960
         Width           =   7215
      End
      Begin VB.TextBox txtContrato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   12
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtDiasContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   4365
         MaxLength       =   20
         TabIndex        =   11
         ToolTipText     =   "Dias para"
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtVencimentoLocacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   7245
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   10
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obs.:"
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
         Left            =   840
         TabIndex        =   21
         Top             =   1680
         Width           =   540
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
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
         Index           =   3
         Left            =   825
         TabIndex        =   20
         Top             =   1320
         Width           =   555
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Index           =   2
         Left            =   615
         TabIndex        =   19
         Top             =   960
         Width           =   765
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   10
         Left            =   420
         TabIndex        =   18
         Top             =   600
         Width           =   960
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Dias:"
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
         Index           =   1
         Left            =   3765
         TabIndex        =   17
         Top             =   600
         Width           =   495
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Vcto. Locação:"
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
         Index           =   19
         Left            =   5685
         TabIndex        =   16
         Top             =   600
         Width           =   1530
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   12120
      ScaleHeight     =   5655
      ScaleWidth      =   1695
      TabIndex        =   0
      Top             =   0
      Width           =   1695
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   1080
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
         Picture         =   "Evento_OrdemServico.frx":030A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   1080
         TabIndex        =   2
         ToolTipText     =   "Ir para a último registro"
         Top             =   120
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
         Picture         =   "Evento_OrdemServico.frx":04E2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   4
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Imprimir a Ordem de Serviço"
         Top             =   1200
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Ordem Serviço"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServico.frx":06EB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   5
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Pesquisa Ordem de Serviço"
         Top             =   2040
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Pesquisa          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServico.frx":08EB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Sair da Ordem de Serviço"
         Top             =   2880
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Sair               "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServico.frx":0AF6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Ir para o primeiro registro"
         Top             =   120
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
         Picture         =   "Evento_OrdemServico.frx":0CEA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   7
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
         Picture         =   "Evento_OrdemServico.frx":0EF6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Enviar  Ordem de Serviço. via e-mail."
         Top             =   5640
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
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
         Picture         =   "Evento_OrdemServico.frx":10D0
         BackColor       =   14215660
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
      Height          =   3855
      Left            =   120
      TabIndex        =   28
      ToolTipText     =   "Equipamentos da Ordem de Serviço"
      Top             =   3240
      Width           =   11820
      _ExtentX        =   20849
      _ExtentY        =   6800
      _Version        =   393216
      FixedCols       =   0
      BackColorFixed  =   8421504
      ForeColorFixed  =   12582912
      BackColorSel    =   16777215
      FocusRect       =   2
      AllowUserResizing=   1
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
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   12000
      TabIndex        =   30
      Top             =   7200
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
      Picture         =   "Evento_OrdemServico.frx":19AA
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Label LabelOrcamento 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Equipamentos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   435
      Index           =   0
      Left            =   0
      TabIndex        =   29
      Top             =   2880
      Width           =   11280
   End
End
Attribute VB_Name = "EventosOrdemServico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstOrdemServico As New ADODB.Recordset
Dim rstOrdemServicoItens As New ADODB.Recordset
Dim cmdOrdemServico As New ADODB.Command
Dim CountFor As Integer

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Ordem de Serviço"
                .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SToLastRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_FIRST, Me) Then SToLoad
End Sub


Private Sub SToLoad()
        Dim CountForBar As Integer
         
        On Error GoTo errGoSToLoad

        SToNew
                    
        With rstOrdemServico
               If .BOF Or .EOF Then
                   S_ErroBox "Arquivo Vazio...", _
                            "A Banco de Dados de Ordem de Serviço está vazio.  Utilize a opção incluir.", _
                            "Navegação em Arquivo..."
                   S_EndOFMessage
                   Exit Sub
                End If
        
                S_Message "Carregando do informação do banco de dados..."
                LabelOrdemServico.Caption = F_Zero(!ID_OrdemServico, 5)
                
                Dim rstCarregarDados As New ADODB.Recordset
                Dim rstCarregarDadosItens As New ADODB.Recordset
                Dim cmdCarregarDados As New ADODB.Command
                Dim cmdCarregarDadosItens As New ADODB.Command
         
                Set cmdCarregarDados.ActiveConnection = CnnConexao
                    cmdCarregarDados.CommandText = "SP_ReturnOrdemServico"
                Set rstCarregarDados = cmdCarregarDados.Execute(, LabelOrdemServico.Caption, adCmdStoredProc)
                With rstCarregarDados
                     If .RecordCount > 0 Then
                         .MoveLast: .MoveFirst
                         If Not IsNull(!Contrato) Then txtContrato.Text = !Contrato
                         If Not IsNull(!DiasContrato) Then txtDiasContrato.Text = !DiasContrato
                         If Not IsNull(!DataVencimentoLocacao) Then txtVencimentoLocacao.Text = !DataVencimentoLocacao
                         If Not IsNull(!DataVencimentoLocacao) Then txtVencimentoLocacao.Text = !DataVencimentoLocacao
                         If Not IsNull(!Cliente) Then txtCliente.Text = !Cliente
                         If Not IsNull(!Obra) Then txtObra.Text = !Obra
                         If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                         If Not IsNull(!Elaborado) Then vrtElaborado = !Elaborado
                      End If
                End With
                
                
               Set cmdCarregarDadosItens.ActiveConnection = CnnConexao
                    cmdCarregarDadosItens.CommandText = "SP_ReturnOrdemServicoItens"
                Set rstCarregarDadosItens = cmdCarregarDadosItens.Execute(, LabelOrdemServico.Caption, adCmdStoredProc)
                With rstCarregarDadosItens
                    STituloGrade
                    If .RecordCount > 0 Then
                            .MoveLast: .MoveFirst
                            Do While Not .EOF
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_OrdemServico
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(!FlagLiberado, "LIBERADO", "EM MANUTENÇÃO")
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!ID_OrdemServicoItem), vbNullString, !ID_OrdemServicoItem)
                                    
                                    MSHFlexGrid.AddItem vbNullString
                                    .MoveNext
                            Loop
                    End If
                 End With
        End With

        
errGoSToLoad:
        S_EndOFMessage
End Sub
Private Sub SLiberarEquipamentos()
        If MsgBox("Confirma Liberação dos Equipamentos Marcados?", _
                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                   "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                          

        With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                  
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                  
                                 CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio Set " & _
                                                    "  FlagManutencao = False " & _
                                                    " Where Patrimonio = '" & .TextMatrix(CountFor, 4) & "'"
                                  
                                 CnnConexao.Execute "Update Eventos_OrdemServicoItens Set " & _
                                                    "  FlagLiberado = true " & _
                                                    " Where ID_OrdemServicoItem = " & .TextMatrix(CountFor, 9)
                          End If
                   End If
               Next
         End With
         MsgBox "Operação concluida com sucesso...", vbExclamation, "Equipamentos Liberados"
         
         
GoSToSave:
         S_EndOFMessage
End Sub
Private Sub SToExit()
        Unload Me
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_CenterFormsSon HBSLoc, Me, 800
        Show
        Me.Top = 60
        S_BackColor Me

        Let SqlView = "Select * From Eventos_OrdemServico " & _
                              "Where FlagExclusao=False  " & _
                              "order by ID_OrdemServico"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstOrdemServico = CreateObject("ADODB.RecordSet")
                  Set rstOrdemServico.ActiveConnection = CnnConexao
                  rstOrdemServico.Open SqlView, , adOpenKeyset, adCmdTable
        STituloGrade
        SToLoad
                
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            SToExit
            Exit Sub
        
errGoForm_Load:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        rstOrdemServico.Close
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
        End Select
End Sub

Private Sub STituloGrade()
            With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 7: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Codigo": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Equipamento": .ColWidth(2) = 5500: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimonio": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Qtde.": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Status": .ColWidth(5) = 2250: .ColAlignment(5) = flexAlignCenterCenter
                       .Col = 6: .ColWidth(6) = 0
                       .Row = 1: .Col = 2
            End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 6: SToExit
                   Case 5: SToSearch
                   Case 4: SToReport
                   Case 3: SToLastRegister
                   Case 2: SToNextRegister
                   Case 1: SToPreviousRegister
                   Case 0: SToFirstRegister
         End Select
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        STituloGrade
        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToReport()
On Error Resume Next
       If LabelOrdemServico.Caption = "00" Then Exit Sub
         
       Sleep 3000
        
       If rstOrdemServico.RecordCount > 0 Then rstOrdemServico.MoveFirst
       rstOrdemServico.Find "ID_OrdemServico = " & LabelOrdemServico.Caption
       If Not rstOrdemServico.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServico.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & LabelOrdemServico.Caption & _
                                                                " and {Eventos_OrdemServicoItens.ID_OrdemServico} = " & LabelOrdemServico.Caption
                        ToolsIimpression.CRViewerRelatorios.Refresh
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing
      Else
                        S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      S_EndOFMessage

End Sub



Private Sub txtIDOrdemServico_Change()
        If txtIDOrdemServico.Text = "" Then Exit Sub
        With rstOrdemServico
             If .RecordCount > 0 Then .MoveFirst
                .Find "ID_OrdemServico='" & txtIDOrdemServico.Text & "'"
                If Not .EOF Then SToLoad
        End With
        txtContrato.SetFocus
End Sub
