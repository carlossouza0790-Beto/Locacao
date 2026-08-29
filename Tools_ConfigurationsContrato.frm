VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsConfigurationsFaturamento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuração do Faturamento"
   ClientHeight    =   8685
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   15540
   Icon            =   "Tools_ConfigurationsContrato.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8685
   ScaleMode       =   0  'User
   ScaleWidth      =   21185.78
   Begin TabDlg.SSTab SSTab1 
      Height          =   7575
      Left            =   0
      TabIndex        =   2
      Top             =   120
      Width           =   15525
      _ExtentX        =   27384
      _ExtentY        =   13361
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      ForeColor       =   8421504
      TabCaption(0)   =   "Faturamento"
      TabPicture(0)   =   "Tools_ConfigurationsContrato.frx":0C9A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Cláusulas do Contrato"
      TabPicture(1)   =   "Tools_ConfigurationsContrato.frx":0CB6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameConfiguracoes(2)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameConfiguracoes 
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
         Height          =   7140
         Index           =   2
         Left            =   -74880
         TabIndex        =   3
         Top             =   340
         Width           =   15375
         Begin VB.TextBox TxtContrato 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   6855
            Left            =   120
            MultiLine       =   -1  'True
            TabIndex        =   4
            Text            =   "Tools_ConfigurationsContrato.frx":0CD2
            Top             =   240
            Width           =   15135
         End
      End
      Begin VB.Frame Frame1 
         Height          =   7095
         Left            =   120
         TabIndex        =   5
         Top             =   340
         Width           =   15255
         Begin VB.Frame Frame4 
            Caption         =   "Sub-Grupo Venda"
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
            Height          =   1095
            Left            =   6600
            TabIndex        =   27
            Top             =   5880
            Width           =   6615
            Begin SimpleCombo.Combo CmbClientePadraoPedidoBalcao 
               Height          =   315
               Left            =   120
               TabIndex        =   28
               ToolTipText     =   "Informe o tipo de ambiente"
               Top             =   480
               Width           =   5295
               _ExtentX        =   9340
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
         End
         Begin VB.Frame Frame3 
            Caption         =   "Nota Fiscal Eletrônica"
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
            Height          =   3495
            Left            =   6600
            TabIndex        =   22
            Top             =   2400
            Width           =   6495
            Begin VB.TextBox txtDadosAdicionaisNota 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   1980
               Left            =   120
               MultiLine       =   -1  'True
               TabIndex        =   32
               Top             =   1080
               Width           =   6240
            End
            Begin VB.CheckBox ChkAtivarHorarioVerao 
               Caption         =   "Ativar Horário de Verão "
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
               Height          =   375
               Left            =   3480
               TabIndex        =   23
               Top             =   480
               Width           =   2775
            End
            Begin SimpleCombo.Combo CmbTipoAmbiente 
               Height          =   315
               Left            =   120
               TabIndex        =   25
               ToolTipText     =   "Informe o tipo de ambiente"
               Top             =   480
               Width           =   2775
               _ExtentX        =   4895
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
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Dados Adicionais da Nota Fiscal"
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
               Left            =   120
               TabIndex        =   33
               Tag             =   "Dados Adicionais da Nota Fiscal"
               Top             =   840
               Width           =   3135
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Tipo de Ambiente"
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
               Left            =   120
               TabIndex        =   24
               Top             =   240
               Width           =   1725
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "Parâmetros"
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
            Height          =   3495
            Left            =   720
            TabIndex        =   18
            Top             =   2400
            Width           =   5775
            Begin VB.CheckBox ChkVencimentoFimSemana 
               Caption         =   "Fatura - Permitir Vencimento em fins de semana"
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
               Height          =   255
               Left            =   120
               TabIndex        =   39
               Top             =   3120
               Width           =   5415
            End
            Begin VB.CheckBox ChkBaixarReceita 
               Caption         =   "Fatura a Vista - Baixar Receita"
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
               Height          =   255
               Left            =   120
               TabIndex        =   36
               Top             =   2760
               Width           =   5415
            End
            Begin VB.CheckBox ChkModuloMobile 
               Caption         =   "Utiliza Modulo Mobile"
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
               Height          =   375
               Left            =   120
               TabIndex        =   35
               Top             =   2400
               Width           =   5415
            End
            Begin VB.CheckBox ChkPrazoLocacaoInclusive 
               Caption         =   "Prazo de Locação - Dia atual inclusive"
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
               Height          =   375
               Left            =   120
               TabIndex        =   34
               Top             =   2040
               Width           =   5415
            End
            Begin VB.CheckBox ChkPedidoBalcao 
               Caption         =   "Pedido Balcão"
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
               Height          =   375
               Left            =   120
               TabIndex        =   29
               Top             =   1680
               Width           =   5415
            End
            Begin VB.CheckBox ChkCalcularPrecoPeloPeriodo 
               Caption         =   "Calcular Preço de Locação pelo periodo informado"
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
               Height          =   375
               Left            =   120
               TabIndex        =   26
               Top             =   1320
               Width           =   5415
            End
            Begin VB.CheckBox ChkGerarNFeEncerrarContrato 
               Caption         =   "Gerar NFe de Retorno ao Encerrar os Contratos"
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
               Height          =   375
               Left            =   120
               TabIndex        =   21
               Top             =   960
               Width           =   5415
            End
            Begin VB.CheckBox ChkControlarFaturas 
               Caption         =   "Utilizar Controle de Serie de Faturas"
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
               Height          =   375
               Left            =   120
               TabIndex        =   20
               Top             =   240
               Width           =   4455
            End
            Begin VB.CheckBox ChkDescricaoUnicaFatura 
               Caption         =   "Descrição Unica para Equipamentos na fatura"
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
               Height          =   375
               Left            =   120
               TabIndex        =   19
               Top             =   600
               Width           =   5535
            End
         End
         Begin VB.Frame FrameComissoes 
            Caption         =   "Comissões"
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
            Height          =   1095
            Left            =   720
            TabIndex        =   16
            Top             =   5880
            Width           =   5775
            Begin VB.OptionButton optComissoes 
               Caption         =   "Calcular por Data da Fatura"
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
               Height          =   255
               Index           =   1
               Left            =   360
               TabIndex        =   31
               Top             =   720
               Width           =   3975
            End
            Begin VB.OptionButton optComissoes 
               Caption         =   "Calcular por Data de Pagamento"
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
               Height          =   255
               Index           =   0
               Left            =   360
               TabIndex        =   30
               Top             =   360
               Width           =   3975
            End
         End
         Begin VB.TextBox txtUltimaFaturaSemRecolhimento 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   5400
            MaxLength       =   6
            TabIndex        =   14
            ToolTipText     =   "Ultimo Recibo"
            Top             =   720
            Width           =   1335
         End
         Begin VB.TextBox txtDadosAdicionais 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   780
            Left            =   735
            MultiLine       =   -1  'True
            TabIndex        =   9
            Top             =   1560
            Width           =   12360
         End
         Begin VB.TextBox txtUltimaNotaFiscal 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   720
            MaxLength       =   10
            TabIndex        =   8
            ToolTipText     =   "Ultima NF-e"
            Top             =   720
            Width           =   1335
         End
         Begin VB.TextBox txtUltimaFatura 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   3120
            MaxLength       =   6
            TabIndex        =   7
            ToolTipText     =   "Ultima Fatura Oficial"
            Top             =   720
            Width           =   1335
         End
         Begin VB.TextBox txtUltimoContrato 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   7680
            MaxLength       =   10
            TabIndex        =   6
            ToolTipText     =   "Ultimo Contrato"
            Top             =   720
            Width           =   1335
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Recibo"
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
            Left            =   5400
            TabIndex        =   15
            Top             =   480
            Width           =   645
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Informações Adicionais da Fatura"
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
            Left            =   720
            TabIndex        =   13
            Top             =   1320
            Width           =   3300
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nota Fiscal "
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
            Left            =   720
            TabIndex        =   12
            Top             =   480
            Width           =   1170
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fatura "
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
            Left            =   3120
            TabIndex        =   11
            Top             =   480
            Width           =   720
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contrato"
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
            Left            =   7680
            TabIndex        =   10
            Top             =   480
            Width           =   870
         End
      End
   End
   Begin VB.TextBox vrtIDContrato 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00F0F0F0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   12480
      Locked          =   -1  'True
      MaxLength       =   6
      TabIndex        =   1
      ToolTipText     =   "Código següêncial automático."
      Top             =   720
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtAutomatico 
      BackColor       =   &H000000C0&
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
      Left            =   12360
      MaxLength       =   20
      TabIndex        =   0
      Top             =   1680
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.PictureBox OptionButton1 
      Height          =   375
      Left            =   5760
      ScaleHeight     =   315
      ScaleWidth      =   2115
      TabIndex        =   17
      Top             =   3840
      Width           =   2175
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   855
      Index           =   1
      Left            =   13200
      TabIndex        =   37
      ToolTipText     =   "Sair da configuração de Faturamento"
      Top             =   7800
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1508
      Caption         =   "Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Tools_ConfigurationsContrato.frx":0CD8
      BackColor       =   14215660
      ForeColor       =   4210752
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   855
      Index           =   0
      Left            =   10800
      TabIndex        =   38
      ToolTipText     =   "Gravar configuração de Faturamento"
      Top             =   7800
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1508
      Caption         =   "Gravar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Tools_ConfigurationsContrato.frx":0ECA
      BackColor       =   14215660
      ForeColor       =   4210752
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   2
      X1              =   0
      X2              =   13414.93
      Y1              =   5040
      Y2              =   5880
   End
End
Attribute VB_Name = "ToolsConfigurationsFaturamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstContrato As New ADODB.Recordset
Dim rstConfiguracaoFaturamento As New ADODB.Recordset
Dim SqlViewConfiguracaoFaturamento As String
Dim SqlViewContrato As String
Dim lResearchTables As Boolean

Private Sub SToExit()
        Unload Me
End Sub
Private Sub SCombos()
        Dim rstCombos As New ADODB.Recordset
        Dim cmdCombos As New ADODB.Command
        
        Set cmdCombos.ActiveConnection = CnnConexao
            cmdCombos.CommandText = "Pesquisa_TabelaAmbiente"
        Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
        With rstCombos
             If .RecordCount > 0 Then
                .MoveFirst
                CmbTipoAmbiente.DataArray = .GetRows(.RecordCount)
                CmbTipoAmbiente.id = 0
             End If
             .Close
             Set cmdCombos = Nothing
             Set rstCombos = Nothing
        End With
        
                  
'        Set cmdCombos.ActiveConnection = CnnConexao
'            cmdCombos.CommandText = "SPVendas_ReturnCadastroCliente"
'        Set rstCombos = cmdCombos.Execute(, Array(EmpresaID), adCmdStoredProc)
'        With rstCombos
'             If .RecordCount > 0 Then
'                .MoveLast: .MoveFirst
'                CmbClientePadraoPedidoBalcao.DataArray = .GetRows(.RecordCount)
'             End If
'             .Close
'             Set rstCombos = Nothing
'             Set cmdCombos = Nothing
'        End With

        Set cmdCombos.ActiveConnection = CnnConexao
                    cmdCombos.CommandText = IIf(EmpresaCNPJ = "35.343.585/0001-27", "SPReturn_GruposESubGrupos_Code", "SPReturn_GruposESubGrupo")
        Set rstCombos = cmdCombos.Execute(, True, adCmdStoredProc)
        With rstCombos
               If .RecordCount > 0 Then
                  .MoveLast: .MoveFirst
                  CmbClientePadraoPedidoBalcao.DataArray = .GetRows(.RecordCount)
               End If
               .Close
               Set rstCombos = Nothing
               Set cmdCombos = Nothing
         End With
        S_EndOFMessage
End Sub
Private Sub SToSave()
        On Error GoTo errGoSToSave

        S_Message "Consistindo  dados para gravação..."
                    If Not FContrato("Contrato") Then Exit Sub
                    If Not FContrato("UltimoContrato") Then Exit Sub
                    
        S_Message "Gravando..."
                   With rstContrato
                           If Trim(vrtIDContrato.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_Contrato=" & vrtIDContrato.Text, , adSearchBackward
                                If Not rstContrato.EOF Then
                                   If MsgBox("Deseja alterar as clausulas do contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If

                            !ID_Empresa = EmpresaID
                            !Contrato = txtContrato.Text
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                    End With
                    
                    With rstConfiguracaoFaturamento
                          CnnConexao.Execute "Update Vendas_ConfiguracaoFaturamento Set " & _
                                             "UltimaFatura = '" & IIf(IsNull(txtUltimaFatura.Text), vbNullString, txtUltimaFatura.Text) & "'," & _
                                             "UltimaFaturaSemRecolhimento = '" & IIf(IsNull(txtUltimaFaturaSemRecolhimento.Text), vbNullString, txtUltimaFaturaSemRecolhimento.Text) & "'," & _
                                             "UltimaNota = '" & IIf(IsNull(txtUltimaNotaFiscal.Text), vbNullString, txtUltimaNotaFiscal.Text) & "'," & _
                                             "UltimoContrato = '" & IIf(IsNull(txtUltimoContrato.Text), vbNullString, txtUltimoContrato.Text) & "'," & _
                                             "ID_Ambiente = " & CmbTipoAmbiente.id & "," & _
                                             "ID_ClientePadraoPedidoBalcao = " & CmbClientePadraoPedidoBalcao.id & "," & _
                                             "FlagAtivarHorarioVerao = " & IIf(ChkAtivarHorarioVerao.Value, 1, 0) & "," & _
                                             "FlagControleSerieFaturas = " & IIf(ChkControlarFaturas.Value, 1, 0) & "," & _
                                             "FlagComissoesPorDataPagamento = " & IIf(optComissoes(0).Value, 1, 0) & "," & _
                                             "FlagDescricaoUnicaFatura = " & IIf(ChkDescricaoUnicaFatura.Value, 1, 0) & "," & _
                                             "FlagGerarNFeEncerrarContrato = " & IIf(ChkGerarNFeEncerrarContrato.Value, 1, 0) & "," & _
                                             "FlagCalcularPrecoPeloPeriodo = " & IIf(ChkCalcularPrecoPeloPeriodo.Value, 1, 0) & "," & _
                                             "FlagPedidoBalcao = " & IIf(ChkPedidoBalcao.Value, 1, 0) & "," & _
                                             "FlagPrazoLocacaoInclusive  = " & IIf(ChkPrazoLocacaoInclusive.Value, 1, 0) & "," & _
                                             "FlagModuloMobile  = " & IIf(ChkModuloMobile.Value, 1, 0) & "," & _
                                             "FlagBaixaReceita  = " & IIf(ChkBaixarReceita.Value, 1, 0) & "," & _
                                             "DadosAdicionais = '" & IIf(IsNull(txtDadosAdicionais.Text), vbNullString, txtDadosAdicionais.Text) & "'," & _
                                             "DadosAdicionaisNota = '" & IIf(IsNull(txtDadosAdicionaisNota.Text), vbNullString, txtDadosAdicionaisNota.Text) & "'," & _
                                             "Contrato = '" & IIf(IsNull(txtContrato.Text), vbNullString, txtContrato.Text) & "'"

                                             
                    End With
                    FlagModuloMObile = IIf(ChkModuloMobile.Value, True, False)
                    MsgBox "Configurações de Faturamento atualizadas com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        On Error GoTo errGoSToNew
        
        txtUltimaFatura.Text = 0
        txtUltimaFaturaSemRecolhimento.Text = 0
        ChkControlarFaturas.Value = 0
        txtContrato.SetFocus

        S_EndOFMessage
        Exit Sub

errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
       
        On Error GoTo errGoSToLoad

        SToNew

        With rstContrato
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          vrtIDContrato.Text = !ID_Contrato
                          'txtDadosAdicionais.Text = IIf(IsNull(rstConfiguracaoFaturamento!DadosAdicionais), vbNullString, rstConfiguracaoFaturamento!DadosAdicionais)
                          txtContrato.Text = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                    
        End With
        
        With rstConfiguracaoFaturamento
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          txtUltimoContrato.Text = IIf(IsNull(!UltimoContrato), vbNullString, !UltimoContrato)
                          txtUltimaFatura.Text = IIf(IsNull(!UltimaFatura), 0, !UltimaFatura)
                          txtUltimaFaturaSemRecolhimento.Text = IIf(IsNull(!UltimaFaturaSemRecolhimento), 0, !UltimaFaturaSemRecolhimento)
                          txtUltimaNotaFiscal.Text = IIf(IsNull(!UltimaNota), 0, !UltimaNota)
                          txtDadosAdicionais.Text = IIf(IsNull(!DadosAdicionais), vbNullString, !DadosAdicionais)
                          txtDadosAdicionaisNota.Text = IIf(IsNull(!DadosAdicionaisNota), vbNullString, !DadosAdicionaisNota)
                         'TxtContrato.Text = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                          CmbTipoAmbiente.id = IIf(IsNull(!ID_Ambiente), 0, !ID_Ambiente)
                          CmbClientePadraoPedidoBalcao.id = IIf(IsNull(!ID_ClientePadraoPedidoBalcao), 0, !ID_ClientePadraoPedidoBalcao)
                          ChkAtivarHorarioVerao.Value = IIf(!FlagAtivarHorarioVerao, 1, 0)
                          ChkControlarFaturas.Value = IIf(!FlagControleSerieFaturas, 1, 0)
                          ChkDescricaoUnicaFatura.Value = IIf(!FlagDescricaoUnicaFatura, 1, 0)
                          ChkGerarNFeEncerrarContrato.Value = IIf(!FlagGerarNFeEncerrarContrato, 1, 0)
                          ChkCalcularPrecoPeloPeriodo.Value = IIf(!FlagCalcularPrecoPeloPeriodo, 1, 0)
                          ChkPedidoBalcao.Value = IIf(!FlagPedidoBalcao, 1, 0)
                          ChkPrazoLocacaoInclusive.Value = IIf(!FlagPrazoLocacaoInclusive, 1, 0)
                          ChkModuloMobile.Value = IIf(!FlagModuloMObile, 1, 0)
                          ChkBaixarReceita.Value = IIf(!FlagBaixaReceita, 1, 0)
                          If !FlagComissoesPorDataPagamento Then
                               optComissoes(0).Value = 1
                          Else
                               optComissoes(1).Value = 1
                          End If
        End With

GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        S_ErroBox "Falta algum campo na Tabela de Configuração - Vendas_ConfiguracaoFaturamento.", _
                  "Chame o Suporte Técnico.", _
                  "Consistência de Dados."
End Sub

Private Function FContrato(Aba As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Contrato"
                    If Trim(txtContrato.Text) = vbNullString Then
                       S_ErroBox "Não foi informado o conteudo do  contrato.", _
                                 "É necessário que o contrato tenha conteudo.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "UltimoContrato"
                    'Verifica se o Contrato existe em Orçamentos
                    txtUltimoContrato.Text = F_Zero(Val(txtUltimoContrato.Text) + 1, 5)
                    
                    Dim rstContratoExiste As New ADODB.Recordset
                    Dim sqlContratoExiste As String
                    Dim ContratoExiste As Boolean
                    Dim Contador As Integer
                   
                    Let sqlContratoExiste = "Select Contrato From Vendas_Orcamentos " & _
                                            "Where Contrato = '" & txtUltimoContrato.Text & "'"
                                                           
                    Set rstContratoExiste = CreateObject("ADODB.RecordSet")
                    Set rstContratoExiste.ActiveConnection = CnnConexao
                        rstContratoExiste.Open sqlContratoExiste, , adOpenKeyset, adCmdTable
                    If rstContratoExiste.RecordCount = 0 Then
                        ContratoExiste = False
                    Else
                       ContratoExiste = True
                    End If
                    rstContratoExiste.Close
                   
                    If Not ContratoExiste Then
                            'Verifica se o Contrato existe em Orçamentos de Furos
                            Let sqlContratoExiste = "Select Contrato From Eventos_OrcamentosFuros " & _
                                                    "Where Contrato = '" & txtUltimoContrato.Text & "'"
                                                                   
                            Set rstContratoExiste = CreateObject("ADODB.RecordSet")
                            Set rstContratoExiste.ActiveConnection = CnnConexao
                                rstContratoExiste.Open sqlContratoExiste, , adOpenKeyset, adCmdTable
                            If rstContratoExiste.RecordCount = 0 Then
                                ContratoExiste = False
                            Else
                               ContratoExiste = True
                            End If
                            rstContratoExiste.Close
                    End If
                    
                    If Not ContratoExiste Then
                    
                            'Verifica se o Contrato existe em Orçamentos de Manutenção
                            Let sqlContratoExiste = "Select Contrato From Eventos_OrcamentosManutencao " & _
                                                    "Where Contrato = '" & txtUltimoContrato.Text & "'"
                                                                   
                            Set rstContratoExiste = CreateObject("ADODB.RecordSet")
                            Set rstContratoExiste.ActiveConnection = CnnConexao
                                rstContratoExiste.Open sqlContratoExiste, , adOpenKeyset, adCmdTable
                            If rstContratoExiste.RecordCount = 0 Then
                                ContratoExiste = False
                            Else
                               ContratoExiste = True
                            End If
                            rstContratoExiste.Close
                    End If
                    If ContratoExiste Then
                       S_ErroBox "Este numero de contrato já existe no banco de dados..", _
                                 "Verifique a numeração para não repetir o numero de contrato.", _
                                 "Validação de Campo."
                       Flag = False
                    End If

                    
              Case "UltimaFatura"
                    If Trim(txtUltimaFatura.Text) = vbNullString Then
                       S_ErroBox "Não foi informado a ultima Fatura.", _
                                 "É necessário informar a ultima Fatura.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
              Case "UltimaFaturaSemRecolhimento"
                    If Trim(txtUltimaFaturaSemRecolhimento.Text) = vbNullString Then
                       S_ErroBox "Não foi informado a ultima Fatura sem Recolhimento.", _
                                 "É necessário informar a ultima Fatura Sem Recolhimento.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
      
        End Select

        If Not Flag Then
           Select Case Aba
                  Case "UltimoContrato": txtUltimoContrato.SetFocus
                  Case "Contrato": txtContrato.SetFocus
                  Case "UltimaFatura": txtUltimaFatura.SetFocus
                  Case "UltimaFaturaSemRecolhimento": txtUltimaFaturaSemRecolhimento.SetFocus
           End Select
        End If

        FContrato = Flag
        S_EndOFMessage
End Function

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                  Case vbKeyF7: SToSave
                  Case vbKeyF8: SToNew
                  Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load

        Let VersaoWin = "V1.0.0.2 "
        S_CenterFormsSon HBSLoc, Me, 800
        Me.Caption = VersaoWin
        S_BackColor Me
        vrtIDContrato.BackColor = RGB(192, 223, 239)
        Show
        Me.Top = 120

        If Not F_ResearchTables("Vendas_CadastroContrato") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Sentença de conexão..."
                  Let SqlViewContrato = "Select * From Vendas_CadastroContrato " & _
                                        "Where (((Vendas_CadastroContrato.FlagExclusao)=False) and ((Vendas_CadastroContrato.ID_Empresa)=" & EmpresaID & "))"

       Let SqlViewConfiguracaoFaturamento = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                            "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        S_Message "Abrindo banco de dados..."
                  Set rstContrato = CreateObject("ADODB.RecordSet")
                  Set rstContrato.ActiveConnection = CnnConexao
                      rstContrato.Open SqlViewContrato, , adOpenKeyset, adCmdTable
                  
                  Set rstConfiguracaoFaturamento = CreateObject("ADODB.RecordSet")
                  Set rstConfiguracaoFaturamento.ActiveConnection = CnnConexao
                      rstConfiguracaoFaturamento.Open SqlViewConfiguracaoFaturamento, , adOpenKeyset, adCmdTable
                  

        S_Message "Posicionamento de registro..."
                  SCombos
                  SToLoad

        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub

errGoForm_Load:
        S_EndOFMessage
        
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstContrato.Close
        Set rstContrato = Nothing
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
       mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 0: SToSave
               Case 1: SToExit
        End Select
End Sub


Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Contrato..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstContrato
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Contrato=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtContrato_GotFocus()
          With txtContrato
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(0).SetFocus
End Sub

Private Sub txtContrato_LostFocus()
        txtContrato.BackColor = IniColorLostFocus
End Sub

Private Sub txtDadosAdicionais_GotFocus()
        With txtDadosAdicionais
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDadosAdicionais_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(0).SetFocus
End Sub

Private Sub txtDadosAdicionais_LostFocus()
        txtDadosAdicionais.BackColor = IniColorLostFocus
End Sub

Private Sub txtDadosAdicionaisNota_GotFocus()
        With txtDadosAdicionaisNota
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDadosAdicionaisNota_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then CmbClientePadraoPedidoBalcao.SetFocus
End Sub

Private Sub txtDadosAdicionaisNota_LostFocus()
         txtDadosAdicionaisNota.BackColor = IniColorLostFocus
End Sub

Private Sub txtUltimaFatura_GotFocus()
         With txtUltimaFatura
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtUltimaFatura_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If Not IsNull(txtUltimaFatura.Text) Then
                  txtUltimaFatura.Text = F_Zero(txtUltimaFatura.Text, 6)
             End If
             txtUltimaFaturaSemRecolhimento.SetFocus
         End If
End Sub

Private Sub txtUltimaFatura_LostFocus()
        txtUltimaFatura.BackColor = IniColorLostFocus
End Sub

Private Sub txtUltimaFaturaSemRecolhimento_GotFocus()
          With txtUltimaFaturaSemRecolhimento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtUltimaFaturaSemRecolhimento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If Not IsNull(txtUltimaFaturaSemRecolhimento.Text) Then
                  txtUltimaFaturaSemRecolhimento.Text = F_Zero(txtUltimaFaturaSemRecolhimento.Text, 6)
             End If
             txtUltimoContrato.SetFocus
         End If
End Sub

Private Sub txtUltimaFaturaSemRecolhimento_LostFocus()
        txtUltimaFaturaSemRecolhimento.BackColor = IniColorLostFocus
End Sub

Private Sub txtUltimaNotaFiscal_GotFocus()
        With txtUltimaNotaFiscal
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtUltimaNotaFiscal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Not IsNull(txtUltimaNotaFiscal.Text) Then
                  txtUltimaNotaFiscal.Text = F_Zero(txtUltimaNotaFiscal.Text, 5)
           End If
           txtUltimaFatura.SetFocus
        End If
End Sub

Private Sub txtUltimaNotaFiscal_LostFocus()
        txtUltimaNotaFiscal.BackColor = IniColorLostFocus
End Sub

Private Sub txtUltimoContrato_GotFocus()
         With txtUltimoContrato
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtUltimoContrato_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If Not IsNull(txtUltimoContrato.Text) Then
                  txtUltimoContrato.Text = F_Zero(txtUltimoContrato.Text, 5)
             End If
             txtDadosAdicionais.SetFocus
         End If
End Sub

Private Sub txtUltimoContrato_LostFocus()
        txtUltimoContrato.BackColor = IniColorLostFocus
End Sub
