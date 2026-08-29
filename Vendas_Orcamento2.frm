VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   10950
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   18165
   LinkTopic       =   "Form1"
   ScaleHeight     =   10950
   ScaleWidth      =   18165
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrameEncerrarContrato 
      Height          =   8055
      Left            =   0
      TabIndex        =   0
      Top             =   8640
      Visible         =   0   'False
      Width           =   16215
      Begin VB.TextBox TxtContratoEncerrado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         IMEMode         =   3  'DISABLE
         Left            =   4080
         MaxLength       =   15
         TabIndex        =   5
         Tag             =   "C"
         Top             =   840
         Width           =   1935
      End
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H80000008&
         Height          =   975
         Left            =   360
         Picture         =   "Vendas_Orcamento2.frx":0000
         ScaleHeight     =   945
         ScaleWidth      =   585
         TabIndex        =   4
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtMotivoEncerramento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   4080
         MaxLength       =   50
         TabIndex        =   3
         Tag             =   "C"
         Top             =   1800
         Width           =   4575
      End
      Begin VB.CheckBox chkMarcarEquipamentos 
         Caption         =   "Marcar todos os equipamentos para Manutenção"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   435
         Left            =   600
         TabIndex        =   2
         ToolTipText     =   "Marca todos os equipamentos para Manutenção"
         Top             =   6720
         Width           =   5415
      End
      Begin VB.TextBox TxtIDOrdemServico 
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
         Left            =   15000
         MaxLength       =   20
         TabIndex        =   1
         Top             =   240
         Visible         =   0   'False
         Width           =   975
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   18
         Left            =   12000
         TabIndex        =   6
         ToolTipText     =   "Sair do Encerramento do Contrato"
         Top             =   6600
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Não Encerrar "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":0110
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   19
         Left            =   9120
         TabIndex        =   7
         ToolTipText     =   "Encerrar Contrato"
         Top             =   6600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Confirmar Encerramento"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":0562
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin rdActiveDate.ActiveDate ActDataEncerramentoContrato 
         Height          =   315
         Left            =   4080
         TabIndex        =   8
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   1320
         Width           =   1905
         _ExtentX        =   3360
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridEncerramento 
         Height          =   3615
         Left            =   120
         TabIndex        =   9
         ToolTipText     =   "Clique para marcar os Equipamentos que irão para Manutenção."
         Top             =   2880
         Width           =   15945
         _ExtentX        =   28125
         _ExtentY        =   6376
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   37
         Left            =   6120
         TabIndex        =   10
         ToolTipText     =   "Imprimir OS"
         Top             =   6600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "      Imprimir OS"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":087C
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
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
         Index           =   28
         Left            =   3120
         TabIndex        =   15
         Top             =   840
         Width           =   795
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Encerrar Contrato"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   360
         Index           =   0
         Left            =   4800
         TabIndex        =   14
         Top             =   240
         Width           =   6045
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Encerrado em:"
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
         Index           =   29
         Left            =   2595
         TabIndex        =   13
         Top             =   1320
         Width           =   1320
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Motivo Encerramento:"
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
         Index           =   34
         Left            =   1965
         TabIndex        =   12
         Top             =   1800
         Width           =   1950
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Produtos para Manutenção"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   360
         Index           =   23
         Left            =   4800
         TabIndex        =   11
         Top             =   2400
         Width           =   6045
      End
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   3255
      Index           =   0
      Left            =   0
      TabIndex        =   188
      Top             =   0
      Width           =   12015
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   6405
         Picture         =   "Vendas_Orcamento2.frx":2586
         Style           =   1  'Graphical
         TabIndex        =   211
         ToolTipText     =   "Cadastro Rápido de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   6405
         Picture         =   "Vendas_Orcamento2.frx":4958
         Style           =   1  'Graphical
         TabIndex        =   210
         ToolTipText     =   "Cadastro Rápido de Obras"
         Top             =   1320
         Width           =   375
      End
      Begin VB.Frame Frame2 
         Caption         =   "Nota Fiscal"
         ForeColor       =   &H00800000&
         Height          =   855
         Left            =   8880
         TabIndex        =   206
         Top             =   120
         Width           =   3015
         Begin VB.TextBox txtNotaFiscal 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H0080C0FF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   208
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   975
         End
         Begin VB.TextBox txtDataNotaFiscal 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H0080C0FF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   207
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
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
            Index           =   5
            Left            =   1200
            TabIndex        =   209
            Top             =   360
            Width           =   480
         End
      End
      Begin VB.Frame FrameFatura 
         Caption         =   "Fatura"
         ForeColor       =   &H00800000&
         Height          =   855
         Left            =   8880
         TabIndex        =   202
         Top             =   1080
         Width           =   3015
         Begin VB.TextBox txtDataFatura 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H0080C0FF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   204
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   1095
         End
         Begin VB.TextBox txtFatura 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H0080C0FF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   203
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   975
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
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
            Index           =   14
            Left            =   1200
            TabIndex        =   205
            Top             =   360
            Width           =   480
         End
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   201
         Tag             =   "C"
         Top             =   960
         Width           =   2415
      End
      Begin VB.TextBox txtEndereço 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   200
         Tag             =   "C"
         Top             =   600
         Width           =   5295
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4440
         MaxLength       =   50
         TabIndex        =   199
         Tag             =   "C"
         Top             =   960
         Width           =   1935
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6840
         MaxLength       =   2
         TabIndex        =   198
         Tag             =   "C"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox txtContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Enabled         =   0   'False
         Height          =   300
         Left            =   1080
         MaxLength       =   20
         TabIndex        =   197
         ToolTipText     =   "Numero do Contrato"
         Top             =   2040
         Width           =   1095
      End
      Begin VB.TextBox txtDiasContrato 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   7440
         MaxLength       =   20
         TabIndex        =   196
         ToolTipText     =   "Dias para"
         Top             =   2040
         Width           =   735
      End
      Begin VB.TextBox txtVencimentoLocacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   10080
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   195
         ToolTipText     =   "Vencimento da Locação"
         Top             =   2040
         Width           =   1095
      End
      Begin VB.TextBox txtObservação 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1080
         MaxLength       =   255
         TabIndex        =   194
         ToolTipText     =   "Observação"
         Top             =   2400
         Width           =   10815
      End
      Begin VB.TextBox txtSubContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Enabled         =   0   'False
         Height          =   300
         Left            =   2280
         MaxLength       =   20
         TabIndex        =   193
         ToolTipText     =   "Versão do Contrato"
         Top             =   2040
         Width           =   375
      End
      Begin VB.TextBox txtSubLocação 
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1080
         MaxLength       =   80
         TabIndex        =   192
         ToolTipText     =   "De qual empresa o equipamento foi sublocado"
         Top             =   2760
         Width           =   10815
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   2640
         Picture         =   "Vendas_Orcamento2.frx":6D2A
         Style           =   1  'Graphical
         TabIndex        =   191
         ToolTipText     =   "Gerar numero do contrato"
         Top             =   2040
         Width           =   375
      End
      Begin VB.TextBox txtNumero 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6840
         MaxLength       =   15
         TabIndex        =   190
         Tag             =   "C"
         Top             =   600
         Width           =   735
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   6840
         Picture         =   "Vendas_Orcamento2.frx":90FC
         Style           =   1  'Graphical
         TabIndex        =   189
         ToolTipText     =   "Carrega todas as Obras"
         Top             =   1320
         Width           =   375
      End
      Begin SimpleCombo.Combo comboCliente 
         Height          =   315
         Left            =   1080
         TabIndex        =   212
         ToolTipText     =   "Informe o cliente que deseja Orçar."
         Top             =   240
         Width           =   5325
         _ExtentX        =   9393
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
      Begin SimpleCombo.Combo comboObra 
         Height          =   315
         Left            =   1080
         TabIndex        =   213
         ToolTipText     =   "Informe  a Obra do cliente."
         Top             =   1320
         Width           =   5325
         _ExtentX        =   9393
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
      Begin SimpleCombo.Combo ComboVendedor 
         Height          =   315
         Left            =   1080
         TabIndex        =   214
         Top             =   1680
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
      Begin rdActiveDate.ActiveDate actDataInicioContrato 
         Height          =   315
         Left            =   4710
         TabIndex        =   215
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   2040
         Width           =   1665
         _ExtentX        =   2937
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
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Left            =   330
         TabIndex        =   229
         Top             =   240
         Width           =   660
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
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
         Left            =   495
         TabIndex        =   228
         Top             =   1320
         Width           =   495
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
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
         Left            =   195
         TabIndex        =   227
         Top             =   2040
         Width           =   795
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Vendedor:"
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
         Index           =   15
         Left            =   45
         TabIndex        =   226
         Top             =   1680
         Width           =   945
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço:"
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
         Index           =   0
         Left            =   60
         TabIndex        =   225
         Top             =   600
         Width           =   930
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro:"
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
         Left            =   405
         TabIndex        =   224
         Top             =   960
         Width           =   585
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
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
         Index           =   18
         Left            =   3720
         TabIndex        =   223
         Top             =   960
         Width           =   705
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "UF:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   6480
         TabIndex        =   222
         Top             =   960
         Width           =   345
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data de Inicio:"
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
         Left            =   3360
         TabIndex        =   221
         Top             =   2040
         Width           =   1275
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Dias:"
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
         Left            =   6840
         TabIndex        =   220
         Top             =   2040
         Width           =   465
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Vcto. Locação:"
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
         Index           =   19
         Left            =   8640
         TabIndex        =   219
         Top             =   2040
         Width           =   1335
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obs.:"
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
         Index           =   17
         Left            =   525
         TabIndex        =   218
         Top             =   2400
         Width           =   465
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SubLocação:"
         ForeColor       =   &H00800000&
         Height          =   195
         Index           =   27
         Left            =   120
         TabIndex        =   217
         Top             =   2760
         Width           =   960
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   19
         Left            =   6480
         TabIndex        =   216
         Top             =   600
         Width           =   330
      End
   End
   Begin VB.Frame Frame1 
      Height          =   8055
      Left            =   12120
      TabIndex        =   169
      Top             =   0
      Width           =   2295
      Begin VB.TextBox vrtSituacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0000FFFF&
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
         ForeColor       =   &H000000C0&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   171
         ToolTipText     =   "Situação do Pedido"
         Top             =   240
         Width           =   2055
      End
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
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   170
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   2400
         Width           =   2055
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridUltimosOrcamentos 
         Height          =   2625
         Left            =   0
         TabIndex        =   172
         Top             =   3000
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   4630
         _Version        =   393216
         ForeColorSel    =   65535
         Appearance      =   0
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label LabelTotalOrcamento 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   120
         TabIndex        =   187
         Top             =   7680
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Pedido:"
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
         Left            =   120
         TabIndex        =   186
         Top             =   7515
         Width           =   1230
      End
      Begin VB.Label LabelTotalAcessorio 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   120
         TabIndex        =   185
         Top             =   6600
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Acessórios:"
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
         Left            =   120
         TabIndex        =   184
         Top             =   6360
         Width           =   1590
      End
      Begin VB.Label LabelTotalEquipamento 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   120
         TabIndex        =   183
         Top             =   6000
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Equipamentos:"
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
         Left            =   120
         TabIndex        =   182
         Top             =   5760
         Width           =   1875
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Atual"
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
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   181
         ToolTipText     =   "Data atual do orçamento."
         Top             =   1800
         Width           =   2070
      End
      Begin VB.Label LabelCodigo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   120
         TabIndex        =   180
         ToolTipText     =   "Número do Orçamento."
         Top             =   1320
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Pedido Nº:"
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
         Index           =   1
         Left            =   120
         TabIndex        =   179
         Top             =   1100
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Elaborado:"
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
         Index           =   13
         Left            =   600
         TabIndex        =   178
         Top             =   2160
         Width           =   1185
      End
      Begin VB.Line Line2 
         BorderWidth     =   2
         X1              =   0
         X2              =   2280
         Y1              =   5640
         Y2              =   5640
      End
      Begin VB.Line Line3 
         X1              =   0
         X2              =   2280
         Y1              =   2760
         Y2              =   2760
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Últimos Pedidos"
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
         Index           =   15
         Left            =   255
         TabIndex        =   177
         Top             =   2760
         Width           =   1710
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Frete/Seguro"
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
         Index           =   26
         Left            =   120
         TabIndex        =   176
         Top             =   6960
         Width           =   1710
      End
      Begin VB.Label LabelTotalFreteSeguro 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   120
         TabIndex        =   175
         Top             =   7200
         Width           =   2010
      End
      Begin VB.Label LblDataEncerrado 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Encerramento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   120
         TabIndex        =   174
         ToolTipText     =   "Data atual do orçamento."
         Top             =   840
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.Label LblEncerrado 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Encerrado em:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   330
         TabIndex        =   173
         Top             =   600
         Visible         =   0   'False
         Width           =   1545
      End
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
      Left            =   1080
      MaxLength       =   20
      TabIndex        =   168
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox vrtIDOrcamento 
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
      Left            =   120
      MaxLength       =   20
      TabIndex        =   167
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtAutoElaboracao 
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
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   166
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtAutoEquipamento 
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
      Left            =   3000
      MaxLength       =   20
      TabIndex        =   165
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7935
      Left            =   14640
      ScaleHeight     =   7935
      ScaleWidth      =   1455
      TabIndex        =   151
      Top             =   120
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   840
         TabIndex        =   152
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
         Picture         =   "Vendas_Orcamento2.frx":B4CE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   840
         TabIndex        =   153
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
         Picture         =   "Vendas_Orcamento2.frx":C120
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   154
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Relatorio"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":CD72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   155
         ToolTipText     =   "Pesquisa Pedidos"
         Top             =   1920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Pesquisa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":EA7C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   156
         ToolTipText     =   "Cancelar o Pedido"
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Cancelar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":F8CE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   157
         ToolTipText     =   "Gravar ou Alterar um Pedido"
         Top             =   3360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Salvar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":FBE8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   158
         ToolTipText     =   "Limpar os campos para uma  nova  Ordem de Serviço."
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Novo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":1003A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   159
         ToolTipText     =   "Sair do Pedido"
         Top             =   6840
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "     Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":1091C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   160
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
         Picture         =   "Vendas_Orcamento2.frx":10A7B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   161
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
         Picture         =   "Vendas_Orcamento2.frx":116CD
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   162
         ToolTipText     =   "Renovar o Contrato"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Renovar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":1231F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   12
         Left            =   0
         TabIndex        =   163
         ToolTipText     =   "Gerar NFe"
         Top             =   6120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "     NFe"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":14AD1
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   17
         Left            =   0
         TabIndex        =   164
         ToolTipText     =   "Encerrar o Contrato"
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Encerrar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":14F23
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameRenovacao 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   6735
      Left            =   1800
      TabIndex        =   82
      ToolTipText     =   "Natureza de Operação"
      Top             =   9000
      Visible         =   0   'False
      Width           =   12375
      Begin VB.TextBox txtContratoRenovar 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         IMEMode         =   3  'DISABLE
         Left            =   3240
         MaxLength       =   15
         TabIndex        =   87
         Tag             =   "C"
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox txtVencimentoRenovacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   9000
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   86
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox txtDiasRenovacao 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   6480
         MaxLength       =   20
         TabIndex        =   85
         ToolTipText     =   "Dias para"
         Top             =   2640
         Width           =   735
      End
      Begin VB.TextBox txtClienteRenovacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   3240
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   84
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   1680
         Width           =   6975
      End
      Begin VB.TextBox txtObraRenovacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   3240
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   83
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   2160
         Width           =   6975
      End
      Begin rdActiveDate.ActiveDate actDataInicioRenovacao 
         Height          =   315
         Left            =   3240
         TabIndex        =   88
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   2640
         Width           =   1905
         _ExtentX        =   3360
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridRenovacao 
         Height          =   2295
         Left            =   960
         TabIndex        =   89
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   3120
         Width           =   10380
         _ExtentX        =   18309
         _ExtentY        =   4048
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   20
         Left            =   6360
         TabIndex        =   90
         ToolTipText     =   "Não Renovar o Contrato"
         Top             =   5760
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1085
         Caption         =   "Não Renovar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":6C0CD
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   21
         Left            =   3240
         TabIndex        =   91
         ToolTipText     =   "Renovar o Contrato"
         Top             =   5760
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1085
         Caption         =   "Confirmar Renovação"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":6C51F
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Renovação de Contrato"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   360
         Index           =   1
         Left            =   2520
         TabIndex        =   98
         Top             =   360
         Width           =   6045
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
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
         Index           =   30
         Left            =   1920
         TabIndex        =   97
         Top             =   1200
         Width           =   795
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Vcto. Locação:"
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
         Index           =   31
         Left            =   7560
         TabIndex        =   96
         Top             =   2640
         Width           =   1335
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Dias:"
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
         Left            =   5880
         TabIndex        =   95
         Top             =   2640
         Width           =   465
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data de Inicio:"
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
         Left            =   1920
         TabIndex        =   94
         Top             =   2640
         Width           =   1275
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Index           =   32
         Left            =   1920
         TabIndex        =   93
         Top             =   1680
         Width           =   660
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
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
         Index           =   33
         Left            =   1920
         TabIndex        =   92
         Top             =   2160
         Width           =   495
      End
      Begin VB.Image Image1 
         Height          =   720
         Left            =   360
         Picture         =   "Vendas_Orcamento2.frx":6C839
         Top             =   480
         Width           =   720
      End
   End
   Begin VB.Frame FrameCadastroObras 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3855
      Left            =   3720
      TabIndex        =   61
      Top             =   8400
      Visible         =   0   'False
      Width           =   10575
      Begin VB.TextBox TxtNomeObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1755
         MaxLength       =   80
         TabIndex        =   69
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome da Obra"
         Top             =   840
         Width           =   5895
      End
      Begin VB.TextBox txtEnderecoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   100
         TabIndex        =   68
         ToolTipText     =   "Informe o Endereço da obra."
         Top             =   1560
         Width           =   6615
      End
      Begin VB.TextBox txtNroObra 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   10
         TabIndex        =   67
         ToolTipText     =   "Informe o número do endereço da obra."
         Top             =   1560
         Width           =   735
      End
      Begin VB.TextBox txtComplementoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   66
         ToolTipText     =   "Informe o complemento da obra (ex. referência, segundo número, lote, quadra)."
         Top             =   1920
         Width           =   6615
      End
      Begin VB.TextBox txtBairroObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   65
         ToolTipText     =   "Informe o Bairro da obra."
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtCidadeObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6195
         MaxLength       =   50
         TabIndex        =   64
         ToolTipText     =   "Informe a Cidade da Obra"
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtEstadoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   63
         ToolTipText     =   "Informe o Estado da Obra"
         Top             =   2280
         Width           =   735
      End
      Begin VB.CheckBox ChkDadosCliente 
         Caption         =   "Dados do Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   8040
         TabIndex        =   62
         Top             =   840
         Width           =   2295
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   22
         Left            =   8760
         TabIndex        =   70
         ToolTipText     =   "Sair "
         Top             =   3000
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Orcamento2.frx":7201B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   23
         Left            =   6600
         TabIndex        =   71
         ToolTipText     =   "Liberar Aumento de Crédito"
         Top             =   3000
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Confirma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":7217A
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MasCepObra 
         Height          =   300
         Left            =   1755
         TabIndex        =   72
         ToolTipText     =   "Informe o número do CEP da Obra"
         Top             =   1200
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#####-###"
         PromptChar      =   "_"
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   38
         Left            =   960
         TabIndex        =   81
         Top             =   840
         Width           =   630
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Cadastro Rápido de Obras"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   375
         Left            =   2880
         TabIndex        =   80
         Top             =   240
         Width           =   3975
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   4
         Left            =   645
         TabIndex        =   79
         Top             =   1560
         Width           =   1005
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   9
         Left            =   1005
         TabIndex        =   78
         Top             =   2280
         Width           =   645
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cep:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   5
         Left            =   1185
         TabIndex        =   77
         Top             =   1200
         Width           =   465
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   8
         Left            =   5340
         TabIndex        =   76
         Top             =   2280
         Width           =   750
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Complemento:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   6
         Left            =   240
         TabIndex        =   75
         Top             =   1920
         Width           =   1410
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   10
         Left            =   8910
         TabIndex        =   74
         Top             =   1560
         Width           =   420
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   11
         Left            =   8565
         TabIndex        =   73
         Top             =   2280
         Width           =   765
      End
   End
   Begin VB.Frame FrameCadastroClientes 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   4695
      Left            =   3720
      TabIndex        =   33
      Top             =   8520
      Visible         =   0   'False
      Width           =   10575
      Begin VB.TextBox txtEstadoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   44
         ToolTipText     =   "Informe o Estado do Cliente"
         Top             =   2640
         Width           =   735
      End
      Begin VB.TextBox txtCidadeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6195
         MaxLength       =   50
         TabIndex        =   43
         ToolTipText     =   "Informe a Cidade do Cliente"
         Top             =   2640
         Width           =   2175
      End
      Begin VB.TextBox txtBairroCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   42
         ToolTipText     =   "Informe o Bairro do Cliente"
         Top             =   2640
         Width           =   2175
      End
      Begin VB.TextBox txtComplementoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   41
         ToolTipText     =   "Informe o complemento do Cliente (ex. referência, segundo número, lote, quadra)."
         Top             =   2280
         Width           =   6615
      End
      Begin VB.TextBox txtNroCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   10
         TabIndex        =   40
         ToolTipText     =   "Informe o número do endereço do Cliente"
         Top             =   1920
         Width           =   735
      End
      Begin VB.TextBox txtEnderecoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   100
         TabIndex        =   39
         ToolTipText     =   "Informe o Endereço do Cliente"
         Top             =   1920
         Width           =   6615
      End
      Begin VB.TextBox txtNomeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1755
         MaxLength       =   80
         TabIndex        =   38
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome do Cliente"
         Top             =   1200
         Width           =   6615
      End
      Begin VB.TextBox txtInscricaoEstadualCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6480
         MaxLength       =   20
         TabIndex        =   37
         ToolTipText     =   "Informe RG/IE do Cliente"
         Top             =   840
         Width           =   1935
      End
      Begin VB.TextBox txtCnpjCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   36
         ToolTipText     =   "Informe CPF/CNPJ do Cliente"
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox txtCelularCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6195
         MaxLength       =   20
         TabIndex        =   35
         ToolTipText     =   "Informe Celular do Cliente"
         Top             =   3000
         Width           =   2175
      End
      Begin VB.TextBox txtTelefoneCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   34
         ToolTipText     =   "Informe Telefone do Cliente"
         Top             =   3000
         Width           =   2175
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   24
         Left            =   8880
         TabIndex        =   45
         ToolTipText     =   "Sair "
         Top             =   3720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Orcamento2.frx":72494
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   25
         Left            =   6720
         TabIndex        =   46
         ToolTipText     =   "Liberar Aumento de Crédito"
         Top             =   3720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Confirma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":725F3
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MaskCepCliente 
         Height          =   300
         Left            =   1755
         TabIndex        =   47
         ToolTipText     =   "Informe o número do CEP do Informe Telefone do Cliente"
         Top             =   1560
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#####-###"
         PromptChar      =   "_"
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   2
         Left            =   8565
         TabIndex        =   60
         Top             =   2640
         Width           =   765
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   3
         Left            =   8910
         TabIndex        =   59
         Top             =   1920
         Width           =   420
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Complemento:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   12
         Left            =   240
         TabIndex        =   58
         Top             =   2280
         Width           =   1410
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   13
         Left            =   5340
         TabIndex        =   57
         Top             =   2640
         Width           =   750
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cep:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   14
         Left            =   1185
         TabIndex        =   56
         Top             =   1560
         Width           =   465
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   15
         Left            =   1005
         TabIndex        =   55
         Top             =   2640
         Width           =   645
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   16
         Left            =   645
         TabIndex        =   54
         Top             =   1920
         Width           =   1005
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Cadastro Rápido de Clientes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   375
         Left            =   2880
         TabIndex        =   53
         Top             =   240
         Width           =   3975
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   17
         Left            =   960
         TabIndex        =   52
         Top             =   1200
         Width           =   630
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "RG/I.E:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   31
         Left            =   5640
         TabIndex        =   51
         Top             =   840
         Width           =   705
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CPF/CNPJ:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   18
         Left            =   480
         TabIndex        =   50
         Top             =   840
         Width           =   1170
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Celular:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Left            =   5400
         TabIndex        =   49
         Top             =   3000
         Width           =   750
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefone:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Left            =   720
         TabIndex        =   48
         Top             =   3000
         Width           =   945
      End
   End
   Begin VB.Frame FrameImprimirContrato 
      Height          =   8175
      Left            =   120
      TabIndex        =   28
      Top             =   9120
      Visible         =   0   'False
      Width           =   13815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   28
         Left            =   7920
         TabIndex        =   29
         ToolTipText     =   "Imprime contrato sem patrimonios"
         Top             =   1920
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Imprimir Sem Patrimonios"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":7290D
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   29
         Left            =   3480
         TabIndex        =   30
         ToolTipText     =   "Imprime contrato com patrimonios"
         Top             =   1920
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Imprimir com Patrimonios"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":72C27
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   30
         Left            =   5640
         TabIndex        =   31
         ToolTipText     =   "Sair Sem Imprimir Contrato"
         Top             =   4080
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Sair sem Imprimir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":72F41
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Imprimir Contrato"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   360
         Index           =   20
         Left            =   3720
         TabIndex        =   32
         Top             =   720
         Width           =   6045
      End
   End
   Begin VB.Frame FrameGerarDuplicata 
      Height          =   8175
      Left            =   840
      TabIndex        =   21
      Top             =   120
      Visible         =   0   'False
      Width           =   14415
      Begin VB.TextBox txtDescricaoFatura 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1500
         Left            =   3120
         MultiLine       =   -1  'True
         TabIndex        =   22
         Tag             =   "C"
         Top             =   6000
         Width           =   8895
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   31
         Left            =   7920
         TabIndex        =   23
         ToolTipText     =   "Gerar Fatura Serie R"
         Top             =   1920
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Gerar Fatura Serie R"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":730A0
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   32
         Left            =   3480
         TabIndex        =   24
         ToolTipText     =   "Gerar Fatura Serie F"
         Top             =   1920
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Gerar Fatura Serie F"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":733BA
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   33
         Left            =   5640
         TabIndex        =   25
         ToolTipText     =   "Sair Sem Gerar Fatura"
         Top             =   4080
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Sair "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":736D4
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Gerar Fatura"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   360
         Index           =   21
         Left            =   3720
         TabIndex        =   27
         Top             =   720
         Width           =   6045
      End
      Begin VB.Label labDescricaoFatura 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição na Fatura"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   360
         Left            =   3120
         TabIndex        =   26
         Top             =   5640
         Width           =   6045
      End
   End
   Begin VB.Frame FrameCancelamento 
      Height          =   8175
      Left            =   0
      TabIndex        =   16
      Top             =   7680
      Visible         =   0   'False
      Width           =   15495
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   34
         Left            =   8760
         TabIndex        =   17
         ToolTipText     =   "Cancelar Fatura"
         Top             =   1920
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Cancelar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":73833
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   35
         Left            =   4320
         TabIndex        =   18
         ToolTipText     =   "Cancelar Pedido"
         Top             =   1920
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Cancelar Pedido"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":73B4D
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   36
         Left            =   6480
         TabIndex        =   19
         ToolTipText     =   "Sair sem Cancelar"
         Top             =   4080
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Sair "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":73E67
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cancelar Fatura ou Pedido"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   360
         Index           =   22
         Left            =   4560
         TabIndex        =   20
         Top             =   720
         Width           =   6045
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4695
      Left            =   0
      TabIndex        =   99
      Top             =   3360
      Width           =   12045
      _ExtentX        =   21246
      _ExtentY        =   8281
      _Version        =   393216
      Tab             =   1
      TabHeight       =   520
      ForeColor       =   16711680
      TabCaption(0)   =   "Equipamentos"
      TabPicture(0)   =   "Vendas_Orcamento2.frx":73FC6
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "PictureObservacaoEquipamentos"
      Tab(0).Control(1)=   "PictureObservacaoAcessorio"
      Tab(0).Control(2)=   "FrameDevolvido"
      Tab(0).Control(3)=   "ComboPatrimonios"
      Tab(0).Control(4)=   "mcroundbuttonObservacoes(0)"
      Tab(0).Control(5)=   "MSHFlexGridOrcamento"
      Tab(0).Control(6)=   "MSHFlexGridAcessorios"
      Tab(0).Control(7)=   "mcroundbuttonObservacoes(1)"
      Tab(0).Control(8)=   "LabelOrcamento(7)"
      Tab(0).Control(9)=   "LabelOrcamento(0)"
      Tab(0).ControlCount=   10
      TabCaption(1)   =   "Condições de Pagamento"
      TabPicture(1)   =   "Vendas_Orcamento2.frx":73FE2
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "LabelEstoque(8)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "LabelEstoque(4)"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "LabelEstoque(7)"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "LabelOrcamento(20)"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "LabelOrcamento(16)"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "mcroundbuttonMenu(26)"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "ComboBanco"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "ComboNaturezaOperacao"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "ComboSubGrupo"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "mcroundbuttonMenu(14)"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "mcroundbuttonMenu(13)"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "MSHFlexGridPagamento"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "txtCondicoesPagamento"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).ControlCount=   13
      TabCaption(2)   =   "Frete Obra"
      TabPicture(2)   =   "Vendas_Orcamento2.frx":73FFE
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame4"
      Tab(2).ControlCount=   1
      Begin VB.PictureBox PictureObservacaoEquipamentos 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Height          =   1695
         Left            =   -67080
         ScaleHeight     =   1695
         ScaleWidth      =   3735
         TabIndex        =   130
         Top             =   720
         Visible         =   0   'False
         Width           =   3735
         Begin VB.TextBox txtObservacaoEquipamentos 
            Height          =   1215
            Left            =   0
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   131
            ToolTipText     =   "Observação do Equipamento. Para criar novas linhas pressione a junção CTRL + Enter"
            Top             =   0
            Width           =   3735
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonSairObservacoes 
            Height          =   375
            Index           =   0
            Left            =   2160
            TabIndex        =   132
            ToolTipText     =   "Sair da janela de observação do equipamento."
            Top             =   1320
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   661
            Caption         =   "Sair >>"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   14215660
         End
      End
      Begin VB.PictureBox PictureObservacaoAcessorio 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         Height          =   1575
         Left            =   -66840
         ScaleHeight     =   1575
         ScaleWidth      =   3735
         TabIndex        =   127
         Top             =   3000
         Visible         =   0   'False
         Width           =   3735
         Begin VB.TextBox txtObservacaoAcessorio 
            Height          =   975
            Left            =   0
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   128
            ToolTipText     =   "Observação da Mão de Obra. Para criar novas linhas pressione a junção CTRL + Enter"
            Top             =   0
            Width           =   3735
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonSairObservacoes 
            Height          =   375
            Index           =   1
            Left            =   2160
            TabIndex        =   129
            ToolTipText     =   "Sair da janela de observação do mão de Obra."
            Top             =   1200
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   661
            Caption         =   "Sair >>"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   14215660
         End
      End
      Begin VB.Frame Frame4 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   104
         Top             =   360
         Width           =   11775
         Begin VB.TextBox txtValorFrete 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            MaxLength       =   20
            TabIndex        =   116
            ToolTipText     =   "Valor do Frete"
            Top             =   1320
            Width           =   1665
         End
         Begin VB.TextBox txtObservacaoFatura 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            MaxLength       =   100
            TabIndex        =   115
            ToolTipText     =   "Observação Fatura"
            Top             =   2040
            Width           =   8505
         End
         Begin VB.TextBox txtLocalEntrega 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            MaxLength       =   100
            TabIndex        =   114
            ToolTipText     =   "Local de Entrega"
            Top             =   2400
            Width           =   8505
         End
         Begin VB.Frame Frame5 
            Caption         =   "Frete Por Conta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   615
            Left            =   7200
            TabIndex        =   111
            Top             =   240
            Width           =   3135
            Begin VB.OptionButton OptFrete 
               Caption         =   "Emitente"
               ForeColor       =   &H80000001&
               Height          =   255
               Index           =   1
               Left            =   1920
               TabIndex        =   113
               Top             =   240
               Width           =   1095
            End
            Begin VB.OptionButton OptFrete 
               Caption         =   "Destinatário"
               ForeColor       =   &H80000001&
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   112
               Top             =   240
               Value           =   -1  'True
               Width           =   1215
            End
         End
         Begin VB.Frame Frame6 
            Caption         =   "Seguro"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   615
            Left            =   3840
            TabIndex        =   108
            Top             =   240
            Width           =   3135
            Begin VB.OptionButton OptSeguro 
               Caption         =   "Não"
               ForeColor       =   &H80000001&
               Height          =   315
               Index           =   0
               Left            =   1320
               TabIndex        =   110
               Top             =   220
               Value           =   -1  'True
               Width           =   1215
            End
            Begin VB.OptionButton OptSeguro 
               Caption         =   "Sim"
               ForeColor       =   &H80000001&
               Height          =   255
               Index           =   1
               Left            =   2160
               TabIndex        =   109
               Top             =   240
               Width           =   615
            End
         End
         Begin VB.TextBox txtComprador 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            MaxLength       =   80
            TabIndex        =   107
            ToolTipText     =   "Comprador"
            Top             =   1680
            Width           =   8505
         End
         Begin VB.TextBox txtValorSeguro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   5280
            MaxLength       =   20
            TabIndex        =   106
            ToolTipText     =   "Valor do Seguro"
            Top             =   1320
            Width           =   1665
         End
         Begin VB.TextBox txtPedidoCliente 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   8880
            MaxLength       =   15
            TabIndex        =   105
            ToolTipText     =   "Valor do Seguro"
            Top             =   1320
            Width           =   1425
         End
         Begin rdActiveDate.ActiveDate ActDataEntrega 
            Height          =   315
            Left            =   1800
            TabIndex        =   117
            ToolTipText     =   "Data de Entrega"
            Top             =   600
            Width           =   1665
            _ExtentX        =   2937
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
            Text            =   " "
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
         Begin SimpleCombo.Combo ComboTransportadora 
            Height          =   315
            Left            =   1800
            TabIndex        =   118
            ToolTipText     =   "Transportadora"
            Top             =   960
            Width           =   4215
            _ExtentX        =   7435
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
            Caption         =   "Data de Entrega:"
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
            Left            =   240
            TabIndex        =   126
            Top             =   600
            Width           =   1515
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Transportadora:"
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
            Left            =   240
            TabIndex        =   125
            Top             =   960
            Width           =   1455
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Frete:"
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
            Index           =   21
            Left            =   720
            TabIndex        =   124
            Top             =   1320
            Width           =   1035
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Obs. Fatura:"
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
            Index           =   22
            Left            =   600
            TabIndex        =   123
            Top             =   2040
            Width           =   1080
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Local de Entrega:"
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
            Index           =   23
            Left            =   120
            TabIndex        =   122
            Top             =   2400
            Width           =   1575
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Comprador:"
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
            Index           =   24
            Left            =   600
            TabIndex        =   121
            Top             =   1680
            Width           =   1065
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Seguro:"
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
            Index           =   25
            Left            =   3960
            TabIndex        =   120
            Top             =   1320
            Width           =   1230
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Pedido Cliente:"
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
            Index           =   12
            Left            =   7440
            TabIndex        =   119
            Top             =   1320
            Width           =   1365
         End
      End
      Begin VB.TextBox txtCondicoesPagamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5280
         MaxLength       =   20
         TabIndex        =   103
         ToolTipText     =   "Condições de Pagamento"
         Top             =   600
         Width           =   3255
      End
      Begin VB.Frame FrameDevolvido 
         Caption         =   "Devolvido"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   1815
         Left            =   -67320
         TabIndex        =   101
         Top             =   720
         Visible         =   0   'False
         Width           =   4335
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridDevolvido 
            Height          =   1455
            Left            =   120
            TabIndex        =   102
            ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
            Top             =   240
            Width           =   4140
            _ExtentX        =   7303
            _ExtentY        =   2566
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   8421504
            ForeColorFixed  =   12582912
            BackColorSel    =   16777215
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
      End
      Begin SimpleCombo.Combo ComboPatrimonios 
         Height          =   315
         Left            =   -74880
         TabIndex        =   100
         ToolTipText     =   "Escolha um patrimonio disponivel."
         Top             =   1320
         Visible         =   0   'False
         Width           =   2325
         _ExtentX        =   4101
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
      Begin mccommandv102.mcroundbutton mcroundbuttonObservacoes 
         Height          =   375
         Index           =   0
         Left            =   -66840
         TabIndex        =   133
         ToolTipText     =   "Permite abrir janela para observação do equipamento."
         Top             =   360
         Visible         =   0   'False
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   661
         Caption         =   "Observação Equipamentos"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridOrcamento 
         Height          =   1815
         Left            =   -74880
         TabIndex        =   134
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   720
         Width           =   11820
         _ExtentX        =   20849
         _ExtentY        =   3201
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridAcessorios 
         Height          =   1575
         Left            =   -74880
         TabIndex        =   135
         ToolTipText     =   "Grade de Acessórios. Clique duas vezes para excluir."
         Top             =   3000
         Width           =   11820
         _ExtentX        =   20849
         _ExtentY        =   2778
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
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
      Begin mccommandv102.mcroundbutton mcroundbuttonObservacoes 
         Height          =   375
         Index           =   1
         Left            =   -66360
         TabIndex        =   136
         ToolTipText     =   "Permite abrir janela para observação do Mão de Obra."
         Top             =   2640
         Visible         =   0   'False
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   661
         Caption         =   "Observação Mão de Obra"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPagamento 
         Height          =   1575
         Left            =   4080
         TabIndex        =   137
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   2160
         Width           =   4500
         _ExtentX        =   7938
         _ExtentY        =   2778
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   13
         Left            =   3720
         TabIndex        =   138
         ToolTipText     =   "Imprime a Fatura"
         Top             =   3960
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1085
         Caption         =   "Gerar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":7401A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   14
         Left            =   6600
         TabIndex        =   139
         ToolTipText     =   "Consulta a Fatura"
         Top             =   3960
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1085
         Caption         =   "Consultar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":748F4
         BackColor       =   14215660
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   5280
         TabIndex        =   140
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   960
         Width           =   3255
         _ExtentX        =   5741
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
      Begin SimpleCombo.Combo ComboNaturezaOperacao 
         Height          =   315
         Left            =   5280
         TabIndex        =   141
         ToolTipText     =   "Transportadora"
         Top             =   1680
         Width           =   3255
         _ExtentX        =   5741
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
      Begin SimpleCombo.Combo ComboBanco 
         Height          =   315
         Left            =   5280
         TabIndex        =   142
         ToolTipText     =   "Inform o Banco para o Financeiro"
         Top             =   1320
         Width           =   3255
         _ExtentX        =   5741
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   26
         Left            =   9240
         TabIndex        =   143
         ToolTipText     =   "Gerar Boleto"
         Top             =   3840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Gerar Boleto"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamento2.frx":74DF3
         BackColor       =   14215660
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Acessórios"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   435
         Index           =   7
         Left            =   -75000
         TabIndex        =   150
         Top             =   2640
         Width           =   11400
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
         ForeColor       =   &H00800000&
         Height          =   435
         Index           =   0
         Left            =   -75000
         TabIndex        =   149
         Top             =   360
         Width           =   11400
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Condições de Pagamento:"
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
         Index           =   16
         Left            =   2760
         TabIndex        =   148
         Top             =   600
         Width           =   2400
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ex.: 15/28/35"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   20
         Left            =   8760
         TabIndex        =   147
         Top             =   600
         Width           =   1320
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Sub-Grupo Financeiro:"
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
         Left            =   3120
         TabIndex        =   146
         Top             =   960
         Width           =   2010
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Nat. Operação:"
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
         Left            =   3840
         TabIndex        =   145
         Top             =   1680
         Width           =   1365
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco:"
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
         Left            =   4560
         TabIndex        =   144
         Top             =   1320
         Width           =   630
      End
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   15
      Left            =   120
      TabIndex        =   230
      ToolTipText     =   "Temo de Entrega"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Termo Entrega"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamento2.frx":752E2
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   16
      Left            =   2040
      TabIndex        =   231
      ToolTipText     =   "Temo de Retira"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Termo Retira"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamento2.frx":77A94
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   11
      Left            =   3960
      TabIndex        =   232
      ToolTipText     =   "Imprime Contrato"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Contrato"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamento2.frx":7A246
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   27
      Left            =   5880
      TabIndex        =   233
      ToolTipText     =   "Imprime Contrato"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Comprovante"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamento2.frx":7C9F8
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   15480
      Y1              =   8160
      Y2              =   8160
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   13920
      TabIndex        =   236
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   8280
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Label LblEquipamentosDevolvidos 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Equipamentos Devolvidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   435
      Left            =   8520
      TabIndex        =   235
      Top             =   8280
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.Label lblCorDevolvida 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   8280
      TabIndex        =   234
      Top             =   8280
      Visible         =   0   'False
      Width           =   375
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Dim FSO As New FileSystemObject

Dim rstOrcamento As New ADODB.Recordset
Dim rstOrcamentoEquipamento As New ADODB.Recordset
Dim rstOrcamentoAcessorios As New ADODB.Recordset
Dim rstContratoEncerrado As New ADODB.Recordset
Dim rstOrdemServico As New ADODB.Recordset
Dim rstPatrimonio As New ADODB.Recordset
Dim cmdPatrimonio As New ADODB.Command
Dim rstCarregaPatrimonio As New ADODB.Recordset
Dim cmdCarregaPatrimonio As New ADODB.Command
Dim rstAtualizaPatrimonio As New ADODB.Recordset
Dim cmdAtualizaPatrimonio As New ADODB.Command
Dim rstContratosLancados As New ADODB.Recordset
Dim cmdContratosLancados As New ADODB.Command
Dim cmdVerificaObraZero As New ADODB.Command
Dim rstVerificaObraZero As New ADODB.Recordset
Dim cmdVerificaClienteZero As New ADODB.Command
Dim rstVerificaClienteZero As New ADODB.Recordset
Dim sqlOrcamento As String
Dim sqlOrcamentoEquipamento As String
Dim sqlOrcamentoAcessorio As String
Dim IDOrcamento As Long
Dim IDObra As Long
Dim FlagEquipamentoValor As Boolean
Dim FlagAcessorio As Boolean
Dim CountLine As Long
Dim CountForColors As Integer
Dim CountForItens As Integer
Dim VersaoWin As String
Dim axUltimaFatura As Long
Dim GerouFatura As Boolean
Dim aDiaFatura() As Integer
Dim LiUltimosOrcamentosID  As ListItem
Dim WhereIm As Boolean
Dim WhereAcessorios As Boolean
Dim axControlarEstoque As Boolean
Dim axDescricaoUnicaFatura As Boolean
Dim DadosCliente As String
Dim Erro As String
Dim DataBase As Date
Dim CodigoBarraComDigito As String
Dim FatorVencimento  As String
Dim ValorBoleto As String
Dim ValorBoletoCodigoBarra As String
Dim Agencia As String
Dim Carteira As String
Dim ContaCorrente As String
Dim NossoNumero As Long
Dim NomeCliente As String
Dim CNPJ As String
Dim IE As String
Dim Endereco As String
Dim numero As String
Dim Complemento As String
Dim Cep As String
Dim Cidade As String
Dim Bairro As String
Dim Estado As String
Dim TipoGerarFatura As String
Dim sqlUltimaFatura As String
Dim FaturaCancelada As String
Dim DataFaturaCancelada As String
Dim FaturaUnificada As Boolean
Dim IDFaturaUnificada As Long
Dim IDFaturaUnificadaCancelada As Long
Dim ADataE As Date
Private Sub SVerificaClienteBloqueado()
          Dim rstVerificaClienteBloqueado As New ADODB.Recordset
          Dim cmdVerificaClienteBloqueado As New ADODB.Command
            
            
          Set cmdVerificaClienteBloqueado.ActiveConnection = CnnConexao
              cmdVerificaClienteBloqueado.CommandText = "SP_ReturnSituacaoCliente"
          Set rstVerificaClienteBloqueado = cmdVerificaClienteBloqueado.Execute(, comboCliente.ID, adCmdStoredProc)
          With rstVerificaClienteBloqueado
               If .RecordCount > 0 Then
                  Do While Not .EOF
                      If !ID_Situacao = 2 Then
                            MsgBox "Cliente Bloqueado. Motivo " & !Motivo, vbExclamation + vbOKOnly, "Cliente com Bloqueio"
                            comboCliente.SetFocus
                            Exit Sub
                      End If
                  Loop
               End If
          End With
End Sub


Private Sub SCorPelaRequisicaoAcessorio()
         'Muda a cor da mão de obra com requisicao
         Dim CountForAcessorio As Integer
         
         With MSHFlexGridAcessorios
              For CountForAcessorio = 1 To .Rows - 1
                  If .TextMatrix(CountForAcessorio, 1) <> vbNullString Then
                    If .TextMatrix(CountForAcessorio, 10) = 1 Then
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountForAcessorio
                              .Col = CountForColors
                              '.CellBackColor = vbRed
                              .CellFontBold = True
                              .CellForeColor = vbRed
                          Next
                       Else
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountForAcessorio
                              .Col = CountForColors
                              .CellFontBold = False
                              .CellBackColor = RGB(255, 223, 85)
                          Next
                       End If
                   End If
              Next
         End With
End Sub

Private Sub SCorPelaRequisicaoItens()
         'Muda a cor dos Equipamentos Devolvidos
         Dim CountForItens As Integer
         Dim CountForColors As Integer
         With MSHFlexGridOrcamento
              For CountForItens = 1 To .Rows - 1
                  If .TextMatrix(CountForItens, 1) <> vbNullString Then
                        If .TextMatrix(CountForItens, 11) <> "" Then
                                If .TextMatrix(CountForItens, 11) > 0 Then
                                   For CountForColors = 1 To .Cols - 1
                                       .Row = CountForItens
                                       .Col = CountForColors
                                      '.CellBackColor = vbRed    'RGB(255, 223, 85)
                                       .CellForeColor = vbRed
                                   Next
                                Else
                                   For CountForColors = 1 To .Cols - 1
                                       .Row = CountForItens
                                       .Col = CountForColors
                                       .CellBackColor = RGB(255, 223, 85)
                                   Next
                                End If
                          Else
                          For CountForColors = 1 To .Cols - 1
                                       .Row = CountForItens
                                       .Col = CountForColors
                                       .CellBackColor = RGB(255, 223, 85)
                                   Next
                          End If
                                
                  End If
              Next
         End With
End Sub

Private Sub SObservacaoEquipamento()
        With PictureObservacaoEquipamentos
            'Posicionamento
            .Height = 2775
            .Left = 7560
            .Top = 1800
            .Width = 3735
            .Visible = True
        End With
        txtObservacaoEquipamentos.SetFocus
End Sub

Private Sub SObservacaoAcessorio()
        With PictureObservacaoAcessorio
            'Posicionamento
            .Height = 2295
            .Left = 7560
            .Top = 4920
            .Width = 3735
            .Visible = True
        End With
        txtObservacaoAcessorio.SetFocus
End Sub

Private Sub SDiasParaFaturar(argCondicao As String)
          Dim CountBarra As Integer
          Dim BarraContada As String
          Dim CountValido As Integer
          
          On Error GoTo errSDiasParaFaturar
          For CountBarra = 1 To Len(argCondicao)
               If Mid$(argCondicao, CountBarra, 1) = "/" Then
                  CountValido = CountValido + 1
                  ReDim Preserve aDiaFatura(CountValido)
                  aDiaFatura(CountValido) = CDbl(BarraContada)
                  Let BarraContada = vbNullString
               Else
                   BarraContada = BarraContada & Mid$(argCondicao, CountBarra, 1)
               End If
          Next
          
errSDiasParaFaturar:
                 S_EndOFMessage
End Sub
Private Sub SContratosLancados(argContrato As String)
         
        On Error GoTo erroContratosLancados

         If Len(Trim(txtContratoRenovar.Text)) = 0 Then
                S_ErroBox "Não foi informado o Contrato a ser renovado.", _
                          "Informe o contrato.", _
                          "Consistencia de Dados..."
                Exit Sub
          End If
          
          SGradeRenovacaoContratos
        
          Set cmdContratosLancados.ActiveConnection = CnnConexao
              cmdContratosLancados.CommandText = "SP_ReturnContratosRenovacao"
          Set rstContratosLancados = cmdContratosLancados.Execute(, txtContratoRenovar.Text, adCmdStoredProc)
          With rstContratosLancados
               If .RecordCount > 0 Then
                     txtClienteRenovacao.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                     txtObraRenovacao.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                     .MoveFirst
                     Do While Not .EOF
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 0) = !ID_Orcamento
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 1) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 2) = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 3) = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 4) = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 5) = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 6) = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 7) = Format(IIf(IsNull(!TotalOrcamento), vbNullString, !TotalOrcamento), cMaskCurrency)
                            MSHFlexGridRenovacao.AddItem vbNullString
                            .MoveNext
                           
                     Loop
                     .Close
               Else
                    S_ErroBox "Contrato não encontrado.", _
                               "Verifique o numero do contrato digitado.", _
                               "Consistencia de Dados..."
                    txtContratoRenovar.SetFocus
               End If
          End With
          
          
erroContratosLancados:
        S_EndOFMessage
End Sub
Private Sub SCondicaoDePagamento()
          Dim NovoValor As Currency
          Dim CountVezes As Integer
          
          
          If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          
          If Len(Trim(actDataInicioContrato.Text)) = 0 Then
                S_ErroBox "Não foi informada a Data de Inicio do Contrato.", _
                          "Informe a data de inicio do contrato.", _
                          "Consistencia de Dados..."
                Exit Sub
          End If
          
          SGradeCondicoesPagamento
          With MSHFlexGridPagamento
               .Row = 1
               If InStr(1, UCase(txtCondicoesPagamento.Text), "VISTA") > 0 Then
                  .TextMatrix(.Row, 0) = Format(LabelTotalOrcamento.Caption, cMaskCurrency)
                  .TextMatrix(.Row, 1) = Format(Date, cMaskDateFour)
                  .TextMatrix(.Row, 2) = F_Week(Format(Date, cMaskDateFour), IniToShowExtenseDate)
               Else
                  'Trazer os dias e quantidade
                  SDiasParaFaturar txtCondicoesPagamento.Text & "/"
                  Let NovoValor = Round(CDbl(LabelTotalOrcamento.Caption) / UBound(aDiaFatura), 2)
                  For CountVezes = 1 To UBound(aDiaFatura)
                      If CountVezes = 1 Then
                         If (NovoValor * UBound(aDiaFatura)) <> CDbl(LabelTotalOrcamento.Caption) Then
                            .TextMatrix(CountVezes, 0) = Format(NovoValor + CDbl(LabelTotalOrcamento.Caption) - (NovoValor * UBound(aDiaFatura)), cMaskCurrency)
                         Else
                            .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                         End If
                      Else
                         .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                      End If
                              
                      ' Validar a data pelo Fim de Semana
                      If Val(aDiaFatura(CountVezes)) = 0 Then
                            ADataE = (CDate(actDataInicioContrato.Text) + (aDiaFatura(CountVezes)))
                      Else
                            ADataE = (CDate(actDataInicioContrato.Text) + (aDiaFatura(CountVezes) - 1))
                      End If
                      Do While True
                               If Is_EndOFWeek(ADataE) Then
                                      If IniHolidayAfter Then
                                         ADataE = F_NewDate(ADataE, "+")
                                      ElseIf IniHolidayBefore Then
                                             ADataE = F_NewDate(ADataE, "-")
                                      ElseIf IniHolidayToAccept Then
                                             Exit Do
                                      End If
                               Else
                                      Exit Do
                               End If
                      Loop
                     
                      
                      .TextMatrix(CountVezes, 1) = Format(ADataE, cMaskDateFour)
                      .TextMatrix(CountVezes, 2) = F_Week(ADataE, IniToShowExtenseDate)
                      .AddItem vbNullString
                  Next
                  S_FlexColor &HE0E0E0, &H80000005, MSHFlexGridPagamento
                         
                  .Row = 1: .Col = 1
                  .SetFocus
               End If
          End With
          
          S_EndOFMessage
End Sub

Private Function FReturnValorFaixa(argEquipamento As Integer, argDias As Integer) As Currency
      
        
        Dim rstFaixa As New ADODB.Recordset
        Dim cmdFaixa As New ADODB.Command
        Dim FaixaAnterior As Integer
        
        Set cmdFaixa.ActiveConnection = CnnConexao
            cmdFaixa.CommandText = "SPVendas_ReturnProdutosFaixas"
        Set rstFaixa = cmdFaixa.Execute(, Array(argEquipamento, EmpresaID), adCmdStoredProc)
        With rstFaixa
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         If argDias = !Faixa Then
                            FReturnValorFaixa = !Valor
                            Exit Function
                         Else
                            FaixaAnterior = !Faixa
                         End If
                         
                         .MoveNext
                Loop
             End If
        End With
        
        FReturnValorFaixa = 0
End Function
Private Sub ScomboObra()
                  
                  Dim rstObra As New ADODB.Recordset
                  Dim cmdObra As New ADODB.Command
                  comboObra.Clear
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = "SP_ReturnObrasCliente"
                  Set rstObra = cmdObra.Execute(, comboCliente.ID, adCmdStoredProc)
                  With rstObra
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboObra.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstObra = Nothing
                       Set cmdObra = Nothing
                  End With
                  If IDObra > 0 Then comboObra.ID = IDObra
End Sub
Private Sub ScomboCliente()
                  Dim rstClienteNovo As New ADODB.Recordset
                  Dim cmdClienteNovo As New ADODB.Command
                  
                  Set cmdClienteNovo.ActiveConnection = CnnConexao
                      cmdClienteNovo.CommandText = "SPVendas_ReturnCadastroCliente"
                  Set rstClienteNovo = cmdClienteNovo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstClienteNovo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstClienteNovo = Nothing
                       Set cmdClienteNovo = Nothing
                  End With
End Sub
Private Sub SCombos()
        S_Message "Carregando clientes"
                  Dim rstClientes As New ADODB.Recordset
                  Dim cmdClientes As New ADODB.Command
                  
                  Set cmdClientes.ActiveConnection = CnnConexao
                      cmdClientes.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
                  Set rstClientes = cmdClientes.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstClientes
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstClientes = Nothing
                       Set cmdClientes = Nothing
                  End With
                  
        S_Message "Carregando Obras"
                  Dim rstObra As New ADODB.Recordset
                  Dim cmdObra As New ADODB.Command
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroObras_Code", "SPVendas_ReturnCadastroObras")
                  Set rstObra = cmdObra.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstObra
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboObra.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstObra = Nothing
                       Set cmdObra = Nothing
                  End With
                  
        S_Message "Carregando Vendedores"
                  Dim rstVendedores As New ADODB.Recordset
                  Dim cmdVendedores As New ADODB.Command
                  
                  Set cmdVendedores.ActiveConnection = CnnConexao
                      cmdVendedores.CommandText = "Pesquisa_Representante"
                  Set rstVendedores = cmdVendedores.Execute(, , adCmdStoredProc)
                  With rstVendedores
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboVendedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstVendedores = Nothing
                       Set cmdVendedores = Nothing
                  End With
                  
         S_Message "Carregando Transportadoras"
                  Dim rstTransportadoras As New ADODB.Recordset
                  Dim cmdTransportadoras As New ADODB.Command
                  
                  Set cmdTransportadoras.ActiveConnection = CnnConexao
                      cmdTransportadoras.CommandText = "SP_Transportadora"
                  Set rstTransportadoras = cmdTransportadoras.Execute(, , adCmdStoredProc)
                  With rstTransportadoras
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboTransportadora.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstTransportadoras = Nothing
                       Set cmdTransportadoras = Nothing
                  End With
       
           S_Message "Carregando Natureza de Operação"
                  Dim rstNaturezaOperacao As New ADODB.Recordset
                  Dim cmdNaturezaOperacao As New ADODB.Command
                  
                  Set cmdNaturezaOperacao.ActiveConnection = CnnConexao
                      cmdNaturezaOperacao.CommandText = "SPReturn_TabelaNaturezaOperacao"
                  Set rstNaturezaOperacao = cmdNaturezaOperacao.Execute(, , adCmdStoredProc)
                  With rstNaturezaOperacao
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboNaturezaOperacao.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstNaturezaOperacao = Nothing
                       Set cmdNaturezaOperacao = Nothing
                  End With
                  
      S_Message "Carregando SubGrupo"
                  Dim rstSubGrupo As New ADODB.Recordset
                  Dim cmdSubGrupo As New ADODB.Command
                  
                  Set cmdSubGrupo.ActiveConnection = CnnConexao
                      cmdSubGrupo.CommandText = "SPReturn_TabelaSubGrupo"
                  Set rstSubGrupo = cmdSubGrupo.Execute(, , adCmdStoredProc)
                  With rstSubGrupo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboSubGrupo.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstSubGrupo = Nothing
                       Set cmdSubGrupo = Nothing
                  End With
      S_Message "Carregando Bancos..."
               Dim rstBancos As New ADODB.Recordset
               Dim cmdBancos As New ADODB.Command
               
               Set cmdBancos.ActiveConnection = CnnConexao
               cmdBancos.CommandText = "Pesquisa_Bancos"
               Set rstBancos = cmdBancos.Execute(, Array(EmpresaID), adCmdStoredProc)
               With rstBancos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstBancos = Nothing
                    Set cmdBancos = Nothing
                 End With
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstOrcamento
               .Requery
                If .RecordCount > 0 Then
                    Select Case IniRegisterPositioning
                           Case Is = 0
                                If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                Stoload
                           Case Is = 1
                                If .RecordCount > 0 Then .MoveFirst: .MoveLast
                                Stoload
                           Case Is = 2
                                SToNew
                    End Select
                Else
                    SToNew
                End If
         End With
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String

          Let Busca = InputBox("Informe o número do Pedido que deseja localizar.", "Busca pelo Número do Pedido.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstOrcamento
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Orcamento=" & Busca
                     If Not .EOF Then
                        Stoload
                     Else
                         S_ErroBox "Nenhum Pedido foi encontrado com o número pedido.", _
                                   "Refaça a busca ou chame relatórios e verique se existe o pedido que procura.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                           "O que foi informado não é número de Pedido.", _
                           "Busca cancelada..."
         End If

        S_EndOFMessage
End Sub

Private Sub ActDataEntrega_GotFocus()
        With ActDataEntrega
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataEntrega_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboTransportadora.SetFocus
End Sub

Private Sub ActDataEntrega_LostFocus()
         ActDataEntrega.BackColor = IniColorLostFocus
End Sub

Private Sub actDataInicioContrato_GotFocus()
        With actDataInicioContrato
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub actDataInicioContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDiasContrato.SetFocus
End Sub

Private Sub actDataInicioContrato_LostFocus()
        actDataInicioContrato.BackColor = IniColorLostFocus
End Sub

Private Sub actDataInicioRenovacao_GotFocus()
         With actDataInicioRenovacao
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataInicioRenovacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtDiasRenovacao.SetFocus
End Sub

Private Sub actDataInicioRenovacao_LostFocus()
        actDataInicioRenovacao.BackColor = IniColorLostFocus
End Sub

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearch
            Select Case Index
                   Case 0 'Cliente
                        .PassVarWhoParameters = "Cadastro_Clientes|ID_Cliente/Fantasia/Nome|ID_Cliente/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboCliente"
                   Case 1 'Obra
                        .PassVarWhoParameters = "Vendas_CadastroObras|ID_Obras/Fantasia/Nome|ID_Obras/Fantasia/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboObra"
                   Case 2 'Estoque
                        .PassVarWhoParameters = "Vendas_ProdutosLocalEstoque|ID_LocalEstoque/Fantasia/Nome|ID_LocalEstoque/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboEstoque"
                   Case 3 'Contato
                        .PassVarWhoParameters = "Vendas_CadastroContrato|ID_Contrato/Nome|ID_Contrato/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboContrato"
                   Case 4 'Condição de Pagamento
                        .PassVarWhoParameters = "Faturamento_TabelaCondicoesDePagamento|ID_CondicaoDePagamento/Descricao|ID_CondicaoDePagamento/Descricao|0|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboCondicoesPagamento"
                   Case 5 'Forma de pagamento
                        .PassVarWhoParameters = "Faturamento_TabelaFormaDePagamento|ID_FormaDePagamento/Descricao|ID_FormaDePagamento/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboFormaPagamento"
            End Select
            .Show
        End With

        S_EndOFMessage
End Sub


Private Sub ChkDadosCliente_Click()
        If ChkDadosCliente.Value = 1 Then
                TxtNomeObra.Text = IIf(IsNull(comboCliente.Text), vbNullString, comboCliente.Text)
                txtEnderecoObra.Text = IIf(IsNull(txtEndereço.Text), vbNullString, txtEndereço.Text)
                txtNroObra.Text = IIf(IsNull(txtNroCliente.Text), vbNullString, txtNroCliente.Text)
                txtBairroObra.Text = IIf(IsNull(txtBairro.Text), vbNullString, txtBairro.Text)
                txtCidadeObra.Text = IIf(IsNull(txtCidade.Text), vbNullString, txtCidade.Text)
                txtEstadoObra.Text = IIf(IsNull(txtEstado.Text), vbNullString, txtEstado.Text)
                MasCepObra.Text = IIf(IsNull(comboCliente.Column(8)), vbNullString, comboCliente.Column(8))
                txtComplementoObra.Text = IIf(IsNull(comboCliente.Column(9)), vbNullString, comboCliente.Column(9))
                txtNroObra.Text = IIf(IsNull(comboCliente.Column(10)), vbNullString, comboCliente.Column(10))
        Else
                TxtNomeObra.Text = vbNullString
                MasCepObra.Mask = vbNullString: MasCepObra.Text = vbNullString: MasCepObra.Mask = cMaskCep
                MasCepObra.Mask = vbNullString
                txtEnderecoObra.Text = vbNullString
                txtNroObra.Text = vbNullString
                txtComplementoObra.Text = vbNullString
                txtBairroObra.Text = vbNullString
                txtCidadeObra.Text = vbNullString
                txtEstadoObra.Text = vbNullString
        End If
        TxtNomeObra.SetFocus
End Sub

Private Sub chkMarcarEquipamentos_Click()
        Dim CountDetalhes As Integer
        Dim Forloop As Integer
        If chkMarcarEquipamentos.Value Then
                  With MSHFlexGridEncerramento
                        For CountDetalhes = 1 To .Rows - 1
                                .Row = CountDetalhes
                                For Forloop = 0 To .Cols - 1
                                     .Col = Forloop
                                     .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                     .CellForeColor = vbBlack 'Muda a Cor da Letra
                                Next
                        Next
                 End With
        Else
                  With MSHFlexGridEncerramento
                          For CountDetalhes = 1 To .Rows - 1
                                .Row = CountDetalhes
                                For Forloop = 0 To .Cols - 1
                                     .Col = Forloop
                                     .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                     .CellForeColor = vbBlack 'Muda a Cor da Letra
                                Next
                          Next
                 End With
        End If
End Sub

Private Sub ComboBanco_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ComboNaturezaOperacao.SetFocus
End Sub

Private Sub comboCliente_LostFocus()
        If comboCliente.ID > 0 Then
           Dim rstUltimosOrcamentos As New ADODB.Recordset
           Dim cmdUltimosOrcamentos As New ADODB.Command
           Dim Contador As Integer
           
           Set cmdUltimosOrcamentos.ActiveConnection = CnnConexao
               cmdUltimosOrcamentos.CommandText = "SPVendas_ReturnUltimosOrcamentos"
           Set rstUltimosOrcamentos = cmdUltimosOrcamentos.Execute(, Array(comboCliente.ID, EmpresaID), adCmdStoredProc)
           With rstUltimosOrcamentos
                SGradeUltimosPedidos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            MSHFlexGridUltimosOrcamentos.Row = MSHFlexGridUltimosOrcamentos.Rows - 1
                            MSHFlexGridUltimosOrcamentos.Col = 1: MSHFlexGridUltimosOrcamentos.Text = F_Zero(CStr(rstUltimosOrcamentos!ID_Orcamento), 5)
                            MSHFlexGridUltimosOrcamentos.Col = 2: MSHFlexGridUltimosOrcamentos.Text = IIf(IsNull(rstUltimosOrcamentos!DataCadastro), vbNullString, rstUltimosOrcamentos!DataCadastro)
                            MSHFlexGridUltimosOrcamentos.AddItem vbNullString

                            .MoveNext
                            Contador = Contador + 1
                            If Contador >= 21 Then Exit Do
                    Loop
                 End If
                 .Close
                 Set rstUltimosOrcamentos = Nothing
                 Set cmdUltimosOrcamentos = Nothing
           End With
        End If
        S_EndOFMessage
End Sub

Private Sub ComboNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If txtFatura.Text = vbNullString Then mcroundbuttonMenu(13).SetFocus
         End If
End Sub


Private Sub ComboPatrimonios_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               With MSHFlexGridOrcamento
                           .TextMatrix(.Row, 3) = ComboPatrimonios.Text
                            ComboPatrimonios.Visible = False
                           .Col = 3: .SetFocus
                End With
         End If
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub ComboTransportadora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorFrete.SetFocus
End Sub

Private Sub ComboVendedor_GotFocus()
        WhereIm = False
End Sub

Private Sub ComboVendedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtContrato.Text = vbNullString Then
                  CommandButtonCadaster(0).SetFocus
              Else
                  actDataInicioContrato.SetFocus
              End If
        End If
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               Case 0
                   If txtContrato.Text <> vbNullString Then Exit Sub
                  
                   Dim rstUltimoContrato As New ADODB.Recordset
                   Dim sqlUltimoContrato As String
                   
                   Let sqlUltimoContrato = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                         "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"

                   Set rstUltimoContrato = CreateObject("ADODB.RecordSet")
                   Set rstUltimoContrato.ActiveConnection = CnnConexao
                   rstUltimoContrato.Open sqlUltimoContrato, , adOpenKeyset, adCmdTable
             
                   With rstUltimoContrato
                        If .RecordCount > 0 Then
                           .MoveLast: .MoveFirst
                      
                           txtContrato.Text = Val(!UltimoContrato) + 1
                           txtContrato.Text = F_Zero(Str(txtContrato.Text), 5)
                           txtSubContrato.Text = "01"
                           
                           !UltimoContrato = txtContrato.Text
                           .Update
                           .Requery
                           
                           actDataInicioContrato.SetFocus
                        End If
                   End With
               Case 1
                        Dim rstTodasObra As New ADODB.Recordset
                        Dim cmdTodasObra As New ADODB.Command
                        
                        Set cmdTodasObra.ActiveConnection = CnnConexao
                            cmdTodasObra.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroObras_Code", "SPVendas_ReturnCadastroObras")
                        Set rstTodasObra = cmdTodasObra.Execute(, Array(EmpresaID), adCmdStoredProc)
                        With rstTodasObra
                             If .RecordCount > 0 Then
                                .MoveLast: .MoveFirst
                                comboObra.DataArray = .GetRows(.RecordCount)
                             End If
                             .Close
                             Set rstTodasObra = Nothing
                             Set cmdTodasObra = Nothing
                        End With
               Case 2
                      FrameCadastroClientes.Visible = True
                      FrameCadastroClientes.Top = 1560
                      txtCnpjCliente.SetFocus
                     
               Case 3
                    If comboCliente.ID > 0 Then
                       FrameCadastroObras.Visible = True
                       FrameCadastroObras.Top = 1560
                       TxtNomeObra.SetFocus
                    Else
                            S_ErroBox "Para cadastrar uma Obra informe o campo Cliente.", _
                                      "Informe o cliente para cadastrar a Obra.", _
                                      "Consistencia de Dados..."
                            Exit Sub
                    End If
               Case 4
                   
               Case 5
                    
        End Select
End Sub

Private Sub LabelTotalOrcamento_Change()
        mcroundbuttonMenu(7).Enabled = CDbl(LabelTotalOrcamento.Caption) > 0
End Sub


Private Sub MasCepObra_GotFocus()
        With MasCepObra
            .SelLength = MasCepObra.MaxLength
            .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub MasCepObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEnderecoObra.SetFocus
End Sub

Private Sub MasCepObra_LostFocus()
        MasCepObra.BackColor = IniColorLostFocus
End Sub


Private Sub MaskCepCliente_GotFocus()
       With MaskCepCliente
            .SelLength = MasCepObra.MaxLength
            .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub MaskCepCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEnderecoCliente.SetFocus
End Sub

Private Sub MaskCepCliente_LostFocus()
         MaskCepCliente.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 37: GerarOrdemServico
               Case 36: FrameCancelamento.Visible = False
               Case 35: SToCancelaPedido
               Case 34: SToCancelaFatura
               Case 33: FrameGerarDuplicata.Visible = False
               Case 32: mcroundbuttonMenu(32).Enabled = False: SGerarFatura 1
               Case 31: mcroundbuttonMenu(31).Enabled = False: SGerarFatura 2
               Case 30: FrameImprimirContrato.Visible = False
               Case 29: SGerarContrato True
               Case 28: SGerarContrato False
               Case 27: GerarComprovante
               Case 26: GerarBoletos
               Case 25: FrameCadastroClientes.Visible = False: SCadastroCliente
               Case 24: FrameCadastroClientes.Visible = False: comboCliente.SetFocus
               Case 23: FrameCadastroObras.Visible = False: SCadastroObra
               Case 22: FrameCadastroObras.Visible = False: comboObra.SetFocus
               Case 21: SRenovacaoContrato
               Case 18: FrameEncerrarContrato.Visible = False
               Case 20: FrameRenovacao.Visible = False
               Case 19: SEncerrarContrato
               Case 17
                    If vrtSituacao.Text = "ENCERRADO" Or vrtSituacao.Text = "CANCELADO" Then
                       S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Encerrado. ", _
                                 "Verifique o Status do Contrato.", _
                                 "Validação de Campo..."
                        Exit Sub
                    End If
                    FrameEncerrarContrato.Visible = True: FrameEncerrarContrato.Top = 0
                    TxtContratoEncerrado.Text = txtContrato.Text & "/" & txtSubContrato.Text: ActDataEncerramentoContrato.Text = Date
                    SCarregarEquipamentosEncerramento
                    txtMotivoEncerramento.SetFocus
               Case 16: STermoEntrega False
               Case 15: STermoEntrega True
               Case 14: SConsultarFatura
               Case 13
                    If MsgBox("Confirma Emissão da Fatura?", _
                               vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                               "Gerar Fatura...") = vbNo Then GoTo GoSToNaoGerar
               
                    mcroundbuttonMenu(13).Enabled = False
                    Dim rstControleSerieFaturas As New ADODB.Recordset
                    Let sqlUltimaFatura = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                           "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
                
                     Set rstControleSerieFaturas = CreateObject("ADODB.RecordSet")
                     Set rstControleSerieFaturas.ActiveConnection = CnnConexao
                         rstControleSerieFaturas.Open sqlUltimaFatura, , adOpenKeyset, adCmdTable
                     With rstControleSerieFaturas
                          If !FlagControleSerieFaturas Then
                                FrameGerarDuplicata.Visible = True:
                                mcroundbuttonMenu(31).Enabled = True: mcroundbuttonMenu(32).Enabled = True
                                FrameGerarDuplicata.Top = 0
                                axDescricaoUnicaFatura = !FlagDescricaoUnicaFatura
                                If !FlagDescricaoUnicaFatura Then
                                   labDescricaoFatura.Visible = True
                                   txtDescricaoFatura.Visible = True
                                   txtDescricaoFatura.SetFocus
                                End If
                          Else
                                SGerarFatura 1
                          End If
                     End With
                     mcroundbuttonMenu(13).Enabled = True
               Case 12 ' SCalculoTotalNaGrade
                     If vrtSituacao.Text = "ENCERRADO" Or vrtSituacao.Text = "CANCELADO" Then
                            S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode gerar Nota Fiscal. ", _
                                      "Verifique o Status do Contrato.", _
                                      "Validação de Campo..."
                             Exit Sub
                      End If
               
                      FaturamentoNfe.Show
                      FaturamentoNfe.txtContrato.Text = F_Zero(txtContrato.Text, 5)
                      FaturamentoNfe.CboNaturezaOperacao.ID = 341   ' "REMESSA DE BEM DO ATIVO IMOBILIZADO P/ USO FORA DO ESTABELECIMENTO"
                      FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text = "Obra " & comboObra.Text & vbCrLf & "Contrato: " & F_Zero(txtContrato.Text, 5) & vbCrLf & "Periodo Locação: " & actDataInicioContrato.Text & " a " & txtVencimentoLocacao.Text
                Case 11
                        If vrtIDOrcamento.Text = vbNullString Then
                            S_ErroBox "Não pedido há ativo na tela. ", _
                                      "Carregue um pedido para poder gerar um Contrato.", _
                                      "Validação de Campo..."
                             Exit Sub
                       End If
                       FrameImprimirContrato.Visible = True
                       FrameImprimirContrato.Top = 1
               Case 10
                     '  If vrtSituacao.Text = "ENCERRADO" Or vrtSituacao.Text = "CANCELADO" Then
                     '      S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Encerrado gerar Renovação. ", _
                     '                "Verifique o Status do Contrato.", _
                     '                "Validação de Campo..."
                     '       Exit Sub
                     '  End If

                       FrameRenovacao.Visible = True: FrameRenovacao.Top = 340
                       SGradeRenovacaoContratos
                       txtContratoRenovar.SetFocus
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave False
               Case 6
                       If vrtSituacao.Text = "CANCELADO" Then
                           S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Encerrado gerar Renovação. ", _
                                     "Verifique o Status do Contrato.", _
                                     "Validação de Campo..."
                            Exit Sub
                       End If
                      'SToCancelaPedido
                       FrameCancelamento.Visible = True: FrameCancelamento.Top = 0
               Case 5: SToSearch
               Case 4: StoReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
        
GoSToNaoGerar:
      S_EndOFMessage
End Sub

Private Sub mcroundbuttonObservacoes_Click(Index As Integer)
        Select Case Index
               Case 0: SObservacaoEquipamento
               Case 1: SObservacaoAcessorio
        End Select
End Sub


Private Sub MSHFlexGridAcessorios_DblClick()
        Dim xExcluir As String

        With MSHFlexGridAcessorios
             .Col = 0
             Let xExcluir = .Text

             If .Text = "" Then Exit Sub
             
             .Col = 1
             Let xExcluir = xExcluir & " - " & .Text

             If MsgBox(xExcluir & vbCrLf & "Deseja Realmente EXCLUIR este Acessório ?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento

             S_Message "Excluido da grade..."
                       .RemoveItem .Row
                       .AddItem vbNullString
             SCalculoTotalNaGrade
        End With

GoMSHFlexGridOrcamento:
                        S_EndOFMessage
End Sub

Private Sub MSHFlexGridAcessorios_GotFocus()
        WhereAcessorios = True
        WhereIm = True
End Sub

Private Sub MSHFlexGridAcessorios_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
          
          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

          With MSHFlexGridAcessorios
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Código
                                         If Trim(.Text) = vbNullString Then
                                            txtCondicoesPagamento.SetFocus
                                         Else
                                            Dim rstAcessorios As New ADODB.Recordset
                                            Dim cmdAcessorios As New ADODB.Command
                                            
                                            Set cmdAcessorios.ActiveConnection = CnnConexao
                                                cmdAcessorios.CommandText = "SPVendas_ReturnComponentes"
                                            Set rstAcessorios = cmdAcessorios.Execute(, Array(.TextMatrix(.Row, 1)), adCmdStoredProc)
                                            If rstAcessorios.RecordCount > 0 Then
                                               rstAcessorios.MoveLast
                                               rstAcessorios.MoveFirst
                                               .TextMatrix(.Row, 0) = rstAcessorios!ID_Componente
                                               .TextMatrix(.Row, 2) = IIf(IsNull(rstAcessorios!DescricaoResumida), vbNullString, rstAcessorios!DescricaoResumida)
                                               .TextMatrix(.Row, 3) = IIf(IsNull(rstAcessorios!Unidade), vbNullString, rstAcessorios!Unidade)
                                               .TextMatrix(.Row, 5) = 0   'Format(IIf(IsNull(rstAcessorios!Valor), vbNullString, rstAcessorios!Valor), cMaskCurrency)
                                               .TextMatrix(.Row, 6) = 0
                                               .TextMatrix(.Row, 7) = 0
                                               .TextMatrix(.Row, 9) = Format(IIf(IsNull(rstAcessorios!Valor), vbNullString, rstAcessorios!Valor), cMaskCurrency)
                                               
                                               .Col = 4:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                            Else
                                                S_ErroBox "Acessório não foi localizado...", _
                                                          "Verique o Cadastro de Acessórios.", _
                                                          "Busca sem Sucesso."
                                                .Col = 1: .Text = vbNullString: .SetFocus
                                            End If
                                          End If
                                     Case 2 'Descricao
                                          .Col = 3: .SetFocus
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 3 'Unidade
                                          .Col = 4:  .SetFocus
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 4 'Quantidade
                                          If Trim(.Text) = vbNullString Then .Text = 1
                                          .Col = 5:  .SetFocus
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 5 'Valor
                                          If Trim(.Text) = vbNullString Then
                                             S_ErroBox "Não foi informado o valor...", _
                                                       "Informe o valor para este Acessorio.", _
                                                       "Validação de Campos"
                                             Let FlagAcessorio = True
                                             .Col = 5:  .SetFocus
                                             S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                          Else
                                             .TextMatrix(.Row, 5) = Format(.TextMatrix(.Row, 5), cMaskCurrency)
                                             .TextMatrix(.Row, 7) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                   * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))) _
                                                                   - IIf(.TextMatrix(.Row, 6) = vbNullString, 0, .TextMatrix(.Row, 6)), cMaskCurrency)
                                             .Col = 6
                                             S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                          End If
                                     Case 6 'Desconto
                                          If Trim(.Text) = vbNullString Then .Text = 0
                                          If Trim(.Text) <> vbNullString Then
                                             .TextMatrix(.Row, 7) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                   * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))) _
                                                                   - IIf(.TextMatrix(.Row, 6) = vbNullString, 0, .TextMatrix(.Row, 6)), cMaskCurrency)
                                                                   
                                          End If
                                          .Col = 7
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 7 'Total
                                          .TextMatrix(.Row, 7) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))) _
                                                                - IIf(.TextMatrix(.Row, 6) = vbNullString, 0, .TextMatrix(.Row, 6)), cMaskCurrency)
                                           .AddItem vbNullString
                                           If .Row + 1 = .Rows Then
                                           
                                              .Row = .Rows - 1
                                           Else
                                              .Row = .Row + 1
                                           End If
                                           SCalculoTotalNaGrade
                                           SLastLine MSHFlexGridAcessorios
                                           S_FlexColor RGB(193, 233, 239), RGB(255, 255, 255), MSHFlexGridAcessorios
                                           
                                           .Col = 1
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                             End Select
                        Case vbKeyBack
                                If .Col = 1 Or .Col = 4 Or .Col = 5 Or .Col = 6 Then
                                    If Trim(.Text) <> vbNullString Then
                                       S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                       .Text = vbNullString    'Left(.Text, Len(.Text) - 1)
                                    End If
                                End If
                        Case 44
                             If .Col = 5 Or .Col = 6 Then .Text = .Text + Chr(KeyAscii)
                        Case Else
                             If .Col = 1 Then .Text = .Text + Chr(KeyAscii)
                             If .Col = 4 Or .Col = 5 Or .Col = 6 Then
                                If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                             End If
                             
                 End Select
            End With
            'SCorPelaRequisicaoAcessorio

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                          "Houve algum erro em alguma celula.  Verifique.", _
                          "Validação de Digitação."
            Exit Sub
End Sub

Private Sub MSHFlexGridAcessorios_SelChange()
          'With MSHFlexGridAcessorios
              ' If .TextMatrix(.Row, 6) <> vbNullString Then
              '    S_ErroBox "Esta Mão de Obra foi marcado pela requisição: " & .TextMatrix(.Row, 6), _
              '              "Não poderá altera suas caracteristas.", _
              '              "Validação de Itens"
              '    .SetFocus
              '  Else
              '     If FlagAcessorio Then
              '        S_ErroBox "Não foi informado o valor no lançamento anterior.", _
              '                  "Informe o valor para o equipamento anterior (Veja linha acima)", _
              '                  "Validação de campo"
              '        .Row = IIf(.Row = 1, 1, .Row - 1)
              '        .Col = 5: .SetFocus
              '      End If
              '  End If
          'End With
End Sub

Private Sub MSHFlexGridDevolvido_Click()
        FrameDevolvido.Visible = False
End Sub

Private Sub MSHFlexGridEncerramento_Click()
          
         If MSHFlexGridEncerramento.Col = 7 Then
         
         
         Else
                Dim Forloop As Integer
                With MSHFlexGridEncerramento
                       For Forloop = 0 To .Cols - 1
                            .Col = Forloop
                            .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                            .CellForeColor = vbBlack 'Muda a Cor da Letra
                       Next
                End With
        End If
End Sub

Private Sub MSHFlexGridEncerramento_KeyPress(KeyAscii As Integer)
          On Error GoTo errMshfEncerramentoKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

          With MSHFlexGridEncerramento
                 Select Case KeyAscii
                           Case vbKeyBack
                                If .Col = 7 Then
                                   If Trim(.Text) <> vbNullString Then
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                               
                           Case 44
                                If .Col = 7 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 7 Then .Text = .Text + Chr(KeyAscii)
                 End Select
            End With

            Exit Sub

errMshfEncerramentoKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub

End Sub

Private Sub MSHFlexGridOrcamento_GotFocus()
        WhereIm = True
        WhereAcessorios = False
End Sub

Private Sub MSHFlexGridOrcamento_KeyUp(KeyCode As Integer, Shift As Integer)
       '  If KeyCode = vbKeyDelete Then
       '    If MsgBox("Deseja Excluir esta Forma de Pagamento ?", _
       '                 vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
       '                 "Pedido de Exclusão de Preços") = vbYes Then
       '       MSHFlexGridOrcamento.RemoveItem MSHFlexGridOrcamento.Row
       '    End If
       ' End If

End Sub

Private Sub MSHFlexGridOrcamento_SelChange()
         ' With MSHFlexGridOrcamento
         '      If .TextMatrix(.Row, 10) <> vbNullString Then
         '         S_ErroBox "Este itens foi marcado pela requisição: " & .TextMatrix(.Row, 10), _
         '                   "Não poderá altera suas caracteristas.", _
         '                   "Validação de Itens"
         '         .SetFocus
         '      Else
         '         If FlagEquipamentoValor Then
         '            S_ErroBox "Não foi informado o valor no lançamento anterior.", _
         '                      "Informe o valor para o equipamento anterior (Veja linha acima)", _
         '                      "Validação de campo"
         '            .Row = IIf(.Row = 1, 1, .Row - 1)
         '            .Col = 6: .SetFocus
         '         End If
         '      End If
         ' End With
End Sub


Private Sub SCalculoTotalNaGrade()

          On Error Resume Next
          
          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency

          LabelTotalEquipamento.Caption = "0,00"
          LabelTotalAcessorio.Caption = "0,00"
          LabelTotalFreteSeguro.Caption = "0,00"
          LabelTotalOrcamento.Caption = "0,00"
          With MSHFlexGridOrcamento
                For pContadorLoop = 1 To .Rows - 1
                    .TextMatrix(pContadorLoop, 9) = Format((IIf(Trim(.TextMatrix(pContadorLoop, 6)) = vbNullString, 0, .TextMatrix(pContadorLoop, 6)) _
                                                 * IIf(Trim(.TextMatrix(pContadorLoop, 7)) = vbNullString, 0, .TextMatrix(pContadorLoop, 7))), cMaskCurrency)

                     LabelTotalEquipamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(.TextMatrix(pContadorLoop, 9)), cMaskCurrency)
                     
                Next
          End With

          With MSHFlexGridAcessorios
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 1) = vbNullString Then Exit For
                     .TextMatrix(pContadorLoop, 7) = Format((IIf(.TextMatrix(pContadorLoop, 5) = vbNullString, 0, .TextMatrix(pContadorLoop, 5)) _
                                                    * IIf(.TextMatrix(pContadorLoop, 4) = vbNullString, 0, .TextMatrix(pContadorLoop, 4))) _
                                                    - IIf(.TextMatrix(pContadorLoop, 6) = vbNullString, 0, .TextMatrix(pContadorLoop, 6)), cMaskCurrency)

                     LabelTotalAcessorio.Caption = Format(CDbl(LabelTotalAcessorio.Caption) + CDbl(.TextMatrix(pContadorLoop, 7)), cMaskCurrency)
                Next
           End With
           LabelTotalFreteSeguro.Caption = Format(IIf(IsNull(txtValorFrete.Text), 0, CDbl(txtValorFrete.Text)) + IIf(IsNull(txtValorSeguro.Text), 0, CDbl(txtValorSeguro.Text)), cMaskCurrency)
           LabelTotalOrcamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(LabelTotalAcessorio.Caption) + CDbl(LabelTotalFreteSeguro.Caption), cMaskCurrency)
           
           S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine

        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next

errSLastLine:
           S_EndOFMessage
End Sub

Private Function F_BuscaNasGrades(argCodigo As String, ColKey As Integer, argGrid As MSHFlexGrid)
        Dim ColunaAtual As Integer
        Dim pContadorLoop As Integer

        With argGrid
               If .Rows > 1 Then
                  .Col = ColKey
                  Let pContadorLoop = 0
                  For pContadorLoop = 1 To .Rows - 2
                       .Row = pContadorLoop
                       If F_Zero(.Text, 5) = F_Zero(argCodigo, 5) Then F_BuscaNasGrades = .Row: Exit Function
                  Next
                  F_BuscaNasGrades = 0
               End If

               Let .Row = .Rows - 1
        End With
End Function

Private Sub SGradeTitulo()
        S_Message "Cria o cabecalho..."
                  With MSHFlexGridOrcamento
                       .Clear: .Rows = 2: .Cols = 16: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 4070: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimônio": .ColWidth(3) = 1200: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Unid.": .ColWidth(4) = 600: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Vr. Venda": .ColWidth(5) = 1100: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Qtde": .ColWidth(6) = 600: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .Text = "Valor": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignRightCenter
                       .Col = 8: .Text = "SubLoc.": .ColWidth(8) = 1100: .ColAlignment(8) = flexAlignRightCenter
                       .Col = 9: .Text = "Total": .ColWidth(9) = 1100: .ColAlignment(9) = flexAlignRightCenter
                       .Col = 10: .ColWidth(10) = 0
                       .Col = 11: .ColWidth(11) = 0
                       .Col = 12: .ColWidth(12) = 0
                       .Col = 13: .ColWidth(13) = 0
                       .Col = 14: .ColWidth(14) = 0
                       .Col = 15: .ColWidth(15) = 0
                       .Row = 1: .Col = 2
                   End With

                   With MSHFlexGridAcessorios
                        .Clear: .Rows = 2: .Cols = 13: .Row = 0
                        .Col = 0: .ColWidth(0) = 0
                        .Col = 1: .Text = "Código": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                        .Col = 2: .Text = "Descrição": .ColWidth(2) = 5260: .ColAlignment(2) = flexAlignLeftCenter
                        .Col = 3: .Text = "Unid.": .ColWidth(3) = 600: .ColAlignment(3) = flexAlignLeftCenter
                        .Col = 4: .Text = "Qtde": .ColWidth(4) = 800: .ColAlignment(4) = flexAlignRightBottom
                        .Col = 5: .Text = "Valor": .ColWidth(5) = 1200: .ColAlignment(5) = flexAlignRightBottom
                        .Col = 6: .Text = "Desconto": .ColWidth(6) = 1200: .ColAlignment(6) = flexAlignRightBottom
                        .Col = 7: .Text = "Total": .ColWidth(7) = 1200: .ColAlignment(7) = flexAlignRightBottom
                        .Col = 8: .ColWidth(8) = 0
                        .Col = 9: .ColWidth(9) = 0
                        .Col = 10: .ColWidth(10) = 0
                        .Col = 11: .ColWidth(11) = 0
                        .Col = 12: .ColWidth(12) = 0
                        
                        .Row = 1: .Col = 2
                    End With
        S_EndOFMessage
End Sub
Private Sub SGradeEquipamentoDevolvido()

        S_Message "Cria o cabeçalho..."
                  With MSHFlexGridDevolvido
                       .Clear: .Rows = 2: .Cols = 3: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Qtde": .ColWidth(1) = 1480: .ColAlignment(0) = flexAlignCenterCenter
                       .Col = 2: .Text = "Data Devolução": .ColWidth(2) = 2500: .ColAlignment(0) = flexAlignCenterCenter
                       .Row = 1: .Col = 2
                   End With
End Sub

Private Sub SGradeCondicoesPagamento()
        With MSHFlexGridPagamento
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .ColWidth(0) = 1500: .Text = "Valor": .ColAlignment(0) = flexAlignRightCenter
             .Col = 1: .ColWidth(1) = 1500: .Text = "Data": .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .ColWidth(2) = 1462: .Text = "Semana.": .ColAlignment(2) = flexAlignLeftCenter
             .Row = 1: .Col = 0
        End With
End Sub

Private Sub SGradeUltimosPedidos()
        S_Message "Lista dos últimos Pedidos e Condições de Pagamento..."
        With MSHFlexGridUltimosOrcamentos
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
             .Col = 1: .Text = "Nro Orç.": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Data": .ColWidth(2) = 1150: .ColAlignment(2) = flexAlignCenterCenter
        End With

End Sub

Private Sub SGradeRenovacaoContratos()
        With MSHFlexGridRenovacao
             .Clear: .Rows = 2: .Cols = 8: .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .Text = "Contrato": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Data Inicio": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignCenterCenter
             .Col = 3: .Text = "Dias": .ColWidth(3) = 1300: .ColAlignment(3) = flexAlignCenterCenter
             .Col = 4: .Text = "Data Fim": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignCenterCenter
             .Col = 5: .Text = "Fatura": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignCenterCenter
             .Col = 6: .Text = "Data Fatura": .ColWidth(6) = 1500: .ColAlignment(6) = flexAlignCenterCenter
             .Col = 7: .Text = "Valor": .ColWidth(7) = 1500: .ColAlignment(7) = flexAlignRightCenter
             .Row = 1: .Col = 2
         End With
        S_EndOFMessage
End Sub

Private Sub SGradeEncerramento()
         With MSHFlexGridEncerramento
                       .Clear: .Rows = 2: .Cols = 9: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 5630: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimônio": .ColWidth(3) = 1200: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Unid.": .ColWidth(4) = 700: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Vr. Venda": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Qtde": .ColWidth(6) = 700: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .Text = "Observação": .ColWidth(7) = 4740: .ColAlignment(7) = flexAlignLeftCenter
                       .Col = 8: .ColWidth(8) = 0
                       .Row = 1: .Col = 2
                   End With
        S_EndOFMessage
End Sub

Private Function FOrcamento(argString As String) As Boolean
          Dim Flag As Boolean

          Let Flag = True

          Select Case argString
                Case "Cnpj"
                    If Trim(txtCnpjCliente.Text) = vbNullString Then
                       S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, por isso é importante o seu preenchimento.", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                    If IniValidationCnpj Then
                       If Len(F_OnlyNumbers(txtCnpjCliente.Text)) = 11 Then
                          If Not Is_CPF(F_OnlyNumbers(txtCnpjCliente.Text)) Then
                             S_ErroBox "O CPF é invalido", _
                                           "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                           "Validação de Campos - CPF..."
                             Flag = False
                          Else
                              If Len(txtCnpjCliente.Text) = 11 Then txtCnpjCliente.Text = Left(txtCnpjCliente.Text, 3) + "." + Mid(txtCnpjCliente.Text, 4, 3) + "." + Mid(txtCnpjCliente.Text, 7, 3) + "-" + Right(txtCnpjCliente.Text, 2)
                          End If
                       Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCnpjCliente.Text)) Then
                              S_ErroBox "O CNPJ é invalido", _
                                            "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                            "Validação de Campos"
                              Flag = False
                           Else
                               If Len(txtCnpjCliente.Text) = 14 Then txtCnpjCliente.Text = Left(txtCnpjCliente.Text, 2) + "." + Mid(txtCnpjCliente.Text, 3, 3) + "." + Mid(txtCnpjCliente.Text, 6, 3) + "/" + Mid(txtCnpjCliente.Text, 9, 4) + "-" + Right(txtCnpjCliente.Text, 2)
                           End If
                        End If
                      End If
                 
                 Case "Cliente"
                      If comboCliente.ID = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Pedido.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "ClienteRenovacao"
                     If txtClienteRenovacao.Text = vbNullString Then
                         S_ErroBox "O Cliente de Renovação não foi informado.", _
                                   "É necessário informar um cliente para a Renovação.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "ObraRenovacao"
                      If txtObraRenovacao.Text = vbNullString Then
                        S_ErroBox "A Obra de Renovação não foi informada...", _
                                  "É necessário informar uma Obra para a Renovação.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
                      
                 Case "DataInicioRenovacao"
                 
                 Case "DiasRenovacao"
                 
                 Case "DataFimRenovacao"
                 
                 
                 Case "ContratoRenovacao"
                 
                  Case "Obra"
                      If comboObra.ID = 0 Then
                        S_ErroBox "Não foi informada nenhuma Obra...", _
                                  "É necessário informar uma Obra.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
                Case "Contrato"
                      If Len(Trim(txtContrato.Text)) > 0 And Len(Trim(txtSubContrato.Text)) = 0 Then
                           S_ErroBox "Foi informado o Contrato, mas não foi informado o campo Sequencia do Contrato...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                      
                      If Len(Trim(txtContrato.Text)) = 0 Then
                           S_ErroBox "Não foi informado o Contrato...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                      
                       Rem *** Consiste se o Contrato Não existe no Sistema em Outro Cliente ***
                       Dim rstConsisteContrato As New ADODB.Recordset
                       Dim cmdConsisteContrato As New ADODB.Command
                        
                       Set cmdConsisteContrato.ActiveConnection = CnnConexao
                           cmdConsisteContrato.CommandText = "SP_ReturnContratosConsistencia"
                       Set rstConsisteContrato = cmdConsisteContrato.Execute(, txtContrato.Text, adCmdStoredProc)
                       With rstConsisteContrato
                             If .RecordCount > 1 Then
                                .MoveLast: .MoveFirst
                                Do While Not .EOF
                                         If comboCliente.ID <> !ID_Cliente Then
                                             S_ErroBox "O Contrato " & txtContrato.Text & " já pertence ao cliente. " & !Cliente, _
                                                       "Atenção: Será preciso verificar o ultimo contrato lançado.", _
                                                       "Validação de Campos"
                                              Let Flag = False
                                              Exit Do
                                         End If
                                         .MoveNext
                                Loop
                             End If
                             .Close
                             Set rstConsisteContrato = Nothing
                             Set cmdConsisteContrato = Nothing
                          End With
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Cnpj": txtCnpjCliente.SetFocus
                    Case "Cliente": comboCliente.SetFocus
                    Case "Obra": comboObra.SetFocus
                    Case "Contrato": txtContrato.SetFocus
                    Case "ClienteRenovacao": txtClienteRenovacao.SetFocus
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function

Private Sub SCallMeMSHFlexGrid(argWho As Integer)
        With ToolsSensitiveSearch
             Select Case argWho
                    Case 0
                         .PassVarWhoParameters = "Vendas_CadastroProdutos|ID_Produto/Codigo/DescricaoResumida|ID_Produto/Código/Descrição|1|2"
                         .PassVarWhoField = "Equipamento"
                    Case 1
                         .PassVarWhoParameters = "Vendas_CadastroAcessorios|ID_Acessorio/Codigo/Descricao|ID_Acessorio/Codigo/Descricao|1|2"
                         .PassVarWhoField = "MaoObra"
             End Select
            .PassVarWhoForm = Me.Name
            .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "mshflexgridorcamento": SCallMeMSHFlexGrid 0
                   Case "MSHFlexGridAcessorios": SCallMeMSHFlexGrid 1
          End Select
End Sub
Private Sub SToCancelaFatura()

        On Error GoTo errGoSToExcludeCancelaFatura
        Dim SituacaoAnterior As String

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Cancelar.", _
                     "Cancelar cancelada..."
           GoTo GoSToExclude
        End If
        If txtFatura.Text = vbNullString Then
                S_ErroBox "Contrato não foi faturado ainda.  ", _
                          "Verifique o Status do Contrato.", _
                          "Validação de Campo..."
                 Exit Sub
         End If
        
        
        If MsgBox("Deseja realmente Cancelar esta Fatura?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Cancelamento de Fatura...") = vbNo Then GoTo GoSToExclude
                            FaturaCancelada = txtFatura.Text
                            DataFaturaCancelada = txtDataFatura.Text
                           'Cancelando no financeiro
                            If FrameFatura.Caption = "Fatura Unificada" Then
                                    FaturaUnificada = True
                                    IDFaturaUnificadaCancelada = IDFaturaUnificada
                                    CnnConexao.Execute "Update Financeiro_Financas " & _
                                                       "Set FlagCancelado=True " & _
                                                       ", LoginExclusao = '" & NomeUsuario & "'" & _
                                                       ", DataExclusao = '" & Date & "'" & _
                                                       "Where Documento = '" & txtFatura.Text & "'"
                            Else
                                    FaturaUnificada = False
                                    CnnConexao.Execute "Update Financeiro_Financas " & _
                                                       "Set FlagCancelado=True " & _
                                                       ", LoginExclusao = '" & NomeUsuario & "'" & _
                                                       ", DataExclusao = '" & Date & "'" & _
                                                       "Where ID_Pedido = " & vrtIDOrcamento.Text
                            End If
                           
                           CnnConexao.Execute "Update Vendas_Orcamentos " & _
                                               "Set NumeroFatura = Null " & _
                                               ",   DataFatura = Null " & _
                                               ",   FlagFaturaUnificada = False " & _
                                               ",   ID_FaturaUnificada = 0 " & _
                                               "    Where NumeroFatura = '" & txtFatura.Text & "'"

                            MsgBox "Cancelamento de Fatura concluido com sucesso." & vbCrLf & "A Fatura Cancelada será impressa a seguir.", vbExclamation, "Cancelamento!"
                            
                            Set rstOrcamento = CreateObject("ADODB.RecordSet")
                            Set rstOrcamento.ActiveConnection = CnnConexao
                            rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                                  
                           'inclui a nota cancelada no arquivo de Notas Canceladas
                           txtAutomatico.Text = LabelCodigo.Caption
                           FrameCancelamento.Visible = False
                           
                           SImprimirFaturaCancelada
                           
GoSToExclude:
             S_EndOFMessage
             Exit Sub

errGoSToExcludeCancelaFatura:
   Select Case F_Err(Err.Number, "SToExclude", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage

End Sub
Private Sub SToCancelaPedido()
        
        On Error GoTo errGoSToExclude
        Dim SituacaoAnterior As String

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Cancelar.", _
                     "Cancelar cancelada..."
           GoTo GoSToExclude
        End If
        If vrtSituacao.Text = "CANCELADO" Then
                S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Cancelado. ", _
                          "Verifique o Status do Contrato.", _
                          "Validação de Campo..."
                 Exit Sub
         End If
        SituacaoAnterior = vrtSituacao.Text
        
        If MsgBox("Deseja realmente Cancelar este Pedido?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstOrcamento
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                        If Not .EOF Then
                           !Situacao = "CANCELADO"
                           !FlagCancelado = True
                          '!FlagExclusao = True
                           !LoginExclusao = pUsuarioLogado
                           !DataExclusao = Date
                           !HoraExclusao = time
                           .Update
                           .Requery

                           'Cancelando no financeiro
                            CnnConexao.Execute "Update Financeiro_Financas " & _
                                               "Set FlagCancelado=True " & _
                                               "Where ID_Pedido = " & vrtIDOrcamento.Text

                           S_Message "Marcando para exclusao todos os itens"
                           '       CnnConexao.Execute "Update Vendas_OrcamentosEquipamento " & _
                           '                          "Set Vendas_OrcamentosEquipamento.FlagExclusao=False " & _
                           '                          "Where Vendas_OrcamentosEquipamento.ID_Orcamento=" & vrtIDOrcamento.Text
                                                     
                           '       CnnConexao.Execute "Update Vendas_OrcamentosAcessorios " & _
                           '                          "Set Vendas_OrcamentosAcessorios.FlagExclusao=False " & _
                           '                          "Where Vendas_OrcamentosAcessorios.ID_Orcamento=" & vrtIDOrcamento.Text

                            If SituacaoAnterior <> "ENCERRADO" Then
                                  CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio " & _
                                                     "Set Vendas_CadastroProdutosPatrimonio.ID_cliente = 0 " & _
                                                     ",Contrato = Null " & _
                                                     ",ID_Pedido = 0 " & _
                                                     ",ID_Obra = 0 " & _
                                                     "Where Vendas_CadastroProdutosPatrimonio.ID_Pedido =" & vrtIDOrcamento.Text
                            End If
                            
                            MsgBox "Cancelamento concluido com sucesso.", vbExclamation, "Cancelamento!"
                                  
                           FrameCancelamento.Visible = False
                                  'inclui a nota cancelada no arquivo de Notas Canceladas
                                  
                                  
                                txtAutomatico.Text = LabelCodigo.Caption
                                ' SToLoad
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
             Exit Sub

errGoSToExclude:
   Select Case F_Err(Err.Number, "SToExclude", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToSearch()
      
       If WhereIm Then
        
                With ToolsSensitiveSearchCadastros
                     If WhereIm And Not WhereAcessorios Then
                            .PassVarWhoParameters = "Vendas_CadastroProdutos|ID_Produto/Codigo/DescricaoResumida|ID_Produto/Código/Descrição|1|2"
                            .PassVarWhoForm = Me.Name
                            .PassVarWhoField = "Equipamento"
                            '.PassVarWhoSql = "SP_ReturnEquipamentos"
                     Else
                           ' .PassVarWhoParameters = "Vendas_Orcamentos|ID_Orcamento/NumeroFatura/Contrato/Cliente|ID_Orcamento/Fatura/Contrato/Cliente|1|2"
                            .PassVarWhoForm = Me.Name
                            .PassVarWhoField = "Acessorios"
                           '.PassVarWhoSql = "Pesquisa_Pedidos"
                           
                     End If
                     .Show
                End With
        Else
               With ToolsSensitiveSearchPedidos
                    .PassVarWhoForm = Me.Name
                    .Show
               End With
        End If
        S_EndOFMessage
End Sub

Private Sub StoReport()
          Dim WhatReport As String
          
          If vrtIDOrcamento.Text = vbNullString Then Exit Sub

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptVendasPedidos.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

                    If Val(LabelCodigo.Caption) = 0 Then
                        S_ErroBox "Nenhum pedido foi escolhido para impressão.", _
                                  "Escolha um pedido para iniciar a impressão.", _
                                  "Validação para impressão."
                                   Exit Sub
                    End If

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
                    
                    Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubEquipamentos")
                    For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next
                        
                    Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubReportAcessorios.rpt")
                    For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                    pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                            " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                          '  " and {Vendas_OrcamentosAcessorios.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                          '  " and {Vendas_OrcamentosEquipamento.ID_Orcamento} = " & vrtIDOrcamento.Text
                    pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport
        
           Set pCrystalReport = Nothing
           Set pCrystalDatabase = Nothing
           Set pCrystalDatabaseTables = Nothing
           Set pCrystalSubReport = Nothing

           S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_MoveRegister(rstOrcamento, MOVE_LAST, Me) Then Stoload
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstOrcamento, MOVE_NEXT, Me) Then Stoload
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstOrcamento, MOVE_PREVIOUS, Me) Then Stoload
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstOrcamento, MOVE_FIRST, Me) Then Stoload
End Sub

Private Sub Stoload()
         On Error GoTo errGoSToLoad

         SToNew

         Rem *** CARREGANDO CABEÇA DO ORÇAMENTO ***
         With rstOrcamento
                If .RecordCount = 0 Then GoTo GoSToLoad

                S_Message "Cabeça do Orcamento..."
                        mcroundbuttonMenu(26).Visible = False
                        IDObra = !ID_Obra
                        LabelCodigo.Caption = F_Zero(CStr(!ID_Orcamento), 5)
                        vrtSituacao.Text = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                        vrtIDOrcamento.Text = !ID_Orcamento
                        IDOrcamento = !ID_Orcamento
                        IDFaturaUnificada = IIf(IsNull(!ID_FaturaUnificada), 0, !ID_FaturaUnificada)
                        comboCliente.ID = !ID_Cliente
                        ComboVendedor.ID = IIf(IsNull(!ID_Vendedor), 0, !ID_Vendedor)
                       'ScomboObra
                        txtEndereço.Text = IIf(IsNull(comboCliente.Column(3)), vbNullString, comboCliente.Column(3))
                        txtBairro.Text = IIf(IsNull(comboCliente.Column(4)), vbNullString, comboCliente.Column(4))
                        txtCidade.Text = IIf(IsNull(comboCliente.Column(5)), vbNullString, comboCliente.Column(5))
                        txtEstado.Text = IIf(IsNull(comboCliente.Column(6)), vbNullString, comboCliente.Column(6))
                        comboObra.ID = !ID_Obra
                        txtDataFatura.Text = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                        txtFatura.Text = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                        txtNotaFiscal.Text = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                        txtDataNotaFiscal.Text = IIf(IsNull(!DataNota), vbNullString, !DataNota)
                        txtCondicoesPagamento.Text = IIf(IsNull(!CondicoesPagamento), vbNullString, !CondicoesPagamento)
                        ComboTransportadora.ID = !ID_Transportadora
                        ComboVendedor.ID = !ID_Vendedor
                        ComboSubGrupo.ID = IIf(IsNull(!ID_SubGrupo), vbNullString, !ID_SubGrupo)
                        ComboBanco.ID = IIf(IsNull(!ID_Banco), vbNullString, !ID_Banco)
                        ComboNaturezaOperacao.ID = IIf(IsNull(!ID_NaturezaOperação), vbNullString, !ID_NaturezaOperação)
                        txtContrato.Text = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                        txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                        actDataInicioContrato.Text = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                        txtDiasContrato.Text = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                        txtVencimentoLocacao.Text = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                        txtObservação.Text = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                        txtSubLocação.Text = IIf(IsNull(!SubLocacao), vbNullString, !SubLocacao)
                        SCondicaoDePagamento
                        If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                        If Not IsNull(!ObservacaoEquipamento) Then txtObservacaoEquipamentos.Text = !ObservacaoEquipamento
                        If Not IsNull(!ObservacaoAcessorios) Then txtObservacaoAcessorio.Text = !ObservacaoAcessorio
                        If Not IsNull(!TotalEquipamento) Then LabelTotalEquipamento.Caption = Format(!TotalEquipamento, cMaskCurrency)
                        If Not IsNull(!TotalAcessorios) Then LabelTotalAcessorio.Caption = Format(!TotalAcessorios, cMaskCurrency)
                        If Not IsNull(!TotalOrcamento) Then LabelTotalOrcamento.Caption = Format(!TotalOrcamento, cMaskCurrency)
                        If Not IsNull(!DataEntrega) Then ActDataEntrega.Text = !DataEntrega
                        If Not IsNull(!ValorFrete) Then txtValorFrete.Text = Format(!ValorFrete, cMaskCurrency)
                        If Not IsNull(!ValorSeguro) Then txtValorSeguro.Text = Format(!ValorSeguro, cMaskCurrency)
                        If Not IsNull(!PedidoCliente) Then txtPedidoCliente.Text = !PedidoCliente
                        If Not IsNull(!Comprador) Then txtComprador.Text = !Comprador
                        If Not IsNull(!LocalEntrega) Then txtLocalEntrega.Text = !LocalEntrega
                        If Not IsNull(!ObservacaoFatura) Then txtObservacaoFatura.Text = !ObservacaoFatura
                        If Not IsNull(!DataCadastro) Then LabelOrcamento(8).Caption = !DataCadastro
                        If Not IsNull(!ID_NaturezaOperação) Then ComboNaturezaOperacao.ID = !ID_NaturezaOperação
                        If txtNotaFiscal.Text = "0" Then txtNotaFiscal.Text = vbNullString
                        If txtFatura.Text = "0" Then txtFatura.Text = vbNullString
                        If !FlagFaturaUnificada Then
                           FrameFatura.Caption = "Fatura Unificada"
                        Else
                           FrameFatura.Caption = "Fatura"
                        End If
                        axDescricaoUnicaFatura = !FlagDescricaoUnicaFatura
                       'If Len(Trim(txtFatura.Text)) > 0 Then mcroundbuttonMenu(26).Visible = True ' True
                        If Not IsNull(!DataEncerramento) Then
                              LblEncerrado.Visible = True
                              LblDataEncerrado.Visible = True
                              LblDataEncerrado.Caption = !DataEncerramento
                              mcroundbuttonMenu(26).Visible = False
                        Else
                              LblEncerrado.Visible = False
                              LblDataEncerrado.Visible = False
                              LblDataEncerrado.Caption = vbNullString
                        End If
                        If txtFatura.Text <> vbNullString Then
                           mcroundbuttonMenu(13).Enabled = False
                        Else
                           mcroundbuttonMenu(13).Enabled = True
                        End If
                        
         End With

         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         
         SGradeTitulo
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstEquipamentos = cmdEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Equipamento > 0 Then
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 0) = !ID_Equipamento
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = Format(IIf(IsNull(!Preco), 0, !Preco), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 6) = IIf(IsNull(!Quantidade), vbNullString, !Quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 7) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 8) = Format(IIf(IsNull(!Desconto), 0, !Desconto), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 9) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 10) = IIf(IsNull(!ID_Requisicao), vbNullString, !ID_Requisicao)
                            If !QuantidadeDevolvida > 0 Then
                                  MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 11) = IIf(IsNull(!QuantidadeDevolvida), vbNullString, !QuantidadeDevolvida)
                                  LblEquipamentosDevolvidos.Visible = True
                                  lblCorDevolvida.Visible = True
                                  lblCorDevolvida.BackColor = &HFF&
                            End If
                            If Not IsNull(!DataDevolucao) Then MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 12) = IIf(IsNull(!DataDevolucao), vbNullString, !DataDevolucao)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 13) = IIf(!FlagDevolvido, 1, 0)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 14) = !ID_OrcamentoEquipamento
                            MSHFlexGridOrcamento.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridOrcamento
         SCorPelaRequisicaoItens
         Rem *******************************************

         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim cmdAcessorios As New ADODB.Command
         
         Set cmdAcessorios.ActiveConnection = CnnConexao
             cmdAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
         Set rstAcessorios = cmdAcessorios.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstAcessorios
             ' SGradeac
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                          If Not IsNull(!ID_Acessorio) Then
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Acessorio
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!Quantidade), 1, !Quantidade)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = Format(IIf(IsNull(!Desconto), 0, !Desconto), cMaskCurrency)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 8) = IIf(IsNull(!ID_Requisicao), 0, !ID_Requisicao)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 9) = Format(IIf(IsNull(!ValorReposicao), 0, !ValorReposicao), cMaskCurrency)
                                If !QuantidadeDevolvida <> Null Then
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 10) = IIf(IsNull(!QuantidadeDevolvida), Null, !QuantidadeDevolvida)
                                Else
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 10) = 0
                                End If
                                If !DataDevolucao <> Null Then MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 11) = IIf(IsNull(!DataDevolucao), Null, !DataDevolucao)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 12) = IIf(!FlagDevolvido, 1, 0)
                                MSHFlexGridAcessorios.AddItem vbNullString
                           End If
                          .MoveNext
                 Loop
              End If
              .Close
              Set rstAcessorios = Nothing
              Set cmdAcessorios = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridAcessorios
         SCorPelaRequisicaoAcessorio

         SCalculoTotalNaGrade
         
         
         Rem *** CARREGANDO DADOS DA FATURA ***
         Dim rstFaturas As New ADODB.Recordset
         Dim cmdFaturas As New ADODB.Command
         
         If FrameFatura.Caption = "Fatura Unificada" Then
                Set cmdFaturas.ActiveConnection = CnnConexao
                    cmdFaturas.CommandText = "SPVendas_ReturnOrcamentosFaturasUnificadas"
                Set rstFaturas = cmdFaturas.Execute(, Array(EmpresaID, txtFatura.Text), adCmdStoredProc)
        Else
                Set cmdFaturas.ActiveConnection = CnnConexao
                    cmdFaturas.CommandText = "SPVendas_ReturnOrcamentosFaturas"
                Set rstFaturas = cmdFaturas.Execute(, Array(EmpresaID, vrtIDOrcamento.Text), adCmdStoredProc)
        End If
        With rstFaturas
             SGradeCondicoesPagamento
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 0) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                         If Not IsNull(!DataVencimento) Then MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 2) = IIf(IsNull(!DataVencimento), vbNullString, F_Week(!DataVencimento, IniToShowExtenseDate))
                         MSHFlexGridPagamento.AddItem vbNullString
                
                         .MoveNext
                Loop
             End If
             .Close
             Set rstAcessorios = Nothing
             Set cmdAcessorios = Nothing
        End With
         comboCliente.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
   Select Case F_Err(Err.Number, "SToLoad", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub
Private Sub SCarregarEquipamentosEncerramento()

         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         Dim Forloop As Integer
         Dim CountForItens As Integer
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstEquipamentos = cmdEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   SGradeEncerramento
                   Do While Not .EOF
                       If !ID_Equipamento > 0 Then
                           If !QuantidadeDevolvida < !Quantidade Then
                                    CountForItens = CountForItens + 1
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 4) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 5) = Format(IIf(IsNull(!Preco), 0, !Preco), cMaskCurrency)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 6) = IIf(IsNull(!Quantidade - !QuantidadeDevolvida), vbNullString, !Quantidade - !QuantidadeDevolvida)
                                    If !FlagRetornarParaManutenção Then
                                        With MSHFlexGridEncerramento
                                            For Forloop = 0 To .Cols - 1
                                                 .Row = CountForItens
                                                 .Col = Forloop
                                                 .CellBackColor = vbGreen
                                                 .CellForeColor = vbBlack 'Muda a Cor da Letra
                                            Next
                                         End With
                                    End If
                                    MSHFlexGridEncerramento.AddItem vbNullString
                           End If
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
        

End Sub
Private Sub SToSave(Silent As Boolean)
        On Error GoTo errGoSToSave
        Dim DataExpirar As Date
        
        If vrtSituacao.Text = "CANCELADO" Then
                MsgBox "Este Pedido teve o contrato Encerrado ou Cancelado." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        
        Dim CountDetalhes As Integer
        Dim xContaDetalhe As Integer
        Dim IncluirFatura As String
        Dim TotalReposicao As Double
        
        S_Message "Consistencia dos dados..."
                 If Not FOrcamento("Cliente") Then GoTo GoSToSave
                 If Not FOrcamento("Obra") Then GoTo GoSToSave
                 If Not FOrcamento("Estoque") Then GoTo GoSToSave
                 If Not FOrcamento("NF") Then GoTo GoSToSave
                 If Not FOrcamento("Contrato") Then GoTo GoSToSave
                 'Verifica se o cliente está bloqueado
                 SVerificaClienteBloqueado
                 
                 SCalculoTotalNaGrade
                 
                 DataExpirar = DateAdd("d", 5, DataDemo)
                 
                 If Format(DataExpirar, "yyyy/mm/dd") < Format(actDataInicioContrato.Text, "yyyy/mm/dd") Then
                          MsgBox "Erro ao abrir arquivo de Pedidos. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                          Exit Sub
                 End If

        S_Message "Gravando"
                  With rstOrcamento
                       If Trim(vrtIDOrcamento.Text) = vbNullString Then
                          .AddNew
                          !FlagFaturaUnificada = False
                       Else
                          .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                          If Not .EOF Then
                             If Not Silent Then
                                    If MsgBox("Pedido já Cadastrado!" & vbCrLf & _
                                       "Deseja realmente ALTERAR ?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                              End If
                           End If
                           

                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = comboCliente.ID
                           !ID_Obra = comboObra.ID
                           !Elaborado = pUsuarioLogado
                           !Situacao = vrtSituacao.Text
                           !CondicoesPagamento = txtCondicoesPagamento.Text
                           !ID_Banco = ComboBanco.ID
                           !ID_Vendedor = ComboVendedor.ID
                           !Contrato = IIf(Trim(txtContrato.Text) = vbNullString, Null, txtContrato.Text)
                           !subcontrato = IIf(Trim(txtSubContrato.Text) = vbNullString, Null, F_Zero(txtSubContrato.Text, 2))
                           !DataInicioContrato = IIf(Trim(actDataInicioContrato.Text) = vbNullString, Null, actDataInicioContrato.Text)
                           !DiasContrato = IIf(Trim(txtDiasContrato.Text) = vbNullString, Null, txtDiasContrato.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoLocacao.Text) = vbNullString, Null, txtVencimentoLocacao.Text)
                           !Observacao = IIf(Trim(txtObservação.Text) = vbNullString, Null, txtObservação.Text)
                           !SubLocacao = IIf(Trim(txtSubLocação.Text) = vbNullString, Null, txtSubLocação.Text)
                           !CondicoesPagamento = IIf(Trim(txtCondicoesPagamento.Text) = vbNullString, Null, txtCondicoesPagamento.Text)
                           !ObservacaoEquipamento = IIf(Trim(txtObservacaoEquipamentos.Text) = vbNullString, Null, txtObservacaoEquipamentos.Text)
                          '!ObservacaoAcessorio = IIf(Trim(txtObservacaoAcessorio.Text) = vbNullString, Null, txtObservacaoAcessorio.Text)
                           !TotalEquipamento = CDbl(IIf(Trim(LabelTotalEquipamento.Caption) = vbNullString, "0", LabelTotalEquipamento.Caption))
                           !TotalAcessorios = CDbl(IIf(Trim(LabelTotalAcessorio.Caption) = vbNullString, "0", LabelTotalAcessorio.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !FretePorConta = OptFrete(0).Value
                           !DataEntrega = IIf(Trim(ActDataEntrega.Text) = vbNullString, Null, ActDataEntrega.Text)
                           !ID_Transportadora = ComboTransportadora.ID
                           !ID_NaturezaOperação = ComboNaturezaOperacao.ID
                           !ID_SubGrupo = ComboSubGrupo.ID
                           !ValorFrete = CDbl(IIf(Trim(txtValorFrete.Text) = vbNullString, "0", txtValorFrete.Text))
                           !ValorSeguro = CDbl(IIf(Trim(txtValorSeguro.Text) = vbNullString, "0", txtValorSeguro.Text))
                           !PedidoCliente = IIf(Trim(txtPedidoCliente.Text) = vbNullString, Null, txtPedidoCliente.Text)
                           !Comprador = IIf(Trim(txtComprador.Text) = vbNullString, Null, txtComprador.Text)
                           !ObservacaoFatura = IIf(Trim(txtObservacaoFatura.Text) = vbNullString, Null, txtObservacaoFatura.Text)
                           !LocalEntrega = IIf(Trim(txtLocalEntrega.Text) = vbNullString, Null, txtLocalEntrega.Text)
                           !NumeroFatura = IIf(Trim(txtFatura.Text) = vbNullString, Null, txtFatura.Text)
                           !DataFatura = IIf(Trim(txtDataFatura.Text) = vbNullString, Null, txtDataFatura.Text)
                           !FlagDescricaoUnicaFatura = axDescricaoUnicaFatura
                           !DescricaoUnicaFatura = IIf(Trim(txtDescricaoFatura.Text) = vbNullString, Null, txtDescricaoFatura.Text)
                           
                           If Trim(vrtIDOrcamento.Text) = vbNullString Then !ID_Situacao = 1
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           Let IDOrcamento = !ID_Orcamento
                           vrtIDOrcamento.Text = !ID_Orcamento
                       'End If
                     End With

                     Rem *** ITEM DO ORÇAMENTO **************************
                      ' S_Message "Marcando para exclusao todos os itens"
                      '           CnnConexao.Execute "Delete * from Vendas_OrcamentosEquipamento " & _
                      '                              "Where Vendas_OrcamentosEquipamento.ID_Orcamento=" & IDOrcamento
                                                                       'atualiza o Cliente no Patrimonio - Só atualiza na inclusao
                                                'atualiza o Cliente no Patrimonio - Só atualiza na inclusao
                       Dim AxContrato As String
                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridOrcamento
                                     For CountDetalhes = 1 To .Rows - 1
                                         'Se já existia o equipamento no pedido
                                         If Trim(.TextMatrix(CountDetalhes, 14)) <> vbNullString Then
                                             If .TextMatrix(CountDetalhes, 0) <> "" Then
                                                    rstOrcamentoEquipamento.MoveFirst
                                                    rstOrcamentoEquipamento.Find "ID_OrcamentoEquipamento = " & .TextMatrix(CountDetalhes, 14)
                                                    If Not rstOrcamentoEquipamento.EOF Then
                                                         rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                                         rstOrcamentoEquipamento!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                         rstOrcamentoEquipamento!Codigo = .TextMatrix(CountDetalhes, 1)
                                                         rstOrcamentoEquipamento!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                         rstOrcamentoEquipamento!Patrimonio = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                                         rstOrcamentoEquipamento!UnidadeMedida = IIf(Trim(.TextMatrix(CountDetalhes, 4)) = vbNullString, Null, .TextMatrix(CountDetalhes, 4))
                                                         rstOrcamentoEquipamento!Preco = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                                         rstOrcamentoEquipamento!Dias = IIf(Trim(txtDiasContrato.Text) = vbNullString, 0, txtDiasContrato.Text)
                                                         rstOrcamentoEquipamento!Quantidade = .TextMatrix(CountDetalhes, 6)
                                                         rstOrcamentoEquipamento!Valor = CDbl(.TextMatrix(CountDetalhes, 7))
                                                         rstOrcamentoEquipamento!Desconto = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 8)) = vbNullString, "0", .TextMatrix(CountDetalhes, 8)))
                                                         rstOrcamentoEquipamento!Total = CDbl(.TextMatrix(CountDetalhes, 9))
                                                         rstOrcamentoEquipamento.Update
                                                         rstOrcamentoEquipamento.Requery
                                                   End If
                                               End If
                                             
                                                     Set cmdAtualizaPatrimonio.ActiveConnection = CnnConexao
                                                         cmdAtualizaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioCliente"
                                                     Set rstAtualizaPatrimonio = cmdAtualizaPatrimonio.Execute(, Array(.TextMatrix(CountDetalhes, 0), .TextMatrix(CountDetalhes, 3)), adCmdStoredProc)
                                                     If rstAtualizaPatrimonio.RecordCount > 0 Then
                                                               Dim IDPedido As Long
                                                               If rstAtualizaPatrimonio!ID_Pedido <> vbNullString Then
                                                                     IDPedido = rstAtualizaPatrimonio!ID_Pedido
                                                                     If IDPedido = 0 Then
                                                                           AxContrato = txtContrato.Text & "/" & txtSubContrato.Text
                                                                           CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & comboCliente.ID & ", " & _
                                                                                              " ID_Obra = " & comboObra.ID & ", " & _
                                                                                              " ID_Pedido = " & vrtIDOrcamento.Text & ", " & _
                                                                                              " Contrato = '" & AxContrato & "' " & _
                                                                                              " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                                                    Else
                                                                           CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Obra = " & comboObra.ID & _
                                                                                              " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                              
                                              
                                                                           'Verifica mais uma vez se há ID_obra com zero
                                                                           Set cmdVerificaObraZero.ActiveConnection = CnnConexao
                                                                                cmdVerificaObraZero.CommandText = "SP_ReturnPatrimoniosComObraZero"
                                                                            Set rstVerificaObraZero = cmdVerificaObraZero.Execute(, , adCmdStoredProc)
                                                                            If rstVerificaObraZero.RecordCount > 0 Then
                                                                                rstVerificaObraZero.MoveFirst
                                                                               Do While Not rstVerificaObraZero.EOF
                                                                                  CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Obra = " & rstVerificaObraZero!ObraPedido & _
                                                                                                     " Where ID_Patrimonio = " & rstVerificaObraZero!ID_Patrimonio
                                                                                   rstVerificaObraZero.MoveNext
                                                                               Loop
                                                                            End If
                                               
                                                '                           'Verifica mais uma vez se há ID_Cliente com zero
                                                                            Set cmdVerificaClienteZero.ActiveConnection = CnnConexao
                                                                                   cmdVerificaClienteZero.CommandText = "SP_ReturnPatrimoniosComClienteZero"
                                                                            Set rstVerificaClienteZero = cmdVerificaClienteZero.Execute(, , adCmdStoredProc)
                                                                            If rstVerificaClienteZero.RecordCount > 0 Then
                                                                               rstVerificaClienteZero.MoveFirst
                                                                               Do While Not rstVerificaClienteZero.EOF
                                                                                        CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & rstVerificaClienteZero!ClientePedido & _
                                                                                                            " Where ID_Patrimonio = " & rstVerificaClienteZero!ID_Patrimonio
                                               
                                                                                   rstVerificaClienteZero.MoveNext
                                                                               Loop
                                                                            End If
                                                                     End If
                                                                 End If
                                                       End If
                                         
                                         Else
                                         
                                                If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                                     rstOrcamentoEquipamento.AddNew
                                                     rstOrcamentoEquipamento!ID_Empresa = EmpresaID
                                                     rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                                     rstOrcamentoEquipamento!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                     rstOrcamentoEquipamento!Codigo = .TextMatrix(CountDetalhes, 1)
                                                     rstOrcamentoEquipamento!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                     rstOrcamentoEquipamento!Patrimonio = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                                     rstOrcamentoEquipamento!UnidadeMedida = IIf(Trim(.TextMatrix(CountDetalhes, 4)) = vbNullString, Null, .TextMatrix(CountDetalhes, 4))
                                                     rstOrcamentoEquipamento!Preco = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                                     rstOrcamentoEquipamento!Dias = IIf(Trim(txtDiasContrato.Text) = vbNullString, 0, txtDiasContrato.Text)
                                                     rstOrcamentoEquipamento!Quantidade = .TextMatrix(CountDetalhes, 6)
                                                     rstOrcamentoEquipamento!Valor = CDbl(.TextMatrix(CountDetalhes, 7))
                                                     rstOrcamentoEquipamento!Desconto = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 8)) = vbNullString, "0", .TextMatrix(CountDetalhes, 8)))
                                                     rstOrcamentoEquipamento!Total = CDbl(.TextMatrix(CountDetalhes, 9))
                                                     rstOrcamentoEquipamento!QuantidadeDevolvida = 0
                                                     If IsNull(rstOrcamentoEquipamento!DataCadastro) Then rstOrcamentoEquipamento!DataCadastro = Date
                                                     rstOrcamentoEquipamento.Update
                                                     TotalReposicao = TotalReposicao + (.TextMatrix(CountDetalhes, 6) * CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5))))
                                                     
                                                   
                                               End If
                                                    
                                                      Set cmdAtualizaPatrimonio.ActiveConnection = CnnConexao
                                                           cmdAtualizaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioCliente"
                                                      Set rstAtualizaPatrimonio = cmdAtualizaPatrimonio.Execute(, Array(.TextMatrix(CountDetalhes, 0), .TextMatrix(CountDetalhes, 3)), adCmdStoredProc)
                                                      If rstAtualizaPatrimonio.RecordCount > 0 Then
                                                               AxContrato = txtContrato.Text & "/" & txtSubContrato.Text
                                                               CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & comboCliente.ID & ", " & _
                                                                                  " ID_Obra = " & comboObra.ID & ", " & _
                                                                                  " ID_Pedido = " & vrtIDOrcamento.Text & ", " & _
                                                                                  " Contrato = '" & AxContrato & "' " & _
                                                                                  " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                                       End If
                                           End If
                                       Next
                                 End With

                        Rem *** ITEM - ACESSORIOS **************************
                        S_Message "Marcando para exclusao todos os itens"
                                  CnnConexao.Execute "Delete * from Vendas_OrcamentosAcessorios " & _
                                                     "Where Vendas_OrcamentosAcessorios.ID_Orcamento=" & IDOrcamento

                        S_Message "Gravando os detalhes do Pedido"
                                  Dim ValorReposicao As Double
                                  With MSHFlexGridAcessorios
                                       For CountDetalhes = 1 To .Rows - 1
                                           If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                                              rstOrcamentoAcessorios.AddNew
                                              rstOrcamentoAcessorios!ID_Empresa = EmpresaID
                                              rstOrcamentoAcessorios!ID_Orcamento = IDOrcamento
                                              rstOrcamentoAcessorios!ID_Acessorio = .TextMatrix(CountDetalhes, 0)
                                              rstOrcamentoAcessorios!Codigo = IIf(Trim(.TextMatrix(CountDetalhes, 1)) = vbNullString, vbNullString, .TextMatrix(CountDetalhes, 1))
                                              rstOrcamentoAcessorios!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                              rstOrcamentoAcessorios!Unidade = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                              rstOrcamentoAcessorios!Quantidade = .TextMatrix(CountDetalhes, 4)
                                              rstOrcamentoAcessorios!Valor = CDbl(.TextMatrix(CountDetalhes, 5))
                                              rstOrcamentoAcessorios!Desconto = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 6)) = vbNullString, "0", .TextMatrix(CountDetalhes, 6)))
                                              rstOrcamentoAcessorios!Total = CDbl(.TextMatrix(CountDetalhes, 7))
                                              If IsNull(rstOrcamentoAcessorios!DataCadastro) Then rstOrcamentoAcessorios!DataCadastro = Date
                                              rstOrcamentoAcessorios.Update
                                              ValorReposicao = IIf(.TextMatrix(CountDetalhes, 9) = "", 0, .TextMatrix(CountDetalhes, 9))
                                              TotalReposicao = TotalReposicao + (.TextMatrix(CountDetalhes, 4) * ValorReposicao)
                                           End If
                                        Next
                                  End With
                         Rem ***********************************************

                         'grava os dados da Fatura
                         CnnConexao.Execute "Delete * from Vendas_OrcamentosFaturas " & _
                                            "Where ID_orcamento = " & vrtIDOrcamento.Text
                                           
                         For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                                If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                                   Let IncluirFatura = "Insert Into Vendas_OrcamentosFaturas (ID_Empresa, ID_Orcamento, DataVencimento, Valor, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                                   CnnConexao.Execute (IncluirFatura)
                                End If
                         Next
                         
                         CnnConexao.Execute "Update Vendas_Orcamentos Set TotalReposicao = " & Replace(Replace(TotalReposicao, ".", ""), ",", ".") & _
                                            " Where ID_Orcamento = " & IDOrcamento

                         If Not Silent Then MsgBox "Pedido Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                         
                         txtAutomatico.Text = vrtIDOrcamento.Text

                        'If Not GerouFatura Then
                        '          MsgBox "Pedido Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        '         SToNew
                        '         rstOrcamento.MoveLast
                        '         SToLoad
                        ' End If
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
   Select Case F_Err(Err.Number, "SToSave", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.ID = 0
        Next
        IDFaturaUnificada = 0
        txtValorFrete.Text = 0
        txtValorSeguro.Text = 0
        ComboNaturezaOperacao.ID = 1
        GerouFatura = False
        vrtSituacao.Text = "LOCAÇÃO"
        actDataInicioContrato.Text = Date
        LabelOrcamento(8).Caption = Date
        LabelCodigo.Caption = "00"
        LabelTotalEquipamento.Caption = "0,00"
        LabelTotalAcessorio.Caption = "0,00"
        LabelTotalFreteSeguro.Caption = "0,00"
        LabelTotalOrcamento.Caption = "0,00"
        mcroundbuttonMenu(26).Visible = False
        LblEquipamentosDevolvidos.Visible = False
        lblCorDevolvida.Visible = False
        axDescricaoUnicaFatura = False
        labDescricaoFatura.Visible = False
        txtDescricaoFatura.Visible = False
        mcroundbuttonMenu(13).Enabled = True

        SGradeTitulo

        comboCliente.SetFocus
        S_EndOFMessage
        Exit Sub

errGoSToNew:
   Select Case F_Err(Err.Number, "SToNew", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGridOrcamento_Click()
        S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
        With MSHFlexGridOrcamento
                 Select Case .Col
                          
                          Case 3
                               If ComboPatrimonios.ListIndex > 1 Then
                                    ComboPatrimonios.Visible = True
                                    ComboPatrimonios.Top = .Top + (.CellTop - 10)
                                    ComboPatrimonios.Left = .Left + (.CellLeft - 30)
                                    ComboPatrimonios.Height = (.CellHeight)
                                    ComboPatrimonios.Width = .CellWidth
                                    ComboPatrimonios.SetFocus
                               End If
                 End Select
          End With
End Sub

Private Sub MSHFlexGridOrcamento_DblClick()
        On Error GoTo ErrorDblClick
        
        Dim xExcluir As String
        If MSHFlexGridOrcamento.CellForeColor <> vbRed Then
                If vrtSituacao.Text = "CANCELADO" Or vrtSituacao.Text = "ENCERRADO" Then
                        S_ErroBox "Orçamento Encerrado ou Cancelado não pode excluir equipamentos", _
                                  "Equipamento não pode ser excluido.", _
                                  "Validação de Campo..."
                        Exit Sub
                End If
                If txtFatura.Text <> vbNullString Then
                        S_ErroBox "Orçamento Faturado não pode ser alterado.", _
                                  "Equipamento não pode ser excluido.", _
                                  "Validação de Campo..."
                        Exit Sub
                End If
        End If
        With MSHFlexGridOrcamento
             .Col = 1
             Let xExcluir = .Text
             .Col = 2
             Let xExcluir = xExcluir & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
              .Col = 11
              If .TextMatrix(.Row, 13) = 1 Then
                                FrameDevolvido.Visible = True
                                SGradeEquipamentoDevolvido
                                MSHFlexGridDevolvido.TextMatrix(MSHFlexGridDevolvido.Row, 1) = .TextMatrix(.Row, 11)
                                MSHFlexGridDevolvido.TextMatrix(MSHFlexGridDevolvido.Row, 2) = .TextMatrix(.Row, 12)
              Else
                                 If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf & "Atenção: Este equipamento ficará livre para Locação.", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento
                    
                                 S_Message "Excluido da grade..."
                                 
                                        Set cmdPatrimonio.ActiveConnection = CnnConexao
                                            cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioPedido"
                                        Set rstPatrimonio = cmdPatrimonio.Execute(, Array(.TextMatrix(.Row, 0), .TextMatrix(.Row, 3)), adCmdStoredProc)
                                        If rstPatrimonio.RecordCount > 0 Then
                                            If rstPatrimonio!ID_Cliente > 0 Then
                                                  CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = Null , " & _
                                                                     " ID_Pedido = Null, " & _
                                                                     " ID_Obra = 0, " & _
                                                                     " Contrato = Null " & _
                                                                     " Where ID_Produto = " & .TextMatrix(.Row, 0) & " and Patrimonio = '" & .TextMatrix(.Row, 3) & "'"
                                            
                                            End If
                                            
                                        End If
                                           
                                        'remove a linha
                                        If IDOrcamento = 0 Then
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 0) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 1) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 3) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 4) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 5) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 6) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 7) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 8) = vbNullString
                                               MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 9) = vbNullString
                    
                                        Else
                                            If .Row > 0 Then
                                               CnnConexao.Execute "Delete from Vendas_OrcamentosEquipamento where ID_OrcamentoEquipamento = " & .TextMatrix(.Row, 14)
                                               .RemoveItem .Row
                                               .AddItem vbNullString
                                            End If
                                        End If
                                 SCalculoTotalNaGrade
                End If
        End With

GoMSHFlexGridOrcamento:
                        S_EndOFMessage
                        
ErrorDblClick:
                        S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

          With MSHFlexGridOrcamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Código
                                        If Trim(.Text) = vbNullString Then
                                           With MSHFlexGridAcessorios
                                                .Col = 1: .SetFocus
                                           End With
                                        Else
                                           Dim rstEquipamento As New ADODB.Recordset
                                           Dim cmdEquipamento As New ADODB.Command
                                           
                                           Set cmdEquipamento.ActiveConnection = CnnConexao
                                               cmdEquipamento.CommandText = "SPVendas_ReturnEquipamentoOrcamento"
                                           Set rstEquipamento = cmdEquipamento.Execute(, Array(.TextMatrix(.Row, .Col), EmpresaID), adCmdStoredProc)
                                           If rstEquipamento.RecordCount > 0 Then
                                              .TextMatrix(.Row, 0) = rstEquipamento!ID_Produto
                                              .TextMatrix(.Row, 2) = IIf(IsNull(rstEquipamento!Descricao), vbNullString, rstEquipamento!Descricao)
                                              .TextMatrix(.Row, 4) = IIf(IsNull(rstEquipamento!UnidadeMedia), vbNullString, rstEquipamento!UnidadeMedia)
                                              .TextMatrix(.Row, 6) = 1
                                              axControlarEstoque = IIf(IsNull(rstEquipamento!FlagControlarEstoque), False, rstEquipamento!FlagControlarEstoque)
                                              .Col = 3
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           Else
                                              S_ErroBox "Equipamento não foi localizado", _
                                                        "Verifique se houve o cadastro deste equipamento.", _
                                                        "Validação de Campo..."
                                              .Col = 1:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                           Set rstEquipamento = Nothing
                                           Set cmdEquipamento = Nothing
                                        End If
                                        
                                        EquipamentoLancado = False
                                        Let CelulaAnterior = .Row
                                        EquipaAnt = .TextMatrix(.Row, 1)
                                        For Axcont = 1 To .Rows - 2
                                           .Row = Axcont
                                           .Col = 1
                                           If .Text = EquipaAnt Then
                                                 EquipamentoLancado = True
                                           End If
                                        Next
                                        .Row = CelulaAnterior
                                        .Col = 3
                                        
                                       'CARREGA OS ACESSORIOS DO EQUIPAMENTO
                                       If Not EquipamentoLancado Then
                                          If Len(Trim(.TextMatrix(.Row, 0))) > 0 Then SAcessorios .TextMatrix(.Row, 0)
                                       End If
                                       
                                       'se tiver apenas um Patrimonio carrega automaticamente
                                       Set cmdCarregaPatrimonio.ActiveConnection = CnnConexao
                                           cmdCarregaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioEquipamento"
                                       Set rstCarregaPatrimonio = cmdCarregaPatrimonio.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
                                       If rstCarregaPatrimonio.RecordCount = 1 Then
                                            If Not IsNull(rstCarregaPatrimonio!Patrimonio) Then .TextMatrix(.Row, 3) = rstCarregaPatrimonio!Patrimonio
                                       Else
                                             'se tiver varios Patrimonios carrega combo
                                            If rstCarregaPatrimonio.RecordCount > 1 Then
                                      
                                                     ComboPatrimonios.Visible = True
                                   
                                                     rstCarregaPatrimonio.MoveLast: rstCarregaPatrimonio.MoveFirst
                                                     ComboPatrimonios.DataArray = rstCarregaPatrimonio.GetRows(rstCarregaPatrimonio.RecordCount)
                                                     rstCarregaPatrimonio.Close
                                                     Set rstCarregaPatrimonio = Nothing
                                                     Set cmdCarregaPatrimonio = Nothing
                                                     
                                                     ComboPatrimonios.Top = .Top + (.CellTop - 10)
                                                     ComboPatrimonios.Left = .Left + (.CellLeft - 30)
                                                     ComboPatrimonios.Height = (.CellHeight)
                                                     ComboPatrimonios.Width = .CellWidth
                                                     ComboPatrimonios.SetFocus
                                            End If
                                                                                    
                                       End If

                                    Case 2 'Descricao
                                           .Col = 3
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 3 'Patrimonio
                                           If MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> "" Then
                                              .Col = 4
                                              Exit Sub
                                           End If
                                           
                                           Set cmdPatrimonio.ActiveConnection = CnnConexao
                                               cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioPedido"
                                           Set rstPatrimonio = cmdPatrimonio.Execute(, Array(.TextMatrix(.Row, 0), .TextMatrix(.Row, .Col)), adCmdStoredProc)
                                           If rstPatrimonio.RecordCount > 0 Then
                                               If rstPatrimonio!FlagManutencao Then
                                                        S_ErroBox "Patrimonio em manutenção ", _
                                                                  "Para utilizar este Patrimonio libere em Manutenção de Ordem de Serviço.", _
                                                                  "Validação de Campo..."
                                                       .Col = 3: .SetFocus
                                                       Exit Sub
                                               Else
                                                    If rstPatrimonio!ID_Cliente > 0 And Not axControlarEstoque Then
                                                        S_ErroBox "O equipamento com este Patrimonio está locado no cliente '", rstPatrimonio!Cliente & "'" & _
                                                                  "Equipamento está locado.", _
                                                                  "Validação de Campo..."
                                                       .Col = 3: .SetFocus
                                                       Exit Sub
                                                    End If
                                              End If
                                           Else
                                              
                                               S_ErroBox "Patrimonio não foi localizado", _
                                                        "Verifique se houve o cadastro deste Patrimonio para este equipamento.", _
                                                        "Validação de Campo..."
                                              .Col = 3:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                              Exit Sub
                                           End If
                                           
                                           .TextMatrix(.Row, 5) = Format(IIf(IsNull(rstPatrimonio!ValorVenda), 0, rstPatrimonio!ValorVenda), cMaskCurrency)
                                           .Col = 5
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 4 'Unidade
                                          .Col = 5
                                    Case 5 'Quantidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           '.TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                           '                      * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                           '                      - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
                                           .Col = 6
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 6 'Quantidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado a quantidade locada.", _
                                                        "Informe quantidade locada.", _
                                                        "Validações de Campos"
                                              .Col = 5: .SetFocus
                                           Else
                                              .TextMatrix(.Row, 7) = Format(FReturnValorFaixa(.TextMatrix(.Row, 0), IIf(Len(Trim(txtDiasContrato.Text)) = 0, 0, txtDiasContrato.Text)), cMaskCurrency)
                                              '.TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                              '                   * IIf(Trim(.TextMatrix(.Row, 5)) = vbNullString, 0, .TextMatrix(.Row, 5))) _
                                              '                   - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
                                              .Col = 7
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                    
                                    Case 7 'Valor
                                           If Trim(.Text) = "" Then
                                              S_ErroBox "Não foi informado o valor para o Equipamento.", _
                                                        "Informe o valor para este Equipamento.", _
                                                        "Validação de Campos"
                                              Let FlagEquipamentoValor = True
                                              .Col = 7:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            Else
                                               Let FlagEquipamentoValor = False
                                               .Text = Format(.Text, cMaskCurrency)
                                               .TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                                                 - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
                                               .Col = 8:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            End If
                                    Case 8 'SubLocado
                                           If Trim(.Text) = "" Then .Text = "0,00"
                                           If Trim(.Text) <> vbNullString Then
                                              .TextMatrix(.Row, 8) = Format(.TextMatrix(.Row, 8), cMaskCurrency)
                                              '.TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                              '                      * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                              '                      - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
                                           End If
                                           .Col = 9
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 9 'Total
                                           .TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                                                 - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           .AddItem vbNullString
                                           If .Row + 1 = .Rows Then
                                              .Row = .Rows - 1
                                           Else
                                              .Row = .Row + 1
                                           End If
                                               
                                           SCalculoTotalNaGrade
                                           SLastLine MSHFlexGridOrcamento
                                           'S_FlexColor RGB(193, 223, 239), RGB(225, 225, 255), MSHFlexGridOrcamento
                                           S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                                           .Col = 1: .SetFocus
                                   End Select
                           Case vbKeyBack
                                If .Col = 1 Or .Col = 3 Then
                                   If .Col = 1 And MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> vbNullString Then
                                                   S_ErroBox "O Equipamento não pode ser alterado depois do Pedido gravado." & vbCrLf & _
                                                             "Se deseja alterar o Equipamento, exclua-o no pedido lance o que deseja.", _
                                                             "Excluir a linha com o Equipamento.", _
                                                             "Validação de Campo..."
                                                  .Col = 1: .SetFocus
                                                  Exit Sub
                                   End If

                                   If .Col = 3 And MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> vbNullString Then
                                                   S_ErroBox "O Patrimonio não pode ser  alterado. Se deseja alterar o patrimonio " & vbCrLf & _
                                                             "Exclua do pedido e lance o patrimonio que deseja.", _
                                                             "Excluir a linha com o Patrimonio.", _
                                                             "Validação de Campo..."
                                                  .Col = 3: .SetFocus
                                                  Exit Sub
                                   End If
                                   
                                   If Trim(.Text) <> vbNullString Then
                                      S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 1 Or .Col = 3 Or .Col = 7 Or .Col = 8 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 1 Or .Col = 3 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 3 Or .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                      If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                   End If
                                End If
                 End Select
            End With
            'SCorPelaRequisicaoItens

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub


Private Sub MSHFlexGridUltimosOrcamentos_DblClick()
        vrtIDOrcamento.Text = MSHFlexGridUltimosOrcamentos.TextMatrix(MSHFlexGridUltimosOrcamentos.Row, 1)
        If Trim(vrtIDOrcamento.Text) <> vbNullString Then
           With rstOrcamento
                If .RecordCount > 0 Then .MoveFirst
                .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                If Not .EOF Then Stoload
           End With
        End If
        S_EndOFMessage
End Sub



Private Sub txtAutomatico_Change()
        S_Message "Busca pelo Pedido..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      With rstOrcamento
                           If .RecordCount > 0 Then .MoveFirst
                              .Find "ID_Orcamento=" & txtAutomatico.Text
                              If Not .EOF Then Stoload
                      End With
                    End If

        S_EndOFMessage
End Sub

Private Sub txtBairroCliente_GotFocus()
        With txtBairroCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBairroCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtCidadeCliente.SetFocus
End Sub

Private Sub txtBairroCliente_LostFocus()
        txtBairroCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtBairroObra_GotFocus()
         With txtBairroObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBairroObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCidadeObra.SetFocus
End Sub

Private Sub txtBairroObra_LostFocus()
        txtBairroObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtCelularCliente_GotFocus()
         With txtCelularCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCelularCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(25).SetFocus
End Sub

Private Sub txtCelularCliente_LostFocus()
        txtCelularCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidadeCliente_GotFocus()
        With txtCidadeCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCidadeCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstadoCliente.SetFocus
End Sub

Private Sub txtCidadeCliente_LostFocus()
        txtCidadeCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidadeObra_GotFocus()
        With txtCidadeObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCidadeObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEstadoObra.SetFocus
End Sub

Private Sub txtCidadeObra_LostFocus()
        txtEstadoObra.BackColor = IniColorLostFocus
End Sub



Private Sub txtCnpjCliente_GotFocus()
        With txtCnpjCliente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCnpjCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FOrcamento("Cnpj") Then
                Dim rstCadastroCliente As New ADODB.Recordset
                Dim cmdCadastroCliente As New ADODB.Command
                
                Set cmdCadastroCliente.ActiveConnection = CnnConexao
                    cmdCadastroCliente.CommandText = "SP_ReturnConsisteClientes"
                Set rstCadastroCliente = cmdCadastroCliente.Execute(, txtCnpjCliente.Text, adCmdStoredProc)
                If rstCadastroCliente.RecordCount > 0 Then
                       S_ErroBox "Já existe um cliente com este CNPJ ou CPF.", _
                                  "Cliente já cadastrado.", _
                                  "Validação de Campo..."
                       Exit Sub
                End If
                Set rstCadastroCliente = Nothing
                Set cmdCadastroCliente = Nothing
                txtInscricaoEstadualCliente.SetFocus
           End If
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCnpjCliente_LostFocus()
        txtCnpjCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtComplementoCliente_GotFocus()
         With txtComplementoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComplementoCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairroCliente.SetFocus
End Sub

Private Sub txtComplementoCliente_LostFocus()
        txtComplementoCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtComplementoObra_GotFocus()
        With txtComplementoObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComplementoObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairroObra.SetFocus
End Sub

Private Sub txtComplementoObra_LostFocus()
        txtComplementoObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtComprador_GotFocus()
         With txtComprador
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComprador_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacaoFatura.SetFocus
End Sub

Private Sub txtComprador_LostFocus()
        txtComprador.BackColor = IniColorLostFocus
End Sub

Private Sub txtCondicoesPagamento_GotFocus()
        With txtCondicoesPagamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCondicoesPagamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
         
           'SVerificaVencimentoFatura
            SCondicaoDePagamento
            ComboSubGrupo.SetFocus
         End If
End Sub
Private Function SVerificaVencimentoFatura() As Boolean
                   Dim CountVezes As Integer

                   If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          
                    If Len(Trim(actDataInicioContrato.Text)) = 0 Then
                          S_ErroBox "Não foi informada a Data de Inicio do Contrato.", _
                                    "Informe a data de inicio do contrato.", _
                                    "Consistencia de Dados..."
                          Exit Function
                    End If
          
                    'Trazer os dias e quantidade
                  SDiasParaFaturar txtCondicoesPagamento.Text & "/"
                  For CountVezes = 1 To UBound(aDiaFatura)
                              
                      ' Validar a data pelo Fim de Semana
                      ADataE = (CDate(actDataInicioContrato.Text) + (aDiaFatura(CountVezes) - 1))
                      Do While True
                               If Is_EndOFWeek(ADataE) Then
                                      If IniHolidayAfter Then
                                         ADataE = F_NewDate(ADataE, "+")
                                      ElseIf IniHolidayBefore Then
                                             ADataE = F_NewDate(ADataE, "-")
                                      ElseIf IniHolidayToAccept Then
                                             Exit Do
                                      End If
                               Else
                                      Exit Do
                               End If
                      Loop
                      If Format(ADataE, "yyyy/mm/dd") < Format(Date, "yyyy/mm/dd") Then
                           S_ErroBox "Vencimento da Fatura, menor que a data atual.", _
                                     "Verifique a data de Vencimento da Fatura a ser gerada.", _
                                     "Consistência de Dados..."
                           Exit Function
                       
                       End If
                  Next

End Function
Private Sub txtCondicoesPagamento_LostFocus()
         txtCondicoesPagamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtSubContrato.SetFocus
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub



Private Sub txtContratoRenovar_GotFocus()
          With txtContratoRenovar
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtContratoRenovar_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If Len(Trim(txtContratoRenovar.Text)) > 0 Then
                txtContratoRenovar.Text = F_Zero(txtContratoRenovar.Text, 5)
                SContratosLancados txtContratoRenovar.Text
                 If MSHFlexGridRenovacao.Rows > 2 Then actDataInicioRenovacao.SetFocus
             End If
          End If
End Sub

Private Sub txtContratoRenovar_LostFocus()
        txtContratoRenovar.BackColor = IniColorLostFocus
End Sub


Private Sub txtDescricaoFatura_GotFocus()
          With txtDescricaoFatura
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtDescricaoFatura_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(32).SetFocus
End Sub

Private Sub txtDescricaoFatura_LostFocus()
         txtDescricaoFatura.BackColor = IniColorLostFocus
End Sub

Private Sub txtDiasContrato_GotFocus()
          With txtDiasContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
          WhereIm = False
End Sub

Private Sub txtDiasContrato_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            If Len(Trim(txtDiasContrato.Text)) > 0 And Len(Trim(actDataInicioContrato.Text)) > 0 Then txtVencimentoLocacao.Text = DateAdd("d", Val(txtDiasContrato.Text) - 1, actDataInicioContrato.Text)
            txtObservação.SetFocus
         End If
End Sub

Private Sub txtDiasContrato_LostFocus()
          If Len(Trim(txtDiasContrato.Text)) > 0 And Len(Trim(actDataInicioContrato.Text)) > 0 Then txtVencimentoLocacao.Text = DateAdd("d", Val(txtDiasContrato.Text) - 1, actDataInicioContrato.Text)
          txtDiasContrato.BackColor = IniColorLostFocus
          If Not IsNumeric(txtDiasContrato.Text) Then txtDiasContrato.SetFocus
End Sub


Private Sub txtDiasRenovacao_GotFocus()
         With txtDiasRenovacao
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtDiasRenovacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If Len(Trim(txtDiasRenovacao.Text)) > 0 And Len(Trim(actDataInicioRenovacao.Text)) > 0 Then
                  txtVencimentoRenovacao.Text = DateAdd("d", Val(txtDiasRenovacao.Text) - 1, actDataInicioRenovacao.Text)
                  mcroundbuttonMenu(21).SetFocus
             End If
         End If
End Sub

Private Sub txtDiasRenovacao_LostFocus()
        txtDiasRenovacao.BackColor = IniColorLostFocus
End Sub





Private Sub txtEnderecoCliente_GotFocus()
        With txtEnderecoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEnderecoCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNroCliente.SetFocus
End Sub

Private Sub txtEnderecoCliente_LostFocus()
         txtEnderecoCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtEnderecoObra_GotFocus()
        With txtEnderecoObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEnderecoObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNroObra.SetFocus
End Sub

Private Sub txtEnderecoObra_LostFocus()
         txtEnderecoObra.BackColor = IniColorLostFocus
End Sub



Private Sub txtEstadoCliente_GotFocus()
         With txtEstadoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstadoCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtTelefoneCliente.SetFocus
End Sub

Private Sub txtEstadoCliente_LostFocus()
          txtEstadoCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstadoObra_GotFocus()
        With txtEstadoObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstadoObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(23).SetFocus
End Sub

Private Sub txtEstadoObra_LostFocus()
        txtEstadoObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtInscricaoEstadualCliente_GotFocus()
        With txtInscricaoEstadualCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInscricaoEstadualCliente_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtNomeCliente.SetFocus
End Sub

Private Sub txtInscricaoEstadualCliente_LostFocus()
         txtInscricaoEstadualCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtLocalEntrega_GotFocus()
        With txtLocalEntrega
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLocalEntrega_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave False
End Sub

Private Sub txtLocalEntrega_LostFocus()
        txtLocalEntrega.BackColor = IniColorLostFocus
End Sub

Private Sub txtMotivoEncerramento_GotFocus()
        With txtMotivoEncerramento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtMotivoEncerramento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(19).SetFocus
End Sub

Private Sub txtMotivoEncerramento_LostFocus()
        txtMotivoEncerramento.BackColor = IniColorLostFocus
End Sub

Private Sub txtNomeCliente_GotFocus()
        With txtNomeCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtNomeCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then MaskCepCliente.SetFocus
End Sub

Private Sub txtNomeCliente_LostFocus()
          txtNomeCliente.BackColor = IniColorLostFocus
End Sub

Private Sub TxtNomeObra_GotFocus()
         With TxtNomeObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub TxtNomeObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then MasCepObra.SetFocus
End Sub

Private Sub TxtNomeObra_LostFocus()
         TxtNomeObra.BackColor = IniColorLostFocus
End Sub




Private Sub txtNroCliente_GotFocus()
        With txtNroCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtNroCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtComplementoCliente.SetFocus
End Sub

Private Sub txtNroCliente_LostFocus()
        txtNroCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroObra_GotFocus()
         With txtNroObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtNroObra_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtComplementoObra.SetFocus
End Sub

Private Sub txtNroObra_LostFocus()
        txtNroObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservação_GotFocus()
         With txtObservação
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtObservação_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtSubLocação.SetFocus
         
End Sub

Private Sub txtObservação_LostFocus()
         txtObservação.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacaoEquipamentos_Change()
        S_LockButton Me, True
End Sub

Private Sub txtObservacaoAcessorio_Change()
        S_LockButton Me, True
End Sub

Private Sub txtObservacaoFatura_GotFocus()
          With txtObservacaoFatura
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtObservacaoFatura_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtLocalEntrega.SetFocus
End Sub

Private Sub txtObservacaoFatura_LostFocus()
        txtObservacaoFatura.BackColor = IniColorLostFocus
End Sub


Private Sub txtPedidoCliente_GotFocus()
         With txtPedidoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtPedidoCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtComprador.SetFocus
End Sub

Private Sub txtPedidoCliente_LostFocus()
        txtPedidoCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtSubContrato_GotFocus()
         With txtSubContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtSubContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtSubContrato.Text = vbNullString Then txtSubContrato.Text = "01"
           txtSubContrato.Text = F_Zero(txtSubContrato.Text, 2)
           actDataInicioContrato.SetFocus
        End If
End Sub

Private Sub txtSubContrato_LostFocus()
         txtSubContrato.BackColor = IniColorLostFocus
End Sub




Private Sub txtSubLocação_GotFocus()
            With txtSubLocação
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
            End With
            WhereIm = False
End Sub

Private Sub txtSubLocação_KeyPress(KeyAscii As Integer)
            If KeyAscii = vbKeyReturn Then
                With MSHFlexGridOrcamento
                    .Col = 1: .SetFocus
                End With
            End If
End Sub

Private Sub txtSubLocação_LostFocus()
            txtSubLocação.BackColor = IniColorLostFocus
End Sub


Private Sub txtTelefoneCliente_GotFocus()
        With txtTelefoneCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefoneCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelularCliente.SetFocus
End Sub

Private Sub txtTelefoneCliente_LostFocus()
        txtTelefoneCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorFrete_GotFocus()
        With txtValorFrete
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorFrete_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
              If Len(Trim(txtValorFrete.Text)) > 0 Then txtValorFrete.Text = Format(txtValorFrete.Text, cMaskCurrency)
              txtValorSeguro.SetFocus
         End If
End Sub

Private Sub txtValorFrete_LostFocus()
        txtValorFrete.BackColor = IniColorLostFocus
        If Len(Trim(txtValorFrete.Text)) = 0 Then txtValorFrete.Text = 0
        SCalculoTotalNaGrade
End Sub


Private Sub txtObservacaoEquipamentos_GotFocus()
          With txtObservacaoEquipamentos
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtObservacaoEquipamentos_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtCondicoesPagamento.SetFocus
End Sub

Private Sub txtObservacaoEquipamentos_LostFocus()
          txtObservacaoEquipamentos.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacaoAcessorio_GotFocus()
          With txtObservacaoAcessorio
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtObservacaoacessorio_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtCondicoesPagamento.SetFocus
End Sub

Private Sub txtObservacaoacessorio_LostFocus()
          txtObservacaoAcessorio.BackColor = IniColorLostFocus
End Sub

Private Sub ComboCliente_GotFocus()
        S_LockButton Me, True
        WhereIm = False
End Sub

Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FOrcamento("Cliente") Then comboObra.SetFocus
           txtEndereço.Text = IIf(IsNull(comboCliente.Column(3)), vbNullString, comboCliente.Column(3))
           txtNumero.Text = IIf(IsNull(comboCliente.Column(10)), vbNullString, comboCliente.Column(10))
           txtBairro.Text = IIf(IsNull(comboCliente.Column(4)), vbNullString, comboCliente.Column(4))
           txtCidade.Text = IIf(IsNull(comboCliente.Column(5)), vbNullString, comboCliente.Column(5))
           txtEstado.Text = IIf(IsNull(comboCliente.Column(6)), vbNullString, comboCliente.Column(6))
           txtCondicoesPagamento.Text = IIf(IsNull(comboCliente.Column(7)), vbNullString, comboCliente.Column(7))
           'Verifica se Cliente está bloqueado
           SVerificaClienteBloqueado
           
           ScomboObra
        End If
End Sub

Private Sub comboObra_GotFocus()
        S_LockButton Me, True
        WhereIm = False
End Sub

Private Sub comboObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FOrcamento("Obra") Then ComboVendedor.SetFocus
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF2
                    If Shift = 1 Then
                       Select Case LCase(Screen.ActiveControl.Name)
                              Case "mshflexgridorcamento": SObservacaoEquipamento
                              Case "MSHFlexGridAcessorios": SObservacaoEquipamento
                       End Select
                    End If
               Case vbKeyF3: SToKeyPress
               Case vbKeyF4: StoReport
               Case vbKeyF5
                    If Shift = 1 Then
                       SToSearchNumber
                    Else
                       SToSearch
                    End If
               Case vbKeyF6: FrameCancelamento.Visible = True: FrameCancelamento.Top = 0
               Case vbKeyF7: SToSave False
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
        End Select
End Sub

Private Sub Form_Load()
    
         On Error GoTo errGoForm_Load

        S_Message "Acionando Janela de Pedidos..."
                  Let VersaoWin = "V1.0.0.0 Pedidos de Locação / Vendas."
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
                  vrtSituacao.BackColor = RGB(192, 223, 239)
                  vrtElaborado.BackColor = RGB(192, 223, 239)
                  vrtSituacao.BackColor = vbYellow
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_Orcamentos") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_OrcamentosEquipamento") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_OrcamentosAcessorios") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_CadastroObras") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Faturamento_TabelaCondicoesDePagamento") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Faturamento_TabelaFormaDePagamento") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlOrcamento = "Select * From Vendas_Orcamentos " & _
                                     "Where (((Vendas_Orcamentos.FlagExclusao)=False) and ((Vendas_Orcamentos.ID_Empresa)=" & EmpresaID & ")) " & _
                                     "order by ID_Orcamento"

                  Let sqlOrcamentoEquipamento = "Select * From Vendas_OrcamentosEquipamento " & _
                                                "Where (((Vendas_OrcamentosEquipamento.FlagExclusao)=False) and ((Vendas_OrcamentosEquipamento.ID_Empresa)=" & EmpresaID & "))"

                  Let sqlOrcamentoAcessorio = "Select * From Vendas_OrcamentosAcessorios " & _
                                              "Where (((Vendas_OrcamentosAcessorios.FlagExclusao)=False) and ((Vendas_OrcamentosAcessorios.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstOrcamento = CreateObject("ADODB.RecordSet")
                  Set rstOrcamento.ActiveConnection = CnnConexao
                  rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Pedidos Equipamentos..."
                  Set rstOrcamentoEquipamento = CreateObject("ADODB.RecordSet")
                  Set rstOrcamentoEquipamento.ActiveConnection = CnnConexao
                  rstOrcamentoEquipamento.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Pedidos Acessorios..."
                  Set rstOrcamentoAcessorios = CreateObject("ADODB.RecordSet")
                  Set rstOrcamentoAcessorios.ActiveConnection = CnnConexao
                  rstOrcamentoAcessorios.Open sqlOrcamentoAcessorio, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstOrcamento.AbsolutePosition, rstOrcamento.RecordCount, Me
                  SGradeTitulo
                  
        S_Message "Carregar combos"
                  SCombos
                  SToNew
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento

                  comboCliente.SetFocus
        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub

errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next

        rstOrcamento.Close
        Set rstOrcamento = Nothing
        rstOrcamentoEquipamento.Close
        Set rstOrcamentoEquipamento = Nothing
        rstOrcamentoAcessorios.Close
        Set rstOrcamentoAcessorios = Nothing

End Sub
Private Sub SGerarContrato(FlagPatrimonio As Boolean)
        On Error GoTo errGerarContrato
        
         S_Message "Preparando dados para gerar o Contrato..."

        If Len(Trim(txtContrato.Text)) = 0 Then
            S_ErroBox "Para gerar Contrato, o campo contrato precisa ser informado", _
                      "Contrato não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar o Contrato, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
            Exit Sub
       End If
       If CDbl(LabelTotalOrcamento.Caption) = 0 Then
           S_ErroBox "O Contrato não pode ser gerado com valor Zero. Informe os Equipamentos para o Pedido", _
                      "Incluir os equipamentos locados.", _
                      "Validação de Campo..."
            Exit Sub
       End If
       
       S_RegistraLogErros 0, "Time de 3 Segundos", "SGerarContrato"
       Sleep 3000
       
       
       S_RegistraLogErros 0, "Pesquisa em Orçamentos", "SGerarContrato"
       
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                       'S_Message "Carregando View do Relatório..."
                        S_RegistraLogErros 0, "Carregando View do Relatório...", "SGerarContrato"
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(FlagPatrimonio, "rptContrato.rpt", "rptContratoSemPatrimonio.rpt"))

                        S_RegistraLogErros 0, "Carregando DataBase...", "SGerarContrato"
                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                      ' S_Message "Parametros redefinidos pelo sistema..."
                        S_RegistraLogErros 0, "S_ImpPreview...", "SGerarContrato"
                        S_ImpPreview

                      ' S_Message "Verificando localização da base de dados..."
                        S_RegistraLogErros 0, "Verificando localização da base de dados...", "SGerarContrato"
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                            
                        Next
                        
                       ' Set pCrystalSubReport = pCrystalReport.OpenSubreport("Equipamentos")
                       ' For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                       '     pCrystalDatabaseTable.Location = IniPathDataBase
                       ' Next
                        
                       ' Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contrato_Acessorios")
                       ' For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                       '     pCrystalDatabaseTable.Location = IniPathDataBase
                       ' Next
                        
                        ' pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                        '                                        " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text & _
                        '                                        " and {Vendas_OrcamentosAcessorios.ID_Orcamento} = " & vrtIDOrcamento.Text & _
                        '                                        " and {Vendas_OrcamentosEquipamento.ID_Orcamento} = " & vrtIDOrcamento.Text
                       S_RegistraLogErros 0, "RecordSelectionFormula", "SGerarContrato"
                       
                        pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                                
                        S_RegistraLogErros 0, "CRViewerRelatorios", "SGerarContrato"
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        
                        S_RegistraLogErros 0, "ToolsIimpression.CRViewerRelatorios.ViewReport", "SGerarContrato"
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing
                        
      Else
                        S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      
      FrameImprimirContrato.Visible = False
      S_EndOFMessage
      Exit Sub
      
errGerarContrato:
         S_ErroBox "Erro ao gerar o Contrato, verifique as informações. Salve o Pedido novamente e clique para gerar o Contrato", _
                   "Gravar Pedido novamente e Gerar Contrato.", _
                   "Validação de Campo..."
      
End Sub
Private Sub STermoEntrega(TermoEntrega As Boolean)

        If Len(Trim(txtContrato.Text)) = 0 Then
            S_ErroBox "Para gerar Termo de Entrega, o campo contrato precisa ser informado", _
                      "Contrato não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar o Termo de Entrega, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
            Exit Sub
       End If
       
        
        'carregar os equipamentos e acessorios num só arquivo
        
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim Quantidade As Double
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If !Codigo <> vbNullString Then
                                     If !QuantidadeDevolvida > 0 Then
                                         Quantidade = !Quantidade - !QuantidadeDevolvida
                                     Else
                                       Quantidade = !Quantidade
                                     End If
                                    If Quantidade > 0 Then
                                           CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total) " & _
                                                              "Values " & _
                                                              "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                    End If
                            End If
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempEquipamentos = Nothing
                Set cmdTempEquipamentos = Nothing
         End With

         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         Dim rstTempAcessorios As New ADODB.Recordset
         Dim cmdTempAcessorios As New ADODB.Command
         
         Set cmdTempAcessorios.ActiveConnection = CnnConexao
             cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Codigo <> vbNullString Then
                                If !QuantidadeDevolvida > 0 Then
                                      Quantidade = !Quantidade - !QuantidadeDevolvida
                                Else
                                       Quantidade = !Quantidade
                                End If
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                          End If
                          .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
         
        Sleep 3000
        
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(TermoEntrega, "rptTermoEntrega.rpt", "rptTermoRetira.rpt"))

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                       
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

Private Sub GerarOrdemServico()
       If TxtIDOrdemServico.Text = vbNullString Then SGravarOrdemServico
         
       Sleep 3000
        
       If rstOrdemServico.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrdemServico.Find "ID_OrdemServico = " & TxtIDOrdemServico.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServico.rpt")

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & TxtIDOrdemServico.Text & _
                                                                " and {Eventos_OrdemServicoItens.ID_OrdemServico} = " & TxtIDOrdemServico.Text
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
Private Sub SGravarOrdemServico()

                        Dim IdOS As Long
                        Dim sqlOrdemServico As String
                       
                        Dim FlagEquipamentosParaManutencao As Boolean
                        Dim CountFor As Integer
                        FlagEquipamentosParaManutencao = False
                        
                        'verifica se há algum equipamento marcado para Manutenção
                         With MSHFlexGridEncerramento
                                 For CountFor = 1 To .Rows - 1
                                     If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                                            .Col = 1
                                            .Row = CountFor
                                            If .CellBackColor = vbGreen Then FlagEquipamentosParaManutencao = True
                                      End If
                                  Next
                         End With
                        
                        
                         If FlagEquipamentosParaManutencao Then
                                     Let sqlOrdemServico = "Select * From Eventos_OrdemServico " & _
                                                           "Where FlagExclusao =False " & _
                                                           "order by ID_OrdemServico"
                              
                              
                                    Set rstOrdemServico = CreateObject("ADODB.RecordSet")
                                    Set rstOrdemServico.ActiveConnection = CnnConexao
                                        rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
                                    With rstOrdemServico
                                                  .AddNew
                                                  !ID_Empresa = EmpresaID
                                                  !ID_Orçamento = vrtIDOrcamento.Text
                                                  !Contrato = TxtContratoEncerrado.Text
                                                  !FlagLiberado = False
                                                  !Elaborado = pUsuarioLogado
                                                  !DataCadastro = Date
                                                  .Update
                                                  .Requery
                                                  Let IdOS = CnnConexao.Execute("Select max(ID_OrdemServico) From Eventos_OrdemServico")(0).Value
                                                  TxtIDOrdemServico.Text = IdOS
                                         End With
                                       
                                         With MSHFlexGridEncerramento
                                             For CountFor = 1 To .Rows - 1
                                                 If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                                                        .Col = 1
                                                        .Row = CountFor
                                                        If .CellBackColor = vbGreen Then
                                                               CnnConexao.Execute "Insert into Eventos_OrdemServicoItens (ID_Empresa, ID_OrdemServico, ID_Equipamento, Patrimonio, Quantidade, Observacao, DataCadastro) " & _
                                                                                  "Values " & _
                                                                                  "(" & EmpresaID & ", " & IdOS & ", " & .TextMatrix(CountFor, 0) & ", '" & .TextMatrix(CountFor, 3) & "', " & .TextMatrix(CountFor, 6) & ", '" & .TextMatrix(CountFor, 7) & "', '" & Date & "')"
                                                                                  
                                                                                  
                                                                                  
                                                               CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set FlagManutencao = True " & _
                                                                                  " where Patrimonio = '" & .TextMatrix(CountFor, 3) & "'"
                                                        End If
                                                  End If
                                              Next
                                          End With
                        
                        End If
                        
                        S_EndOFMessage


End Sub
Private Sub GerarComprovante()

        If Len(Trim(LblDataEncerrado.Caption)) = 0 Then
            S_ErroBox "Para gerar Comprovante de Encerramento encerrar primeiro o contrato", _
                      "Este Contrato não foi encerrado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
          
        
        'carregar os equipamentos e acessorios num só arquivo
        
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim Quantidade As Double
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                              If !QuantidadeDevolvida > 0 Then
                                  Quantidade = !Quantidade - !QuantidadeDevolvida
                              Else
                                Quantidade = !Quantidade
                              End If
                             If Quantidade > 0 Then
                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                             End If
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempEquipamentos = Nothing
                Set cmdTempEquipamentos = Nothing
         End With

         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         Dim rstTempAcessorios As New ADODB.Recordset
         Dim cmdTempAcessorios As New ADODB.Command
         
         Set cmdTempAcessorios.ActiveConnection = CnnConexao
             cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Quantidade <> vbNullString Then
                                If !QuantidadeDevolvida > 0 Then
                                      Quantidade = !Quantidade - !QuantidadeDevolvida
                                Else
                                       Quantidade = !Quantidade
                                End If
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                          End If
                          .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
         
        Sleep 3000
        
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptComprovanteEncerramento.rpt")

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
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

Private Sub SConsultarFatura()

        On Error GoTo ErrorConsultaFatura

        Dim CountGrid As Integer
        Dim CountTable As Long
       
        If Len(Trim(txtFatura.Text)) = 0 Then
            S_ErroBox "Não foi gerado fatura para este contrato. Gere a Fatura para depois consulta-la.", _
                      "Fatura Não Gerada.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        
        If rstOrcamento!FlagFaturaUnificada Then
                    Dim sqlFaturasUnificadas As String
                    Dim rstFaturasUnificadas As New ADODB.Recordset

                    Let sqlFaturasUnificadas = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                    rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & rstOrcamento!ID_FaturaUnificada
                     If Not rstOrcamento.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    'Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificada.rpt")
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaUnificadaCancelada.rpt", "rptFaturaUnificada.rpt"))
            
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    
                                    Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                                    For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next

                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    'pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                    '                                        " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & rstOrcamento!ID_FaturaUnificada
                                                                           
                                                                           
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & rstOrcamento!ID_FaturaUnificada & _
                                                                " and {Vendas_OrcamentosFaturasUnificadasEquipamentos.ID_OrcamentoFaturaUnificada} = " & rstOrcamento!ID_FaturaUnificada
                                                                

                                                                                                                                                                                              ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport
                                    
                                    Set pCrystalReport = Nothing
                                    Set pCrystalDatabase = Nothing
                                    Set pCrystalDatabaseTables = Nothing
                                    Set pCrystalSubReport = Nothing
                                    
                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        
        Else
        
                    'carregar os equipamentos e acessorios num só arquivo
                    
                     CnnConexao.Execute "Delete * from Temp_Relatorio"
                    
                     Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                     Dim rstTempEquipamentos As New ADODB.Recordset
                     Dim cmdTempEquipamentos As New ADODB.Command
                     
                     Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                         cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                     Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
                     With rstTempEquipamentos
                            If .RecordCount > 0 Then
                               .MoveLast: .MoveFirst
                               Do While Not .EOF
                                        If !Codigo <> vbNullString Then
                                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(!Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                        End If
                                        .MoveNext
                               Loop
                            End If
                            .Requery
                            .Close
                            Set rstTempEquipamentos = Nothing
                            Set cmdTempEquipamentos = Nothing
                     End With
            
                     Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                     Dim rstTempAcessorios As New ADODB.Recordset
                     Dim cmdTempAcessorios As New ADODB.Command
                     
                     Set cmdTempAcessorios.ActiveConnection = CnnConexao
                         cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
                     Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
                     With rstTempAcessorios
                          If .RecordCount > 0 Then
                             .MoveLast: .MoveFirst
                             Do While Not .EOF
                                     If !ID_Acessorio <> vbNullString Then
                                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(!Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                     End If
                                     .MoveNext
                             Loop
                          End If
                          .Requery
                          .Close
                          Set rstTempAcessorios = Nothing
                          Set cmdTempAcessorios = Nothing
                     End With
                  
                     S_Message "Ativando Impressão de Fatura..."
                   
                     If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
                     rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
                     If Not rstOrcamento.EOF Then
                                    
            
                                    S_Message "Carregando View do Relatório..."
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaCancelada.rpt", "rptFatura.rpt"))
            
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                            " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                                    '                                        " and {Vendas_OrcamentosFaturas.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                                           
                                    ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport
                                    Set pCrystalReport = Nothing
                                    Set pCrystalDatabase = Nothing
                                    Set pCrystalDatabaseTables = Nothing
                                    Set pCrystalSubReport = Nothing

                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        End If
        
        
ErrorConsultaFatura:
        S_EndOFMessage

End Sub

Private Sub SImprimirFaturaCancelada()

        On Error Resume Next
        
        Dim CountGrid As Integer
        Dim CountTable As Long
        
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing
       
        If FaturaUnificada Then
                    Dim sqlFaturasUnificadas As String
                    Dim rstFaturasUnificadas As New ADODB.Recordset

                    Let sqlFaturasUnificadas = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                    rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & IDFaturaUnificadaCancelada
                     If Not rstOrcamento.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaCancelada.rpt")
            
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    
                                   ' Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                                   ' For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                                   '     pCrystalDatabaseTable.Location = IniPathDataBase
                                   ' Next

                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & IDFaturaUnificadaCancelada & _
                                                                " and {Vendas_OrcamentosFaturasUnificadasEquipamentos.ID_OrcamentoFaturaUnificada} = " & IDFaturaUnificadaCancelada
                                    
                                    ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport
                                    

                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        
        Else
        
                    'carregar os equipamentos e acessorios num só arquivo
                    
                     CnnConexao.Execute "Delete * from Temp_Relatorio"
                    
                     Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                     Dim rstTempEquipamentos As New ADODB.Recordset
                     Dim cmdTempEquipamentos As New ADODB.Command
                     
                     Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                         cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                     Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
                     With rstTempEquipamentos
                            If .RecordCount > 0 Then
                               .MoveLast: .MoveFirst
                               Do While Not .EOF
                                        If !Codigo <> vbNullString Then
                                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(!Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                        End If
                                        .MoveNext
                               Loop
                            End If
                            .Requery
                            .Close
                            Set rstTempEquipamentos = Nothing
                            Set cmdTempEquipamentos = Nothing
                     End With
            
                     Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                     Dim rstTempAcessorios As New ADODB.Recordset
                     Dim cmdTempAcessorios As New ADODB.Command
                     
                     Set cmdTempAcessorios.ActiveConnection = CnnConexao
                         cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
                     Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
                     With rstTempAcessorios
                          If .RecordCount > 0 Then
                             .MoveLast: .MoveFirst
                             Do While Not .EOF
                                     If !ID_Acessorio <> vbNullString Then
                                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(!Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                     End If
                                     .MoveNext
                             Loop
                          End If
                          .Requery
                          .Close
                          Set rstTempAcessorios = Nothing
                          Set cmdTempAcessorios = Nothing
                     End With
                  
                     S_Message "Ativando Impressão de Fatura..."
                   
                     If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
                     rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
                     If Not rstOrcamento.EOF Then
                                    
            
                                    S_Message "Carregando View do Relatório..."
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaCancelada.rpt")
            
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                            " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text

                                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & FaturaCancelada & "'"
                                    pCrystalReport.FormulaFields.GetItemByName("DataFatura").Text = "'" & DataFaturaCancelada & "'"
                                    ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport

                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        End If
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing

        S_EndOFMessage

End Sub

Private Sub SGerarFatura(TipoFatura As Integer)
         
        On Error GoTo SErrorGerarFatura
        
        Dim CountGrid As Integer
        
        
        TipoGerarFatura = Str(TipoFatura)
        
        If MSHFlexGridPagamento.TextMatrix(1, 1) = "" Then
              S_ErroBox "Não foram geradas as parcelas da Fatura. Informe as condições de pagamento", _
                        "Gerar as parcelas", _
                        "Validação de Campo..."
              Exit Sub
        End If
        
        
        If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar Fatura, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
           Exit Sub
        End If
        If Len(Trim(txtContrato.Text)) = 0 Then
            S_ErroBox "Para gerar Fatura, o contrato precisa ser informado", _
                      "Contrato não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        If Len(Trim(txtFatura.Text)) > 0 Then
            S_ErroBox "Este contrato já gerou fatura. Não pode gerar mais de uma fatura.", _
                     "Fatura Gerada.", _
                     "Validação de Campo..."
            Exit Sub
        End If
        If vrtSituacao.Text = "CANCELADO" Then
                MsgBox "Este Pedido teve o contrato Cancelado." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If

        MSGAlerta.titulo = "Gerar Fatura"
        MSGAlerta.Mensagem = "Preparando Dados para Impressão. Aguarde!"
        MSGAlerta.Show
        DoEvents
        
        'salva as informações da fatura
        SToSave True
        
        CnnConexao.BeginTrans
        
        'Pega ultima Fatura
        If Len(Trim(txtFatura.Text)) = 0 Then
             Dim rstUltimaFatura As New ADODB.Recordset
             Dim cmdUltimaFatura As New ADODB.Command
             Let sqlUltimaFatura = "Select UltimaFatura, UltimaFaturaSemRecolhimento From Vendas_ConfiguracaoFaturamento " & _
                                   "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
             Set rstUltimaFatura = CreateObject("ADODB.RecordSet")
             Set rstUltimaFatura.ActiveConnection = CnnConexao
             rstUltimaFatura.Open sqlUltimaFatura, , adOpenKeyset, adCmdTable
             With rstUltimaFatura
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      
                      If TipoFatura = 1 Then
                            axUltimaFatura = Val(!UltimaFatura) + 1
                            axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                            !UltimaFatura = axUltimaFatura
                      Else
                            axUltimaFatura = Val(!UltimaFaturaSemRecolhimento) + 1
                            axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                            !UltimaFaturaSemRecolhimento = axUltimaFatura
                      
                      End If
                     .Update
                     .Requery
                    
                      If MSHFlexGridPagamento.TextMatrix(1, 1) <> vbNullString Then
                            CnnConexao.Execute "Update Vendas_Orcamentos Set " & _
                                               "NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "', " & _
                                               "DataFatura = '" & Date & "', " & _
                                               "VencimentoFatura = '" & MSHFlexGridPagamento.TextMatrix(1, 1) & "' " & _
                                               "Where ID_Orcamento = " & vrtIDOrcamento.Text
                     End If

                      Let sqlOrcamento = "Select * From Vendas_Orcamentos " & _
                                         "Where (((Vendas_Orcamentos.FlagExclusao)=False) and ((Vendas_Orcamentos.ID_Empresa)=" & EmpresaID & "))"
                                         
                      Set rstOrcamento = CreateObject("ADODB.RecordSet")
                      Set rstOrcamento.ActiveConnection = CnnConexao
                      rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                      
                   End If
             End With
             txtFatura.Text = axUltimaFatura
             txtDataFatura.Text = Date
        End If
        
        GerouFatura = True
        
        'carregar os equipamentos e acessorios num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        'CnnConexao.Execute "Delete * from Temp_Relatorio where ID_Orcamento = " & vrtIDOrcamento.Text
         
         
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                             If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(!Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                             End If
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempEquipamentos = Nothing
                Set cmdTempEquipamentos = Nothing
         End With

         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         Dim rstTempAcessorios As New ADODB.Recordset
         Dim cmdTempAcessorios As New ADODB.Command
         
         Set cmdTempAcessorios.ActiveConnection = CnnConexao
             cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & F_ChangerAccent(!Unidade) & "', " & Replace(!Quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                         End If
                         .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
      
        'Insere no Financeiro
        SIntegrandoAoFinanceiro
        
        CnnConexao.CommitTrans
        
        S_Message "Ativando Impressão de Fatura..."
       On Error GoTo ErrorReport
       
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing


                        S_Message "Carregando View do Relatório..."
                        If axDescricaoUnicaFatura Then
                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaDescricaoUnica.rpt")
                        Else
                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFatura.rpt")
                        End If

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                        '                                       " and {Vendas_OrcamentosFaturas.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                               
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      rstOrcamento.Requery
              
      mcroundbuttonMenu(26).Visible = False ' True
      mcroundbuttonMenu(13).Enabled = True
      FrameGerarDuplicata.Visible = False
      Unload MSGAlerta
      S_EndOFMessage
      Exit Sub
      
SErrorGerarFatura:
         Unload MSGAlerta
         CnnConexao.RollbackTrans
         S_ErroBox "Erro ao gerar a fatura!!!", "Entre em contato com o suporte.", "Gerar Fatura..."
         FrameGerarDuplicata.Visible = False
         
ErrorReport:
      S_EndOFMessage
End Sub
Private Sub SEncerrarContrato()
        Dim sqlContratoEncerrado As String
        
        S_Message "Encerrando Contrato " & TxtContratoEncerrado.Text
        
        If Len(Trim(TxtContratoEncerrado.Text)) = 0 Then
            S_ErroBox "Não foi informado o Contrato a ser Encerrado. Pesquise o contrato a ser Encerrado", _
                      "Contrato Não Informado.", _
                      "Validação de Campo..."
               Exit Sub
        End If
        
        If Len(Trim(ActDataEncerramentoContrato.Text)) = 0 Then
            S_ErroBox "Não foi informado a data que o contrato foi Encerrado.", _
                      "Informe a Data de Encerramento.", _
                      "Validação de Campo..."
               Exit Sub
        End If
        If Len(Trim(txtMotivoEncerramento.Text)) = 0 Then
            S_ErroBox "Não foi informado a motivo de encerramento do contrato.", _
                      "Informe a motivo de Encerramento.", _
                      "Validação de Campo..."
               Exit Sub
        End If
        Dim slqString As String
        
        slqString = "Update Vendas_Orcamentos " & _
                           "Set Situacao = 'ENCERRADO', " & _
                           "DataEncerramento = '" & ActDataEncerramentoContrato.Text & "', " & _
                           "EncerradoPor = '" & NomeUsuario & "', " & _
                           "MotivoEncerramento = '" & txtMotivoEncerramento.Text & "' " & _
                           "Where Contrato = '" & txtContrato.Text & "'"
        
        CnnConexao.Execute slqString
         
       'Libera o Patrimonio
       Dim CountDetalhes As Integer
       With MSHFlexGridOrcamento
           For CountDetalhes = 1 To .Rows - 1
                If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                     CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set " & _
                                         " ID_Cliente = 0 , " & _
                                         " ID_Pedido = 0 , " & _
                                         " ID_Obra = 0 , " & _
                                         " Contrato = Null " & _
                                         " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                   
                End If
          Next
      End With
      
      Let sqlContratoEncerrado = "Select * From Vendas_CadastroProdutosPatrimonio " & _
                                 "Where (((Vendas_CadastroProdutosPatrimonio.FlagExclusao)=False) and left(Vendas_CadastroProdutosPatrimonio.Contrato,5) = '" & Left(TxtContratoEncerrado.Text, 5) & "')"
                                 
      Set rstContratoEncerrado = CreateObject("ADODB.RecordSet")
      Set rstContratoEncerrado.ActiveConnection = CnnConexao
      rstContratoEncerrado.Open sqlContratoEncerrado, , adOpenKeyset, adCmdTable
      With rstContratoEncerrado
          If .RecordCount > 0 Then .MoveFirst
          Do While Not .EOF
                 !ID_Cliente = 0
                 !ID_Pedido = 0
                 !ID_Obra = 0
                 !Contrato = Null
                 .Update
                 .MoveNext
           Loop
      End With
      Dim IdOS As Long
      Dim sqlOrdemServico As String
      Dim rstOrdemServico As New ADODB.Recordset
      Dim FlagEquipamentosParaManutencao As Boolean
      Dim CountFor As Integer
      FlagEquipamentosParaManutencao = False
      
      'verifica se há algum equipamento marcado para Manutenção
       With MSHFlexGridEncerramento
               For CountFor = 1 To .Rows - 1
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then FlagEquipamentosParaManutencao = True
                    End If
                Next
       End With
      
      
       If FlagEquipamentosParaManutencao And TxtIDOrdemServico.Text = vbNullString Then
            SGravarOrdemServico
       End If
       Let sqlOrcamento = "Select * From Vendas_Orcamentos " & _
                          "Where (((Vendas_Orcamentos.FlagExclusao)=False) and ((Vendas_Orcamentos.ID_Empresa)=" & EmpresaID & ")) " & _
                          "order by ID_Orcamento"

     S_Message "Abrindo o arquivo de Pedidos..."
     Set rstOrcamento = CreateObject("ADODB.RecordSet")
     Set rstOrcamento.ActiveConnection = CnnConexao
     rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
    
     txtAutomatico.Text = LabelCodigo.Caption
 
     MsgBox "Contrato Encerrado com sucesso.", vbExclamation, "Contrato Encerrado"
     
     FrameEncerrarContrato.Visible = False
     
     GerarComprovante


End Sub
Private Sub SAcessorios(argID As Long)
        Dim rstAcessorios As New ADODB.Recordset
        Dim cmdAcessorios As New ADODB.Command
        
        Set cmdAcessorios.ActiveConnection = CnnConexao
            cmdAcessorios.CommandText = "SPReturn_ProdutosAcessorios"
        Set rstAcessorios = cmdAcessorios.Execute(, argID, adCmdStoredProc)
        With rstAcessorios
              
              Do While Not .EOF
                        
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Componente
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!Quantidade), vbNullString, !Quantidade)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5) = 0
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = 0
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = 0
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 9) = IIf(IsNull(!ValorVenda), 0, !ValorVenda)
                       MSHFlexGridAcessorios.AddItem vbNullString
                         
                       .MoveNext
               Loop
               .Close
               Set rstAcessorios = Nothing
               Set cmdAcessorios = Nothing
         End With

End Sub

Private Sub SIntegrandoAoFinanceiro()

          'se este pedido gerou uma receita, será excluida e lançada novamente
          'CnnConexao.Execute "Delete * from Financeiro_Financas Where ID_Pedido = " & vrtIDOrcamento.Text

            Dim SqlViewFinanceiro As String
            Dim rstFinanceiro As New ADODB.Recordset
            Dim CountDetalhes As Integer


'            S_Message "Gravando os detalhes da Requisicao"
'                      Dim cmdInsetFinanceiro As New ADODB.Command
'                      Dim parInsetFinanceiro As New ADODB.Parameter
'                      Dim CountDetalhes As Integer
'                      If MSHFlexGridPagamento.Rows = 1 Then
'                          S_ErroBox "Não foi informado nenhum valor para ser carregado no financeiro", _
'                                    "Informe uma Condição de Pagamento cadastrada", _
'                                    "Consistência de Dados"
'                          Exit Sub
'                      End If
'                      For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
'                           With cmdInsetFinanceiro
'                           Set .ActiveConnection = CnnConexao
'                           .CommandText = "SPInsert_IntegracaoComFinanceiro"
'                           .CommandType = adCmdStoredProc
'                           If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
'                              Set parInsetFinanceiro = .CreateParameter("parDataCadastro", adDate, , , Date): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parIDEstabelecimento", adInteger, , , ComboCliente.ID): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parIDEmpresa", adInteger, , , EmpresaID): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parIDDocumento", adInteger, , , 9): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parDocumento", adChar, , 10, axUltimaFatura): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parNotaFiscal", adChar, , 10, axUltimaFatura): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parTipo", adChar, , 1, TipoGerarFatura): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parIDSubGrupo", adInteger, , , ComboSubGrupo.ID): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parValor", adCurrency, , 12, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0))): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parDataPrevisao", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parDataVencimento", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parDataPagamento", adDate, , 10, Null): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parIDBanco", adInteger, , 12, ComboBanco.ID): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parValorPago", adCurrency, , 12, 0): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parObjeto", adChar, , 50, actDataInicioContrato.Text & " A " & txtVencimentoLocacao.Text): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parIDPedido", adInteger, , 10, vrtIDOrcamento.Text): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parFlagOperacao", adBoolean, , 12, True): .Parameters.Append parInsetFinanceiro
'                              Set parInsetFinanceiro = .CreateParameter("parFlagStatus", adBoolean, , 12, False): .Parameters.Append parInsetFinanceiro
'                              .Execute
'
'
'                          End If
'                          Set cmdInsetFinanceiro = Nothing
'                          Set parInsetFinanceiro = Nothing
'                          End With
'                      Next

                      Let SqlViewFinanceiro = "Select * From Financeiro_Financas " & _
                                              "Where Financeiro_Financas.FlagOperacao= True " & _
                                              "Order by Financeiro_Financas.ID_Financas"
                     Set rstFinanceiro = CreateObject("ADODB.RecordSet")
                     Set rstFinanceiro.ActiveConnection = CnnConexao
                     rstFinanceiro.Open SqlViewFinanceiro, , adOpenKeyset, adCmdTable
                     With rstFinanceiro
                          For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                              If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                                    .AddNew
                                    !ID_Empresa = EmpresaID
                                    !DataCadastro = Date
                                    !ID_Estabelecimento = comboCliente.ID
                                    !ID_TipoDocumento = 9
                                    !Documento = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                                    !NotaFiscal = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                                    !Tipo = IIf(TipoGerarFatura = vbNullString, "1", Trim(TipoGerarFatura))
                                    !ID_SubGrupo = ComboSubGrupo.ID
                                    !Valor = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0) = vbNullString, 0, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)))
                                    !DataPrevisao = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                                    !DataVencimento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                                    !DataPagamento = Null
                                    !ID_Banco = ComboBanco.ID
                                    !ValorPago = 0
                                    !Objeto = actDataInicioContrato.Text & " A " & txtVencimentoLocacao.Text
                                    !ID_Pedido = vrtIDOrcamento.Text
                                    !FlagOperacao = True
                                    !FlagStatus = False
                                    .Update
                                    .Requery
                              End If
                           Next
                     End With
                      
End Sub

Private Sub txtValorSeguro_GotFocus()
         With txtValorSeguro
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtValorSeguro_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                If Len(Trim(txtValorSeguro.Text)) > 0 Then txtValorSeguro.Text = Format(txtValorSeguro.Text, cMaskCurrency)
                txtPedidoCliente.SetFocus
         End If
End Sub

Private Sub txtValorSeguro_LostFocus()
        txtValorSeguro.BackColor = IniColorLostFocus
        If Len(Trim(txtValorSeguro.Text)) = 0 Then txtValorSeguro.Text = 0
        SCalculoTotalNaGrade
End Sub

Private Sub SRenovacaoContrato()

         On Error GoTo GoSToSaveRenovaContrato

         If MsgBox("Confirma Renovação do Contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                    "Renovação de Contrato.") = vbNo Then GoTo GoSToSaveRenovaContrato
        
        
                 If Not FOrcamento("ClienteRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("ObraRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("EstoquRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("DataInicioRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("DiasRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("DataFimRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("ContratoRenovacao") Then GoTo GoSToSaveRenovaContrato
                 
                 Dim txtSubContratoRenovar As String
                 
                 'pega o ultimo contrato e utiliza os dados dele
                 
                 Dim rstContratosLancados As New ADODB.Recordset
                 Dim cmdContratosLancados As New ADODB.Command
               
                 Set cmdContratosLancados.ActiveConnection = CnnConexao
                     cmdContratosLancados.CommandText = "SP_ReturnContratosRenovacao"
                 Set rstContratosLancados = cmdContratosLancados.Execute(, txtContratoRenovar.Text, adCmdStoredProc)
                 With rstContratosLancados
                       If .RecordCount > 0 Then
                           .MoveFirst
                       Else
                           S_ErroBox "Não foi encontrado dado do Contrato Informado para renovação.", _
                                     "Renovação cancelada.", _
                                     "Validação de Campos"
                           Exit Sub
                       End If
                  End With
                  'Marcando Contratos Renovados
                  Dim SQLRenovar As String
                  SQLRenovar = "Update Vendas_Orcamentos set FlagRenovado = true " & _
                               " Where Contrato = '" & txtContratoRenovar.Text & "'"
                  CnnConexao.Execute SQLRenovar
                                       
        
                  With rstOrcamento
                      
                           .AddNew
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = rstContratosLancados!ID_Cliente
                           !ID_Obra = rstContratosLancados!ID_Obras
                           !Elaborado = rstContratosLancados!Elaborado
                           !Situacao = "RENOVAÇÃO"
                           !CondicoesPagamento = rstContratosLancados!CondicoesPagamento
                           !ID_Vendedor = rstContratosLancados!ID_Vendedor
                           !ID_SubGrupo = 75   'subgrupo Renovação
                           !ID_Banco = 0
                           !Contrato = txtContratoRenovar.Text    '
                           !subcontrato = F_Zero(Trim(Str(Val(rstContratosLancados!subcontrato) + 1)), 2)
                           !DataInicioContrato = IIf(Trim(actDataInicioRenovacao.Text) = vbNullString, Null, actDataInicioRenovacao.Text)
                           !DiasContrato = IIf(Trim(txtDiasRenovacao.Text) = vbNullString, Null, txtDiasRenovacao.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoRenovacao.Text) = vbNullString, Null, txtVencimentoRenovacao.Text)
                           !Observacao = IIf(Trim(rstContratosLancados!Observacao) = vbNullString, Null, rstContratosLancados!Observacao)
                           !SubLocacao = IIf(Trim(rstContratosLancados!SubLocacao) = vbNullString, Null, rstContratosLancados!SubLocacao)
                           
                           !TotalEquipamento = CDbl(IIf(Trim(rstContratosLancados!TotalEquipamento) = vbNullString, "0", rstContratosLancados!TotalEquipamento))
                           !TotalAcessorios = CDbl(IIf(Trim(rstContratosLancados!TotalAcessorios) = vbNullString, "0", rstContratosLancados!TotalAcessorios))
                           !TotalOrcamento = CDbl(IIf(Trim(rstContratosLancados!TotalOrcamento) = vbNullString, "0", rstContratosLancados!TotalOrcamento))
                           !FretePorConta = rstContratosLancados!FretePorConta
                           !DataEntrega = IIf(Trim(rstContratosLancados!DataEntrega) = vbNullString, Null, rstContratosLancados!DataEntrega)
                           !ID_Transportadora = rstContratosLancados!ID_Transportadora
                           !ID_NaturezaOperação = rstContratosLancados!ID_NaturezaOperação
                           !ValorFrete = 0  ' CDbl(IIf(Trim(rstContratosLancados!ValorFrete) = vbNullString, "0", rstContratosLancados!ValorFrete))
                           !ValorSeguro = 0  'CDbl(IIf(Trim(rstContratosLancados!ValorSeguro) = vbNullString, "0", rstContratosLancados!ValorSeguro))
                           !Comprador = IIf(Trim(rstContratosLancados!Comprador) = vbNullString, Null, rstContratosLancados!Comprador)
                           !ObservacaoFatura = IIf(Trim(rstContratosLancados!ObservacaoFatura) = vbNullString, Null, rstContratosLancados!ObservacaoFatura)
                           !LocalEntrega = IIf(Trim(rstContratosLancados!LocalEntrega) = vbNullString, Null, rstContratosLancados!LocalEntrega)
                           !NumeroFatura = vbNullString
                           !FlagFaturaUnificada = False
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           Let IDOrcamento = !ID_Orcamento
                           vrtIDOrcamento.Text = !ID_Orcamento
                           txtSubContratoRenovar = Str(Val(rstContratosLancados!subcontrato) + 1)
               End With
               
               S_Message "Gravando os detalhes do Pedido"
               Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
               Dim ValorUnitario As Double
               Dim QuantidadeDevolvida As Integer
               Dim rstEquipamentos As New ADODB.Recordset
               Dim cmdEquipamentos As New ADODB.Command
         
               Set cmdEquipamentos.ActiveConnection = CnnConexao
                   cmdEquipamentos.CommandText = "SP_ReturnContratosRenovacaoEquipamentos"
               Set rstEquipamentos = cmdEquipamentos.Execute(, MSHFlexGridRenovacao.TextMatrix(1, 0), adCmdStoredProc)
               With rstEquipamentos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                            QuantidadeDevolvida = 0
                            If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                            If Not IsNull(!ID_Equipamento) And (!Quantidade - QuantidadeDevolvida) > 0 Then
                                    ValorUnitario = FReturnValorFaixa(!ID_Equipamento, txtDiasRenovacao.Text)
                                    If ValorUnitario = 0 Then ValorUnitario = !Valor
                                    
                                    
                                    rstOrcamentoEquipamento.AddNew
                                    rstOrcamentoEquipamento!ID_Empresa = EmpresaID
                                    rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                    rstOrcamentoEquipamento!ID_Equipamento = !ID_Equipamento
                                    rstOrcamentoEquipamento!Codigo = !Codigo
                                    rstOrcamentoEquipamento!Descricao = !Descricao
                                    rstOrcamentoEquipamento!Patrimonio = !Patrimonio
                                    rstOrcamentoEquipamento!UnidadeMedida = !UnidadeMedida
                                    rstOrcamentoEquipamento!Preco = !Preco
                                    rstOrcamentoEquipamento!Quantidade = !Quantidade - QuantidadeDevolvida
                                    rstOrcamentoEquipamento!Valor = Replace(Replace(ValorUnitario, ".", ""), ",", ".")
                                    rstOrcamentoEquipamento!Desconto = 0
                                    rstOrcamentoEquipamento!Total = (!Quantidade - QuantidadeDevolvida) * ValorUnitario
                                    rstOrcamentoEquipamento!DataCadastro = Date
                                    rstOrcamentoEquipamento.Update
                                    rstOrcamentoEquipamento.Requery
                                    
                                    
                                    Dim AxContratoRenovar As String
                                    AxContratoRenovar = txtContratoRenovar.Text & "/" & txtSubContratoRenovar
                                    
                                    CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Pedido = " & vrtIDOrcamento.Text & ", " & _
                                                       " ID_Obra = " & rstContratosLancados!ID_Obras & ", " & _
                                                       " ID_Cliente = " & rstContratosLancados!ID_Cliente & ", " & _
                                                       " Contrato = '" & AxContratoRenovar & "' " & _
                                                       " Where ID_Produto = " & !ID_Equipamento & " and Patrimonio = '" & !Patrimonio & "'"
                                                       
                            
                            End If
                            .MoveNext
                          Loop
                     End If
                      
               End With
               
               
                Rem *** CARREGANDO ACESSÓRIOS ***
               Dim rstAcessorios As New ADODB.Recordset
               Dim cmdAcessorios As New ADODB.Command
         
               Set cmdAcessorios.ActiveConnection = CnnConexao
                   cmdAcessorios.CommandText = "SP_ReturnContratosRenovacaoAcessorios"
               Set rstAcessorios = cmdAcessorios.Execute(, MSHFlexGridRenovacao.TextMatrix(1, 0), adCmdStoredProc)
               With rstAcessorios
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                QuantidadeDevolvida = 0
                                If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                          
                                rstOrcamentoAcessorios.AddNew
                                rstOrcamentoAcessorios!ID_Empresa = EmpresaID
                                rstOrcamentoAcessorios!ID_Orcamento = IDOrcamento
                                rstOrcamentoAcessorios!ID_Acessorio = !ID_Acessorio
                                rstOrcamentoAcessorios!Codigo = !Codigo
                                rstOrcamentoAcessorios!Descricao = !Descricao
                                rstOrcamentoAcessorios!Unidade = !Unidade
                                rstOrcamentoAcessorios!Quantidade = !Quantidade - QuantidadeDevolvida
                                rstOrcamentoAcessorios!Valor = !Valor
                                rstOrcamentoAcessorios!Desconto = 0
                                rstOrcamentoAcessorios!Total = !Valor * (!Quantidade - QuantidadeDevolvida)
                                rstOrcamentoAcessorios!DataCadastro = Date
                                rstOrcamentoAcessorios.Update
                                .MoveNext
                          Loop
                     End If
                      
               End With
               rstOrcamento.Requery
               'rstOrcamento.Close
               'Set rstOrcamento = Nothing
                 
               MsgBox "Renovação de Contrato Realizada com Sucesso!", vbExclamation + vbOKOnly, "Renovação de Contrato"
               FrameRenovacao.Visible = False
               rstOrcamento.MoveLast
               Stoload
               S_EndOFMessage
               Exit Sub
               
               
GoSToSaveRenovaContrato:
         MsgBox "Erro na Renovação de Contrato. Entre em contato com o suporte tecnico!", vbExclamation + vbOKOnly, "Problemas na Renovação de Contrato"
         S_EndOFMessage
End Sub

Private Sub SCadastroCliente()
        Dim rstCadastroCliente As New ADODB.Recordset
        Dim IDAdicaoCliente As Integer
        
        If Trim(txtCnpjCliente.Text) <> vbNullString And Trim(txtNomeCliente.Text) <> vbNullString Then
               rstCadastroCliente.Open "Select * From Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastroCliente
                      .AddNew
                      !ID_Empresa = EmpresaID
                      !CNPJ = IIf(Trim(txtCnpjCliente.Text) = vbNullString, Null, txtCnpjCliente.Text)
                      !InscricaoEstadual = IIf(Trim(txtInscricaoEstadualCliente.Text) = vbNullString, Null, txtInscricaoEstadualCliente.Text)
                      !Nome = IIf(Trim(txtNomeCliente.Text) = vbNullString, Null, txtNomeCliente.Text)
                      !Fantasia = IIf(Trim(txtNomeCliente.Text) = vbNullString, Null, Left(txtNomeCliente.Text, 20))
                      !Cep = IIf(Trim(MaskCepCliente.Text) = vbNullString, Null, MaskCepCliente.Text)
                      !Endereco = IIf(Trim(txtEnderecoCliente.Text) = vbNullString, Null, txtEnderecoCliente.Text)
                      !numero = IIf(Trim(txtNroCliente.Text) = vbNullString, Null, txtNroCliente.Text)
                      !Complemento = IIf(Trim(txtComplementoCliente.Text) = vbNullString, Null, txtComplementoCliente.Text)
                      !Bairro = IIf(txtBairroCliente.Text = vbNullString, Null, txtBairroCliente.Text)
                      !Cidade = IIf(txtCidadeCliente.Text = vbNullString, Null, txtCidadeCliente.Text)
                      !Estado = IIf(Trim(txtEstadoCliente.Text) = vbNullString, Null, txtEstadoCliente.Text)
                      !Telefone = IIf(Trim(txtTelefoneCliente.Text) = vbNullString, Null, txtTelefoneCliente.Text)
                      !Celular = IIf(Trim(txtCelularCliente.Text) = vbNullString, Null, txtCelularCliente.Text)
                      .Update
                      .Requery
                      IDAdicaoCliente = CnnConexao.Execute("Select max(ID_Cliente) From Cadastro_Clientes")(0).Value
                      rstCadastroCliente.Close
                      Set rstCadastroCliente = Nothing
               End With
               ScomboCliente
               comboCliente.ID = IDAdicaoCliente
        End If
        
        comboCliente.SetFocus
End Sub


Private Sub SCadastroObra()
        Dim CadastrarEstabelecimento As String
        Dim rstCadastroObra As New ADODB.Recordset
        Dim ProximoCodigo As String
        Dim IDAdicao As Integer
        
        If Trim(TxtNomeObra.Text) <> vbNullString Then
               rstCadastroObra.Open "Select * From Vendas_CadastroObras Where ((Vendas_CadastroObras.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastroObra
                      .AddNew
                      !ID_Cliente = comboCliente.ID
                      !ID_Empresa = EmpresaID
                      !ID_Situacao = 1
                      !Nome = IIf(Trim(TxtNomeObra.Text) = vbNullString, Null, TxtNomeObra.Text)
                      !Fantasia = IIf(Trim(TxtNomeObra.Text) = vbNullString, Null, Left(TxtNomeObra.Text, 45))
                      !Cep = IIf(Trim(MasCepObra.Text) = vbNullString, Null, MasCepObra.Text)
                      !Endereco = IIf(Trim(txtEnderecoObra.Text) = vbNullString, Null, txtEnderecoObra.Text)
                      !numero = IIf(Trim(txtNroObra.Text) = vbNullString, Null, txtNroObra.Text)
                      !Complemento = IIf(Trim(txtComplementoObra.Text) = vbNullString, Null, txtComplementoObra.Text)
                      !Bairro = IIf(txtBairroObra.Text = vbNullString, Null, txtBairroObra.Text)
                      !Cidade = IIf(txtCidadeObra.Text = vbNullString, Null, txtCidadeObra.Text)
                      !Estado = IIf(Trim(txtEstadoObra.Text) = vbNullString, Null, txtEstadoObra.Text)
                      .Update
                      .Requery
                      IDAdicao = CnnConexao.Execute("Select max(ID_Obras) From Vendas_CadastroObras")(0).Value
                      rstCadastroObra.Close
                      Set rstCadastroObra = Nothing
               End With
               ScomboObra
               comboObra.ID = IDAdicao
        End If
        
        comboObra.SetFocus
End Sub

Private Sub vrtIDOrcamento_Change()
           On Error Resume Next

           S_Message "Busca pelo Pedido..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      If Len(Trim(vrtIDOrcamento.Text)) > 0 Then
                            With rstOrcamento
                                 If .RecordCount > 0 Then .MoveFirst
                                    .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                                    If Not .EOF Then Stoload
                            End With
                      End If
                    End If

        S_EndOFMessage
End Sub

Private Sub GerarBoletos()
         
         On Error GoTo errorGerarBoleto
         
         If Not FConsisteBoleto("Banco") Then Exit Sub
         
         Dim retorno As Integer
         Dim ArquivoBoleto As Long
         Dim pastaGravacao As String
         Dim conta As Integer
         Dim Celula As String
         Dim CountGrid As Integer
         Dim ParametroBoleto As String
         Dim LinhaDigitavel As String
         Dim NroBanco As Integer
         Dim ValorCobrado As Double
         Dim InformacaoCaixa As String
         Dim DataLimite As String
         Dim DataVencimento As String
         
         Dim rstBancos As New ADODB.Recordset
         Dim cmdBancos As New ADODB.Command
           
         Set cmdBancos.ActiveConnection = CnnConexao
             cmdBancos.CommandText = "SP_ReturnBoletosBanco"
         Set rstBancos = cmdBancos.Execute(, ComboBanco.ID, adCmdStoredProc)
         With rstBancos
              If .RecordCount > 0 Then
                  NroBanco = !numero
                  Agencia = !Agencia
                  ContaCorrente = !ContaCorrente
                  Carteira = !Carteira
                  If Not IsNull(!InformacaoCaixa1) Then InformacaoCaixa = !InformacaoCaixa1
                  If Not IsNull(!InformacaoCaixa2) Then InformacaoCaixa = InformacaoCaixa & ";" & !InformacaoCaixa2
                  If Not IsNull(!InformacaoCaixa3) Then InformacaoCaixa = InformacaoCaixa & ";" & !InformacaoCaixa3
              End If
         End With
         
         
       
           NossoNumero = FAtualizaNossoNumero(NroBanco)
           
           'Campos da linha digitavel
           Dim campo1 As String
           Dim campo2 As String
           Dim campo3 As String
           Dim campo4 As String
           Dim campo5 As String
           Dim CampoLivre As String
           
           For CountGrid = 1 To MSHFlexGridPagamento.Rows - 1
               If MSHFlexGridPagamento.TextMatrix(CountGrid, 1) <> vbNullString Then
                       DataVencimento = MSHFlexGridPagamento.TextMatrix(CountGrid, 1)
                       DataLimite = DateAdd("d", IIf(IsNull(rstBancos!DataLimite), 0, rstBancos!DataLimite), DataVencimento)
                       ValorBoleto = Format(MSHFlexGridPagamento.TextMatrix(CountGrid, 0), cMaskCurrency)
                       ValorBoletoCodigoBarra = MSHFlexGridPagamento.TextMatrix(CountGrid, 0) * 100
                       
                       CampoLivre = rstBancos!Agencia & rstBancos!Carteira & F_Zero(CStr(NossoNumero), 11) & rstBancos!ContaCorrente
                       
                       'gera o codigo de barras
                       CodigoBarras
                       
                       campo1 = FCalculaDac(IIf(IsNull(rstBancos!numero), "0000", rstBancos!numero) + "9" + Left(CampoLivre, 5))
                       campo2 = FCalculaDac(Mid(CampoLivre, 6, 10))
                       campo3 = FCalculaDac(Mid(CampoLivre, 16, 10))
                       campo4 = Mid(CodigoBarraComDigito, 5, 1)
                       campo5 = FatorVencimento & F_Zero(ValorBoletoCodigoBarra, 10)
                       
                       LinhaDigitavel = campo1 & " " & campo2 & " " & campo3 & " " & campo4 & " " & campo5
                                  '       QualBanco|LocalDePagamento|DataVencimento|Beneficiario|Agencia|AgenciaDigito|Conta|ContaDigito|DataLimite|EspecieDocumento|Aceite|DataProcessamento|NossoNumero|Carteira|EspecieMoeda|ValorPrincipal|ValorDescontoAbatimento|ValorOutrasDeducoes|ValorMoraMulta|ValorOutrosAcrescimos|ValorCobrado|CnpjCpf|NomePagador|Endereco|Numero|Complemento|Cidade|Bairro|Estado|CodigoBarra|LinhaDigitavel|ContraApresentacao|Protegido|ProtegidoPrimeirosNumerosCPF|LeiDeTransparencia|BoletoInstrucao
                                         
                       ValorCobrado = ValorBoleto
                                         
                       ParametroBoleto = rstBancos!numero & "|" & F_ChangerAccentHTML(rstBancos!LocalPagamento) & "|" & MSHFlexGridPagamento.TextMatrix(CountGrid, 1) & "|" & F_ChangerAccentHTML(EmpresaNome) & "|" & rstBancos!Agencia & "|" & rstBancos!DigitoAgencia & "|" & _
                                         rstBancos!ContaCorrente & "|" & rstBancos!Digito & "|" & DataLimite & "|2|N|" & Date & "|" & NossoNumero & "|" & rstBancos!Carteira & "|9|" & Format(ValorBoleto, cMaskCurrency) & "|0.00|0.00|" & Format(rstBancos!Multa, cMaskCurrency) & "|0.00|" & Format(ValorBoleto, cMaskCurrency) & "|" & FDadosCliente & "|" & _
                                         CodigoBarraComDigito & "|" & LinhaDigitavel & "|2|2|2||" & F_ChangerAccentHTML(InformacaoCaixa)
                    
                      'gerar arquivo txt igual ao apollo
                      Dim caminho As String
                     ' caminho = App.Path & "\" & CStr(NossoNumero) + "_" + CStr(Year(Date)) + CStr(Month(Date)) + CStr(Day(Date)) + ".txt"
                       caminho = "C:\VB6\Fontes\Locacao\Ativa\Boletos\BoletoArquivos\" & CStr(NossoNumero) + "_" + CStr(Year(Date)) + CStr(Month(Date)) + CStr(Day(Date)) + ".txt"
                      
                      If FSO.FileExists(caminho) Then
                         FSO.DeleteFile caminho
                      End If
                      
                      pastaGravacao = caminho
                      ArquivoBoleto = FreeFile
                      Open pastaGravacao For Output As #ArquivoBoleto
                           Print #ArquivoBoleto, ParametroBoleto
                      Close #ArquivoBoleto
                      
                      'abre o gerador de Boletos
                       retorno = ExecCmd("C:\VB6\Fontes\Locacao\Ativa\Boletos\ZuardinaBoleto.exe")
                End If
         Next
         
         CnnConexao.Execute "Update Vendas_Orcamentos Set " & _
                            " DataBoleto = '" & Date & "'," & _
                            " RemessaGerada = False " & _
                            " Where ID_orcamento = " & vrtIDOrcamento
         
         MsgBox "Boletos gerados com Sucesso!!!", vbExclamation + vbOKOnly, "Boletos"
         
         'apagar os arquivos
         If FSO.FileExists(caminho) Then
            FSO.DeleteFile caminho
         End If
         
errorGerarBoleto:
         S_EndOFMessage
End Sub

Private Function FDadosCliente() As String
        On Error GoTo errorDadosCliente


         Dim rstClientes As New ADODB.Recordset
         Dim cmdClientes As New ADODB.Command
           
         Set cmdClientes.ActiveConnection = CnnConexao
             cmdClientes.CommandText = "SP_ReturnBoletosCliente"
         Set rstClientes = cmdClientes.Execute(, comboCliente.ID, adCmdStoredProc)
         With rstClientes
              If .RecordCount > 0 Then
                 If Not IsNull(!Nome) Then NomeCliente = !Nome
                 If Not IsNull(!CNPJ) Then CNPJ = !CNPJ
                 If Not IsNull(!Endereco) Then Endereco = !Endereco
                 If Not IsNull(!numero) Then numero = !numero
                 If Not IsNull(!Complemento) Then Complemento = !Complemento
                 If Not IsNull(!Cep) Then Cep = !Cep
                 If Not IsNull(!Cidade) Then Cidade = !Cidade
                 If Not IsNull(!Bairro) Then Bairro = !Bairro
                 If Not IsNull(!Estado) Then Estado = !Estado
              End If
         End With
         rstClientes.Close
         FDadosCliente = CNPJ & "|" & F_ChangerAccentHTML(Left(NomeCliente, 50)) & "|" & F_ChangerAccentHTML(Endereco) & "|" & numero & "|" & F_ChangerAccentHTML(Complemento) & "|" & Cep & "|" & F_ChangerAccentHTML(Cidade) & "|" & F_ChangerAccentHTML(Bairro) & "|" & Estado
         
errorDadosCliente:
        S_EndOFMessage
End Function
Private Function FConsisteBoleto(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "Banco"
                    If Trim(ComboBanco.ID) = 0 Then
                          S_ErroBox "Banco não informado para gerar os boletos", _
                                    "Informe um banco para gerar os boletos", _
                                    "Validações de Campos"
                          Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Banco": ComboBanco.SetFocus
           End Select
        End If
        FConsisteBoleto = Flag
End Function


Private Function FCalculaDac(Valor As String) As String
        Dim digitoRetorno As String
        Dim valorCalculado As String
        
        On Error GoTo errFCalculaDac

        digitoRetorno = FCalcModulo10(Left(Valor, 4))
        valorCalculado = Left(Valor, 4) + CStr(digitoRetorno)
        
        digitoRetorno = FCalcModulo10(Right(Valor, 4))
        valorCalculado = valorCalculado + "." + Left(Valor, 4) + CStr(digitoRetorno)
          
        FCalculaDac = valorCalculado
        Exit Function
        
errFCalculaDac:
        FCalculaDac = "0000.0000"
End Function
Private Function FLinhaDigitavel(campo1 As String, campo2 As String, campo3 As String, campo4 As String, campo5 As String)
                
End Function

Private Function FCodigoBarras()

End Function

Private Function FAtualizaNossoNumero(NroBanco) As Long
        Dim NossoNumero As Long
        
On Error GoTo ErrAtualizaNossoNumero
        
       NossoNumero = CnnConexao.Execute("Select InicioNossoNumero from Cadastro_Bancos where Id_bancos=" + CStr(ComboBanco.ID))(0).Value
       NossoNumero = NossoNumero + 1
       CnnConexao.Execute "Update Cadastro_Bancos set InicioNossoNumero = " & NossoNumero & _
                          " Where ID_Bancos = " & ComboBanco.ID
                 
       FAtualizaNossoNumero = NossoNumero
       Exit Function
       
ErrAtualizaNossoNumero:
                FAtualizaNossoNumero = 1
End Function
Private Function FFatorVencimento(DataVencimento As Date) As Integer
        Dim dataResultado As Integer
        DataBase = "07/10/1997"
        
        dataResultado = DateDiff("y", DataBase, DataVencimento)
        FFatorVencimento = dataResultado
End Function
Public Function FCalculaModulo11(ByVal num As String) As String
    Dim comprimento, i, algarismo
    Dim Soma, multiplicador As Long
    Dim Resto As String
    
On Error GoTo errFCalculaModulo11

    comprimento = Len(num)
    multiplicador = 9
    
    For i = comprimento To 1 Step -1
        algarismo = CInt(Mid(num, i, 1))
        Soma = Soma + algarismo * multiplicador
        multiplicador = IIf(multiplicador = 2, 9, multiplicador - 1)
    Next
    Resto = Soma Mod 11
    FCalculaModulo11 = Trim(IIf(Resto = 10, "X", Str(Resto)))
    Exit Function
    
errFCalculaModulo11:
        FCalculaModulo11 = "0"
End Function

Public Function Mod10CheckDigit(Barcode As String) As Integer
    Dim i As Integer
    Dim TotalOdd As Integer
    Dim TotalEven As Integer
    Dim Total As Integer
    Barcode = Trim(Barcode)
    'get odd numbers
    For i = 1 To Len(Barcode) Step 2
        TotalOdd = TotalOdd + CInt(Mid(Barcode, i, 1))
    Next i
    TotalOdd = TotalOdd * 3

    'get even numbers
    i = 0
    For i = 2 To Len(Barcode) Step 2
        TotalEven = TotalEven + CInt(Mid(Barcode, i, 1))
    Next i
    
    Total = TotalOdd + TotalEven
    Mod10CheckDigit = 10 - IIf(Right(Total, 1) = 0, 10, _
          Right(Total, 1))
    
    
End Function
Private Function FDigitoVerificadorCodigoBarra(CodigoBarra As String) As String
        Dim desmembra As String
        Dim NovoCodigoBarra As String
        Dim Digito  As String
        
On Error GoTo errFDigitoVerificadorCodigoBarra

        desmembra = Left(CodigoBarra, 4) + Right(CodigoBarra, 39)
        Digito = FCalculaModulo11(desmembra)
        NovoCodigoBarra = Trim(Left(CodigoBarra, 4)) + Trim(Digito) + Trim(Right(CodigoBarra, 39))
        
        FDigitoVerificadorCodigoBarra = NovoCodigoBarra
        Exit Function
        
errFDigitoVerificadorCodigoBarra:
        FDigitoVerificadorCodigoBarra = String(44, "0")
End Function

Private Sub CodigoBarras()
On Error GoTo errorCodigoBarras

        Dim IdentificacaoBanco As String
        Dim CodigoMoeda  As String
      
        Dim Valor As String
        Dim CampoLivreCodigoBarras As String

        Let IdentificacaoBanco = "237"
        Let CodigoMoeda = "9"
        Let FatorVencimento = CStr(FFatorVencimento(CDate("17/11/2010")))
        Let Valor = ValorBoletoCodigoBarra
        Let CampoLivreCodigoBarras = F_Zero(Agencia, 4) & Carteira & F_Zero(CStr(NossoNumero), 11) & F_Zero(ContaCorrente, 7) & "0"
        
        Dim CodigoBarra As String
        CodigoBarra = FFormacaoCodigoBarra(IdentificacaoBanco, CodigoMoeda, FatorVencimento, Valor, CampoLivreCodigoBarras)
        CodigoBarraComDigito = FDigitoVerificadorCodigoBarra(CodigoBarra)
        
errorCodigoBarras:
        
End Sub
Private Function FFormacaoCodigoBarra(IdentificacaoBanco As String, CodigoMoeda As String, FatorVencimento As String, Valor As String, CampoLivre As String) As String
On Error GoTo ErrFFormacaoCodigoBarra

        If IdentificacaoBanco = vbNullString Then
           Erro = "Identificação do banco ficou vazia"
           FFormacaoCodigoBarra = vbNullString
        End If
        
        If CodigoMoeda = vbNullString Then
           Erro = "Codigo da Moeda do banco ficou vazio"
           FFormacaoCodigoBarra = vbNullString
        End If
        
        If FatorVencimento = vbNullString Then
           Erro = "Fator Vencimento do banco ficou vazio"
           FFormacaoCodigoBarra = vbNullString
        End If
        
        If Valor = vbNullString Then
           Erro = "Valor do banco ficou vazio"
           FFormacaoCodigoBarra = vbNullString
        End If
        
        Dim CodigoBarra As String
        Let CodigoBarra = Left(IdentificacaoBanco, 3) + Left(CodigoMoeda, 1) + Left(FatorVencimento, 4) + F_Zero(Left(Trim(Valor), 10), 10) + Left(CampoLivre, 25)
        FFormacaoCodigoBarra = CodigoBarra
        
        Exit Function
ErrFFormacaoCodigoBarra:
            Erro = CStr(Err.Number) + Err.Description
End Function

Private Sub FCliente()

On Error GoTo ErrorCliente
         Dim rstClientes As New ADODB.Recordset
         Dim cmdClientes As New ADODB.Command
           
         Set cmdClientes.ActiveConnection = CnnConexao
             cmdClientes.CommandText = "SP_ReturnBoletosCliente"
         Set rstClientes = cmdClientes.Execute(, comboCliente.ID, adCmdStoredProc)
         With rstClientes
              If .RecordCount > 0 Then DadosCliente = !Nome & "|" & !Endereco & "|" & !Bairro & "|" & !Cep & "|" & !Cidade & "|" & !Estado
         End With
         rstClientes.Close
         
ErrorCliente:
      
End Sub
Function AjustaNum(vVal As Double, vDec As Integer) As String
   Dim vMask As String
   'AjustaNum = LTrim(Str(Int(vVal)) & "." & RPad(Trim(Str(Int((vVal - Int(vVal)) * 10 ^ vDec))), vDec, "0"))
   Select Case vDec
        Case 0
            vMask = "##,##0"
        Case 1
            vMask = "##,##0.0"
        Case 2
            vMask = "##,##0.00"
        Case 3
            vMask = "##,##0.000"
        Case 4
            vMask = "##,##0.0000"
   End Select
  
   AjustaNum = Replace(Replace(Format(vVal, vMask), ".", ""), ",", ".")

End Function






