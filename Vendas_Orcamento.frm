VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Begin VB.Form VendasOrcamento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçamento"
   ClientHeight    =   8340
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11910
   Icon            =   "Vendas_Orcamento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   8340
   ScaleWidth      =   11910
   Begin VB.TextBox txtAutomatico 
      Height          =   495
      Left            =   11160
      TabIndex        =   23
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0080FF80&
      Height          =   255
      Left            =   120
      ScaleHeight     =   195
      ScaleWidth      =   1155
      TabIndex        =   14
      Top             =   1440
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   7095
      Index           =   0
      Left            =   60
      TabIndex        =   2
      Top             =   840
      Width           =   11775
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   11280
         Picture         =   "Vendas_Orcamento.frx":628A
         Style           =   1  'Graphical
         TabIndex        =   45
         Top             =   960
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   10920
         Picture         =   "Vendas_Orcamento.frx":865C
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   960
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   8060
         Picture         =   "Vendas_Orcamento.frx":A356
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   7680
         Picture         =   "Vendas_Orcamento.frx":C728
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   8060
         Picture         =   "Vendas_Orcamento.frx":E422
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   11280
         Picture         =   "Vendas_Orcamento.frx":107F4
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox txtStatusDoOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8520
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   36
         Tag             =   "1"
         Text            =   "ATIVO"
         Top             =   240
         Width           =   3015
      End
      Begin TabDlg.SSTab SSTabOrcamento 
         Height          =   6135
         Left            =   0
         TabIndex        =   27
         Top             =   960
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   10821
         _Version        =   393216
         TabOrientation  =   1
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   706
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Orçamento"
         TabPicture(0)   =   "Vendas_Orcamento.frx":124EE
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LabelOrcamento(7)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "LabelOrcamento(10)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "MSHFDetalhes"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "txtObservacao"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).ControlCount=   4
         TabCaption(1)   =   "Ficha Financeira"
         TabPicture(1)   =   "Vendas_Orcamento.frx":1250A
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "LabelOrcamento(8)"
         Tab(1).Control(1)=   "MSHFFichaFinanceiro"
         Tab(1).ControlCount=   2
         Begin VB.TextBox txtObservacao 
            Height          =   735
            Left            =   120
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   34
            ToolTipText     =   "Observação"
            Top             =   4920
            Width           =   8175
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFFichaFinanceiro 
            Height          =   5175
            Left            =   -74880
            TabIndex        =   28
            Top             =   480
            Width           =   8175
            _ExtentX        =   14420
            _ExtentY        =   9128
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   4210752
            BackColorBkg    =   14737632
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFDetalhes 
            Height          =   4215
            Left            =   120
            TabIndex        =   30
            ToolTipText     =   "Grade de itens do orçamento."
            Top             =   480
            Width           =   8175
            _ExtentX        =   14420
            _ExtentY        =   7435
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   4210752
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin VB.Label LabelOrcamento 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Index           =   10
            Left            =   120
            TabIndex        =   35
            Top             =   4680
            Width           =   1170
         End
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Itens"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   435
            Index           =   7
            Left            =   0
            TabIndex        =   31
            Top             =   120
            Width           =   8295
         End
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Últimos Pedidos:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   435
            Index           =   8
            Left            =   -75000
            TabIndex        =   29
            Top             =   120
            Width           =   8280
         End
      End
      Begin VB.Frame FrameOrcamento 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2175
         Index           =   3
         Left            =   8445
         TabIndex        =   17
         Top             =   2400
         Width           =   3255
         Begin VB.TextBox txtIcms 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   0
            Locked          =   -1  'True
            MaxLength       =   12
            TabIndex        =   26
            Top             =   600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtPesoOrcamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   12
            TabIndex        =   24
            Top             =   1800
            Width           =   3015
         End
         Begin VB.TextBox txtCondicoesDePagamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   105
            Locked          =   -1  'True
            MaxLength       =   12
            TabIndex        =   21
            Top             =   1200
            Width           =   3015
         End
         Begin VB.TextBox txtDesconto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   19
            Top             =   240
            Width           =   1695
         End
         Begin VB.TextBox txtCoeficiente 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   12
            TabIndex        =   18
            Top             =   600
            Width           =   1695
         End
         Begin VB.Label LabelOrcamento 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "&Desconto:"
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
            Left            =   480
            TabIndex        =   42
            Top             =   240
            Width           =   915
         End
         Begin VB.Label LabelOrcamento 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Peso do Total"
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
            Index           =   13
            Left            =   135
            TabIndex        =   25
            Top             =   1560
            Width           =   1275
         End
         Begin VB.Label LabelOrcamento 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Index           =   4
            Left            =   120
            TabIndex        =   22
            Top             =   960
            Width           =   2400
         End
         Begin VB.Label LabelOrcamento 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Coeficiente:"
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
            Left            =   375
            TabIndex        =   20
            Top             =   600
            Width           =   1050
         End
      End
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   840
         TabIndex        =   0
         ToolTipText     =   "Data do Orçamento."
         Top             =   240
         Width           =   1305
         _ExtentX        =   2302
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
      Begin VB.Frame FrameOrcamento 
         Height          =   1095
         Index           =   4
         Left            =   8445
         TabIndex        =   6
         Top             =   1320
         Width           =   3255
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Número do Orçamento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   240
            Index           =   6
            Left            =   120
            TabIndex        =   9
            Top             =   120
            Width           =   3120
         End
         Begin VB.Label labelCodigo 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   29.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   120
            TabIndex        =   7
            Top             =   360
            Width           =   3015
         End
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   7680
         Picture         =   "Vendas_Orcamento.frx":12526
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   240
         Width           =   375
      End
      Begin SimpleCombo.Combo comCliente 
         Height          =   315
         Left            =   3000
         TabIndex        =   1
         ToolTipText     =   "Informe o cliente do orçamento."
         Top             =   240
         Width           =   4695
         _ExtentX        =   8281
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
      Begin SimpleCombo.Combo ComboRepresentante 
         Height          =   315
         Left            =   3000
         TabIndex        =   32
         ToolTipText     =   "Informe o representante do orçamento."
         Top             =   600
         Width           =   4695
         _ExtentX        =   8281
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
      Begin SimpleCombo.Combo ComboTipoNF 
         Height          =   315
         Left            =   8520
         TabIndex        =   38
         ToolTipText     =   "Tipo da nota fiscal"
         Top             =   600
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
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
      Begin SimpleCombo.Combo comboLocalEstoque 
         Height          =   315
         Left            =   8520
         TabIndex        =   43
         ToolTipText     =   "Local de estoque"
         Top             =   960
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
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
      Begin VB.Label LabelOrcamento 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Representante:"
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
         Left            =   1560
         TabIndex        =   33
         Top             =   600
         Width           =   1380
      End
      Begin VB.Label LabelOrcamento 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   9
         Left            =   240
         TabIndex        =   16
         Top             =   240
         Width           =   480
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   495
         Index           =   2
         Left            =   8520
         TabIndex        =   12
         ToolTipText     =   "Envia e-mail com o orçamento para o cliente."
         Top             =   6480
         Width           =   3135
         Caption         =   "  Enviar Orçamento [F11]"
         PicturePosition =   327683
         Size            =   "5530;873"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   495
         Index           =   1
         Left            =   8520
         TabIndex        =   11
         ToolTipText     =   "Fecha o orçamento tornando-o em uma venda.  Carrega automaticamento o Financeiro."
         Top             =   5985
         Width           =   3135
         VariousPropertyBits=   25
         Caption         =   "  Gravar Orçamento [F7]"
         PicturePosition =   327683
         Size            =   "5530;873"
         FontEffects     =   1073750016
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   495
         Index           =   0
         Left            =   8520
         TabIndex        =   10
         ToolTipText     =   "Chamar a janela de pesquisa de consulta de produtos"
         Top             =   5475
         Width           =   3135
         Caption         =   "  Consultar Produtos [F3]"
         PicturePosition =   327683
         Size            =   "5530;873"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin VB.Label LabelOrcamento 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Total do Orçamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Index           =   5
         Left            =   8445
         TabIndex        =   8
         Top             =   4680
         Width           =   1785
      End
      Begin VB.Label LabelOrcamento 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   1
         Left            =   2280
         TabIndex        =   4
         Top             =   240
         Width           =   660
      End
      Begin VB.Label LabelTotal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008080&
         Height          =   495
         Left            =   8445
         TabIndex        =   3
         ToolTipText     =   "Valor total do Pedido"
         Top             =   4920
         Width           =   3255
      End
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   7965
      Width           =   11910
      _ExtentX        =   21008
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   8
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2469
            MinWidth        =   2469
            Picture         =   "Vendas_Orcamento.frx":14220
            Text            =   "F4_Relatório"
            TextSave        =   "F4_Relatório"
            Object.ToolTipText     =   "Imprimir o Orçamento.  [F4]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_Orcamento.frx":19E44
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Orçamento.  [F5]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2117
            MinWidth        =   2117
            Picture         =   "Vendas_Orcamento.frx":1AC98
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Orçamento.  [F6]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_Orcamento.frx":1CDD4
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Orçamento.  [F7]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2293
            MinWidth        =   2293
            Picture         =   "Vendas_Orcamento.frx":1D230
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para um novo Orçamento.  [F8]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":234D8
            Text            =   "F9_Fechar"
            TextSave        =   "F9_Fechar"
            Object.ToolTipText     =   "Fecha o Orçamento transformado em Venda e transferindo para o Financeiro"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":290FC
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair do Orçamento.  [ESC]"
         EndProperty
         BeginProperty Panel8 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2999
            MinWidth        =   2999
            Picture         =   "Vendas_Orcamento.frx":29550
            Object.ToolTipText     =   "Orçamento atual. / Quantidade de Orçamento."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageListOrcamento 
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
            Picture         =   "Vendas_Orcamento.frx":2986C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":29CC0
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":29FDC
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":2A2F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":2A74C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":30370
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":311C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":33300
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":33754
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":399FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":39E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":3A2A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":3A40C
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":3C546
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Orcamento.frx":3C860
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   810
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   11910
      _ExtentX        =   21008
      _ExtentY        =   1429
      ButtonWidth     =   1402
      ButtonHeight    =   1376
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageListOrcamento"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   20
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeiro"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeiro Orçamento.  [Page Up]"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para o Orçamento anterior.  [Home]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Orçamento.  [End]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Orçamento.  [Page Down]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Relatório dos Orçamentos.  [F4]"
            ImageIndex      =   5
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Orçamentos.  [F5]"
            ImageIndex      =   6
            Style           =   5
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "keySearchCode"
                  Text            =   "Busca Por Código"
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um Orçamento.  [F6]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Orçamento.  [F7]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Orçamento.   [F8]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair dos Orçamentos.  [ESC}"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Caption         =   "Cálculo"
            Key             =   "keyCalculate"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Caption         =   "Calc"
            Key             =   "keyCalculador"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Caption         =   "e-Mail"
            Key             =   "keyEmail"
            ImageIndex      =   15
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "VendasOrcamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Tipo - Sim=Nota/Não=Sem Nota

Option Explicit
'Private WithEvents poSendMail As vbSendMail.clsSendMail
Dim rstClientes As New ADODB.Recordset
Dim rstOrcamento As New ADODB.Recordset
Dim rstOrcamentoItens As New ADODB.Recordset
Dim rstOrcamentoBoleto As New ADODB.Recordset
Dim rstProdutos As New ADODB.Recordset
Dim rstTabelaFormaPagamento As New ADODB.Recordset
Dim rstTabelaCondicoesPagamento As New ADODB.Recordset

Dim SqlViewClientes As String
Dim SqlViewOrcamento As String
Dim SqlViewOrcamentoItens As String
Dim SqlViewOrcamentoBoleto As String
Dim SqlViewProdutos As String
Dim SqlViewTabelaFormaPagamento As String
Dim SqlViewTabelaCondicoesPagamento As String

Dim aDiaFatura() As Integer

Dim xValor As Currency, xQuantidade As Integer
Dim xTotal As Currency, xDescontos As Currency

Dim lSave As Boolean
Dim LiOrcamentoID As ListItem
Dim VersaoWin As String

Private Sub SRepresentante(argID As Integer)
        If argID = 0 Then Exit Sub
        
        S_Message "Procurando Representante do cliente"
                  Dim CmdRepresentante As New ADODB.Command
                  Dim rstRepresentante As New ADODB.Recordset
                  'Dim Fld As adodb.Field
        
                  Set CmdRepresentante.ActiveConnection = CnnConexao
                      CmdRepresentante.CommandText = "SPVendas_ReturnRepresentanteNoOrcamento"
                  Set rstRepresentante = CmdRepresentante.Execute(, Array(EmpresaID, comCliente.ID), adCmdStoredProc)
                  With rstRepresentante
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                           ComboRepresentante.DataArray = .GetRows(.RecordCount)
                           'ComboRepresentante.ID = 1
                       End If
                       .Close
                  End With
                  Set rstRepresentante = Nothing
                  Set CmdRepresentante = Nothing
          
        S_EndOFMessage
End Sub

Private Function FSituacaoOrcamento(argID As Integer) As String
        'on error goto GoFSituacaoOrcamento
        
        Dim rstSituacao As New ADODB.Recordset
        Dim cmdSituacao As New ADODB.Command
        Dim SqlSituacao As String
        
        Set cmdSituacao.ActiveConnection = CnnConexao
            cmdSituacao.CommandText = "SPVendas_ReturnSituacaoOrcamento"
        Set rstSituacao = cmdSituacao.Execute(, Array(EmpresaID, argID), adCmdStoredProc)
        With rstSituacao
             If .RecordCount > 0 Then
                FSituacaoOrcamento = IIf(IsNull(!Descricao), vbNullString, !Descricao)
             Else
                FSituacaoOrcamento = vbNullString
             End If
        End With
        Exit Function
        
GoFSituacaoOrcamento:
             FSituacaoOrcamento = vbNullString
             S_EndOFMessage
End Function

Private Sub SToSearchNumber()
          Dim Busca As String

          Let Busca = InputBox("Informe o número do Orçamento que deseja localizar.", "Busca pelo Número do Orçamento.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstOrcamento
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Orcamento=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Orçamento foi encontrado com o número pedido.", _
                                   "Refaça a busca ou chame relatórios e verifique se existe o pedido que procura.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                           "O que foi informado não é número de orçamento.", _
                           "Busca cancelada..."
         End If

        S_EndOFMessage
End Sub

Private Function FCondicoesDePagamento(argCondicoesPagamento As Integer) As String
          Dim CatalogDB As New ADOX.Catalog
          Dim CmdDB As ADODB.Command
          Dim rstCondicoesPagamento As New ADODB.Recordset
          Dim Fld As ADODB.Field

          If argCondicoesPagamento = 0 Then
             FCondicoesDePagamento = "none"
             Exit Function
          End If

           CatalogDB.ActiveConnection = CnnConexao
           Set CmdDB = CatalogDB.Procedures("SPFaturamento_ReturnCondicoesDePagamento").Command
                 CmdDB.Parameters("IDCondicoesDePagamento") = argCondicoesPagamento
           rstCondicoesPagamento.Open CmdDB, , adOpenForwardOnly, adLockReadOnly, adCmdStoredProc
           With rstCondicoesPagamento
                  If .RecordCount = 0 Then
                     FCondicoesDePagamento = "none"
                  Else
                     FCondicoesDePagamento = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                  End If
                  .Close
                  Set rstCondicoesPagamento = Nothing
            End With

           Set CmdDB = Nothing
           Set CatalogDB = Nothing
End Function

Private Function FTitulosPagos(argID As Integer) As String
          Dim SqlViewTitulosPagos As String
          Dim rstTitulosPagos As New ADODB.Recordset
          Dim OsTitulosSao As String

          Let SqlViewTitulosPagos = "SELECT Financeiro_Financas.ID_Orcamento, Financeiro_Financas.DataVencimento, Financeiro_Financas.TipoObjeto, Financeiro_Financas.FlagStatus " & _
                                              "From Financeiro_Financas " & _
                                              "WHERE (((Financeiro_Financas.ID_Orcamento)=" & argID & ") AND ((Financeiro_Financas.FlagStatus)=False))"
          rstTitulosPagos.Open SqlViewTitulosPagos, CnnConexao, adOpenKeyset, adCmdTable
          With rstTitulosPagos
                 If .RecordCount = 0 Then Exit Function
                 .MoveLast
                 .MoveFirst
                 Do While Not .EOF
                             Let OsTitulosSao = OsTitulosSao & !TipoObjeto & ":" & CVDate(!DataVencimento) & " - "
                             .MoveNext
                 Loop
          End With
          rstTitulosPagos.Close
          Set rstTitulosPagos = Nothing

          FTitulosPagos = Trim(Left(OsTitulosSao, Len(OsTitulosSao) - 2))
End Function

Private Sub SDiasParaFaturar(argCondicao As String)
          Dim CountBarra As Integer
          Dim BarraContada As String
          Dim CountValido As Integer

          'on error GoTo errSDiasParaFaturar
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
          Exit Sub

errSDiasParaFaturar:
   Exit Sub
End Sub

Private Sub SCombo()
          S_Message "Carregando clientes..."
                    If F_ResearchTables("Cadastro_Clientes") Then
                       With rstClientes
                            If .RecordCount > 0 Then
                               .MoveLast: .MoveFirst
                               comCliente.DataArray = .GetRows(.RecordCount)
                            End If
                            .Close
                            Set rstClientes = Nothing
                       End With
                    End If

          S_Message "Carregando Tipo NF..."
                    If F_ResearchTables("SPCbo_TabelaTipoNF") Then
                       Dim SqlViewTipoNF As String
                       Dim rstTipoNF As New ADODB.Recordset

                       Let SqlViewTipoNF = "SPCbo_TabelaTipoNF"
                       Set rstTipoNF = CreateObject("ADODB.Recordset")
                       Set rstTipoNF.ActiveConnection = CnnConexao
                       rstTipoNF.Open SqlViewTipoNF, CnnConexao, adOpenForwardOnly, adLockReadOnly
                       With rstTipoNF
                            If .RecordCount > 0 Then
                               .MoveLast: .MoveFirst
                               ComboTipoNF.DataArray = .GetRows(.RecordCount)
                               ComboTipoNF.ID = 1
                            End If
                            .Close
                            Set rstTipoNF = Nothing
                        End With
                    End If
                    
          S_Message "Carregando Local de Estoque..."
                    Dim rstLocalEstoque As New ADODB.Recordset
                    Dim cmdLocalEstoque As New ADODB.Command

                    Set cmdLocalEstoque.ActiveConnection = CnnConexao
                        cmdLocalEstoque.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnLocalEstoque_Code", "SPVendas_ReturnLocalEstoque")
                    Set rstLocalEstoque = cmdLocalEstoque.Execute(, Array(EmpresaID), adCmdStoredProc)
                    With rstLocalEstoque
                         If .RecordCount > 0 Then
                            .MoveLast: .MoveFirst
                            comboLocalEstoque.DataArray = .GetRows(.RecordCount)
                            comboLocalEstoque.ID = 1
                         End If
                         .Close
                         Set rstLocalEstoque = Nothing
                         Set cmdLocalEstoque = Nothing
                     End With
        S_EndOFMessage
End Sub

Private Sub SExcluidoItemDoOrcamento()
          Dim xExcluir As String

          With MSHFDetalhes
                .Col = 0: Let xExcluir = .Text
                .Col = 1: Let xExcluir = xExcluir & " - " & .Text

                If MsgBox(.Text & vbCrLf & "Deseja Realmente EXCLUIR este produto da Grade ?", _
                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                   "Pedido de Exclusão") = vbNo Then GoTo GoSExcluidoItemDoOrcamento

                S_Message "Excluindo produto da grade..."
                               .Col = 0
                               If Trim(.Text) <> vbNullString Then
                                  If rstProdutos.RecordCount > 0 Then rstProdutos.MoveFirst
                                  rstProdutos.Find "ID_Produto=" & .Text
                                  If Not rstProdutos.EOF Then
                                     If IniProductControl Then
                                        .Col = 3
                                         rstProdutos!EstoqueDisponivel = rstProdutos!EstoqueDisponivel + CDbl(.Text)
                                         rstProdutos.Update
                                     End If
                                   End If
                                End If
                                .RemoveItem .Row
                                .AddItem vbNullString
          End With

          SCalculoTotalNaGrade

GoSExcluidoItemDoOrcamento:
                        S_EndOFMessage
End Sub

Private Sub SWindowsProdutos()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Vendas_CadastroProdutos|ID_Produto/Codigo/DescricaoResumida|ID_Produto/Código/Descrição|1|2"
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "MSHFDetalhes.Codigo"
               .Show
        End With
End Sub

'Private Sub SListViewOrcamento_DblClick()
'        Dim Criterio As String
'
'        'on error Resume Next
'        Let Criterio = "ID_Orcamento=" & Trim(Mid((ListViewOrcamento.SelectedItem.Key), 4, Len(ListViewOrcamento.SelectedItem.Key) - 3))
'
'        With rstOrcamento
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then SToLoad
'        End With
'
'        ListViewOrcamento.Visible = False
'        comCliente.SetFocus
'End Sub
'
Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "comcliente": CommandButtonTable(0).Value = True
                   Case "comborepresentante": CommandButtonTable(1).Value = True
                   Case "mshfdetalhes": SWindowsProdutos
          End Select
End Sub

Private Sub SToCadaster()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "comcliente": CommandButtonCadaster(0).Value = True
                   Case "comborepresentante": CommandButtonCadaster(1).Value = True
          End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next

          With rstOrcamento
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

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToEmail()
'          Dim LinhaDeDetalheDoProduto As String
'          Dim LinhaDeMaoDeObra As String
'          Dim bg As String
'
'           If labelCodigo.Caption = vbNullString Then GoTo GoSToEmail
'
'           Set poSendMail = New vbSendMail.clsSendMail
'
'           S_Message "Consistir paramêtros para internet "
'                            If Trim(IniParameterExitEmail) = vbNullString Then
'                               S_ErroBox "Não foi informado o SMTP para saída à internet...", _
'                                             "Vá a configuração do seu sistema e informe na aba parametros a saída para internet.", _
'                                             "Validação de Paramêtros..."
'                                GoTo GoSToEmail
'                            ElseIf Trim(IniParameterDoorEmail) = vbNullString Then
'                               S_ErroBox "Não foi informado a PORTA para saída à internet...", _
'                                             "Vá a configuração do seu sistema e informe na aba parametros a PORTA para internet.", _
'                                             "Validação de Paramêtros..."
'                                GoTo GoSToEmail
'                            End If
'
'           S_Message "Localiza o email do cliente"
'                           'existe cliente aberto
'                           If comCliente.id = 0 Then
'                              S_ErroBox "Não existe cliente aberto no orçamento...", _
'                                        "Escolha um orçamento que tenha cliente ou informe um cliente no orçamento atual...", _
'                                        "Validação de paramêtros"
'                              GoTo GoSToEmail
'                           End If
'
'                           'pega o email do cliente
'                           Dim rstEmailCliente As Recordset
'                           Dim EmailDoCliente As String
'                           Set rstEmailCliente = dbDatabase.OpenRecordset("Select Cadastro_Clientes.Email  " & _
'                                                                          "From Cadastro_Clientes " & _
'                                                                          "Where Cadastro_Clientes.ID_Cliente =" & comCliente.id)
'                           Let EmailDoCliente = IIf(IsNull(rstEmailCliente!Email), "sem email", rstEmailCliente!Email)
'                           If EmailDoCliente = "sem email" Then
'                              S_ErroBox "Não foi informado no cadastro de cliente o email", _
'                                        "Vá ao cadastro de cliente e na aba contato informe o e-mail que o cliente deseja receber mensagem", _
'                                        "Validação de paramêtros"
'                              GoTo GoSToEmail
'                           End If
'                           rstEmailCliente.Close
'                           Set rstEmailCliente = Nothing
'
'                           Rem criar o arquivo com o orçamento
'                           S_Message "Formando a cabelhado do pedido..."
'                                       Dim Body As String
'
'                                       Body = "<HTML>" & vbCrLf & vbCrLf
'                                       Body = Body & "<head>" & vbCrLf
'                                       Body = Body & "<title> ALFAMAR - ORÇAMENTO NUMERO " & labelCodigo.Caption & " </title>" & vbCrLf
'                                       Body = Body & "<STYLE>" & vbCrLf
'                                       Body = Body & "@media print { DIV.PAGEBREAK {page-break-before: always}}"
'                                       Body = Body & "</STYLE>" & vbCrLf
'                                       Body = Body & "</head>" & vbCrLf
'                                       Body = Body & "<body>" & vbCrLf
'                                       Body = Body & "<table align=center border=0 width='90%'>" & vbCrLf
'                                       Body = Body & "<tr><td width='10%' align=left valign=middle>" & vbCrLf
'                                       Body = Body & "<img src=logo.gif>" & vbCrLf
'                                       Body = Body & "</td><td align=left valign=middle>" & vbCrLf
'                                       Body = Body & "</td>" & vbCrLf
'                                       Body = Body & "<td align=right><font size=-1><b>Data: " & Format(Date, "dd/mm/yyyy") & "</font><b><BR><font size=-1><b>Hora: " & Format(Time, "hh:mm") & "h</b></font></td>" & vbCrLf
'                                       Body = Body & "</tr>" & vbCrLf
'                                       Body = Body & "</table><BR>" & vbCrLf
'
'                                       Body = Body & "<td align=left><font size=-1><b> Segue abaixo o orçamento conforme solicitado.   </font><b><BR><font size=-1></b></font></td>" & vbCrLf
'                                       Body = Body & "<td align=left><font size=-1><b> Contando com a habitual compreensão...  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
'                                       Body = Body & "<td align=left><font size=-1><b> Wilson Lola  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
'                                       Body = Body & "<td align=left><font size=-1><b> Gerente Administrativo  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
'                                       Body = Body & "<td align=left><font size=-1><b> Alfamar - Mecânica e Auto Peças Ltda.  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
'                                       Body = Body & "<td align=left><font size=-1><b> Fone 0XX 11 5011-6662 - 0XX 11 5011-1749 - 0XX 11 5011-9545 </font><b><BR><font size=-1></b></font></td>" & vbCrLf
'
'                                       Body = Body & "</tr>" & vbCrLf
'                                       Body = Body & "</table><BR>" & vbCrLf
'                                       Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
'                                       Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
'                                       Body = Body & " <th align=center><font color='" & gTableCorFonteCabecalho & "'> " & "ORÇAMENTO Nro. : " & labelCodigo.Caption & "</font></th>" & vbCrLf
'                                       Body = Body & "</tr>" & vbCrLf
'                                       Body = Body & "</table><BR>" & vbCrLf
'
'
'                                       Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
'                                       Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
'                                       Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & "Nome do Cliente : " & comCliente.Text & "</font></th>" & vbCrLf
'                                       Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & "Placa do Veículo: " & comPlaca.Text & "</font></th>" & vbCrLf
'                                       Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & "Kilometragem    : " & IIf(Trim(txtKilometragem.Text) = vbNullString, "0", txtKilometragem.Text) & "</font></th>" & vbCrLf
'                                       Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & "Total do Pedido : R$ " & Format(IIf(Trim(labTotalGeral.Caption) = vbNullString, 0, labTotalGeral.Caption), cMaskCurrency) & "</font></th>" & vbCrLf
'                                       Body = Body & "</tr>" & vbCrLf
'                                       Body = Body & "<tr>" & vbCrLf
'
'                                S_Message "Formando o detalhe do pedido..."
'                                        Dim xContaDetalhe As Integer
'                                        Let xContaDetalhe = 0
'                                        Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
'                                        Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
'                                        Body = Body & "<BR><table width='90% align=center border='0'><TR><TD><B>Descriminação de Peças :</B></TD></TR>" & vbCrLf
'                                        Body = Body & "</tr>" & vbCrLf
'                                        Body = Body & "<tr>" & vbCrLf
'
'                                        Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
'                                        Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
'                                        Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> CÓDIGO </font></th>" & vbCrLf
'                                        Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> DESCRIÇÃO </font></th>" & vbCrLf
'                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> QTDE </font></th>" & vbCrLf
'                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> VALOR </font></th>" & vbCrLf
'                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> DESCONTO </font></th>" & vbCrLf
'                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> TOTAL </font></th>" & vbCrLf
'                                        Body = Body & "</tr>" & vbCrLf
'                                        Body = Body & "<tr>" & vbCrLf
'
'                               S_Message "Loop de carga do pedido..."
'                                        For xContaDetalhe = 1 To MSHFDetalhes.Rows - 1
'                                            MSHFDetalhes.Row = xContaDetalhe
'                                            MSHFDetalhes.Col = 1
'                                            If Trim(MSHFDetalhes.Text) <> vbNullString Then
'                                               MSHFDetalhes.Col = 1
'                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
'                                               MSHFDetalhes.Col = 2
'                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
'                                               MSHFDetalhes.Col = 3
'                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
'                                               MSHFDetalhes.Col = 4
'                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
'                                               MSHFDetalhes.Col = 5
'                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
'                                               MSHFDetalhes.Col = 6
'                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
'                                               Body = Body & "</tr>" & vbCrLf
'                                            End If
'                                        Next
'
'                        S_Message "Formando a mão de obra..."
'                                    Dim xContaMao As Integer
'                                    Let xContaMao = 0
'                                    Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
'                                    Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
'                                    Body = Body & "<BR><table width='90% align=center border='0'><TR><TD><B>Descriminação da Mão de Obra - Serviços(s) Prestado(s) :</B></TD></TR>" & vbCrLf
'                                    Body = Body & "</tr>" & vbCrLf
'                                    Body = Body & "<tr>" & vbCrLf
'
'
'                                    Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
'                                    Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
'                                    Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> CÓDIGO </font></th>" & vbCrLf
'                                    Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> DESCRIÇÃO </font></th>" & vbCrLf
'                                    Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> VALOR </font></th>" & vbCrLf
'                                    Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> DESCONTO </font></th>" & vbCrLf
'                                    Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> TOTAL </font></th>" & vbCrLf
'                                    Body = Body & "</tr>" & vbCrLf
'                                    Body = Body & "<tr>" & vbCrLf
'                                    For xContaMao = 1 To MSHFMao.Rows - 1
'                                        MSHFMao.Row = xContaMao
'                                        MSHFMao.Col = 1
'                                        If Trim(MSHFMao.Text) <> vbNullString Then
'                                           MSHFMao.Col = 1
'                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
'                                           MSHFMao.Col = 2
'                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
'                                           MSHFMao.Col = 3
'                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
'                                           MSHFMao.Col = 4
'                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
'                                           MSHFMao.Col = 5
'                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
'                                           Body = Body & "</tr>" & vbCrLf
'                                        End If
'                                    Next
'
'                           Body = Body & "<BR><BR>" & vbCrLf
'                           Body = Body & "</body>" & vbCrLf
'                           Body = Body & "</HTML>" & vbCrLf
'
'                           'setando biblioteca para envio
'                           S_Message "Abrindo portas para envio..."
'                                    poSendMail.Recipient = LCase(EmailDoCliente)
'                                    poSendMail.AsHTML = True
'                                    poSendMail.SMTPHostValidation = VALIDATE_HOST_NONE
'                                    poSendMail.UseAuthentication = True
'                                    poSendMail.SMTPHost = IniParameterExitEmail '"smtp.sao.terra.com.br" ' IniParameterExitEmail    'ex.:  "smtp.sao.terra.com.br"
'                                    poSendMail.SMTPPort = IniParameterDoorEmail
'                                    poSendMail.From = "alfamarfiat@terra.com.br"
'                                    poSendMail.Subject = "Orçamento - Nro.: " & labelCodigo.Caption
'                                    poSendMail.UserName = IniParameterUserName
'                                    poSendMail.Password = F_DecryptText(IniParameterPassWordEmail, "password") '"50119545"
'                                    poSendMail.Message = Body
'                                    poSendMail.EncodeType = MIME_ENCODE
'                                    poSendMail.Send
'
'                           'fechando envio
'                           Set poSendMail = Nothing
'
'                           MsgBox "E-mail enviado com sucesso...", vbExclamation, "Processo de envio confirmado..."
'
'GoSToEmail:
             S_EndOFMessage
End Sub

Private Sub SToLoad()
        Dim xValor
        Dim xQuantidade
        Dim xDesconto
        Dim xTotal

        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToLoad
        End If

        SToNew

        S_Message "Cabeça do pedido..."
                    With rstOrcamento
                         labelCodigo.Caption = !ID_Orcamento
                         If Not IsNull(!DataCadastro) Then actData.Text = !DataCadastro
                         If Not IsNull(!ID_Cliente) Then
                            comCliente.ID = !ID_Cliente
                            SRepresentante comCliente.ID
                            If Not IsNull(!ID_Representante) Then ComboRepresentante.ID = !ID_Representante
                         End If
                         If Not IsNull(!ID_TipoNF) Then ComboTipoNF.ID = !ID_TipoNF
                         If Not IsNull(!ID_Situacao) Then
                            txtStatusDoOrcamento.Text = FSituacaoOrcamento(!ID_Situacao)
                            txtStatusDoOrcamento.Tag = !ID_Situacao
                         Else
                            txtStatusDoOrcamento.Text = FSituacaoOrcamento(1)
                            txtStatusDoOrcamento.Tag = 1
                         End If
                         If Not IsNull(!ID_TipoNF) Then ComboTipoNF.ID = !ID_TipoNF
                         If Not IsNull(!ID_LocalEstoque) Then comboLocalEstoque.ID = !ID_LocalEstoque
                         If Not IsNull(!Desconto) Then txtDesconto.Text = !Desconto
                         If Not IsNull(!Coeficiente) Then txtCoeficiente.Text = !Coeficiente
                         If Not IsNull(!ValorTotal) Then LabelTotal.Caption = !ValorTotal
                         If Not IsNull(!PesoBruto) Then txtPesoOrcamento.Text = !PesoBruto
                         FlagTipoCustomer = !Tipo
                         If Not IsNull(!CondicoesDePagamento) Then txtCondicoesDePagamento.Text = !CondicoesDePagamento
                         If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                         
                         If !ID_TipoNF = 0 Then ComboTipoNF.ID = 1
                    End With

          S_Message "Estabelecendo consulta para o produtos"
                    Dim CmdConsultaOrcamentoItens As New ADODB.Command
                    Dim rstConsultaOrcamentoItens As New ADODB.Recordset

                    Set CmdConsultaOrcamentoItens.ActiveConnection = CnnConexao
                        CmdConsultaOrcamentoItens.CommandText = "SPVendas_ReturnOrcamentoItens"
                    Set rstConsultaOrcamentoItens = CmdConsultaOrcamentoItens.Execute(, Array(labelCodigo.Caption), adCmdStoredProc)
                    With rstConsultaOrcamentoItens
                         If .RecordCount > 0 Then
                            .MoveLast: .MoveFirst
                            Let pLinhaGrade = 0
                            Do While Not .EOF
                                     Let pLinhaGrade = pLinhaGrade + 1
                                     If (MSHFDetalhes.Rows - 1) <= pLinhaGrade Then MSHFDetalhes.AddItem vbNullString
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 0) = !ID_Produto
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 3) = Format(IIf(IsNull(!ValorLista), 0, !ValorLista), cMaskCurrency)
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 4) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 5) = IIf(IsNull(!Quantidade), 1, !Quantidade)
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 6) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                                     MSHFDetalhes.TextMatrix(pLinhaGrade, 7) = IIf(IsNull(!Peso), vbNullString, !Peso)
                                     LabelTotal.Caption = Format(LabelTotal.Caption + !ValorTotal, cMaskCurrency)

                                     .MoveNext
                            Loop
                            .Close
                            Set rstConsultaOrcamentoItens = Nothing

                            S_FlexColor &H8000000E, &HE0E0E0, MSHFDetalhes
                            S_EndOFMessage
                         End If
                     End With

          S_Message "Recalcular os itens do orçamento"
                    SCalculoTotalNaGrade
                    With MSHFDetalhes
                         .Row = .Rows - 1: .Col = 1
                         .SetFocus
                    End With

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

Private Function FOrcamento(aFields As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True

        Select Case aFields
               Case "LimiteCredito"
                    If F_LockClient(comCliente.ID, 5, LabelTotal.Caption) Then
                       S_ErroBox "Cliente: " & comCliente.Text & ", esta com limite de crédito.", _
                                 "Verifique o limite no cadastro do cliente.", _
                                 "Validação de Limite de Crédito."
                       Let Flag = True
                    End If
               Case "Desconto"
                      If Trim(txtDesconto.Text) <> vbNullString Then
                         txtCoeficiente.Text = F_Coeficiente(Trim(txtDesconto.Text) & "+")
                      End If
               Case "Cliente"
                    If comCliente.ID = 0 Then
                       S_ErroBox "Sem Cliente...", _
                                 "Não foi escolhido nenhum Cliente para fazer o pedido...", _
                                 "Validação de campos..."
                       Let Flag = False
                    ElseIf Trim(labelCodigo.Caption) = "00" And F_LockClient(comCliente.ID, 3) Then
                           S_ErroBox "O Cliente " & comCliente.Text & ", esta com bloqueio na venda.", _
                                     "Para prosseguir desbloqueio o cliente em seu cadastro.", _
                                     "Validação de campos..."
                           Let Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case aFields
                  Case "Desconto": txtDesconto.SetFocus
                  Case "Cliente": comCliente.SetFocus
           End Select
        End If

        FOrcamento = Flag
End Function

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer

        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next
End Sub

Private Sub SToReport()
        VendasOrcamentoRelatorio.Show
        S_EndOFMessage
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Vendas_Orcamentos|ID_Orcamento|Orcamento|1|1"
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "ID"
               .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_MoveRegister(rstOrcamento, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstOrcamento, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstOrcamento, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstOrcamento, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub STituloProduto()
        S_Message "Configurando grade de Produtos..."
                    With MSHFDetalhes
                           .Clear
                           .Rows = 2
                           .Cols = 9

                           .Row = 0
                           .Col = 0
                           .ColWidth(0) = 0: MSHFDetalhes.CellFontBold = True
                           .CellForeColor = &HFFFF&

                           .Col = 1: .Text = "Código": .ColWidth(1) = 1160: .CellFontBold = True: .CellForeColor = &HFFFF&
                           .Col = 2: .Text = "Descrição": .ColWidth(2) = 3000: .CellFontBold = True: .CellForeColor = &HFFFF&
                           .Col = 3: .Text = "Lista.": .ColWidth(3) = 900: .CellFontBold = True: .CellForeColor = &HFFFF&
                           .Col = 4: .Text = "Unit.": .ColWidth(4) = 900:  .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                           .Col = 5: .Text = "Qtde.": .ColWidth(5) = 900:  .ColAlignment(5) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                           .Col = 6: .Text = "Total": .ColWidth(6) = 1200:  .ColAlignment(6) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                           .Col = 7: .Text = "": .ColWidth(7) = 0
                           .Col = 8: .Text = "": .ColWidth(8) = 0
                     End With

        S_EndOFMessage
End Sub

Private Sub STituloFichaFinanceira()
        S_Message "Configurando grade da Ficha Financeira..."
                With MSHFFichaFinanceiro
                       .Clear
                       .Rows = 2
                       .Cols = 5

                       .Row = 0
                       .Col = 0
                       .ColWidth(0) = 0: .CellFontBold = True: .CellForeColor = &HFFFF&
                       .Col = 1: .Text = "Pedido": .ColWidth(1) = 1000: .CellFontBold = True: .CellForeColor = &HFFFF&
                       .Col = 2: .Text = "Data": .ColWidth(2) = 1100: .CellFontBold = True: .CellForeColor = &HFFFF&
                       .Col = 3: .Text = "Valor": .ColWidth(3) = 1500: .CellFontBold = True: .CellForeColor = &HFFFF&
                       .Col = 4: .Text = "Situação": .ColWidth(4) = 4580: .ColAlignment(4) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                 End With
         S_EndOFMessage
End Sub

Private Sub actData_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub actData_GotFocus()
          actData.SelLength = Len(actData.Text)
          actData.BackColor = IniColorGoFocus
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then comCliente.SetFocus
End Sub

Private Sub actData_LostFocus()
          actData.BackColor = IniColorLostFocus
End Sub

Private Sub butBotoes_Click(Index As Integer)
        Select Case Index
                 Case 0: ToolsCalculadora.Show
                 Case 2: SCalculoTotalNaGrade
        End Select
End Sub

Private Sub ComboRepresentante_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           MSHFDetalhes.Row = 1
           MSHFDetalhes.Col = 1
           MSHFDetalhes.SetFocus
        End If
End Sub

Private Sub ComboTipoNF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If comCliente.ID = 0 Then
              comCliente.SetFocus
           ElseIf ComboRepresentante.ID = 0 Then
                  ComboRepresentante.SetFocus
           Else
              MSHFDetalhes.SetFocus
           End If
        End If
End Sub

Private Sub comCliente_LostFocus()
          'Base de Calculo
          txtDesconto.Text = IIf(IsNull(comCliente.Column(2)), 0, comCliente.Column(2))
          txtCoeficiente.Text = IIf(IsNull(comCliente.Column(3)), 1, comCliente.Column(3))
          txtCondicoesDePagamento.Text = FCondicoesDePagamento(IIf(IsNull(comCliente.Column(4)), 0, comCliente.Column(4)))
           
          SRepresentante comCliente.ID

          'Chamar os últimos pedidos
          If comCliente.ID > 0 Then
            Dim rstúltimosPedidos As New ADODB.Recordset
            Dim CountúltimosPedidos As Integer

            Set rstúltimosPedidos = CreateObject("ADODB.RecordSet")
            Set rstúltimosPedidos.ActiveConnection = CnnConexao
            rstúltimosPedidos.Open "Select Evento_Orcamento.ID_Orcamento, Evento_Orcamento.DataCadastro, Evento_Orcamento.ValorTotal " & _
                                            "From Evento_Orcamento Where (((Evento_Orcamento.ID_Cliente)=" & comCliente.ID & _
                                            ") and ((Evento_Orcamento.FlagExclusao)=False)) Order By Evento_Orcamento.DataCadastro Desc", _
                                            CnnConexao, adOpenKeyset, adCmdTable
            With rstúltimosPedidos
                   If .RecordCount <> 0 Then
                      Do While Not .EOF
                                Let CountúltimosPedidos = CountúltimosPedidos + 1
                                MSHFFichaFinanceiro.AddItem vbNullString
                                MSHFFichaFinanceiro.Row = CountúltimosPedidos
                                MSHFFichaFinanceiro.Col = 1: MSHFFichaFinanceiro.Text = F_Zero(CStr(!ID_Orcamento), 5)
                                MSHFFichaFinanceiro.Col = 2: MSHFFichaFinanceiro.Text = !DataCadastro
                                MSHFFichaFinanceiro.Col = 3: MSHFFichaFinanceiro.Text = Format(!ValorTotal, cMaskCurrency)
                                MSHFFichaFinanceiro.Col = 4: MSHFFichaFinanceiro.Text = FTitulosPagos(!ID_Orcamento)
                                .MoveNext
                      Loop
                   End If
                   .Close
                   Set rstúltimosPedidos = Nothing
            End With
          End If
          
          CommandButtonOpcoes(1).Enabled = True
          
          S_EndOFMessage
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               Case 0
                    If comCliente.ID > 0 Then
                       VendasClientes.txtAutomatico.Text = comCliente.ID
                    Else
                       VendasClientes.Show
                    End If
               Case 1
                    If ComboRepresentante.ID > 0 Then
                       VendasRepresentante.txtAutomatico.Text = comCliente.ID
                    Else
                       VendasRepresentante.Show
                    End If
               Case 2
                    If comboLocalEstoque.ID > 0 Then
                       VendasProdutoLocalEstoque.txtAutomatico.Text = comboLocalEstoque.ID
                    Else
                       VendasProdutoLocalEstoque.Show
                    End If
        End Select
End Sub

Private Sub CommandButtonOpcoes_Click(Index As Integer)
          Select Case Index
                   Case 0: SWindowsProdutos
                   Case 1: SToSave
                   Case 2
                   Case 4: SToSave
          End Select
End Sub


Private Sub comCliente_GotFocus()
        lSave = True: S_Buttom "IO", lSave, Me
        If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comCliente_KeyPress(KeyAscii As Integer)
        'on error Resume Next

        If KeyAscii = vbKeyReturn Then
           If FOrcamento("Cliente") Then
              Me.Caption = VersaoWin & ": " & comCliente.Text
              ComboRepresentante.SetFocus
           End If
        End If
End Sub

Private Sub comPlaca_GotFocus()
        If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToExclude
        End If

        If Trim(labelCodigo.Caption) = vbNullString Or labelCodigo.Caption = "00" Then
           S_ErroBox "Sem número carregado.", _
                         "Não foi carregado nenhum orçamento.  Efetue a carga do orçamento que deseja excluir", _
                         "Pedido de Exclusão"
           Exit Sub
        End If

        If MsgBox("Deseja realmente EXCLUIR o Orçamento de Número " & labelCodigo.Caption, _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                      "Pedido de Exclusão...") = vbNo Then Exit Sub

        'Excluindo detalhes
        CnnConexao.Execute ("Update Vendas_OrcamentosItens " & _
                                     "Set Vendas_OrcamentosItens.FlagExclusao=True" & _
                                     ",Vendas_OrcamentosItens.LoginExclusao='" & pUsuarioLogado & _
                                     "', Vendas_OrcamentosItens.DataExclusao=#" & Format(Date, cMaskDateSql) & _
                                     "#, Vendas_OrcamentosItens.HoraExclusao=#" & Time & _
                                     "# Where Vendas_OrcamentosItens.ID_Orcamento=" & labelCodigo.Caption)

        'Excluindo orcamento
        CnnConexao.Execute ("Update Evento_Orcamento " & _
                                     "Set Evento_Orcamento.FlagExclusao=True" & _
                                     ",Evento_Orcamento.LoginExclusao='" & pUsuarioLogado & _
                                     "', Evento_Orcamento.DataExclusao=#" & Format(Date, cMaskDateSql) & _
                                     "#, Evento_Orcamento.HoraExclusao=#" & Time & _
                                     "# Where Evento_Orcamento.ID_Orcamento=" & labelCodigo.Caption)

        'Excluindo forma de pagamento do orcamento
        CnnConexao.Execute ("Update Evento_OrcamentoFormaPagamento " & _
                                     "Set Evento_OrcamentoFormaPagamento.FlagExclusao=True" & _
                                     ",Evento_OrcamentoFormaPagamento.LoginExclusao='" & pUsuarioLogado & _
                                     "', Evento_OrcamentoFormaPagamento.DataExclusao=#" & Format(Date, cMaskDateSql) & _
                                     "#, Evento_OrcamentoFormaPagamento.HoraExclusao=#" & Time & _
                                     "# Where Evento_OrcamentoFormaPagamento.ID_Orcamento=" & labelCodigo.Caption)

'        MsgBox "A T E N Ç Ã O:" & vbNewLine & vbNewLine & _
'                   "FOI EXCLUIDO O ORÇAMENTO NRO: " & F_Zero(labelCodigo.Caption, 6) & vbNewLine & _
'                   "A FORMA DE PAGAMENTO CONSTA NO FINANCEIRO." & vbNewLine & vbNewLine & _
'                   "A EXCLUSÃO NO FINANCEIRO DEVE SER FEITA PELO MÓDULO DO FINANCEIRO " & vbNewLine & _
'                   "AFIM DE MANTER SEUS SALDOS.", vbExclamation, "Exclusão de Orçamento."

        SToNew
        MsgBox "Exclusão Concluida...", vbExclamation, "Confirmação de Exclusão."

        S_EndOFMessage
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

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToSave
        End If

        Dim IDOrcamento As Integer
        Dim xContaDetalhe As Integer
        Dim xQuantidade As Integer

        S_Message "Revalidando informações..."
                  If Not FOrcamento("Desconto") Then GoTo GoSToSave
                  If Not FOrcamento("Cliente") Then GoTo GoSToSave
                  If Not FOrcamento("LimiteCredito") Then GoTo GoSToSave
               
        With rstOrcamento
               If Trim(labelCodigo.Caption) = vbNullString Or labelCodigo.Caption = "00" Then
                  .AddNew
               Else
                   If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_Orcamento=" & labelCodigo.Caption
                   If Not rstOrcamento.EOF Then
                      If MsgBox("Orçamento já gravado.  Deseja Altera-lo ?", _
                                vbYesNo + vbInformation + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                "Pedido de Gravação/Alteração") = vbNo Then GoTo GoSToSave
                   Else
                       .AddNew
                   End If
               End If

               ' gravar o pedido
               S_Message "Gravando o cabeçalho do pedido..."
                        !ID_Empresa = EmpresaID
                        !ID_Cliente = comCliente.ID
                        !Prioridade = F_IDesire("Vendas_CadastroClientes", "Prioridade", "ID_Cliente", comCliente.ID)
                        !ID_TipoNF = ComboTipoNF.ID
                        !ID_LocalEstoque = comboLocalEstoque.ID
                        !ID_Situacao = txtStatusDoOrcamento.Tag
                        !Desconto = IIf(Trim(txtDesconto.Text) = vbNullString, 0, txtDesconto.Text)
                        !Coeficiente = CDbl(IIf(Trim(txtCoeficiente.Text) = vbNullString, 1, txtCoeficiente.Text))
                        !ValorTotal = CDbl(IIf(Trim(LabelTotal.Caption) = vbNullString, 0, LabelTotal.Caption))
                        !PesoBruto = CDbl(IIf(Trim(txtPesoOrcamento.Text) = vbNullString, "0", txtPesoOrcamento.Text))
                        !Tipo = FlagTipoCustomer
                        !CondicoesDePagamento = IIf(Trim(txtCondicoesDePagamento.Text) = vbNullString, Null, txtCondicoesDePagamento.Text)
                        !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                        !ID_Representante = ComboRepresentante.ID
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        IDOrcamento = !ID_Orcamento
        End With

        ' Excluido o pedido anterior.
        S_Message "Exclui o pedido antigo..."
                  CnnConexao.Execute ("Update Vendas_OrcamentosItens " & _
                                     "Set FlagExclusao=True, " & _
                                     "LoginExclusao='Sistema - Atualização', " & _
                                     "DataExclusao=#" & Format(Date, cMaskDateSql) & "#, " & _
                                     "HoraExclusao=#" & Time & "# " & _
                                     "Where ID_Orcamento=" & IDOrcamento)

        S_Message "Gravando o detalhe do pedido..."
                    With MSHFDetalhes
                           Let xContaDetalhe = 0
                           For xContaDetalhe = 1 To .Rows - 1
                                If Trim(.TextMatrix(xContaDetalhe, 1)) <> vbNullString Then
                                     rstOrcamentoItens.AddNew
                                     rstOrcamentoItens!ID_Orcamento = IDOrcamento
                                     If Trim(.TextMatrix(xContaDetalhe, 0)) <> vbNullString Then rstOrcamentoItens!ID_Produto = .TextMatrix(xContaDetalhe, 0)
                                     If Trim(.TextMatrix(xContaDetalhe, 3)) <> vbNullString Then rstOrcamentoItens!ValorLista = CDbl(.TextMatrix(xContaDetalhe, 3))
                                     If Trim(.TextMatrix(xContaDetalhe, 4)) <> vbNullString Then rstOrcamentoItens!ValorUnitario = CDbl(.TextMatrix(xContaDetalhe, 4))
                                     If Trim(.TextMatrix(xContaDetalhe, 5)) <> vbNullString Then rstOrcamentoItens!Quantidade = .TextMatrix(xContaDetalhe, 5)
                                     If Trim(.TextMatrix(xContaDetalhe, 6)) <> vbNullString Then rstOrcamentoItens!ValorTotal = CDbl(.TextMatrix(xContaDetalhe, 6))
                                     If Trim(.TextMatrix(xContaDetalhe, 8)) <> vbNullString Then rstOrcamentoItens!Icms = CDbl(.TextMatrix(xContaDetalhe, 8))
                                     rstOrcamentoItens.Update
                                End If
                           Next
                    End With

                    labelCodigo.Tag = IDOrcamento
        S_Message "Gravação concluida..."

GoSToSave:
        SPosicionamento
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

Private Sub SMarcarLinhaAtiva(argRow As Integer, Grade As MSHFlexGrid)
        Dim ForCols As Integer

        Grade.Row = argRow
        For ForCols = 0 To Grade.Cols - 1
            Grade.Col = ForCols
            Grade.CellBackColor = RGB(199, 202, 208)
        Next
        Grade.Col = 1
        Grade.SetFocus
End Sub

Private Function F_BuscaNasGrades(Codigo As String)
        Dim LinhaAtualGrade As Integer
        Dim LinhaAtual As Integer
        Dim ColunaAtual As Integer

        With MSHFDetalhes
               Let LinhaAtual = .Row
               Let ColunaAtual = .Col

               If LinhaAtual > 1 Then
                  Let LinhaAtualGrade = 1
                  .Col = 1
                  Let pContadorLoop = 0
                  For pContadorLoop = LinhaAtualGrade To .Rows - LinhaAtual
                       .Row = pContadorLoop
                       If .Text = Codigo Then F_BuscaNasGrades = .Row: Exit Function
                  Next
                  F_BuscaNasGrades = 0
               End If

               Let .Row = LinhaAtual
               Let .Col = ColunaAtual
        End With
End Function

Private Sub SToNew()
        Dim Controles As Control

        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                             If TypeOf Controles Is ActiveDate Then Controles.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                        Next

        S_Message "Limpa as grades de Visualização"
                  STituloProduto
                  STituloFichaFinanceira

        S_Message "Limpa os valores dos totais"
                  labelCodigo.Caption = "00"
                  LabelTotal.Caption = "0,00"

        S_Message "Coloca foco no cliente"
                  Me.Caption = VersaoWin
                  comCliente.SetFocus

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

Private Sub SCalculoTotalNaGrade()
          Dim zValor As Currency
          Dim zQuantidade As Currency

          LabelTotal.Caption = "0,00"
          txtPesoOrcamento.Text = "0,00"
          txtIcms.Text = "0,00"

          Let pContadorLoop = 0
          With MSHFDetalhes
                 For pContadorLoop = 1 To .Rows - 1
                      If Trim(.TextMatrix(pContadorLoop, 1)) = vbNullString Then Exit For
                      zValor = CDbl(.TextMatrix(pContadorLoop, 4))
                      zQuantidade = CDbl(IIf(.TextMatrix(pContadorLoop, 5) = vbNullString, "0", .TextMatrix(pContadorLoop, 5)))
                      .TextMatrix(pContadorLoop, 6) = Format(zValor * zQuantidade, cMaskCurrency)

                      LabelTotal.Caption = Format(CDbl(LabelTotal.Caption) + CDbl(.TextMatrix(pContadorLoop, 6)), cMaskCurrency)
                      If .TextMatrix(pContadorLoop, 7) <> vbNullString Then txtPesoOrcamento.Text = Format(CDbl(txtPesoOrcamento.Text) + (CDbl(.TextMatrix(pContadorLoop, 7)) * zQuantidade), cMaskCurrency)
                      'If .TextMatrix(pContadorLoop, 8) <> 0 Then txtIcms.Text = Format(CDbl(txtIcms.Text) + ((zValor * zQuantidade) * CDbl(.TextMatrix(pContadorLoop, 8)) / 100), cMaskCurrency)
                 Next
           End With
           
           If F_LockClient(comCliente.ID, 5, LabelTotal.Caption) Then
              S_ErroBox "Cliente: " & comCliente.Text & ", esta com limite de crédito.", _
                        "Verifique o limite no cadastro do cliente.", _
                        "Validação de Limite de Crédito."
           End If
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        With ToolsSensitiveSearch
            Select Case Index
                   Case 0
                        .PassVarWhoParameters = "Vendas_CadastroClientes|ID_Cliente/Fantasia/Nome|ID_Cliente/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comCliente"
                   Case 1
                        .PassVarWhoParameters = "Vendas_CadastroRepresentante|ID_Representante/Apelido/Nome|ID_Representante/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboRepresentante"
                   Case 2
                        .PassVarWhoParameters = "SystemTabelaCbo_TipoNF|ID_TipoNF/Codigo/Descricao|ID_TipoNF/Código/Descrição|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboTipoNF"
                   Case 3
                        .PassVarWhoParameters = "Vendas_ProdutosLocalEstoque|ID_LocalEstoque/Fantasia/Nome|ID_LocalEstoque/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboLocalEstoque"
            End Select
            .Show
        End With

        S_EndOFMessage
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF2: SToCadaster
               Case vbKeyF3: SToKeyPress
               Case vbKeyF4: SToReport
               Case vbKeyF5
                       If Shift = 1 Then
                          If StatusBarShotCut.Panels(1).Enabled Then SToSearchNumber
                       Else
                          If StatusBarShotCut.Panels(1).Enabled Then SToSearch
                       End If
               Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
               Case vbKeyF7
                       If StatusBarShotCut.Panels(6).Enabled Then SToSave
                       If StatusBarShotCut.Panels(3).Enabled Then SToSave
               Case vbKeyF8
                       'If IniToShowGridMain Then ListViewOrcamento.Visible = False
                       If StatusBarShotCut.Panels(4).Enabled Then SToNew
               Case vbKeyF9
                       If StatusBarShotCut.Panels(6).Enabled Then SToSave
                       If StatusBarShotCut.Panels(3).Enabled Then SToSave
               Case vbKeyF10: If ToolBarMenu.Buttons(13).Enabled Then SCalculoTotalNaGrade
               Case vbKeyF11: If ToolBarMenu.Buttons(14).Enabled Then ToolsCalculadora.Show
               Case vbKeyF12: txtDesconto.SetFocus
               'Case vbKeyF12: If ToolBarMenu.Buttons(15).Enabled Then SToEmail
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoForm_Load
        End If

        S_Message "Iniciando Janela de Orçamento (Item)"
                  Let VersaoWin = "V1.0.0.1 - Orçamento"
                  S_CenterFormsSon GestaoEmpresarial, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  Show

        S_Message "Configurar os botões"
                  With ToolBarMenu
                       .Buttons(1).Caption = "Primeiro": .Buttons(1).ToolTipText = "Navegar para o Primeiro Orçamento. [Shift + PageUp] "
                       .Buttons(2).Caption = "Anterior": .Buttons(2).ToolTipText = "Navegar para o Orçamento Anterior. [Shift + Home] "
                       .Buttons(3).Caption = "Próximo": .Buttons(3).ToolTipText = "Navegar para o Próximo Orçamento. [Shift + End] "
                       .Buttons(4).Caption = "Último": .Buttons(4).ToolTipText = "Navegar para o Último Orçamento. [Shift + PageDown] "

                       .Buttons(6).Caption = "Relatório": .Buttons(6).ToolTipText = "Relatório. [F4]"
                       .Buttons(8).Caption = "Pesquisa": .Buttons(8).ToolTipText = "Pesquisa Orçamentos. [F5]"
                       .Buttons(10).Caption = "Excluir": .Buttons(10).ToolTipText = "Excluir o Orçamento. [F6]"
                       .Buttons(11).Caption = "Gravar": .Buttons(11).ToolTipText = "Grava/Altera o Orçamento atual. [F7]"
                       .Buttons(13).Caption = "Novo": .Buttons(13).ToolTipText = "Limpa os campos para um novo Orçamento. [F8]"
                       .Buttons(15).Caption = "Sair": .Buttons(15).ToolTipText = "Sair do Orçamento. [Esc]"

                       .Buttons(17).Caption = "Cálculo": .Buttons(17).ToolTipText = "Recalcula o orçamento. [F10]"
                       .Buttons(18).Caption = "Calc.": .Buttons(18).ToolTipText = "Calculadora para cálculos rápidos. [F12]"
                       .Buttons(20).Caption = "e-Mail": .Buttons(20).ToolTipText = "Enviar o orçamento via e-mail. [F11]"
                  End With

                  With StatusBarShotCut
                       .Panels(1).Text = "F5_Pesquisar": .Panels(1).ToolTipText = "Pesquisa Orçamentos."
                       .Panels(2).Text = "F6_Excluir": .Panels(2).ToolTipText = "Excluir Orçamentos."
                       .Panels(3).Text = "F7_Gravar": .Panels(3).ToolTipText = "Gravar/Alterar o Orçamento atual."
                       .Panels(4).Text = "F8_Novo": .Panels(4).ToolTipText = "Limpa os campos para um novo Orçamento."
                       .Panels(5).Text = "Esc_Sair": .Panels(5).ToolTipText = "Sair do Orçamento."
                       .Panels(6).ToolTipText = "Orçamento atual. / Quantidade de Orçamento."
                  End With

        S_Message "Verificando se existe arquivo..."
                        If Not F_ResearchTables("Vendas_CadastroClientes") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Vendas_Orcamentos") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Vendas_OrcamentosItens") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Vendas_CadastroProdutos") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Faturamento_TabelaCondicoesDePagamento") Then GoTo GoForm_Load
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, F_ResearchTables("Evento_Orcamento")

        S_Message "Estabelecendo conexão com o servidor de dados..."
                        Let SqlViewClientes = "Select Vendas_CadastroClientes.ID_Cliente, Vendas_CadastroClientes.Fantasia, Vendas_CadastroClientes.Desconto, Vendas_CadastroClientes.Coeficiente, Vendas_CadastroClientes.ID_CondicoesPagamento " & _
                                              "From Vendas_CadastroClientes " & _
                                              "Where ((Vendas_CadastroClientes.FlagExclusao)=False) " & _
                                              "Order By Vendas_CadastroClientes.Fantasia"
                        Let SqlViewOrcamento = "Select * From Vendas_Orcamentos Where ((Vendas_Orcamentos.FlagExclusao)=False)"
                        Let SqlViewOrcamentoItens = "Select * From Vendas_OrcamentosItens Where ((Vendas_OrcamentosItens.FlagExclusao)=False)"
                        Let SqlViewProdutos = "Select * From Vendas_CadastroProdutos Where ((Vendas_CadastroProdutos.FlagExclusao)=False) Order By Vendas_CadastroProdutos.DescricaoResumida"
                        Let SqlViewTabelaCondicoesPagamento = "Select * From Faturamento_TabelaCondicoesDePagamento Where ((Faturamento_TabelaCondicoesDePagamento.FlagExclusao)=False)"

        S_Message "Abrindo tabela de clientes..."
                       Set rstClientes = CreateObject("ADODB.RecordSet")
                       Set rstClientes.ActiveConnection = CnnConexao
                       rstClientes.Open SqlViewClientes, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela de Orçamento..."
                       Set rstOrcamento = CreateObject("ADODB.RecordSet")
                       Set rstOrcamento.ActiveConnection = CnnConexao
                       rstOrcamento.Open SqlViewOrcamento, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela de Itens de Orçamentos..."
                       Set rstOrcamentoItens = CreateObject("ADODB.RecordSet")
                       Set rstOrcamentoItens.ActiveConnection = CnnConexao
                       rstOrcamentoItens.Open SqlViewOrcamentoItens, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela de Produtos..."
                       Set rstProdutos = CreateObject("ADODB.RecordSet")
                       Set rstProdutos.ActiveConnection = CnnConexao
                       rstProdutos.Open SqlViewProdutos, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela de Condições de Pagamento..."
                       Set rstTabelaCondicoesPagamento = CreateObject("ADODB.RecordSet")
                       Set rstTabelaCondicoesPagamento.ActiveConnection = CnnConexao
                       rstTabelaCondicoesPagamento.Open SqlViewTabelaCondicoesPagamento, CnnConexao, adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                    If IniRegisterSuportShortcutKey Then
                       If Not StatusBarShotCut.Visible Then Me.Height = Me.Height + StatusBarShotCut.Height
                    Else
                        Me.Height = Me.Height - StatusBarShotCut.Height
                    End If
                    StatusBarShotCut.Visible = IniToShowShortcutKeyboardKeys
                    S_ShotCutKey IniToShowShortcutKeyboardKeys, rstOrcamento.AbsolutePosition, rstOrcamento.RecordCount, Me
                    CommandButtonOpcoes(0).Enabled = IniToShowButtonEmail
                    Let lSave = False: S_Buttom "IO", lSave, Me
                    actData.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)

        S_Message "Carregando combo..."
                  SCombo

        S_Message "Montar grade de operação..."
                  STituloProduto
                  STituloFichaFinanceira

        S_Message "Posicionamento de registro..."
                  SPosicionamento

        S_EndOFMessage
        Exit Sub

GoForm_Load:
        S_EndOFMessage
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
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

          rstOrcamento.Close
          rstOrcamentoItens.Close
          rstProdutos.Close
          rstTabelaCondicoesPagamento.Close

          Set rstOrcamento = Nothing
          Set rstOrcamentoItens = Nothing
          Set rstProdutos = Nothing
          Set rstTabelaCondicoesPagamento = Nothing
End Sub

Private Sub labelCodigo_Change()
        lSave = True: S_Buttom "IO", lSave, Me

        S_Message "Configura os botões de acesso"
                    With ToolBarMenu
                         .Buttons(17).Enabled = CDbl(labelCodigo.Caption) > 0
                         .Buttons(18).Enabled = CDbl(labelCodigo.Caption) > 0
                         .Buttons(20).Enabled = CDbl(labelCodigo.Caption) > 0
                    End With
        S_EndOFMessage
End Sub

Private Sub LabelOrcamento_Click(Index As Integer)
MsgBox "aqui"
End Sub

Private Sub LabelTotal_Change()
          CommandButtonOpcoes(1).Enabled = CDbl(LabelTotal.Caption) > 0
          StatusBarShotCut.Panels(6).Enabled = CDbl(LabelTotal.Caption) > 0
End Sub

Private Sub MSHFDetalhes_Click()
        SMarcarCelularAtiva MSHFDetalhes.Col, MSHFDetalhes.Row, MSHFDetalhes
End Sub

Private Sub MSHFDetalhes_DblClick()
          SExcluidoItemDoOrcamento
End Sub

Private Sub MSHFDetalhes_KeyPress(KeyAscii As Integer)
            '''on error GoTo errMshfDetalhesKeyPress

            Dim xDesconto As Currency

            With MSHFDetalhes
                   Select Case KeyAscii
                            Case vbKeyUp
                                   SMarcarLinhaAtiva MSHFDetalhes.Row, MSHFDetalhes
                            Case vbKeyReturn
                                    Select Case .Col
                                              Case 1 'Código
                                                      If Trim(.Text) = vbNullString Then
                                                         txtObservacao.SetFocus
                                                      Else
                                                          .Text = F_Zero(.Text, 4)
                                                          If Left$(UCase(.Text), 3) <> "ZAP" Then .Text = "ZAP-" & .Text
'                                                          If F_BuscaNasGrades(.Text) > 0 Then
'                                                             S_ErroBox "Produto já Escolhido", _
'                                                                           "O Sistema localizou o produto já adicionado neste pedido.  Se deseja ter mais deste produto modifique a quantidade do mesmo...", _
'                                                                           "Produto Duplicado..."
'                                                             .TextMatrix(.Row, 1) = vbNullString: .SetFocus
'                                                          Else
                                                              If rstProdutos.RecordCount > 0 Then rstProdutos.MoveFirst
                                                              rstProdutos.Find "Codigo='" & .Text & "'"
                                                              If Not rstProdutos.EOF Then
                                                                 If IniProductControl Then
                                                                    If rstProdutos!EstoqueDisponivel <= 0 Then
                                                                       If rstProdutos!EstoqueDisponivel < (rstProdutos!EstoqueMaximo * -1) Then
                                                                           S_ErroBox "Limite de venda futura...", _
                                                                                         "Voce atingiu o limite negativo expresso pelo campo Maximo para venda futura.  Solicite uma compra urgentemente.", _
                                                                                         "Estoque Negativo..."
                                                                          .TextMatrix(.Row, 1) = vbNullString: .SetFocus
                                                                       End If
                                                                    Else
                                                                        If MsgBox("O produto selecionado não tem disponibilidade no momento.  Deseja efetuar venda futura ?", vbInformation + vbYesNo + vbDefaultButton2, "Estoque...") = vbNo Then
                                                                           .TextMatrix(.Row, 1) = vbNullString: .SetFocus
                                                                        End If
                                                                    End If
                                                                 End If
                                                                 .TextMatrix(.Row, 0) = rstProdutos!ID_Produto
                                                                 If Not IsNull(rstProdutos!DescricaoResumida) Then .TextMatrix(.Row, 2) = rstProdutos!DescricaoResumida
                                                                 If Not IsNull(rstProdutos!ValorVenda) Then .TextMatrix(.Row, 3) = Format(rstProdutos!ValorVenda, cMaskCurrency)
                                                                 .TextMatrix(.Row, 4) = Round((rstProdutos!ValorVenda * CDbl(IIf(txtCoeficiente.Text = vbNullString, "0", txtCoeficiente.Text))) / 100, 2)
                                                                 .TextMatrix(.Row, 7) = Format(IIf(IsNull(rstProdutos!Peso), 0, rstProdutos!Peso), cMaskCurrency)
                                                                 .TextMatrix(.Row, 8) = Format(IIf(IsNull(rstProdutos!Icms), 0, rstProdutos!Icms), cMaskCurrency)
                                                                 .Col = 5: .SetFocus
                                                                 S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
                                                              Else
                                                                   S_ErroBox "Produto não foi localizado...", _
                                                                                 "O código do produto informado não foi localizado no cadastro de produto.  verifique se realmente existe pelo cadastro de produtos.", _
                                                                                 "Não foi localizada a peça."
                                                                   .Col = 1: .Text = vbNullString: .SetFocus
                                                              End If
'                                                          End If
                                                      End If
                                              Case 2 'Descrição
                                                     .Col = 3
                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
                                              Case 3 'Lista /Unitário
                                                     .Col = 4
                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
                                              Case 4 'Unitario / Quantidade
                                                     .Col = 5
                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
                                              Case 5 'Qtde / Descontos
                                                     If Trim(.Text) = vbNullString Then .Text = 1
                                                     xValor = CDbl(.TextMatrix(.Row, 4))
                                                     xQuantidade = CDbl(.TextMatrix(.Row, 5))
                                                     .TextMatrix(.Row, 6) = Format(xValor * xQuantidade, cMaskCurrency)

                                                     If .TextMatrix(.Rows - 1, 1) <> vbNullString Then .AddItem vbNullString
                                                     .Col = 1
                                                     .Row = .Rows - 1
                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes

                                                     SCalculoTotalNaGrade
                                                     SLastLine MSHFDetalhes
                                                     .SetFocus
                                              Case 6
                                                    If .Row <= .Rows - 1 Then
                                                       .Row = .Rows - 1
                                                       .Col = 1
                                                       If .Text <> vbNullString Then .AddItem vbNullString
                                                    End If

                                                    S_FlexColor &HE0E0E0, &H80000005, MSHFDetalhes

                                                    .SetFocus
                                                    .Row = .Rows - 1
                                                    .Col = 1
                                                    S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
                                                    .SetFocus

                                                    SCalculoTotalNaGrade
                                                    SLastLine MSHFDetalhes
                                    End Select
                            Case vbKeyBack
                                    If .Col = 1 Or .Col = 4 Or .Col = 5 Then
                                       If Trim(.Text) <> vbNullString Then
                                          S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
                                          .Text = Left(.Text, Len(.Text) - 1)
                                       End If
                                    End If
                            Case 44
                                   If .Col = 1 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
                            Case Else
                                   If .Col = 1 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
                   End Select
            End With

            Exit Sub

GoMSHFDetalhes:
               MSHFDetalhes.Col = 0: MSHFDetalhes.Row = 1
               SMarcarCelularAtiva MSHFDetalhes.Col, MSHFDetalhes.Row, MSHFDetalhes
               MSHFDetalhes.SetFocus

               S_EndOFMessage
               Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub

Private Sub MSHFDetalhes_KeyUp(KeyCode As Integer, Shift As Integer)
          KeyCode = Asc(UCase(Chr(KeyCode)))

          Select Case KeyCode
                   Case vbKeyDelete
                        SExcluidoItemDoOrcamento
                        MSHFDetalhes.SetFocus
          End Select
End Sub

Private Sub MSHFFichaFinanceiro_DblClick()
          With MSHFFichaFinanceiro
                 rstOrcamento.Find "ID_Orcamento=" & .TextMatrix(.Row, 1)
                 If Not rstOrcamento.EOF Then SToLoad
          End With
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyEmail": EventoOrcamentoEmail.Show
               Case "keyCalculador": ToolsCalculadora.Show
               Case "keyCalculate": SCalculoTotalNaGrade
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch
               Case "keyReport": SToReport
               Case "keyLast": SToLastRegister
               Case "keyNext": SToNextRegister
               Case "keyPrevious": SToPreviousRegister
               Case "keyFirst": SToFirstRegister
        End Select
End Sub

Private Sub ToolBarMenu_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
        Select Case ButtonMenu.Key
               Case "keySearchCode": SToSearchNumber
        End Select
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Cliente..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                    With rstOrcamento
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_Orcamento=" & txtAutomatico.Text
                           If Not .EOF Then SToLoad
                    End With
                End If

        S_EndOFMessage
End Sub

Private Sub txtDesconto_GotFocus()
         With txtDesconto
                .SelLength = .MaxLength
                .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtDesconto_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If FOrcamento("Desconto") Then
                MSHFDetalhes.Col = 1
                MSHFDetalhes.SetFocus
             End If
          End If
End Sub

Private Sub txtDesconto_LostFocus()
          txtDesconto.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
          With txtObservacao
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If comCliente.ID <> 0 Then CommandButtonOpcoes(1).SetFocus
          End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

