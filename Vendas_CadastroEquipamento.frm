VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Begin VB.Form CadastroEquipamento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Equipamentos"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10470
   Icon            =   "Vendas_CadastroEquipamento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6495
   ScaleWidth      =   10470
   Begin VB.Frame FrameEquipamento 
      Caption         =   "Equipamentos : "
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
      Height          =   5235
      Index           =   0
      Left            =   0
      TabIndex        =   8
      Top             =   840
      Width           =   10455
      Begin VB.TextBox txtPorcentagemMes 
         Alignment       =   1  'Right Justify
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
         Height          =   315
         Left            =   2295
         MaxLength       =   12
         TabIndex        =   37
         Top             =   2160
         Width           =   2355
      End
      Begin VB.TextBox txtValorVenda 
         Alignment       =   1  'Right Justify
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
         Height          =   315
         Left            =   2295
         MaxLength       =   12
         TabIndex        =   35
         Top             =   1440
         Width           =   2355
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
         Left            =   120
         MaxLength       =   20
         TabIndex        =   31
         Top             =   4200
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Index           =   0
         Left            =   9840
         Picture         =   "Vendas_CadastroEquipamento.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   720
         Width           =   375
      End
      Begin VB.Frame FrameEquipamento 
         Caption         =   "Tabela Progressiva de Descontos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3015
         Index           =   1
         Left            =   5520
         TabIndex        =   26
         Top             =   1080
         Width           =   4815
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPreco 
            Height          =   2535
            Left            =   120
            TabIndex        =   27
            Top             =   240
            Width           =   4455
            _ExtentX        =   7858
            _ExtentY        =   4471
            _Version        =   393216
            BackColor       =   12632256
            FixedCols       =   0
            BackColorFixed  =   8421504
            ForeColorFixed  =   65535
            ForeColorSel    =   12632256
            FocusRect       =   2
            BorderStyle     =   0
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
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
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
         Height          =   315
         Left            =   2280
         MaxLength       =   5
         TabIndex        =   0
         Top             =   360
         Width           =   2355
      End
      Begin VB.TextBox txtPeso 
         Alignment       =   1  'Right Justify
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
         Height          =   315
         Left            =   2280
         MaxLength       =   12
         TabIndex        =   4
         Top             =   2505
         Width           =   2355
      End
      Begin VB.TextBox txtValorReposicao 
         Alignment       =   1  'Right Justify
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
         Height          =   315
         Left            =   2280
         MaxLength       =   12
         TabIndex        =   3
         Top             =   1815
         Width           =   2355
      End
      Begin VB.Frame FrameEquipamento 
         Caption         =   "Posição de Estoques"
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
         Height          =   1095
         Index           =   2
         Left            =   2100
         TabIndex        =   10
         Top             =   4020
         Width           =   8295
         Begin VB.TextBox txtDisponivel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   1485
            Locked          =   -1  'True
            TabIndex        =   33
            Text            =   "0,00"
            Top             =   660
            Width           =   1275
         End
         Begin VB.TextBox txtManutencao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   5565
            Locked          =   -1  'True
            TabIndex        =   28
            Text            =   "0,00"
            Top             =   660
            Width           =   1275
         End
         Begin VB.TextBox txtEmObra 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   4220
            Locked          =   -1  'True
            TabIndex        =   14
            Text            =   "0,00"
            Top             =   660
            Width           =   1275
         End
         Begin VB.TextBox txtEmpresa 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   105
            Locked          =   -1  'True
            TabIndex        =   13
            Text            =   "0,00"
            Top             =   660
            Width           =   1275
         End
         Begin VB.TextBox txtEmpenhado 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   2860
            Locked          =   -1  'True
            TabIndex        =   12
            Text            =   "0,00"
            Top             =   660
            Width           =   1275
         End
         Begin VB.TextBox txtEstoque 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   6945
            Locked          =   -1  'True
            TabIndex        =   11
            Text            =   "0,00"
            Top             =   660
            Width           =   1275
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Disponível"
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
            Left            =   1440
            TabIndex        =   34
            Top             =   360
            Width           =   960
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Manutenção"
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
            Left            =   5520
            TabIndex        =   29
            Top             =   360
            Width           =   1110
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Empresa"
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
            Left            =   120
            TabIndex        =   18
            ToolTipText     =   "Total de disponivel para locação"
            Top             =   360
            Width           =   825
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Em Obras"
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
            Left            =   4220
            TabIndex        =   17
            Top             =   360
            Width           =   900
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Estoque"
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
            Left            =   6960
            TabIndex        =   16
            ToolTipText     =   "Estoque reservado..."
            Top             =   360
            Width           =   750
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Empenhado"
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
            Left            =   2860
            TabIndex        =   15
            Top             =   360
            Width           =   1110
         End
      End
      Begin VB.TextBox txtIDEquipamento 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         DataField       =   "codigo"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "99-999-99"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
         DataSource      =   "Equipa"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   9
         Top             =   4560
         Visible         =   0   'False
         Width           =   1515
      End
      Begin VB.TextBox txtDescricao 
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
         Height          =   315
         Left            =   2280
         MaxLength       =   50
         TabIndex        =   1
         Top             =   720
         Width           =   7605
      End
      Begin SimpleCombo.Combo comSituacaoTributaria 
         Height          =   315
         Left            =   2280
         TabIndex        =   6
         Top             =   3240
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         AutoDropDown    =   0   'False
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin SimpleCombo.Combo comClassificacaoFiscal 
         Height          =   315
         Left            =   2280
         TabIndex        =   5
         Top             =   2880
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         AutoDropDown    =   0   'False
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin SimpleCombo.Combo comUnidade 
         Height          =   315
         Left            =   2280
         TabIndex        =   2
         Top             =   1080
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         AutoDropDown    =   0   'False
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Porcentagem do a.m.:"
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
         Left            =   240
         TabIndex        =   38
         ToolTipText     =   "Porcentagem ao mês."
         Top             =   2160
         Width           =   1965
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Venda:"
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
         Left            =   1035
         TabIndex        =   36
         Top             =   1440
         Width           =   1170
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Vendas_CadastroEquipamento.frx":03F4
         Top             =   360
         Width           =   480
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo:"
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
         Left            =   1380
         TabIndex        =   25
         Top             =   360
         Width           =   825
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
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
         Left            =   1230
         TabIndex        =   24
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Reposição: "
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
         Left            =   585
         TabIndex        =   23
         Top             =   1815
         Width           =   1620
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Peso : "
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
         Left            =   1590
         TabIndex        =   22
         Top             =   2505
         Width           =   615
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Situação Tributária: "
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
         Left            =   420
         TabIndex        =   21
         Top             =   3225
         Width           =   1785
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Classificação Fiscal : "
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
         Left            =   270
         TabIndex        =   20
         Top             =   2895
         Width           =   1935
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Unidade :"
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
         Left            =   1335
         TabIndex        =   19
         Top             =   1080
         Width           =   870
      End
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   6120
      Width           =   10470
      _ExtentX        =   18468
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_CadastroEquipamento.frx":06FE
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Equipamentos"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_CadastroEquipamento.frx":0FDA
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Equipamento."
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_CadastroEquipamento.frx":3116
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Equipamento."
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Vendas_CadastroEquipamento.frx":3572
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para um novo Equipamento."
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Vendas_CadastroEquipamento.frx":981A
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair do Cadastro de Equipamentos."
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Vendas_CadastroEquipamento.frx":9C6E
            Object.ToolTipText     =   "Equipamento atual / Quantidade de Equipamentos."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageListClientes 
      Left            =   0
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":9F8A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":A3DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":A6FA
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":AA16
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":AE6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":10A8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":118E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":13A1E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":13E72
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":1A11A
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_CadastroEquipamento.frx":1A56E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   810
      Left            =   0
      TabIndex        =   32
      Top             =   0
      Width           =   10470
      _ExtentX        =   18468
      _ExtentY        =   1429
      ButtonWidth     =   1402
      ButtonHeight    =   1376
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
            Object.ToolTipText     =   "Navega para o primeiro Equipamento."
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para o Equipamento anterior."
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Equipamento"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Equipamento."
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos Equipamentos."
            ImageIndex      =   5
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Equipamentos."
            ImageIndex      =   6
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um Equipamento."
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Equipamento."
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Equipamento."
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Borracha"
            Key             =   "keyRubber"
            Object.ToolTipText     =   "Limpar a janela atual."
            ImageIndex      =   10
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair do Cadastro de Equipamentos"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "CadastroEquipamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstEquipamento As New ADODB.Recordset
Dim rstEquipamentoPreco As New ADODB.Recordset
Dim rstUnidade As New ADODB.Recordset
Dim rstClassificacaoFiscal As New ADODB.Recordset
Dim rstSituacaoTributaria As New ADODB.Recordset

Dim sqlViewEquipamento As String
Dim sqlViewEquipamentoPreco As String
Dim sqlViewUnidade As String
Dim sqlViewClassificacaoFiscal As String
Dim sqlViewSituacaoTributaria As String

Dim lSave As Boolean

Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "txtdescricao": butTable(0).Value = True
          End Select
End Sub

Private Sub SPosicionamento()
          With rstEquipamento
                 If IniPositioningFirstRegister Then
                    If .RecordCount > 0 Then .MoveFirst: SToLoad
                 ElseIf IniPositioningLastRegister Then
                        If .RecordCount > 0 Then .MoveLast: SToLoad
                 Else
                    SToNew False
                End If
         End With
End Sub

Private Sub SOpenTable(argView As String, argFlag As Boolean)
          If argFlag Then rstEquipamento.Close
          Set rstEquipamento = CreateObject("ADODB.RecordSet")
          Set rstEquipamento.ActiveConnection = CnnConexao
          rstEquipamento.Open argView, CnnConexao, adOpenKeyset, adCmdTable
End Sub

Private Sub SMarcarCelulaAtiva(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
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

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SLastRegister()
        S_MoveRegister rstEquipamento, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SNextRegister()
        S_MoveRegister rstEquipamento, MOVE_NEXT, Me
        SToLoad
End Sub

Private Sub SPreviousRegister()
        S_MoveRegister rstEquipamento, MOVE_PREVIOUS, Me
        SToLoad
End Sub

Private Sub SFirstRegister()
        S_MoveRegister rstEquipamento, MOVE_FIRST, Me
        SToLoad
End Sub

Private Sub SToReport()
          ReDim pToReportOption(0 To 1, 0 To 1)
          pToReportOption(0, 0) = "Equipamentos": pToReportOption(0, 1) = 1
          S_Reports "Lis_Equipamentos", "Cadastro_Equipamentos", cOpcaoInDireta, IIf(Trim(txtIDEquipamento.Text) = vbNullString, 0, txtIDEquipamento.Text)
End Sub

Private Sub SBusca()
        Dim Busca As String

        S_Message "Ativando auto busca pelo código do Equipamento..."
                    Busca = InputBox("Informe o Código Interno do Equipamento para efetuar a busca...", "Busca Pelo Código Interno...")
                    If Trim(Busca) <> vbNullString Then
                       If rstEquipamento.RecordCount > 0 Then rstEquipamento.MoveFirst
                       rstEquipamento.Find "ID_Equipamento=" & Busca
                       If Not rstEquipamento.EOF Then
                          SToLoad
                       Else
                          S_ErroBox "Nenhum Equipamento foi encontrado.", _
                                        "Nenhum Equipamento foi encontrado com o perfil de busca informado.  Refaça o perfil..", _
                                        "Busca sem sucesso..."
                       End If
                    End If
                    
        S_EndOFMessage
End Sub

Private Sub SToSearch()
          pToSearchGenerality(1) = "Cadastro_Equipamentos"
          pToSearchGenerality(2) = Me.Name
          pToSearchGenerality(3) = "Yes"
        
          ToolsSearch.Show
          
          S_EndOFMessage
End Sub

Private Sub STituloGrade()
          With MSHFlexGridPreco
                 .Clear
                 .Rows = 2
                 .Cols = 3
                 
                 .Row = 0
                 .Col = 0: .Text = "Dias": .ColWidth(0) = 1000: .CellFontBold = True
                 .Col = 1: .Text = "Valor (%)": .ColWidth(1) = 1300: .CellFontBold = True
                 .Col = 2: .Text = "Calculado": .ColWidth(2) = 1300: .CellFontBold = True
                 .Row = 1
        End With
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        If Trim(txtIDEquipamento.Text) = vbNullString Then
           S_ErroBox "Nenhum Equipamento carregado no momento.", _
                         "Carregue o Equipamento que deseja excluir.", _
                         "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir este Equipamento ?", _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                        If F_ExcludeRegister("Cadastro_Equipamentos", txtIDEquipamento.Text, "Equipamento") Then
                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                        Else
                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                        End If
                        SOpenTable sqlViewEquipamento, True
                        SToNew True

GoSToExcluse:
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

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        Dim CountDetalhe As Integer
        
        S_Message "Consistindo dos dados para gravação..."
                    If Not FEquipamento("Porcentagem") Then GoTo GoSToSave
                    If Not FEquipamento("ValorVenda") Then GoTo GoSToSave
                    If Not FEquipamento("Codigo") Then GoTo GoSToSave
                    If Not FEquipamento("Descricao") Then GoTo GoSToSave
                    If Not FEquipamento("ValorReposicao") Then GoTo GoSToSave
                    If Not FEquipamento("Peso") Then GoTo GoSToSave

        S_Message "Gravando..."
                    With rstEquipamento
                           If Trim(txtIDEquipamento.Text) = vbNullString Then
                              .AddNew
                           Else
                               .Find "ID_Equipamento=" & txtIDEquipamento.Text, , adSearchBackward
                               If Not .EOF Then
                                  If MsgBox("Equipamento já existe, Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Else
                                  .AddNew
                               End If
                           End If
                           
                           'Grava Equipamento
                           !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                           !nome = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                           !ID_Unidade = comUnidade.ID
                           !ValorVenda = CDbl(IIf(Trim(txtValorVenda.Text) = vbNullString, 0, txtValorVenda.Text))
                           !ValorReposicao = CDbl(IIf(Trim(txtValorReposicao.Text) = vbNullString, 0, txtValorReposicao.Text))
                           !PorcentagemMes = CDbl(IIf(Trim(txtPorcentagemMes.Text) = vbNullString, 0, txtPorcentagemMes.Text))
                           !Peso = IIf(Trim(txtPeso.Text) = vbNullString, Null, CDbl(txtPeso.Text))
                           !ID_SituacaoTributaria = comSituacaoTributaria.ID
                           !ID_ClassificacaoFiscal = comClassificacaoFiscal.ID
                           If Trim(txtIDEquipamento.Text) = vbNullString Then
                              !EstoqueEmpresa = 0
                              !EstoqueObra = 0
                              !EstoqueAtual = 0
                              !EstoqueEmpenhado = 0
                           End If
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           
                           'pega o id para gravar precos
                           .Find "Codigo='" & txtCodigo.Text & "'", , adSearchBackward
                           If Not .EOF Then txtIDEquipamento.Text = !ID_Equipamento
                           
                           'Elimina dados anteriores
                           CnnConexao.Execute ("Update Cadastro_EquipamentosPrecos " & _
                                                          "Set Cadastro_EquipamentosPrecos.FlagExclusao=True " & _
                                                          "Where Cadastro_EquipamentosPrecos.ID_Equipamento=" & txtIDEquipamento.Text)
                                                            
                            'grava precos
                            S_Message "Gravando o detalhe do Equipamento..."
                                            Let CountDetalhe = 0
                                            With MSHFlexGridPreco
                                                   For CountDetalhe = 1 To .Rows - 1
                                                        If Trim(.TextMatrix(CountDetalhe, 0)) <> vbNullString Then
                                                           rstEquipamentoPreco.AddNew
                                                           rstEquipamentoPreco!ID_Equipamento = txtIDEquipamento.Text
                                                           rstEquipamentoPreco!Dias = IIf(Trim(.TextMatrix(CountDetalhe, 0)) = vbNullString, 0, .TextMatrix(CountDetalhe, 0))
                                                           rstEquipamentoPreco!Porcentagem = CDbl(IIf(Trim(.TextMatrix(CountDetalhe, 1)) = vbNullString, "0", .TextMatrix(CountDetalhe, 1)))
                                                           rstEquipamentoPreco!ValorCalculado = CDbl(IIf(Trim(.TextMatrix(CountDetalhe, 2)) = vbNullString, "0", .TextMatrix(CountDetalhe, 2)))
                                                           rstEquipamentoPreco.Update
                                                        End If
                                                    Next
                                            End With
               End With
               SPosicionamento
               Let lSave = False
        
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

Private Sub SToNew(arg As Boolean)
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If

        Dim Controles As Control
        
        S_Message "Limpando campos para novas entradas..."
                        txtCodigo.Tag = txtCodigo.Text
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        txtCodigo.Text = IIf(arg, txtCodigo.Tag, txtCodigo.Text)
                        comUnidade.ID = 0
                        comClassificacaoFiscal.ID = 0
                        comSituacaoTributaria.ID = 0
                        
                        STituloGrade
                        
        S_ShotCutKey IniToShowShortcutKeyboardKeys, rstEquipamento.AbsolutePosition, rstEquipamento.RecordCount, Me
        If IniToShowNewCode Then txtCodigo.Text = F_NextCode("Cadastro_Equipamentos", "Codigo")
        txtCodigo.SetFocus
        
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

Private Sub SToLoad()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToLoad
        End If

        Dim CountLinha As Integer
        
        SToNew False
        
        With rstEquipamento
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
               
                S_Message "Carregando do informação do banco de dados..."
                                txtIDEquipamento.Text = !ID_Equipamento
                                If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                                If Not IsNull(!nome) Then txtDescricao.Text = !nome
                                comUnidade.ID = !ID_Unidade
                                If Not IsNull(!ValorVenda) Then txtValorVenda.Text = Format(!ValorVenda, cMaskCurrency)
                                If Not IsNull(!ValorReposicao) Then txtValorReposicao.Text = Format(!ValorReposicao, cMaskCurrency)
                                If Not IsNull(!PorcentagemMes) Then txtPorcentagemMes.Text = Format(!PorcentagemMes, cMaskCurrency)
                                If Not IsNull(!Peso) Then txtPeso.Text = Format(!Peso, cMaskCurrency)
                                comClassificacaoFiscal.ID = !ID_ClassificacaoFiscal
                                comSituacaoTributaria.ID = !ID_SituacaoTributaria
                                
                                'atualizando posicao de estoque
                                If Not IsNull(!EstoqueEmpresa) Then txtEmpresa.Text = !EstoqueEmpresa
                                If Not IsNull(!EstoqueObra) Then txtEmObra.Text = !EstoqueObra
                                If Not IsNull(!EstoqueAtual) Then txtEstoque.Text = !EstoqueAtual
                                If Not IsNull(!EstoqueEmpenhado) Then txtEmpenhado.Text = !EstoqueEmpenhado
                                txtDisponivel.Text = IIf(txtEstoque.Text = vbNullString, 0, txtEstoque.Text) - IIf(txtEmpenhado.Text = vbNullString, 0, txtEmpenhado.Text)
         End With
         
        S_Message "Carregar precos"
                        Let CountLinha = 0
                        With rstEquipamentoPreco
                               If .RecordCount = 0 Then GoTo GoSToLoad
                               
                               .MoveLast
                               .MoveFirst
                               Do While Not .EOF
                                            Let CountLinha = CountLinha + 1
                                            If (MSHFlexGridPreco.Rows - 1) <= MSHFlexGridPreco.Row Then MSHFlexGridPreco.AddItem vbNullString
                                            MSHFlexGridPreco.Row = CountLinha
                                            
                                            MSHFlexGridPreco.TextMatrix(CountLinha, 0) = !Dias
                                            MSHFlexGridPreco.TextMatrix(CountLinha, 1) = !Porcentagem
                                            MSHFlexGridPreco.TextMatrix(CountLinha, 2) = Format(!ValorCalculado, cMaskCurrency)
                                            .MoveNext
                                            
                                            MSHFlexGridPreco.AddItem vbNullString
                               Loop
                         End With
         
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

Private Function FEquipamento(aField As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case aField
               Case "Porcentagem"
                      With txtPorcentagemMes
                            If Trim(.Text) = vbNullString Then
                               S_ErroBox "O campo Porcentagem do Mês ficou branco (Vazio).", _
                                             "O campo Porcentagem do Mês não pode ficar Vazio.  Informe-o.", _
                                             "Validação de campo."
                               Flag = False
                            ElseIf CDbl(.Text) = 0 Then
                                    S_ErroBox "O campo Porcentagem do Mês ficou branco (Vazio).", _
                                                  "O campo Porcentagem do Mês não pode ficar Vazio.  Informe-o.", _
                                                  "Validação de campo."
                                    Flag = False
                            End If
                      End With
               Case "ValorVenda"
                      If Trim(txtValorVenda.Text) = vbNullString Then
                         S_ErroBox "O campo Valor Venda ficou branco (Vazio).", _
                                       "O campo Valor Venda não pode ficar Vazio.  Informe-o.", _
                                       "Validação de campo."
                         Flag = False
                      ElseIf CDbl(txtValorVenda.Text) = 0 Then
                              S_ErroBox "O campo Valor Venda ficou branco (Vazio).", _
                                            "O campo Valor Venda não pode ficar Vazio.  Informe-o.", _
                                            "Validação de campo."
                              Flag = False
                      End If
               Case "Codigo"
                    If Trim(txtCodigo.Text) = vbNullString Then
                       S_ErroBox "O campo Código ficou branco (Vazio).", _
                                     "O campo Código não pode ficar Vazio.  Informe-o.", _
                                     "Validação de campo."
                       Flag = False
                    End If
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "Campo descrição ficou branco (Vazio).", _
                                     "O campo Descrição não pode ficar Vazio. Informe-o.", _
                                     "Validação de campo."
                       Flag = False
                    End If
               Case "Reposicao"
                    If Trim(txtValorReposicao.Text) = vbNullString Then
                       S_ErroBox "Campo Valor de Reposição ficou branco (Vazio).", _
                                     "O campo Valor de Reposição não pode ficar vazio.  Informe-o", _
                                     "Validação de campo"
                       Flag = False
                    ElseIf Trim(txtValorReposicao.Text) = vbNullString Then
                            S_ErroBox "Campo Valor de Reposição ficou branco (Vazio).", _
                                          "O campo Valor de Reposição não pode ficar vazio.  Informe-o", _
                                          "Validação de campo"
                            Flag = False
                    End If
               Case "Peso"
                    If Trim(txtPeso.Text) = vbNullString Then
                       S_ErroBox "Campo Peso ficou branco (Vazio).", _
                                     "O campo Peso não pode ficar vazio.  Informe-o", _
                                     "Validação de campo."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case aField
                    Case "Porcentagem": txtPorcentagemMes.SetFocus
                    Case "ValorVenda": txtValorVenda.SetFocus
                    Case "Codigo": txtCodigo.SetFocus
                    Case "Descricao": txtDescricao.SetFocus
                    Case "ValorReposicao": txtValorReposicao.SetFocus
                    Case "Peso": txtPeso.SetFocus
           End Select
        End If

        FEquipamento = Flag
        S_EndOFMessage
End Function

Private Sub butTable_Click(Index As Integer)
        Select Case Index
               Case 0
                       pToSearchGenerality(1) = "Busca_Equipamento"
                       pToSearchGenerality(3) = "Equipamento"
                       pToSearchGenerality(4) = txtDescricao.Text
                       pToSearchGenerality(5) = "0"
        End Select
        pToSearchGenerality(2) = Me.Name
        
        ToolsSearchSimples.Show
End Sub

Private Sub comClassificacaoFiscal_GotFocus()
        If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comClassificacaoFiscal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comSituacaoTributaria.SetFocus
End Sub

Private Sub comFormaPagamento_GotFocus()
        If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comSituacaoTributaria_GotFocus()
        If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comSituacaoTributaria_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MSHFlexGridPreco.SetFocus
End Sub

Private Sub comUnidade_GotFocus()
        If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comUnidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorVenda.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniActionLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniActionRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF3: SToKeyPress
               Case vbKeyF4: SToReport
               Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
               Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
               Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
               Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew False
               Case vbKeyHome: If Shift = 4 Then SNextRegister
               Case vbKeyEnd: If Shift = 4 Then SPreviousRegister
               Case vbKeyPageUp: If Shift = 4 Then SFirstRegister
               Case vbKeyPageDown: If Shift = 4 Then SLastRegister
               Case vbKeyEscape: SToExit
               Case vbKeyControl
                       If LCase(Screen.ActiveControl.Name) = "txtcodigo" Then
                          MSHFlexGridPreco.SetFocus
                       Else
                          txtCodigo.SetFocus
                       End If
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If
        
        S_Message "Iniciando Janela de Equipamento..."
                    S_CenterFormsSon MDILD, Me, 800
                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                    Show

        S_Message "Verificando existencia da tabela"
                        If Not F_ResearchTables("Cadastro_Equipamentos") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Cadastro_EquipamentosPrecos") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Tabela_Unidades") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Tabela_ClassificacaoFiscal") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Tabela_SituacaoTributaria") Then GoTo GoForm_Load
                        If Not F_ResearchTables("Tabela_FormaPagamento") Then GoTo GoForm_Load
                        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                    Let sqlViewEquipamento = "Select * " & _
                                                        "From Cadastro_Equipamentos " & _
                                                        "Where ((Cadastro_Equipamentos.FlagExclusao)=False) " & _
                                                        "Order By Cadastro_Equipamentos.Nome"
                    Let sqlViewEquipamentoPreco = "Select * " & _
                                                               "From Cadastro_EquipamentosPrecos " & _
                                                               "Where ((Cadastro_EquipamentosPrecos.FlagExclusao)=False)"
                    Let sqlViewUnidade = "Select Tabela_Unidades.ID_Unidade, Tabela_Unidades.Unidade " & _
                                                 "From Tabela_Unidades " & _
                                                 "Where ((Tabela_Unidades.FlagExclusao)=False)  " & _
                                                 "Order by Tabela_Unidades.Unidade"
                    Let sqlViewClassificacaoFiscal = "Select Tabela_ClassificacaoFiscal.ID_ClassificacaoFiscal, Tabela_ClassificacaoFiscal.ClassificacaoFiscal " & _
                                                               "From Tabela_ClassificacaoFiscal " & _
                                                               "Where ((Tabela_ClassificacaoFiscal.FlagExclusao)=False) " & _
                                                               "Order by Tabela_ClassificacaoFiscal.ClassificacaoFiscal"
                    Let sqlViewSituacaoTributaria = "Select Tabela_SituacaoTributaria.ID_SituacaoTributaria, Tabela_SituacaoTributaria.SituacaoTributaria " & _
                                                               "From Tabela_SituacaoTributaria " & _
                                                               "Where ((Tabela_SituacaoTributaria.FlagExclusao)=False) " & _
                                                               "Order by Tabela_SituacaoTributaria.SituacaoTributaria"
            
                    SOpenTable sqlViewEquipamento, False
                    
                    Set rstEquipamentoPreco = CreateObject("ADODB.RecordSet")
                    Set rstEquipamentoPreco.ActiveConnection = CnnConexao
                    rstEquipamentoPreco.Open sqlViewEquipamentoPreco, CnnConexao, adOpenKeyset, adCmdTable
                    
                    Set rstUnidade = CreateObject("ADODB.RecordSet")
                    Set rstUnidade.ActiveConnection = CnnConexao
                    rstUnidade.Open sqlViewUnidade, CnnConexao, adOpenKeyset, adCmdTable
                    
                    Set rstClassificacaoFiscal = CreateObject("ADODB.RecordSet")
                    Set rstClassificacaoFiscal.ActiveConnection = CnnConexao
                    rstClassificacaoFiscal.Open sqlViewClassificacaoFiscal, CnnConexao, adOpenKeyset, adCmdTable
                    
                    Set rstSituacaoTributaria = CreateObject("ADODB.RecordSet")
                    Set rstSituacaoTributaria.ActiveConnection = CnnConexao
                    rstSituacaoTributaria.Open sqlViewSituacaoTributaria, CnnConexao, adOpenKeyset, adCmdTable
                    
        S_Message "Carregando Combo de Unidade..."
                       With rstUnidade
                              If .RecordCount > 0 Then
                                 .MoveLast
                                 .MoveFirst
                                 comUnidade.DataArray = .GetRows(.RecordCount)
                              End If
                       End With
                       rstUnidade.Close
                       Set rstUnidade = Nothing

        S_Message "Carregando Combo de Classificaçao Fiscal..."
                       With rstClassificacaoFiscal
                              If .RecordCount > 0 Then
                                 .MoveLast
                                 .MoveFirst
                                 comClassificacaoFiscal.DataArray = .GetRows(.RecordCount)
                              End If
                       End With
                       rstClassificacaoFiscal.Close
                       Set rstClassificacaoFiscal = Nothing

        S_Message "Carregando Combo de Situaçao Tributaria..."
                       With rstSituacaoTributaria
                              If .RecordCount > 0 Then
                                 .MoveLast
                                 .MoveFirst
                                 comSituacaoTributaria.DataArray = .GetRows(.RecordCount)
                              End If
                       End With
                       rstSituacaoTributaria.Close
                       Set rstSituacaoTributaria = Nothing
                       
        S_Message "Configurando grade de informação..."
                    STituloGrade

        S_Message "Configuraçao local..."
                    Let lSave = False
                    S_ShotCutKey IniToShowShortcutKeyboardKeys, rstEquipamento.AbsolutePosition, rstEquipamento.RecordCount, Me

        S_Message "Posicionamento de registro..."
                     SPosicionamento

        S_EndOFMessage
        Exit Sub

GoForm_Load:
                 S_ErroBox "A tabela Cadastro de Equipamento não foi localizada.", _
                               "Solicite auxilio ao seu suporte e/ou restaure o Backup.", _
                               "Validação da Tabelas..."
                 S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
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
        On Error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)

        If IniActionChangeRecordAny And lSave Then SToSave
        
        rstEquipamento.Close
        Set rstEquipamento = Nothing
        rstEquipamentoPreco.Close
        Set rstEquipamentoPreco = Nothing
        
        S_EndOFMessage
 End Sub

Private Sub MSHFlexGridPreco_GotFocus()
          With MSHFlexGridPreco
                .SetFocus
                .Row = .Rows - 1
                .Col = 0
         End With
End Sub

Private Sub MSHFlexGridPreco_KeyPress(KeyAscii As Integer)
            On Error GoTo errMSHFlexGridVendasKeyPress
            
            With MSHFlexGridPreco
                   Select Case KeyAscii
                            Case vbKeyReturn
                                    Select Case .Col
                                             Case 0
                                                     If Trim(.Text) = vbNullString Then
                                                        SToSave
                                                        Exit Sub
                                                     Else
                                                         .Col = 1: .SetFocus
                                                     End If
                                             Case 1
                                                     'Calculado
                                                     .TextMatrix(.Row, 2) = Format(CDbl(txtValorVenda.Text) - ((CDbl(txtValorVenda.Text) * CDbl(.TextMatrix(.Row, 1))) / 100), cMaskCurrency)
                                                     .AddItem vbNullString
                                                     .Row = .Rows - 1
                                                     .Col = 0
                             End Select
                        Case vbKeyBack
                                If Trim(.Text) <> vbNullString Then
                                   .Text = Left(.Text, Len(.Text) - 1)
                                End If
                        Case 44
                                .Text = .Text + Chr(KeyAscii)
                        Case Else
                               If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                               KeyAscii = 0
                 End Select
                 SMarcarCelulaAtiva .Col, .Row, MSHFlexGridPreco
            End With
            
            Exit Sub
            
errMSHFlexGridVendasKeyPress:
            S_ErroBox "Erro de digitação.", _
                          "Houve algum erro em alguma celula.  Uma entrada de informação invalida.", _
                          "Validação de Digitação."
End Sub

Private Sub MSHFlexGridPreco_KeyUp(KeyCode As Integer, Shift As Integer)
          If KeyCode = vbKeyDelete Then
                                If MsgBox("Deseja Excluir esta Forma de Pagamento ?", _
                                             vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                             "Pedido de Exclusão de Preços") = vbYes Then
                                   MSHFlexGridPreco.RemoveItem MSHFlexGridPreco.Row
                                End If
         End If

End Sub

Private Sub MSHFlexGridPreco_SelChange()
           S_ToMarkRowsActive MSHFlexGridPreco.Row, MSHFlexGridPreco
           MSHFlexGridPreco.Col = 0
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew False
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch
               Case "keyReport": SToReport
               Case "keyLast": SLastRegister
               Case "keyNext": SNextRegister
               Case "keyPrevious": SPreviousRegister
               Case "keyFirst": SFirstRegister
        End Select
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID da Obra..."
                       If Trim(txtAutomatico.Text) <> vbNullString Then
                          With rstEquipamento
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "ID_Equipamento=" & txtAutomatico.Text
                                 If Not .EOF Then SToLoad
                          End With
                       End If

        S_EndOFMessage
End Sub

Private Sub txtCodigo_Change()
        lSave = True: S_Buttom "IO", lSave, Me
        If IniActionAutoJump Then
           If Len(txtCodigo.Text) = txtCodigo.MaxLength Then SendKeys "{ENTER}"
        End If
End Sub

Private Sub txtCodigo_GotFocus()
        txtCodigo.SelLength = txtCodigo.MaxLength
        txtCodigo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEquipamento("Codigo") Then
              With rstEquipamento
                     If .RecordCount > 0 Then .MoveFirst
                     txtCodigo.Text = F_Zero(txtCodigo.Text, txtCodigo.MaxLength)
                     .Find "Codigo='" & txtCodigo.Text & "'"
                     If Not .EOF Then
                         SToLoad
                     Else
                         SToNew True
                     End If
              End With
           End If
           txtDescricao.SetFocus
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricao_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricao_GotFocus()
        txtDescricao.SelLength = txtDescricao.MaxLength
        txtDescricao.BackColor = IniColorGoFocus
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEquipamento("Descricao") Then comUnidade.SetFocus
        End If
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDEquipamento_Change()
          If Trim(txtIDEquipamento.Text) = vbNullString Then Exit Sub
          
          Let sqlViewEquipamentoPreco = "Select * " & _
                                                     "From Cadastro_EquipamentosPrecos " & _
                                                     "Where (((Cadastro_EquipamentosPrecos.FlagExclusao)=False) " & _
                                                     "And ((Cadastro_EquipamentosPrecos.ID_Equipamento)=" & txtIDEquipamento.Text & "))"
          rstEquipamentoPreco.Close
          rstEquipamentoPreco.Open sqlViewEquipamentoPreco, CnnConexao, adOpenKeyset, adCmdTable
End Sub

Private Sub txtPeso_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtPeso_GotFocus()
        txtPeso.SelLength = txtPeso.MaxLength
        txtPeso.BackColor = IniColorGoFocus
End Sub

Private Sub txtPeso_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEquipamento("Peso") Then comClassificacaoFiscal.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                KeyAscii = 0
        End If
End Sub

Private Sub txtPeso_LostFocus()
        txtPeso.BackColor = IniColorLostFocus
        txtPeso.Text = Format(txtPeso.Text, cMaskCurrency)
End Sub

Private Sub txtPorcentagemMes_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtPorcentagemMes_GotFocus()
        txtPorcentagemMes.SelLength = txtPorcentagemMes.MaxLength
        txtPorcentagemMes.BackColor = IniColorGoFocus
End Sub

Private Sub txtPorcentagemMes_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEquipamento("Porcentagem") Then txtPeso.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                KeyAscii = 0
        End If
End Sub

Private Sub txtPorcentagemMes_LostFocus()
         With txtPorcentagemMes
                .Text = Format(.Text, cMaskCurrency)
                .BackColor = IniColorLostFocus
         End With
End Sub

Private Sub txtValorReposicao_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtValorReposicao_GotFocus()
        txtValorReposicao.SelLength = txtValorReposicao.MaxLength
        txtValorReposicao.BackColor = IniColorGoFocus
End Sub

Private Sub txtValorReposicao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEquipamento("Reposicao") Then txtPorcentagemMes.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                KeyAscii = 0
        End If
End Sub

Private Sub txtValorReposicao_LostFocus()
        txtValorReposicao.BackColor = IniColorLostFocus
        txtValorReposicao.Text = Format(txtValorReposicao.Text, cMaskCurrency)
End Sub

Private Sub txtValorVenda_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtValorVenda_GotFocus()
        txtValorVenda.SelLength = txtValorVenda.MaxLength
        txtValorVenda.BackColor = IniColorGoFocus
End Sub

Private Sub txtValorVenda_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEquipamento("ValorVenda") Then txtValorReposicao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                KeyAscii = 0
        End If
End Sub

Private Sub txtValorVenda_LostFocus()
        With txtValorVenda
               .Text = Format(.Text, cMaskCurrency)
               .BackColor = IniColorLostFocus
        End With
End Sub
