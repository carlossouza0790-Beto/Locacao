VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form CadastroMotoristas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Motoristas"
   ClientHeight    =   7665
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12780
   Icon            =   "Cadastro_Motoristas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7665
   ScaleWidth      =   12780
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   11280
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   38
      Top             =   1080
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   39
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
         Picture         =   "Cadastro_Motoristas.frx":3AFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   40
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
         Picture         =   "Cadastro_Motoristas.frx":3CD2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   41
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Imprimir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Motoristas.frx":3EDB
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   42
         ToolTipText     =   "Pesquisa"
         Top             =   1920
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
         Picture         =   "Cadastro_Motoristas.frx":40D8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   43
         ToolTipText     =   "Exclusão do Fornecedor."
         Top             =   2640
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Excluir      "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Motoristas.frx":42E1
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   44
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   3360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Gravar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Motoristas.frx":44C8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   45
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   4080
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Novo       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Motoristas.frx":4653
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   46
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
         Picture         =   "Cadastro_Motoristas.frx":47ED
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   47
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
         Picture         =   "Cadastro_Motoristas.frx":49F9
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   48
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Sair          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Motoristas.frx":4BD3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.Frame FrameRepresentante 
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
      Height          =   6015
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   10815
      Begin VB.CommandButton cmdPesquisaCNPJ 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3720
         Picture         =   "Cadastro_Motoristas.frx":4DC7
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   2640
         Picture         =   "Cadastro_Motoristas.frx":6AC1
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   1440
         Width           =   375
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8280
         MaxLength       =   2
         TabIndex        =   22
         Top             =   2520
         Width           =   615
      End
      Begin VB.TextBox txtCelular 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8280
         MaxLength       =   50
         TabIndex        =   21
         Top             =   2880
         Width           =   1815
      End
      Begin VB.TextBox txtTelefone2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4800
         MaxLength       =   50
         TabIndex        =   20
         Top             =   2880
         Width           =   2295
      End
      Begin VB.TextBox txtTelefone1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   19
         Top             =   2880
         Width           =   2175
      End
      Begin VB.TextBox txtEndereco 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   18
         Top             =   1800
         Width           =   6615
      End
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   100
         TabIndex        =   17
         Top             =   360
         Width           =   7935
      End
      Begin VB.TextBox txtCnpj 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   20
         TabIndex        =   16
         Top             =   1080
         Width           =   2295
      End
      Begin VB.TextBox txtNro 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8640
         MaxLength       =   5
         TabIndex        =   15
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox txtComplemento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   14
         Top             =   2160
         Width           =   6615
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1140
         Left            =   1440
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   13
         Top             =   3600
         Width           =   8655
      End
      Begin VB.TextBox txtIDMotorista 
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
         Left            =   0
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   2640
         Visible         =   0   'False
         Width           =   495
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
         Left            =   0
         MaxLength       =   20
         TabIndex        =   11
         Top             =   4440
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   10
         Top             =   2520
         Width           =   2175
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4800
         MaxLength       =   50
         TabIndex        =   9
         Top             =   2520
         Width           =   2295
      End
      Begin VB.TextBox txtInscricaoEstadual 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   7080
         MaxLength       =   20
         TabIndex        =   8
         Top             =   1080
         Width           =   2295
      End
      Begin VB.TextBox txtFantasia 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   100
         TabIndex        =   7
         Top             =   720
         Width           =   7935
      End
      Begin VB.TextBox txtEmail 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         TabIndex        =   6
         Top             =   3240
         Width           =   8655
      End
      Begin MSMask.MaskEdBox MasCep 
         Height          =   300
         Left            =   1440
         TabIndex        =   25
         Top             =   1440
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
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Celular: "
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
         Index           =   12
         Left            =   7380
         TabIndex        =   0
         ToolTipText     =   "Bairro onde de localiza o cliente..."
         Top             =   2880
         Width           =   825
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Telefone2: "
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
         Index           =   11
         Left            =   3660
         TabIndex        =   1
         ToolTipText     =   "Bairro onde de localiza o cliente..."
         Top             =   2880
         Width           =   1140
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Telefone1: "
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
         Left            =   210
         TabIndex        =   2
         ToolTipText     =   "Bairro onde de localiza o cliente..."
         Top             =   2880
         Width           =   1140
      End
      Begin VB.Label LabelRepresentante 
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   2
         Left            =   720
         TabIndex        =   4
         ToolTipText     =   "Nome completo do cliente"
         Top             =   360
         Width           =   630
      End
      Begin VB.Label LabelRepresentante 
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   4
         Left            =   345
         TabIndex        =   37
         ToolTipText     =   "Endereço completo do cliente..."
         Top             =   1800
         Width           =   1005
      End
      Begin VB.Label LabelRepresentante 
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   9
         Left            =   705
         TabIndex        =   36
         ToolTipText     =   "Bairro onde de localiza o cliente..."
         Top             =   2520
         Width           =   645
      End
      Begin VB.Label LabelRepresentante 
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   3
         Left            =   885
         TabIndex        =   35
         ToolTipText     =   "Código de endereçamento postal..."
         Top             =   1440
         Width           =   465
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CNPJ / CPF:"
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
         Left            =   165
         TabIndex        =   34
         ToolTipText     =   "Código Nacional de pessoas Juridica..."
         Top             =   1080
         Width           =   1185
      End
      Begin VB.Label LabelRepresentante 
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   7
         Left            =   7440
         TabIndex        =   33
         ToolTipText     =   "Estado onde se localiza o cliente..."
         Top             =   2520
         Width           =   765
      End
      Begin VB.Label LabelRepresentante 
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   8
         Left            =   3960
         TabIndex        =   32
         ToolTipText     =   "Cidade onde se localiza o cliente..."
         Top             =   2520
         Width           =   750
      End
      Begin VB.Label LabelRepresentante 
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   5
         Left            =   8160
         TabIndex        =   31
         ToolTipText     =   "Numero do endereço do cliente..."
         Top             =   1800
         Width           =   420
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Compl.:"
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
         Index           =   6
         Left            =   600
         TabIndex        =   30
         ToolTipText     =   "Complemento do endereço (Ex: Apt, Bloco, andar etc...)"
         Top             =   2160
         Width           =   750
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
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
         Index           =   10
         Left            =   90
         TabIndex        =   29
         ToolTipText     =   "Observações gerais..."
         Top             =   3600
         Width           =   1260
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "IE / RG:"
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
         Index           =   31
         Left            =   6240
         TabIndex        =   28
         ToolTipText     =   "Inscrição Estatual..."
         Top             =   1080
         Width           =   780
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Apelido:"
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
         Index           =   32
         Left            =   555
         TabIndex        =   27
         ToolTipText     =   "Nome fantasia ou um apelido na qual se refere ao cliente..."
         Top             =   720
         Width           =   795
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "e-mail:"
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
         Index           =   14
         Left            =   660
         TabIndex        =   26
         ToolTipText     =   "Nome completo do cliente"
         Top             =   3240
         Width           =   690
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10680
      TabIndex        =   49
      Top             =   7080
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
      Picture         =   "Cadastro_Motoristas.frx":87BB
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   12780
      _ExtentX        =   22543
      _ExtentY        =   1614
      BackColor       =   14737632
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Cadastro_Motoristas.frx":89A4
   End
   Begin VB.Image Image2 
      Height          =   315
      Left            =   120
      Picture         =   "Cadastro_Motoristas.frx":89C0
      Top             =   7200
      Width           =   5700
   End
End
Attribute VB_Name = "CadastroMotoristas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstMotoristas As New ADODB.Recordset

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "FORN_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "FORN_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "FORN_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "FORN_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "FORN_NEW")

End Function
Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
        S_Senha
End Sub


Private Sub SOpenTable(argView As String, argFlag As Boolean)
          If argFlag Then rstMotoristas.Close
          Set rstMotoristas = CreateObject("ADODB.RecordSet")
          Set rstMotoristas.ActiveConnection = CnnConexao
          rstMotoristas.Open argView, , adOpenKeyset, adCmdTable
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Fornecedores"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Fornecedores"
            .PassVarWhoCheck = "Selecione aqui todos os Fornecedores"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPReturn_CadastroFornecedores_Code", "SPReturn_CadastroFornecedores")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Motorista"
            .Show
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstMotoristas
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

Private Function FFMotoristas(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "Email"
                    If Trim(txtEmail) <> vbNullString Then
                       If Not Is_Email(txtEmail.Text) Then
                          S_ErroBox "Caracter que compõem o e-mail está incorreto", _
                                    "Foi localizado na sentença do e-mail algum caracter que não corresponde a forma padrão do e-mail.  Verifique a escrita do e-mail.", _
                                    "Validações de Campos"
                          Flag = False
                        End If
                    End If
               Case "Cep"
                    If Trim(MasCep.Text) <> "_____-___" Then
                       If Not IsNumeric(F_OnlyNumbers(MasCep.Text)) Then
                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                   "Este campo aceita somente NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                   "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
                          End If
                       End If
                    End If
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Nome não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "Cnpj"
                    If Trim(txtCnpj.Text) <> vbNullString Then
                        If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                           If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                              If IniValidationCpf Then
                                 S_ErroBox "O CPF é invalido", _
                                          "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                          "Validação de Campos - CPF..."
                                 Flag = False
                              End If
                           Else
                              If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left(txtCnpj.Text, 3) + "." + Mid(txtCnpj.Text, 4, 3) + "." + Mid(txtCnpj.Text, 7, 3) + "-" + Right(txtCnpj.Text, 2)
                           End If
                        Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                              If IniValidationCnpj Then
                                 S_ErroBox "O CNPJ é invalido", _
                                          "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                          "Validação de Campos"
                                 Flag = False
                              End If
                           Else
                              If Len(txtCnpj.Text) = 14 Then txtCnpj.Text = Left(txtCnpj.Text, 2) + "." + Mid(txtCnpj.Text, 3, 3) + "." + Mid(txtCnpj.Text, 6, 3) + "/" + Mid(txtCnpj.Text, 9, 4) + "-" + Right(txtCnpj.Text, 2)
                           End If
                        End If
                    End If
               Case "Estado"
                    If Trim(txtEstado.Text) <> vbNullString Then
                       Flag = is_States(txtEstado.Text)
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Email": txtEmail.SetFocus
                  Case "Cep": MasCep.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
                  Case "Estado": txtEstado.SetFocus
           End Select
        End If
        FFMotoristas = Flag
End Function

Private Sub SToLastRegister()
         If F_NavigateRegister(rstMotoristas, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstMotoristas, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstMotoristas, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstMotoristas, MOVE_FIRST, Me) Then SToLoad
End Sub
               
Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub


Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        Dim Flag As Boolean
        
        If Trim(txtIDMotorista.Text) = vbNullString Then
           S_ErroBox "Sem Fornecedor ativo...", _
                    "Para poder excluir é necessário que o Fornecedor esteja ativo em tela.", _
                    "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If
                    
        If MsgBox("Deseja realmente Excluir este Motorista?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Excluindo registro..."
                        If F_ExcludeRegister("Cadastro_Motorista", txtIDMotorista.Text, "Motorista") Then
                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                        Else
                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                        End If
                        SOpenTable SqlView, True
                        SToNew

        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave(argFlag As Boolean)
       
        On Error GoTo errGoSToSave

        Dim IDMotorista As Integer
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FFMotoristas("Cnpj") Then Exit Sub
                If Not FFMotoristas("Nome") Then Exit Sub
                If Not FFMotoristas("Email") Then Exit Sub
                If Not FFMotoristas("Estado") Then Exit Sub
                        
        S_Message "Gravando..."
                With rstMotoristas
                        If Trim(txtIDMotorista.Text) = vbNullString Then
                           .AddNew
                        Else
                            If .RecordCount > 0 Then .MoveFirst
                            .Find "ID_Motorista=" & txtIDMotorista.Text
                            If Not .EOF Then
                               If MsgBox("Motorista já existe. Deseja altera-lo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                            Else
                                .AddNew
                            End If
                        End If
                        
                        'aba 0
                        !ID_Empresa = EmpresaID
                        !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                        !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                        !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                        !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                        !cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                        !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                        !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                        !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                        !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                        !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
                        !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                        !Telefone1 = IIf(Trim(txtTelefone1.Text) = vbNullString, Null, txtTelefone1.Text)
                        !Telefone2 = IIf(Trim(txtTelefone2.Text) = vbNullString, Null, txtTelefone2.Text)
                        !Celular = IIf(Trim(txtCelular.Text) = vbNullString, Null, txtCelular.Text)
                        !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                        !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                            
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        Let IDMotorista = !ID_Motorista
                        txtIDMotorista.Text = !ID_Motorista
                        Rem ***
                        
                        MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        If Not argFlag Then SPosicionamento
                        Rem ***
                 End With

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
     
End Sub


Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        MasCep.Text = cMaskCepText
        
        txtNome.SetFocus
        S_ShotCutKeyBaseboard rstMotoristas.AbsolutePosition, rstMotoristas.RecordCount, Me
        txtNome.SetFocus
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
         
        On Error GoTo errGoSToLoad

        SToNew
                    
        With rstMotoristas
               If .BOF Or .EOF Then
                   S_ErroBox "Arquivo Vazio...", _
                            "A Banco de Dados de Motoristas está vazio.  Utilize a opção incluir.", _
                            "Navegação em Arquivo..."
                   S_EndOFMessage
                   Exit Sub
                End If
        
                txtIDMotorista.Text = rstMotoristas!ID_Motorista
                If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                If Not IsNull(!Nome) Then txtNome.Text = !Nome
                If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                If Not IsNull(!cep) Then MasCep.Text = Left(!cep, 5) & "-" & Right(!cep, 3)
                If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                If Not IsNull(!numero) Then txtNro.Text = !numero
                If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                If Not IsNull(!email) Then txtEmail.Text = !email
                If Not IsNull(!Telefone1) Then txtTelefone1.Text = !Telefone1
                If Not IsNull(!Telefone2) Then txtTelefone2.Text = !Telefone2
                If Not IsNull(!Celular) Then txtCelular.Text = !Celular
                If Not IsNull(!email) Then txtEmail.Text = !email
                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                
                S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        txtNome.SetFocus
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
End Sub


Private Sub butCep_Click()
        If MasCep.Text <> "_____-___" Then
                F_Cep F_OnlyNumbers(MasCep.Text)
                If CEP_Retorno = "1" Then
                     If Not IsNull(CEP_Rua) Then txtEndereco.Text = CEP_Logradouro
                     If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                     If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                     If Not IsNull(CEP_Cidade) Then txtCidade.Text = CEP_Cidade
                     If Not IsNull(CEP_Estado) Then txtEstado.Text = CEP_Estado
                     txtEndereco.SetFocus
                Else
                     S_ErroBox "CEP não encontrado na base dos Correios.", _
                               "Informe um CEP existente.", _
                               "Validação de CEP"
                     MasCep.SetFocus
                End If
        End If
End Sub


Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
        ''mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
            Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "FORN_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "FORN_SEARCH") Then SToSearch
                   Case vbKeyF6: If F_Password(IDUsuario, "FORN_EXCLUDE") Then SToExclude
                   Case vbKeyF7:  If F_Password(IDUsuario, "FORN_SAVE") Then SToSave False
                   Case vbKeyF8:  If F_Password(IDUsuario, "FORN_NEW") Then SToNew
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
            End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
                  
        S_Message "Acionando Janela de Motoristas..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Motoristas.", "Motorista", False, True
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Motoristas") Then GoTo GoF_ResearchTables
                  
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Cadastro_Motoristas " & _
                                             "Where FlagExclusao=False " & _
                                             "Order By Nome"
                                             
        S_Message "Abrindo o arquivo de Motoristas..."
                  Set rstMotoristas = CreateObject("ADODB.RecordSet")
                  Set rstMotoristas.ActiveConnection = CnnConexao
                      rstMotoristas.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuração local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstMotoristas.AbsolutePosition, rstMotoristas.RecordCount, Me
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
        
        S_Senha
        txtNome.SetFocus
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
        rstMotoristas.Close
        Set rstMotoristas = Nothing
End Sub


Private Sub MasCep_GotFocus()
        MasCep.SelLength = MasCep.MaxLength
        MasCep.BackColor = IniColorGoFocus
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFMotoristas("Cep") Then txtEndereco.SetFocus
        End If
End Sub

Private Sub MasCep_LostFocus()
        MasCep.BackColor = IniColorLostFocus
End Sub


Private Sub mcroundbutton1_Click()

End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave False
               Case 6: SToExclude
               Case 5: SToSearch
               Case 4: SToReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
End Sub

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID ..."
                    If Trim(txtAutomatico.Text) <> vbNullString Then
                        With rstMotoristas
                               If .RecordCount > 0 Then .MoveFirst
                               .Find "ID_Motorista=" & txtAutomatico.Text
                               If Not .EOF Then SToLoad
                        End With
                    End If
                    
        S_EndOFMessage
End Sub

Private Sub txtBairro_GotFocus()
        txtBairro.SelLength = txtBairro.MaxLength
        txtBairro.BackColor = IniColorGoFocus
End Sub

Private Sub txtBairro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCidade.SetFocus
End Sub

Private Sub txtBairro_LostFocus()
        txtBairro.BackColor = IniColorLostFocus
End Sub


Private Sub txtCelular_GotFocus()
         With txtCelular
              .SelLength = .MaxLength
              .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtCelular_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEmail.SetFocus
End Sub

Private Sub txtCelular_LostFocus()
        txtCelular.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidade_GotFocus()
        txtCidade.SelLength = txtCidade.MaxLength
        txtCidade.BackColor = IniColorGoFocus
End Sub

Private Sub txtCidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstado.SetFocus
End Sub

Private Sub txtCidade_LostFocus()
        txtCidade.BackColor = IniColorLostFocus
End Sub

Private Sub txtCnpj_Change()
        LockButton True
End Sub

Private Sub txtCnpj_GotFocus()
        txtCnpj.SelLength = txtCnpj.MaxLength
        txtCnpj.BackColor = IniColorGoFocus
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFMotoristas("Cnpj") Then
              txtInscricaoEstadual.SetFocus
           End If
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCnpj_LostFocus()
        txtCnpj.BackColor = IniColorLostFocus
End Sub


Private Sub txtComplemento_GotFocus()
        txtComplemento.SelLength = txtComplemento.MaxLength
        txtComplemento.BackColor = IniColorGoFocus
End Sub

Private Sub txtComplemento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairro.SetFocus
End Sub

Private Sub txtComplemento_LostFocus()
        txtComplemento.BackColor = IniColorLostFocus
End Sub

Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If FFMotoristas("Email") Then txtObservacao.SetFocus
        Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub

Private Sub txtEndereco_GotFocus()
        txtEndereco.SelLength = txtEndereco.MaxLength
        txtEndereco.BackColor = IniColorGoFocus
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNro.SetFocus
End Sub

Private Sub txtEndereco_LostFocus()
        txtEndereco.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstado_GotFocus()
        txtEstado.SelLength = txtEstado.MaxLength
        txtEstado.BackColor = IniColorGoFocus
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFMotoristas("Estado") Then txtTelefone1.SetFocus
       End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtFantasia_GotFocus()
        txtFantasia.SelLength = txtFantasia.MaxLength
        txtFantasia.BackColor = IniColorGoFocus
End Sub

Private Sub txtFantasia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFMotoristas("Fantasia") Then
              If Trim(txtIDMotorista.Text) = vbNullString Then
                 S_Message "Procurando pelo Fantasia..."
                          With rstMotoristas
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Fantasia='" & txtFantasia.Text & "'"
                                 If Not .EOF Then SToLoad
                                    
                          End With
                 S_EndOFMessage
              End If
              txtCnpj.SetFocus
           End If
        End If
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtInscricaoestadual_GotFocus()
        txtInscricaoEstadual.SelLength = txtInscricaoEstadual.MaxLength
        txtInscricaoEstadual.BackColor = IniColorGoFocus
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MasCep.SetFocus
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFMotoristas("Nome") Then
              If Trim(txtIDMotorista.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstMotoristas
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Nome='" & txtNome.Text & "'"
                                 If Not .EOF Then SToLoad
                          End With
                 S_EndOFMessage
              End If
              txtFantasia.SetFocus
           End If
        End If
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
        If Trim(txtFantasia.Text) = vbNullString Then txtFantasia.Text = txtNome.Text
End Sub

Private Sub txtNro_GotFocus()
        txtNro.SelLength = txtNro.MaxLength
        txtNro.BackColor = IniColorGoFocus
End Sub

Private Sub txtNro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtComplemento.SetFocus
End Sub

Private Sub txtNro_LostFocus()
        txtNro.BackColor = IniColorLostFocus
End Sub


Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave True
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub


Private Sub txtTelefone1_GotFocus()
        With txtTelefone1
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtTelefone2.SetFocus
End Sub

Private Sub txtTelefone1_LostFocus()
        txtTelefone1.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefone2_GotFocus()
        With txtTelefone2
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone2_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelular.SetFocus
End Sub

Private Sub txtTelefone2_LostFocus()
        txtTelefone2.BackColor = IniColorLostFocus
End Sub


