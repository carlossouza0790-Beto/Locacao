VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form CadastroClientes 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Cadastro de Clientes"
   ClientHeight    =   8235
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13755
   ForeColor       =   &H00808000&
   Icon            =   "Vendas_Clientes.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   13755
   Begin VB.Timer Timer1 
      Left            =   6840
      Top             =   7680
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   12240
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   76
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   77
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
         Picture         =   "Vendas_Clientes.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   78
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
         Picture         =   "Vendas_Clientes.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   79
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
         Picture         =   "Vendas_Clientes.frx":107B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   80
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
         Picture         =   "Vendas_Clientes.frx":1278
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   81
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
         Picture         =   "Vendas_Clientes.frx":1481
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   82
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
         Picture         =   "Vendas_Clientes.frx":1668
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   83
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
         Picture         =   "Vendas_Clientes.frx":17F3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   84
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
         Picture         =   "Vendas_Clientes.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   85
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
         Picture         =   "Vendas_Clientes.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   86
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
         Picture         =   "Vendas_Clientes.frx":1D73
         BackColor       =   14215660
      End
   End
   Begin TabDlg.SSTab SSTabClientes 
      Height          =   6375
      Left            =   120
      TabIndex        =   22
      Top             =   960
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   11245
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   706
      BackColor       =   12632256
      ForeColor       =   8421504
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Cliente"
      TabPicture(0)   =   "Vendas_Clientes.frx":1F67
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameCliente(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Cobrança"
      TabPicture(1)   =   "Vendas_Clientes.frx":1F83
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameCliente(1)"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Financeiro"
      TabPicture(2)   =   "Vendas_Clientes.frx":1F9F
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame2"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Documentos"
      TabPicture(3)   =   "Vendas_Clientes.frx":1FBB
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame1"
      Tab(3).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   5775
         Left            =   -74880
         TabIndex        =   92
         Top             =   120
         Width           =   11535
         Begin VB.PictureBox PictureAnexo 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            ForeColor       =   &H80000008&
            Height          =   3975
            Left            =   120
            ScaleHeight     =   3945
            ScaleWidth      =   5385
            TabIndex        =   107
            Top             =   600
            Width           =   5415
         End
         Begin VB.TextBox TxtAnexo 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3975
            Left            =   5640
            TabIndex        =   102
            Top             =   600
            Width           =   5775
         End
         Begin VB.CommandButton cmdnovo 
            Caption         =   "Novo"
            Height          =   375
            Left            =   5520
            TabIndex        =   101
            Top             =   5040
            Width           =   975
         End
         Begin VB.CommandButton cmdalterar 
            Caption         =   "Alterar"
            Height          =   375
            Left            =   6600
            TabIndex        =   100
            Top             =   5040
            Width           =   1095
         End
         Begin VB.CommandButton cmdexcluir 
            BackColor       =   &H00C00000&
            Caption         =   "Excluir"
            Height          =   375
            Left            =   7800
            MaskColor       =   &H00808080&
            TabIndex        =   99
            Top             =   5040
            Width           =   1095
         End
         Begin VB.CommandButton cmdgravar 
            Caption         =   "Gravar"
            Height          =   375
            Left            =   9000
            TabIndex        =   98
            Top             =   5040
            Width           =   1095
         End
         Begin VB.CommandButton cmdcancelar 
            Caption         =   "Cancelar"
            Height          =   375
            Left            =   10320
            TabIndex        =   97
            Top             =   5040
            Width           =   975
         End
         Begin VB.CommandButton cmdprimeiro 
            BackColor       =   &H000000FF&
            Caption         =   "|<"
            Height          =   375
            Left            =   7080
            TabIndex        =   96
            Top             =   4560
            Width           =   375
         End
         Begin VB.CommandButton cmdanterior 
            Caption         =   "<"
            Height          =   375
            Left            =   7560
            TabIndex        =   95
            Top             =   4560
            Width           =   375
         End
         Begin VB.CommandButton cmdproximo 
            Caption         =   ">"
            Height          =   375
            Left            =   8160
            TabIndex        =   94
            Top             =   4560
            Width           =   375
         End
         Begin VB.CommandButton cmdultimo 
            Caption         =   ">|"
            Height          =   375
            Left            =   8640
            TabIndex        =   93
            Top             =   4560
            Width           =   375
         End
         Begin MSComDlg.CommonDialog CommonDialog1 
            Left            =   10800
            Top             =   4560
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonFoto 
            Height          =   495
            Left            =   840
            TabIndex        =   104
            Top             =   5040
            Width           =   3375
            _ExtentX        =   5953
            _ExtentY        =   873
            Caption         =   "Capturar Imagem do Computador"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin VB.Label lblTotalAnexos 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   1080
            TabIndex        =   110
            Top             =   4680
            Width           =   315
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Anexos: "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   120
            TabIndex        =   109
            Top             =   4680
            Width           =   900
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Documento:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   120
            TabIndex        =   108
            Top             =   240
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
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
            Height          =   240
            Left            =   5640
            TabIndex        =   106
            Top             =   4680
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.Label lblcod 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "0"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   6480
            TabIndex        =   105
            Top             =   4680
            Visible         =   0   'False
            Width           =   135
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   5760
            TabIndex        =   103
            Top             =   240
            Width           =   1125
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Posição Financeira"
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
         Height          =   5655
         Left            =   -74880
         TabIndex        =   70
         Top             =   120
         Width           =   11655
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPosicaoFinanceira 
            Height          =   4695
            Left            =   0
            TabIndex        =   71
            Top             =   360
            Width           =   11535
            _ExtentX        =   20346
            _ExtentY        =   8281
            _Version        =   393216
            BackColorFixed  =   16711680
            ForeColorFixed  =   4210752
            BackColorSel    =   8388608
            ForeColorSel    =   255
            GridColorFixed  =   255
            Appearance      =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin VB.Label Label17 
            Caption         =   "Total em Aberto : "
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
            Height          =   255
            Left            =   8280
            TabIndex        =   73
            Top             =   5160
            Width           =   2175
         End
         Begin VB.Label LblTotalEmAberto 
            Alignment       =   1  'Right Justify
            Caption         =   "0,00"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   255
            Left            =   10080
            TabIndex        =   72
            Top             =   5160
            Width           =   1455
         End
      End
      Begin VB.Frame FrameCliente 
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
         Height          =   5775
         Index           =   1
         Left            =   -74880
         TabIndex        =   36
         Top             =   120
         Width           =   11655
         Begin VB.TextBox txtDiaFaturamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2160
            MaxLength       =   10
            TabIndex        =   20
            Top             =   2640
            Width           =   1575
         End
         Begin VB.CheckBox cheGerarFatura 
            Caption         =   "Gerar Fatura automáticamente ?"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   3960
            TabIndex        =   47
            Top             =   2680
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CheckBox cheEndereco 
            Caption         =   "&Mesmo Endereço..."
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
            Height          =   300
            Left            =   8400
            TabIndex        =   37
            ToolTipText     =   "Caso o endereço de cobrança é igual o endereço do cliente, basta escolher aqui para repetir todo o endereço..."
            Top             =   480
            Width           =   2415
         End
         Begin VB.TextBox txtEnderecoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2175
            MaxLength       =   100
            TabIndex        =   14
            Top             =   840
            Width           =   5775
         End
         Begin VB.TextBox txtNumeroCobranca 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8895
            MaxLength       =   10
            TabIndex        =   15
            Top             =   840
            Width           =   1575
         End
         Begin VB.TextBox txtComplementoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2175
            MaxLength       =   50
            TabIndex        =   16
            Top             =   1200
            Width           =   5775
         End
         Begin VB.TextBox txtObservacaoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   2340
            Left            =   2175
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   21
            Top             =   3015
            Width           =   8055
         End
         Begin VB.TextBox txtBairroCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2175
            MaxLength       =   50
            TabIndex        =   17
            Top             =   1560
            Width           =   5760
         End
         Begin VB.TextBox txtCidadeCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2175
            MaxLength       =   50
            TabIndex        =   18
            Top             =   1920
            Width           =   5760
         End
         Begin VB.TextBox txtEstadoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2175
            MaxLength       =   2
            TabIndex        =   19
            Top             =   2280
            Width           =   615
         End
         Begin MSMask.MaskEdBox masCepCobranca 
            Height          =   300
            Left            =   2175
            TabIndex        =   13
            Top             =   480
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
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
         Begin VB.Label LabelCepCobranca 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "<- Existem cep... clique aqui para escolher..."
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
            Left            =   3360
            TabIndex        =   55
            Top             =   480
            Visible         =   0   'False
            Width           =   4485
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Dia de Faturamento:"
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
            Left            =   90
            TabIndex        =   46
            ToolTipText     =   "Dia de Faturamento"
            Top             =   2640
            Width           =   2040
         End
         Begin VB.Label labCliente 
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
            Index           =   17
            Left            =   1125
            TabIndex        =   45
            ToolTipText     =   "Endereço de cobrança..."
            Top             =   840
            Width           =   1005
         End
         Begin VB.Label labCliente 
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
            Index           =   16
            Left            =   1485
            TabIndex        =   44
            ToolTipText     =   "Bairro do endereço de cobrança..."
            Top             =   1560
            Width           =   645
         End
         Begin VB.Label labCliente 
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
            Index           =   15
            Left            =   1665
            TabIndex        =   43
            ToolTipText     =   "Cep do endereço de cobrança..."
            Top             =   480
            Width           =   465
         End
         Begin VB.Label labCliente 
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
            Index           =   13
            Left            =   1365
            TabIndex        =   42
            ToolTipText     =   "Estado do endereço de cobrança..."
            Top             =   2280
            Width           =   765
         End
         Begin VB.Label labCliente 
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
            Index           =   12
            Left            =   1380
            TabIndex        =   41
            ToolTipText     =   "Cidade do endereço de cobrança..."
            Top             =   1920
            Width           =   750
         End
         Begin VB.Label labCliente 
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
            Index           =   11
            Left            =   8415
            TabIndex        =   40
            ToolTipText     =   "Número do endereço de cobrança..."
            Top             =   840
            Width           =   420
         End
         Begin VB.Label labCliente 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   10
            Left            =   720
            TabIndex        =   39
            ToolTipText     =   "Complemento do endereço de cobranca. (ex: apto, bloco etc...)"
            Top             =   1200
            Width           =   1410
         End
         Begin VB.Label Label1 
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
            Left            =   870
            TabIndex        =   38
            ToolTipText     =   "Observações gerais..."
            Top             =   3000
            Width           =   1260
         End
      End
      Begin VB.Frame FrameCliente 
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
         Height          =   5775
         Index           =   0
         Left            =   120
         TabIndex        =   23
         Top             =   45
         Width           =   11655
         Begin VB.CommandButton Command1 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3720
            Picture         =   "Vendas_Clientes.frx":1FD7
            Style           =   1  'Graphical
            TabIndex        =   91
            Top             =   360
            Width           =   375
         End
         Begin VB.CommandButton butCep 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3120
            Picture         =   "Vendas_Clientes.frx":3CD1
            Style           =   1  'Graphical
            TabIndex        =   89
            Top             =   1800
            Width           =   375
         End
         Begin VB.TextBox txtLoginCadastro 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9465
            MaxLength       =   50
            TabIndex        =   87
            Top             =   5400
            Width           =   2055
         End
         Begin VB.TextBox txtDataCadastro 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   74
            Top             =   5400
            Width           =   1455
         End
         Begin VB.TextBox txtComissao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   10560
            MaxLength       =   50
            TabIndex        =   68
            Top             =   4650
            Width           =   975
         End
         Begin VB.TextBox txtContato 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   60
            TabIndex        =   64
            Top             =   4320
            Width           =   9615
         End
         Begin VB.TextBox txtSite 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8520
            MaxLength       =   50
            TabIndex        =   62
            Top             =   3960
            Width           =   3015
         End
         Begin VB.TextBox txtEmail 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   255
            TabIndex        =   60
            Top             =   3960
            Width           =   5415
         End
         Begin VB.TextBox txtCelular 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8520
            MaxLength       =   50
            TabIndex        =   58
            Top             =   3600
            Width           =   3015
         End
         Begin VB.TextBox txtTelefone 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   57
            Top             =   3600
            Width           =   5415
         End
         Begin SimpleCombo.Combo CboTipoCliente 
            Height          =   315
            Left            =   1920
            TabIndex        =   52
            Top             =   1440
            Width           =   3615
            _ExtentX        =   6376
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
         Begin VB.TextBox txtLimiteCredito 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1935
            MaxLength       =   12
            TabIndex        =   11
            Top             =   3240
            Width           =   1575
         End
         Begin MSMask.MaskEdBox MasCep 
            Height          =   300
            Left            =   1920
            TabIndex        =   4
            Top             =   1800
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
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
         Begin VB.TextBox txtFantasia 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   3
            Top             =   1080
            Width           =   9495
         End
         Begin VB.TextBox txtInscricaoEstadual 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9480
            MaxLength       =   20
            TabIndex        =   1
            Top             =   360
            Width           =   1935
         End
         Begin VB.TextBox txtEstado 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   10680
            MaxLength       =   2
            TabIndex        =   10
            Top             =   2880
            Width           =   735
         End
         Begin VB.TextBox txtCidade 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6480
            MaxLength       =   50
            TabIndex        =   9
            Top             =   2880
            Width           =   3135
         End
         Begin VB.TextBox txtBairro 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   8
            Top             =   2880
            Width           =   3015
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
            Left            =   120
            MaxLength       =   20
            TabIndex        =   33
            Top             =   1440
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtIDClientes 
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
            TabIndex        =   32
            Top             =   1680
            Visible         =   0   'False
            Width           =   360
         End
         Begin VB.TextBox txtObservacao 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   12
            Top             =   5040
            Width           =   9615
         End
         Begin VB.TextBox txtComplemento 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   7
            Top             =   2520
            Width           =   9495
         End
         Begin VB.TextBox txtNro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   10680
            MaxLength       =   10
            TabIndex        =   6
            Top             =   2160
            Width           =   735
         End
         Begin VB.TextBox txtCnpj 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   20
            TabIndex        =   0
            Top             =   360
            Width           =   1815
         End
         Begin VB.TextBox txtNome 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   100
            TabIndex        =   2
            Top             =   720
            Width           =   9495
         End
         Begin VB.TextBox txtEndereco 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1920
            MaxLength       =   100
            TabIndex        =   5
            Top             =   2160
            Width           =   8175
         End
         Begin VB.TextBox txtSituacao 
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
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   1920
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   53
            Top             =   1440
            Visible         =   0   'False
            Width           =   3615
         End
         Begin SimpleCombo.Combo comRepresentante 
            Height          =   315
            Left            =   1920
            TabIndex        =   66
            Top             =   4680
            Width           =   5415
            _ExtentX        =   9551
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
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cadastrado por:"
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
            Left            =   7800
            TabIndex        =   88
            Top             =   5400
            Width           =   1605
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data Cadastro:"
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
            Left            =   375
            TabIndex        =   75
            Top             =   5400
            Width           =   1515
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Comissão:"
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
            Index           =   17
            Left            =   9480
            TabIndex        =   69
            Top             =   4680
            Width           =   1005
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            Caption         =   "Representante:"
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
            Index           =   107
            Left            =   360
            TabIndex        =   67
            Top             =   4680
            Width           =   1530
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contato:"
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
            Left            =   1005
            TabIndex        =   65
            Top             =   4320
            Width           =   885
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Site:"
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
            Left            =   7920
            TabIndex        =   63
            Top             =   3960
            Width           =   480
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "E-Mail:"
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
            Left            =   1200
            TabIndex        =   61
            Top             =   3960
            Width           =   690
         End
         Begin VB.Label Label3 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   7680
            TabIndex        =   59
            Top             =   3600
            Width           =   750
         End
         Begin VB.Label Label2 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   945
            TabIndex        =   56
            Top             =   3600
            Width           =   945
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   7
            Left            =   9810
            TabIndex        =   51
            Top             =   2880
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   5
            Left            =   10200
            TabIndex        =   50
            Top             =   2160
            Width           =   420
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Limite de Crédito:"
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
            Index           =   17
            Left            =   135
            TabIndex        =   49
            Top             =   3240
            Width           =   1755
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo Cliente:"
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
            Left            =   600
            TabIndex        =   48
            Top             =   1440
            Width           =   1260
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Apelido:"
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
            Index           =   32
            Left            =   1005
            TabIndex        =   35
            Top             =   1080
            Width           =   885
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "RG/Inscrição Estadual:"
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
            Left            =   7200
            TabIndex        =   34
            Top             =   360
            Width           =   2250
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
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
            Left            =   630
            TabIndex        =   31
            Top             =   5040
            Width           =   1260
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   6
            Left            =   480
            TabIndex        =   30
            Top             =   2520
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   8
            Left            =   5640
            TabIndex        =   29
            Top             =   2880
            Width           =   750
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   1
            Left            =   720
            TabIndex        =   28
            Top             =   360
            Width           =   1170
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   3
            Left            =   1425
            TabIndex        =   27
            Top             =   1800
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   9
            Left            =   1245
            TabIndex        =   26
            Top             =   2880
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   4
            Left            =   885
            TabIndex        =   25
            Top             =   2160
            Width           =   1005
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   2
            Left            =   1185
            TabIndex        =   24
            Top             =   720
            Width           =   705
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Height          =   915
      Left            =   0
      TabIndex        =   54
      Top             =   0
      Width           =   17040
      _ExtentX        =   30057
      _ExtentY        =   1614
      BackColor       =   14737632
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
      Picture         =   "Vendas_Clientes.frx":59CB
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   11640
      TabIndex        =   90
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
      Picture         =   "Vendas_Clientes.frx":59E7
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Vendas_Clientes.frx":5BD0
      Top             =   7680
      Width           =   5700
   End
End
Attribute VB_Name = "CadastroClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Dim fso As New FileSystemObject
Dim rstClientes As New ADODB.Recordset
Dim rstAnexos As New ADODB.Recordset
Dim cmdAnexos As New ADODB.Command
Dim PathFotoServidor, PathFoto, axCep As String
Dim op
Dim ArquivoAntigo, arquivonovo As String
Public SelecionouFoto As Boolean
Private Sub ExportarCliente()
    Dim Exportar As String
    
    Exportar = Exportar & EmpresaID & ";"
    Exportar = Exportar & txtIDClientes & ";"
    Exportar = Exportar & txtCnpj.Text & ";"
    Exportar = Exportar & txtInscricaoEstadual.Text & ";"
    Exportar = Exportar & txtNome.Text & ";"
    Exportar = Exportar & txtFantasia.Text & ";"
    Exportar = Exportar & MasCep.Text & ";"
    Exportar = Exportar & txtEndereco.Text & ";"
    Exportar = Exportar & txtNro.Text & ";"
    Exportar = Exportar & txtComplemento.Text & ";"
    Exportar = Exportar & txtBairro.Text & ";"
    Exportar = Exportar & txtCidade.Text & ";"
    Exportar = Exportar & txtEstado.Text & ";"
    Exportar = Exportar & txtTelefone.Text & ";"
    Exportar = Exportar & txtCelular.Text & ";"
    Exportar = Exportar & txtEmail.Text & ";"
    Exportar = Exportar & txtSite.Text & ";"
    Exportar = Exportar & txtContato.Text
    
    Dim url, login As String
    url = UrlMobile & "table=tab_clientes&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&cliente[]="
    url = url & Exportar
    
    Dim contentType As String
    contentType = "text/plain;charset=utf-8"
    Dim Obj As MSXML2.XMLHTTP60
    Set Obj = New MSXML2.XMLHTTP60
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    Dim resposta As String
    resposta = Obj.responseText
    'MsgBox resposta
    Exit Sub
Erro:
            MsgBox Err.Description

End Sub

Private Sub STitlePosicaoFinanceira()

         S_Message "Grade do Financeiro"
         With MSHFlexGridPosicaoFinanceira
                    .Clear: .Rows = 2: .Cols = 10: .Row = 0
                    .Col = 0: .Text = "ID": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignRightCenter: .CellFontBold = True
                    .Col = 1: .Text = "Lançto": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignRightCenter: .CellFontBold = True
                    .Col = 2: .Text = "Registro": .ColWidth(2) = 1100: .ColAlignment(2) = flexAlignCenterCenter: .CellFontBold = True
                    .Col = 3: .Text = "Vencimento": .ColWidth(3) = 1100: .ColAlignment(3) = flexAlignCenterCenter: .CellFontBold = True
                    .Col = 4: .Text = "Contrato": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True
                    .Col = 5: .Text = "Valor": .ColWidth(5) = 1000: .ColAlignment(5) = flexAlignRightCenter: .CellFontBold = True
                    .Col = 6: .Text = "Parcial": .ColWidth(6) = 1000: .ColAlignment(6) = flexAlignRightCenter: .CellFontBold = True
                    .Col = 7: .Text = "Saldo": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignRightCenter: .CellFontBold = True
                    .Col = 8: .Text = "Objeto":  .ColWidth(8) = 4970: .ColAlignment(8) = flexAlignLeftCenter: .CellFontBold = True
                    .Col = 9: .ColWidth(9) = 0

                End With
End Sub
Private Sub SGradeFinanceiro(argID As Integer)
        If Trim$(txtIDClientes.Text) <> vbNullString Then
            Dim rstFinanceiroCliente As New ADODB.Recordset
            Dim cmdFinanceiroCliente As New ADODB.Command
            Set cmdFinanceiroCliente.ActiveConnection = CnnConexao
                cmdFinanceiroCliente.CommandText = "SP_ReturnPosicaoFinanceira"
            Set rstFinanceiroCliente = cmdFinanceiroCliente.Execute(, argID, adCmdStoredProc)
            LblTotalEmAberto.Caption = "0,00"
            With rstFinanceiroCliente
                     STitlePosicaoFinanceira
                     If .RecordCount > 0 Then
                        .MoveLast: .MoveFirst
                        Do While Not .EOF
                                MSHFlexGridPosicaoFinanceira.Row = MSHFlexGridPosicaoFinanceira.Rows - 1
                                MSHFlexGridPosicaoFinanceira.Col = 0: MSHFlexGridPosicaoFinanceira.Text = !ID_Financas
                                MSHFlexGridPosicaoFinanceira.Col = 1: MSHFlexGridPosicaoFinanceira.Text = !ID_Financas
                                MSHFlexGridPosicaoFinanceira.Col = 2: MSHFlexGridPosicaoFinanceira.Text = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                MSHFlexGridPosicaoFinanceira.Col = 3: MSHFlexGridPosicaoFinanceira.Text = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                MSHFlexGridPosicaoFinanceira.Col = 4: MSHFlexGridPosicaoFinanceira.Text = IIf(IsNull(!Documento), vbNullString, !Documento)
                                MSHFlexGridPosicaoFinanceira.Col = 5: MSHFlexGridPosicaoFinanceira.Text = Format(IIf(IsNull(!Valor), "0,00", !Valor), cMaskCurrency)
                                MSHFlexGridPosicaoFinanceira.Col = 6: MSHFlexGridPosicaoFinanceira.Text = Format(IIf(IsNull(!ValorParcial), "0,00", !ValorParcial), cMaskCurrency)
                                MSHFlexGridPosicaoFinanceira.Col = 7: MSHFlexGridPosicaoFinanceira.Text = Format(IIf(IsNull(!Saldo), "0,00", !Saldo), cMaskCurrency)
                                MSHFlexGridPosicaoFinanceira.Col = 8: MSHFlexGridPosicaoFinanceira.Text = IIf(IsNull(!Objeto), vbNullString, !Objeto)
                                LblTotalEmAberto.Caption = Format(LblTotalEmAberto.Caption + IIf(IsNull(!Saldo), 0, !Saldo), cMaskCurrency)
                                S_FlexGridColor MSHFlexGridPosicaoFinanceira
                                MSHFlexGridPosicaoFinanceira.AddItem vbNullString
                                .MoveNext
                        Loop
                     End If
                End With
                rstFinanceiroCliente.Close
                Set rstFinanceiroCliente = Nothing
                Set cmdFinanceiroCliente = Nothing
       End If
End Sub

Private Sub SAnexos(argID As Integer)
        If Trim$(txtIDClientes.Text) = vbNullString Then Exit Sub
            
        Set cmdAnexos.ActiveConnection = CnnConexao
            cmdAnexos.CommandText = "SP_ReturnAnexos"
        Set rstAnexos = cmdAnexos.Execute(, argID, adCmdStoredProc)
        With rstAnexos
                  If .RecordCount > 0 Then
                     lblTotalAnexos.Caption = .RecordCount
                     preenche_campos
                  Else
                     lblTotalAnexos.Caption = 0
                  End If
        End With
             'rstAnexos.Close
             'Set rstAnexos = Nothing
             'Set rstAnexos = Nothing
End Sub
Private Sub SCloseAbas(argFlag As Boolean)
        With SSTabClientes
            .TabEnabled(1) = argFlag
            .TabEnabled(2) = argFlag
        End With
        
End Sub

Private Sub SCombos()

        Dim rstCombo As New ADODB.Recordset
        Dim cmdCombo As New ADODB.Command
        
        Let SqlView = "Pesquisa_TipoCliente"
        Set rstCombo = CreateObject("ADODB.RecordSet")
        Set rstCombo.ActiveConnection = CnnConexao
            rstCombo.Open SqlView, , adOpenKeyset, adCmdTable
        With rstCombo
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                CboTipoCliente.DataArray = .GetRows(.RecordCount)
             End If
             .Close
             Set rstCombo = Nothing
         End With

        Set cmdCombo.ActiveConnection = CnnConexao
            cmdCombo.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroRepresentante_Code", "SPVendas_ReturnCadastroRepresentante")
        Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
        With rstCombo
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                comRepresentante.DataArray = .GetRows(.RecordCount)
             End If
             .Close
             Set rstCombo = Nothing
         End With
                            
        S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer

        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next
End Sub

Private Sub SPosicionamento()
          On Error Resume Next
        
          With rstClientes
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

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Clientes"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Clientes"
            .PassVarWhoCheck = "Selecione aqui todos os Clientes"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Cliente"
            .Show
        End With
End Sub

Private Function FCliente(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean

        Let Flag = True

        'SSTabClientes.Tab = aAba
        Select Case aField
'               Case "InscricaoEstadual"
'                    If IniValidationStateRegistration Then
'                       If Trim(txtEstado.Text) <> vbNullString And Trim(txtInscricaoEstadual.Text) <> vbNullString Then
'                          If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
'                             S_ErroBox "Inscrição Estadual não é valida...", _
'                                       "Verifique se o estado e corresponde a inscrição estadual.", _
'                                       "Validação da Inscrição Estadual..."
'                             Flag = False
'                          End If
'                      End If
'                    End If
               Case "Representante"
                    If comRepresentante.id = 0 Then
                       S_ErroBox "O Representante não pode ficar vazio.", _
                                 "Informe um Representante.", _
                                 "Validação de tipos"
                       Flag = False
                    End If
             
               Case "Email"
                     If Trim(txtEmail.Text) <> vbNullString Then
                        If Not Is_Email(txtEmail.Text) Then
                           S_ErroBox "Caracter que compõem o e-mail está incorreto", _
                                     "Foi localizado na sentença do e-mail algum caracter que não corresponde a forma padrão do e-mail.  Verifique a escrita do e-mail.", _
                                     "Validações de Campos"
                           Flag = False
                       End If
                    End If
               Case "DiaFaturamento"
                      txtDiaFaturamento.Text = IIf(Trim(txtDiaFaturamento.Text) = vbNullString, 0, txtDiaFaturamento.Text)
                      If CDbl(txtDiaFaturamento.Text) > 31 Then
                         S_ErroBox "O dia esta fora do padrão de 0 a 31.", _
                                        "Informe somente número no padrão de 0 a 31..", _
                                        "Validações de Campos"
                          Flag = False
                      End If
               Case "Cep"
                    If Trim(MasCep.Text) = "_____-___" Or MasCep.Text = "" Then
                           S_ErroBox "CEP não informado.", _
                                     "Informe o CEP do cliente. Este campo é utilizado nos contratos.", _
                                     "Validação de Campos"
                              Flag = False
                    Else
               
                        If Trim(MasCep.Text) <> "_____-___" Then
                           If Not IsNumeric(F_OnlyNumbers(MasCep.Text)) Then
                              S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                       "Este campo é CEP somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                       "Validação de Campos"
                              Flag = False
                           Else
'                              If IniRegisterResearchCep And Trim(txtEndereco.Text) = vbNullString Then
'                                 Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
'                              End If
                           End If
                        End If
                    End If
               Case "CepCobranca"
                    If Trim(masCepCobranca.Text) <> "_____-___" Then
                       If Not IsNumeric(F_OnlyNumbers(masCepCobranca.Text)) Then
                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                   "Este campo é comCliente somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                   "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep And Trim(txtEnderecoCobranca.Text) = vbNullString Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(masCepCobranca.Text))
                          End If
                       End If
                    End If
               Case "Fantasia"
                    If Trim(txtFantasia.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Fantasia não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Nome não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "Fantasia"
                    If Trim(txtFantasia.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Fantasia não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "Cnpj"
                    If Trim(txtCnpj.Text) = vbNullString Then
                       S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, porisso é importante o seu preenchimento.", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                    If IniValidationCnpj Then
                       If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                          If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                             S_ErroBox "O CPF é invalido", _
                                           "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                           "Validação de Campos - CPF..."
                             Flag = False
                          Else
                              If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left(txtCnpj.Text, 3) + "." + Mid(txtCnpj.Text, 4, 3) + "." + Mid(txtCnpj.Text, 7, 3) + "-" + Right(txtCnpj.Text, 2)
                          End If
                       Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                              S_ErroBox "O CNPJ é invalido", _
                                            "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                            "Validação de Campos"
                              Flag = False
                           Else
                               If Len(txtCnpj.Text) = 14 Then txtCnpj.Text = Left(txtCnpj.Text, 2) + "." + Mid(txtCnpj.Text, 3, 3) + "." + Mid(txtCnpj.Text, 6, 3) + "/" + Mid(txtCnpj.Text, 9, 4) + "-" + Right(txtCnpj.Text, 2)
                           End If
                        End If
                      End If
                Case "Estado"
                    If Trim(txtEstado.Text) <> vbNullString Then
                       Flag = is_States(txtEstado.Text)
                    End If
                Case "EstadoCobranca"
                    If Trim(txtEstadoCobranca.Text) <> vbNullString Then
                       Flag = is_States(txtEstadoCobranca.Text)
                    End If
        End Select

        If Not Flag Then
           Select Case aField
                  Case "Representante": comRepresentante.SetFocus
                  Case "Email": txtEmail.SetFocus
                  Case "InscricaoEstadual": txtInscricaoEstadual.SetFocus
                  Case "DiaFaturamento": txtDiaFaturamento.SetFocus
                  Case "Cep": SSTabClientes.Tab = 0: MasCep.SetFocus
                  Case "CepCobranca": masCepCobranca.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Fantasia": txtFantasia.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
                  Case "Estado": txtEstado.SetFocus
                  Case "EstadoCobranca": txtEstadoCobranca.SetFocus
           End Select
        End If
        FCliente = Flag
End Function

Private Sub SToLastRegister()
        If F_NavigateRegister(rstClientes, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstClientes, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstClientes, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstClientes, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
               .PassVarWhoParameters = "Cadastro_Clientes|ID_Cliente/CNPJ/Fantasia/Nome|ID_Cliente/CNPJ/Apelido/Nome|1|2"
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "Clientes"
               .PassVarWhoSql = "SP_ReturnClientes"
               .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        
        On Error GoTo GoSToExclude

        Dim Flag As Boolean

        If Trim(txtIDClientes.Text) = vbNullString Then
           S_ErroBox "Sem Cliente ativo...", _
                     "Para poder excluir é necessário que o Cliente esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
        End If

        If MsgBox("Deseja realmente Excluir este Cliente ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                    If F_ExcludeRegister("Cadastro_Clientes", txtIDClientes.Text, "Cliente") Then
                       If F_ExcludeInTable("Cadastro_ClientesRepresentante", "ID_Cliente", txtIDClientes.Text) Then
                          S_Message "Representantes Excluidos"
                       End If
                       MsgBox "Exclusão concluída com sucesso...", vbExclamation, "Exclusão de Registro"
                       SToNew
                       rstClientes.Requery
                    Else
                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                    End If

GoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave(argFlag As Boolean)
        On Error GoTo GoSToSave

        Dim AbaAtual As Integer
        Let AbaAtual = SSTabClientes.Tab
        SSTabClientes.Tab = 0
        'If txtPathFoto.Text <> vbNullString Then PathFoto = txtPathFoto.Text
        'PathFotoServidor = IniPathImageArea & Trim(txtNome.Text) & ".JPG"

        S_Message "Consistindo dos dados para gravação..."
                    If Not FCliente("InscricaoEstadual", 0) Then GoTo GoSToSave
                    If Not FCliente("Nome", 0) Then GoTo GoSToSave
                    If Not FCliente("Fantasia", 0) Then GoTo GoSToSave
                    If Not FCliente("Cnpj", 0) Then GoTo GoSToSave
                    If Not FCliente("Cep", 1) Then GoTo GoSToSave
                    If Not FCliente("Estado", 0) Then GoTo GoSToSave
                    If Not FCliente("EstadoCobranca", 1) Then GoTo GoSToSave

                    S_Message "Gravando..."
                            With rstClientes
                                  If .RecordCount > 0 Then .MoveFirst
                                  .Find "Cnpj=" & txtCnpj.Text
                                  If Not .EOF Then
                                       If MsgBox("Cliente já existe. Deseja altera-lo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                  Else
                                        If .RecordCount > 0 Then .MoveFirst
                                        .Find "Cnpj= " & F_OnlyNumbers(txtCnpj.Text)
                                        If Not .EOF Then
                                                If MsgBox("Cliente já existe. Deseja altera-lo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                        Else
                                                If txtIDClientes.Text <> "" Then
                                                   If .RecordCount > 0 Then .MoveFirst
                                                   .Find "ID_Cliente =" & txtIDClientes.Text
                                                   If .EOF Then
                                                       .AddNew
                                                   End If
                                                Else
                                                  .AddNew
                                                End If
                                        End If
                                  End If

                                  !ID_Empresa = EmpresaID
                                  !ID_Situacao = IIf(CboTipoCliente.id = 0, 1, CboTipoCliente.id)
                                  !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                                  !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                                  !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                                  !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                                  !cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                                  !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                                  !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                                  !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                                  !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                                  !Cidade = IIf(txtCidade.Text = vbNullString, Null, txtCidade.Text)
                                  !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                                  !LimiteCredito = CDbl(IIf(Trim(txtLimiteCredito.Text) = vbNullString, "0", txtLimiteCredito.Text))
                                  !Telefone = IIf(Trim(txtTelefone.Text) = vbNullString, Null, txtTelefone.Text)
                                  !Celular = IIf(Trim(txtCelular.Text) = vbNullString, Null, txtCelular.Text)
                                  !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                                  !Contato = IIf(Trim(txtContato.Text) = vbNullString, Null, txtContato.Text)
                                  !Site = IIf(Trim(txtSite.Text) = vbNullString, Null, txtSite.Text)
                                  !ID_Representante = comRepresentante.id
                                  !Comissao = IIf(Trim(txtComissao.Text) = vbNullString, Null, txtComissao.Text)
                                  !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                                   
                                  !CepCobranca = IIf(Trim(masCepCobranca.Text) = vbNullString, Null, masCepCobranca.Text)
                                  !EnderecoCobranca = IIf(Trim(txtEnderecoCobranca.Text) = vbNullString, Null, txtEnderecoCobranca.Text)
                                  !NumeroCobranca = IIf(Trim(txtNumeroCobranca.Text) = vbNullString, Null, txtNumeroCobranca.Text)
                                  !ComplementoCobranca = IIf(Trim(txtComplementoCobranca.Text) = vbNullString, Null, txtComplementoCobranca.Text)
                                  !BairroCobranca = IIf(txtBairroCobranca.Text = vbNullString, Null, txtBairroCobranca.Text)
                                  !CidadeCobranca = IIf(txtCidadeCobranca.Text = vbNullString, Null, txtCidadeCobranca.Text)
                                  !EstadoCobranca = IIf(Trim(txtEstadoCobranca.Text) = vbNullString, Null, txtEstadoCobranca.Text)
                                  !DiaFaturamento = IIf(Trim(txtDiaFaturamento.Text) = vbNullString, Null, txtDiaFaturamento.Text)
                                  !FlagGerarFatura = IIf(cheGerarFatura.Value = 1, True, False)
                                  !ObservacaoCobranca = IIf(Trim(txtObservacaoCobranca.Text) = vbNullString, Null, txtObservacaoCobranca.Text)
                                  !LoginCadastro = IIf(Trim(NomeUsuario) = vbNullString, Null, NomeUsuario)
                                  If IsNull(!DataCadastro) Then
                                      !DataCadastro = IIf(txtDataCadastro.Text = "", Date, txtDataCadastro.Text)
                                  End If
                                  'If txtPathFoto.Text <> "" Then
                                  '     !PathFoto = IIf(PathFotoServidor = vbNullString, Null, PathFotoServidor)
                                  '     On Error Resume Next
                                  '     If Dir(txtPathFoto.Text) <> vbNullString Then
                                  '           fso.CopyFile txtPathFoto.Text, IniPathImageArea & Trim(txtNome.Text) & ".JPG", True
                                  '     End If
                                  'End If
                                  .Update
                                  txtIDClientes.Text = !ID_Cliente
                                  Rem ***
                                  If FlagModuloMObile Then ExportarCliente
                                  
                                  MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
  
                                  If Not argFlag Then
                                     SPosicionamento
                                  Else
                                     SSTabClientes.Tab = 0
                                  End If
                                  SSTabClientes.Tab = 0
                              End With

GoSToSave:
        S_EndOFMessage
End Sub


Private Sub SToNew()
        Dim Controles As Control

        On Error GoTo errGoSToNew

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                            If TypeOf Controles Is Combo Then Controles.id = 0
                        Next
                        PictureAnexo.Picture = LoadPicture("")
                        PathFotoServidor = vbNullString
                        'Image.Picture = LoadPicture()
                        MasCep.Text = cMaskCepText
                        txtComissao.Text = 0
                        CboTipoCliente.id = 1
                        txtSituacao.Text = CboTipoCliente.Text
                        txtDataCadastro.Text = Date
                        txtLoginCadastro.Text = NomeUsuario
                        Me.Caption = VersaoWin
                        S_ShotCutKeyBaseboard rstClientes.AbsolutePosition, rstClientes.RecordCount, Me
                        SSTabClientes.Tab = 0
                        'txtCnpj.SetFocus

errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
         
        On Error GoTo GoSToLoad
        SToNew

        With rstClientes
                If .BOF Or .EOF Then
                   S_ErroBox "Não existem clientes cadastrados...", _
                             "Utilize a opção incluir para cadastro clientes.", _
                             "Navegação em Arquivo..."
                   GoTo GoSToLoad
                End If
                If Not IsNull(!cep) Then
                   axCep = F_OnlyNumbers(!cep)
                   axCep = Left(axCep, 5) & "-" & Right(axCep, 3)
                End If
                S_Message "Carregando do informação do banco de dados..."
                            txtIDClientes.Text = !ID_Cliente
                            CboTipoCliente.id = IIf(IsNull(!ID_Situacao), 0, !ID_Situacao)
                            txtSituacao.Text = CboTipoCliente.Text
                            If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                            If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                            If Not IsNull(!Nome) Then txtNome.Text = !Nome
                            If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                            If Not IsNull(!cep) And !cep <> "_____-___" Then MasCep.Text = axCep    '!cep
                            If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                            If Not IsNull(!numero) Then txtNro.Text = !numero
                            If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                            If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                            If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                            If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                            If Not IsNull(!LimiteCredito) Then txtLimiteCredito.Text = Format(!LimiteCredito, cMaskCurrency)
                            If Not IsNull(!Telefone) Then txtTelefone.Text = !Telefone
                            If Not IsNull(!Celular) Then txtCelular.Text = !Celular
                            If Not IsNull(!email) Then txtEmail.Text = !email
                            If Not IsNull(!Site) Then txtSite.Text = !Site
                            If Not IsNull(!Contato) Then txtContato.Text = !Contato
                            If Not IsNull(!ID_Representante) Then comRepresentante.id = !ID_Representante
                            If Not IsNull(!Comissao) Then txtComissao.Text = !Comissao
                            If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao

                            If Not IsNull(!CepCobranca) Then masCepCobranca.Text = !CepCobranca
                            If Not IsNull(!EnderecoCobranca) Then txtEnderecoCobranca.Text = !EnderecoCobranca
                            If Not IsNull(!NumeroCobranca) Then txtNumeroCobranca.Text = !NumeroCobranca
                            If Not IsNull(!ComplementoCobranca) Then txtComplementoCobranca.Text = !ComplementoCobranca
                            If Not IsNull(!BairroCobranca) Then txtBairroCobranca.Text = !BairroCobranca
                            If Not IsNull(!CidadeCobranca) Then txtCidadeCobranca.Text = !CidadeCobranca
                            If Not IsNull(!EstadoCobranca) Then txtEstadoCobranca.Text = !EstadoCobranca
                            If Not IsNull(!ObservacaoCobranca) Then txtObservacaoCobranca.Text = !ObservacaoCobranca
                            If Not IsNull(!DiaFaturamento) Then txtDiaFaturamento.Text = !DiaFaturamento
                            If Not IsNull(!DataCadastro) Then txtDataCadastro.Text = !DataCadastro
                            If Not IsNull(!LoginCadastro) Then txtLoginCadastro.Text = !LoginCadastro
                            'If Not IsNull(!PathFoto) Then txtPathFoto.Text = !PathFoto
                            
                            'If Not IsNull(!PathFoto) Then
                               'Image.Picture = LoadPicture(!PathFoto)
                            '   If Dir(IniPathImageArea & Trim(txtNome.Text) & ".JPG") <> "" Then
                            '        Image.Picture = LoadPicture(IniPathImageArea & Trim(txtNome.Text) & ".JPG")
                            '   End If
                            'End If
                            'If Image.Picture.Width = 0 Then
                            '      mcroundbuttonFoto.Caption = "Incluir &Foto"
                            'Else
                            '      mcroundbuttonFoto.Caption = "Remove &Foto"
                            'End If
                            SCNPJ
                            SGradeFinanceiro txtIDClientes.Text
                            SAnexos txtIDClientes.Text
                            txtInscricaoEstadual.SetFocus
                    End With

GoSToLoad:
        S_EndOFMessage
End Sub
Private Sub SCNPJ()
        txtCnpj.Text = F_OnlyNumbers(txtCnpj.Text)
        If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then txtCnpj.Text = Left(txtCnpj.Text, 3) + "." + Mid(txtCnpj.Text, 4, 3) + "." + Mid(txtCnpj.Text, 7, 3) + "-" + Right(txtCnpj.Text, 2)
        If Len(F_OnlyNumbers(txtCnpj.Text)) = 14 Then txtCnpj.Text = Left(txtCnpj.Text, 2) + "." + Mid(txtCnpj.Text, 3, 3) + "." + Mid(txtCnpj.Text, 6, 3) + "/" + Mid(txtCnpj.Text, 9, 4) + "-" + Right(txtCnpj.Text, 2)
End Sub
Private Sub butCep_Click()
On Error Resume Next
        If MasCep.Text <> "_____-___" Then
           F_Cep F_OnlyNumbers(MasCep.Text)
           If CEP_Retorno = "1" Then
                If Not IsNull(CEP_Rua) Then txtEndereco.Text = CEP_Logradouro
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

Private Sub cheEndereco_Click()
On Error Resume Next
        If cheEndereco.Value Then
           masCepCobranca.Text = MasCep.Text
           txtEnderecoCobranca.Text = txtEndereco.Text
           txtNumeroCobranca.Text = txtNro.Text
           txtComplementoCobranca.Text = txtComplemento.Text
           txtBairroCobranca.Text = txtBairro.Text
           txtEstadoCobranca.Text = txtEstado.Text
           txtCidadeCobranca.Text = txtCidade.Text
           txtObservacaoCobranca.Text = txtObservacao.Text
           txtDiaFaturamento.SetFocus
        Else
           masCepCobranca.Text = cMaskCepText
           txtEnderecoCobranca.Text = vbNullString
           txtNumeroCobranca.Text = vbNullString
           txtComplementoCobranca.Text = vbNullString
           txtBairroCobranca.Text = vbNullString
           txtEstadoCobranca.Text = vbNullString
           txtCidadeCobranca.Text = vbNullString
           txtObservacaoCobranca.Text = vbNullString
           masCepCobranca.SetFocus
        End If

        S_EndOFMessage
End Sub

Private Sub cheGerarFatura_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtObservacaoCobranca.SetFocus
End Sub

Private Sub CboTipoCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MasCep.SetFocus
End Sub


Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub

Private Sub SConsultarCNPJ()
    On Error GoTo SAI
    Dim Retorno As String
    Dim xMotivo As String
     
    Dim status As String
    Dim restContCad As String
    Dim infCons As String
    Dim auxInfCad As Variant
    Dim respInfCad As String
    Dim infCad As String
    Dim cStat, Motivo As String
    Dim IE As String
    Dim CNPJ As String
    Dim xNome As String
    Dim xLgr As String
    Dim nro As String
    Dim xCpl As String
    Dim xBairro As String
    Dim cMun As String
    Dim cep As String
    Dim UF As String
    UF = IIf(IsNull(txtEstado.Text), EstadoEmpresa, txtEstado.Text)
            
    'retorno = consultarCadastroContribuinte(F_OnlyNumbers(EmpresaCNPJ), UF, F_OnlyNumbers(txtCnpj.Text), "CNPJ")
    Retorno = consultarCadastroContribuinte("32588813000130", "MA", F_OnlyNumbers(txtCnpj.Text), "CNPJ")
    
    status = LerDadosJSON(Retorno, "status", "", "")
    
    If (status = 200) Then
        cStat = LerDadosJSON(Retorno, "retConsCad", "infCons", "cStat")

        If (cStat = "111") Or (cStat = "112") Then
            Motivo = LerDadosJSON(Retorno, "motivo", "", "")
            MsgBox (Motivo)
            auxInfCad = Split(Retorno, """infCad"":[")
            auxInfCad = Split(auxInfCad(1), "]")
            auxInfCad = Split(auxInfCad(0), "},")

            If (UBound(auxInfCad) = 0) Then
                infCad = auxInfCad(0)

                IE = LerDadosJSON(infCad, "IE", "", "")
                CNPJ = LerDadosJSON(infCad, "CNPJ", "", "")
                UF = LerDadosJSON(infCad, "UF", "", "")
                xNome = LerDadosJSON(infCad, "xNome", "", "")
                xLgr = LerDadosJSON(infCad, "ender", "xLgr", "")
                cep = LerDadosJSON(infCad, "ender", "CEP", "")
            
                txtCnpj.Text = CNPJ
                txtInscricaoEstadual.Text = IE
                txtNome.Text = xNome
                txtFantasia.Text = xNome
                txtEndereco.Text = xLgr
                MasCep.Text = cep

            Else
                Dim i As Integer
                For i = 0 To UBound(auxInfCad)
                    infCad = auxInfCad(i)

                    If (i <> UBound(auxInfCad)) Then
                        infCad = infCad & "}"
                    End If

                    IE = LerDadosJSON(infCad, "IE", "", "")
                    CNPJ = LerDadosJSON(infCad, "CNPJ", "", "")
                    UF = LerDadosJSON(infCad, "UF", "", "")
                    xNome = LerDadosJSON(infCad, "xNome", "", "")
                    xLgr = LerDadosJSON(infCad, "ender", "xLgr", "")
                    cep = LerDadosJSON(infCad, "ender", "CEP", "")
                Next
            End If
        End If
        
        If (cStat <> "111") Then
            xMotivo = LerDadosJSON(Retorno, "retConsCad", "infCons", "xMotivo")
            MsgBox (xMotivo)
        End If

        
    End If
     
    If (status <> 200) Then
        Motivo = LerDadosJSON(Retorno, "motivo", "", "")
        MsgBox (xMotivo)
    End If
    
Exit Sub
    
SAI:
    MsgBox (vbNewLine & Err.Description), vbInformation, xMotivo
End Sub


Private Sub Command1_Click()
         'txtObservacao.Text = consultarCadastroContribuinte("32588813000130", "MA", "CNPJ", 1)
         'SConsultarCNPJ
         
         'Exit Sub
         
   On Error GoTo ErroConsultaSefaz
   
        If txtCnpj.Text = "" Then Exit Sub
        If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
           S_ErroBox "Não é possivel fazer consulta de CPF na receita Federal, apenas CNPJ.", "Informe um CNPJ para pesquisa", "Consistência de Dados..."
           txtCnpj.SetFocus
           Exit Sub
        End If
        If Not FCliente("Cnpj", SSTabClientes.Tab) Then Exit Sub
        
        Dim DadosCliente As String
        Dim Dados() As String
        DadosCliente = consultarCadastroContribuinte("32588813000130", IIf(txtEstado.Text <> "", txtEstado.Text, EstadoEmpresa), F_OnlyNumbers(txtCnpj.Text), "CNPJ")
        
        'txtNome.Text = LerDadosJSON(DadosCliente, "xNome", "", "")
        DadosCliente = Replace(DadosCliente, ",", ":")
        DadosCliente = Replace(DadosCliente, """", "")
        Dados = Split(DadosCliente, ":")
        txtNome.Text = Dados(37)
        txtFantasia.Text = Dados(37)
        txtEstado.Text = Dados(29)
        txtInscricaoEstadual.Text = Dados(25)
        MasCep.Mask = vbNullString: MasCep.Text = vbNullString
        If InStr(1, DadosCliente, "xCpl") Then
            MasCep.Text = Left(Dados(61), 8)
        Else
            MasCep.Text = Left(Dados(58), 8)
        End If
        txtEndereco.Text = Dados(48)
        txtComplemento.Text = IIf(InStr(1, DadosCliente, "xCpl"), Dados(53), vbNullString)
        txtNro.Text = Dados(50)
        txtBairro.Text = IIf(InStr(1, DadosCliente, "xCpl"), Dados(55), Dados(52))
        txtCidade.Text = IIf(InStr(1, DadosCliente, "xCpl"), Dados(59), Dados(56))
        S_EndOFMessage
        
        Exit Sub
       
ErroConsultaSefaz:
       S_ErroBox "Erro na consulta ao SEFAZ.", "CNPJ não encontrado, verifique dados digitados", "Consistência de Dados..."
End Sub

Private Sub comRepresentante_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FCliente("Representante", SSTabClientes.Tab) Then txtComissao.SetFocus
        End If
End Sub



Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
            Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "CCL_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "CCL_SEARCH") Then SToSearch
                   Case vbKeyF6: If Shift = 1 And F_Password(IDUsuario, "CCL_EXCLUDE") Then SToExclude
                   Case vbKeyF7: If F_Password(IDUsuario, "CCL_SAVE") Then SToSave False
                   Case vbKeyF8: If F_Password(IDUsuario, "CCL_NEW") Then SToNew
                   Case vbKeyEscape: SToExit
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "CCL_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "CCL_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "CCL_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "CCL_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
            End Select

End Sub

Private Sub Form_Load()
        
        On Error GoTo errGoForm_Load
        S_Message "Acionando Janela de Clientes..."
                  Let VersaoWin = "V1.0.0.5 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Clientes", "Cliente", False, True
                  txtSituacao.BackColor = RGB(192, 223, 239)
                  Show
                  Me.Top = 120
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_SimNao") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabela_Estado") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Cadastro_Clientes " & _
                                       "Where (((Cadastro_Clientes.FlagExclusao)=False) and ((Cadastro_Clientes.ID_Empresa)=" & EmpresaID & ")) " & _
                                       "Order By Cadastro_Clientes.Nome"
                                        
        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstClientes = CreateObject("ADODB.RecordSet")
                  Set rstClientes.ActiveConnection = CnnConexao
                      rstClientes.Open SqlView, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  SSTabClientes.Tab = 0
                  S_ShotCutKeyBaseboard rstClientes.AbsolutePosition, rstClientes.RecordCount, Me
                  SCloseAbas False

        S_Message "Carregar combos"
                  SCombos

                  STitlePosicaoFinanceira
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento

        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "CCL_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "CCL_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "CCL_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "CCL_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "CCL_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "CCL_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "CCL_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "CCL_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "CCL_NEW")
                  SSTabClientes.TabEnabled(2) = F_Password(IDUsuario, "CCL_FINANCEIRO")
        
        
                'Image1.Stretch = True
                ''Data1.Refresh
                If rstClientes.RecordCount = 0 Then
                    'lblcod.Caption = "0"
                    TxtAnexo.Enabled = False
                    TxtAnexo.Text = ""
                    cmdnovo.Enabled = True
                    cmdalterar.Enabled = False
                    cmdexcluir.Enabled = False
                    cmdgravar.Enabled = False
                    cmdcancelar.Enabled = False
                    mcroundbuttonFoto.Enabled = False
                Else
                    rstClientes.MoveLast
                    preenche_campos
                    TxtAnexo.Enabled = False
                    cmdnovo.Enabled = True
                    cmdalterar.Enabled = True
                    cmdexcluir.Enabled = True
                    cmdgravar.Enabled = False
                    cmdcancelar.Enabled = False
                    mcroundbuttonFoto.Enabled = False
                
                End If
                        
        
        txtCnpj.SetFocus
errGoForm_Load:
        S_EndOFMessage
         Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstClientes.Close
        Set rstClientes = Nothing
End Sub
Private Sub masCepCobranca_GotFocus()
        masCepCobranca.SelLength = masCepCobranca.MaxLength
        masCepCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub masCepCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FCliente("CepCobranca", SSTabClientes.Tab) Then txtEnderecoCobranca.SetFocus
        End If
End Sub

Private Sub masCepCobranca_LostFocus()
        masCepCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub MasCep_GotFocus()
        MasCep.SelLength = MasCep.MaxLength
        MasCep.BackColor = IniColorGoFocus
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FCliente("Cep", SSTabClientes.Tab) Then txtEndereco.SetFocus
        End If
End Sub

Private Sub MasCep_LostFocus()
        MasCep.BackColor = IniColorLostFocus
End Sub

'Private Sub mcroundbuttonFoto_Click()
'        If Left(mcroundbuttonFoto.Caption, 1) = "R" Then
'           Image.Picture = LoadPicture()
'           txtPathFoto.Text = vbNullString
'           If Dir(IniPathImageArea & Trim(txtNome.Text) & ".JPG") <> vbNullString Then
'               Kill (IniPathImageArea & Trim(txtNome.Text) & ".JPG")
'           End If
'           mcroundbuttonFoto.Caption = "Incluir &Foto"
'        Else
'            'Procurando caminho dos arquivos de base de dados..."
'            With HBSLoc.diaCaminhos
'                   .DialogTitle = "Indique qual imagem deseja escolher."
'                   .InitDir = App.Path
'                   .FileName = "*.JPG; *.BMP; *.GIF; *.JPEG"
'                   .Action = 2
'
'                    If Not .CancelError Then
'                       txtPathFoto.Text = .FileName
'                       'pbCopiaArquivos.Value = CopiarArquivo(txtPathFoto.Text, IniPathImageArea & Trim(txtNome.Text) & ".JPG")
'                       mcroundbuttonFoto.Caption = "Remove &Foto"
'                    Else
'                       mcroundbuttonFoto.Caption = "Incluir &Foto"
'                    End If
'            End With
'        End If
'End Sub

'Private Sub txtPathFoto_Change()
'         On Error GoTo errorChange
'          If Dir$(txtPathFoto.Text) <> vbNullString And txtPathFoto.Text <> "" Then
'                Image.Stretch = True
'                Image.Picture = LoadPicture(txtPathFoto.Text)
'                'Wpercent = 2 ====> VAI DIVIDIR A IMAGEM PELA METADE MANTENDO AS PROPORÇÕES
'                'Image.Width = 4800 / 1.5
'                'Image.Height = 3600 / 1.5
'          Else
'               Image.Picture = LoadPicture()
'          End If
'errorChange:
'          S_EndOFMessage
'End Sub


Private Sub Timer1_Timer()
   'Exibe imagem continua no pictubox
'   Clipboard.Clear
'   SendMessage mCapHwnd, WM_CAP_GRAB_FRAME, 0, 0
'   SendMessage mCapHwnd, WM_CAP_EDIT_COPY, 0, 0
'   Image.Picture = Clipboard.GetData
'   DoEvents
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        With SSTabClientes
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
        End With
End Sub

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub SSTabClientes_Click(PreviousTab As Integer)
        With SSTabClientes
            Select Case .Tab
                     Case 0
                          mctopbannerTela.BannerCaption = "Cadastro de Clientes"
                          txtCnpj.SetFocus
                     Case 1
                          mctopbannerTela.BannerCaption = "Endereço de Cobrança"
                          masCepCobranca.SetFocus
                     Case 2
                          mctopbannerTela.BannerCaption = "Posição Financeiro do Cliente"
            End Select
        End With

        S_EndOFMessage
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Cliente..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                   If rstClientes.RecordCount > 0 Then rstClientes.MoveFirst
                   rstClientes.Find "ID_Cliente=" & txtAutomatico.Text
                   If Not rstClientes.EOF Then SToLoad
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


Private Sub txtBairroCobranca_GotFocus()
        txtBairroCobranca.SelLength = txtBairroCobranca.MaxLength
        txtBairroCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtBairroCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCidadeCobranca.SetFocus
End Sub

Private Sub txtBairroCobranca_LostFocus()
        txtBairroCobranca.BackColor = IniColorLostFocus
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

Private Sub txtCidadeCobranca_GotFocus()
        txtCidadeCobranca.SelLength = txtCidadeCobranca.MaxLength
        txtCidadeCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtCidadeCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstadoCobranca.SetFocus
End Sub

Private Sub txtCidadeCobranca_LostFocus()
        txtCidadeCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtCnpj_GotFocus()
        txtCnpj.SelLength = txtCnpj.MaxLength
        txtCnpj.BackColor = IniColorGoFocus
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If FCliente("Cnpj", SSTabClientes.Tab) Then txtInscricaoEstadual.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCnpj_LostFocus()
On Error Resume Next
        txtCnpj.BackColor = IniColorLostFocus
        If Len(Trim(txtCnpj.Text)) = 0 Then Exit Sub
        With rstClientes
             SCNPJ
             If .RecordCount > 0 Then .MoveFirst
             .Find "Cnpj=" & txtCnpj.Text
             If Not .EOF Then
                SToLoad
             Else
                If .RecordCount > 0 Then .MoveFirst
                .Find "Cnpj= " & F_OnlyNumbers(txtCnpj.Text)
                If Not .EOF Then
                     SToLoad
                Else
                     SCloseAbas True
                End If
             End If
        End With
        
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

Private Sub txtComplementoCobranca_GotFocus()
        txtComplementoCobranca.SelLength = txtComplementoCobranca.MaxLength
        txtComplementoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtComplementoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairroCobranca.SetFocus
End Sub

Private Sub txtComplementoCobranca_LostFocus()
        txtComplementoCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtContato_GotFocus()
        With txtContato
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContato_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then comRepresentante.SetFocus
End Sub

Private Sub txtContato_LostFocus()
         txtContato.BackColor = IniColorLostFocus
End Sub

Private Sub txtDataCadastro_GotFocus()
          txtDataCadastro.SelLength = txtDataCadastro.MaxLength
          txtDataCadastro.BackColor = IniColorGoFocus
End Sub

Private Sub txtDataCadastro_KeyPress(KeyAscii As Integer)
           If KeyAscii = vbKeyReturn Then
              SSTabClientes.Tab = SSTabClientes.Tab + 1
              comRepresentante.SetFocus
           End If
End Sub

Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            txtSite.SetFocus
        Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub

Private Sub txtEnderecoCobranca_GotFocus()
        txtEnderecoCobranca.SelLength = txtEnderecoCobranca.MaxLength
        txtEnderecoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtEnderecoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNumeroCobranca.SetFocus
End Sub

Private Sub txtEnderecoCobranca_LostFocus()
        txtEnderecoCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstadoCobranca_GotFocus()
        txtEstadoCobranca.SelLength = txtEstadoCobranca.MaxLength
        txtEstadoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtEstadoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FCliente("EstadoCobranca", SSTabClientes.Tab) Then txtDiaFaturamento.SetFocus
        End If
End Sub

Private Sub txtEstadoCobranca_LostFocus()
        txtEstadoCobranca.BackColor = IniColorLostFocus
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
           If FCliente("Estado", SSTabClientes.Tab) Then txtLimiteCredito.SetFocus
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
        If KeyAscii = vbKeyReturn Then CboTipoCliente.SetFocus
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDClientes_Change()
        SCloseAbas (Trim(txtIDClientes.Text) <> vbNullString)
End Sub

Private Sub txtInscricaoestadual_GotFocus()
        txtInscricaoEstadual.SelLength = txtInscricaoEstadual.MaxLength
        txtInscricaoEstadual.BackColor = IniColorGoFocus
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FCliente("InscricaoEstadual", SSTabClientes.Tab) Then txtNome.SetFocus
        End If
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub


Private Sub txtLimiteCredito_GotFocus()
        With txtLimiteCredito
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLimiteCredito_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtLimiteCredito.Text = vbNullString Then txtLimiteCredito.Text = 0
           txtLimiteCredito.Text = Format(txtLimiteCredito.Text, cMaskCurrency)
           txtTelefone.SetFocus
        End If
        
End Sub

Private Sub txtLimiteCredito_LostFocus()
        txtLimiteCredito.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & " " & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FCliente("Nome", SSTabClientes.Tab) Then
              If Trim(txtIDClientes.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstClientes
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Nome='" & txtNome.Text & "'"
                                 If Not .EOF Then
                                    SToLoad
                                 Else
                                    SCloseAbas True
                                 End If
                          End With
                 S_EndOFMessage
              End If
              txtFantasia.SetFocus
           End If
        End If
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
       'If Trim(txtFantasia.Text) = vbNullString Then txtFantasia.Text = Left$(txtNome.Text, InStr(1, txtNome.Text, " "))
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

Private Sub txtNumeroCobranca_GotFocus()
        txtNumeroCobranca.SelLength = txtNumeroCobranca.MaxLength
        txtNumeroCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtNumeroCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtComplementoCobranca.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtNumeroCobranca_LostFocus()
        txtNumeroCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           'SSTabClientes.Tab = 1 'SSTabClientes.Tab + 1
           'masCepCobranca.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacaoCobranca_GotFocus()
        txtObservacaoCobranca.SelLength = txtObservacaoCobranca.MaxLength
        txtObservacaoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacaoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SSTabClientes.Tab = SSTabClientes.Tab + 1
End Sub


Private Sub txtComissao_GotFocus()
        With txtComissao
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtObservacao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtComissao_LostFocus()
        txtComissao.BackColor = IniColorLostFocus
End Sub

Private Sub txtSite_GotFocus()
        With txtSite
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtSite_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtContato.SetFocus
End Sub

Private Sub txtSite_LostFocus()
         txtSite.BackColor = IniColorLostFocus
End Sub

Private Sub txtSituacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCnpj.SetFocus
End Sub

Private Sub txtTelefone_GotFocus()
        With txtTelefone
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelular.SetFocus
End Sub

Private Sub txtTelefone_LostFocus()
        txtTelefone.BackColor = IniColorLostFocus
End Sub

'*****************************************************

Private Sub StoNewAnexo()
        TxtAnexo.Enabled = True
        PictureAnexo.Enabled = True
        cmdnovo.Enabled = False
        cmdalterar.Enabled = False
        cmdexcluir.Enabled = False
        cmdgravar.Enabled = True
        cmdcancelar.Enabled = True
        cmdprimeiro.Enabled = False
        cmdanterior.Enabled = False
        cmdproximo.Enabled = False
        cmdultimo.Enabled = False
End Sub

Function limpa_campos()
         lblcod.Caption = "0"
         TxtAnexo.Text = ""
End Function

Function preenche_campos()

        On Error Resume Next
        With rstAnexos
                If rstAnexos.RecordCount = 0 Then
                    limpa_campos
                Else
                    lblcod.Caption = !ID_Anexo
                    If Not IsNull(!Descricao) Then TxtAnexo.Text = !Descricao
                    If Dir(IniPathImageArea & lblcod.Caption & ".jpg") <> "" Then
                       PictureAnexo.Picture = LoadPicture(IniPathImageArea & lblcod.Caption & ".jpg")
                    Else
                       PictureAnexo.Picture = LoadPicture(IniPathImageArea & "NoImage.jpg")
                    End If
        
                End If
        End With
End Function


Private Sub mcroundbuttonFoto_Click()
On Error Resume Next
        If Right(CommonDialog1.FileName, 3) = "png" Then
                MsgBox "Utilize imagens com extensão JPG. Verifique a extensão do Arquivo"
                CommonDialog1.FileName = ""
                Exit Sub
        End If
        SelecionouFoto = False
        CommonDialog1.ShowOpen
        
        Dim tipoImagem As Picture
        Set tipoImagem = LoadPicture(CommonDialog1.FileName)
        
        PictureAnexo.Picture = tipoImagem
        'Image.Picture = tipoImagem
        If CommonDialog1.FileName = "" Then
           SelecionouFoto = False
           Exit Sub
        Else
            SelecionouFoto = True
            arquivonovo = IniPathImageArea
            arquivonovo = arquivonovo & "\" & Me.CommonDialog1.FileTitle
            ArquivoAntigo = CommonDialog1.FileName
            FileCopy ArquivoAntigo, arquivonovo
        End If
End Sub

Private Sub cmdalterar_Click()
        StoNewAnexo
        op = 2
End Sub

Private Sub cmdanterior_Click()
        preenche_campos
End Sub

Private Sub cmdcancelar_Click()
If op = 1 Then
    preenche_campos
    TxtAnexo.Enabled = False
    mcroundbuttonFoto.Enabled = False
    cmdnovo.Enabled = True
    cmdalterar.Enabled = True
    cmdexcluir.Enabled = True
    cmdgravar.Enabled = False
    cmdcancelar.Enabled = False
    cmdprimeiro.Enabled = True
    cmdanterior.Enabled = True
    cmdproximo.Enabled = True
    cmdultimo.Enabled = True
    
End If

If op = 2 Then
    preenche_campos
    TxtAnexo.Enabled = False
    mcroundbuttonFoto.Enabled = False
    cmdnovo.Enabled = True
    cmdalterar.Enabled = True
    cmdexcluir.Enabled = True
    cmdgravar.Enabled = False
    cmdcancelar.Enabled = False
    cmdprimeiro.Enabled = True
    cmdanterior.Enabled = True
    cmdproximo.Enabled = True
    cmdultimo.Enabled = True
End If
End Sub

Private Sub cmdexcluir_Click()
On Error Resume Next
If MsgBox("Deseje excluir o anexo: " & vbCrLf & Me.lblcod.Caption & " - " & Me.TxtAnexo, vbYesNo + vbQuestion, "Excluir registro...") = vbYes Then
    If rstAnexos.RecordCount = 0 Then
        MsgBox "você não tem nenhum Anexo cadastrado!", vbExclamation, "Aviso"
        TxtAnexo.Enabled = False
        TxtAnexo.Text = ""
        lblcod.Caption = "0"
        mcroundbuttonFoto.Enabled = False
        cmdnovo.Enabled = True
        cmdalterar.Enabled = False
        cmdexcluir.Enabled = False
        cmdgravar.Enabled = False
        cmdcancelar.Enabled = False
    Else
        Kill IniPathImageArea & lblcod.Caption & ".jpg"
        CnnConexao.Execute "Delete * From Cadastro_ClientesAnexos Where ID_Anexo = " & lblcod.Caption
        
        preenche_campos
        TxtAnexo.Enabled = False
        mcroundbuttonFoto.Enabled = False
        cmdnovo.Enabled = True
        cmdalterar.Enabled = True
        cmdexcluir.Enabled = True
        cmdgravar.Enabled = False
        cmdcancelar.Enabled = False
    End If
End If
End Sub

Private Sub cmdgravar_Click()
If op = 1 Then
    If TxtAnexo.Text = "" Then
       MsgBox "Informe a Descrição do Documento. "
       Exit Sub
    End If
    Let SqlView = "Insert Into Cadastro_ClientesAnexos (ID_Empresa, ID_Cliente, Descricao, DataCadastro) " & _
                      "Values " & _
                      "(" & EmpresaID & ", " & txtIDClientes.Text & ", '" & TxtAnexo.Text & "', '" & Date & "')"
    CnnConexao.Execute (SqlView)

    lblcod.Caption = CnnConexao.Execute("Select max(ID_Anexo) From Cadastro_ClientesAnexos")(0).Value
  
    If SelecionouFoto = True Then
       ArquivoAntigo = arquivonovo
       arquivonovo = IniPathImageArea & lblcod.Caption & ".jpg"
       Name ArquivoAntigo As arquivonovo
    End If
    TxtAnexo.Enabled = False
    mcroundbuttonFoto.Enabled = False
    cmdnovo.Enabled = True
    cmdalterar.Enabled = True
    cmdexcluir.Enabled = True
    cmdgravar.Enabled = False
    cmdcancelar.Enabled = False
    cmdprimeiro.Enabled = True
    cmdanterior.Enabled = True
    cmdproximo.Enabled = True
    cmdultimo.Enabled = True
    SAnexos txtIDClientes.Text

Else
    'Data1.Recordset.Edit
        'Data1.Recordset.Fields(0) = lblcod.Caption
        'Data1.Recordset.Fields(1) = TxtAnexo.Text
    'Data1.Recordset.Update
    'Data1.Recordset.MoveLast
     If Dir(IniPathImageArea & lblcod.Caption & ".jpg") <> "" Then
        'kill serve para apagar o arquivo sem mandar para lixeira!
        Kill IniPathImageArea & lblcod.Caption & ".jpg"
        ArquivoAntigo = arquivonovo
        arquivonovo = IniPathImageArea & lblcod.Caption & ".jpg"
        Name ArquivoAntigo As arquivonovo
    Else
        ArquivoAntigo = arquivonovo
        arquivonovo = IniPathImageArea & lblcod.Caption & ".jpg"
        Name ArquivoAntigo As arquivonovo
    End If
    
    TxtAnexo.Enabled = False
    mcroundbuttonFoto.Enabled = False
    cmdnovo.Enabled = True
    cmdalterar.Enabled = True
    cmdexcluir.Enabled = True
    cmdgravar.Enabled = False
    cmdcancelar.Enabled = False
    cmdprimeiro.Enabled = True
    cmdanterior.Enabled = True
    cmdproximo.Enabled = True
    cmdultimo.Enabled = True
End If
End Sub

Private Sub cmdnovo_Click()
    PictureAnexo.Picture = LoadPicture("")
  
    
    TxtAnexo.Enabled = True
    TxtAnexo.Text = ""
    TxtAnexo.SetFocus
    mcroundbuttonFoto.Enabled = True
    cmdnovo.Enabled = False
    cmdalterar.Enabled = False
    cmdexcluir.Enabled = False
    cmdgravar.Enabled = True
    cmdcancelar.Enabled = True
    cmdprimeiro.Enabled = False
    cmdanterior.Enabled = False
    cmdproximo.Enabled = False
    cmdultimo.Enabled = False
    op = 1

End Sub

Private Sub cmdprimeiro_Click()
        If rstAnexos.RecordCount > 0 Then
           rstAnexos.MoveFirst
           preenche_campos
        End If
End Sub

Private Sub cmdproximo_Click()
        rstAnexos.MoveNext
        If rstAnexos.EOF Then
            rstAnexos.MoveFirst
        End If
    
        preenche_campos

End Sub

Private Sub cmdultimo_Click()
       If rstAnexos.RecordCount > 0 Then
           rstAnexos.MoveLast
           preenche_campos
        End If
End Sub




