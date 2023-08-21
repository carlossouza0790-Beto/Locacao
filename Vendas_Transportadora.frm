VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasTransportadora 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Transportadoras"
   ClientHeight    =   8145
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12450
   ForeColor       =   &H00808000&
   Icon            =   "Vendas_Transportadora.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8145
   ScaleWidth      =   12450
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10920
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   35
      Top             =   1200
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   36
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
         Picture         =   "Vendas_Transportadora.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   37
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
         Picture         =   "Vendas_Transportadora.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   38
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
         Picture         =   "Vendas_Transportadora.frx":107B
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   39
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
         Picture         =   "Vendas_Transportadora.frx":1278
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   40
         ToolTipText     =   "Exclusão da Transportadora"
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
         Picture         =   "Vendas_Transportadora.frx":1481
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   41
         ToolTipText     =   "Gravar ou Alterar uma Transportadora"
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
         Picture         =   "Vendas_Transportadora.frx":1668
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   42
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
         Picture         =   "Vendas_Transportadora.frx":17F3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   43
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
         Picture         =   "Vendas_Transportadora.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   44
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
         Picture         =   "Vendas_Transportadora.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   45
         ToolTipText     =   "Sair do cadastro de Transportadoras"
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
         Picture         =   "Vendas_Transportadora.frx":1D73
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.Frame FrameCliente 
      Caption         =   "Transportadoras"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   6375
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   10695
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   2760
         Picture         =   "Vendas_Transportadora.frx":1F67
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   1440
         Width           =   375
      End
      Begin VB.TextBox txtEmail 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1500
         MaxLength       =   50
         TabIndex        =   31
         Top             =   3600
         Width           =   6615
      End
      Begin VB.TextBox txtTelefone 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1500
         MaxLength       =   50
         TabIndex        =   30
         Top             =   2880
         Width           =   6615
      End
      Begin VB.TextBox txtCelular 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1500
         MaxLength       =   50
         TabIndex        =   29
         Top             =   3240
         Width           =   6615
      End
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1515
         MaxLength       =   100
         TabIndex        =   14
         Tag             =   "C"
         Top             =   720
         Width           =   5295
      End
      Begin VB.TextBox txtCnpj 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1515
         MaxLength       =   20
         TabIndex        =   13
         Tag             =   "C"
         Top             =   1080
         Width           =   3015
      End
      Begin VB.TextBox txtInscricaoEstadual 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8040
         MaxLength       =   20
         TabIndex        =   12
         Tag             =   "C"
         Top             =   1080
         Width           =   2535
      End
      Begin VB.TextBox txtFantasia 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8040
         MaxLength       =   40
         TabIndex        =   11
         Tag             =   "C"
         Top             =   720
         Width           =   2535
      End
      Begin VB.TextBox txtIDTransportadora 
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
         Left            =   3960
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   240
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.TextBox txtAutomatico 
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
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   240
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.TextBox txtEndereco 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1515
         MaxLength       =   100
         TabIndex        =   8
         Tag             =   "C"
         Top             =   1800
         Width           =   6615
      End
      Begin VB.TextBox txtNumero 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9315
         MaxLength       =   10
         TabIndex        =   7
         Tag             =   "N"
         Top             =   1800
         Width           =   1095
      End
      Begin VB.TextBox txtComplemento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1515
         MaxLength       =   50
         TabIndex        =   6
         Tag             =   "C"
         Top             =   2160
         Width           =   6615
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1515
         MaxLength       =   255
         TabIndex        =   5
         Tag             =   "C"
         Top             =   3960
         Width           =   9015
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1515
         MaxLength       =   50
         TabIndex        =   4
         Tag             =   "C"
         Top             =   2520
         Width           =   3015
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5475
         MaxLength       =   50
         TabIndex        =   3
         Tag             =   "C"
         Top             =   2520
         Width           =   2655
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9315
         MaxLength       =   2
         TabIndex        =   2
         Tag             =   "C"
         Top             =   2520
         Width           =   855
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   10200
         Picture         =   "Vendas_Transportadora.frx":3C61
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   2520
         Width           =   375
      End
      Begin MSMask.MaskEdBox MasCep 
         Height          =   300
         Left            =   1515
         TabIndex        =   15
         Tag             =   "C"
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
         Caption         =   "E-mail:"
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
         Left            =   720
         TabIndex        =   34
         ToolTipText     =   "Nome completo do cliente"
         Top             =   3600
         Width           =   690
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   0
         Left            =   480
         TabIndex        =   33
         ToolTipText     =   "Nome completo do cliente"
         Top             =   2880
         Width           =   945
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   24
         Left            =   660
         TabIndex        =   32
         ToolTipText     =   "Nome completo do cliente"
         Top             =   3240
         Width           =   750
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
         Left            =   705
         TabIndex        =   27
         Top             =   720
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   1
         Left            =   240
         TabIndex        =   26
         Top             =   1080
         Width           =   1170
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
         Left            =   5760
         TabIndex        =   25
         Top             =   1080
         Width           =   2250
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fantasia:"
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
         Left            =   6945
         TabIndex        =   24
         Top             =   720
         Width           =   1020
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
         Left            =   405
         TabIndex        =   23
         Top             =   1800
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   9
         Left            =   765
         TabIndex        =   22
         Top             =   2520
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   3
         Left            =   945
         TabIndex        =   21
         Top             =   1440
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   8
         Left            =   4665
         TabIndex        =   20
         Top             =   2520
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   6
         Left            =   0
         TabIndex        =   19
         Top             =   2160
         Width           =   1410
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
         Left            =   120
         TabIndex        =   18
         Top             =   3960
         Width           =   1260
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
         Left            =   8790
         TabIndex        =   17
         Top             =   1800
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   7
         Left            =   8445
         TabIndex        =   16
         Top             =   2520
         Width           =   765
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Height          =   915
      Left            =   0
      TabIndex        =   28
      Top             =   0
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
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
      Picture         =   "Vendas_Transportadora.frx":3D10
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10440
      TabIndex        =   47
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
      Picture         =   "Vendas_Transportadora.frx":3D2C
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Vendas_Transportadora.frx":3F15
      Top             =   7560
      Width           =   5700
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   13200
      Y1              =   7440
      Y2              =   7440
   End
End
Attribute VB_Name = "VendasTransportadora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTransportadoras As New ADODB.Recordset

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "TRAN_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "TRAN_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "TRAN_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "TRAN_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "TRAN_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "TRAN_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "TRAN_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "TRAN_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "TRAN_NEW")

End Function
Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstTransportadoras
               '.Requery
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

Private Function FTransportadora(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               
               Case "InscricaoEstadual"
                       If IniValidationStateRegistration Then
                          If Trim(txtEstado.Text) <> vbNullString And Trim(txtInscricaoEstadual.Text) <> vbNullString Then
                             If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
                                S_ErroBox "Inscrição Estadual não é valida...", _
                                              "Foi verificado a Inscrição Estadual e a mesma não é valida.  Embora não valida o sistema não a bloqueará.", _
                                              "Validação da Inscrição Estadual..."
                                Flag = False
                            End If
                        End If
                      End If
               Case "Estado"
                      If Trim(txtEstado.Text) <> vbNullString Then
                         Flag = is_States(txtEstado.Text)
                      End If
                      If IniValidationStateRegistration Then
                         If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
                            S_ErroBox "Inscrição Estadual não é valida...", _
                                          "Foi verificado a Inscrição Estadual e a mesma não é valida.  Embora não valida o sistema não a bloqueará.", _
                                          "Validação da Inscrição Estadual..."
                         End If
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
               Case "Cep"
                    If Trim(MasCep.Text) <> "_____-___" Then
                       If Not IsNumeric(F_OnlyNumbers(MasCep.Text)) Then
                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                    "Este campo é comTransportadora somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                    "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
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
               Case "Cnpj"
                       If Trim(txtCnpj.Text) <> vbNullString Then
                               'Validacao
                               If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                                  If IniValidationCnpj Then
                                     If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                                        S_ErroBox "O CPF é invalido", _
                                                      "Pela conferência dos números que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                                      "Validação de Campos..."
                                        Flag = False
                                     End If
                                  End If
                                  If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left$(txtCnpj.Text, 3) + "." + Mid$(txtCnpj.Text, 4, 3) + "." + Mid$(txtCnpj.Text, 7, 3) + "-" + Right$(txtCnpj.Text, 2)
                               Else
                                  If IniValidationCnpj Then
                                     If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                                             S_ErroBox "O CNPJ é invalido", _
                                                           "Pela conferência dos números que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                                           "Validação de Campos"
                                             Flag = False
                                     End If
                                  End If
                                  If Len(txtCnpj.Text) = 14 Then txtCnpj.Text = Left$(txtCnpj.Text, 2) + "." + Mid$(txtCnpj.Text, 3, 3) + "." + Mid$(txtCnpj.Text, 6, 3) + "/" + Mid$(txtCnpj.Text, 9, 4) + "-" + Right$(txtCnpj.Text, 2)
                            End If
                      End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Email": txtEmail.SetFocus
                  Case "InscricaoEstadual": txtInscricaoEstadual.SetFocus
                  Case "Estado": txtEstado.SetFocus
                  Case "Cep": MasCep.SetFocus
                  Case "Fantasia": txtFantasia.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
           End Select
        End If
        
        FTransportadora = Flag
End Function

Private Sub SToLastRegister()
        F_NavigateRegister rstTransportadoras, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SToNextRegister()
        F_NavigateRegister rstTransportadoras, MOVE_NEXT, Me
        SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        F_NavigateRegister rstTransportadoras, MOVE_PREVIOUS, Me
        SToLoad
End Sub
               
Private Sub SToFirstRegister()
        F_NavigateRegister rstTransportadoras, MOVE_FIRST, Me
        SToLoad
End Sub
               
Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Transportadora"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Transportadoras"
            .PassVarWhoCheck = "Selecione aqui todas as Transportadoras"
            .PassVarWhoSql = "SP_Transportadora"
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Transportadora"
            .Show
        End With
End Sub


Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Cadastro_Transportadoras|ID_Transportadora/Nome|ID_Transportadora/Nome|1"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
      
        On Error GoTo errGoSToExclude

        If Trim(txtIDTransportadora.Text) = vbNullString Then
           S_ErroBox "Sem Transportadora ativa...", _
                     "Para poder excluir é necessário que o Transportadora esteja ativa em tela.", _
                     "Exclusão cancelada..."
           Exit Sub
        End If
                    
       
        If MsgBox("Deseja realmente Excluir esta Transportadora ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
           "Pedido de Exclusão...") = vbNo Then GoTo errGoSToExclude
                        
        S_Message "Excluindo registro..."
                  
             If F_ExcludeRegister("Cadastro_Transportadoras", txtIDTransportadora.Text, "Transportadora") Then
                MsgBox "Exclusão da Transportadora concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                rstTransportadoras.Requery
                SPosicionamento
             Else
                MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
             End If
        
 
errGoSToExclude:
        S_EndOFMessage
End Sub


Private Sub SToSave()
       On Error GoTo GoSToSave

        Dim IDTransportadora As Integer
        Dim FlagAll As Boolean
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FTransportadora("InscricaoEstadual") Then GoTo GoSToSave
                If Not FTransportadora("Estado") Then GoTo GoSToSave
                If Not FTransportadora("Email") Then GoTo GoSToSave
                If Not FTransportadora("Fantasia") Then GoTo GoSToSave
                If Not FTransportadora("Nome") Then GoTo GoSToSave
                If Not FTransportadora("Cnpj") Then GoTo GoSToSave
                   
        S_Message "Gravando Transportadora..."
                With rstTransportadoras
                     If Trim(txtIDTransportadora.Text) = vbNullString Then
                        .AddNew
                     Else
                        If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_Transportadora=" & txtIDTransportadora.Text
                           If Not .EOF Then
                              If MsgBox("Deseja alterar a Transportadora?", _
                                 vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                 "Pedido de Alteração...") = vbNo Then
                                 GoTo GoSToSave
                              End If
                           End If
                      End If
                        
                      !ID_Empresa = EmpresaID
                      !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                      !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                      !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                      !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                      !cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                      !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                      !numero = IIf(Trim(txtNumero.Text) = vbNullString, Null, txtNumero.Text)
                      !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                      !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                      !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
                      !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                      !Telefone = IIf(Trim(txtTelefone.Text) = vbNullString, Null, txtTelefone.Text)
                      !Celular = IIf(Trim(txtCelular.Text) = vbNullString, Null, txtCelular.Text)
                      !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                      !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                      If IsNull(!DataCadastro) Then !DataCadastro = Date
                      .Update
                      
                      txtIDTransportadora.Text = !ID_Transportadora
                      
                End With
                
                        
        MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
        SPosicionamento
                        
GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        On Error GoTo errGoSToNew
        S_Message "Limpando campos para novas entradas..."
         Dim Controles As Control
    
         For Each Controles In Me.Controls
             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
             If TypeOf Controles Is ActiveDate Then Controles.Text = vbNullString
         Next
         MasCep.Mask = vbNullString: MasCep.Text = vbNullString: MasCep.Mask = cMaskCep
         txtNome.SetFocus
         S_ShotCutKeyBaseboard rstTransportadoras.AbsolutePosition, rstTransportadoras.RecordCount, Me
                        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        On Error GoTo errGoSToLoad

        SToNew
                    
        With rstTransportadoras
               If .BOF Then GoTo errGoSToLoad
               If .EOF Then GoTo errGoSToLoad
               
               S_Message "Carregando do informação do TRANo de dados..."
                        txtIDTransportadora.Text = !ID_Transportadora
                        If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                        If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                        If Not IsNull(!Nome) Then txtNome.Text = !Nome
                        If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                        If Not IsNull(!cep) Then MasCep.Mask = vbNullString: MasCep.Text = !cep
                        If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                        If Not IsNull(!numero) Then txtNumero.Text = !numero
                        If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                        If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                        If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                        If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                        If Not IsNull(!Telefone) Then txtTelefone.Text = !Telefone
                        If Not IsNull(!Celular) Then txtCelular.Text = !Celular
                        If Not IsNull(!email) Then txtEmail.Text = !email
                        If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
        End With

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

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                 Case vbKeyF4: If F_Password(IDUsuario, "TRAN_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "TRAN_SEARCH") Then SToSearch
                   Case vbKeyF6: If Shift = 1 And F_Password(IDUsuario, "TRAN_EXCLUDE") Then SToExclude
                   Case vbKeyF7: If F_Password(IDUsuario, "TRAN_SAVE") Then SToSave
                   Case vbKeyF8: If F_Password(IDUsuario, "TRAN_NEW") Then SToNew
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "TRAN_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "TRAN_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "TRAN_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "TRAN_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Janela de Transportadoras..."
                  Let VersaoWin = "V1.0.0.0 - Cadastro de Transportadoras"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Transportadoras", "Transportadoras", False, False
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Transportadoras") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Cadastro_Transportadoras " & _
                                "Where ((Cadastro_Transportadoras.FlagExclusao)=False) " & _
                                "Order By Cadastro_Transportadoras.Nome"
                                       
        S_Message "Abrindo o arquivo de Transportadoras..."
                  Set rstTransportadoras = CreateObject("ADODB.RecordSet")
                  Set rstTransportadoras.ActiveConnection = CnnConexao
                      rstTransportadoras.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstTransportadoras.AbsolutePosition, rstTransportadoras.RecordCount, Me
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  S_Senha
                  txtNome.SetFocus
     
errGoForm_Load:
           S_EndOFMessage
           Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no TRANo de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstTransportadoras.Close
        Set rstTransportadoras = Nothing
End Sub

Private Sub MasCep_GotFocus()
        With MasCep
            .SelLength = MasCep.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEndereco.SetFocus
End Sub

Private Sub MasCep_LostFocus()
        MasCep.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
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

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Transportadora..."
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstTransportadoras
                  If .RecordCount > 0 Then .MoveFirst
                  .Find "ID_Transportadora=" & txtAutomatico.Text
                  If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub

Private Sub txtBairro_GotFocus()
        With txtBairro
            .SelLength = txtBairro.MaxLength
            .BackColor = IniColorGoFocus
        End With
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

Private Sub txtCnpj_GotFocus()
        With txtCnpj
             .SelLength = txtCnpj.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Trim(txtCnpj.Text) <> vbNullString Then
                    If FTransportadora("Cnpj") Then
                       With rstTransportadoras
                              If .RecordCount > 0 Then .MoveFirst
                              .Find "Cnpj=" & txtCnpj.Text
                              If Not .EOF Then
                                 SToLoad
                              End If
                       End With
                       txtInscricaoEstadual.SetFocus
                    End If
           Else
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
        With txtComplemento
            .SelLength = txtComplemento.MaxLength
            .BackColor = IniColorGoFocus
        End With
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
           If FTransportadora("Email") Then txtObservacao.SetFocus
        Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub


Private Sub txtEndereco_GotFocus()
        With txtEndereco
             .SelLength = txtEndereco.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNumero.SetFocus
End Sub

Private Sub txtEndereco_LostFocus()
        txtEndereco.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstado_GotFocus()
        With txtEstado
            .SelLength = txtEstado.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FTransportadora("Estado") Then txtTelefone.SetFocus
        End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtFantasia_GotFocus()
        With txtFantasia
            .SelLength = txtFantasia.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtFantasia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCnpj.SetFocus
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtInscricaoestadual_GotFocus()
        With txtInscricaoEstadual
              .SelLength = txtInscricaoEstadual.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FTransportadora("InscricaoEstadual") Then MasCep.SetFocus
        End If
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & " - " & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        With txtNome
             .SelLength = txtNome.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FTransportadora("Nome") Then
              If Trim(txtIDTransportadora.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstTransportadoras
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Nome='" & txtNome.Text & "'"
                                 If Not .EOF Then
                                    SToLoad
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
        If Trim(txtFantasia.Text) = vbNullString Then txtFantasia.Text = Left$(txtNome.Text, InStr(1, txtNome.Text, " "))
End Sub

Private Sub txtNumero_GotFocus()
        With txtNumero
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtComplemento.SetFocus
End Sub

Private Sub txtNumero_LostFocus()
        txtNumero.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        With txtObservacao
            .SelLength = txtObservacao.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefone_GotFocus()
        txtTelefone.SelLength = txtTelefone.MaxLength
        txtTelefone.BackColor = IniColorGoFocus
End Sub

Private Sub txtTelefone_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelular.SetFocus
End Sub

Private Sub txtTelefone_LostFocus()
         txtTelefone.BackColor = IniColorLostFocus
End Sub

