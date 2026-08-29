VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FaturamentoNotasFiscais 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Nota Fiscal"
   ClientHeight    =   8250
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14460
   Icon            =   "Eventos_NotasFiscais.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8250
   ScaleWidth      =   14460
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameNFErro 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6255
      Left            =   1080
      TabIndex        =   85
      Top             =   7920
      Visible         =   0   'False
      Width           =   11535
      Begin VB.Timer TimerLancamentoNaoEfetuado 
         Interval        =   500
         Left            =   0
         Top             =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1335
         Index           =   10
         Left            =   5280
         TabIndex        =   86
         ToolTipText     =   "Sair "
         Top             =   2880
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   2355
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
         Picture         =   "Eventos_NotasFiscais.frx":08CA
         BackColor       =   14215660
      End
      Begin VB.Label Label3 
         Caption         =   "CONFIRA O CADASTRO DO CLIENTE E PRODUTOS"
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
         Left            =   3600
         TabIndex        =   89
         Top             =   1560
         Width           =   7815
      End
      Begin VB.Label Label2 
         Caption         =   "HÁ DADOS EM BRANCO."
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
         Left            =   5760
         TabIndex        =   88
         Top             =   840
         Width           =   4455
      End
      Begin VB.Image Image2 
         Height          =   3375
         Left            =   120
         Picture         =   "Eventos_NotasFiscais.frx":0A29
         Top             =   720
         Width           =   3375
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "ERRO AO GERAR ARQUIVO PARA NOTA ELETRÔNICA"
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
         Left            =   3240
         TabIndex        =   87
         Top             =   360
         Width           =   8175
      End
   End
   Begin VB.Frame FrameFaturamento 
      Caption         =   "Faturamento"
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
      Height          =   8175
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   12735
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   360
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   79
         Top             =   1750
         Width           =   9135
      End
      Begin VB.TextBox txtSubContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   3840
         MaxLength       =   20
         TabIndex        =   77
         ToolTipText     =   "Versão do Contrato"
         Top             =   960
         Width           =   375
      End
      Begin TabDlg.SSTab SSTabNotasFiscais 
         Height          =   2775
         Left            =   120
         TabIndex        =   62
         Top             =   4920
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   4895
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         ForeColor       =   16711680
         TabCaption(0)   =   "Equipamentos/Acessórios"
         TabPicture(0)   =   "Eventos_NotasFiscais.frx":344B
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "MSHFlexGrid"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Financeiro"
         TabPicture(1)   =   "Eventos_NotasFiscais.frx":3467
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame2"
         Tab(1).ControlCount=   1
         Begin VB.Frame Frame2 
            Caption         =   "Parcelamento da Nota Fiscal"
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
            Height          =   2175
            Left            =   -74760
            TabIndex        =   64
            Top             =   480
            Width           =   11175
            Begin VB.TextBox TxtValor1 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1200
               MaxLength       =   12
               TabIndex        =   68
               Top             =   360
               Width           =   1455
            End
            Begin VB.TextBox TxtValor4 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   6840
               MaxLength       =   12
               TabIndex        =   67
               Top             =   720
               Width           =   1455
            End
            Begin VB.TextBox TxtValor2 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   6840
               MaxLength       =   12
               TabIndex        =   66
               Top             =   360
               Width           =   1455
            End
            Begin VB.TextBox TxtValor3 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1200
               MaxLength       =   12
               TabIndex        =   65
               Top             =   720
               Width           =   1455
            End
            Begin rdActiveDate.ActiveDate ActDataVencimento1 
               Height          =   315
               Left            =   3840
               TabIndex        =   81
               Top             =   360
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
            Begin rdActiveDate.ActiveDate ActDataVencimento2 
               Height          =   315
               Left            =   9360
               TabIndex        =   82
               Top             =   360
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
            Begin rdActiveDate.ActiveDate ActDataVencimento4 
               Height          =   315
               Left            =   9360
               TabIndex        =   83
               Top             =   720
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
            Begin rdActiveDate.ActiveDate ActDataVencimento3 
               Height          =   315
               Left            =   3840
               TabIndex        =   84
               Top             =   720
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
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "1- Vlr. R$ : "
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
               Left            =   240
               TabIndex        =   76
               Top             =   360
               Width           =   930
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "3- Vlr. R$ : "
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
               Left            =   240
               TabIndex        =   75
               Top             =   720
               Width           =   930
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Vencto. 1 :"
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
               Left            =   2880
               TabIndex        =   74
               Top             =   360
               Width           =   915
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "2- Vlr. R$ : "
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
               Left            =   5880
               TabIndex        =   73
               Top             =   360
               Width           =   930
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "4- Vlr. R$ : "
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
               Left            =   5880
               TabIndex        =   72
               Top             =   720
               Width           =   930
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Vencto. 3 :"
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
               Left            =   2880
               TabIndex        =   71
               Top             =   720
               Width           =   915
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Vencto. 2 :"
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
               Left            =   8400
               TabIndex        =   70
               Top             =   360
               Width           =   915
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Vencto. 4 :"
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
               Index           =   20
               Left            =   8400
               TabIndex        =   69
               Top             =   720
               Width           =   915
            End
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
            Height          =   2295
            Left            =   0
            TabIndex        =   63
            ToolTipText     =   "Clique 2 vezes para excluir os itens  que não serão faturados."
            Top             =   360
            Width           =   12420
            _ExtentX        =   21908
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
      End
      Begin VB.TextBox TxtID_cliente 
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
         Left            =   0
         MaxLength       =   20
         TabIndex        =   33
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox TxtNomeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   360
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   1320
         Width           =   9135
      End
      Begin VB.TextBox TxtEspecie 
         Height          =   315
         Left            =   5880
         MaxLength       =   10
         TabIndex        =   31
         Top             =   3600
         Width           =   1455
      End
      Begin VB.TextBox TxtPesoBruto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5880
         MaxLength       =   10
         TabIndex        =   30
         Top             =   3960
         Width           =   1455
      End
      Begin VB.TextBox TxtQuantidade 
         Height          =   315
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   29
         Top             =   3600
         Width           =   1455
      End
      Begin VB.TextBox TxtSeuPedido 
         Height          =   315
         Left            =   2280
         MaxLength       =   12
         TabIndex        =   28
         Top             =   3960
         Width           =   1455
      End
      Begin VB.TextBox TxtPlacaVeiculo 
         Height          =   315
         Left            =   9960
         MaxLength       =   8
         TabIndex        =   27
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Frame Frame1 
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
         Left            =   8280
         TabIndex        =   24
         Top             =   4200
         Width           =   3135
         Begin VB.OptionButton OptFrete 
            Caption         =   "Destinatário"
            ForeColor       =   &H00800000&
            Height          =   315
            Index           =   0
            Left            =   120
            TabIndex        =   26
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton OptFrete 
            Caption         =   "Emitente"
            ForeColor       =   &H00800000&
            Height          =   255
            Index           =   1
            Left            =   1920
            TabIndex        =   25
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.TextBox TxtNotaFiscal 
         Alignment       =   1  'Right Justify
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
         Height          =   315
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   240
         Width           =   1455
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
         Left            =   0
         MaxLength       =   20
         TabIndex        =   22
         Top             =   240
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox TxtValorFrete 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   21
         Top             =   3240
         Width           =   1455
      End
      Begin VB.TextBox TxtValorSeguro 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5880
         MaxLength       =   10
         TabIndex        =   20
         Top             =   3240
         Width           =   1455
      End
      Begin VB.TextBox TxtOutrasDespesas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9960
         MaxLength       =   10
         TabIndex        =   19
         Top             =   3240
         Width           =   1455
      End
      Begin VB.TextBox TxtMarca 
         Height          =   315
         Left            =   9960
         MaxLength       =   10
         TabIndex        =   18
         Top             =   3600
         Width           =   1455
      End
      Begin VB.TextBox TxtBaseICMS 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         MaxLength       =   12
         TabIndex        =   17
         Top             =   2880
         Width           =   1455
      End
      Begin VB.TextBox TxtValorIcms 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5880
         MaxLength       =   12
         TabIndex        =   16
         Top             =   2880
         Width           =   1455
      End
      Begin VB.TextBox TxtContrato 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   15
         Top             =   960
         Width           =   1455
      End
      Begin VB.TextBox TxtPesoLiquido 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9960
         MaxLength       =   10
         TabIndex        =   14
         Top             =   3960
         Width           =   1455
      End
      Begin VB.TextBox TxtEntrega 
         Height          =   315
         Left            =   2280
         MaxLength       =   80
         TabIndex        =   13
         Top             =   4320
         Width           =   5895
      End
      Begin VB.TextBox TxtTotalNota 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   10080
         MaxLength       =   10
         TabIndex        =   12
         Top             =   7800
         Width           =   1455
      End
      Begin rdActiveDate.ActiveDate ActDataSaida 
         Height          =   315
         Left            =   9750
         TabIndex        =   34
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
      Begin SimpleCombo.Combo CboTransportadoras 
         Height          =   315
         Left            =   2280
         TabIndex        =   35
         Top             =   2520
         Width           =   9135
         _ExtentX        =   16113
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
      Begin SimpleCombo.Combo CboNaturezaOperacao 
         Height          =   315
         Left            =   2280
         TabIndex        =   36
         Top             =   2160
         Width           =   9135
         _ExtentX        =   16113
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
      Begin rdActiveDate.ActiveDate actDataEmissao 
         Height          =   315
         Left            =   2280
         TabIndex        =   37
         Top             =   600
         Width           =   1455
         _ExtentX        =   2566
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
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Ciente:"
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
         Index           =   35
         Left            =   1560
         TabIndex        =   80
         Top             =   1380
         Width           =   615
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         Left            =   1680
         TabIndex        =   78
         Top             =   1800
         Width           =   495
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Peso Bruto:"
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
         Left            =   4800
         TabIndex        =   58
         Top             =   3960
         Width           =   1035
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Espécie : "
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
         Left            =   4680
         TabIndex        =   57
         Top             =   3600
         Width           =   885
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Quantidade :"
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
         Left            =   1005
         TabIndex        =   56
         Top             =   3600
         Width           =   1140
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Seu Pedido :"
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
         Left            =   990
         TabIndex        =   55
         Top             =   3960
         Width           =   1155
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         Index           =   4
         Left            =   1320
         TabIndex        =   54
         Top             =   960
         Width           =   795
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data de Saida :"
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
         Left            =   8280
         TabIndex        =   53
         Top             =   600
         Width           =   1395
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Placa do Veículo :"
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
         Left            =   8205
         TabIndex        =   52
         Top             =   2880
         Width           =   1620
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Natureza :"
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
         Left            =   1245
         TabIndex        =   51
         Top             =   2160
         Width           =   900
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data de Emissão:"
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
         Left            =   540
         TabIndex        =   50
         Top             =   600
         Width           =   1605
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Nota Fiscal :"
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
         Left            =   1035
         TabIndex        =   49
         Top             =   240
         Width           =   1110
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
         Index           =   9
         Left            =   690
         TabIndex        =   48
         Top             =   2520
         Width           =   1455
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Marca : "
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
         Left            =   9240
         TabIndex        =   47
         Top             =   3600
         Width           =   705
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Vlr. Frete :"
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
         Left            =   1260
         TabIndex        =   46
         Top             =   3240
         Width           =   885
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Vlr. Seguro :"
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
         Index           =   27
         Left            =   4680
         TabIndex        =   45
         Top             =   3240
         Width           =   1080
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Despesas :"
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
         Left            =   8280
         TabIndex        =   44
         Top             =   3240
         Width           =   1665
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Entrega:"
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
         Left            =   1395
         TabIndex        =   43
         Top             =   4320
         Width           =   750
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Base ICMS :"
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
         Left            =   1050
         TabIndex        =   42
         Top             =   2880
         Width           =   1095
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor ICMS :"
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
         Left            =   4680
         TabIndex        =   41
         Top             =   2880
         Width           =   1095
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Peso Liq.:"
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
         Left            =   8880
         TabIndex        =   40
         Top             =   3960
         Width           =   885
      End
      Begin VB.Label TxtStatus 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "NOTA CANCELADA"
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
         Height          =   315
         Left            =   5520
         TabIndex        =   39
         Top             =   240
         Visible         =   0   'False
         Width           =   1845
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Total da Nota:"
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
         Left            =   8640
         TabIndex        =   38
         Top             =   7800
         Width           =   1275
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6255
      Left            =   12840
      ScaleHeight     =   6255
      ScaleWidth      =   2055
      TabIndex        =   0
      Top             =   120
      Width           =   2055
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   1
         ToolTipText     =   "Relatórios"
         Top             =   1320
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Relatório"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_NotasFiscais.frx":3483
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   2
         ToolTipText     =   "Pesquisa"
         Top             =   2160
         Width           =   1575
         _ExtentX        =   2778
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
         Picture         =   "Eventos_NotasFiscais.frx":518D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Exclusão de Nota Fiscal."
         Top             =   3000
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Excluir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_NotasFiscais.frx":5FDF
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Gravar ou Alterar uma Nota Fiscal"
         Top             =   3840
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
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
         Picture         =   "Eventos_NotasFiscais.frx":62F9
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Incluir uma nova Nota Fiscal"
         Top             =   4680
         Width           =   1575
         _ExtentX        =   2778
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
         Picture         =   "Eventos_NotasFiscais.frx":674B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Sair do Lançamento de Notas Fiscais."
         Top             =   5520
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
         Picture         =   "Eventos_NotasFiscais.frx":702D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   990
         TabIndex        =   7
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
         Picture         =   "Eventos_NotasFiscais.frx":718C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   8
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
         Picture         =   "Eventos_NotasFiscais.frx":7DDE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   9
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
         Picture         =   "Eventos_NotasFiscais.frx":8A30
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   10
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
         Picture         =   "Eventos_NotasFiscais.frx":9682
         BackColor       =   14215660
      End
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   12840
      TabIndex        =   61
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7560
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
   Begin VB.Label LabelEstoque 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H8000000B&
      BackStyle       =   0  'Transparent
      Caption         =   "Espécie : "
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
      Left            =   6360
      TabIndex        =   60
      Top             =   5280
      Width           =   885
   End
   Begin VB.Label LabelEstoque 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H8000000B&
      BackStyle       =   0  'Transparent
      Caption         =   "Quantidade :"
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
      Left            =   960
      TabIndex        =   59
      Top             =   3720
      Width           =   1140
   End
End
Attribute VB_Name = "FaturamentoNotasFiscais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstNotas As New ADODB.Recordset
Dim rstNotasItens As New ADODB.Recordset
Dim rstViewPedidos As New ADODB.Recordset
Dim Cmd As New ADODB.Command
Dim SqlViewNotas As String
Dim SqlViewNotasItens As String
Dim ExtensoOne As String
Dim ExtensoTwo As String
Dim lSave As Boolean
Dim FlagEstoque As Boolean
Dim lparcelas As Integer
Dim CountLine As Integer
Dim LiMensagensID As ListItem
Dim VersaoWin  As String
Dim TotalPedido As Double
Dim TotalIPI As Double
Dim VendaDePecas As Boolean
Dim IDPedido As Long
Dim txtTelefones As String
Dim axCFOP As String
Dim axCreditoICMS As Double
Dim TextoCredito As String
Dim IDNota As Long
Dim IDCliente As Long
Dim IDObra As Long
Dim vrtIDOrcamento As Long
Dim CaminhoNFe As String


Private Sub STitle()

                  With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 11: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 4000: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patr.": .ColWidth(3) = 700: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Unid.": .ColWidth(4) = 600: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "CST": .ColWidth(5) = 600: .ColAlignment(5) = flexAlignLeftCenter
                       .Col = 6: .Text = "NCM": .ColWidth(6) = 1000: .ColAlignment(6) = flexAlignLeftCenter
                       .Col = 7: .Text = "Aliq. IBPT": .ColWidth(7) = 1100: .ColAlignment(7) = flexAlignRightCenter
                       .Col = 8: .Text = "Qtde": .ColWidth(8) = 600: .ColAlignment(8) = flexAlignRightCenter
                       .Col = 9: .Text = "Valor": .ColWidth(9) = 1000: .ColAlignment(9) = flexAlignRightCenter
                       .Col = 10: .Text = "Total": .ColWidth(10) = 1000: .ColAlignment(10) = flexAlignRightCenter
                       .Row = 1: .Col = 2
                   End With
End Sub
Private Sub SCalculoNota()
          Dim pContadorLoop As Currency

          txtTotalNota.Text = "0,00"
          With MSHFlexGrid
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 10) <> "" Then txtTotalNota.Text = CDbl(txtTotalNota.Text) + CDbl(.TextMatrix(pContadorLoop, 10))
                Next
          End With
          txtTotalNota.Text = Format(txtTotalNota.Text, cMaskCurrency)
          TxtValor1.Text = Format(txtTotalNota.Text, cMaskCurrency)
          S_EndOFMessage
End Sub

Private Function FNotas(argFields As String)
        Dim Flag As Boolean
        Let Flag = True
        Dim SimplesRemessa As Boolean

        Select Case argFields
               Case "CaminhoNFe"
                    If Dir$(CaminhoNFe) = "" Then
                        S_ErroBox " A pasta para gerar o arquivo de transmissão não foi encontrada nesta maquina.", _
                                  "Entrar em contato com o Suporte Tecnico.", _
                                  "Validação de dados."
                       Flag = False
                    End If
               Case "Data"
                    If actDataEmissao.Text = vbNullString Then
                       S_ErroBox "Não foi informado a data da requisição.", _
                                 "É necessário informar a data da requisição.", _
                                 "Validação de dados."
                       Flag = False
                    End If
               Case "DataVencimento"
                    SimplesRemessa = InStr(1, CboNaturezaOperacao.Text, "REMESSA")  'retornará 10

                    If ActDataVencimento1.Text = vbNullString And CDbl(TxtValor1.Text) > 0 And Not SimplesRemessa Then
                       S_ErroBox "Não foi informado a data de Vencimento da Nota.", _
                                 "É necessário informar pelo menos uma data de Vencimento.", _
                                 "Validação de dados."
                       Flag = False
                    End If
     
               Case "Contrato"
                    If TxtContrato.Text = vbNullString Then
                       S_ErroBox "Contrato não informado.", _
                                 "Informe o Pedido.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
               Case "NaturezaOperacao"
                    If CboNaturezaOperacao.ID = 0 Then
                       S_ErroBox "Natureza de Operação não informada.", _
                                 "Informe a Natureza de Operação.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
                    If axCFOP = vbNullString Then
                       S_ErroBox "CFOP não informada. Escolha uma natureza de operação e de ENTER.", _
                                 "Informe a Natureza de Operação.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
        End Select

        If Not Flag Then
            Select Case argFields
                   Case "Data": actDataEmissao.SetFocus
                   Case "Pedido": TxtContrato.SetFocus
                   Case "NaturezaOperacao": CboNaturezaOperacao.SetFocus
                   Case "DataVencimento": SSTabNotasFiscais.Tab = 1: ActDataVencimento1.SetFocus
            End Select
        End If

        FNotas = Flag
End Function
Private Sub SCombos()
        S_Message "Carregando Natureza de Operação..."
            Dim rstNaturezaOperacao As New ADODB.Recordset
            Dim cmdNaturezaOperacao As New ADODB.Command
    
            Set cmdNaturezaOperacao.ActiveConnection = CnnConexao
                cmdNaturezaOperacao.CommandText = "Pesquisa_NaturezaOperacao"
            Set rstNaturezaOperacao = cmdNaturezaOperacao.Execute(, , adCmdStoredProc)
            With rstNaturezaOperacao
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboNaturezaOperacao.DataArray = .GetRows(.RecordCount)
                 End If
                 .Close
            End With
            Set cmdNaturezaOperacao = Nothing
            Set rstNaturezaOperacao = Nothing
            
        S_Message "Carregando Transportadoras..."
            Dim rstTransportadoras As New ADODB.Recordset
            Dim cmdTransportadoras As New ADODB.Command
    
            Set cmdTransportadoras.ActiveConnection = CnnConexao
                cmdTransportadoras.CommandText = "Pesquisa_Transportadoras"
            Set rstTransportadoras = cmdTransportadoras.Execute(, , adCmdStoredProc)
            With rstTransportadoras
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboTransportadoras.DataArray = .GetRows(.RecordCount)
                 End If
                 .Close
            End With
            Set cmdTransportadoras = Nothing
            Set rstTransportadoras = Nothing
       
        S_EndOFMessage

End Sub


Private Sub SPedidosNotas(Arg As String, Consulta As Boolean)
         Dim rstViewPedidos As New ADODB.Recordset
         Dim Cmd As New ADODB.Command
         Dim NewArgID As Integer
       
         If Arg = vbNullString Then
            S_ErroBox "O numero do Pedido não foi digitado.", "Digite o numero do pedido", "Pesquisa de Pedidos"
            TxtContrato.SetFocus: Exit Sub
         End If
         
         S_Message "Consultando Pedidos..."
         Set Cmd.ActiveConnection = CnnConexao
         Cmd.CommandText = "[SP_Return_PedidosVendas]"
         Set rstViewPedidos = Cmd.Execute(, Array(Arg), adCmdStoredProc)
         With rstViewPedidos
              If .RecordCount = 0 Then
                 S_ErroBox "Pedido não encontrado.", "Digite outro pedido", "Pesquisa de Pedidos"
                 GoTo GoF_ConsultaPedidos
              End If
              'If Not Consulta And !NotaFiscal <> 0 Then
              '   S_ErroBox "Este Pedido já foi Faturado.", "Digite outro pedido", "Pesquisa de Pedidos"
              '   GoTo GoF_ConsultaPedidos
              'End If
              .MoveLast: .MoveFirst
              
              TxtNomeCliente.Text = IIf(IsNull(!Nome), vbNullString, !Nome)
              IDCliente = !ID_Cliente
              IDPedido = !ID_PedidoVendas
              TotalPedido = Format(CDbl(IIf(Trim(!ValorTotal) = vbNullString, "0", !ValorTotal)), cMaskCurrency)
              txtTotalNota.Text = Format(CDbl(IIf(Trim(!ValorTotal) = vbNullString, "0", !ValorTotal)), cMaskCurrency)
              TxtValorIcms = 0
              TxtBaseICMS.Text = 0
              TxtValor1.Text = Format(CDbl(IIf(Trim(!Valor1) = vbNullString, "0", !Valor1)), cMaskCurrency)
              TxtValor2.Text = Format(CDbl(IIf(Trim(!valor2) = vbNullString, "0", !valor2)), cMaskCurrency)
              TxtValor3.Text = Format(CDbl(IIf(Trim(!Valor3) = vbNullString, "0", !Valor3)), cMaskCurrency)
              TxtValor4.Text = Format(CDbl(IIf(Trim(!Valor4) = vbNullString, "0", !Valor4)), cMaskCurrency)
              ActDataVencimento1.Text = IIf(IsNull(!Vencimento1), vbNullString, !Vencimento1): lparcelas = 1
              ActDataVencimento2.Text = IIf(IsNull(!Vencimento2), vbNullString, !Vencimento2)
              ActDataVencimento3.Text = IIf(IsNull(!Vencimento3), vbNullString, !Vencimento3)
              ActDataVencimento4.Text = IIf(IsNull(!Vencimento4), vbNullString, !Vencimento4)
                        
              If ActDataVencimento2.Text <> vbNullString Then lparcelas = 2
              If ActDataVencimento3.Text <> vbNullString Then lparcelas = 3
              If ActDataVencimento4.Text <> vbNullString Then lparcelas = 4
                        
              Dim rstTelefoneContatos As New ADODB.Recordset
              Dim cmdTelefoneContatos As New ADODB.Command
              
              Set cmdTelefoneContatos.ActiveConnection = CnnConexao
                  cmdTelefoneContatos.CommandText = "SPReturn_CadastroClientesContatos"
              Set rstTelefoneContatos = cmdTelefoneContatos.Execute(, Array(IDCliente, EmpresaID), adCmdStoredProc)
              With rstTelefoneContatos
                        If .RecordCount > 0 Then
                           .MoveLast: .MoveFirst
                           Do While Not .EOF
                                    txtTelefones = IIf(IsNull(!Descricao), vbNullString, !Descricao) & " / "
                                    .MoveNext
                           Loop
                        Else
                           txtTelefones = IIf(IsNull(rstViewPedidos!Complemento), vbNullString, rstViewPedidos!Complemento)
                        End If
                        .Close
                        Set rstTelefoneContatos = Nothing
                        Set cmdTelefoneContatos = Nothing
              End With
         End With
         If Trim(TxtNomeCliente.Text) = vbNullString Then
            TxtContrato.SetFocus
         Else
           CboNaturezaOperacao.SetFocus
         End If
GoF_ConsultaPedidos:
                S_EndOFMessage
End Sub
Private Sub SToLastRegister()
        F_NavigateRegister rstNotas, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SToNextRegister()
        F_NavigateRegister rstNotas, MOVE_NEXT, Me
        SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        F_NavigateRegister rstNotas, MOVE_PREVIOUS, Me
        SToLoad
End Sub
               
Private Sub SToFirstRegister()
        F_NavigateRegister rstNotas, MOVE_FIRST, Me
        SToLoad
End Sub
       
Private Sub SToSearch()
          pToSearchGenerality(1) = "Eventos_Pedidos":         pToSearchGenerality(3) = "Pedidos"
          pToSearchGenerality(2) = Me.Name

          S_EndOFMessage
End Sub

Private Sub SToExclude()
        Dim rstExclueItens As New ADODB.Recordset
        Dim axPedido As Long

        If Trim(TxtNotaFiscal.Text) = vbNullString Then
           S_ErroBox "Sem Codigo ativo...", _
                     "Para poder excluir é necessário que o numero da Nota Fiscal esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
        End If

        If MsgBox("Deseja realmente Cancelar esta Nota Fiscal ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                   With rstNotas
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "NotaFiscal=" & TxtNotaFiscal.Text
                        If Not .EOF Then
                          '!FlagCancelada = True
                          !FlagExclusao = True
                          !LoginExclusao = "teste"
                          !DataExclusao = Date
                          !HoraExclusao = time
                          axPedido = !ID_Pedido
                          .Update
                          .Requery
                        End If
                        CnnConexao.Execute "Update Eventos_PedidosVendas set NotaFiscal = Null " & _
                                           " Where ID_PedidoVendas = " & axPedido
                   End With
        SToNew
        MsgBox "Cancelamento da Nota feito com sucesso...", vbOKOnly, "Cancelamento de Nota Fiscal"

GoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Let CountLine = 0
        aGrade.SetFocus
End Sub
Private Sub SValorDuplicata(argValue As Currency)

        S_ToDivideInLine F_ValueExtensive(CDbl(argValue)), 80
        ExtensoOne = UCase(pExtensiveLineOne)
        ExtensoTwo = UCase(pExtensiveLineTwo)
        
End Sub


Private Sub SToReport()
        Dim Busca As String
        
        S_Message "Ativando Impressão de Notas Fiscais..."
        If TxtNotaFiscal.Text = vbNullString Then
            Busca = InputBox("Informe o Numero da Nota Fiscal a Imprimir...", "Busca Pelo Numero da Nota Fiscal...")
        Else
            Busca = TxtNotaFiscal.Text
        End If
        If Trim(Busca) <> vbNullString Then
           If rstNotas.RecordCount > 0 Then rstNotas.MoveFirst
           rstNotas.Find "NotaFiscal = '" & F_Zero(Trim(Busca), 5) & "'"
           If Not rstNotas.EOF Then
                      'Recuperar telefone e contatos
                       Dim CountTable As Long
                      
                       S_Message "Carregando View do Relatório..."
                       Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptNotasFiscais.rpt")
                       Set pCrystalDatabase = pCrystalReport.DataBase
                       Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                       S_Message "Parametros redefinidos pelo sistema..."
                       S_ImpPreview
                        
                       S_Message "Verificando localização da base de dados..."
                       For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                       Next
                        
                       pCrystalReport.RecordSelectionFormula = "{Faturamento_NotasFiscais.FlagExclusao}=False  and {Faturamento_NotasFiscais.NotaFiscal} = '" & F_Zero(Busca, 5) & "'"
                       ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                       ToolsIimpression.CRViewerRelatorios.ViewReport
                       ToolsIimpression.SetFocus
                       Set pCrystalReport = Nothing
                       Set pCrystalDatabase = Nothing
                       Set pCrystalDatabaseTables = Nothing
                       Set pCrystalSubReport = Nothing

           Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
           End If
        End If
        S_EndOFMessage
End Sub

Private Sub SToLoad()
         On Error GoTo errSToLoad

         Dim rstItens As New ADODB.Recordset
         Dim i As Integer
         Dim rstConsulta As New ADODB.Recordset
         Dim CmdConsulta As New ADODB.Command
         
         SToNew

         If rstNotas.RecordCount = 0 Then GoTo GoSToLoad
         With rstNotas
               'txtAutomatico.Text = !ID_NotaFiscal
                TxtNotaFiscal.Text = F_Zero(!NotaFiscal, 5)
                IDNota = !ID_NotaFiscal
                IDCliente = !ID_Cliente
                IDPedido = !ID_Pedido
                actDataEmissao.Text = IIf(IsNull(!DataEmissao), vbNullString, !DataEmissao)
                ActDataSaida.Text = IIf(IsNull(!DataSaida), vbNullString, !DataSaida)
                TxtContrato.Text = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                TxtNomeCliente.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                txtObra.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                CboNaturezaOperacao.ID = !ID_NaturezaOperacao
                CboTransportadoras.ID = !ID_Transportadora
                txtTotalNota.Text = IIf(IsNull(!TotalDaNota), 0, Format(!TotalDaNota, cMaskCurrency))
                TxtPlacaVeiculo.Text = IIf(IsNull(!PlacaVeiculo), vbNullString, !PlacaVeiculo)
                TxtSeuPedido.Text = IIf(IsNull(!SeuPedido), vbNullString, !SeuPedido)
                TxtEntrega.Text = IIf(IsNull(!Entrega), vbNullString, !Entrega)
                TxtValorFrete.Text = IIf(IsNull(!ValorFrete), 0, !ValorFrete)
                TxtValorSeguro.Text = IIf(IsNull(!ValorSeguro), 0, !ValorSeguro)
                TxtOutrasDespesas.Text = IIf(IsNull(!DespesasAdicionais), 0, !DespesasAdicionais)
                TxtQuantidade.Text = IIf(IsNull(!Quantidade), vbNullString, !Quantidade)
                TxtEspecie.Text = IIf(IsNull(!Especie), vbNullString, !Especie)
                TxtMarca.Text = IIf(IsNull(!Marca), vbNullString, !Marca)
                TxtPesoBruto.Text = IIf(IsNull(!PesoBruto), vbNullString, !PesoBruto)
               ' SPedidosNotas F_Zero(txtContrato.Text, 6), True
                
                TxtValor1.Text = Format(CDbl(IIf(Trim(!Valor1) = vbNullString, "0", !Valor1)), cMaskCurrency)
                TxtValor2.Text = Format(CDbl(IIf(Trim(!valor2) = vbNullString, "0", !valor2)), cMaskCurrency)
                TxtValor3.Text = Format(CDbl(IIf(Trim(!Valor3) = vbNullString, "0", !Valor3)), cMaskCurrency)
                TxtValor4.Text = Format(CDbl(IIf(Trim(!Valor4) = vbNullString, "0", !Valor4)), cMaskCurrency)
                ActDataVencimento1.Text = IIf(IsNull(!Vencimento1), vbNullString, !Vencimento1): lparcelas = 1
                ActDataVencimento2.Text = IIf(IsNull(!Vencimento2), vbNullString, !Vencimento2)
                ActDataVencimento3.Text = IIf(IsNull(!Vencimento3), vbNullString, !Vencimento3)
                ActDataVencimento4.Text = IIf(IsNull(!Vencimento4), vbNullString, !Vencimento4)
                
                axCFOP = CboNaturezaOperacao.Column(2)
         End With
         
         'Carregar itens da Nota
         Set CmdConsulta.ActiveConnection = CnnConexao
             CmdConsulta.CommandText = "SP_ReturnNotasFiscaisItens"
         Set rstConsulta = CmdConsulta.Execute(, IDNota, adCmdStoredProc)
         STitle
         With rstConsulta
              If rstConsulta.RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_NotaFiscalitem
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!CST), vbNullString, !CST)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!NCM), vbNullString, !NCM)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = Format(IIf(IsNull(!AliquotaIBPT), 0, !AliquotaIBPT), cMaskCurrency)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = IIf(IsNull(!Quantidade), 0, !Quantidade)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 10) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            .MoveNext
                            MSHFlexGrid.AddItem vbNullString
                   Loop
              End If
              .Close
              Set rstConsulta = Nothing
              Set CmdConsulta = Nothing
         End With
         

GoSToLoad:
         S_EndOFMessage

errSToLoad:
         Exit Sub
End Sub


Private Sub SToSave()
          On Error GoTo errGoSToSave

          Dim CountDetalhes As Integer
          Dim CountLine As Integer
          Dim axIDmovimentacao As Long
          Dim NewNumberNotaFiscal As Long
          
           S_Message "Consistindo dos dados para gravação..."
                If Not FNotas("Data") Then GoTo GoSToSave
                If Not FNotas("Pedido") Then GoTo GoSToSave
                If Not FNotas("DataVencimento") Then GoTo GoSToSave
                If Not FNotas("NaturezaOperacao") Then GoTo GoSToSave
                If Not FNotas("CaminhoNFe") Then GoTo GoSToSave
          
          If MsgBox("Confirma Emissão da Nota Fiscal?", _
                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                       "Pedido de Gravação...") = vbNo Then GoTo GoSToSave


        CnnConexao.BeginTrans
                    'Notas Fiscais
                    Dim axIniNFLastNumberNF As Long
                    Dim Alteracao As Boolean
                    axCreditoICMS = F_ReadINI(App.Path & "\Inicializador.ini", "NF", "CreditoICMS")
                    If TxtNotaFiscal.Text = vbNullString Then
                            Dim rstUltimaNota As New ADODB.Recordset
                            Dim sqlUltimaNota As String
                            
                            Let sqlUltimaNota = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                                "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
                           Set rstUltimaNota = CreateObject("ADODB.RecordSet")
                           Set rstUltimaNota.ActiveConnection = CnnConexao
                           rstUltimaNota.Open sqlUltimaNota, , adOpenKeyset, adCmdTable
                     
                           With rstUltimaNota
                                If .RecordCount > 0 Then
                                   .MoveLast: .MoveFirst
                                   TxtNotaFiscal.Text = Val(!UltimaNota) + 1
                                   TxtNotaFiscal.Text = F_Zero(Str(TxtNotaFiscal.Text), 5)
                                   !UltimaNota = TxtNotaFiscal.Text
                                   .Update
                                   .Requery
                                   
                                End If
                            End With
                            Let NewNumberNotaFiscal = TxtNotaFiscal.Text
                            If rstNotas.RecordCount > 0 Then rstNotas.MoveFirst
                            rstNotas.Find "NotaFiscal=" & F_Zero(Str(NewNumberNotaFiscal), 5)
                            If Not rstNotas.EOF Then
                                      S_ErroBox "A nota " & F_Zero(Str(NewNumberNotaFiscal), 5) & " já existe no banco de dados.", _
                                                "É necessário informar um numero de nota que não exista.", _
                                                "Validação de dados."
                                      Exit Sub
                            End If
                           Alteracao = False
                    Else
                           Alteracao = True
                    End If
                    
          S_Message "Gravando Cabeça"
               With rstNotas
                      If txtAutomatico.Text = vbNullString Then
                          If Not Alteracao Then .AddNew
                      End If
                      !NotaFiscal = IIf(Trim(TxtNotaFiscal.Text) = vbNullString, Null, F_Zero(TxtNotaFiscal.Text, 5))
                      !DataEmissao = IIf(Trim(actDataEmissao.Text) = vbNullString, Null, actDataEmissao.Text)
                      !DataSaida = IIf(Trim(ActDataSaida.Text) = vbNullString, Null, ActDataSaida.Text)
                      !Contrato = IIf(Trim(TxtContrato.Text) = vbNullString, Null, TxtContrato.Text)
                      !Cliente = IIf(Trim(TxtNomeCliente.Text) = vbNullString, Null, TxtNomeCliente.Text)
                      !Obra = IIf(Trim(txtObra.Text) = vbNullString, Null, txtObra.Text)
                      !ID_Cliente = IIf(Trim(IDCliente) = vbNullString, 0, IDCliente)
                      !ID_NaturezaOperacao = CboNaturezaOperacao.ID
                      !ID_Pedido = IDPedido
                      !ID_Transportadora = CboTransportadoras.ID
                      !TotalProdutos = txtTotalNota.Text
                      !TotalIPI = TotalIPI
                      !TotalDaNota = txtTotalNota.Text + TotalIPI + TxtValorFrete.Text + TxtValorSeguro.Text + TxtOutrasDespesas.Text
                      !TotalProdutos = CDbl(txtTotalNota.Text)
                      !BaseIcms = IIf(Trim(TxtBaseICMS.Text) = vbNullString, 0, CDbl(TxtBaseICMS.Text))
                      !ValorIcms = IIf(Trim(TxtValorIcms.Text) = vbNullString, 0, CDbl(TxtValorIcms.Text))
                      !PlacaVeiculo = IIf(IsNull(TxtPlacaVeiculo.Text), vbNullString, TxtPlacaVeiculo.Text)
                      !SeuPedido = IIf(IsNull(TxtSeuPedido.Text), 0, TxtSeuPedido.Text)
                      !Quantidade = IIf(IsNull(TxtQuantidade.Text), vbNullString, TxtQuantidade.Text)
                      !Especie = IIf(IsNull(TxtEspecie.Text), vbNullString, TxtEspecie.Text)
                      !Marca = IIf(IsNull(TxtMarca.Text), vbNullString, TxtMarca.Text)
                      !PesoBruto = IIf(Trim(TxtPesoBruto.Text) = vbNullString, 0, CDbl(TxtPesoBruto.Text))
                      !PesoLiquido = IIf(Trim(TxtPesoLiquido.Text) = vbNullString, 0, CDbl(TxtPesoLiquido.Text))
                      !DespesasAdicionais = IIf(Trim(TxtOutrasDespesas.Text) = vbNullString, 0, CDbl(TxtOutrasDespesas.Text))
                      !ValorFrete = IIf(Trim(TxtValorFrete.Text) = vbNullString, 0, CDbl(TxtValorFrete.Text))
                      !ValorSeguro = IIf(Trim(TxtValorSeguro.Text) = vbNullString, 0, CDbl(TxtValorSeguro.Text))
                      !Entrega = IIf(Trim(TxtEntrega.Text) = vbNullString, 0, TxtEntrega.Text)
                      !FretePorConta = IIf(OptFrete(0).Value, "2", "1")
                      !DataCadastro = actDataEmissao.Text
                      !Valor1 = IIf(Trim(TxtValor1.Text) = vbNullString, 0, CDbl(TxtValor1.Text))
                      !valor2 = IIf(Trim(TxtValor2.Text) = vbNullString, 0, CDbl(TxtValor2.Text))
                      !Valor3 = IIf(Trim(TxtValor3.Text) = vbNullString, 0, CDbl(TxtValor3.Text))
                      !Valor4 = IIf(Trim(TxtValor4.Text) = vbNullString, 0, CDbl(TxtValor4.Text))
                      !Vencimento1 = IIf(Trim(ActDataVencimento1.Text) = vbNullString, Null, ActDataVencimento1.Text)
                      !Vencimento2 = IIf(Trim(ActDataVencimento2.Text) = vbNullString, Null, ActDataVencimento2.Text)
                      !Vencimento3 = IIf(Trim(ActDataVencimento3.Text) = vbNullString, Null, ActDataVencimento3.Text)
                      !Vencimento4 = IIf(Trim(ActDataVencimento4.Text) = vbNullString, Null, ActDataVencimento4.Text)
                      !Telefones = IIf(Trim(txtTelefones) = vbNullString, Null, txtTelefones)
                      rstNotas.Update
                      rstNotas.Requery
                      
                      IDNota = CnnConexao.Execute("Select max(ID_NotaFiscal) From Faturamento_NotasFiscais")(0).Value
                        
                      CnnConexao.Execute "Delete * from  Faturamento_NotasFiscaisItens " & _
                                           "Where ID_NotaFiscal = " & IDNota
                        
                      S_Message "Gravando os detalhes da Nota Fiscal"
                                With MSHFlexGrid
                                     For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                               rstNotasItens.AddNew
                                               rstNotasItens!ID_NotaFiscal = IDNota
                                               rstNotasItens!Codigo = .TextMatrix(CountDetalhes, 1)
                                               rstNotasItens!Descricao = .TextMatrix(CountDetalhes, 2)
                                               rstNotasItens!Patrimonio = IIf(IsNull(.TextMatrix(CountDetalhes, 3)), Null, .TextMatrix(CountDetalhes, 3))
                                               rstNotasItens!Unidade = .TextMatrix(CountDetalhes, 4)
                                               rstNotasItens!CST = .TextMatrix(CountDetalhes, 5)
                                               rstNotasItens!NCM = .TextMatrix(CountDetalhes, 6)
                                               rstNotasItens!AliquotaIBPT = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 7)) = vbNullString, "0", .TextMatrix(CountDetalhes, 7)))
                                               rstNotasItens!Quantidade = CDbl(.TextMatrix(CountDetalhes, 8))
                                               rstNotasItens!Valor = CDbl(.TextMatrix(CountDetalhes, 9))
                                               rstNotasItens!ValorTotal = CDbl(.TextMatrix(CountDetalhes, 10))
                                               If IsNull(rstNotasItens!DataCadastro) Then rstNotasItens!DataCadastro = Date
                                               rstNotasItens.Update
                                            End If
                                        Next
                                 End With
                        Rem ***********************************************

                        
                      'Atualiza o Codigo da Nota Fiscal em Pedidos
                       CnnConexao.Execute ("Update Vendas_Orcamentos " & _
                                           "Set Vendas_Orcamentos.NotaFiscal= '" & NewNumberNotaFiscal & "'" & _
                                           " Where Vendas_Orcamentos.Contrato = '" & TxtContrato.Text & "'")
                       
                       MsgBox "Nota Fiscal lançada com sucesso...", vbExclamation, "Atualização com sucesso.                 "
                       
                       SArquivoTransmissao
                       
             CnnConexao.CommitTrans
                       
                       rstNotas.MoveLast
                       SToLoad
                       
                       
                       'If MsgBox("Deseja Imprimir Nota Fiscal?", _
                       '     vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                       '     "Pedido de Impressão...") = vbYes Then SToReport
             End With
GoSToSave:
             S_EndOFMessage
             Exit Sub
             
errGoSToSave:
             CnnConexao.RollbackTrans
             S_ErroBox "Erro ao gerar a NFe. Há Dados inconsistentes.", "Verifique se há dados em branco.", "Consistencia de Dados..."
End Sub

Private Sub SToNew()
        
        Dim Controles As Control
            
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is ActiveDate Then Controles.Text = vbNullString
        Next
        TxtQuantidade.Text = "1"
        txtTotalNota.Text = 0
        TxtBaseICMS.Text = 0
        TxtValorIcms.Text = 0
        TxtValorFrete.Text = 0
        TxtValorSeguro.Text = 0
        TxtOutrasDespesas.Text = 0
        TxtPesoBruto.Text = 0
        TxtPesoLiquido.Text = 0
        TxtValor1.Text = 0
        TxtValor2.Text = 0
        TxtValor3.Text = 0
        TxtValor4.Text = 0
        
        TxtStatus.Visible = False
        TxtEspecie.Text = "CAIXAS"
        CboTransportadoras.ID = 4
        CboNaturezaOperacao.ID = 1
        ActDataSaida.Text = Date
        actDataEmissao.Text = Date
        STitle
        actDataEmissao.SetFocus
        
End Sub

Private Sub SToExit()
          Unload Me
End Sub


Private Sub ActiveDateInicial_Change()

End Sub

Private Sub CboNaturezaOperacao_LostFocus()
        If CboNaturezaOperacao.ID > 0 Then axCFOP = CboNaturezaOperacao.Column(2)
End Sub


Private Sub MSHFlexGrid_DblClick()
        Dim xExcluir As String

        With MSHFlexGrid
             .Col = 1
             Let xExcluir = .Text
             .Col = 2
             Let xExcluir = xExcluir & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
             
             If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente excluir este Item da Grade?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGrid
    
             S_Message "Excluido da grade..."
             If .Row > 0 Then
                .RemoveItem .Row
                .AddItem vbNullString
             End If
             SCalculoNota
        End With

GoMSHFlexGrid:
         S_EndOFMessage
End Sub


Private Sub MSHFlexGrid_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String

          With MSHFlexGrid
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1
                                          If Trim(.Text) = vbNullString Then
                                              SSTabNotasFiscais.Tab = 1
                                              TxtValor1.SetFocus
                                          Else
                                             .Col = 2
                                             .SetFocus
                                          End If
                                    Case 2
                                         If Trim(.Text) = vbNullString Then
                                             .Col = 2
                                          Else
                                             .Col = 3
                                          End If
                                         .SetFocus
                                    Case 3
                                         .Col = 4
                                         .SetFocus
                                    Case 4
                                         If Trim(.Text) = vbNullString Then
                                             .Col = 4
                                          Else
                                             .Col = 5
                                          End If
                                         .SetFocus
                                         
                                    Case 5 ' CST
                                         If Trim(.Text) = vbNullString Then
                                             .Col = 5
                                          Else
                                             .Col = 6
                                          End If
                                         .SetFocus
                                    Case 6 'NCM
                                         If Trim(.Text) = vbNullString Then
                                             .Col = 6
                                          Else
                                             .Col = 7
                                          End If
                                         .SetFocus
     
                                    Case 7 ' Aliquota IBPT
                                         If Trim(.Text) = vbNullString Then .Text = 0
                                         .Col = 8
                                         .SetFocus
                                    Case 8 ' Quantidade
                                         If Trim(.Text) = vbNullString Then .Text = 1
                                         .Col = 9
                                         .SetFocus
                                    
                                    Case 9 'Valor Unitario
                                           If Trim(.Text) = vbNullString Then .Text = "0,00"
                                           .Text = Format(.Text, cMaskCurrency)
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado o valor de venda.", _
                                                        "Informe o valor de venda.", _
                                                        "Validações de Campos"
                                              .Col = 9: .SetFocus
                                           Else
                                              .TextMatrix(.Row, 10) = Format((IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)) _
                                                                    * IIf(Trim(.TextMatrix(.Row, 9)) = vbNullString, 0, .TextMatrix(.Row, 9))), cMaskCurrency)
                                              .Col = 10
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                           End If
                                           SCalculoNota
                                    Case 10 'Total
                                           
                                           SLastLine MSHFlexGrid
                                           S_ToMarkActiveCell MSHFlexGrid.Col, MSHFlexGrid.Row, MSHFlexGrid
                                           .Col = 1: .SetFocus
                                   End Select
                           Case vbKeyBack
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 4 Or .Col = 5 Or .Col = 6 Then
                                   If Trim(.Text) <> vbNullString Then
                                      S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 7 Or .Col = 8 Or .Col = 9 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 4 Or .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Or .Col = 9 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 4 Or .Col = 5 Or .Col = 6 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 7 Or .Col = 8 Or .Col = 9 Then
                                      'If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                   'End If
                                       If KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                                                  
                                       Else
                                             .Text = .Text + Chr(KeyAscii)
                                      End If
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


Private Sub TimerLancamentoNaoEfetuado_Timer()
        Label1.Visible = Not Label1.Visible
        Label2.Visible = Not Label2.Visible
        Label3.Visible = Not Label3.Visible
        
End Sub

Private Sub TxtEntrega_GotFocus()
        With TxtEntrega
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtEntrega_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtTotalNota.SetFocus
End Sub

Private Sub TxtEntrega_LostFocus()
        TxtEntrega.BackColor = IniColorLostFocus
End Sub



Private Sub TxtTotalNota_GotFocus()
       With txtTotalNota
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtTotalNota_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then TxtValor1.SetFocus
End Sub

Private Sub TxtTotalNota_LostFocus()
       txtTotalNota.BackColor = IniColorLostFocus
End Sub

Private Sub ActDataVencimento1_GotFocus()
        With ActDataVencimento1
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataVencimento1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtValor2.SetFocus
End Sub

Private Sub ActDataVencimento1_LostFocus()
        ActDataVencimento1.BackColor = IniColorLostFocus
End Sub

Private Sub ActDataVencimento2_GotFocus()
        With ActDataVencimento2
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataVencimento2_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtValor3.SetFocus
End Sub

Private Sub ActDataVencimento2_LostFocus()
        ActDataVencimento2.BackColor = IniColorLostFocus
End Sub

Private Sub ActDataVencimento3_GotFocus()
        With ActDataVencimento3
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataVencimento3_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtValor4.SetFocus
End Sub

Private Sub ActDataVencimento3_LostFocus()
        ActDataVencimento3.BackColor = IniColorLostFocus
End Sub

Private Sub ActDataVencimento4_GotFocus()
        With ActDataVencimento4
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataVencimento4_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub ActDataVencimento4_LostFocus()
        ActDataVencimento4.BackColor = IniColorLostFocus
End Sub

Private Sub butTable_Click(Index As Integer)
        Select Case Index
               Case 0: pToSearchGenerality(1) = "Eventos_Pedidos": pToSearchGenerality(3) = "Pedido"
               Case 1: pToSearchGenerality(1) = "Cadastro_Produtos": pToSearchGenerality(3) = "Descricao"
        End Select
        pToSearchGenerality(2) = Me.Name
        
'        ToolsToSearchSimple.Show
End Sub

Private Sub actDataEmissao_GotFocus()
        actDataEmissao.SelLength = Len(actDataEmissao.Text)
        actDataEmissao.BackColor = IniColorGoFocus
End Sub

Private Sub actDataEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActDataSaida.SetFocus
End Sub

Private Sub actDataEmissao_LostFocus()
        actDataEmissao.BackColor = IniColorLostFocus
End Sub


Private Sub ActDataSaida_GotFocus()
        ActDataSaida.SelLength = Len(ActDataSaida.Text)
        ActDataSaida.BackColor = IniColorGoFocus
End Sub

Private Sub ActDataSaida_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtContrato.SetFocus
End Sub

Private Sub ActDataSaida_LostFocus()
        ActDataSaida.BackColor = IniColorLostFocus
End Sub

Private Sub CboNaturezaOperacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           axCFOP = CboNaturezaOperacao.Column(2)
           CboTransportadoras.SetFocus
        End If
End Sub


Private Sub CboTransportadoras_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtBaseICMS.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF5: SToSearch
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errCliente
                        
        S_Message "Acionando Janela de Notas Fiscais..."
                  Let VersaoWin = "V1.0.0.0 - Lançamento de Notas Fiscais"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  TxtNomeCliente.BackColor = RGB(192, 223, 239)
                  Me.Top = 100
                  Show
                        
        S_Message "Verificando existencia da tabela"
                        FlagEstoque = F_ResearchTables("Faturamento_NotasFiscais")

        S_Message "Verificando se existe arquivo..."
                        If Not FlagEstoque Then
                           S_ErroBox "Tabela não existe...", _
                                     "A tabela de Notas Fiscais não existe no banco de dados atual...", _
                                     "Verificação de Tabelas..."
                           'S_ButtonOnOff Me, ToolBarMenu, FlagEstoque
                           Exit Sub
                        End If

        S_Message "Estabelecendo conexão com o servidor de dados..."
                Let SqlViewNotas = "Select * From  Faturamento_NotasFiscais " & _
                                   "Where ((Faturamento_NotasFiscais.FlagExclusao)=False) " & _
                                   "Order By Faturamento_NotasFiscais.NotaFiscal"
                                   
                Let SqlViewNotasItens = "Select * From  Faturamento_NotasFiscaisItens " & _
                                   "Where ((Faturamento_NotasFiscaisItens.FlagExclusao)=False) "
                        
        S_Message "Abrindo tabela de Notas Fiscais..."
                  rstNotas.Open SqlViewNotas, CnnConexao, adOpenKeyset, adCmdTable
                  rstNotasItens.Open SqlViewNotasItens, CnnConexao, adOpenKeyset, adCmdTable
        STitle
        SCombos
        SToNew
        
        S_Message "Configuração local..."
        TxtEspecie.Text = "CAIXAS"
        ActDataSaida.Text = Date
        actDataEmissao.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        actDataEmissao.SetFocus
   
        S_EndOFMessage
errCliente:
          Exit Sub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        rstNotas.Close
        Set rstNotas = Nothing
        rstNotasItens.Close
        Set rstNotasItens = Nothing
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keyReport": SToReport
               Case "keySearch": SToSearch
               Case "keyFirst": SToFirstRegister
               Case "keyPrevious": SToPreviousRegister
               Case "keyNext": SToNextRegister
               Case "keyLast": SToLastRegister
        End Select
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 10: FrameNFErro.Visible = False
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

Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstNotas
                  If .RecordCount > 0 Then .MoveFirst
                  .Find "ID_NotaFiscal = " & txtAutomatico.Text & ""
                  If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub

Private Sub TxtBaseICMS_GotFocus()
        TxtBaseICMS.SelLength = Len(TxtBaseICMS.Text)
        TxtBaseICMS.BackColor = IniColorGoFocus
End Sub

Private Sub TxtBaseICMS_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
          If TxtBaseICMS.Text <> vbNullString Then
              TxtBaseICMS.Text = Format(TxtBaseICMS, cMaskCurrency)
          Else
                TxtBaseICMS.Text = "0,00"
          End If
          TxtValorIcms.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub

Private Sub TxtBaseICMS_LostFocus()
        TxtBaseICMS.BackColor = IniColorLostFocus
End Sub

Private Sub TxtEspecie_GotFocus()
        TxtEspecie.SelLength = Len(TxtEspecie.Text)
        TxtEspecie.BackColor = IniColorGoFocus
End Sub

Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtMarca.SetFocus
End Sub

Private Sub TxtEspecie_LostFocus()
        TxtEspecie.BackColor = IniColorLostFocus
End Sub

Private Sub TxtMarca_GotFocus()
        With TxtMarca
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtMarca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtSeuPedido.SetFocus
End Sub

Private Sub TxtMarca_LostFocus()
        TxtMarca.BackColor = IniColorLostFocus
End Sub
Private Sub TxtOutrasDespesas_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
          If TxtOutrasDespesas.Text <> vbNullString Then
                TxtOutrasDespesas.Text = Format(TxtOutrasDespesas, cMaskCurrency)
          Else
                TxtOutrasDespesas.Text = "0,00"
          End If
          TxtQuantidade.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub

Private Sub TxtOutrasDespesas_LostFocus()
        TxtOutrasDespesas.BackColor = IniColorLostFocus
End Sub

Private Sub txtContrato_GotFocus()
        TxtContrato.SelLength = Len(TxtContrato.Text)
        TxtContrato.BackColor = IniColorGoFocus
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If TxtContrato.Text = vbNullString Then
                   S_ErroBox "Informe o numero do contrato e do sub contrato.", _
                             "Informe os campos obrigatorios.", _
                             "Consistência de Dados"
                   Exit Sub
             End If
            TxtContrato.Text = F_Zero(TxtContrato.Text, 5)
            'SDadosContrato
         
            Rem *** CARREGANDO DADOS DO CONTRATO ***
            Dim rstDadosContrato As New ADODB.Recordset
            Dim cmdDadosContrato As New ADODB.Command
            
            Set cmdDadosContrato.ActiveConnection = CnnConexao
                cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
            Set rstDadosContrato = cmdDadosContrato.Execute(, TxtContrato.Text, adCmdStoredProc)
            With rstDadosContrato
                   STitle
                   If .RecordCount > 0 Then
                   
                       'vrtIDOrcamento = IIf(IsNull(!ID_Orcamento), vbNullString, !ID_Orcamento)
                       txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                       TxtNomeCliente.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                       txtObra.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                       IDCliente = !ID_Cliente
                       IDObra = !ID_Obra
                   Else
                        S_ErroBox "Contrato não encontrado.", _
                                  "Informe numero de contrato existente.", _
                                  "Consistência de Dados"
                         Exit Sub
                   End If
            End With
            
            SEquipamentosContrato
            CboNaturezaOperacao.SetFocus
            
       End If
       S_EndOFMessage
End Sub

Private Sub txtContrato_LostFocus()
        TxtContrato.BackColor = IniColorLostFocus
End Sub

Private Sub TxtPesoBruto_GotFocus()
        TxtPesoBruto.SelLength = Len(TxtPesoBruto.Text)
        TxtPesoBruto.BackColor = IniColorGoFocus
End Sub

Private Sub TxtPesoBruto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If TxtPesoBruto.Text <> vbNullString Then
                  TxtPesoBruto.Text = Format(TxtPesoBruto.Text, cMaskCurrencyEstoque)
             Else
                  TxtPesoBruto.Text = "0,00"
             End If
             TxtPesoLiquido.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtPesoBruto_LostFocus()
        TxtPesoBruto.BackColor = IniColorLostFocus
End Sub

Private Sub TxtPesoLiquido_GotFocus()
        TxtPesoLiquido.SelLength = Len(TxtPesoBruto.Text)
        TxtPesoLiquido.BackColor = IniColorGoFocus
End Sub

Private Sub TxtPesoLiquido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If TxtPesoLiquido.Text <> vbNullString Then
                  TxtPesoLiquido.Text = Format(TxtPesoLiquido.Text, cMaskCurrencyEstoque)
             Else
                  TxtPesoLiquido.Text = "0,00"
             End If
             TxtEntrega.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtPesoLiquido_LostFocus()
        TxtPesoLiquido.BackColor = IniColorLostFocus
End Sub

Private Sub TxtPlacaVeiculo_GotFocus()
        TxtPlacaVeiculo.SelLength = Len(TxtPlacaVeiculo.Text)
        TxtPlacaVeiculo.BackColor = IniColorGoFocus
End Sub

Private Sub TxtPlacaVeiculo_KeyPress(KeyAscii As Integer)
            If KeyAscii = vbKeyReturn Then TxtValorFrete.SetFocus
End Sub

Private Sub TxtPlacaVeiculo_LostFocus()
            TxtPlacaVeiculo.BackColor = IniColorLostFocus
End Sub

Private Sub TxtSeuPedido_GotFocus()
        With TxtSeuPedido
            .SelLength = TxtSeuPedido.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtSeuPedido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtPesoBruto.SetFocus
End Sub

Private Sub TxtSeuPedido_LostFocus()
        TxtSeuPedido.BackColor = IniColorLostFocus
End Sub

Private Sub TxtValor1_GotFocus()
            TxtValor1.SelLength = Len(TxtValor1.Text)
            TxtValor1.BackColor = IniColorGoFocus
End Sub

Private Sub TxtValor1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             ActDataVencimento1.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtValor1_LostFocus()
            TxtValor1.BackColor = IniColorLostFocus
            If TxtValor1.Text <> vbNullString Then TxtValor1.Text = Format(TxtValor1.Text, cMaskCurrency)
End Sub

Private Sub TxtValor2_GotFocus()
            TxtValor2.SelLength = Len(TxtValor2.Text)
            TxtValor2.BackColor = IniColorGoFocus
End Sub

Private Sub TxtValor2_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             ActDataVencimento2.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtValor2_LostFocus()
            TxtValor2.BackColor = IniColorLostFocus
            If TxtValor2.Text <> vbNullString Then TxtValor2.Text = Format(TxtValor2.Text, cMaskCurrency)
End Sub


Private Sub TxtValor3_GotFocus()
            TxtValor3.SelLength = Len(TxtValor3.Text)
            TxtValor3.BackColor = IniColorGoFocus
End Sub

Private Sub TxtValor3_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            ActDataVencimento3.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtValor3_LostFocus()
            TxtValor3.BackColor = IniColorLostFocus
            If TxtValor3.Text <> vbNullString Then TxtValor3.Text = Format(TxtValor3.Text, cMaskCurrency)
End Sub

Private Sub TxtValor4_GotFocus()
            TxtValor4.SelLength = Len(TxtValor4.Text)
            TxtValor4.BackColor = IniColorGoFocus
End Sub

Private Sub TxtValor4_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            ActDataVencimento4.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtValor4_LostFocus()
            TxtValor4.BackColor = IniColorLostFocus
            If TxtValor4.Text <> vbNullString Then TxtValor4.Text = Format(TxtValor4.Text, cMaskCurrency)
End Sub

Private Sub txtValorFrete_GotFocus()
        With TxtValorFrete
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorFrete_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If TxtValorFrete.Text <> vbNullString Then
                 TxtValorFrete.Text = Format(TxtValorFrete, cMaskCurrency)
            Else
                 TxtValorFrete.Text = "0,00"
            End If
            TxtValorSeguro.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtValorFrete_LostFocus()
        TxtValorFrete.BackColor = IniColorLostFocus
End Sub

Private Sub TxtValorIcms_GotFocus()
        With TxtValorIcms
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtValorIcms_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If TxtValorIcms.Text <> vbNullString Then
                  TxtValorIcms.Text = Format(TxtValorIcms, cMaskCurrency)
            Else
                  TxtValorIcms.Text = "0,00"
            End If
            TxtPlacaVeiculo.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub TxtValorIcms_LostFocus()
        TxtValorIcms.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorSeguro_GotFocus()
        With TxtValorSeguro
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorSeguro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If TxtValorSeguro.Text <> vbNullString Then
                TxtValorSeguro.Text = Format(TxtValorSeguro, cMaskCurrency)
            Else
                TxtValorSeguro.Text = "0,00"
            End If
            TxtOutrasDespesas.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtValorSeguro_LostFocus()
        TxtValorSeguro.BackColor = IniColorLostFocus
End Sub

Private Sub TxtQuantidade_GotFocus()
        TxtQuantidade.SelLength = Len(TxtQuantidade.Text)
        TxtQuantidade.BackColor = IniColorGoFocus
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtEspecie.SetFocus
End Sub

Private Sub TxtQuantidade_LostFocus()
            TxtQuantidade.BackColor = IniColorLostFocus
End Sub


Private Sub SArquivoTransmissao()
        
    On Error GoTo SArquivoERRO
    
    Dim Number As Long
    Dim vBC As Double
    Dim vIcms As Double
    Dim Resultado As String
    Dim vObs As String
    Dim AxCidade As String
    Dim CodigoAleatorio As String
    Dim CNF As String
    Dim pknItem As String
    Dim IE As String
    Dim ChaveNFe As String
    Dim NumeroNota As String
    Dim HoraAtual As String
    
    
    CaminhoNFe = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "NFe")
    
    
    Dim rstEmpresa As New ADODB.Recordset
    Dim cmdEmpresa As New ADODB.Command

   'Dados da Empresa
    Set cmdEmpresa.ActiveConnection = CnnConexao
        cmdEmpresa.CommandText = "SP_ReturnCadastroEmpresas"
    Set rstEmpresa = cmdEmpresa.Execute(, Array(EmpresaID), adCmdStoredProc)
    With rstEmpresa
          If .RecordCount > 0 Then
             .MoveFirst
          End If
    End With

    'Dados do Cliente
    Dim rstCliente As New ADODB.Recordset
    Dim cmdCliente As New ADODB.Command
    Dim axNumero As Integer
    Dim axComplemento As String
    Set cmdCliente.ActiveConnection = CnnConexao
        cmdCliente.CommandText = "SP_ReturnCadastroClientes"
    Set rstCliente = cmdCliente.Execute(, IDCliente, adCmdStoredProc)
    With rstCliente
          If .RecordCount > 0 Then
             .MoveFirst
          End If
          If Not IsNull(!Complemento) Then
             axComplemento = F_ChangerAccent(!Complemento)
          Else
             axComplemento = ""   '!Complemento
          End If
          If Not IsNull(!numero) Then
              axNumero = 0
          Else
             axNumero = !numero
          End If
    End With
     
    
     
    'aqui Estancio o arquivo na memoria
        Number = FreeFile
        'Aqui abro o arquivo para inserir as linha no mesmo
        
        Resultado = Dir$(CaminhoNFe & "NF" & TxtNotaFiscal.Text & ".txt")
        If Resultado <> "" Then Kill CaminhoNFe & "*.txt"
        TxtNotaFiscal.Text = F_Zero(TxtNotaFiscal.Text, 5)
        Open CaminhoNFe & "NF" & TxtNotaFiscal.Text & ".txt" For Append As #Number
        
        pknItem = "35"
        CNF = FcNF
        If IsNull(rstCliente!InscricaoEstadual) Then
             'IE = "ISENTO"
             IE = ""
         Else
             IE = F_OnlyNumbers(rstCliente!InscricaoEstadual)
         End If
         NumeroNota = CInt(TxtNotaFiscal.Text)
         HoraAtual = Format(time, "Long Time")
         
         ChaveNFe = CriaChaveNFe("35", Mid(actDataEmissao.Text, 9, 2), Mid(actDataEmissao.Text, 4, 2), F_OnlyNumbers(rstEmpresa!CNPJ), "55", "0", TxtNotaFiscal.Text, "1", CNF)
        
        'Abaixo estou inserindo as linhas no meu arquivo
        Print #Number, "NOTAFISCAL|1"       '
        Print #Number, "A|3.10|NFe"        '& ChaveNFe & "|"
        Print #Number, "B|35||" & F_ChangerAccent(CboNaturezaOperacao.Text) & "|" & IIf(ActDataVencimento1.Text <> Date, "1", "0") & "|55|0|" & NumeroNota & "|" & Format(actDataEmissao.Text, "YYYY-MM-DD") & "T" & HoraAtual & "-03:00" & "|" & Format(ActDataSaida.Text, "YYYY-MM-DD") & "T" & HoraAtual & "-03:00" & "|1|1|3550308|1|1|3|2|1|1|1|3|3.10.52|||"
        Print #Number, "C|" & F_ChangerAccent(rstEmpresa!Nome) & "|" & F_ChangerAccent(rstEmpresa!Fantasia) & "|" & F_OnlyNumbers(rstEmpresa!InscricaoEstadual) & "| | | |1"
        Print #Number, "C02|" & F_OnlyNumbers(rstEmpresa!CNPJ) & "|"
        Print #Number, "C05|" & F_ChangerAccent(rstEmpresa!Endereco) & "|" & rstEmpresa!numero & "||" & F_ChangerAccent(rstEmpresa!Bairro) & "|3550308|SAO PAULO|" & rstEmpresa!Estado & "|" & F_OnlyNumbers(rstEmpresa!Cep) & "|1058|BRASIL|56422121|"
        
        'para testes alterar
        'CNPJ = 99999999000191
        'Nome do Cliente = NF-E EMITIDA EM AMBIENTE DE HOMOGACAO - SEM VALOR FISCAL
        'IE = branco
        'linha correta
        If Len(Trim(IE)) > 0 Then
              Print #Number, "E|" & F_ChangerAccent(rstCliente!Nome) & "|1|" & IE & "|"
        Else
              Print #Number, "E|" & F_ChangerAccent(rstCliente!Nome) & "|2||"
        End If
        'linha para testes
       ' Print #Number, "E|NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL| | |"
        If Len(Trim(rstCliente!CNPJ)) >= 18 Then
              Print #Number, "E02|" & F_OnlyNumbers(rstCliente!CNPJ) & "|"
              'CNPJ para testes
              'Print #Number, "E02|99999999000191|"
        Else
              Print #Number, "E03|" & F_OnlyNumbers(rstCliente!CNPJ) & "|"
        End If
        AxCidade = F_ChangerAccent(rstCliente!Cidade)
        If Not IsNull(rstCliente!Complemento) Then
             'Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "|" & F_ChangerAccent(rstCliente!Complemento) & "|" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodIBGE), rstCliente!CodigoIBGE, rstCliente!CodIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!CEP) & "|1058|BRASIL|1123392623|"
             If rstCliente!Cidade = "SAO PAULO" Or rstCliente!Cidade = "SÃO PAULO" Then
                    Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "|" & F_ChangerAccent(rstCliente!Complemento) & "|" & F_ChangerAccent(rstCliente!Bairro) & "|3550308|SAO PAULO|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!Cep) & "|1058|BRASIL|1123392623|"
             Else
                    Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "|" & F_ChangerAccent(rstCliente!Complemento) & "|" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodIBGE), "3550308", rstCliente!CodIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!Cep) & "|1058|BRASIL|1123392623|"
             End If
        Else
             'Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "| |" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodIBGE), rstCliente!CodigoIBGE, rstCliente!CodIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!CEP) & "|1058|BRASIL| |"
             If rstCliente!Cidade = "SAO PAULO" Or rstCliente!Cidade = "SÃO PAULO" Then
                  Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "| |" & F_ChangerAccent(rstCliente!Bairro) & "|3550308|SAO PAULO|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!Cep) & "|1058|BRASIL| |"
             Else
                  Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "| |" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodigoIBGE), "3550308", rstCliente!CodigoIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!Cep) & "|1058|BRASIL| |"
             End If
        End If
       ' If Len(IE) > 0 Then
       '
       '     Print #Number, "E16a|1"
       '     Print #Number, "E17|" & IE
       ' End If
        
        Dim rstItensDaNota As New ADODB.Recordset
        Dim cmdItensDaNota As New ADODB.Command
        Dim contadorH As Integer
        Dim TotalProduto As Double
        Dim TotalCreditoICMS As Double
        
        Set cmdItensDaNota.ActiveConnection = CnnConexao
        cmdItensDaNota.CommandText = "SP_ReturnNotasFiscaisItens"
        Set rstItensDaNota = cmdItensDaNota.Execute(, IDNota, adCmdStoredProc)
        With rstItensDaNota
              If .RecordCount > 0 Then
                 .MoveFirst
                 contadorH = 1
                 Dim Quant As Integer
                 Dim axQuant As String
                 Dim AxTotal As Double
                 Dim axCST As String
                 Dim TotalImpostosAproximados As Double
                 Dim ImpostoAproximado As Double
                 Do While Not .EOF
                    Quant = IIf(!Quantidade = 0, 1, !Quantidade)
                    axQuant = CDbl(Trim(Quant) + ",0000")
                    AxTotal = Quant * !Valor
                    If F_OnlyNumbers(axCFOP) = "5102" Or F_OnlyNumbers(axCFOP) = "6102" Or F_OnlyNumbers(axCFOP) = "5202" Then
                            If Len(Trim(rstCliente!CNPJ)) >= 18 Then
                               axCST = "101"
                            Else
                               axCST = "101"
                            End If
                    End If
                    If F_OnlyNumbers(axCFOP) = "5405" Then
                        axCST = "500"
                    End If
                    If F_OnlyNumbers(axCFOP) = "5949" Then
                        axCST = "400"
                    End If
                    ImpostoAproximado = AxTotal * (!AliquotaIBPT / 100)
                    Print #Number, "H|" & Str(contadorH) & "| |"
                   'Print #Number, "I|" & !Codigo & "| |" & F_ChangerAccent(!Descricao) & "|" & F_OnlyNumbers(!ClassificacaoFiscal) & "| |" & F_OnlyNumbers(CboNaturezaOperacao.Text) & "|" & F_ChangerAccent(!Unidade) & "|" & Trim(axQuant) & ".0000|" & AjustaNum(!ValorUnitario, 4) & "|" & AjustaNum(AxTotal, 2) & "| |" & F_ChangerAccent(!Unidade) & "|" & AjustaNum(!Quantidade, 4) & "|" & AjustaNum(!ValorUnitario, 4) & "| | | | |1|" & AjustaNum(!ID_PedidoVendas, 0) & "|" & Str(contadorH) & "|"
                    Print #Number, "I|" & !Codigo & "| |" & F_ChangerAccent(!Descricao) & " Total aproximado de tributos federais, estaduais e  municipais: " & AjustaNum(ImpostoAproximado, 2) & "|" & F_OnlyNumbers(!NCM) & "| |" & F_OnlyNumbers(axCFOP) & "|" & F_ChangerAccent(!Unidade) & "|" & Trim(axQuant) & ".0000|" & AjustaNum(!Valor, 4) & "|" & AjustaNum(AxTotal, 2) & "| |" & F_ChangerAccent(!Unidade) & "|" & AjustaNum(!Quantidade, 4) & "|" & AjustaNum(!Valor, 4) & "| | | | |1|" & AjustaNum(1550, 0) & "|" & Str(contadorH) & "|"
                    Print #Number, "M|"
                    Print #Number, "N|"
                    'liberar este linha se eles pagarem ICMS
                    'If !ICMS > 0 Then
                    '    vBC = !Quantidade * !Unitario
                    '    vIcms = vBC * (!ICMS / 100)
                    '    Print #Number, "N02|0|" & !CST & "|3|" & AjustaNum(vBC, 2) & "|" & AjustaNum(!ICMS, 2) & "|" & AjustaNum(vIcms, 2) & "|"
                    'Else
                        'Print #Number, "N06|0|41|"
                        If axCST = "101" Or axCST = "102" Then
                            Print #Number, "N10c|0|" & axCST & "|" & AjustaNum(axCreditoICMS, 2) & "|" & AjustaNum(AxTotal * (axCreditoICMS / 100), 2) & "|"
                        End If
                        If axCST = "400" Then
                           Print #Number, "N10d|0|400|"
                        End If
                        If axCST = "500" Then
                           Print #Number, "N10g|0|500||||"
                        End If
                        TotalCreditoICMS = TotalCreditoICMS + AxTotal * (axCreditoICMS / 100)
                    'End If
                    
                    Print #Number, "O| | | | |999|"
                    Print #Number, "O08|53|"
                    Print #Number, "Q|"
                    Print #Number, "Q04|07|"
        
                    Print #Number, "S|"
                    Print #Number, "S04|07|"
                    TotalProduto = TotalProduto + AxTotal
                    
                    contadorH = contadorH + 1
                    TotalImpostosAproximados = TotalImpostosAproximados + ImpostoAproximado
                    .MoveNext
                 Loop
              End If
        End With
        
        Print #Number, "W|"
        Print #Number, "W02|" & AjustaNum(TxtBaseICMS.Text, 2) & "|" & AjustaNum(TxtValorIcms.Text, 2) & "|0.00|0.00|" & AjustaNum(TotalProduto, 2) & "|" & AjustaNum(TxtValorFrete.Text, 2) & "|" & AjustaNum(TxtValorSeguro.Text, 2) & "|0.00|0.00|0.00|0.00|0.00|" & AjustaNum(TxtOutrasDespesas.Text, 2) & "|" & AjustaNum((TotalProduto + TotalIPI + TxtValorFrete.Text + TxtValorSeguro.Text + TxtOutrasDespesas.Text), 2) & "|"
        Print #Number, "X|" & IIf(OptFrete(0).Value, "1", "0") & "|"
        
        Dim rstTransportadora As New ADODB.Recordset
        Dim cmdTransportadora As New ADODB.Command
        Set cmdTransportadora.ActiveConnection = CnnConexao
            cmdTransportadora.CommandText = "SP_ReturnCadastroTransportadoras"
        Set rstTransportadora = cmdTransportadora.Execute(, CboTransportadoras.ID, adCmdStoredProc)
        With rstTransportadora
              If .RecordCount > 0 Then
                 .MoveFirst
                 'Print #Number, "X03|" & F_ChangerAccent(!Nome) & "| | | | | | |"
                   If rstTransportadora!Nome = "O PROPRIO" Or rstTransportadora!Nome = "NOSSO CARRO" Then
                       Print #Number, "X03|" + Trim(F_ChangerAccent(rstTransportadora!Nome)) & "| | | | | | |;"
                   Else
                   
                       Print #Number, "X03|" + Trim(F_ChangerAccent(rstTransportadora!Nome)) & "| |" & Trim(IIf(IsNull(rstTransportadora!Endereco), Null, F_ChangerAccent(rstTransportadora!Endereco))) & "| |" & IIf(IsNull(rstTransportadora!Cidade), Null, Trim(F_ChangerAccent(rstTransportadora!Cidade))) & "| | |;"
                   End If
                   If Len(Trim(rstTransportadora!CNPJ)) >= 14 Then
                          Print #Number, "X04|" + Trim(F_OnlyNumbers(rstTransportadora!CNPJ)) + "| | | | | | |"
                    Else
                          'If rstTransportadora!CNPJ = Null Or Trim(F_ChangerAccent(rstTransportadora!Nome)) = "O PROPRIO" Then
                              Print #Number, "X05| | | | | | | |"
                          'Else
                          '    Print #Number, "X05|" + IIf(IsNull(rstTransportadora!CNPJ), Null, Trim(F_OnlyNumbers(rstTransportadora!CNPJ))) + "| | | | | | |"
                          'End If
                    End If
             End If
        End With
        If Not IsNull(TxtPlacaVeiculo.Text) Then
           'Print #Number, "X18|" & TxtPlacaVeiculo.Text & "|SP|"
        End If
        'Print #Number, "X22|" & F_OnlyNumbers(TxtPlacaVeiculo.Text) & "|SP| |"
        Print #Number, "X26|" & TxtQuantidade.Text & "|" & TxtEspecie.Text & "|" & TxtMarca.Text & "| |" & AjustaNum(TxtPesoBruto.Text, 3) & "|" & AjustaNum(TxtPesoLiquido.Text, 3) & "|"
        
        'Duplicatas
        Print #Number, "Y|"
       'Print #Number, "Y02|" & vbCrLfTxtNotaFiscal.Text & "A" & "|" & Format(ActDataVencimento1.Text, "YYYY-MM-DD") & "|" & AjustaNum(TxtValor1.Text, 2) & "|"
        If Val(TxtValor1.Text) > 0 And ActDataVencimento1.Text <> vbNullString Then
               Print #Number, "Y07|" & TxtNotaFiscal.Text & "A" & "|" & Format(ActDataVencimento1.Text, "YYYY-MM-DD") & "|" & AjustaNum(TxtValor1.Text, 2) & "|"
               vObs = "VENCIMENTOS : " & TxtNotaFiscal.Text & "A" & "  " & ActDataVencimento1.Text & " R$ " & AjustaNum(TxtValor1.Text, 2) & " "
        End If
        If Val(TxtValor2.Text) > 0 Then
               Print #Number, "Y07|" & TxtNotaFiscal.Text & "B" & "|" & Format(ActDataVencimento2.Text, "YYYY-MM-DD") & "|" & AjustaNum(TxtValor2.Text, 2) & "|"
               vObs = vObs & TxtNotaFiscal.Text & "B" & "  " & ActDataVencimento2.Text & " R$ " & AjustaNum(TxtValor2.Text, 2) & " "
        End If
        If Val(TxtValor3.Text) > 0 Then
               Print #Number, "Y07|" & TxtNotaFiscal.Text & "C" & "|" & Format(ActDataVencimento3.Text, "YYYY-MM-DD") & "|" & AjustaNum(TxtValor3.Text, 2) & "|"
               vObs = vObs & TxtNotaFiscal.Text & "C" & "  " & ActDataVencimento3.Text & " R$ " & AjustaNum(TxtValor3.Text, 2) & " "
        End If
        If Val(TxtValor4.Text) > 0 Then
               Print #Number, "Y07|" & TxtNotaFiscal.Text & "D" & "|" & Format(ActDataVencimento4.Text, "YYYY-MM-DD") & "|" & AjustaNum(TxtValor4.Text, 2) & "|"
               vObs = vObs & TxtNotaFiscal.Text & "D" & "  " & ActDataVencimento4.Text & " R$ " & AjustaNum(TxtValor4.Text, 2) & " "
        End If
        'If TxtBaseICMS.Text = 0 Then
            'Print #Number, "Z||Mercadorias Isentas conforme Art. 2 Inciso do Decreto 53,.480 de 25.09.08 e artigo 140, do Anexo I, do oDecreto 45490/00 do RICMS Sao Paulo"
           'Print #Number, "Z||DOCUMENTO EMITIDO POR EMPRESA ME OU EPP. OPTANTE PELO SIMPLES NACIONAL NAO GERA DIREITO A CREDITO FISCAL DE IPI " & vObs
            TextoCredito = ""
            If axCST = "101" Then
               TextoCredito = "PERMITE APROVEITAMENTO DE CREDITO DE ICMS NO VALOR DE R$ " & AjustaNum(TotalCreditoICMS, 2) & " REFERENTE A ALIQUOTA DE " & AjustaNum(axCreditoICMS, 2) & " % (art. 23 da LC 123/2006. "
            End If
            Print #Number, "Z||" & TextoCredito & " EMITIDO POR EMPRESA ME OU EPP. OPTANTE PELO SIMPLES NACIONAL NAO GERA DIREITO A CREDITO FISCAL DE ICMS E IPI." & Space(15) & " Total aproximado de tributos federais, estaduais e municipais " & Format(TotalImpostosAproximados, cMaskCurrency) & "Obra: " & txtObra.Text
       'End If
        Print #Number, "Z04|EMAIL|" & rstEmpresa!EmailEmpresa & "|"
        Close #Number
        
        Resultado = Dir$(CaminhoNFe & "NF" & TxtNotaFiscal.Text & "_INFO.txt")
        If Resultado <> "" Then Kill CaminhoNFe & "*.txt"
        TxtNotaFiscal.Text = F_Zero(TxtNotaFiscal.Text, 5)
        Open CaminhoNFe & "NF" & TxtNotaFiscal.Text & "_INFO.txt" For Append As #Number
        
       ' Resultado = Dir$("C:\Nfe\NF" & TxtNotaFiscal.Text & "_INFO.txt")
       ' If Resultado <> "" Then Kill "c:\Nfe\*.txt"
       ' TxtNotaFiscal.Text = F_Zero(TxtNotaFiscal.Text, 5)
       ' Open "C:\Nfe\NF" & TxtNotaFiscal.Text & "_INFO.txt" For Append As #Number
        
        Print #Number, "NOTAFISCAL|" & TxtNotaFiscal.Text & "|" & CodigoAleatorio
        Close #Number
        
        MsgBox "Arquivo NF " & TxtNotaFiscal.Text & ".txt" & " gerado com sucesso!", vbOKOnly + vbInformation, "Atenção"
        Exit Sub
        
SArquivoERRO:
      'MsgBox "Erro ao criar o arquivo para Nota Fiscal Eletronica. Chame o suporte técnico.", vbInformation
       FrameNFErro.Visible = True
       FrameNFErro.Top = 0
       S_EndOFMessage
End Sub

Private Function FcNF()
        On Error GoTo errorFcNF

        FcNF = F_OnlyNumbers(Left(actDataEmissao.Text, 5)) & F_Zero(CStr(IDNota), 5)
        
        Exit Function
        
errorFcNF:


End Function
Private Function CriaChaveNFe(UF As String, Ano As String, Mes As String, CNPJ As String, modelo As String, serie As String, numero As String, TPEmis As String, CodigoSeguranca As String)
      
      Dim DigitoVerificador As String
      Dim Resultado As String
      
      Resultado = UF & Ano & Mes & CNPJ & modelo & serie & numero & TPEmis & CodigoSeguranca
      
      DigitoVerificador = FCalculaModulo11(Resultado)
      
      Resultado = Resultado & DigitoVerificador
      
      CriaChaveNFe = Resultado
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

Private Sub SDadosContrato()
        If TxtContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato e do sub contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         
         Rem *** CARREGANDO DADOS DO CONTRATO ***
         Dim rstDadosContrato As New ADODB.Recordset
         Dim cmdDadosContrato As New ADODB.Command
         
         Set cmdDadosContrato.ActiveConnection = CnnConexao
             cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
         Set rstDadosContrato = cmdDadosContrato.Execute(, TxtContrato.Text, adCmdStoredProc)
         With rstDadosContrato
                STitle
                If .RecordCount > 0 Then
                
                    'vrtIDOrcamento = IIf(IsNull(!ID_Orcamento), vbNullString, !ID_Orcamento)
                    txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                    TxtNomeCliente.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                    txtObra.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                    IDCliente = !ID_Cliente
                    IDObra = !ID_Obra
                Else
                     S_ErroBox "Contrato não encontrado.", _
                               "Informe numero de contrato existente.", _
                               "Consistência de Dados"
                      Exit Sub
                
                End If
         End With
         S_EndOFMessage
End Sub

Private Sub SEquipamentosContrato()
 
         If TxtContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         
         STitle
         
         Rem *** CARREGANDO EQUIPAMENTOS DO CONTRATO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContrato"
         Set rstEquipamentos = cmdEquipamentos.Execute(, TxtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) Then
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!CST), vbNullString, !CST)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = Format(IIf(IsNull(!AliquotaIBPT), 0, !AliquotaIBPT), cMaskCurrency)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = IIf(IsNull(!Quantidade), 0, !Quantidade)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = Format(IIf(IsNull(!Preco), 0, !Preco), cMaskCurrency)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 10) = Format(IIf(IsNull(!TotalVenda), 0, !TotalVenda), cMaskCurrency)
                                    MSHFlexGrid.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid

         Rem *** CARREGANDO ACESSÓRIOS DO CONTRATO ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim cmdAcessorios As New ADODB.Command
         
         Set cmdAcessorios.ActiveConnection = CnnConexao
             cmdAcessorios.CommandText = "SPVendas_ReturnAcessoriosContrato"
         Set rstAcessorios = cmdAcessorios.Execute(, TxtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstAcessorios
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Acessorio) Then
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Acessorio
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = vbNullString
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!CST), vbNullString, !CST)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = Format(IIf(IsNull(!AliquotaIBPT), 0, !AliquotaIBPT), cMaskCurrency)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = IIf(IsNull(!Quantidade), vbNullString, !Quantidade)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 10) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                    MSHFlexGrid.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid

         SCalculoNota
End Sub


