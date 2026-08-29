VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ConsultaPatrimonios 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Patrimônios"
   ClientHeight    =   8565
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14955
   Icon            =   "Consulta_Patrimonios.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8565
   ScaleWidth      =   14955
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14895
      Begin VB.TextBox txtTotalDisponivel 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   13680
         MaxLength       =   30
         TabIndex        =   27
         ToolTipText     =   "Total Disponivel"
         Top             =   8160
         Width           =   1095
      End
      Begin VB.TextBox txtTotalLocado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   11160
         MaxLength       =   30
         TabIndex        =   26
         ToolTipText     =   "Total em Obras"
         Top             =   8160
         Width           =   1095
      End
      Begin VB.TextBox txtTotalEstoque 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   8760
         MaxLength       =   30
         TabIndex        =   23
         ToolTipText     =   "Total de Estoque"
         Top             =   8160
         Width           =   1095
      End
      Begin VB.Frame Frame8 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   2055
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   14655
         Begin VB.Frame Frame1 
            Caption         =   "Filtrar"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   855
            Left            =   120
            TabIndex        =   10
            Top             =   960
            Width           =   12255
            Begin VB.OptionButton OptFiltrar 
               Caption         =   "Vencendo"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   495
               Index           =   5
               Left            =   8160
               TabIndex        =   22
               Top             =   240
               Width           =   1695
            End
            Begin VB.OptionButton OptFiltrar 
               Caption         =   "Inutilizado"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   495
               Index           =   4
               Left            =   10320
               TabIndex        =   15
               Top             =   240
               Visible         =   0   'False
               Width           =   1695
            End
            Begin VB.OptionButton OptFiltrar 
               Caption         =   "Manutenção"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   495
               Index           =   3
               Left            =   6000
               TabIndex        =   14
               Top             =   240
               Width           =   1695
            End
            Begin VB.OptionButton OptFiltrar 
               Caption         =   "Locados"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   495
               Index           =   2
               Left            =   4080
               TabIndex        =   13
               Top             =   240
               Width           =   1335
            End
            Begin VB.OptionButton OptFiltrar 
               Caption         =   "Disponiveis"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   495
               Index           =   1
               Left            =   1920
               TabIndex        =   12
               Top             =   240
               Width           =   1695
            End
            Begin VB.OptionButton OptFiltrar 
               Caption         =   "Todos"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   495
               Index           =   0
               Left            =   240
               TabIndex        =   11
               Top             =   240
               Value           =   -1  'True
               Width           =   1335
            End
         End
         Begin VB.TextBox txtDescricaoEquipamento 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   100
            TabIndex        =   8
            ToolTipText     =   "Informe o o Equipamento ou parte dele e tecle Enter"
            Top             =   360
            Width           =   10695
         End
         Begin VB.TextBox txtPatrimonio 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   120
            MaxLength       =   30
            TabIndex        =   6
            ToolTipText     =   "Informe o Patrimônio ou parte dele e tecle enter"
            Top             =   360
            Width           =   1455
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   1
            Left            =   12600
            TabIndex        =   2
            ToolTipText     =   "Pesquisar Clientes "
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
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
            Picture         =   "Consulta_Patrimonios.frx":1CFA
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   2
            Left            =   12600
            TabIndex        =   3
            ToolTipText     =   "Retirar Filtro"
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Retirar Filtro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Consulta_Patrimonios.frx":1F03
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   12600
            TabIndex        =   4
            ToolTipText     =   "Sair da consulta"
            Top             =   1440
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Sair             "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Consulta_Patrimonios.frx":20EC
            BackColor       =   14215660
         End
         Begin VB.Label labProduto 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição do Equipamento"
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
            Left            =   1680
            TabIndex        =   9
            Top             =   120
            Width           =   2610
         End
         Begin VB.Label labProduto 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Patrimônio"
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
            Index           =   18
            Left            =   120
            TabIndex        =   7
            Top             =   120
            Width           =   1020
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   5775
         Left            =   120
         TabIndex        =   5
         Top             =   2280
         Width           =   14655
         _ExtentX        =   25850
         _ExtentY        =   10186
         _Version        =   393216
         ForeColorFixed  =   8388608
         ScrollBars      =   2
         AllowUserResizing=   1
         Appearance      =   0
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Disponivel:"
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
         Height          =   435
         Left            =   12360
         TabIndex        =   29
         ToolTipText     =   "Loc"
         Top             =   8160
         Width           =   1455
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Locado:"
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
         Height          =   435
         Left            =   9960
         TabIndex        =   28
         ToolTipText     =   "Loc"
         Top             =   8160
         Width           =   1455
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Estoque:"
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
         Height          =   435
         Left            =   7560
         TabIndex        =   24
         ToolTipText     =   "Loc"
         Top             =   8160
         Width           =   1455
      End
      Begin VB.Label lblInutilizado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H0000FFFF&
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
         Left            =   4920
         TabIndex        =   21
         Top             =   8160
         Width           =   375
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Inutilizado"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF8080&
         Height          =   435
         Left            =   4440
         TabIndex        =   20
         ToolTipText     =   "Loc"
         Top             =   8160
         Width           =   2895
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Em Manutenção"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   2640
         TabIndex        =   19
         ToolTipText     =   "Loc"
         Top             =   8160
         Width           =   1575
      End
      Begin VB.Label lblEmManutencao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H000000FF&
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
         Left            =   2160
         TabIndex        =   18
         Top             =   8160
         Width           =   375
      End
      Begin VB.Label LblEquipamentosDevolvidos 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Locados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   480
         TabIndex        =   17
         ToolTipText     =   "Loc"
         Top             =   8160
         Width           =   1455
      End
      Begin VB.Label lblLocados 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H000080FF&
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
         Left            =   240
         TabIndex        =   16
         Top             =   8160
         Width           =   375
      End
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Estoque:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   435
      Left            =   0
      TabIndex        =   25
      ToolTipText     =   "Loc"
      Top             =   14400
      Width           =   1455
   End
End
Attribute VB_Name = "ConsultaPatrimonios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Filtrar()

                        On Error GoTo ErrFiltrar
                        
                        Dim Equipamento As String
                        Dim DataInicial As String
                        Dim DataFinal As String
                        Dim TotalEstoque As Integer
                        Dim TotalDisponivel As Integer
                        Dim TotalLocado As Integer
                        If txtPatrimonio.Text = "" And txtDescricaoEquipamento.Text = "" Then
                              MsgBox "Campos para pesquisa não preenchidos. Defina o que deseja pesquisar. ", vbExclamation, "Consistencia de Pesquisa"
                              Exit Sub
                        End If
 
                        Dim Consulta As String
                        Dim Parametro As String
                        Dim rstPesquisarEventos As New ADODB.Recordset
                        Dim cmdPesquisarEventos As New ADODB.Command
                       
                        If txtPatrimonio.Text <> "" And OptFiltrar(0).Value Then Consulta = "SP_ReturnConsultaPatrimonio"
                        If txtPatrimonio.Text <> "" And OptFiltrar(1).Value Then Consulta = "SP_ReturnConsultaPatrimonioDisponiveis"
                        If txtPatrimonio.Text <> "" And OptFiltrar(2).Value Then Consulta = "SP_ReturnConsultaPatrimonioLocados"
                        If txtPatrimonio.Text <> "" And OptFiltrar(3).Value Then Consulta = "SP_ReturnConsultaPatrimonioManutenção"
                        If txtPatrimonio.Text <> "" And OptFiltrar(4).Value Then Consulta = "SP_ReturnConsultaPatrimonioInutilizados"
                        
                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(0).Value Then Consulta = "SP_ReturnConsultaEquipamentos"
                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(1).Value Then Consulta = "SP_ReturnConsultaEquipamentosDisponiveis"
                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(2).Value Then Consulta = "SP_ReturnConsultaEquipamentosLocados"
                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(3).Value Then Consulta = "SP_ReturnConsultaEquipamentosManutenção"
                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(4).Value Then Consulta = "SP_ReturnConsultaEquipamentosInutilizados"
                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(5).Value Then Consulta = "SP_ReturnConsultaEquipamentosAVencer"
                        
                        If Consulta = "" Then
                           MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                           Exit Sub
                        End If
                        If txtDescricaoEquipamento.Text <> "" Then
                           Equipamento = txtDescricaoEquipamento.Text
                        Else
                           Equipamento = txtPatrimonio.Text
                        End If
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = Consulta
                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(5).Value Then
                                DataInicial = Str(CDate(Date - 5))
                                DataFinal = Str(CDate(Date + 5))
                                Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(Equipamento & "%", DataInicial, DataFinal), adCmdStoredProc)
                        Else
                                
                                Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Equipamento & "%", adCmdStoredProc)
                        End If
                        With rstPesquisarEventos
                             STitle
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                       
                                        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(5).Value Then
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = !Codigo
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                                        Else
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                If !FlagControlarEstoque Then
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Estoque), vbNullString, !Estoque)
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Locado), vbNullString, !Locado)
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Disponivel), vbNullString, !Disponivel)
                                                    
                                                Else
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = "1"
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(!ID_Pedido = 0, 0, 1)
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(!ID_Pedido = 0, 1, 0)
                                                End If
                                                If !FlagManutencao Then
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = "0"
                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = "0"
                                                   
                                                End If
                                                                                                 
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = !ID_Pedido
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(!FlagManutencao, 1, 0)
                                                If OptFiltrar(3).Value Then MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = "1"
                                                TotalEstoque = TotalEstoque + MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4)
                                                TotalLocado = TotalLocado + MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5)
                                                TotalDisponivel = TotalDisponivel + MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6)
                                        End If
                                        
                                        MSHFlexGridConsultas.AddItem vbNullString
                                        
                                        .MoveNext
                                Loop
                             End If
                        End With
                        If Not OptFiltrar(1).Value Then SCorStatus
                        txtTotalEstoque = TotalEstoque
                        txtTotalLocado = TotalLocado
                        txtTotalDisponivel = TotalDisponivel

ErrFiltrar:
         S_EndOFMessage
End Sub
Private Sub SCorStatus()
         Dim CountFor As Integer
         
         With MSHFlexGridConsultas
              For CountFor = 1 To .Rows - 1
                 If .TextMatrix(CountFor, 8) = "1" Then
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountFor
                              .Col = CountForColors
                              .CellFontBold = True
                              .CellForeColor = RGB(255, 215, 0)
                              .CellBackColor = RGB(255, 0, 0)
                          Next
                 
                 Else
                    If .TextMatrix(CountFor, 7) <> "0" Then
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountFor
                              .Col = CountForColors
                              .CellFontBold = True
                              .CellForeColor = RGB(46, 139, 87)
                              .CellBackColor = RGB(255, 165, 0)
                          Next
                       Else
'                          For CountForColors = 1 To .Cols - 1
'                              .Row = CountFor
'                              .Col = CountForColors
'                              .CellFontBold = False
'                          Next
                       End If
                 End If
              Next
         End With
         
         
End Sub

Private Sub DesfazerFiltro()
          Dim Controles As Control
          For Each Controles In Me.Controls
              If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
          Next
          STitle
          txtPatrimonio.SetFocus
          Exit Sub
        
trata_erro:
        MsgBox Err.Description
ErrorImport:
       S_EndOFMessage
End Sub

Private Sub STitle()
        If txtDescricaoEquipamento.Text <> "" And OptFiltrar(5).Value Then
                With MSHFlexGridConsultas
                    .Clear: .Rows = 2: .Cols = 9: .Row = 0
                    .Col = 0: .Text = "": .ColWidth(0) = 0
                    .Col = 1: .Text = "Codigo.": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                    .Col = 2: .Text = "Patrimonio": .ColWidth(2) = 2000: .ColAlignment(2) = flexAlignLeftCenter
                    .Col = 3: .Text = "Descrição": .ColWidth(3) = 4680: .ColAlignment(3) = flexAlignLeftCenter
                    .Col = 4: .Text = "Cliente": .ColWidth(4) = 4000: .ColAlignment(4) = flexAlignLeftCenter
                    .Col = 5: .Text = "Contrato": .ColWidth(5) = 1000: .ColAlignment(5) = flexAlignLeftCenter
                    .Col = 6: .Text = "Vencimento": .ColWidth(6) = 1500: .ColAlignment(6) = flexAlignCenterCenter
                    .Col = 7: .Text = "Pedido": .ColWidth(7) = 0
                    .Col = 8: .Text = "FlagManutencao": .ColWidth(8) = 0
                End With
        Else
                With MSHFlexGridConsultas
                    .Clear: .Rows = 2: .Cols = 9: .Row = 0
                    .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                    .Col = 1: .Text = "Codigo.": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                    .Col = 2: .Text = "Patrimonio": .ColWidth(2) = 2500: .ColAlignment(2) = flexAlignLeftCenter
                    .Col = 3: .Text = "Descrição": .ColWidth(3) = 5680: .ColAlignment(3) = flexAlignLeftCenter
                    .Col = 4: .Text = "Estoque": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignRightCenter
                    .Col = 5: .Text = "Qt.Locada": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
                    .Col = 6: .Text = "Disponivel": .ColWidth(6) = 1500: .ColAlignment(6) = flexAlignRightCenter
                    .Col = 7: .Text = "Pedido": .ColWidth(7) = 0
                    .Col = 8: .Text = "FlagManutencao": .ColWidth(8) = 0
                End With
        
        End If
        S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FInicializador(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Tela de Eventos..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  S_BackColor Me
                  Me.Top = 60
                  Show
                  lblInutilizado.BackColor = &HFFFF&
                  lblEmManutencao.BackColor = &HFF&
                  lblLocados.BackColor = &H80FF&
                  STitle
                  txtPatrimonio.SetFocus
        S_EndOFMessage
        Exit Sub
            
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        Select Case Index
               Case 0: SToExit
               Case 1: Filtrar
               Case 2: DesfazerFiltro
        End Select
End Sub


Private Sub MSHFlexGridConsultas_DblClick()
            With MSHFlexGridConsultas
                 If .TextMatrix(.Row, 0) = "" Then Exit Sub
                 If OptFiltrar(5).Value Then
                      VendasOrcamentos.txtAutomatico.Text = .TextMatrix(.Row, 0)
                 Else
                      VendasProdutos.txtAutomatico.Text = .TextMatrix(.Row, 0)
                 End If
            End With
End Sub

Private Sub OptFiltrar_Click(Index As Integer)
        Filtrar
End Sub


Private Sub txtDescricaoEquipamento_GotFocus()
            With txtDescricaoEquipamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricaoEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then Filtrar
End Sub

Private Sub txtDescricaoEquipamento_LostFocus()
        txtDescricaoEquipamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtPatrimonio_GotFocus()
        With txtPatrimonio
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPatrimonio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then Filtrar
End Sub

Private Sub txtPatrimonio_LostFocus()
        txtPatrimonio.BackColor = IniColorLostFocus
End Sub
