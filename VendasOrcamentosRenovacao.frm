VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasOrcamentosRenovacao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Renovação de Contratos"
   ClientHeight    =   8295
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   16455
   Icon            =   "VendasOrcamentosRenovacao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8295
   ScaleWidth      =   16455
   ShowInTaskbar   =   0   'False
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
      Height          =   8415
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   16455
      Begin VB.CommandButton cmdSearch 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   4800
         TabIndex        =   20
         ToolTipText     =   "Pesquisar Contrato por Cliente"
         Top             =   1200
         Width           =   375
      End
      Begin VB.TextBox txtSituacao 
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
         ForeColor       =   &H00404040&
         Height          =   300
         Left            =   8925
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   18
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   1200
         Width           =   1455
      End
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
         TabIndex        =   5
         Tag             =   "C"
         ToolTipText     =   "Informe o Contrato"
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox txtVencimentoRenovacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   9165
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   4
         ToolTipText     =   "Vencimento da Locação"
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
         TabIndex        =   3
         ToolTipText     =   "Dias de Locação"
         Top             =   2640
         Width           =   735
      End
      Begin VB.TextBox txtClienteRenovacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   3285
         Locked          =   -1  'True
         TabIndex        =   2
         ToolTipText     =   "Cliente"
         Top             =   1680
         Width           =   7095
      End
      Begin VB.TextBox txtObraRenovacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   3285
         Locked          =   -1  'True
         TabIndex        =   1
         ToolTipText     =   "Obra "
         Top             =   2160
         Width           =   7095
      End
      Begin rdActiveDate.ActiveDate actDataInicioRenovacao 
         Height          =   315
         Left            =   3240
         TabIndex        =   6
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
         Height          =   4095
         Left            =   3120
         TabIndex        =   7
         Top             =   3240
         Width           =   10380
         _ExtentX        =   18309
         _ExtentY        =   7223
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
         Height          =   855
         Index           =   2
         Left            =   7200
         TabIndex        =   8
         ToolTipText     =   "Não Renovar o Contrato"
         Top             =   7485
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1508
         Caption         =   "Não Renovar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "VendasOrcamentosRenovacao.frx":3AFA
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   1
         Left            =   3600
         TabIndex        =   9
         ToolTipText     =   "Renovar o Contrato"
         Top             =   7485
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1508
         Caption         =   "Confirmar Renovação"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "VendasOrcamentosRenovacao.frx":3CE1
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   3
         Left            =   11040
         TabIndex        =   17
         ToolTipText     =   "Sair da Renovação de Contratos"
         Top             =   7485
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1508
         Caption         =   "Sair         "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "VendasOrcamentosRenovacao.frx":3EC0
         BackColor       =   14215660
         ForeColor       =   12582912
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Situação:"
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
         Left            =   7800
         TabIndex        =   19
         Top             =   1200
         Width           =   960
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Renovação de Contrato"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   720
         Index           =   1
         Left            =   5040
         TabIndex        =   16
         Top             =   360
         Width           =   6405
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   30
         Left            =   2235
         TabIndex        =   15
         Top             =   1200
         Width           =   960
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
         Index           =   31
         Left            =   7560
         TabIndex        =   14
         Top             =   2640
         Width           =   1530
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
         Index           =   5
         Left            =   5880
         TabIndex        =   13
         Top             =   2640
         Width           =   495
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data de Inicio:"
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
         Left            =   1725
         TabIndex        =   12
         Top             =   2640
         Width           =   1470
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
         Index           =   32
         Left            =   2430
         TabIndex        =   11
         Top             =   1680
         Width           =   765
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
         Index           =   33
         Left            =   2640
         TabIndex        =   10
         Top             =   2160
         Width           =   555
      End
   End
End
Attribute VB_Name = "VendasOrcamentosRenovacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstOrcamento As New ADODB.Recordset
Dim rstOrcamentoEquipamento As New ADODB.Recordset
Dim rstOrcamentoAcessorios As New ADODB.Recordset
Dim rstContratosLancados As New ADODB.Recordset
Dim cmdContratosLancados As New ADODB.Command

Private Function FOrcamento(argString As String) As Boolean
          Dim Flag As Boolean

          Let Flag = True

          Select Case argString
                
                Case "Contrato"
                      If Len(Trim(txtContratoRenovar.Text)) = 0 Then
                           S_ErroBox "Não foi informado o Contrato...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                 Case "Cliente"
                      If Len(Trim(txtClienteRenovacao.Text)) = 0 Then
                           S_ErroBox "Não foi informado o cliente do Contrato...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                      
                 Case "DataInicio"
                      If Len(Trim(actDataInicioRenovacao.Text)) = 0 Then
                           S_ErroBox "Não foi informado a data de inicio do Contrato...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                  Case "DiasRenovacao"
                      If Len(Trim(txtDiasRenovacao.Text)) = 0 Then
                           S_ErroBox "Não foi informado a quantidade de dias de locação...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                  Case "DataFimRenovacao"
                       If Len(Trim(txtVencimentoRenovacao.Text)) = 0 Then
                           S_ErroBox "Não foi informado o Vencimento da locação...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                      
                Case "Situacao"
                       If txtSituacao.Text = "ENCERRADO" Then
                           S_ErroBox "Contrato Encerrado não pode ser Renovado.", _
                                     "Informe um contrato não Encerrado.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Contrato": txtContratoRenovar.SetFocus
                    Case "Cliente": txtContratoRenovar.SetFocus
                    Case "DataInicio":  actDataInicioRenovacao.SetFocus
                    Case "Obra": txtContratoRenovar.SetFocus
                    Case "DiasRenovacao": txtDiasRenovacao.SetFocus
                    Case "DataFimRenovacao": txtDiasRenovacao.SetFocus
                    Case "Situacao": txtContratoRenovar.SetFocus
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function

Private Sub StoAbrirTabelasAuxiliares()
On Error GoTo ErrorAbrirTabelas
         Let SqlView = "Select * From Vendas_Orcamentos " & _
                            "Where Vendas_Orcamentos.FlagExclusao=False " & _
                            " order by ID_Orcamento"
       
        Set rstOrcamento = CreateObject("ADODB.RecordSet")
        Set rstOrcamento.ActiveConnection = CnnConexao
            rstOrcamento.Open SqlView, , adOpenKeyset, adCmdTable
            
        Let SqlView = "Select * From Vendas_OrcamentosEquipamento " & _
                      "Where Vendas_OrcamentosEquipamento.FlagExclusao=False "
        Set rstOrcamentoEquipamento = CreateObject("ADODB.RecordSet")
        Set rstOrcamentoEquipamento.ActiveConnection = CnnConexao
            rstOrcamentoEquipamento.Open SqlView, , adOpenKeyset, adCmdTable
        
        Let SqlView = "Select * From Vendas_OrcamentosAcessorios " & _
                      "Where Vendas_OrcamentosAcessorios.FlagExclusao=False"

        Set rstOrcamentoAcessorios = CreateObject("ADODB.RecordSet")
        Set rstOrcamentoAcessorios.ActiveConnection = CnnConexao
             rstOrcamentoAcessorios.Open SqlView, , adOpenKeyset, adCmdTable

        Exit Sub
        
ErrorAbrirTabelas:
        S_ErroBox "Tabelas Orçamentos Equipamentos e Orçamentos Acessorios não foram abertas.", _
                  "Problema ao abrir arquivos auxiliares.", _
                  "Consistencia de Dados..."
End Sub
Private Sub SRenovacaoContrato()

         On Error GoTo GoSToSaveRenovaContrato
         
         If Not FOrcamento("Cliente") Then GoTo GoSToSairRenovaContrato
         If Not FOrcamento("Obra") Then GoTo GoSToSairRenovaContrato
         If Not FOrcamento("DataInicio") Then GoTo GoSToSairRenovaContrato
         If Not FOrcamento("DiasRenovacao") Then GoTo GoSToSairRenovaContrato
         If Not FOrcamento("DataFimRenovacao") Then GoTo GoSToSairRenovaContrato
         If Not FOrcamento("Contrato") Then GoTo GoSToSairRenovaContrato
         If Not FOrcamento("Situacao") Then GoTo GoSToSairRenovaContrato
         If MsgBox("Confirma Renovação do Contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                    "Renovação de Contrato.") = vbNo Then GoTo GoSToSairRenovaContrato
                 
                 StoAbrirTabelasAuxiliares
                
                 Dim txtSubContratoRenovar As String
                 Dim IDOrcamento As Long
                 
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
                           S_ErroBox "Não foi encontrado o Contrato Informado para renovação.", _
                                     "Renovação cancelada.", _
                                     "Validação de Campos"
                           Exit Sub
                       End If
                  End With
                  'Marcando Contratos Renovados
                  SqlView = "Update Vendas_Orcamentos set FlagRenovado = true " & _
                               " Where Contrato = '" & txtContratoRenovar.Text & "'"
                  CnnConexao.Execute SqlView
                                       
                  Dim rstCalcularPrecoPeloPeriodo As New ADODB.Recordset
                  Dim sqlCalcularPrecoPeloPeriodo As String
                  Dim axCalcularPrecoPeloPeriodo As Boolean
                  Dim ValorDesconto As Double
                 
                 Let sqlCalcularPrecoPeloPeriodo = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                                   "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
            
                Set rstCalcularPrecoPeloPeriodo = CreateObject("ADODB.RecordSet")
                Set rstCalcularPrecoPeloPeriodo.ActiveConnection = CnnConexao
                    rstCalcularPrecoPeloPeriodo.Open sqlCalcularPrecoPeloPeriodo, , adOpenKeyset, adCmdTable
                axCalcularPrecoPeloPeriodo = False
                With rstCalcularPrecoPeloPeriodo
                     If .RecordCount > 0 Then
                        axCalcularPrecoPeloPeriodo = !FlagCalcularPrecoPeloPeriodo
                     End If
                End With
                
                  CnnConexao.BeginTrans
        
                  With rstOrcamento
                           ValorDesconto = rstContratosLancados!ValorDesconto
                           .AddNew
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = rstContratosLancados!ID_Cliente
                           !ID_Obra = rstContratosLancados!ID_Obras
                           !Elaborado = rstContratosLancados!Elaborado
                           !Situacao = "RENOVAÇÃO"
                           !CondicoesPagamento = rstContratosLancados!CondicoesPagamento
                           !ID_Vendedor = rstContratosLancados!ID_Vendedor
                           !ID_SubGrupo = 75
                           !ID_Banco = 0
                           !Contrato = txtContratoRenovar.Text    '
                           !subcontrato = F_Zero(Trim(Str(Val(rstContratosLancados!subcontrato) + 1)), 2)
                           !DataInicioContrato = IIf(Trim(actDataInicioRenovacao.Text) = vbNullString, Null, actDataInicioRenovacao.Text)
                           !DiasContrato = IIf(Trim(txtDiasRenovacao.Text) = vbNullString, Null, txtDiasRenovacao.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoRenovacao.Text) = vbNullString, Null, txtVencimentoRenovacao.Text)
                           !Observacao = IIf(Trim(rstContratosLancados!Observacao) = vbNullString, Null, rstContratosLancados!Observacao)
                           !SubLocacao = IIf(Trim(rstContratosLancados!SubLocacao) = vbNullString, Null, rstContratosLancados!SubLocacao)
                           !ValorDesconto = CDbl(IIf(Trim(rstContratosLancados!ValorDesconto) = vbNullString, "0", rstContratosLancados!ValorDesconto))
                           !TotalEquipamento = CDbl(IIf(Trim(rstContratosLancados!TotalEquipamento) = vbNullString, "0", rstContratosLancados!TotalEquipamento))
                           !TotalAcessorios = CDbl(IIf(Trim(rstContratosLancados!TotalAcessorios) = vbNullString, "0", rstContratosLancados!TotalAcessorios))
                           !TotalOrcamento = CDbl(IIf(Trim(rstContratosLancados!TotalOrcamento) = vbNullString, "0", rstContratosLancados!TotalOrcamento))
                           !FretePorConta = rstContratosLancados!FretePorConta
                           !DataEntrega = IIf(Trim(rstContratosLancados!DataEntrega) = vbNullString, Null, rstContratosLancados!DataEntrega)
                           !ID_Transportadora = rstContratosLancados!ID_Transportadora
                           !ID_NaturezaOperação = rstContratosLancados!ID_NaturezaOperação
                           !ValorFrete = 0
                           !ValorSeguro = 0
                           !Comprador = IIf(Trim(rstContratosLancados!Comprador) = vbNullString, Null, rstContratosLancados!Comprador)
                           !ObservacaoFatura = IIf(Trim(rstContratosLancados!ObservacaoFatura) = vbNullString, Null, rstContratosLancados!ObservacaoFatura)
                           !LocalEntrega = IIf(Trim(rstContratosLancados!LocalEntrega) = vbNullString, Null, rstContratosLancados!LocalEntrega)
                           !NumeroFatura = Null
                           !VencimentoFatura = Null
                           !FlagFaturaUnificada = False
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           Let IDOrcamento = !ID_Orcamento
                           txtSubContratoRenovar = Str(Val(rstContratosLancados!subcontrato) + 1)
               End With
               
               S_Message "Gravando os detalhes do Pedido"
               Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
               Dim FlagTemEquipamentos As Boolean
               Dim ValorUnitario As Double
               Dim QuantidadeDevolvida As Integer
               
               Dim rstEquipamentos As New ADODB.Recordset
               Dim cmdEquipamentos As New ADODB.Command
         
               Set cmdEquipamentos.ActiveConnection = CnnConexao
                   cmdEquipamentos.CommandText = "SP_ReturnContratosRenovacaoEquipamentos"
               Set rstEquipamentos = cmdEquipamentos.Execute(, MSHFlexGridRenovacao.TextMatrix(1, 0), adCmdStoredProc)
               Dim TotalEquipamento As Double
               Dim TotalAcessorio As Double
               Dim TotalOrcamento As Double
               With rstEquipamentos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                            FlagTemEquipamentos = True
                            QuantidadeDevolvida = 0
                            ValorUnitario = 0
                            If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                            If Not IsNull(!ID_Equipamento) And (!quantidade - QuantidadeDevolvida) > 0 Then
                                    If axCalcularPrecoPeloPeriodo And txtDiasRenovacao.Text <> MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Row, 3) Then
                                       ValorUnitario = FReturnValorFaixa(!ID_Equipamento, txtDiasRenovacao.Text)
                                       If ValorUnitario = 0 Then ValorUnitario = !Valor
                                    Else
                                        ValorUnitario = !Valor
                                    End If
                                    rstOrcamentoEquipamento.AddNew
                                    rstOrcamentoEquipamento!ID_Empresa = EmpresaID
                                    rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                    rstOrcamentoEquipamento!ID_Equipamento = !ID_Equipamento
                                    rstOrcamentoEquipamento!Codigo = !Codigo
                                    rstOrcamentoEquipamento!Descricao = !Descricao
                                    rstOrcamentoEquipamento!PATRIMONIO = !PATRIMONIO
                                    rstOrcamentoEquipamento!UnidadeMedida = !UnidadeMedida
                                    rstOrcamentoEquipamento!Preco = !Preco
                                    rstOrcamentoEquipamento!quantidade = !quantidade - QuantidadeDevolvida
                                    rstOrcamentoEquipamento!QuantidadeDevolvida = 0
                                    rstOrcamentoEquipamento!Valor = Replace(Replace(ValorUnitario, ".", ""), ",", ".")
                                    rstOrcamentoEquipamento!Desconto = 0
                                    rstOrcamentoEquipamento!Total = (!quantidade - QuantidadeDevolvida) * ValorUnitario
                                    rstOrcamentoEquipamento!DataCadastro = Date
                                    rstOrcamentoEquipamento.Update
                                    rstOrcamentoEquipamento.Requery
                                    TotalEquipamento = TotalEquipamento + ((!quantidade - QuantidadeDevolvida) * ValorUnitario)
                                    
                                    Dim AxContratoRenovar As String
                                    AxContratoRenovar = txtContratoRenovar.Text & "/" & txtSubContratoRenovar
                                    
                                    CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Pedido = " & IDOrcamento & ", " & _
                                                       " ID_Obra = " & rstContratosLancados!ID_Obras & ", " & _
                                                       " ID_Cliente = " & rstContratosLancados!ID_Cliente & ", " & _
                                                       " Contrato = '" & AxContratoRenovar & "' " & _
                                                       " Where ID_Produto = " & !ID_Equipamento & " and Patrimonio = '" & !PATRIMONIO & "'"
                                                       
                            
                            End If
                            .MoveNext
                          Loop
                     End If
                      
               End With
            
               
               
               
               Rem *** CARREGANDO ACESSÓRIOS ***
               Dim rstAcessorios As New ADODB.Recordset
               Dim CmdAcessorios As New ADODB.Command
         
               Set CmdAcessorios.ActiveConnection = CnnConexao
                   CmdAcessorios.CommandText = "SP_ReturnContratosRenovacaoAcessorios"
               Set rstAcessorios = CmdAcessorios.Execute(, MSHFlexGridRenovacao.TextMatrix(1, 0), adCmdStoredProc)
               With rstAcessorios
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                If Not IsNull(!ID_Acessorio) And Not IsNull(!Valor) And Not IsNull(!quantidade) Then
                                      FlagTemEquipamentos = True
                                      QuantidadeDevolvida = 0
                                      If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                                
                                      rstOrcamentoAcessorios.AddNew
                                      rstOrcamentoAcessorios!ID_Empresa = EmpresaID
                                      rstOrcamentoAcessorios!ID_Orcamento = IDOrcamento
                                      rstOrcamentoAcessorios!ID_Acessorio = !ID_Acessorio
                                      rstOrcamentoAcessorios!Codigo = !Codigo
                                      rstOrcamentoAcessorios!Descricao = !Descricao
                                      rstOrcamentoAcessorios!Unidade = !Unidade
                                      rstOrcamentoAcessorios!quantidade = !quantidade - QuantidadeDevolvida
                                      rstOrcamentoAcessorios!Valor = IIf(IsNull(!Valor), 0, !Valor)
                                      rstOrcamentoAcessorios!Desconto = 0
                                      rstOrcamentoAcessorios!Total = !Valor * (!quantidade - QuantidadeDevolvida)
                                      rstOrcamentoAcessorios!DataCadastro = Date
                                      TotalAcessorio = TotalAcessorio + (!Valor * (!quantidade - QuantidadeDevolvida))
                                      rstOrcamentoAcessorios.Update
                                End If
                                .MoveNext
                          Loop
                     End If
                      
               End With
               TotalOrcamento = TotalEquipamento + TotalAcessorio - ValorDesconto
               SqlView = "Update Vendas_Orcamentos set TotalOrcamento = " & Replace(Replace(TotalOrcamento, ".", ""), ",", ".") & _
                         ", TotalEquipamento = " & Replace(Replace(TotalEquipamento, ".", ""), ",", ".") & _
                         ", TotalAcessorios = " & Replace(Replace(TotalAcessorio, ".", ""), ",", ".") & _
                         " Where ID_Orcamento  = " & IDOrcamento
               CnnConexao.Execute SqlView
               rstOrcamentoEquipamento.Close
               Set rstOrcamentoEquipamento = Nothing
               rstOrcamentoAcessorios.Close
               Set rstOrcamentoAcessorios = Nothing
               rstOrcamento.Close
               Set rstOrcamento = Nothing
              
               If FlagTemEquipamentos Then
                   MsgBox "Renovação de Contrato Realizada com Sucesso!", vbExclamation + vbOKOnly, "Renovação de Contrato"
                   CnnConexao.CommitTrans
                   If MsgBox("Deseja abrir o Novo Contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                              "Renovação de Contrato.") = vbNo Then
                      GoTo GoSToSairRenovaContrato
                   Else
                        SToExit
                        VendasOrcamentos.txtAutomatico.Text = IDOrcamento
                        Exit Sub
                   End If
               Else
                   MsgBox "Os Equipamentos do Contrato não foram encontrados!A Renovação não foi realizada!", vbExclamation + vbOKOnly, "Renovação de Contrato"
                   CnnConexao.RollbackTrans
               End If
               SToNew
               S_EndOFMessage
               Exit Sub
               
               
GoSToSaveRenovaContrato:
         MsgBox "Erro na Renovação de Contrato. Entre em contato com o suporte tecnico!", vbExclamation + vbOKOnly, "Problemas na Renovação de Contrato"
         S_EndOFMessage
         
GoSToSairRenovaContrato:

End Sub
                 
Private Sub SToNew()
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        SGradeRenovacaoContratos
        txtContratoRenovar.SetFocus
errGoSToNew:

End Sub
Private Sub SToExit()
        Unload Me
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
        rstFaixa.Close
        Set rstFaixa = Nothing
        FReturnValorFaixa = 0
End Function
Private Function FReturnValorFaixaAcessorio(argAcessorio As Integer, argDias As String) As Currency
      
        Dim rstFaixaAcessorio As New ADODB.Recordset
        Dim cmdFaixaAcessorio As New ADODB.Command
        Set cmdFaixaAcessorio.ActiveConnection = CnnConexao
            cmdFaixaAcessorio.CommandText = "SPVendas_ReturnAcessoriosFaixas"
        Set rstFaixaAcessorio = cmdFaixaAcessorio.Execute(, Array(argAcessorio, argDias), adCmdStoredProc)
        With rstFaixaAcessorio
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         If argDias = !Faixa Then
                            FReturnValorFaixaAcessorio = !Valor
                            Exit Function
                         Else
                            FReturnValorFaixaAcessorio = !Faixa
                         End If
                         .MoveNext
                Loop
             Else
                FReturnValorFaixaAcessorio = 0
             End If
        End With
        rstFaixaAcessorio.Close
        Set rstFaixaAcessorio = Nothing
End Function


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
                     txtSituacao.Text = IIf(IsNull(!Situacao), vbNullString, !Situacao)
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
          rstContratosLancados.Close
          Set rstContratosLancados = Nothing
          
erroContratosLancados:
        S_EndOFMessage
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

Private Sub cmdSearch_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Contrato"
            .Show
        End With
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
    
        On Error GoTo errGoForm_Load

        S_Message "Acionando Janela de Pedidos..."
                  Let VersaoWin = "Renovação de Contratos"
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
                  SToNew
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
       

End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        Select Case Index
               Case 1: SRenovacaoContrato
               Case 2: SToNew
               Case 3: SToExit
        End Select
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
                txtContratoRenovar.Text = IIf(Len(Trim(txtContratoRenovar.Text)) < 5, F_Zero(txtContratoRenovar.Text, 5), txtContratoRenovar.Text)
                SContratosLancados txtContratoRenovar.Text
                 If MSHFlexGridRenovacao.Rows > 2 Then actDataInicioRenovacao.SetFocus
             End If
          End If
End Sub

Private Sub txtContratoRenovar_LostFocus()
        txtContratoRenovar.BackColor = IniColorLostFocus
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
                   If FlagPrazoLocacaoInclusive Then
                         txtVencimentoRenovacao.Text = DateAdd("d", Val(txtDiasRenovacao.Text) - 1, actDataInicioRenovacao.Text)
                   Else
                         txtVencimentoRenovacao.Text = DateAdd("d", Val(txtDiasRenovacao.Text), actDataInicioRenovacao.Text)
                   End If
                   mcroundbuttonMenu(1).SetFocus
             End If
         End If
End Sub

Private Sub txtDiasRenovacao_LostFocus()
        txtDiasRenovacao.BackColor = IniColorLostFocus
End Sub

