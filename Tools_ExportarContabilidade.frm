VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsExportarContabilidade 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gerar Arquivos para Contabilidade"
   ClientHeight    =   8580
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   14820
   Icon            =   "Tools_ExportarContabilidade.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8580
   ScaleWidth      =   14820
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14775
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
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   12615
         Begin VB.Frame FrameDate 
            ForeColor       =   &H00800000&
            Height          =   1215
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   3615
            Begin rdActiveDate.ActiveDate actDateBegin 
               Height          =   315
               Left            =   2040
               TabIndex        =   4
               Top             =   240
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
            Begin rdActiveDate.ActiveDate actDateEndBegin 
               Height          =   315
               Left            =   2040
               TabIndex        =   5
               Top             =   720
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
            Begin VB.Label LabelImpression 
               AutoSize        =   -1  'True
               Caption         =   "Data Final:"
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
               Index           =   4
               Left            =   480
               TabIndex        =   7
               Top             =   720
               Width           =   1080
            End
            Begin VB.Label LabelImpression 
               AutoSize        =   -1  'True
               Caption         =   "Data Inicial:"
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
               Index           =   3
               Left            =   360
               TabIndex        =   6
               Top             =   240
               Width           =   1200
            End
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   1
            Left            =   10680
            TabIndex        =   8
            ToolTipText     =   "Pesquisar Clientes "
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Pesquisar      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Tools_ExportarContabilidade.frx":3AFA
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   2
            Left            =   10680
            TabIndex        =   9
            ToolTipText     =   "Gerar Arquivo para Contabilidade"
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Gerar Arquivo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Tools_ExportarContabilidade.frx":3D03
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   10680
            TabIndex        =   10
            ToolTipText     =   "Sair da consulta"
            Top             =   1440
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Sair                "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Tools_ExportarContabilidade.frx":3EEC
            BackColor       =   14215660
         End
      End
      Begin VB.TextBox txtTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   12600
         MaxLength       =   10
         TabIndex        =   1
         Tag             =   "N"
         Top             =   8040
         Width           =   2055
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   5535
         Left            =   120
         TabIndex        =   11
         Top             =   2400
         Width           =   14535
         _ExtentX        =   25638
         _ExtentY        =   9763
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
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "Tools_ExportarContabilidade.frx":40E0
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Total:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   11520
         TabIndex        =   12
         Top             =   8040
         Width           =   1335
      End
   End
End
Attribute VB_Name = "ToolsExportarContabilidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountAll As Integer
Dim WhereIm As Boolean
Dim VersaoWin As String
Dim CountControl As Integer
Dim Wy As Integer
Dim Forloop As Integer

Private Sub FiltrarLctos()

                        On Error GoTo ErrFiltrar
 
                        If actDateBegin.Text = "" And actDateEndBegin.Text = "" Then
                              MsgBox "Campos para pesquisa não preenchidos. Defina o que deseja pesquisar. ", vbExclamation, "Consistencia de Pesquisa"
                              Exit Sub
                        End If
 
                        Dim Parametro As String
                        Dim rstPesquisarEventos As New ADODB.Recordset
                        Dim cmdPesquisarEventos As New ADODB.Command
                       
                        Parametro = actDateBegin.Text
                        If Parametro = "" Then
                           MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                           Exit Sub
                        End If
                        
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = "SP_ReturnFaturasContabilidade"
                        Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        With rstPesquisarEventos
                             STitle
                             txtTotal.Text = 0
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Valor), 0, Format(!Valor, cMaskCurrency))
                                        MSHFlexGridConsultas.AddItem vbNullString
                                        txtTotal.Text = txtTotal.Text + !Valor
                                        .MoveNext
                                Loop
                             End If
                        End With
                        
                        'faturas Unificadas
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = "SP_ReturnFaturasUnificadasContabilidade"
                        Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        With rstPesquisarEventos
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_OrcamentoFaturaUnificada
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Valor), 0, Format(!Valor, cMaskCurrency))
                                        MSHFlexGridConsultas.AddItem vbNullString
                                        txtTotal.Text = txtTotal.Text + !Valor
                                        .MoveNext
                                Loop
                             End If
                        End With
                        txtTotal.Text = Format(txtTotal.Text, cMaskCurrency)

ErrFiltrar:
         S_EndOFMessage
End Sub
Private Sub GerarArquivo()
             Dim CountDetalhes As Integer
             Dim Exportar As String
             Dim rstExportar As New ADODB.Recordset
             Dim SQLExportar As String
             'GerarDados = FreeFile
        
             
             
'              With MSHFlexGrid
'                     For CountDetalhes = 1 To .Rows - 1
'                         If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
'                                 GerarDados .TextMatrix(CountDetalhes, 1)
'
'
'                         End If
'                      Next
'             End With
         
             'gerar Arquivo
             ' Resultado = Dir$(App.Path & "\FaturasContabilidade.txt")
              'If Resultado <> "" Then Kill App.Path & "\FaturasContabilidade.txt"
              'Open App.Path & "\FaturasContabilidade.txt" For Append As #GerarDados
             'Print #GerarDados, EmpresaID & ";" & !ID_Empresa & ";" & !CNPJ & ";" & !InscricaoEstadual & ";" & !Nome & ";" & !Fantasia & ";" & axCep & ";" & !Endereco & ";" & !numero & ";" & _
             '                                 !Complemento & ";" & !Bairro & ";" & !Cidade & ";" & !Estado & ";" & !Observacao & ";" & !Telefone & ";"; !EmailEmpresa & ";" & !Site
                         
         
         
            Exit Sub
        
trata_erro:
        MsgBox Err.Description
ErrorImport:
       S_EndOFMessage
End Sub

Private Function GerarDados(argFatura As String)
'        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
'            cmdPesquisarEventos.CommandText = "SP_ReturnDadosFaturasContabilidade"
'        Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, argFatura, adCmdStoredProc)
'        With rstPesquisarEventos
'             If .RecordCount > 0 Then
'                Do While Not .EOF
'                                CnnConexao.Execute ("insert into Temp_NotasContabilidade (CNPJEmpresa, Tipo, Especie, Serie, SubSerie, ControleInterno, DataEmissao, CodigoMunicipio, " & _
'                                ", CNPJCliente, NomeCliente, IECliente, IBGECliente, ValorTotal, FormaPagto, Desdobramento, ObjetoIsencao, Alvara, PaginaLivro, ContadorZ, Endereco " & _
'                                ", Numero, Cep, Bairro, Pais, InscricaoMunicipal, NotaConjugada, TipoOperacao, Desconto, IESecundaria, MunicipioISS, Parcelas, ControleInterno2, DocInicialFinal " & _
'                                ", ClienteSimplesNacional, SituacaoDocumento, DataServico) " & _
'                           " Values (" & argAtencion & ", " & argSolution & ", " & argTitule & ", " & Format(Date, cMaskDateSql) & ", " & Format(time, "hh:mm:ss") & ", " & argUser)
'
'
'                Loop
'            End If
'        End With
        
        
End Function

Private Sub STitle()
        With MSHFlexGridConsultas
            .Clear: .Rows = 2: .Cols = 6: .Row = 0
            .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
            .Col = 1: .Text = "Fatura": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
            .Col = 2: .Text = "Data": .ColWidth(2) = 1300: .ColAlignment(2) = flexAlignCenterCenter
            .Col = 3: .Text = "Cliente": .ColWidth(3) = 5680: .ColAlignment(3) = flexAlignLeftCenter
            .Col = 4: .Text = "Obra": .ColWidth(4) = 5000: .ColAlignment(4) = flexAlignCenterCenter
            .Col = 5: .Text = "Valor": .ColWidth(5) = 1300: .ColAlignment(5) = flexAlignRightCenter
        End With
        S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FInicializador(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
End Function

Private Sub ComboClienteConsulta_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

       

Private Sub actDateBegin_GotFocus()
        actDateBegin.SelLength = Len(actDateBegin.Text)
        actDateBegin.BackColor = IniColorGoFocus
End Sub

Private Sub actDateBegin_KeyPress(KeyAscii As Integer)
        On Error GoTo errGoToDateBegin
        If KeyAscii = vbKeyReturn Then actDateEndBegin.SetFocus
        Exit Sub
errGoToDateBegin:
        S_EndOFMessage
End Sub

Private Sub actDateBegin_LostFocus()
        actDateBegin.BackColor = IniColorLostFocus
End Sub

Private Sub actDateEndBegin_GotFocus()
        actDateEndBegin.SelLength = Len(actDateEndBegin.Text)
        actDateEndBegin.BackColor = IniColorGoFocus
End Sub

Private Sub actDateEndBegin_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub actDateEndBegin_LostFocus()
        actDateEndBegin.BackColor = IniColorLostFocus
End Sub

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
                  STitle
                  actDateBegin.Text = "01/" & Right(Date, 7)
                  actDateEndBegin.Text = Date
                  actDateBegin.SetFocus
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
               Case 1: FiltrarLctos
               Case 2: GerarArquivo
        End Select
End Sub






