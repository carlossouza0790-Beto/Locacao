VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosTermos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Termo de Entrega e de Retira"
   ClientHeight    =   8310
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14340
   Icon            =   "Eventos_TermoEntrega.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8310
   ScaleWidth      =   14340
   Begin VB.Frame Frame1 
      Height          =   8295
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   14295
      Begin VB.Frame Frame2 
         Caption         =   "Período"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   1215
         Left            =   8040
         TabIndex        =   18
         Top             =   720
         Width           =   4095
         Begin rdActiveDate.ActiveDate ActiveDateInicial 
            Height          =   315
            Left            =   2280
            TabIndex        =   5
            Top             =   240
            Width           =   1425
            _ExtentX        =   2514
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
         Begin rdActiveDate.ActiveDate ActiveDateFinal 
            Height          =   315
            Left            =   2280
            TabIndex        =   6
            Top             =   720
            Width           =   1425
            _ExtentX        =   2514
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
            Caption         =   "Informe a data Final:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   210
            Index           =   4
            Left            =   240
            TabIndex        =   20
            Top             =   720
            Width           =   1980
         End
         Begin VB.Label LabelImpression 
            AutoSize        =   -1  'True
            Caption         =   "Informe a data Inicial:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   210
            Index           =   3
            Left            =   120
            TabIndex        =   19
            Top             =   240
            Width           =   2085
         End
      End
      Begin VB.TextBox txtContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   120
         MaxLength       =   10
         TabIndex        =   0
         ToolTipText     =   "Numero do Contrato"
         Top             =   360
         Width           =   1335
      End
      Begin SimpleCombo.Combo CboCliente 
         Height          =   315
         Left            =   120
         TabIndex        =   3
         ToolTipText     =   "Escolha o cliente que deseja faturar."
         Top             =   960
         Width           =   7455
         _ExtentX        =   13150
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   0
         Left            =   12240
         TabIndex        =   11
         ToolTipText     =   "Sair da Emissão de Termos"
         Top             =   4560
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "        Sair        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_TermoEntrega.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   1
         Left            =   12240
         TabIndex        =   7
         ToolTipText     =   "Carregar Contrato"
         Top             =   840
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "Carregar         "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_TermoEntrega.frx":0E8E
         BackColor       =   14215660
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
         Height          =   5295
         Left            =   120
         TabIndex        =   12
         Top             =   2760
         Width           =   12015
         _ExtentX        =   21193
         _ExtentY        =   9340
         _Version        =   393216
         BackColorFixed  =   16711680
         ForeColorFixed  =   4210752
         BackColorSel    =   8388608
         ForeColorSel    =   255
         GridColorFixed  =   8421504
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
      Begin SimpleCombo.Combo CboObra 
         Height          =   315
         Left            =   120
         TabIndex        =   4
         ToolTipText     =   "Se deseja faturar todas as obras, deixe o campo em branco."
         Top             =   1560
         Width           =   7455
         _ExtentX        =   13150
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   3
         Left            =   12240
         TabIndex        =   8
         ToolTipText     =   "Termo de Entrega"
         Top             =   1680
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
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
         Picture         =   "Eventos_TermoEntrega.frx":1077
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   4
         Left            =   12240
         TabIndex        =   15
         ToolTipText     =   "Temo de Retira"
         Top             =   1680
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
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
         Picture         =   "Eventos_TermoEntrega.frx":1289
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   2
         Left            =   12240
         TabIndex        =   9
         ToolTipText     =   "Termo de Retira"
         Top             =   2640
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "Termo Retira   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_TermoEntrega.frx":2F93
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   5
         Left            =   12240
         TabIndex        =   10
         ToolTipText     =   "Emitir novo Termo"
         Top             =   3600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "  Novo Termo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_TermoEntrega.frx":319C
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin rdActiveDate.ActiveDate actDataTermo 
         Height          =   315
         Left            =   1560
         TabIndex        =   2
         ToolTipText     =   "Data que sairá na emissão do termo"
         Top             =   360
         Width           =   1545
         _ExtentX        =   2725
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
      Begin SimpleCombo.Combo CboObraEntregaRetira 
         Height          =   315
         Left            =   120
         TabIndex        =   21
         ToolTipText     =   "Se deseja faturar todas as obras, deixe o campo em branco."
         Top             =   2160
         Width           =   7455
         _ExtentX        =   13150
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
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Retirar ou Entregar na Obra:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   2
         Left            =   120
         TabIndex        =   22
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   1920
         Width           =   2715
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data do Termo:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   0
         Left            =   1560
         TabIndex        =   17
         Top             =   120
         Width           =   1470
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   11
         Left            =   120
         TabIndex        =   16
         Top             =   120
         Width           =   915
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   1
         Left            =   120
         TabIndex        =   14
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   720
         Width           =   735
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   0
         Left            =   120
         TabIndex        =   13
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   1320
         Width           =   540
      End
   End
   Begin VB.Line Line3 
      X1              =   2520
      X2              =   2520
      Y1              =   -1080
      Y2              =   -1200
   End
End
Attribute VB_Name = "EventosTermos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTermosUnificados As New ADODB.Recordset
Dim aDiaFatura() As Integer
Dim Celula As String
Dim FlagTermoEntrega As Boolean


Private Sub SCboObra()
                  
                  Dim rstObra As New ADODB.Recordset
                  Dim cmdObra As New ADODB.Command
                  CboObra.Clear
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = "SP_ReturnObrasCliente"
                  Set rstObra = cmdObra.Execute(, CboCliente.id, adCmdStoredProc)
                  With rstObra
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          CboObra.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstObra = Nothing
                       Set cmdObra = Nothing
                  End With
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = "SP_ReturnObrasCliente"
                  Set rstObra = cmdObra.Execute(, CboCliente.id, adCmdStoredProc)
                  With rstObra
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          CboObraEntregaRetira.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstObra = Nothing
                       Set cmdObra = Nothing
                  End With
End Sub

Private Sub SCombos()
        S_Message "Carregando clientes"
                  Dim rstClientes As New ADODB.Recordset
                  Dim cmdClientes As New ADODB.Command
                  
                  Set cmdClientes.ActiveConnection = CnnConexao
                      cmdClientes.CommandText = "SPVendas_ReturnCadastroCliente"
                  Set rstClientes = cmdClientes.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstClientes
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          CboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstClientes = Nothing
                       Set cmdClientes = Nothing
                  End With
                  
        S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        CboCliente.id = 0
        CboObra.id = 0
        ActiveDateInicial.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        ActiveDateFinal.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        txtContrato.Text = vbNullString
        STituloGrade
End Sub

Private Sub SCarregarDados()
         Dim CountForBar As Integer
        Dim Fatura As String
        Dim rstCarregarDados As New ADODB.Recordset
        Dim cmdCarregarDados As New ADODB.Command
        If txtContrato.Text <> vbNullString Then
                        Set cmdCarregarDados.ActiveConnection = CnnConexao
                            cmdCarregarDados.CommandText = "SPVendas_ReturnGerarTermoPorContrato"
                        Set rstCarregarDados = cmdCarregarDados.Execute(, Array(txtContrato.Text, EmpresaID), adCmdStoredProc)
         
        Else
                If CboObra.id = 0 Then
                        Set cmdCarregarDados.ActiveConnection = CnnConexao
                            cmdCarregarDados.CommandText = "SPVendas_ReturnGerarFaturaTodasObras"
                        Set rstCarregarDados = cmdCarregarDados.Execute(, Array(EmpresaID, CboCliente.id, ActiveDateInicial.Text, ActiveDateFinal.Text), adCmdStoredProc)
                Else
                        Set cmdCarregarDados.ActiveConnection = CnnConexao
                            cmdCarregarDados.CommandText = "SPVendas_ReturnGerarFatura"
                        Set rstCarregarDados = cmdCarregarDados.Execute(, Array(EmpresaID, CboCliente.id, CboObra.id, ActiveDateInicial.Text, ActiveDateFinal.Text), adCmdStoredProc)
                End If
        End If
        With rstCarregarDados
            S_Message "Carga de registro..."
                    STituloGrade
                    
                    If .RecordCount = 0 Then
                            S_ErroBox "Não há dados nos parametros escolhidos.", _
                                      "Informe os parametros novamente e clique em Carregar.", _
                                      "Validação de Faturamento"
                              Exit Sub
                    
                    Else
                            .MoveLast: .MoveFirst
                            If txtContrato.Text <> vbNullString Then
                               CboCliente.id = IIf(IsNull(!ID_Cliente), 0, !ID_Cliente)
                               SCboObra
                               CboObra.id = IIf(IsNull(!ID_Obra), 0, !ID_Obra)
                               CboObraEntregaRetira.id = IIf(IsNull(!ID_Obra), 0, !ID_Obra)
                            End If
                            Do While Not .EOF
                                  
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Orcamento
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!ID_Orcamento), vbNullString, F_Zero(CStr(!ID_Orcamento), 5))
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = Format(IIf(IsNull(!ValorFrete), 0, !ValorFrete), cMaskCurrency)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = Format(IIf(IsNull(!ValorSeguro), 0, !ValorSeguro), cMaskCurrency)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = Format(IIf(IsNull(!TotalOrcamento), 0, !TotalOrcamento), cMaskCurrency)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = IIf(IsNull(!Periodo), vbNullString, !Periodo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 10) = IIf(IsNull(!ID_Obra), vbNullString, !ID_Obra)
                                    
                                    MSHFlexGrid.AddItem vbNullString
                                    .MoveNext
                            Loop
                    End If
        End With
        S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub


Private Sub actDataTermo_GotFocus()
        With actDataTermo
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataTermo_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub actDataTermo_LostFocus()
         actDataTermo.BackColor = IniColorLostFocus
End Sub

Private Sub ActiveDateFinal_GotFocus()
        With ActiveDateInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SCarregarDados
End Sub

Private Sub ActiveDateFinal_LostFocus()
        ActiveDateFinal.BackColor = IniColorLostFocus
End Sub

Private Sub ActiveDateInicial_GotFocus()
        With ActiveDateInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActiveDateFinal.SetFocus
End Sub

Private Sub ActiveDateInicial_LostFocus()
        ActiveDateInicial.BackColor = IniColorLostFocus
End Sub

Private Sub CboObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then CboObraEntregaRetira.SetFocus
End Sub


Private Sub cboCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            SCboObra
            CboObra.SetFocus
         End If
End Sub


Private Sub CboObraEntregaRetira_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActiveDateInicial.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub


Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
                  Let VersaoWin = "Emissão de Termos de Entrega e Retira"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  Show
                  Me.Top = 60
                  S_BackColor Me
        
        S_Message "Títulos da grade..."
                STituloGrade
                SCombos
                                
                ActiveDateInicial.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                ActiveDateFinal.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                actDataTermo.Text = Date
                txtContrato.SetFocus
                  
        S_EndOFMessage
        Exit Sub
        
errGoForm_Load:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
End Sub

Private Sub SGeraTermo()
        
          On Error GoTo ErrorGeraTermo
          
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
        
           Dim IDTermo As Long
           Dim CountFor As Long
           Dim sqlFaturasUnificadas As String
           Dim axPedidos As String
           Dim axContratos As String
           Dim Obra As String * 50
           Dim QuantidadeAtual As Integer
           Dim QuantidadeDevolvida As Integer
             
           With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                  
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                           Celula = .TextMatrix(CountFor, 1)
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                   axContratos = .TextMatrix(CountFor, 3) & " " & Obra & " " & .TextMatrix(CountFor, 9)
                                   Exit For
                          End If
                   End If
                Next
           End With
          
          
           If axContratos = "" Then
                    S_ErroBox "Não foi escolhido nenhum pedido para gerar Termo de Entrega ou de Retira.", _
                              "Clique nos pedidos que deseja carregar para gerar Termo de Entrega ou de Retira.", _
                              "Validação de Termos"
                     Exit Sub
           End If
           
           Let sqlFaturasUnificadas = "Select * From Eventos_TermosUnificados " & _
                                      "Where (((Eventos_TermosUnificados.FlagExclusao)=False)) "

           Set rstTermosUnificados = CreateObject("ADODB.RecordSet")
           Set rstTermosUnificados.ActiveConnection = CnnConexao
           rstTermosUnificados.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
           With rstTermosUnificados
                     Rem *** GRAVANDO CABEÇA DO TERMO UNIFICADO ***
                    .AddNew
                    !ID_Empresa = EmpresaID
                    !ID_Cliente = CboCliente.id
                    !ID_Obra = IIf(CboObraEntregaRetira.id = 0, CboObra.id, CboObraEntregaRetira.id)
                    !Periodo = ActiveDateInicial.Text & " a " & ActiveDateFinal.Text
                    !Contratos = IIf(Trim(axContratos) = vbNullString, Null, axContratos)
                    !Pedidos = IIf(Trim(axPedidos) = vbNullString, Null, axPedidos)
                    !Elaborado = pUsuarioLogado
                    !DataCadastro = IIf(Trim(actDataTermo.Text) = vbNullString, Date, actDataTermo.Text)
                    .Update
                    .Requery
                    Let IDTermo = CnnConexao.Execute("Select max(ID_TermoUnificado) From Eventos_TermosUnificados")(0).Value
           End With
           
           
           With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                  
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                           Celula = .TextMatrix(CountFor, 1)
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                               ' axPedidos = axPedidos & " - " & .TextMatrix(CountFor, 1)
                               ' Obra = Left(RTrim(.TextMatrix(CountFor, 2)) & Space(50), 50)
                               ' If Len(Trim(axContratos)) = 0 Then
                               '    axContratos = .TextMatrix(CountFor, 3) & " " & Obra & " " & .TextMatrix(CountFor, 9)
                               ' Else
                               '    axContratos = axContratos & " - " & .TextMatrix(CountFor, 3) & " " & Obra & " " & Trim(.TextMatrix(CountFor, 9))
                               ' End If
                                
                                CnnConexao.Execute "Insert into Eventos_TermosUnificadosObras (ID_Empresa, ID_TermoUnificado, Contrato, Obra, Periodo, ID_Pedido) " & _
                                                    "Values " & _
                                                    "(" & EmpresaID & ", " & IDTermo & ", '" & .TextMatrix(CountFor, 3) & "', '" & .TextMatrix(CountFor, 2) & "', '" & .TextMatrix(CountFor, 9) & "', " & .TextMatrix(CountFor, 1) & ")"
                                
                          End If
                   End If
                Next
           End With
           
           Dim Cmd As New ADODB.Command
           Dim IDOrcamento As Long
           With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                  
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                           Celula = .TextMatrix(CountFor, 1)
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                 Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                                 IDOrcamento = .TextMatrix(CountFor, 0)
                                 Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                                     cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                                 Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 
                                 With rstTempEquipamentos
                                           If .RecordCount > 0 Then
                                              .MoveLast: .MoveFirst
                                              Do While Not .EOF
                                                        QuantidadeDevolvida = 0
                                                        If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                                                        QuantidadeAtual = !quantidade - QuantidadeDevolvida
                                                        If QuantidadeAtual > 0 Then
                                                            CnnConexao.Execute "Insert into Eventos_TermosUnificadosEquipamentos (ID_Empresa, ID_TermoUnificado, ID_Obra, Contrato, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total) " & _
                                                                               "Values " & _
                                                                               "(" & EmpresaID & ", " & IDTermo & ", " & !ID_Obra & ", '" & !Contrato & "', '" & !Codigo & "', '" & !Descricao & "', '" & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(QuantidadeAtual, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
                                 Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 With rstTempAcessorios
                                      If .RecordCount > 0 Then
                                         .MoveLast: .MoveFirst
                                         Do While Not .EOF
                                                  QuantidadeDevolvida = 0
                                                  If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                                                  QuantidadeAtual = !quantidade - QuantidadeDevolvida
                                                  If QuantidadeAtual > 0 Then
                                                        CnnConexao.Execute "Insert into Eventos_TermosUnificadosEquipamentos (ID_Empresa, ID_TermoUnificado, ID_Obra, Contrato, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                           "Values " & _
                                                                           "(" & EmpresaID & ", " & IDTermo & ", " & !ID_Obra & ", '" & !Contrato & "', '" & !Codigo & "', '" & !Descricao & "', '" & !Unidade & "', " & Replace(QuantidadeAtual, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                                  End If
                                                  .MoveNext
                                         Loop
                                      End If
                                      .Requery
                                      .Close
                                      Set rstTempAcessorios = Nothing
                                      Set cmdTempAcessorios = Nothing
                                 End With
                                  
                          End If
                   End If
                   
               Next
          End With
        
        
        S_Message "Ativando Impressão do Termo Unificado..."
        If rstTermosUnificados.RecordCount > 0 Then rstTermosUnificados.MoveFirst
        rstTermosUnificados.Find "ID_TermoUnificado = " & IDTermo
        If Not rstTermosUnificados.EOF Then
                        S_Message "Carregando View do Relatório..."
                        If FlagTermoEntrega Then
                             If txtContrato.Text <> vbNullString Then
                                  Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptTermoEntregaPorContrato.rpt")
                             Else
                                  Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptTermoUnificado.rpt")
                             End If
                        Else
                             If txtContrato.Text <> vbNullString Then
                                  Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptTermoRetiraPorContrato.rpt")
                             Else
                                  Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptTermoRetiraUnificado.rpt")
                             End If
                        End If

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                       S_ImpPreview

                       S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Eventos_TermosUnificados.FlagExclusao}=False " & _
                                                                " and {Eventos_TermosUnificados.ID_TermoUnificado} = " & IDTermo & _
                                                                " and {Eventos_TermosUnificadosEquipamentos.ID_TermoUnificado} = " & IDTermo
                                                               
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      
      
ErrorGeraTermo:
     S_EndOFMessage
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
        End Select
End Sub

Private Sub STituloGrade()
            With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 11: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Pedido": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Obra": .ColWidth(2) = 5000: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Contrato": .ColWidth(3) = 1100: .ColAlignment(3) = flexAlignCenterCenter
                       .Col = 4: .Text = "Emissão": .ColWidth(4) = 1100: .ColAlignment(4) = flexAlignCenterCenter
                       .Col = 5: .Text = "Vencto.": .ColWidth(5) = 1100: .ColAlignment(5) = flexAlignCenterCenter
                       .Col = 6: .Text = "Frete": .ColWidth(6) = 900: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .Text = "Seguro": .ColWidth(7) = 970: .ColAlignment(7) = flexAlignRightCenter
                       .Col = 8: .Text = "Valor": .ColWidth(8) = 1000: .ColAlignment(8) = flexAlignRightCenter
                       .Col = 9: .Text = "Periodo": .ColWidth(9) = 0
                       .Col = 10: .Text = "IDObra": .ColWidth(10) = 0
                       
                       .Row = 1: .Col = 2
            End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 0: SToExit
                   Case 1: SCarregarDados
                   Case 2
                            If MSHFlexGrid.Rows < 2 Then
                                    S_ErroBox "Não foi escolhido nenhum pedido para gerar Termo de Entrega ou de Retira.", _
                                               "Clique nos pedidos que deseja carregar para gerar Termo de Entrega ou de Retira.", _
                                               "Validação de Termos"
                                     Exit Sub
                            End If
                            FlagTermoEntrega = False
                            SGeraTermo
                   Case 3: FlagTermoEntrega = True: SGeraTermo
                   Case 5: SToNew
         End Select
End Sub

Private Sub MSHFlexGrid_Click()

        Dim Forloop As Integer
        With MSHFlexGrid
               For Forloop = 0 To .Cols - 1
                    .Col = Forloop
                    .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                    .CellForeColor = vbBlack 'Muda a Cor da Letra
                    
               Next
        End With
End Sub
Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtContrato.Text = vbNullString Then
                   CboCliente.SetFocus
             
            Else
                   txtContrato.Text = F_Zero(txtContrato.Text, 5)
                   Dim rstDadosContrato As New ADODB.Recordset
                   Dim cmdDadosContrato As New ADODB.Command
                
                   Set cmdDadosContrato.ActiveConnection = CnnConexao
                       cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
                   Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
                   With rstDadosContrato
                       If .RecordCount = 0 Then
                              S_ErroBox "Contrato não encontrado.", _
                                        "Informe um contrato em vigência.", _
                                        "Consistência de Dados"
                       Else
                              actDataTermo.SetFocus
                              SCarregarDados
                       End If
                   End With
            End If
        End If
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub
