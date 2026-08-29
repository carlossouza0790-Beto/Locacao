VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FinanceiroArquivoRetorno 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Arquivo Retorno"
   ClientHeight    =   8280
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   15840
   Icon            =   "Financeiro_GerarRetorno.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8280
   ScaleWidth      =   15840
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "Boletos do Arquivo Retorno"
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
      Height          =   6855
      Left            =   0
      TabIndex        =   1
      Top             =   1320
      Width           =   15735
      Begin VB.Frame FrameConfiguracoes 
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
         ForeColor       =   &H00C00000&
         Height          =   735
         Left            =   13680
         TabIndex        =   10
         Top             =   6120
         Visible         =   0   'False
         Width           =   2055
         Begin VB.DirListBox DirConfig 
            BackColor       =   &H00C0C0C0&
            Height          =   1665
            Left            =   120
            TabIndex        =   13
            Top             =   720
            Width           =   2535
         End
         Begin VB.DriveListBox DriveConfig 
            BackColor       =   &H00C0C0C0&
            Height          =   315
            Left            =   120
            TabIndex        =   12
            Top             =   360
            Width           =   2535
         End
         Begin VB.FileListBox FileConfig 
            BackColor       =   &H00C0C0C0&
            Height          =   1650
            Left            =   120
            TabIndex        =   11
            Top             =   2520
            Width           =   2535
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridGerarRemessa 
         Height          =   5175
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   15495
         _ExtentX        =   27331
         _ExtentY        =   9128
         _Version        =   393216
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   0
         Left            =   8280
         TabIndex        =   6
         ToolTipText     =   "Sair da Remessa"
         Top             =   5760
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   1508
         Caption         =   "Processar Baixa de Boletos"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Financeiro_GerarRetorno.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   1
         Left            =   4080
         TabIndex        =   7
         ToolTipText     =   "Gerar Remessa"
         Top             =   5760
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   1508
         Caption         =   "Cancelar Processamento"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Financeiro_GerarRetorno.frx":0E79
         BackColor       =   14215660
      End
      Begin MSComDlg.CommonDialog CommonDialogConfig 
         Left            =   240
         Top             =   5880
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
   End
   Begin VB.Frame FrameDate 
      Caption         =   "Baixa Automática via Arquivo Retorno"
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
      Height          =   1335
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   15615
      Begin VB.TextBox TxtArquivoRetorno 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   5040
         TabIndex        =   8
         Top             =   600
         Width           =   5895
      End
      Begin SimpleCombo.Combo ComboBanco 
         Height          =   315
         Left            =   120
         TabIndex        =   3
         ToolTipText     =   "Inform o Banco para o Financeiro"
         Top             =   600
         Width           =   4815
         _ExtentX        =   8493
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   2
         Left            =   11160
         TabIndex        =   5
         ToolTipText     =   "Selecionar o Arquivo Retorno"
         Top             =   240
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   1508
         Caption         =   "Selecione o Arquivo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Financeiro_GerarRetorno.frx":1077
         BackColor       =   14215660
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Informe o arquivos a ser importado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5040
         TabIndex        =   9
         Top             =   240
         Width           =   4200
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco:"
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
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   690
      End
   End
End
Attribute VB_Name = "FinanceiroArquivoRetorno"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstRetornos As New ADODB.Recordset

Private Sub SCombos()
       
      S_Message "Carregando Bancos..."
               Dim rstBancos As New ADODB.Recordset
               Dim cmdBancos As New ADODB.Command
               
               Set cmdBancos.ActiveConnection = CnnConexao
               cmdBancos.CommandText = "Pesquisa_Bancos"
               Set rstBancos = cmdBancos.Execute(, Array(EmpresaID), adCmdStoredProc)
               With rstBancos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstBancos = Nothing
                    Set cmdBancos = Nothing
                 End With
        S_EndOFMessage

End Sub

Private Sub SCarregarDados()
        Dim CountForBar As Integer
        Dim Fatura As String
        Dim rstCarregarDados As New ADODB.Recordset
        Dim cmdCarregarDados As New ADODB.Command
         
       
        Set cmdCarregarDados.ActiveConnection = CnnConexao
            cmdCarregarDados.CommandText = "SPVendas_ReturnGerarRemessa"
        Set rstCarregarDados = cmdCarregarDados.Execute(, ComboBanco.ID, adCmdStoredProc)
      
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
                            Do While Not .EOF
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 0) = !ID_Financas
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 1) = IIf(IsNull(!ID_Financas), vbNullString, F_Zero(CStr(!ID_Financas), 5))
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 2) = IIf(IsNull(!DataBoleto), vbNullString, !DataBoleto)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 3) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 4) = IIf(IsNull(!Boleto), vbNullString, !Boleto)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 5) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 6) = IIf(IsNull(!Banco), vbNullString, !Banco)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 7) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 8) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 9) = IIf(IsNull(!Remessa), vbNullString, !Remessa)
                                    
                                    MSHFlexGridGerarRemessa.AddItem vbNullString
                            
                                   .MoveNext
                            Loop
                    End If
        End With
        S_EndOFMessage
        
End Sub


Private Sub SToExit()
        Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Janela da Arquivo Retorno..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Show
                  Me.Top = 60
                  S_BackColor Me
        
        S_Message "Títulos da grade..."
                STituloGrade
                SCombos
                ComboBanco.SetFocus
                  
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Erro ao carregar dados para Gerar Remessa.", _
                      "Informar o Suporte.", _
                      "Verificação de Tabelas..."
            SToExit
            Exit Sub
        
errGoForm_Load:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        rstRetornos.Close
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
        End Select
End Sub

Private Sub STituloGrade()
            With MSHFlexGridGerarRemessa
                       .Clear: .Rows = 2: .Cols = 9: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Nosso Numero": .ColWidth(1) = 2500: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Data Emissão": .ColWidth(2) = 1400: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Cliente": .ColWidth(3) = 3800: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Valor Boleto": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Valor Pago": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignLeftCenter
                       .Col = 6: .Text = "Agencia": .ColWidth(6) = 1260: .ColAlignment(6) = flexAlignLeftCenter
                       .Col = 7: .Text = "Conta Cedente": .ColWidth(7) = 1500: .ColAlignment(7) = flexAlignLeftCenter
                       .Col = 8: .Text = "Status": .ColWidth(8) = 2000: .ColAlignment(8) = flexAlignLeftCenter
                       .Row = 1: .Col = 2
            End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 0: SToExit
                   Case 1
                   Case 2: ImportarArquivo
                        
         End Select
End Sub

Private Sub MSHFlexGridGerarRemessa_Click()

        Dim Forloop As Integer
      
        With MSHFlexGridGerarRemessa
               For Forloop = 0 To .Cols - 1
                    .Col = Forloop
                    .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                    .CellForeColor = vbBlack
                    
               Next
        End With

End Sub

Private Sub ImportarArquivo()
        On Error GoTo ErrorImport
        
        If ComboBanco.ID = 0 Then Exit Sub
        
        Dim F As Long, Linha As String
        Dim db As DataBase, rs As Recordset
        Dim Codigo As String, Nome  As String, Endereco As String, numero As String, Complemento As String
        Dim cep As String, Bairro As String, Cidade As String, Estado As String
        Dim Contador As Long
        With CommonDialogConfig
               .DialogTitle = "Indique onde está o arquivo Retorno a ser importado"
               .InitDir = App.Path
               .FileName = "*.RET"
               .Action = 2
            
                If Not .CancelError Then
                      TxtArquivoRetorno.Text = .FileName
                End If
        End With
        
ErrorImport:
       S_EndOFMessage
        
End Sub





