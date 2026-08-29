VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form EventosAvisosFinanceiros 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Avisos Financeiros"
   ClientHeight    =   8400
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   19050
   Icon            =   "Eventos_AvisosFinanceiros.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "Eventos_AvisosFinanceiros.frx":0C9A
   ScaleHeight     =   8400
   ScaleWidth      =   19050
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   8295
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   18975
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridReceitas 
         Height          =   3615
         Left            =   120
         TabIndex        =   1
         Top             =   480
         Width           =   8775
         _ExtentX        =   15478
         _ExtentY        =   6376
         _Version        =   393216
         ForeColorFixed  =   8421504
         GridColorFixed  =   12582912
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridDespesas 
         Height          =   3375
         Left            =   120
         TabIndex        =   2
         Top             =   4800
         Width           =   8775
         _ExtentX        =   15478
         _ExtentY        =   5953
         _Version        =   393216
         ForeColorFixed  =   8421504
         GridColorFixed  =   12582912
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridContratosVencemHoje 
         Height          =   3615
         Left            =   9120
         TabIndex        =   17
         Top             =   480
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   6376
         _Version        =   393216
         ForeColorFixed  =   8421504
         GridColorFixed  =   12582912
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridContratosVencem5dias 
         Height          =   3375
         Left            =   9120
         TabIndex        =   19
         Top             =   4800
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   5953
         _Version        =   393216
         ForeColorFixed  =   8421504
         GridColorFixed  =   12582912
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
      Begin VB.Label LblNovosClientes 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   17280
         TabIndex        =   25
         Top             =   6240
         Width           =   1335
      End
      Begin VB.Label Label8 
         Caption         =   "Não Renovados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   0
         TabIndex        =   24
         Top             =   0
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Label Label7 
         Caption         =   "Novos Clientes"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   17040
         TabIndex        =   23
         Top             =   5760
         Width           =   1815
      End
      Begin VB.Label LblTotalContrato5Dias 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   17640
         TabIndex        =   22
         Top             =   7200
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   18240
         TabIndex        =   21
         Top             =   8760
         Width           =   1335
      End
      Begin VB.Image Image6 
         Height          =   810
         Left            =   16080
         Picture         =   "Eventos_AvisosFinanceiros.frx":0FDC
         Top             =   5880
         Width           =   825
      End
      Begin VB.Label LblContratosVencem5dias 
         BackColor       =   &H00808080&
         Caption         =   "Contratos Não Renovados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   9120
         TabIndex        =   18
         Top             =   4440
         Width           =   4815
      End
      Begin VB.Label LblContratoVencemHoje 
         BackColor       =   &H00808080&
         Caption         =   "Contratos Que Vencem Hoje"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   9120
         TabIndex        =   16
         Top             =   120
         Width           =   4815
      End
      Begin VB.Label LblTotalFornecedores 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   13560
         TabIndex        =   15
         Top             =   6120
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   840
         Left            =   16080
         Picture         =   "Eventos_AvisosFinanceiros.frx":1649
         Top             =   240
         Width           =   855
      End
      Begin VB.Image Image2 
         Height          =   870
         Left            =   16080
         Picture         =   "Eventos_AvisosFinanceiros.frx":1D44
         Top             =   1320
         Width           =   855
      End
      Begin VB.Image Image3 
         Height          =   765
         Left            =   16080
         Picture         =   "Eventos_AvisosFinanceiros.frx":24C7
         Top             =   2400
         Width           =   915
      End
      Begin VB.Image Image4 
         Height          =   780
         Left            =   16080
         Picture         =   "Eventos_AvisosFinanceiros.frx":2CFE
         Top             =   3480
         Width           =   840
      End
      Begin VB.Label LblReceitas 
         BackColor       =   &H00808080&
         Caption         =   "Contas a Receber / Recebidas"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   6015
      End
      Begin VB.Label LblDespesas 
         BackColor       =   &H00808080&
         Caption         =   "Contas a Pagar / Pagas"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   4440
         Width           =   6135
      End
      Begin VB.Image Image5 
         Height          =   810
         Left            =   16080
         Picture         =   "Eventos_AvisosFinanceiros.frx":33E5
         Top             =   4680
         Width           =   825
      End
      Begin VB.Label LblTotalAReceber 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   17160
         TabIndex        =   7
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label LblTotalAPagar 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   17160
         TabIndex        =   6
         Top             =   1680
         Width           =   1335
      End
      Begin VB.Label LblTotalRecebido 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   17160
         TabIndex        =   5
         Top             =   2760
         Width           =   1335
      End
      Begin VB.Label LblTotalContratos 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   17160
         TabIndex        =   4
         Top             =   5040
         Width           =   1335
      End
      Begin VB.Label LblTotalPago 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   17160
         TabIndex        =   3
         Top             =   3840
         Width           =   1335
      End
      Begin VB.Label LblTitulo 
         Caption         =   "Total a Receber"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   17040
         TabIndex        =   14
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Total a Pagar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   17040
         TabIndex        =   13
         Top             =   1320
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Total Recebido"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   17040
         TabIndex        =   12
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Label Label3 
         Caption         =   "Total Pago"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   17040
         TabIndex        =   11
         Top             =   3480
         Width           =   1695
      End
      Begin VB.Label Label6 
         Caption         =   "Contratos Hoje"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   17040
         TabIndex        =   8
         Top             =   4680
         Width           =   1695
      End
      Begin VB.Label Label4 
         Caption         =   "Não Renovados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   17400
         TabIndex        =   20
         Top             =   7320
         Visible         =   0   'False
         Width           =   1815
      End
   End
End
Attribute VB_Name = "EventosAvisosFinanceiros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ConsultarList As BoletoX.spdRetConsultarLista
Dim ConsultarItem As BoletoX.spdRetConsultarTituloItem
Dim FlagAvisosFinanceirosParcial As Boolean

Private Sub SGradeTitulo()
         With MSHFlexGridReceitas
              .Clear: .Rows = 2: .Cols = 5: .Row = 0
              .Col = 0: .Text = "Lancto.": .ColWidth(0) = 800: .ColAlignment(0) = flexAlignRightCenter: .CellFontBold = True
              .Col = 1: .Text = "Vencimento": .ColWidth(1) = 1200: .ColAlignment(1) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 2: .Text = "Valor": .ColWidth(2) = 1100: .ColAlignment(2) = flexAlignRightCenter: .CellFontBold = True
              .Col = 3: .Text = "Cliente": .ColWidth(3) = 4530: .ColAlignment(3) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 4: .Text = "Status": .ColWidth(4) = 1200: .ColAlignment(4) = flexAlignCenterCenter: .CellFontBold = True
              .Row = 1: .Col = 2
        End With

         With MSHFlexGridDespesas
              .Clear: .Rows = 2: .Cols = 5: .Row = 0
              .Col = 0: .Text = "Lancto.": .ColWidth(0) = 800: .ColAlignment(0) = flexAlignRightCenter: .CellFontBold = True
              .Col = 1: .Text = "Vencimento": .ColWidth(1) = 1100: .ColAlignment(1) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 2: .Text = "Valor": .ColWidth(2) = 1100: .ColAlignment(2) = flexAlignRightCenter: .CellFontBold = True
              .Col = 3: .Text = "Fornecedor": .ColWidth(3) = 4530: .ColAlignment(3) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 4: .Text = "Status": .ColWidth(4) = 1200: .ColAlignment(4) = flexAlignCenterCenter: .CellFontBold = True
              .Row = 1: .Col = 2
        End With
        
        With MSHFlexGridContratosVencemHoje
              .Clear: .Rows = 2: .Cols = 6: .Row = 0
              .Col = 0: .Text = "Lancto.": .ColWidth(0) = 0
              .Col = 1: .Text = "Cliente": .ColWidth(1) = 3820: .ColAlignment(1) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 2: .Text = "Contrato": .ColWidth(2) = 900: .ColAlignment(2) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 3: .Text = "Vencimento": .ColWidth(3) = 1100: .ColAlignment(3) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 4: .Text = "Valor": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True
              .Col = 5: .Text = "Renovado": .ColWidth(5) = 0
              .Row = 1: .Col = 2
        End With
        With MSHFlexGridContratosVencem5dias
              .Clear: .Rows = 2: .Cols = 6: .Row = 0
              .Col = 0: .Text = "Lancto.": .ColWidth(0) = 0
              .Col = 1: .Text = "Cliente": .ColWidth(1) = 3820: .ColAlignment(1) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 2: .Text = "Contrato": .ColWidth(2) = 900: .ColAlignment(2) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 3: .Text = "Vencimento": .ColWidth(3) = 1100: .ColAlignment(3) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 4: .Text = "Valor": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True
              .Col = 5: .Text = "Renovado": .ColWidth(5) = 0
              .Row = 1: .Col = 2
        End With
 
        S_EndOFMessage
End Sub

Private Sub SToExit()
          Unload Me
End Sub
Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub


Private Sub Form_Load()
         On Error GoTo errGoForm_Load
         FlagAvisosFinanceirosParcial = F_Password(IDUsuario, "Opcoes_96")
         'If FlagAvisosFinanceirosParcial Then Me.Width = 16150
         Me.Left = (HBSLoc.Width - Me.Width) / 2
         Me.Top = 60
         S_BackColor Me
         Show
         LblReceitas.BackColor = &H808080
         LblDespesas.BackColor = &H808080
         LblContratoVencemHoje.BackColor = &H808080
         LblContratosVencem5dias.BackColor = &H808080
         SGradeTitulo
         SCarregaDados
         'SVerificaStatusBoletos
                 
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                 Case 0: SCarregaDados
                 Case 1: Unload Me
        End Select
End Sub


Private Sub SCarregaDados()
                  
                  SGradeTitulo
                  LblTotalAReceber.Caption = "0,00"
                  LblTotalRecebido.Caption = "0,00"
                  LblTotalAPagar.Caption = "0,00"
                  LblTotalPago.Caption = "0,00"
                  LblTotalContrato5Dias.Caption = "0,00"
                  LblNovosClientes.Caption = "0"
                  Mes = Str(Date)
                  
        S_Message "Carga de registro..."
                  SqlView = "Select count(Id_Cliente) as TotalClientes From Cadastro_Clientes Where Right(DataCadastro,7) = '" & Right(Date, 7) & "'"
                  Set rstNovosClientes = CreateObject("ADODB.RecordSet")
                  Set rstNovosClientes.ActiveConnection = CnnConexao
                      rstNovosClientes.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstNovosClientes
                       If Not IsNull(!TotalClientes) Then LblNovosClientes.Caption = !TotalClientes
                  End With
                  
                  Dim CmdNotas As New ADODB.Command
                  Dim rstNotas As New ADODB.Recordset
           
                  'Receitas
                  Set CmdNotas.ActiveConnection = CnnConexao
                      CmdNotas.CommandText = "SP_ReturnNotasContasAReceberERecebidas"
                  Set rstNotas = CmdNotas.Execute(, Array(Str(Date), Str(Date)), adCmdStoredProc)
       
                  LblTotalAReceber.Caption = 0
                  Dim intX As Integer
                  With rstNotas
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   MSHFlexGridReceitas.TextMatrix(MSHFlexGridReceitas.Rows - 1, 0) = !ID_Financas
                                  'MSHFlexGridReceitas.TextMatrix(MSHFlexGridReceitas.Rows - 1, 1) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                   MSHFlexGridReceitas.TextMatrix(MSHFlexGridReceitas.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                   MSHFlexGridReceitas.TextMatrix(MSHFlexGridReceitas.Rows - 1, 2) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                   MSHFlexGridReceitas.TextMatrix(MSHFlexGridReceitas.Rows - 1, 3) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                   MSHFlexGridReceitas.TextMatrix(MSHFlexGridReceitas.Rows - 1, 4) = IIf(IsNull(!status), vbNullString, !status)
                                   S_FlexGridColor MSHFlexGridReceitas
                                   If !Situacao = "ENCERRADO" And !status <> "RECEBIDA" Then
                                            If (MSHFlexGridReceitas.Rows - 1) >= 1 Then 'for Even number Rows
                                                 For intX = 0 To MSHFlexGridReceitas.Cols - 1
                                                        MSHFlexGridReceitas.Row = MSHFlexGridReceitas.Rows - 1
                                                        MSHFlexGridReceitas.Col = intX
                                                        MSHFlexGridReceitas.CellBackColor = RGB(255, 69, 0)
                                                 Next intX
                                            End If
                                   End If
                                   MSHFlexGridReceitas.AddItem vbNullString
                                   If !status = "RECEBIDA" Then
                                        LblTotalRecebido.Caption = CDbl(LblTotalRecebido.Caption) + !Valor
                                   Else
                                        LblTotalAReceber.Caption = CDbl(LblTotalAReceber.Caption) + !Valor
                                   End If
                                   
                                      
                                   .MoveNext
                          Loop
                        End If
                        .Close
                        Set rstNotas = Nothing
                   End With
                   LblTotalAReceber.Caption = Format(LblTotalAReceber.Caption, cMaskCurrency)
                   LblTotalRecebido.Caption = Format(LblTotalRecebido.Caption, cMaskCurrency)
                   
                   
                   'Carregando Despesas
                   Set CmdNotas.ActiveConnection = CnnConexao
                       CmdNotas.CommandText = "SP_ReturnNotasContasAPagarEPagas"
                   Set rstNotas = CmdNotas.Execute(, Array(Str(Date), Str(Date)), adCmdStoredProc)
       
                  LblTotalAPagar.Caption = 0
                  With rstNotas
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   MSHFlexGridDespesas.TextMatrix(MSHFlexGridDespesas.Rows - 1, 0) = !ID_Financas
                                   MSHFlexGridDespesas.TextMatrix(MSHFlexGridDespesas.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                   MSHFlexGridDespesas.TextMatrix(MSHFlexGridDespesas.Rows - 1, 2) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                   MSHFlexGridDespesas.TextMatrix(MSHFlexGridDespesas.Rows - 1, 3) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                   MSHFlexGridDespesas.TextMatrix(MSHFlexGridDespesas.Rows - 1, 4) = IIf(IsNull(!status), vbNullString, !status)
                                   S_FlexGridColor MSHFlexGridDespesas
                                   MSHFlexGridDespesas.AddItem vbNullString
                                   If !status = "PAGO" Then
                                        LblTotalPago.Caption = CDbl(LblTotalPago.Caption) + !Valor
                                   Else
                                        LblTotalAPagar.Caption = CDbl(LblTotalAPagar.Caption) + !Valor
                                   End If
                                   .MoveNext
                          Loop
                        End If
                        .Close
                        Set rstNotas = Nothing
                   End With
                   LblTotalAPagar.Caption = Format(LblTotalAPagar.Caption, cMaskCurrency)
                   LblTotalPago.Caption = Format(LblTotalPago.Caption, cMaskCurrency)
                   
                  
                   'Carregando Contratos q Vencem Hoje
                   Set CmdNotas.ActiveConnection = CnnConexao
                       CmdNotas.CommandText = "SP_ReturnContratosVencemHoje"
                   Set rstNotas = CmdNotas.Execute(, Str(Date), adCmdStoredProc)
       
                   LblTotalContratos.Caption = 0
                   With rstNotas
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   MSHFlexGridContratosVencemHoje.TextMatrix(MSHFlexGridContratosVencemHoje.Rows - 1, 0) = !ID_Orcamento
                                   MSHFlexGridContratosVencemHoje.TextMatrix(MSHFlexGridContratosVencemHoje.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                   MSHFlexGridContratosVencemHoje.TextMatrix(MSHFlexGridContratosVencemHoje.Rows - 1, 2) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                   MSHFlexGridContratosVencemHoje.TextMatrix(MSHFlexGridContratosVencemHoje.Rows - 1, 3) = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                                   MSHFlexGridContratosVencemHoje.TextMatrix(MSHFlexGridContratosVencemHoje.Rows - 1, 4) = IIf(IsNull(!TotalOrcamento), vbNullString, Format(!TotalOrcamento, cMaskCurrency))
                                   MSHFlexGridContratosVencemHoje.TextMatrix(MSHFlexGridContratosVencemHoje.Rows - 1, 5) = IIf(IsNull(!FlagRenovado), vbNullString, !FlagRenovado)
                                   S_FlexGridColor MSHFlexGridContratosVencemHoje
                                   MSHFlexGridContratosVencemHoje.AddItem vbNullString
                                   LblTotalContratos.Caption = LblTotalContratos.Caption + !TotalOrcamento
                                   .MoveNext
                          Loop
                        End If
                        .Close
                        Set rstNotas = Nothing
                   End With
                   LblTotalAPagar.Caption = Format(LblTotalAPagar.Caption, cMaskCurrency)
                   LblTotalPago.Caption = Format(LblTotalPago.Caption, cMaskCurrency)
                   LblTotalContratos.Caption = Format(LblTotalContratos.Caption, cMaskCurrency)
                   
                    'Carregando Contratos q Vencem em 5 dias
                   Set CmdNotas.ActiveConnection = CnnConexao
                       CmdNotas.CommandText = "SP_ReturnContratosVencem5dias"
                   Set rstNotas = CmdNotas.Execute(, Array(Str(Date - 365), Str(Date + 3)), adCmdStoredProc)
       
                   LblTotalContrato5Dias.Caption = 0
'                   With rstNotas
'                       If .RecordCount > 0 Then
'                          .MoveLast: .MoveFirst
'                          Do While Not .EOF
'                                   MSHFlexGridContratosVencem5dias.TextMatrix(MSHFlexGridContratosVencem5dias.Rows - 1, 0) = !ID_Orcamento
'                                   MSHFlexGridContratosVencem5dias.TextMatrix(MSHFlexGridContratosVencem5dias.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
'                                   MSHFlexGridContratosVencem5dias.TextMatrix(MSHFlexGridContratosVencem5dias.Rows - 1, 2) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
'                                   MSHFlexGridContratosVencem5dias.TextMatrix(MSHFlexGridContratosVencem5dias.Rows - 1, 3) = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
'                                   MSHFlexGridContratosVencem5dias.TextMatrix(MSHFlexGridContratosVencem5dias.Rows - 1, 4) = IIf(IsNull(!TotalOrcamento), vbNullString, Format(!TotalOrcamento, cMaskCurrency))
'                                   MSHFlexGridContratosVencem5dias.TextMatrix(MSHFlexGridContratosVencem5dias.Rows - 1, 5) = IIf(IsNull(!FlagRenovado), vbNullString, !FlagRenovado)
'                                   MSHFlexGridContratosVencem5dias.AddItem vbNullString
'                                   LblTotalContrato5Dias.Caption = LblTotalContrato5Dias.Caption + !TotalOrcamento
'                                   .MoveNext
'                          Loop
'                        End If
'                        .Close
'                        Set rstNotas = Nothing
'                   End With
        
                        
                    With rstNotas
                        If .RecordCount = 0 Then Exit Sub
                        
                        MSHFlexGridContratosVencem5dias.Rows = .RecordCount + 1
                        MSHFlexGridContratosVencem5dias.Cols = .Fields.Count
                        MSHFlexGridContratosVencem5dias.Row = 1
                        MSHFlexGridContratosVencem5dias.Col = 0
                        MSHFlexGridContratosVencem5dias.RowSel = MSHFlexGridContratosVencem5dias.Rows - 1
                        MSHFlexGridContratosVencem5dias.ColSel = MSHFlexGridContratosVencem5dias.Cols - 1
                        
                        MSHFlexGridContratosVencem5dias.Clip = rstNotas.GetString(adClipString, -1, Chr(9), Chr(13), vbNullString)
                        MSHFlexGridContratosVencem5dias.Row = 1
                        'LblTotalContrato5Dias.Caption = LblTotalContrato5Dias.Caption + !TotalOrcamento
                        Set rstNotas = Nothing
                        Screen.MousePointer = vbDefault
                   End With
                   
                   SCorStatusContrato
                   LblTotalAPagar.Caption = Format(LblTotalAPagar.Caption, cMaskCurrency)
                   LblTotalPago.Caption = Format(LblTotalPago.Caption, cMaskCurrency)
                   LblTotalContrato5Dias.Caption = Format(LblTotalContrato5Dias.Caption, cMaskCurrency)
                   
                   'LblTotalClientes.Caption = F_TotalContratos()
                 ' LblTotalFornecedores.Caption = F_TotalCadastrados(False)
                   
S_EndOFMessage
End Sub



Private Sub SCorStatusContrato()
         Dim CountFor As Integer
         
         With MSHFlexGridContratosVencemHoje
              For CountFor = 1 To .Rows - 1
                  If .TextMatrix(CountFor, 1) <> vbNullString Then
                    If .TextMatrix(CountFor, 5) = True Then
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountFor
                              .Col = CountForColors
                              .CellFontBold = True
                              .CellForeColor = RGB(46, 139, 87)
                              .CellBackColor = RGB(255, 165, 0)
                          Next
                       Else
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountFor
                              .Col = CountForColors
                              .CellFontBold = False
                              '.CellBackColor = RGB(255, 165, 0)
                          Next
                       End If
                   End If
              Next
         End With
         
'         With MSHFlexGridContratosVencem5dias
'              For CountFor = 1 To .Rows - 1
'                  If .TextMatrix(CountFor, 1) <> vbNullString Then
'                    If .TextMatrix(CountFor, 5) = True Then
'                          For CountForColors = 1 To .Cols - 1
'                              .Row = CountFor
'                              .Col = CountForColors
'                              .CellFontBold = True
'                              .CellForeColor = RGB(46, 139, 87)
'                              .CellBackColor = RGB(255, 165, 0)
'                          Next
'                       Else
'                          For CountForColors = 1 To .Cols - 1
'                              .Row = CountFor
'                              .Col = CountForColors
'                              .CellFontBold = False
'                              '.CellBackColor = RGB(255, 165, 0)
'                          Next
'                       End If
'                   End If
'              Next
'         End With
End Sub

Private Sub MSHFlexGridContratosVencem5dias_Click()
        With MSHFlexGridContratosVencem5dias
             If .TextMatrix(.Row, 0) = "" Then Exit Sub
             VendasOrcamentos.txtAutomatico.Text = .TextMatrix(.Row, 0)
        End With
End Sub

Private Sub MSHFlexGridContratosVencemHoje_DblClick()
        With MSHFlexGridContratosVencemHoje
             If .TextMatrix(.Row, 0) = "" Then Exit Sub
             VendasOrcamentos.txtAutomatico.Text = .TextMatrix(.Row, 0)
        End With
End Sub

Private Sub MSHFlexGridDespesas_Click()
        With MSHFlexGridDespesas
             If .TextMatrix(.Row, 0) = "" Then Exit Sub
             FinanceiroFinanceiro.FrameFinancas(3).Visible = False
             FinanceiroFinanceiro.FrameFinancas(0).Visible = True
             pFinanceiroOperation = False
             FinanceiroFinanceiro.txtAutomaticoGrade.Text = .TextMatrix(.Row, 0)
        End With
End Sub

Private Sub MSHFlexGridReceitas_Click()
        With MSHFlexGridReceitas
             If .TextMatrix(.Row, 0) = "" Then Exit Sub
             FinanceiroFinanceiro.FrameFinancas(3).Visible = False
             FinanceiroFinanceiro.FrameFinancas(0).Visible = True
             pFinanceiroOperation = True
             FinanceiroFinanceiro.txtAutomaticoGrade.Text = .TextMatrix(.Row, 0)
        End With
End Sub
