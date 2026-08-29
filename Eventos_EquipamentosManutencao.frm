VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form EventosEquipamentosEmManutencao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Equipamentos em Manutenção"
   ClientHeight    =   8610
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   17655
   Icon            =   "Eventos_EquipamentosManutencao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8610
   ScaleWidth      =   17655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   17295
      Begin VB.Frame Frame2 
         Caption         =   "Pesquisa"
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
         Height          =   1095
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   14895
         Begin VB.TextBox txtPatrimonio 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   240
            MaxLength       =   20
            TabIndex        =   7
            Top             =   600
            Width           =   1095
         End
         Begin VB.TextBox txtEquipamento 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   1680
            MaxLength       =   20
            TabIndex        =   6
            Top             =   600
            Width           =   6495
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   3
            Left            =   10920
            TabIndex        =   14
            ToolTipText     =   "Pesquisar Lançamentos"
            Top             =   240
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1296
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
            Picture         =   "Eventos_EquipamentosManutencao.frx":0C9A
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   4
            Left            =   12840
            TabIndex        =   15
            ToolTipText     =   "Retirar Filtro"
            Top             =   240
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1296
            Caption         =   "Limpar Filtro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Eventos_EquipamentosManutencao.frx":0EA3
            BackColor       =   14215660
         End
         Begin VB.Label Label1 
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
            Height          =   255
            Left            =   240
            TabIndex        =   9
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label3 
            Caption         =   "Equipamento"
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
            Height          =   255
            Left            =   1680
            TabIndex        =   8
            Top             =   360
            Width           =   1575
         End
      End
      Begin VB.CheckBox ChkMarcarTodos 
         Caption         =   "Marcar Todos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   15120
         TabIndex        =   1
         Top             =   1680
         Width           =   1695
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   0
         Left            =   15240
         TabIndex        =   2
         ToolTipText     =   "Sair "
         Top             =   3840
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "      Sair        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EquipamentosManutencao.frx":108C
         BackColor       =   14215660
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
         Height          =   6735
         Left            =   120
         TabIndex        =   3
         Top             =   1680
         Width           =   14895
         _ExtentX        =   26273
         _ExtentY        =   11880
         _Version        =   393216
         BackColorFixed  =   16711680
         ForeColorFixed  =   8421504
         BackColorSel    =   8388608
         ForeColorSel    =   8421504
         GridColorFixed  =   8421504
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   1
         Left            =   15240
         TabIndex        =   16
         ToolTipText     =   "Liberar Equipamentos Selecionados"
         Top             =   2160
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "       Liberar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EquipamentosManutencao.frx":1280
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   2
         Left            =   15240
         TabIndex        =   17
         ToolTipText     =   "Relatórios"
         Top             =   3000
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "   Relatorio"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EquipamentosManutencao.frx":1473
         BackColor       =   14215660
      End
      Begin VB.Label LblTotalEquipamentos 
         Alignment       =   2  'Center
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
         Height          =   375
         Left            =   15240
         TabIndex        =   13
         Top             =   7800
         Width           =   1575
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Manutenção"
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
         Height          =   375
         Left            =   15240
         TabIndex        =   12
         Top             =   7320
         Width           =   1575
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Em"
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
         Height          =   255
         Left            =   15240
         TabIndex        =   11
         Top             =   7080
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Equipamentos"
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
         Height          =   375
         Left            =   15240
         TabIndex        =   10
         Top             =   6840
         Width           =   1575
      End
      Begin VB.Label LblFormaFaturar 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Equipamentos em Manutenção"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   270
         Left            =   5520
         TabIndex        =   4
         Top             =   1320
         Width           =   4035
      End
   End
   Begin MSComctlLib.ImageList ImageListClientes 
      Left            =   11520
      Top             =   7080
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":1670
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":1AC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":1DE0
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":20FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":2550
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":26AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":2804
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":8AAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":8DC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_EquipamentosManutencao.frx":9216
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Line Line3 
      X1              =   2520
      X2              =   2520
      Y1              =   -1080
      Y2              =   -1200
   End
End
Attribute VB_Name = "EventosEquipamentosEmManutencao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstOrdemServico As New ADODB.Recordset
Dim cmdOrdemServico As New ADODB.Command
Dim CountGrid As Integer
Dim CountFor As Integer
Dim TotalEquipamentos As Integer


Private Sub SCarregarDados()
On Error Resume Next
        Dim rstCarregarDados As New ADODB.Recordset
        Dim cmdCarregarDados As New ADODB.Command
        
        If txtPatrimonio.Text = vbNullString And txtEquipamento.Text = vbNullString Then
           Set cmdCarregarDados.ActiveConnection = CnnConexao
                            cmdCarregarDados.CommandText = "SP_ReturnEquipamentosManutencao"
                        Set rstCarregarDados = cmdCarregarDados.Execute(, , adCmdStoredProc)
        
        Else
         
                If txtPatrimonio.Text <> vbNullString Then
                        Set cmdCarregarDados.ActiveConnection = CnnConexao
                            cmdCarregarDados.CommandText = "SP_ReturnEquipamentosManutencaoPatrimonio"
                        Set rstCarregarDados = cmdCarregarDados.Execute(, txtPatrimonio.Text & "%", adCmdStoredProc)
                End If
                If txtEquipamento.Text <> vbNullString Then
                        Set cmdCarregarDados.ActiveConnection = CnnConexao
                            cmdCarregarDados.CommandText = "SP_ReturnEquipamentosManutencaoEquipamento"
                        Set rstCarregarDados = cmdCarregarDados.Execute(, txtEquipamento.Text & "%", adCmdStoredProc)
                End If
        End If
        With rstCarregarDados
                    STituloGrade
                    If .RecordCount = 0 Then
                            S_ErroBox "Não há dados nos parametros escolhidos.", _
                                      "Informe os parametros novamente e clique em Carregar.", _
                                      "Validação de Faturamento"
                            Exit Sub
                    Else
                            .MoveLast: .MoveFirst
                            LblTotalEquipamentos.Caption = 0
                            Do While Not .EOF
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_OrdemServico
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!ID_OrdemServico), vbNullString, F_Zero(!ID_OrdemServico, 5))
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!quantidade), 0, !quantidade)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = IIf(IsNull(!ID_OrdemServicoPecas), vbNullString, !ID_OrdemServicoPecas)
                                    
                                    MSHFlexGrid.AddItem vbNullString
                                    LblTotalEquipamentos.Caption = CDbl(LblTotalEquipamentos.Caption) + IIf(IsNull(!PATRIMONIO), 0, !PATRIMONIO)
                                    .MoveNext
                            Loop
                    End If
        End With
        S_EndOFMessage
End Sub
Private Sub SLiberarEquipamentos()
        If MsgBox("Confirma Liberação dos Equipamentos Marcados?", _
                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                   "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                          

        With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                  
                                 CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio Set " & _
                                                    "  FlagManutencao = False " & _
                                                    " Where Patrimonio = '" & .TextMatrix(CountFor, 4) & "'"
                                  
                                 CnnConexao.Execute "Update Eventos_OrdemServicoItens Set " & _
                                                    "  FlagLiberado = true " & _
                                                    " Where ID_OrdemServicoItem = " & .TextMatrix(CountFor, 9)
                          End If
                   End If
               Next
         End With
         MsgBox "Operação concluida com sucesso...", vbExclamation, "Equipamentos Liberados"
         
         
GoSToSave:
         S_EndOFMessage
End Sub
Private Sub SToExit()
        Unload Me
End Sub

Private Sub ChkMarcarTodos_Click()
        Dim CountDetalhes As Integer
        Dim Forloop As Integer
        If ChkMarcarTodos.Value Then
                 
                
                  With MSHFlexGrid
                          For CountDetalhes = 1 To .Rows - 1
                                  .Row = CountDetalhes
                                  For Forloop = 0 To .Cols - 1
                                       .Col = Forloop
                                       .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                       .CellForeColor = vbBlack 'Muda a Cor da Letra
                                  Next
                          Next
                 End With
        Else
                  With MSHFlexGrid
                          For CountDetalhes = 1 To .Rows - 1
                                  .Row = CountDetalhes
                                  For Forloop = 0 To .Cols - 1
                                       .Col = Forloop
                                       .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                       .CellForeColor = vbBlack 'Muda a Cor da Letra
                                  Next
                          Next
                 End With
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        S_CenterFormsSon HBSLoc, Me, 800
        Show
        Me.Top = 60
        S_BackColor Me

        STituloGrade
        SCarregarDados
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstOrdemServico.Close
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
        End Select
End Sub

Private Sub STituloGrade()
            With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 10: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "OS": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Codigo": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Equipamento": .ColWidth(3) = 4500: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Patrimonio": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Qtde.": .ColWidth(5) = 700: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Contrato": .ColWidth(6) = 1100: .ColAlignment(6) = flexAlignCenterCenter
                       .Col = 7: .Text = "Obra": .ColWidth(7) = 4350: .ColAlignment(7) = flexAlignLeftCenter
                       .Col = 8: .Text = "Data": .ColWidth(8) = 1200: .ColAlignment(8) = flexAlignCenterCenter
                       .Col = 9: .ColWidth(9) = 0
                       .Row = 1: .Col = 2
            End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 0: SToExit
                   Case 1: SLiberarEquipamentos
                   Case 2: SToReport
                   Case 3: SCarregarDados
                   Case 4
                          txtPatrimonio.Text = vbNullString
                          txtEquipamento.Text = vbNullString
                          SCarregarDados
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

Private Sub SToReport()
         Dim IDOrdemServico As Long
         With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then IDOrdemServico = .TextMatrix(CountFor, 0)
                   End If
               Next
         End With


        Dim CountTable As Long

        S_Message "Carregando View do Relatório..."
        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServico.rpt")

        Set pCrystalDatabase = pCrystalReport.Database
        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

        S_Message "Parametros redefinidos pelo sistema..."
        S_ImpPreview

        S_Message "Verificando localização da base de dados..."
        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
            pCrystalDatabaseTable.Location = IniPathDataBase
        Next
        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & IDOrdemServico & _
                                                " and {Eventos_OrdemServicoItens.ID_OrdemServico} = " & IDOrdemServico & _
                                                " and not {Eventos_OrdemServicoItens.FlagLiberado} "
        ToolsIimpression.CRViewerRelatorios.Refresh
        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
        ToolsIimpression.CRViewerRelatorios.ViewReport
        
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing
        
        S_EndOFMessage

End Sub




