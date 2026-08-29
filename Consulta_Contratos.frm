VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ConsultaContratos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Contratos Não Renovados"
   ClientHeight    =   8415
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14835
   Icon            =   "Consulta_Contratos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8415
   ScaleWidth      =   14835
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8895
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14775
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   5880
         ScaleHeight     =   225
         ScaleWidth      =   345
         TabIndex        =   16
         Top             =   8040
         Width           =   375
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H000080FF&
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         ScaleHeight     =   225
         ScaleWidth      =   345
         TabIndex        =   15
         Top             =   8040
         Width           =   375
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
         Left            =   2040
         TabIndex        =   1
         Top             =   120
         Width           =   12615
         Begin VB.Frame FrameDate 
            ForeColor       =   &H00800000&
            Height          =   1095
            Left            =   120
            TabIndex        =   4
            Top             =   240
            Width           =   3615
            Begin rdActiveDate.ActiveDate actDateBegin 
               Height          =   315
               Left            =   2040
               TabIndex        =   5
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
               TabIndex        =   6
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
               ForeColor       =   &H00404040&
               Height          =   240
               Index           =   3
               Left            =   360
               TabIndex        =   8
               Top             =   240
               Width           =   1200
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
               ForeColor       =   &H00404040&
               Height          =   240
               Index           =   4
               Left            =   480
               TabIndex        =   7
               Top             =   720
               Width           =   1080
            End
         End
         Begin VB.TextBox txtCliente 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3840
            MaxLength       =   100
            TabIndex        =   3
            Top             =   480
            Width           =   6375
         End
         Begin VB.CommandButton cmdConsultaClientes 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   10200
            Picture         =   "Consulta_Contratos.frx":3AFA
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   480
            Width           =   375
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   1
            Left            =   10680
            TabIndex        =   9
            ToolTipText     =   "Pesquisar"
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
            Picture         =   "Consulta_Contratos.frx":57F4
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   2
            Left            =   10680
            TabIndex        =   10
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
            Picture         =   "Consulta_Contratos.frx":59FD
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   10680
            TabIndex        =   17
            ToolTipText     =   "Sair da Consulta"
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
            Picture         =   "Consulta_Contratos.frx":5BE6
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   3
            Left            =   120
            TabIndex        =   18
            ToolTipText     =   "Imprimir"
            Top             =   1440
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   873
            Caption         =   "Imprimir Pesquisa"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Consulta_Contratos.frx":5DDA
            BackColor       =   14215660
         End
         Begin VB.Label Label3 
            Caption         =   "Cliente"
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
            Left            =   3840
            TabIndex        =   11
            Top             =   240
            Width           =   1335
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   5655
         Left            =   120
         TabIndex        =   12
         Top             =   2280
         Width           =   14535
         _ExtentX        =   25638
         _ExtentY        =   9975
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
         Picture         =   "Consulta_Contratos.frx":5FC3
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label4 
         Caption         =   "Contratos Vencidos:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   240
         TabIndex        =   14
         Top             =   8040
         Width           =   3375
      End
      Begin VB.Label Label5 
         Caption         =   "Contratos a Vencer:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   3600
         TabIndex        =   13
         Top             =   8040
         Width           =   2655
      End
   End
End
Attribute VB_Name = "ConsultaContratos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim FlagAvisosFinanceirosParcial As Boolean

Private Sub SGradeTitulo()
        With MSHFlexGridConsultas
              .Clear: .Rows = 2: .Cols = 10: .Row = 0
              .Col = 0: .Text = "ID": .ColWidth(0) = 0
              .Col = 1: .Text = "Contrato": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 2: .Text = "Cliente": .ColWidth(2) = 4050: .ColAlignment(2) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 3: .Text = "Inicio": .ColWidth(3) = 1100: .ColAlignment(3) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 4: .Text = "Hora": .ColWidth(4) = 1100: .ColAlignment(4) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 5: .Text = "Vencimento": .ColWidth(5) = 1100: .ColAlignment(5) = flexAlignCenterCenter: .CellFontBold = True
              .Col = 6: .Text = "Obra": .ColWidth(6) = 4140: .ColAlignment(6) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 7: .Text = "Valor": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignRightCenter: .CellFontBold = True
              .Col = 8: .Text = "Faturado": .ColWidth(8) = 1000: .ColAlignment(8) = flexAlignLeftCenter: .CellFontBold = True
              .Col = 9: .Text = "Renovado": .ColWidth(9) = 0
              .Row = 1: .Col = 2
        End With
 
        S_EndOFMessage
End Sub
Private Sub DesfazerFiltro()
          SGradeTitulo
          txtCliente.Text = vbNullString
          actDateBegin.SetFocus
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
         Me.Left = (HBSLoc.Width - Me.Width) / 2
         Me.Top = 60
         S_BackColor Me
         Show
         SGradeTitulo
         actDateBegin.Text = Date - 360
         actDateEndBegin.Text = Date + 60
         Picture1.BackColor = &H80FF&
         Picture2.BackColor = &HFFFFFF
         
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                 Case 0: Unload Me
                 Case 1: SCarregaDados
                 Case 2: DesfazerFiltro
                 Case 3: ImprimirPesquisa
        End Select
End Sub

Private Sub ImprimirPesquisa()
          Dim WhatReport As String
          Dim CountDetalhes As Integer

          If MSHFlexGridConsultas.Rows = 1 Then Exit Sub
          
          CnnConexao.Execute "Delete * from Temp_RelatorioContratos"
          
          With MSHFlexGridConsultas
                    For CountDetalhes = 1 To .Rows - 1
                        If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                   SqlView = "insert into Temp_RelatorioContratos (ID_Orcamento) " & _
                                              " Values (" & .TextMatrix(CountDetalhes, 0) & ")"
                                   CnnConexao.Execute SqlView
                        End If
                    Next
          End With

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptConsultaContratos.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       Exit Sub
                    End If


          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)

                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                    pCrystalReport.RecordSelectionFormula = "{Temp_RelatorioContratos.FlagExclusao}=False "
                    pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")

          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport

           Set pCrystalReport = Nothing
           Set pCrystalDatabase = Nothing
           Set pCrystalDatabaseTables = Nothing
           Set pCrystalSubReport = Nothing

           S_EndOFMessage

End Sub
Private Sub SCarregaDados()
                  
                  SGradeTitulo
                  
        S_Message "Carga de registro..."
                  Dim CmdNotas As New ADODB.Command
                  Dim rstNotas As New ADODB.Recordset
                 
                   Set CmdNotas.ActiveConnection = CnnConexao
                       CmdNotas.CommandText = IIf(txtCliente.Text = "", "SP_ReturnContratosNaoRenovados", "SP_ReturnContratosNaoRenovadosPorCliente")
                   If txtCliente.Text = "" Then
                          Set rstNotas = CmdNotas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                   Else
                          Set rstNotas = CmdNotas.Execute(, Array("%" & txtCliente.Text & "%", actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                   End If
       
                    With rstNotas
                        If .RecordCount = 0 Then
                           MsgBox "Não há dados nesses parametros", vbCritical
                           actDateBegin.SetFocus
                           Exit Sub
                        End If
                        MSHFlexGridConsultas.Rows = .RecordCount + 1
                        MSHFlexGridConsultas.Cols = .Fields.Count
                        MSHFlexGridConsultas.Row = 1
                        MSHFlexGridConsultas.Col = 0
                        MSHFlexGridConsultas.RowSel = MSHFlexGridConsultas.Rows - 1
                        MSHFlexGridConsultas.ColSel = MSHFlexGridConsultas.Cols - 1
                        
                        MSHFlexGridConsultas.Clip = rstNotas.GetString(adClipString, -1, Chr(9), Chr(13), vbNullString)
                        MSHFlexGridConsultas.Row = 1
                        'LblTotalContrato5Dias.Caption = LblTotalContrato5Dias.Caption + !TotalOrcamento
                        Set rstNotas = Nothing
                        Screen.MousePointer = vbDefault
                   End With
                   
                   SCorStatusContrato
                   
S_EndOFMessage
End Sub

Private Sub SCorStatusContrato()
         Dim CountFor As Integer
         
         With MSHFlexGridConsultas
              For CountFor = 1 To .Rows - 1
                  If .TextMatrix(CountFor, 1) <> vbNullString Then
                        If Format(.TextMatrix(CountFor, 5), "yyyy/mm/dd") < Format(Date, "yyyy/mm/dd") Then
                              For CountForColors = 1 To .Cols - 1
                                  .Row = CountFor
                                  .Col = CountForColors
                                  '.CellFontBold = True
                                  .CellForeColor = RGB(46, 139, 87)
                                  .CellBackColor = RGB(255, 165, 0)
                              Next
                        End If
                   End If
              Next
         End With
         

End Sub

Private Sub MSHFlexGridConsultas_DblClick()
        With MSHFlexGridConsultas
             If .TextMatrix(.Row, 0) = "" Then Exit Sub
             VendasOrcamentos.txtAutomatico.Text = .TextMatrix(.Row, 0)
        End With
End Sub
