VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Movimento_TelemarketingAgenda 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Telemarketing Agendamentos"
   ClientHeight    =   8085
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14145
   Icon            =   "Movimento_TelemarketingAgenda.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8085
   ScaleWidth      =   14145
   Begin VB.Frame Frame2 
      Caption         =   "Agendamentos"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   8055
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14055
      Begin VB.TextBox txtTotalLigações 
         Appearance      =   0  'Flat
         Height          =   405
         Left            =   12525
         TabIndex        =   12
         Top             =   7440
         Width           =   1455
      End
      Begin VB.Frame Frame3 
         Height          =   1935
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   10095
         Begin rdActiveDate.ActiveDate actDateBegin 
            Height          =   315
            Left            =   8520
            TabIndex        =   2
            Top             =   480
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
            Left            =   8520
            TabIndex        =   3
            Top             =   960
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
         Begin SimpleCombo.Combo CboStatus 
            Height          =   315
            Left            =   120
            TabIndex        =   4
            Top             =   1080
            Width           =   4095
            _ExtentX        =   7223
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
         Begin SimpleCombo.Combo CmbVendedor 
            Height          =   315
            Left            =   120
            TabIndex        =   13
            Top             =   480
            Width           =   4095
            _ExtentX        =   7223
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
         Begin VB.Label LabelImpression 
            AutoSize        =   -1  'True
            Caption         =   "Vendedor:"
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
            Left            =   120
            TabIndex        =   14
            Top             =   240
            Width           =   945
         End
         Begin VB.Label LabelImpression 
            AutoSize        =   -1  'True
            Caption         =   "Informe a data Inicial:"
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
            Left            =   6600
            TabIndex        =   7
            Top             =   480
            Width           =   1875
         End
         Begin VB.Label LabelImpression 
            AutoSize        =   -1  'True
            Caption         =   "Informe a data Final:"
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
            Left            =   6600
            TabIndex        =   6
            Top             =   960
            Width           =   1800
         End
         Begin VB.Label LabelImpression 
            AutoSize        =   -1  'True
            Caption         =   "Status:"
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
            Left            =   120
            TabIndex        =   5
            Top             =   840
            Width           =   600
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridAgendamento 
         Height          =   4935
         Left            =   120
         TabIndex        =   8
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   2400
         Width           =   13860
         _ExtentX        =   24448
         _ExtentY        =   8705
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
         Height          =   735
         Index           =   0
         Left            =   12240
         TabIndex        =   9
         ToolTipText     =   "Relatórios"
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
         Caption         =   "Imprimir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Movimento_TelemarketingAgenda.frx":27A2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   1
         Left            =   12240
         TabIndex        =   15
         ToolTipText     =   "Sair do cadastro de Telemarketing"
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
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
         Picture         =   "Movimento_TelemarketingAgenda.frx":44AC
         BackColor       =   14215660
      End
      Begin VB.Label LabelImpression 
         AutoSize        =   -1  'True
         Caption         =   "Total de Ligações a fazer:"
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
         Height          =   360
         Index           =   1
         Left            =   9600
         TabIndex        =   11
         Top             =   7560
         Width           =   2730
      End
      Begin VB.Label LblTotalLigacoesFazer 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   10200
         TabIndex        =   10
         Top             =   5520
         Width           =   1335
      End
   End
End
Attribute VB_Name = "Movimento_TelemarketingAgenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTelemarketing As New ADODB.Recordset
Dim rstAgendamento As New ADODB.Recordset
Dim SqlViewTelemarketing As String
Dim SqlViewAgendamento As String
Dim LiTelemarketingID As ListItem
Private Sub STitleAgendamento()
        With MSHFlexGridAgendamento
                .Clear: .Rows = 2: .Cols = 8: .Row = 0
                .Col = 0: .ColWidth(0) = 0
                .Col = 1: .Text = "Data": .ColWidth(1) = 1200: .ColAlignment(1) = flexAlignLeftCenter
                .Col = 2: .Text = "Telemarketing": .ColWidth(2) = 4200: .ColAlignment(2) = flexAlignLeftCenter
                .Col = 3: .Text = "Contato": .ColWidth(3) = 2200: .ColAlignment(3) = flexAlignLeftCenter
                .Col = 4: .Text = "Telefone": .ColWidth(3) = 2200: .ColAlignment(4) = flexAlignLeftCenter
                .Col = 5: .Text = "Descrição": .ColWidth(4) = 5000: .ColAlignment(5) = flexAlignLeftCenter
                .Col = 6: .Text = "Resultado": .ColWidth(5) = 1300: .ColAlignment(6) = flexAlignLeftCenter
                .Col = 7: .Text = "Atendido": .ColWidth(7) = 0
                .Row = 1: .Col = 2
       End With

End Sub

Private Sub SToLoadAgendamentos()
'        on error GoTo errGoSToLoad

        Dim rstAgendamentos As New ADODB.Recordset
        Dim cmdAgendamentos As New ADODB.Command
        
        Set cmdAgendamentos.ActiveConnection = CnnConexao
            cmdAgendamentos.CommandText = "SP_ReturnTelemarketingAgenda"
        Set rstAgendamentos = cmdAgendamentos.Execute(, CmbVendedor.ID, adCmdStoredProc)
        STitleAgendamento
        With rstAgendamentos
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                                 
                                 MSHFlexGridAgendamento.TextMatrix(MSHFlexGridAgendamento.Rows - 1, 0) = !ID_Telemarketing
                                 MSHFlexGridAgendamento.TextMatrix(MSHFlexGridAgendamento.Rows - 1, 1) = IIf(IsNull(!DataAviso), vbNullString, !DataAviso)
                                 MSHFlexGridAgendamento.TextMatrix(MSHFlexGridAgendamento.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                 MSHFlexGridAgendamento.TextMatrix(MSHFlexGridAgendamento.Rows - 1, 3) = IIf(IsNull(!Contato), vbNullString, !Contato)
                                 MSHFlexGridAgendamento.TextMatrix(MSHFlexGridAgendamento.Rows - 1, 4) = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                                 MSHFlexGridAgendamento.TextMatrix(MSHFlexGridAgendamento.Rows - 1, 5) = IIf(IsNull(!Dialogo), vbNullString, !Dialogo)
                                 MSHFlexGridAgendamento.TextMatrix(MSHFlexGridAgendamento.Rows - 1, 6) = IIf(IsNull(!Resultado), vbNullString, !Resultado)
                                 MSHFlexGridAgendamento.AddItem vbNullString
                                 .MoveNext
                Loop
                .Close
                Set rstAgendamentos = Nothing
                Set cmdAgendamentos = Nothing
             End If
        End With
        
GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToAgendamento()
            Dim rstAgendamentoAutomatico As New ADODB.Recordset
            Dim cmdAgendamentoAutomatico As New ADODB.Command
            
            Let SqlViewAgendamento = "Select * From  Movimento_TelemarketingAgendamento " & _
                                     "Where Movimento_TelemarketingAgendamento.FlagExclusao =False"
            rstAgendamento.Open SqlViewAgendamento, CnnConexao, adOpenKeyset, adCmdTable
            'Agenda Clientes que não fazem compras ha 20 dias
            Set cmdAgendamentoAutomatico.ActiveConnection = CnnConexao
                cmdAgendamentoAutomatico.CommandText = "SP_ReturnClientesAgendamento"
            Set rstAgendamentoAutomatico = cmdAgendamentoAutomatico.Execute(, , adCmdStoredProc)
                 
            If rstAgendamentoAutomatico.RecordCount > 0 Then rstAgendamentoAutomatico.MoveFirst
            Do While Not rstAgendamentoAutomatico.EOF
                    With rstAgendamento
                        .AddNew
                        !DataAviso = Date
                        !ID_Operador = rstAgendamentoAutomatico!ID_Operadores
                        !ID_Cliente = rstAgendamentoAutomatico!ID_Cliente
                        !Descricao = "Agendamento Automático"
                        !Atendido = 0
                        !DataCadastro = Date
                        .Update
                        rstAgendamentoAutomatico.MoveNext
                    End With
             Loop
             rstAgendamento.Close
             Set rstAgendamentoAutomatico = Nothing
             Set cmdAgendamentoAutomatico = Nothing
             Dim rstInativaClientes As New ADODB.Recordset
             Dim cmdInativaClientes As New ADODB.Command
            
         
             'Inativa Clientes que não fazem compras ha 90 dias
             CnnConexao.Execute "SP_ReturnClientesSemCompras90dias"
             
             MsgBox "Agendamento Automático e Atualização de Clientes Inativos Concluido...", vbExclamation, "Atualização com sucesso.                 "
             CmbVendedor.SetFocus
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()

        S_Message "Acionando Janela de Telemarketing..."
        S_CentralizaWin HBSLoc, Me, 800
        DoEvents
        S_BackColor Me
        Show
        Me.Top = 100
        
        Let SqlViewTelemarketing = "Select * From  Movimento_TelemarketingAgendamento " & _
                                   "Where Movimento_TelemarketingAgendamento.FlagExclusao =False"
        rstTelemarketing.Open SqlViewTelemarketing, CnnConexao, adOpenKeyset, adCmdTable
        STitleAgendamento
        SCombos
        actDateBegin.Text = Date
        actDateEndBegin.Text = Date
        
        CmbVendedor.SetFocus
        S_EndOFMessage
End Sub

Private Sub Form_Unload(Cancel As Integer)
     On Error GoTo errFormUnload
     rstTelemarketing.Close
errFormUnload:
     S_EndOFMessage
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
                   Case 1: SToExit
                 '  Case 1: SToReport
        End Select

End Sub



Private Sub SCombos()

        Dim SqlViewCombos As String
        Dim rstCombos As New ADODB.Recordset
     
        rstCombos.Open "Pesquisa_Vendedores", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                CmbVendedor.DataArray = .GetRows(.RecordCount)
             Else
                CmbVendedor.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
        
        rstCombos.Open "Pesquisa_TelemarketingStatus", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                CboStatus.DataArray = .GetRows(.RecordCount)
             Else
                CboStatus.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
End Sub



