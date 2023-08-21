VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form EventoRotulo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impressão do Rotulo"
   ClientHeight    =   3690
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7020
   Icon            =   "Evento_Rotulo.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3690
   ScaleWidth      =   7020
   Begin VB.Frame FrameRotulo 
      Height          =   2415
      Left            =   0
      TabIndex        =   2
      Top             =   840
      Width           =   6975
      Begin VB.TextBox txtNotaFiscal 
         Height          =   315
         Left            =   5160
         MaxLength       =   10
         TabIndex        =   4
         Top             =   240
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Evento_Rotulo.frx":08CA
         Top             =   240
         Width           =   480
      End
      Begin VB.Label LabelRotulo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nota Fiscal:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   240
         Left            =   3960
         TabIndex        =   3
         Top             =   240
         Width           =   1065
      End
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   8160
      Top             =   480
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
            Picture         =   "Evento_Rotulo.frx":1194
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":15E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":7890
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":7CE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":9E20
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":A6FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":AB50
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":AFA4
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":B3F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Rotulo.frx":B84C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7020
      _ExtentX        =   12383
      _ExtentY        =   1482
      ButtonWidth     =   1429
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem das Faixas de Desconto.  [F4]"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Faixa de Desconto.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   3315
      Width           =   7020
      _ExtentX        =   12383
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Evento_Rotulo.frx":11470
            Text            =   "F4_Imprimir"
            TextSave        =   "F4_Imprimir"
            Object.ToolTipText     =   "Imprimir um Rotulo.  [F7]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Evento_Rotulo.frx":17094
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Faixas de Desconto.  [ESC]"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "EventoRotulo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim VersionTheForm As String

Private Sub SToExit()
           Unload Me
End Sub

Private Sub SToReport()
        If Trim(TxtNotaFiscal.Text) = vbNullString Then
           S_ErroBox "Não foi informado nenhum número da nota fiscal", _
                          "Informe um número de nota fiscal", _
                          "Validação de dados"
           Exit Sub
        End If
        
        S_Message "Verifica o path..."
                If Dir(IniPathStructureReport & "Eve_Rotulo.rpt") = vbNullString Then
                   S_ErroBox "Relatório não encontrado...", _
                             "Não foi encontrado o relatório no path -> " & IniPathStructureReport, _
                             "Falha no relatório..."
                   GoTo GoSToReport
                End If

        S_Message "Carregando View do Relatório..."
                Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "Eve_Rotulo.rpt")
                Set pCrystalDatabase = pCrystalReport.Database
                Set pCrystalDatabaseTables = pCrystalDatabase.Tables

        S_Message "Parametros redefinidos pelo sistema..."
                S_ImpPreview

        S_Message "Verificando localização da base de dados..."
                For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                    pCrystalDatabaseTable.Location = IniPathDataBase
                Next
                pCrystalReport.RecordSelectionFormula = "not {Evento_Orcamento.FlagExclusao} and {Evento_Orcamento.NotaFiscal}=" & TxtNotaFiscal.Text
                ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                ToolsIimpression.Caption = Me.Caption
                
                'If IniPreviewDirectOutPrinter Then
                '   pCrystalReport.PrintOut False
                '   Unload ToolsIimpression
                'Else
                   ToolsIimpression.CRViewerRelatorios.ViewReport
                'End If
                
GoSToReport:
        S_EndOFMessage
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF4: SToReport
                  Case vbKeyEscape: SToExit
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        Let VersionTheForm = "V1.0.0 Impressão de Rotulo"
        S_Message "Acionando Janela da Tabela de FaixaDesconto..."
                    S_CenterFormsSon HBSLoc, Me, 800
                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                    Me.Caption = VersionTheForm
                    Show
        
        S_Message "Verificando se existe arquivo..."
                    If Not F_ResearchTables("Evento_Orcamento") Then GoTo GoForm_Load
        
        S_EndOFMessage
        Exit Sub
        
GoForm_Load:
                S_ErroBox "Tabela não existe...", "A tabela de Orçamentos não existe no banco de dados atual...", "Verificação de Tabelas..."
                S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                Exit Sub

errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        'on error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyReport": SToReport
        End Select
End Sub

Private Sub txtNotaFiscal_Change()
        ToolBarMenu.Buttons(1).Enabled = Len(TxtNotaFiscal.Text) > 0
End Sub

Private Sub txtNotaFiscal_GotFocus()
        With TxtNotaFiscal
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNotaFiscal_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then SToReport
End Sub

Private Sub txtNotaFiscal_LostFocus()
        TxtNotaFiscal.BackColor = IniColorLostFocus
End Sub
