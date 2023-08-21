VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Begin VB.Form ToolsFerramentas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configurações Técnica do Sistema..."
   ClientHeight    =   6630
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10170
   Icon            =   "Tools_Ferramentas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   10170
   Begin VB.CommandButton CommandConfiguracao 
      Caption         =   "Relatório [F4]"
      Height          =   495
      Index           =   3
      Left            =   4050
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6120
      Width           =   1455
   End
   Begin VB.CommandButton CommandConfiguracao 
      Caption         =   "Gravar [F7]"
      Enabled         =   0   'False
      Height          =   495
      Index           =   2
      Left            =   5505
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   6120
      Width           =   1455
   End
   Begin VB.CommandButton CommandConfiguracao 
      Caption         =   "Novo [F8]"
      Height          =   495
      Index           =   0
      Left            =   6960
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   6120
      Width           =   1455
   End
   Begin VB.CommandButton CommandConfiguracao 
      Caption         =   "Cancelar [Esc]"
      Height          =   495
      Index           =   1
      Left            =   8625
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6120
      Width           =   1455
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   10170
      _ExtentX        =   17939
      _ExtentY        =   1614
      ForeColorCaption=   -2147483630
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorCaption=   -2147483630
      Picture         =   "Tools_Ferramentas.frx":030A
   End
   Begin TabDlg.SSTab SSTabConfig 
      Height          =   5175
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   9128
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   706
      ForeColor       =   8421376
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Ambiente"
      TabPicture(0)   =   "Tools_Ferramentas.frx":5159
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameConfiguracao(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame FrameConfiguracao 
         Caption         =   "Ambiente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808000&
         Height          =   4500
         Index           =   0
         Left            =   120
         TabIndex        =   2
         Top             =   165
         Width           =   9930
         Begin VB.CheckBox cheToEnvironment 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Desativar tratamento de erros;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            TabIndex        =   0
            ToolTipText     =   "Permite desativar o tratamento de erro. Este desativado faz com que a cada erro que sistema econtrar o mesmo para de funcionar."
            Top             =   360
            Width           =   4695
         End
      End
   End
   Begin MSComDlg.CommonDialog CommonDialogConfig 
      Left            =   6690
      Top             =   600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "ToolsFerramentas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function RedrawWindow Lib "user32" (ByVal hwnd As Long, lprcUpdate As Any, ByVal hrgnUpdate As Long, ByVal fuRedraw As Long) As Long

Dim lLoadAlinea As Boolean

Dim xPath As Integer
Dim GoNow As Boolean

Dim CountAll As Integer
Dim Controles As Control

Dim HeWasRecorded As Boolean
Dim FlagBancoDeDados As Boolean
Dim FlagConfig As Boolean
Dim LiFormaPagamentoID As ListItem

Private Sub SDisparoButton(argIndex As Integer)
          Select Case argIndex
                    Case 0: SToNew
                    Case 1: SToExit
                    Case 2: SToSave
                    Case 3: SToReport
          End Select
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToReport()
        Dim OldFont
        Dim LineString As String
        Dim InitialPage
        Dim EndPage
        Dim NumberCopy
        
        If MsgBox("A impressão é direta na impressora" & vbCrLf & "Deseja imprimir mesmo assim ?", _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                      "Impressão direta...") Then
                      
           OldFont = Printer.FontName   ' Preserva a fonte original.
           Printer.FontName = "Times New Roman"
           Printer.FontSize = 12
           
           With CommonDialogConfig
                  .ShowPrinter
                  InitialPage = .FromPage
                  EndPage = .ToPage
                  NumberCopy = .Copies
           End With
           For CountAll = 1 To NumberCopy
               Printer.Print "ARQUIVO DE CONFIGURAÇÃO"
               Printer.Print "Data: " & Format(Date, cMaskDateFour) & " - " & Time
               Printer.Print String(20, "-")
               
               Open (App.Path & "\Inicializador.ini") For Input As #1
               Do While Not EOF(1)
                           Line Input #1, LineString
                           Printer.Print LineString
              Loop
              Printer.Print String(20, "-")
              Printer.Print App.EXEName '; "Metalurgica Reisam"
              Printer.EndDoc
              Close #1
           Next
           
           MsgBox "Impressão terminada...", vbOKOnly, "Impressão."
        End If
End Sub

Private Sub SToNew()
          If IniToEnvironmentTratamentoDeErros Then
             'on error GoTo 0
          Else
             'on error GoTo errGoSToNew
          End If
        
          For CountAll = 0 To cheToEnvironment.Count - 1
               cheToEnvironment(CountAll).Value = 0
          Next
          
          S_EndOFMessage
          Exit Sub
          
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SRubber()
        Select Case SSTabConfig.Tab
               Case 0
                    'Limpando aba Ambiente...
                    For CountAll = 0 To cheToEnvironment.Count - 1
                        cheToEnvironment(CountAll).Value = 0
                    Next
        End Select
End Sub

Private Sub SQualifyingColors()
        For Each Controles In Me.Controls
             If TypeOf Controles Is CheckBox Then
                If Controles.Value Then
                   Controles.ForeColor = &HFF0000
                Else
                   Controles.ForeColor = &H800000
                End If
            End If
        Next
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToSave
        End If

        'Environment - Flag to show
        S_WriteINI App.Path & "\Inicializador.ini", "EnvironmentInterno", "ToEnvironmentTratamentoDeErros", cheToEnvironment(0).Value
        
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SConfiguracoes()
          'on error GoTo errSConfiguracoes
        
        'Environment - Flag to show
        cheToEnvironment(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "EnvironmentInterno", "ToEnvironmentTratamentoDeErros"), 1, 0)
        
        Let GoNow = False
        Exit Sub
        
errSConfiguracoes:
        Resume Next
End Sub

Private Sub cheToEnvironment_Click(Index As Integer)
        'Habilitando Flag...
        SQualifyingColors
        
        mctopbannerTela.BannerDescription = cheToEnvironment(Index).ToolTipText
        CommandConfiguracao(2).Enabled = True
End Sub

Private Sub CommandConfiguracao_Click(Index As Integer)
          SDisparoButton Index
End Sub

Private Sub CommandConfiguracao_KeyPress(Index As Integer, KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then SDisparoButton Index
End Sub

Private Sub CommandConfiguracao_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
          Dim CountFor As Integer
          For CountFor = 0 To CommandConfiguracao.Count - 1
               CommandConfiguracao(CountFor).BackColor = RGB(192, 223, 239)
          Next
          
          CommandConfiguracao(Index).BackColor = RGB(33, 192, 206)
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF7: If CommandConfiguracao(2).Enabled Then SToSave
               Case vbKeyF8: If CommandConfiguracao(0).Enabled Then SToNew
               Case vbKeyEscape: SToExit
'               Case vbKeyControl
'                       If Not FlagConfig Then
'                          SSTabConfig.Tab = Choose(SSTabConfig.Tab + 1, 1, 2, 3, 4, 5, 6, 7, 8, 0)
'                          If SSTabConfig.Tab = 3 Then Let FlagConfig = True
'                       Else
'                          If SSTabReport.Tab = 3 Then Let FlagConfig = False
'                          SSTabReport.Tab = Choose(SSTabReport.Tab + 1, 1, 2, 3, 0)
'                       End If
        End Select
End Sub

Private Sub Form_Load()
'        'on error GoTo errConfiguracoes
        
        S_Message "IniAcionando Janela de Clientes..."
                    S_CenterFormsSon HBSLoc, Me, 800
                    S_Windows Me, "Configuração Técnica.", "Somente técnico de suporte estão autorizados a efetuar motificações.", False, False
                    Show
                        
        SSTabConfig.Tab = 0
        If Dir(App.Path & "\Inicializador.ini") <> Empty Then
           SConfiguracoes
        Else
           SToSave
        End If
        CommandConfiguracao(2).Enabled = False
        
        SQualifyingColors
        cheToEnvironment(0).SetFocus
        Let FlagBancoDeDados = False
        
        S_EndOFMessage
        Exit Sub
        
errConfiguracoes:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        'defining auto writing
        If GoNow Then
           If MsgBox("Deseja gravar as configurações feitas ?", _
                         vbExclamation + vbYesNo, _
                         "Pedido de Gravação...") = vbYes Then SToSave
        End If
        S_ErroBox "Houve Atualização no arquivo de Inicialização...", _
                      "Passará a vigorar para todo o sistema do ponto em que está parado na tela...", _
                      "Atualização do Sistema..."
        S_LoadINI
         
        If FlagBancoDeDados Then
           S_ErroBox "Houve Atualização no apontamento do BANCO DE DADOS...", _
                         "O Sistema será abortado para iniciar com o novo caminho do Banco de Dados...", _
                         "Atualização do Sistema..."
           End
         End If
         
         S_EndOFMessage
End Sub

Private Sub SSTabConfig_Click(PreviousTab As Integer)
          mctopbannerTela.BannerDescription = vbNullString
          Select Case SSTabConfig.Tab
                    Case 0: cheToEnvironment(0).SetFocus
          End Select
End Sub
