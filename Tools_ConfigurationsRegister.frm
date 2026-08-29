VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsConfigurationsRegister 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuração de Registro"
   ClientHeight    =   5700
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10065
   Icon            =   "Tools_ConfigurationsRegister.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5700
   ScaleWidth      =   10065
   Begin VB.Frame FrameConfiguracoes 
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
      Height          =   3900
      Index           =   2
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   9855
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Suporte"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   1455
         Index           =   0
         Left            =   4920
         TabIndex        =   16
         Top             =   2040
         Width           =   4455
         Begin VB.CheckBox cheSuport 
            Caption         =   "Aceitar operações com o Teclado"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   2
            Left            =   120
            TabIndex        =   20
            ToolTipText     =   "Permite ativar as teclas de atalho."
            Top             =   840
            Width           =   4230
         End
         Begin VB.CheckBox cheSuport 
            Caption         =   "Manter o histório das mensagens"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   1
            Left            =   120
            TabIndex        =   18
            ToolTipText     =   "Toda mensagem envia ao usuário é gravada no banco de dados para futuras consultas..."
            Top             =   600
            Width           =   4230
         End
         Begin VB.CheckBox cheSuport 
            Caption         =   "Notificar o suporte de erros e falhas;"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   0
            Left            =   120
            TabIndex        =   17
            ToolTipText     =   "Ativa o envio de e-mail automático ao suporte notificando erro e falhas do sistema..."
            Top             =   360
            Width           =   4230
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Padronização"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   1455
         Index           =   5
         Left            =   480
         TabIndex        =   11
         Top             =   2040
         Width           =   4455
         Begin VB.CheckBox chePadron 
            Caption         =   "Passar para  MAIUSCULAS;"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   0
            Left            =   120
            TabIndex        =   14
            ToolTipText     =   "Permite que o sistema transforme todas os caracterem em letra maiuscula..."
            Top             =   360
            Width           =   4170
         End
         Begin VB.CheckBox chePadron 
            Caption         =   "Retirar caracteres acentuados;"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   1
            Left            =   120
            TabIndex        =   13
            ToolTipText     =   "Permite que o sistema retire todos os caracteres acentuados..."
            Top             =   600
            Width           =   4170
         End
         Begin VB.CheckBox chePadron 
            Caption         =   "Ativar auto-pesquisa de CEP;"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   2
            Left            =   120
            TabIndex        =   12
            ToolTipText     =   "Busca o CEP informado na tabela de CEP..."
            Top             =   840
            Width           =   4170
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Gravação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   1455
         Index           =   3
         Left            =   4920
         TabIndex        =   7
         Top             =   240
         Width           =   4455
         Begin VB.CheckBox cheSave 
            Caption         =   "Avisar que houve mudança;"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   0
            Left            =   120
            TabIndex        =   10
            ToolTipText     =   "Ativa a gravação após qualquer mudança feita na qual o usuário resolveu sair..."
            Top             =   360
            Width           =   4230
         End
         Begin VB.CheckBox cheSave 
            Caption         =   "Gravar Ocorrencia de Erro em Log;"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   2
            Left            =   120
            TabIndex        =   9
            ToolTipText     =   "Grava as ocorrencia de erros em arquivos padrão TXT para uma avaliação melhor da seu suporte..."
            Top             =   840
            Width           =   4230
         End
         Begin VB.CheckBox cheSave 
            Caption         =   "Gravar após o último Campo;"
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   1
            Left            =   120
            TabIndex        =   8
            ToolTipText     =   "Permite ao chegar no último campo pedi para efetuar a gravação..."
            Top             =   600
            Width           =   4230
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Posicionamento de Registro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   1455
         Index           =   4
         Left            =   480
         TabIndex        =   2
         Top             =   240
         Width           =   4455
         Begin VB.TextBox txtPosicaoEscolhida 
            Height          =   285
            Left            =   360
            TabIndex        =   15
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.OptionButton optPositioning 
            Caption         =   "Primeiro Registro"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   0
            Left            =   1800
            TabIndex        =   6
            ToolTipText     =   "O Primeiro registro sempre será chamada em qualquer operação."
            Top             =   360
            Width           =   2415
         End
         Begin VB.OptionButton optPositioning 
            Caption         =   "Último Registro"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   1
            Left            =   1800
            TabIndex        =   5
            ToolTipText     =   "O último registro sempre será chamada em qualquer operação"
            Top             =   600
            Width           =   2415
         End
         Begin VB.OptionButton optPositioning 
            Caption         =   "Novo Registro"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   2
            Left            =   1800
            TabIndex        =   4
            ToolTipText     =   "A janela será limpa aguardando um novo registro."
            Top             =   840
            Value           =   -1  'True
            Width           =   2415
         End
         Begin VB.OptionButton optPositioning 
            Caption         =   "Registro Atual"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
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
            Left            =   1800
            TabIndex        =   3
            ToolTipText     =   "Após qualquer operação o registro atual fica na tela."
            Top             =   1080
            Width           =   2415
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   10065
      _ExtentX        =   17754
      _ExtentY        =   1614
      BackColor       =   14737632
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
      ForeColorDescription=   4210752
      Picture         =   "Tools_ConfigurationsRegister.frx":0C9A
   End
   Begin mccommandv102.mcroundbutton mcroundbutton 
      Height          =   735
      Index           =   0
      Left            =   8160
      TabIndex        =   19
      ToolTipText     =   "Sair da janela de configuração de registro."
      Top             =   4920
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1296
      Caption         =   "Grava e &Sair >>"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbutton 
      Height          =   735
      Index           =   1
      Left            =   6000
      TabIndex        =   21
      ToolTipText     =   "Restaura a configuração  padrão"
      Top             =   4920
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   1296
      Caption         =   "Restaurar o Padrão"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   2
      X1              =   0
      X2              =   9960
      Y1              =   4800
      Y2              =   4800
   End
End
Attribute VB_Name = "ToolsConfigurationsRegister"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim GoNow As Boolean
Dim CountAll As Integer
Dim Controles As Control
Dim VersaoWin As String

Private Sub SCreateIni()
        On Error Resume Next
        
        'Environment - Posicionamento
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "Positioning", 2
        
        'Environment - Gravação
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "RecordAny", 0
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "FieldLast", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "FileLog", 0
        
        'Environment - Padronização
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "LettersUpper", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "RemoveAccentedCharacters", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "ResearchCep", 0
        
        'Environment - Suporte
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "EmailErr", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "Historic", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "ShortcutKey", 1
            
End Sub

Private Sub SToExit()
        Unload Me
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
           
           With HBSLoc.diaCaminhos
                  .ShowPrinter
                  InitialPage = .FromPage
                  EndPage = .ToPage
                  NumberCopy = .Copies
           End With
           For CountAll = 1 To NumberCopy
               Printer.Print "ARQUIVO DE CONFIGURAÇÃO"
               Printer.Print "Data: " & Format(Date, cMaskDateFour) & " - " & time
               Printer.Print String(20, "-")
               
               Open (App.Path & "\Inicializador.ini") For Input As #1
               Do While Not EOF(1)
                           Line Input #1, LineString
                           Printer.Print LineString
              Loop
              Printer.Print String(20, "-")
              Printer.Print "Metalurgica Reisam"
              Printer.EndDoc
              Close #1
           Next
           
           MsgBox "Impressão terminada...", vbOKOnly, "Impressão."
        End If
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        'Environment - Posicionamento
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "Positioning", txtPosicaoEscolhida
        
        'Environment - Gravação
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "RecordAny", cheSave(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "FieldLast", cheSave(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "FileLog", cheSave(2).Value
        
        'Environment - Padronização
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "LettersUpper", chePadron(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "RemoveAccentedCharacters", chePadron(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "ResearchCep", chePadron(2).Value
        
        'Environment - Suporte
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "EmailErr", cheSuport(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "Historic", cheSuport(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "ShortcutKey", cheSuport(2).Value
        
        S_EndOFMessage
        SToExit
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

Private Sub SToLoad()
        On Error GoTo errSConfiguracoes
        
        'Environment - Posicionamento
        Dim xTemp As Integer
        Let xTemp = F_ReadINI(App.Path & "\Inicializador.ini", "Register", "Positioning")
        optPositioning(xTemp).Value = 1
        
        'Environment - Gravação
        cheSave(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "RecordAny"), 1, 0)
        cheSave(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "FieldLast"), 1, 0)
        cheSave(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "FileLog"), 1, 0)

        'Environment - Padronização
        chePadron(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "LettersUpper"), 1, 0)
        chePadron(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "RemoveAccentedCharacters"), 1, 0)
        chePadron(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "ResearchCep"), 1, 0)

        'Environment - Suporte
        cheSuport(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "EmailErr"), 1, 0)
        cheSuport(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "Historic"), 1, 0)
        cheSuport(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "ShortcutKey"), 1, 0)
        Let GoNow = False
        Exit Sub
        
errSConfiguracoes:
        Resume Next
End Sub

Private Sub chePadron_Click(Index As Integer)
        chePadron(Index).FontBold = chePadron(Index).Value
End Sub

Private Sub cheSave_Click(Index As Integer)
        cheSave(Index).FontBold = cheSave(Index).Value
End Sub

Private Sub cheSuport_Click(Index As Integer)
        cheSuport(Index).FontBold = cheSuport(Index).Value
End Sub

Private Sub CommandRegister_Click()
        SToSave
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF7: SToSave
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errConfiguracoes
        
        Let VersaoWin = "V1.0.0.1 - Configurações de Registro"
        S_Message "Acionando Configurações de Registro..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Configuração de Registro.", "Configura de acentos, posicionamento, inicio de gravação.", False, False
                  Show
          
          If Dir(App.Path & "\Inicializador.ini") <> Empty Then
             SToLoad
          Else
             SToSave
          End If
        
          SQualifyingColors

          S_EndOFMessage
          Exit Sub
        
errConfiguracoes:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        S_LoadINI
End Sub

Private Sub tooConfiguracao_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyPrinter": SToReport
               Case "keySave": SToSave
               Case "keyToLeave": SToExit
        End Select
End Sub

Private Sub mcroundbutton_Click(Index As Integer)
        Select Case Index
               Case 0: SToSave
               Case 1: SCreateIni
        End Select
End Sub

Private Sub optPositioning_Click(Index As Integer)
        Dim CountForPositioning As Integer
        
        For CountForPositioning = 0 To optPositioning.Count - 1
            optPositioning(CountForPositioning).FontBold = False
        Next
        optPositioning(Index).FontBold = True
        Let txtPosicaoEscolhida.Text = Index
End Sub
