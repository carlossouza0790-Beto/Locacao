VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsConfigurationsPaths 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Path"
   ClientHeight    =   6990
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12615
   Icon            =   "Tools_ConfigurationsPaths.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6990
   ScaleWidth      =   12615
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   8
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":0C9A
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   6240
      Width           =   375
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   8
      Left            =   3000
      TabIndex        =   39
      ToolTipText     =   "Informe onde esta a imagem que destaque a escolha na grade de requisição (mão de obra)."
      Top             =   6240
      Width           =   8745
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   8
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":0D49
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   6240
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   7
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":0E33
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   5640
      Width           =   375
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   7
      Left            =   3000
      TabIndex        =   35
      ToolTipText     =   "Informe onde está o logotipo principal do sistema."
      Top             =   5640
      Width           =   8745
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   7
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":0F1D
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   5640
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   6
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":0FCC
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   5040
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   5
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":10B6
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   4440
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   4
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":11A0
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   3840
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   3
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":128A
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   3240
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   2
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":1374
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   2640
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   1
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":145E
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   2040
      Width           =   375
   End
   Begin VB.CommandButton ButtonFolder 
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Height          =   300
      Index           =   0
      Left            =   12135
      MaskColor       =   &H0000FFFF&
      Picture         =   "Tools_ConfigurationsPaths.frx":1548
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   1440
      Width           =   375
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   1
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":1632
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   2040
      Width           =   375
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   0
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":16E1
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   1440
      Width           =   375
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   1
      Left            =   3000
      TabIndex        =   17
      ToolTipText     =   "Informe onde esta localizado as estruturas de relatórios"
      Top             =   2040
      Width           =   8745
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   0
      Left            =   3000
      TabIndex        =   16
      ToolTipText     =   "Informe o caminho onde se encontra o banco de dados."
      Top             =   1440
      Width           =   8745
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   2
      Left            =   3000
      TabIndex        =   15
      ToolTipText     =   "Informe onde esta localizado os arquivo de ajuda."
      Top             =   2640
      Width           =   8745
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   2
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":1790
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   2640
      Width           =   375
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   3
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":183F
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3240
      Width           =   375
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   4
      Left            =   3000
      TabIndex        =   12
      ToolTipText     =   "Informe onde estão as imagens..."
      Top             =   3840
      Width           =   8745
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   4
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":18EE
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3840
      Width           =   375
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   5
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":199D
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4440
      Width           =   375
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   5
      Left            =   3000
      TabIndex        =   9
      ToolTipText     =   "Informe onde esta localizado as estrutura de texto para importação/exportação."
      Top             =   4440
      Width           =   8745
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   3
      Left            =   3000
      TabIndex        =   8
      ToolTipText     =   "Informe onde será gravado os arquivo de backup."
      Top             =   3240
      Width           =   8745
   End
   Begin VB.TextBox txtPath 
      Appearance      =   0  'Flat
      Height          =   315
      Index           =   6
      Left            =   3000
      TabIndex        =   7
      ToolTipText     =   "Informe onde está o logotipo principal do sistema."
      Top             =   5040
      Width           =   8745
   End
   Begin VB.CommandButton ButtonCommPath 
      Appearance      =   0  'Flat
      BackColor       =   &H0000C0C0&
      Height          =   300
      Index           =   6
      Left            =   11760
      MaskColor       =   &H0000C0C0&
      Picture         =   "Tools_ConfigurationsPaths.frx":1A4C
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5040
      Width           =   375
   End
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
      Height          =   4335
      Index           =   1
      Left            =   0
      TabIndex        =   2
      Top             =   960
      Width           =   2775
      Begin VB.DirListBox DirConfig 
         BackColor       =   &H00C0C0C0&
         Height          =   1665
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   2535
      End
      Begin VB.DriveListBox DriveConfig 
         BackColor       =   &H00C0C0C0&
         Height          =   315
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   2535
      End
      Begin VB.FileListBox FileConfig 
         BackColor       =   &H00C0C0C0&
         Height          =   1650
         Left            =   120
         TabIndex        =   3
         Top             =   2520
         Width           =   2535
      End
   End
   Begin mccommandv102.mcroundbutton mcroundbutton 
      Height          =   855
      Left            =   720
      TabIndex        =   0
      Top             =   5760
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   1508
      Caption         =   "      &Sair >>"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Tools_ConfigurationsPaths.frx":1AFB
      BackColor       =   14215660
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   1170
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12615
      _ExtentX        =   22251
      _ExtentY        =   2064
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
      Picture         =   "Tools_ConfigurationsPaths.frx":1CED
   End
   Begin MSComDlg.CommonDialog CommonDialogConfig 
      Left            =   120
      Top             =   5520
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Banco de Dados:"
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
      Index           =   9
      Left            =   3000
      TabIndex        =   42
      Top             =   1200
      Width           =   1680
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Imagem check da requisição:"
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
      Left            =   3000
      TabIndex        =   41
      Top             =   6000
      Width           =   2895
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Logotipo do Banner:"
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
      Index           =   7
      Left            =   3000
      TabIndex        =   37
      Top             =   5400
      Width           =   1995
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Relatórios:"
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
      Index           =   1
      Left            =   3000
      TabIndex        =   33
      Top             =   1800
      Width           =   1050
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Base de dados:"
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
      Left            =   3000
      TabIndex        =   32
      Top             =   960
      Width           =   1440
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sistema de Ajuda:"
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
      Index           =   2
      Left            =   3000
      TabIndex        =   31
      Top             =   2400
      Width           =   1815
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Área de Imagem:"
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
      Left            =   3000
      TabIndex        =   30
      Top             =   3600
      Width           =   1695
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Area de NFe:"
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
      Index           =   5
      Left            =   3000
      TabIndex        =   29
      Top             =   4200
      Width           =   1305
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Área de Backup:"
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
      Left            =   3000
      TabIndex        =   28
      Top             =   3000
      Width           =   1635
   End
   Begin VB.Label labCaminho 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Logotipo Principal:"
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
      Index           =   6
      Left            =   3000
      TabIndex        =   27
      Top             =   4800
      Width           =   1815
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
Attribute VB_Name = "ToolsConfigurationsPaths"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim GoNow As Boolean
Dim CountAll As Integer
Dim Controles As Control
Dim FlagBancoDeDados As Boolean
Dim PosAnterior As Integer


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

Private Sub SToNew()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        S_EndOFMessage
        Exit Sub
          
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        'Email
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "DataBase", IIf(Trim(txtPath(0).Text) = vbNullString, App.Path, txtPath(0).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "StructureReport", IIf(Trim(txtPath(1).Text) = vbNullString, App.Path, txtPath(1).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "SystemOfHelp", IIf(Trim(txtPath(2).Text) = vbNullString, App.Path, txtPath(2).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "CopyArea", IIf(Trim(txtPath(3).Text) = vbNullString, App.Path, txtPath(3).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "ImageArea", IIf(Trim(txtPath(4).Text) = vbNullString, App.Path, txtPath(4).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "NFe", IIf(Trim(txtPath(5).Text) = vbNullString, App.Path, txtPath(5).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "MainLogo", IIf(Trim(txtPath(6).Text) = vbNullString, App.Path, txtPath(6).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "BannerLogo", IIf(Trim(txtPath(7).Text) = vbNullString, App.Path, txtPath(7).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "CheckRequisition", IIf(Trim(txtPath(8).Text) = vbNullString, App.Path, txtPath(8).Text)
        
        Screen.MousePointer = vbHourglass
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
        On Error GoTo errSConfiguracoes
        
        'Path
        txtPath(0).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "DataBase")
        txtPath(1).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "StructureReport")
        txtPath(2).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "SystemOfHelp")
        txtPath(3).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "CopyArea")
        txtPath(4).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "ImageArea")
        txtPath(5).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "NFe")
        txtPath(6).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "MainLogo")
        txtPath(7).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "BannerLogo")
        txtPath(8).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "CheckRequisition")
        
        Let GoNow = False
        Exit Sub
        
errSConfiguracoes:
        Resume Next
End Sub

Private Sub ButtonCommPath_Click(Index As Integer)
        Dim TituloEscolhido As String
        
        Select Case Index
               Case 0: Let TituloEscolhido = "Indique onde esta Instalado o Banco de dados..."
               Case 1: Let TituloEscolhido = "Indique onde esta Instalado as estruturas de relatórios (*.rpt)..."
               Case 2: Let TituloEscolhido = "Indique onde esta Instalado os arquivos de ajuda..."
               Case 3: Let TituloEscolhido = "Indique onde será guardado os backup do sistema..."
               Case 4: Let TituloEscolhido = "Indique onde esta Instalado as imagens e logotipos..."
               Case 5: Let TituloEscolhido = "Indique onde será salvo os textos de NFe..."
               Case 6: Let TituloEscolhido = "Indique qual a imagem que será o logotipo principal..."
               Case 7: Let TituloEscolhido = "Indique qual a imagem que será o logotipo do banner de todas as telas..."
               Case 8: Let TituloEscolhido = "Indique qual a imagem que será o check na requisição..."
        End Select
        
        With CommonDialogConfig
               .DialogTitle = TituloEscolhido
               .InitDir = App.Path
        
               Select Case Index
                        Case 0: .FileName = "*.mdb"
                        Case 1: .FileName = "*.rpt"
                        Case 2: .FileName = "*.hlp"
                        Case 3, 4, 6: .FileName = "*.*"
                        Case 5: .FileName = "*.JPG; *.BMP; *.GIF; *.JPEG"
                        Case 5: .FileName = "*.txt"
                        Case 7: .FileName = "*.JPG; *.BMP; *.GIF; *.JPEG"
                        Case 8: .FileName = "*.JPG; *.BMP; *.GIF; *.JPEG; *.ICO"
                End Select
                .Action = 2
            
                If Not .CancelError Then
                   Select Case Index
                            Case 0: txtPath(0).Text = .FileName
                            Case 1: txtPath(1).Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            Case 2: txtPath(2).Text = .FileName
                            Case 3: txtPath(3).Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            'Case 4: txtPath(4).Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            Case 4: txtPath(4).Text = .FileName
                            Case 5: txtPath(5).Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            Case 6: txtPath(6).Text = .FileName
                            Case 7: txtPath(7).Text = .FileName
                            Case 8: txtPath(8).Text = .FileName
                    End Select
               End If
      End With
End Sub

Private Sub ButtonFolder_Click(Index As Integer)
         Select Case Index
                  Case 0, 1
                          txtPath(Index).Text = FileConfig.Path & "\" & FileConfig.FileName
                  Case Else
                         txtPath(Index).Text = FileConfig.Path
         End Select
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF7:  SToSave
               Case vbKeyF8:  SToNew
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errConfiguracoes
        
        Let VersaoWin = "V1.0.0 - Configurações de Localizações"
        S_Message "Acionando Configurações..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Localizações dos caminhos.", "Banco de Dados, Relatórios, Imagens etc.", False, False
                  Show
          
          If Dir(App.Path & "\Inicializador.ini") <> Empty Then
             SConfiguracoes
          Else
             SToSave
          End If
          Let FlagBancoDeDados = False

          S_EndOFMessage
          Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
        
errConfiguracoes:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        'defining auto writing
        If GoNow Then
           If MsgBox("Deseja gravar as configurações feitas ?", _
                         vbExclamation + vbYesNo, _
                         "Pedido de Gravação...") = vbYes Then SToSave
        End If
        S_ErroBox "Houve Atualização no arquivo de Inicialização...", _
                      "Passará a vigorar para todo o sistema do ponto em que esta parado na tela...", _
                      "Atualização do Sistema..."
        S_LoadINI
End Sub

Private Sub mcroundbutton_Click()
        SToSave
        
        If FlagBancoDeDados Then
           S_ErroBox "Foi alterado o caminho do banco de dados.", _
                     "O Sistema vai ser encerrado para atualizar as novas conexões.  Basta reiniciar o sistema para voltar aos trabalhos.", _
                     "Atualização das Conexões do Banco de Dados."
           End
        Else
           SToExit
        End If
End Sub

Private Sub txtPath_Change(Index As Integer)
        Select Case Index
               Case 0: FlagBancoDeDados = True
        End Select
End Sub

Private Sub txtPath_GotFocus(Index As Integer)
        mctopbannerTela.BannerDescription = txtPath(Index).ToolTipText
        With txtPath(Index)
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPath_KeyPress(Index As Integer, KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Index + 1 > txtPath.Count Then
              mcroundbutton.SetFocus
           Else
              txtPath(Index + 1).SetFocus
           End If
        End If
End Sub

Private Sub txtPath_LostFocus(Index As Integer)
        txtPath(Index).BackColor = IniColorLostFocus
End Sub

