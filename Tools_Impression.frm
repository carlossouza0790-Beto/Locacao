VERSION 5.00
Object = "{8767A745-088E-4CA6-8594-073D6D2DE57A}#9.2#0"; "crviewer9.dll"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form ToolsIimpression 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Visualização do Relatório"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10245
   Icon            =   "Tools_Impression.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   10245
   Begin VB.PictureBox PictureReport 
      BackColor       =   &H00C0FFFF&
      Height          =   3495
      Left            =   1680
      ScaleHeight     =   3435
      ScaleWidth      =   6675
      TabIndex        =   2
      Top             =   1800
      Visible         =   0   'False
      Width           =   6735
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Ferramentas:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   3375
         Left            =   120
         TabIndex        =   3
         Top             =   0
         Width           =   6495
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão de Zoom."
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
            Index           =   11
            Left            =   240
            TabIndex        =   16
            Top             =   3000
            Width           =   5535
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão de parar processo em execução."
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
            Index           =   10
            Left            =   240
            TabIndex        =   15
            Top             =   2760
            Width           =   5535
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão de construção de filtro para o relatório."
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
            Left            =   240
            TabIndex        =   14
            Top             =   2520
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão de pesquisa personaliza."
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
            Left            =   240
            TabIndex        =   13
            Top             =   2280
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Exibir barra de operação de pesquisa."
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
            Left            =   240
            TabIndex        =   12
            Top             =   2040
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão de atualização do relatório."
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
            Left            =   240
            TabIndex        =   11
            Top             =   1800
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Exibir barra de processo."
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
            Left            =   240
            TabIndex        =   10
            Top             =   1560
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão para impressão do relatório."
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
            Left            =   240
            TabIndex        =   9
            Top             =   1320
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Barra de controle de navegação entre páginas."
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
            Left            =   240
            TabIndex        =   8
            Top             =   1080
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Árvore para grupo de informações."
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
            Left            =   240
            TabIndex        =   7
            Top             =   840
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão de exportação de relatório."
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
            Left            =   240
            TabIndex        =   6
            Top             =   600
            Width           =   6135
         End
         Begin VB.CheckBox cheReport 
            BackColor       =   &H00C0FFFF&
            Caption         =   "Botão de fechamento da janela do relatório"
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
            Index           =   0
            Left            =   240
            TabIndex        =   5
            Top             =   360
            Width           =   6135
         End
         Begin VB.CommandButton butSair 
            BackColor       =   &H00C0FFFF&
            Height          =   600
            Left            =   5880
            Picture         =   "Tools_Impression.frx":0C9A
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   2760
            Width           =   600
         End
      End
   End
   Begin CRVIEWER9LibCtl.CRViewer9 CRViewerRelatorios 
      Height          =   5295
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   10215
      lastProp        =   500
      _cx             =   18018
      _cy             =   9340
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   0   'False
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
      LaunchHTTPHyperlinksInNewBrowser=   -1  'True
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   9600
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":0E7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":12D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":1724
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":1B78
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":1E98
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":21B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":2317
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":25FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":27C1
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Impression.frx":2A48
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tooButtom 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10245
      _ExtentX        =   18071
      _ExtentY        =   1482
      ButtonWidth     =   1905
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Maximizar"
            Key             =   "keyMaximizar"
            Object.ToolTipText     =   "Maximiza a tela do relatório..."
            ImageIndex      =   7
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Minimizar"
            Key             =   "keyMinimizar"
            Object.ToolTipText     =   "Deixa a tela do relatório em tamanho normal..."
            ImageIndex      =   8
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Trocar"
            Key             =   "keyPrinter"
            Object.ToolTipText     =   "Troca a impressora atual"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Ferramentas"
            Key             =   "keyTools"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keySair"
            Object.ToolTipText     =   "Sair do Relatório.  [ESC]"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "ToolsIimpression"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToPrinter()
        HBSLoc.diaCaminhos.ShowPrinter
        tooButtom.Buttons(4).ToolTipText = "<< Troca Impressora >> Impressora: " & Printer.DeviceName
End Sub

Private Sub STools()
        cheReport(0).Value = IIf(CRViewerRelatorios.EnableCloseButton, 1, 0)
        cheReport(1).Value = IIf(CRViewerRelatorios.EnableExportButton, 1, 0)
        cheReport(2).Value = IIf(CRViewerRelatorios.EnableGroupTree, 1, 0)
        cheReport(3).Value = IIf(CRViewerRelatorios.EnableNavigationControls, 1, 0)
        cheReport(4).Value = IIf(CRViewerRelatorios.EnablePrintButton, 1, 0)
        cheReport(5).Value = IIf(CRViewerRelatorios.EnableProgressControl, 1, 0)
        cheReport(6).Value = IIf(CRViewerRelatorios.EnableRefreshButton, 1, 0)
        cheReport(7).Value = IIf(CRViewerRelatorios.EnableSearchControl, 1, 0)
        cheReport(8).Value = IIf(CRViewerRelatorios.EnableSearchExpertButton, 1, 0)
        cheReport(9).Value = IIf(CRViewerRelatorios.EnableSelectExpertButton, 1, 0)
        cheReport(10).Value = IIf(CRViewerRelatorios.EnableStopButton, 1, 0)
        cheReport(11).Value = IIf(CRViewerRelatorios.EnableZoomControl, 1, 0)
         
        PictureReport.Left = (CRViewerRelatorios.Width / 2) - (PictureReport.Width / 2)
        PictureReport.Top = CRViewerRelatorios.Height / 2 - (PictureReport.Height / 2)
        PictureReport.Visible = True
End Sub

Private Sub SMaximizar()
        tooButtom.Buttons(1).Enabled = False
        tooButtom.Buttons(2).Enabled = True
        Me.WindowState = vbMaximized

End Sub

Private Sub SMinimizar()
        tooButtom.Buttons(1).Enabled = True
        tooButtom.Buttons(2).Enabled = False
        Me.WindowState = vbNormal
End Sub

Private Sub butBotoes_Click(Index As Integer)
        Unload ToolsIimpression
End Sub

Private Sub butSair_Click()
        PictureReport.Visible = False
End Sub

Private Sub cheReport_Click(Index As Integer)
        Select Case Index
               Case 0: CRViewerRelatorios.EnableCloseButton = IIf(cheReport(Index).Value = 1, True, False)
               Case 1: CRViewerRelatorios.EnableExportButton = IIf(cheReport(Index).Value = 1, True, False)
               Case 2: CRViewerRelatorios.EnableGroupTree = IIf(cheReport(Index).Value = 1, True, False)
               Case 3: CRViewerRelatorios.EnableNavigationControls = IIf(cheReport(Index).Value = 1, True, False)
               Case 4: CRViewerRelatorios.EnablePrintButton = IIf(cheReport(Index).Value = 1, True, False)
               Case 5: CRViewerRelatorios.EnableProgressControl = IIf(cheReport(Index).Value = 1, True, False)
               Case 6: CRViewerRelatorios.EnableRefreshButton = IIf(cheReport(Index).Value = 1, True, False)
               Case 7: CRViewerRelatorios.EnableSearchControl = IIf(cheReport(Index).Value = 1, True, False)
               Case 8: CRViewerRelatorios.EnableSearchExpertButton = IIf(cheReport(Index).Value = 1, True, False)
               Case 9: CRViewerRelatorios.EnableSelectExpertButton = IIf(cheReport(Index).Value = 1, True, False)
               Case 10: CRViewerRelatorios.EnableStopButton = IIf(cheReport(Index).Value = 1, True, False)
               Case 11: CRViewerRelatorios.EnableZoomControl = IIf(cheReport(Index).Value = 1, True, False)
        End Select
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        Screen.MousePointer = vbHourglass
        S_CentralizaWin HBSLoc, ToolsIimpression, 800
        Show
        
        If IniReportEffectDisplayWindowsMax Then
           Me.WindowState = vbMaximized
           tooButtom.Buttons(1).Enabled = False
           tooButtom.Buttons(2).Enabled = True
        Else
           tooButtom.Buttons(2).Enabled = False
        End If
        
        Let pControlsImpression = True
        tooButtom.Buttons(4).ToolTipText = "<< Troca Impressora >> Impressora: " & Printer.DeviceName
        
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        'Let pControlsImpression = False
End Sub

Private Sub Form_Resize()
        CRViewerRelatorios.Top = 810
        CRViewerRelatorios.Left = 0
        CRViewerRelatorios.Height = Me.ScaleHeight - 800
        CRViewerRelatorios.Width = Me.ScaleWidth
End Sub

Private Sub tooButtom_ButtonClick(ByVal Button As MSComctlLib.Button)
        Dim lStateButton As Boolean
        
        lStateButton = IIf(Button.Value = tbrPressed, True, False)
        Select Case Button.Key
               Case "keyMaximizar": SMaximizar
               Case "keyMinimizar": SMinimizar
               Case "keyPrinter": SToPrinter
               Case "keyTools": STools
               Case "keySair": Unload ToolsIimpression
        End Select
End Sub

