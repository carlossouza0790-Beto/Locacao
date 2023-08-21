VERSION 5.00
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form ToolsAjuda 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ajuda Rápida - Guia Completo"
   ClientHeight    =   6420
   ClientLeft      =   45
   ClientTop       =   615
   ClientWidth     =   10590
   Icon            =   "Tools_Ajuda.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10590
   Begin RichTextLib.RichTextBox RichTextBoxAjuda 
      Height          =   5655
      Left            =   4680
      TabIndex        =   1
      Top             =   0
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   9975
      _Version        =   393217
      BorderStyle     =   0
      ScrollBars      =   2
      TextRTF         =   $"Tools_Ajuda.frx":058A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000C&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   15
      Left            =   0
      ScaleHeight     =   15
      ScaleWidth      =   10935
      TabIndex        =   4
      Top             =   0
      Width           =   10935
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   15
      Left            =   0
      ScaleHeight     =   15
      ScaleWidth      =   10815
      TabIndex        =   3
      Top             =   15
      Width           =   10815
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   2880
      Top             =   3120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Ajuda.frx":0605
            Key             =   "book"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Ajuda.frx":0B9F
            Key             =   "page"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView TreeViewAjuda 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   11245
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   176
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      ImageList       =   "ImageList1"
      Appearance      =   1
      MousePointer    =   99
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MouseIcon       =   "Tools_Ajuda.frx":1139
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   0
      Left            =   9600
      TabIndex        =   2
      ToolTipText     =   "Sair do cadastro de Equipamento."
      Top             =   5760
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   1085
      Caption         =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Tools_Ajuda.frx":129B
      BackColor       =   14215660
   End
   Begin VB.Menu mnuF 
      Caption         =   "&Arquivo"
      Begin VB.Menu mniAOT 
         Caption         =   "&Formulário sempre no Topo"
         Checked         =   -1  'True
      End
      Begin VB.Menu blnk2 
         Caption         =   "-"
      End
   End
   Begin VB.Menu mnuEx 
      Caption         =   "&Sair       "
   End
End
Attribute VB_Name = "ToolsAjuda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim VersaoWin As String

'define a API usada para ativar o formulário sempre no topo
Private Declare Function SetWindowPos Lib "user32" _
            (ByVal hwnd As Long, _
            ByVal hWndInsertAfter As Long, _
            ByVal X As Long, _
            ByVal Y As Long, _
            ByVal cX As Long, _
            ByVal cY As Long, _
            ByVal wFlags As Long) As Long
            
'define a função para executar programas a partir do VB
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Private Sub SToExit()
        Unload Me
End Sub

Public Function ativaURL(url As String, fonteHWND As String)
        On Error Resume Next
        
        Dim vaiParaURL
        vaiParaURL = ShellExecute(fonteHWND, vbNullString, url, "", vbNullString, 1)
End Function

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        S_Message "Acionando Janela de Ajuda..."
                  Let VersaoWin = "V1.0.0.0 - Ajuda Rápida - Guia Completo"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  HBSLoc.Menu_Empresas.Enabled = False
                  Me.BackColor = RGB(192, 223, 239)
                  mcroundbuttonMenu(0).BackColor = RGB(192, 223, 239)
                  
        Dim No As Node
        Set No = TreeViewAjuda.Nodes.Add(, , "Help", "Tópicos", 1, 1)
        
        'define a tag raiz
        No.Tag = "Help"
        No.Expanded = False
        
        '----- define o nó filhol de 1-5
        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "Teclas", "Teclas de Atalho", 2, 2)
        No.Tag = "actvS"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "adVTG", "para Advantage", 2, 2)
'        No.Tag = "adVTG"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "as/400", "para AS/400 (IBM)", 2, 2)
'        No.Tag = "as/400"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "vSam", "para AS/400 e VSAM (Microsoft)", 2, 2)
'        No.Tag = "vSam"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "comServer", "para Commerce Server", 2, 2)
'        No.Tag = "comServer"
'        '----- define o nó filho de 6-10
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "db2MS", "para DB2 (Microsoft)", 2, 2)
'        No.Tag = "db2MS"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "dtsPackgs", "para DTS Packages", 2, 2)
'        No.Tag = "dtsPackgs"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "xChange", "para Exchange", 2, 2)
'        No.Tag = "xChange"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "xCell", "para Excel", 2, 2)
'        No.Tag = "xCell"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "inServer", "para Index Server", 2, 2)
'        No.Tag = "inServer"
'        '----- define o nó filho de 11-15
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "netPub", "para Internet Publishing", 2, 2)
'        No.Tag = "netPub"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "msJet", "para Microsoft Jet", 2, 2)
'        No.Tag = "msJet"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "paraMSProj", "para Microsoft Project", 2, 2)
'        No.Tag = "paraMSProj"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "SQL", "para mySQL", 2, 2)
'        No.Tag = "SQL"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "odbcDBS", "para ODBC Databases", 2, 2)
'        No.Tag = "odbcDBS"
'        '----- define nós filho de 16-20
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "olapSRVS", "para OLAP Services", 2, 2)
'        No.Tag = "olapSRVS"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "oracleMS", "para Oracle (from Microsoft)", 2, 2)
'        No.Tag = "oracleMS"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "oracleORCL", "para Oracle (from Oracle)", 2, 2)
'        No.Tag = "oracleORCL"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "prSV", "para Pervasive", 2, 2)
'        No.Tag = "prSV"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "smpleProvider", "para Simple Provider", 2, 2)
'        No.Tag = "smpleProvider"
'        '----- define nós filho de 21-25
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "sqlBASE", "para SQLBase", 2, 2)
'        No.Tag = "sqlBASE"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "sqlSRV1", "para SQL Server", 2, 2)
'        No.Tag = "sqlSRV1"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "sqlSRV2", "para SQL Server via SQLXMLOLEDB", 2, 2)
'        No.Tag = "sqlSRV2"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "asa", "para Sybase Adaptive Server Anywhere (ASA)", 2, 2)
'        No.Tag = "asa"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "ase", "para Sybase Adaptive Server Enterprise (ASE) ", 2, 2)
'        No.Tag = "ase"
'        '----- define os nós filhos de 25-30
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "txt", "para Text Files", 2, 2)
'        No.Tag = "txt"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "unvData", "para UniData e UniVerse", 2, 2)
'        No.Tag = "unvData"
'        Set No = TreeViewAjuda.Nodes.Add("Help", tvwChild, "vFX", "para Visual FoxPro", 2, 2)
'        No.Tag = "vFX"
        RichTextBoxAjuda.LoadFile IniPathSystemOfHelp & "Principal.file"
End Sub

Private Sub mnuAbt_Click()
        'Form2.Show vbModal
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
        End Select
End Sub

Private Sub mniAOT_Click()
        Me.mniAOT.Checked = Not Me.mniAOT.Checked = True
        
        If Me.mniAOT.Checked = True Then
            Call ativaJanelaTopo(Me.hwnd, True)
        Else
            Call ativaJanelaTopo(Me.hwnd, False)
        End If
End Sub

Private Sub mnuEx_Click()
        Unload Me
End Sub

Private Sub TreeViewAjuda_Click()
        If TreeViewAjuda.Nodes.Item("Help").Expanded = False Then RichTextBoxAjuda.LoadFile IniPathSystemOfHelp & "Principal.file"
End Sub

Private Sub TreeViewAjuda_NodeClick(ByVal Node As MSComctlLib.Node)
        Select Case Node.Key
               Case "Help": RichTextBoxAjuda.LoadFile IniPathSystemOfHelp & "Principal.file"
               Case "Teclas": RichTextBoxAjuda.LoadFile IniPathSystemOfHelp & "Teclas.file"
            Case "adVTG"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\2.file"
            Case "as/400"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\3.file"
            Case "vSam"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\4.file"
            Case "comServer"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\5.file"
            Case "db2MS"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\6.file"
            Case "dtsPackgs"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\7.file"
            Case "xChange"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\8.file"
            Case "xCell"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\9.file"
            Case "inServer"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\10.file"
            '----- para nós filho de 11-20
            Case "netPub"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\11.file"
            Case "msJet"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\12.file"
            Case "forMSProj"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\13.file"
            Case "SQL"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\14.file"
            Case "odbcDBS"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\15.file"
            Case "olapSRVS"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\16.file"
            Case "oracleMS"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\17.file"
            Case "oracleORCL"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\18.file"
            Case "prSV"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\19.file"
            Case "smpleProvider"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\20.file"
            '----- para nós filho de 21-28
            Case "sqlBASE"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\21.file"
            Case "sqlSRV1"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\22.file"
            Case "sqlSRV2"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\23.file"
            Case "asa"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\24.file"
            Case "ase"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\25.file"
            Case "txt"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\26.file"
            Case "unvData"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\27.file"
            Case "vFX"
                RichTextBoxAjuda.LoadFile App.Path & "\Suporte\28.file"
        End Select
End Sub

Private Function ativaJanelaTopo(hwnd As Long, blnTopOrNormal As Boolean) As Long
'    Dim SWP_NOMOVE
'    Dim SWP_NOSIZE
'    Dim FLAGS
'    Dim HWND_TOPMOST
'    Dim HWND_NOTOPMOST
'
'    SWP_NOMOVE = 2
'    SWP_NOSIZE = 1
'    FLAGS = SWP_NOMOVE Or SWP_NOSIZE
'    HWND_TOPMOST = -1
'    HWND_NOTOPMOST = -2
'
'    If blnTopOrNormal = True Then 'torna a janela o topo
'        SetTopWindow = SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, FLAGS)
'    Else    'torna a janela normal
'        SetTopWindow = SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, FLAGS)
'        SetTopWindow = False
'    End If
End Function
