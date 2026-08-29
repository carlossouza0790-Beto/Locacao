VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form EventoNotasFicais 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerar Notas Fiscais"
   ClientHeight    =   7215
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9480
   Icon            =   "Evento_NotasFicais.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7215
   ScaleWidth      =   9480
   Begin VB.Frame FrameNotasFiscais 
      Height          =   6015
      Index           =   0
      Left            =   0
      TabIndex        =   11
      Top             =   840
      Width           =   9375
      Begin VB.Frame FrameNotasFiscais 
         Caption         =   "Frete"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   4
         Left            =   2520
         TabIndex        =   33
         Top             =   3480
         Width           =   2895
         Begin VB.OptionButton OptionNotasFiscais 
            Caption         =   "Frete por &Destinatário"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   1
            Left            =   120
            TabIndex        =   35
            Top             =   480
            Value           =   -1  'True
            Width           =   2655
         End
         Begin VB.OptionButton OptionNotasFiscais 
            Caption         =   "Frete por &Emitente"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   0
            Left            =   120
            TabIndex        =   34
            Top             =   240
            Width           =   2655
         End
      End
      Begin VB.Frame FrameNotasFiscais 
         Caption         =   "Forma de Pagamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Index           =   2
         Left            =   120
         TabIndex        =   27
         Top             =   840
         Width           =   5295
         Begin VB.TextBox txtCondicoesPagamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Left            =   3000
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   29
            Top             =   160
            Width           =   2175
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridCondicoesDePagamento 
            Height          =   1335
            Left            =   120
            TabIndex        =   28
            Top             =   480
            Width           =   5055
            _ExtentX        =   8916
            _ExtentY        =   2355
            _Version        =   393216
            FixedCols       =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
      End
      Begin VB.TextBox txtNomeCliente 
         BackColor       =   &H00E0E0E0&
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   1
         Top             =   480
         Width           =   3735
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Index           =   0
         Left            =   1440
         Picture         =   "Evento_NotasFicais.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   480
         Width           =   375
      End
      Begin VB.TextBox txtOrcamento 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   120
         MaxLength       =   10
         TabIndex        =   0
         Top             =   480
         Width           =   1335
      End
      Begin VB.CheckBox cheGerarDuplicatas 
         Caption         =   "&Não Gerar Duplicatas ?"
         Height          =   195
         Left            =   3360
         TabIndex        =   24
         Top             =   3240
         Width           =   2055
      End
      Begin VB.TextBox txtValorNota 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3360
         MaxLength       =   12
         TabIndex        =   22
         Text            =   "0,00"
         Top             =   2880
         Width           =   2055
      End
      Begin VB.Frame FrameNotasFiscais 
         Caption         =   "Dados Adicionais"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1575
         Index           =   3
         Left            =   120
         TabIndex        =   20
         Top             =   4320
         Width           =   9135
         Begin VB.TextBox txtDadosAdicionais 
            Height          =   1215
            Left            =   120
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   9
            Top             =   240
            Width           =   8895
         End
      End
      Begin VB.Frame FrameNotasFiscais 
         Caption         =   "Dados da Transportadora:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2655
         Index           =   1
         Left            =   5520
         TabIndex        =   14
         Top             =   1560
         Width           =   3735
         Begin VB.TextBox txtPesoLiquido 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   12
            TabIndex        =   8
            Text            =   "0,00"
            Top             =   2160
            Width           =   2175
         End
         Begin VB.TextBox txtPesoBruto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   12
            TabIndex        =   7
            Text            =   "0,00"
            Top             =   1800
            Width           =   2175
         End
         Begin VB.TextBox txtNumero 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   5
            TabIndex        =   6
            Text            =   "0"
            Top             =   1440
            Width           =   2175
         End
         Begin VB.TextBox txtMarca 
            Height          =   315
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   5
            Top             =   1080
            Width           =   2175
         End
         Begin VB.TextBox txtEspecie 
            Height          =   315
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   4
            Top             =   720
            Width           =   2175
         End
         Begin VB.TextBox txtQuantidade 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   5
            TabIndex        =   3
            Text            =   "0"
            Top             =   360
            Width           =   2175
         End
         Begin VB.Label LabelNotasFiscais 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Peso Líquido:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   9
            Left            =   120
            TabIndex        =   21
            Top             =   2160
            Width           =   1230
         End
         Begin VB.Label LabelNotasFiscais 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Peso Bruto:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   8
            Left            =   315
            TabIndex        =   19
            Top             =   1800
            Width           =   1035
         End
         Begin VB.Label LabelNotasFiscais 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Número:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   7
            Left            =   585
            TabIndex        =   18
            Top             =   1440
            Width           =   765
         End
         Begin VB.Label LabelNotasFiscais 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Marca:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   6
            Left            =   735
            TabIndex        =   17
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label LabelNotasFiscais 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Espécie:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   5
            Left            =   555
            TabIndex        =   16
            Top             =   720
            Width           =   795
         End
         Begin VB.Label LabelNotasFiscais 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Quantidade"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Index           =   4
            Left            =   300
            TabIndex        =   15
            Top             =   360
            Width           =   1050
         End
      End
      Begin SimpleCombo.Combo comTransportadora 
         Height          =   315
         Left            =   5520
         TabIndex        =   2
         Top             =   1200
         Width           =   3735
         _ExtentX        =   6588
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
      Begin SimpleCombo.Combo comNaturezaOperacao 
         Height          =   315
         Left            =   5520
         TabIndex        =   31
         Top             =   480
         Width           =   3735
         _ExtentX        =   6588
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
      Begin VB.Label LabelNotasFiscais 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Natureza da Operação:"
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
         Index           =   10
         Left            =   5520
         TabIndex        =   32
         Top             =   240
         Width           =   2100
      End
      Begin VB.Label LabelNotasFiscais 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Orçamento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   1200
      End
      Begin VB.Label LabelNotasFiscais 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor da Nota:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   2040
         TabIndex        =   23
         Top             =   2880
         Width           =   1290
      End
      Begin VB.Label LabelNotasFiscais 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Transportadora:"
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
         Left            =   5520
         TabIndex        =   13
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label LabelNotasFiscais 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Left            =   1800
         TabIndex        =   12
         Top             =   240
         Width           =   660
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
         NumListImages   =   5
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_NotasFicais.frx":03F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_NotasFicais.frx":0848
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_NotasFicais.frx":6AF0
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_NotasFicais.frx":6F44
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_NotasFicais.frx":CB68
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   6840
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Evento_NotasFicais.frx":CE88
            Text            =   "F4_Imprimir"
            TextSave        =   "F4_Imprimir"
            Object.ToolTipText     =   "Imprimir a nova fiscal gerada.  [F4]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Evento_NotasFicais.frx":12AAC
            Text            =   "F7_Processo"
            TextSave        =   "F7_Processo"
            Object.ToolTipText     =   "Gera a nova fiscal.  [F7]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Evento_NotasFicais.frx":12F00
            Text            =   "F8_Nova"
            TextSave        =   "F8_Nova"
            Object.ToolTipText     =   "Limpar os campos para uma nova Nota Fiscal.  [F8]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Evento_NotasFicais.frx":13220
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair do gerador de notas fiscais  [ESC]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Evento_NotasFicais.frx":13674
            Object.ToolTipText     =   "Condição de Pagamento atual. / Quantidade de Condições de Pagamento."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   30
      Top             =   0
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   1482
      ButtonWidth     =   1429
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Imprimi uma nota fiscail. [F4]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Caption         =   "Processo"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gera uma Nota Fiscal.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Nova"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Nova nota fiscal"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair do Gerador de Notas Fiscais.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "EventoNotasFicais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountAll As Integer

Dim rstNotasFiscais As New ADODB.Recordset

Dim SqlViewNotasFiscais As String

Dim lSave As Boolean
Dim lResearchTables As Boolean

Dim VersionTheForm As String

Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "txtorcamento": butTable(0).Value = True
          End Select
End Sub

Private Sub SToReport()

End Sub

Private Sub SToSave()
        Dim NewNumberNotaFiscal As Long
        If MsgBox("Confirma a emissão da Nota Fiscal ?", _
                  vbExclamation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Emissão da Nota Fiscal.") = vbNo Then Exit Sub
                  
        S_Message "Processo de nota fiscal"
                  Let NewNumberNotaFiscal = IniNFLastNumberNF + 1
                  
                  'Gravando no novo número da Notas Fiscais
                  S_WriteINI App.Path & "\Inicializador.ini", "NF", "LastNumberNF", F_Zero(CStr(NewNumberNotaFiscal), 6)
                  
                  'Atualizando o orçamento com a nota
                  CnnConexao.Execute ("Update Evento_Orcamento " & _
                                     "Set Evento_Orcamento.NotaFiscal=" & NewNumberNotaFiscal & _
                                     ", Evento_Orcamento.ID_NotaFiscalNaturezaOperacao=" & comNaturezaOperacao.ID & _
                                     ", Evento_Orcamento.ID_Transportadora=" & comTransportadora.ID & _
                                     ", Evento_Orcamento.TransportadoraQuantidade=" & IIf(Trim(TxtQuantidade.Text) = vbNullString, 0, TxtQuantidade.Text) & _
                                     ", Evento_Orcamento.TransportadoraEspecie='" & IIf(Trim(txtEspecie.Text) = vbNullString, 0, txtEspecie.Text) & _
                                     "', Evento_Orcamento.TransportadoraMarca=" & IIf(Trim(txtMarca.Text) = vbNullString, 0, txtMarca.Text) & _
                                     ", Evento_Orcamento.TransportadoraNumero=" & IIf(Trim(txtNumero.Text) = vbNullString, 0, txtNumero.Text) & _
                                     ", Evento_Orcamento.FlagFrete=" & IIf(OptionNotasFiscais(0).Value = 1, 1, 0) & _
                                     ", Evento_Orcamento.NotaFiscalDadosAdicionais='" & txtDadosAdicionais.Text & _
                                     "' Where Evento_Orcamento.ID_Orcamento=" & txtOrcamento.Text)

         GoTo GoNotaFiscal
         S_Message "Imprimir a nota via crystal"
                   Dim WhatReport As String
                   
                   WhatReport = IniPathStructureReport & "Eve_NotaFiscal.rpt"
                   If Dir(WhatReport) = vbNullString Then
                      S_ErroBox "Arquivo de estrutura...", _
                                "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                "Validação de relatório"
                      GoTo GoNotaFiscal
                   End If
                   
            S_Message "Procura o  Relatório..."
                       Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)

            S_Message "Carregando View do Relatório..."
                           pCrystalReport.RecordSelectionFormula = "{Evento_Orcamento.ID_Orcamento}=" & txtOrcamento.Text

           S_Message "Localizando base de dados para relatório..."
                          For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                               pCrystalDatabaseTable.Location = IniPathDataBase
                          Next

                          Set pCrystalSubReport = pCrystalReport.OpenSubreport("Sub_OrcamentoProdutos.rpt")
                          For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                               pCrystalDatabaseTable.Location = IniPathDataBase
                          Next

                          'Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubEve_OrcamentoVencimentos.rpt")
                          'pCrystalSubReport.RecordSelectionFormula = "not {Evento_OrcamentoFormaPagamento.FlagExclusao}"
                          'For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                          '     pCrystalDatabaseTable.Location = IniPathDataBase
                          'Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport
         
GoNotaFiscal:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        comTransportadora.ID = 0
                        
                        SCombo
                        STituloContato
                        
                        Me.Caption = VersionTheForm
                        txtOrcamento.SetFocus
                        
        Let lSave = False: S_Buttom "IO", lSave, Me
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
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

Private Sub SToExit()
         Unload Me
End Sub

Private Sub SCombo()
          S_Message "Carregando a combo da Transportadora"
                            Dim rstTransportadora As New ADODB.Recordset
                            Dim SqlViewTransportadora As String
                            
                            Let SqlViewTransportadora = IIf(IniToShowComboCode, "SPReturn_CadastroTransportadora_Code", "SPReturn_CadastroTransportadora")
                            rstTransportadora.Open SqlViewTransportadora, , adOpenForwardOnly, adLockReadOnly
                            With rstTransportadora
                                   If .RecordCount > 0 Then
                                      .MoveLast: .MoveFirst
                                      comTransportadora.DataArray = .GetRows(.RecordCount)
                                   End If
                                   .Close
                                   Set rstTransportadora = Nothing
                             End With
           
          S_Message "Carregando a combo da Natureza Operação"
                        Dim rstNaturezaOperacao As New ADODB.Recordset
                        Dim SqlViewNaturezaOperacao As String
                         
                        Let SqlViewNaturezaOperacao = IIf(IniToShowComboCode, "SPReturn_TabelaNaturezaOperacao_Code", "SPReturn_TabelaNaturezaOperacao")
                        rstNaturezaOperacao.Open SqlViewNaturezaOperacao, , adOpenForwardOnly, adLockReadOnly
                        With rstNaturezaOperacao
                               If .RecordCount > 0 Then
                                  .MoveLast: .MoveFirst
                                  comNaturezaOperacao.DataArray = .GetRows(.RecordCount)
                               End If
                               .Close
                               Set rstNaturezaOperacao = Nothing
                         End With
                         
        S_EndOFMessage
End Sub

Private Sub SOrcamento(argID As String)
          If Trim(argID) = vbNullString Then GoTo GoSOrcamento
          
          Dim CatalogDB As New ADOX.Catalog
          Dim CmdDB As ADODB.Command
          Dim rstOrcamento As New ADODB.Recordset
          
          S_Message "Carregar dados do orçamento..."
                        CatalogDB.ActiveConnection = CnnConexao
                        Set CmdDB = CatalogDB.Procedures("SPReturn_OrcamentoPrincipal").Command
                              CmdDB.Parameters("IDOrcamento") = argID
                        rstOrcamento.Open CmdDB, , adOpenForwardOnly, adLockReadOnly, adCmdStoredProc
                        With rstOrcamento
                               If .RecordCount = 0 Then GoTo GoSOrcamento
                               .MoveLast: .MoveFirst
                               txtNomeCliente.Text = IIf(IniToShowNameShotCut, !Fantasia, !Nome)
                               txtCondicoesPagamento.Text = IIf(IsNull(!CondicoesPagamento), vbNullString, !CondicoesPagamento)
                               txtValorNota.Text = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                               txtPesoBruto.Text = Format(IIf(IsNull(!TransportadoraPesoBruto), 0, !TransportadoraPesoBruto), cMaskCurrency)
                               txtPesoLiquido.Text = Format(IIf(IsNull(!TransportadoraPesoBruto), 0, !TransportadoraPesoBruto), cMaskCurrency)
                        End With
          
        S_Message "Carregar forma de pagamento "
                    Dim rstOrcamentoFormaPagamento As New ADODB.Recordset
  
                   CatalogDB.ActiveConnection = CnnConexao
                   Set CmdDB = CatalogDB.Procedures("SPReturn_OrcamentoFormaPagamento").Command
                                     CmdDB.Parameters("IDOrcamento") = txtOrcamento.Text
                   rstOrcamentoFormaPagamento.Open CmdDB, , adOpenForwardOnly, adLockReadOnly, adCmdStoredProc
                   With rstOrcamentoFormaPagamento
                          If .RecordCount > 0 Then
                              MSHFlexGridCondicoesDePagamento.Visible = True
                              Do While Not .EOF
                                            MSHFlexGridCondicoesDePagamento.TextMatrix(MSHFlexGridCondicoesDePagamento.Rows - 1, 0) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                            MSHFlexGridCondicoesDePagamento.TextMatrix(MSHFlexGridCondicoesDePagamento.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                            If Not IsNull(!DataVencimento) Then MSHFlexGridCondicoesDePagamento.TextMatrix(MSHFlexGridCondicoesDePagamento.Rows - 1, 2) = F_Week(!DataVencimento, True)
                                            MSHFlexGridCondicoesDePagamento.AddItem vbNullString
                                            
                                            .MoveNext
                              Loop
                          End If
                   End With
           
GoSOrcamento:
            S_EndOFMessage
End Sub

Private Sub STituloContato()
           With MSHFlexGridCondicoesDePagamento
                  .Clear
                  
                  .Rows = 2
                  .Cols = 3
                  
                  .Row = 0
                  .Col = 0: .Text = "Valor": .ColWidth(0) = 1500: .ColAlignment(0) = flexAlignRightCenter
                  .Col = 1: .Text = "Vencimento": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignRightCenter
                  .Col = 2: .Text = "": .ColWidth(2) = 1000: .ColAlignment(2) = flexAlignCenterCenter
                  .Row = 1
           End With
End Sub

Private Sub comNaturezaOperacao_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comNaturezaOperacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comTransportadora.SetFocus
End Sub

Private Sub comTransportadora_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comTransportadora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtQuantidade.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF3: SToKeyPress
               Case vbKeyF4: SToReport
               Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
               Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If
        
        Let VersionTheForm = "V1.0.0 - Gerar Notas Fiscais"
        S_Message "IniAcionando Janela de Clientes..."
                        S_CenterFormsSon HBSLoc, Me, 800
                        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                        Me.ScaleMode = vbTwips
                        Me.Caption = VersionTheForm
                        Show
        
        S_Message "Verificando existencia da tabela"
                        If Not F_ResearchTables("Evento_Orcamento") Then GoTo GoForm_Load
        
        S_Message "Configuraçao local..."
                        If IniRegisterSuportShortcutKey Then
                           If Not StatusBarShotCut.Visible Then Me.Height = Me.Height + StatusBarShotCut.Height
                        Else
                            Me.Height = Me.Height - StatusBarShotCut.Height
                        End If
                        StatusBarShotCut.Visible = IniToShowShortcutKeyboardKeys
                  
        S_Message "Carregando combo"
                        SCombo
                        
        S_Message "Lista de contatos"
                        STituloContato
                        
        S_EndOFMessage
        Exit Sub
        
GoForm_Load:
                S_ErroBox "Tabela não existe...", "A tabela Cliente não existe no banco de dados atual...", "Verificação de Tabelas..."
                S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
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
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If IniRegisterFieldLast And lSave Then SToSave
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyReport": SToReport
        End Select
End Sub

Private Sub txtDadosAdicionais_GotFocus()
        With txtDadosAdicionais
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDadosAdicionais_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtDadosAdicionais_LostFocus()
        txtDadosAdicionais.BackColor = IniColorLostFocus
End Sub

Private Sub txtEspecie_GotFocus()
        With txtEspecie
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEspecie_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtMarca.SetFocus
End Sub

Private Sub txtEspecie_LostFocus()
        txtEspecie.BackColor = IniColorLostFocus
End Sub

Private Sub txtMarca_GotFocus()
        With txtMarca
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtMarca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNumero.SetFocus
End Sub

Private Sub txtMarca_LostFocus()
        txtMarca.BackColor = IniColorLostFocus
End Sub

Private Sub txtNumero_GotFocus()
        With txtNumero
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPesoBruto.SetFocus
End Sub

Private Sub txtNumero_LostFocus()
        txtNumero.BackColor = IniColorLostFocus
End Sub

Private Sub txtOrcamento_Change()
         ToolBarMenu.Buttons(3).Enabled = Len(txtOrcamento.Text) > 0
End Sub

Private Sub txtOrcamento_GotFocus()
         With txtOrcamento
                .SelLength = .MaxLength
                .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtOrcamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then comNaturezaOperacao.SetFocus
End Sub

Private Sub txtOrcamento_LostFocus()
        txtOrcamento.BackColor = IniColorLostFocus
        SOrcamento txtOrcamento.Text
End Sub

Private Sub txtPesoBruto_GotFocus()
        With txtPesoBruto
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPesoBruto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPesoLiquido.SetFocus
End Sub

Private Sub txtPesoBruto_LostFocus()
        txtPesoBruto.BackColor = IniColorLostFocus
End Sub

Private Sub txtPesoLiquido_GotFocus()
        With txtPesoLiquido
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPesoLiquido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDadosAdicionais.SetFocus
End Sub

Private Sub txtPesoLiquido_LostFocus()
        txtPesoLiquido.BackColor = IniColorLostFocus
End Sub

Private Sub TxtQuantidade_GotFocus()
        With TxtQuantidade
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEspecie.SetFocus
End Sub

Private Sub TxtQuantidade_LostFocus()
        TxtQuantidade.BackColor = IniColorLostFocus
End Sub
