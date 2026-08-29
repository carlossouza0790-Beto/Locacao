Attribute VB_Name = "BasConnection"
Option Explicit

Rem *** Variant in the Database ***
       Public CnnConexao As ADODB.Connection
Rem **********************

Rem *** CONNECTION OF CRYSTAL REPORT ***
        Public pCrystalApplication As New CRAXDRT.Application
        Public pCrystalReport As CRAXDRT.Report
        Public pCrystalDatabase As CRAXDRT.DataBase
        Public pCrystalDatabaseTables As CRAXDRT.DatabaseTables
        Public pCrystalDatabaseTable As CRAXDRT.DatabaseTable
        Public pCrystalSubReport As CRAXDRT.Report
        Public pCrystalDatabaseField As CRAXDRT.DatabaseFieldDefinition
Rem ************************************

Rem *** CONTROLE DO PROVEDOR ***
       Public iRecordsAffected As Long
Rem **************************

Rem *** CONTROLE DE USUARIOS ***
       Public pUsuarioLogado As String
       Public pUsuarioID As Integer
Rem **************************
