VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmGenerarCodigo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresion de Codigos de Trabajador"
   ClientHeight    =   2115
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4440
   Icon            =   "frmGenerarCodigo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   4440
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Código de Actual del Trabajador"
      Height          =   1095
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   4095
      Begin VB.TextBox TXTBARRA 
         Height          =   375
         Left            =   480
         TabIndex        =   2
         Top             =   360
         Width           =   3135
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   990
      TabIndex        =   0
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmGenerarCodigo.frx":014A
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmGenerarCodigo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public STIPO As String, SCODTRAB As String, SCODFRABRICA As String
Public Strsql As String
Option Explicit

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GENERAR"
        

            Call Grabar



            Strsql = "SELECT cod_fotocheck FROM TG_Operario where cod_fabrica= '" & SCODFRABRICA & "' and tip_trabajador='" & STIPO & "' and cod_trabajador= '" & SCODTRAB & "'"
            frmCodigoTrab.TXTBARRA.Text = Trim(DevuelveCampo(Strsql, cCONNECT))

            frmCodigoTrab.Show 1
            
            Unload Me
            
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Sub Grabar()
Dim sql As String
'On Error GoTo hand

    sql = "RH_UP_FOTOCHECK_TRABAJADOR '" & SCODFRABRICA & "','" & STIPO & "','" & SCODTRAB & "'"

    Call ExecuteSQL(cCONNECT, sql)
'    Unload Me
'Exit Sub
'hand:
'    SALVAR_CABECERA = False
'    ErrorHandler Err, "DATOS"
End Sub

