VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmImpCabecPlanillaOficial 
   Caption         =   "Imprime Cabecera de Planilla Oficial"
   ClientHeight    =   2445
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3630
   LinkTopic       =   "Form1"
   ScaleHeight     =   2445
   ScaleWidth      =   3630
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtPaginas 
      Alignment       =   1  'Right Justify
      Height          =   330
      Left            =   1725
      TabIndex        =   0
      Text            =   "0"
      Top             =   1215
      Width           =   780
   End
   Begin VB.OptionButton optEmpleados 
      Caption         =   "Empleados"
      Height          =   240
      Left            =   1193
      TabIndex        =   3
      Top             =   690
      Width           =   1260
   End
   Begin VB.OptionButton optObreros 
      Caption         =   "Obreros"
      Height          =   240
      Left            =   1178
      TabIndex        =   2
      Top             =   255
      Value           =   -1  'True
      Width           =   1140
   End
   Begin FunctionsButtons.FunctButt FunctButt4 
      Height          =   510
      Left            =   585
      TabIndex        =   1
      Top             =   1785
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmImpCabecPlanillaOficial.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   1575
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Nro de Páginas"
      Height          =   435
      Left            =   645
      TabIndex        =   4
      Top             =   1155
      Width           =   960
   End
End
Attribute VB_Name = "frmImpCabecPlanillaOficial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Imprimir
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Imprimir()
On Error GoTo errx
Dim sPlantilla As String
Dim oPrint As clsPrintFile
Dim i As Long, sFile  As String

If optObreros Then
    sPlantilla = "CABEC_OBREROS.txt"
Else
    sPlantilla = "CABEC_EMPLEADOS.txt"
End If

sPlantilla = App.Path & "\" & sPlantilla

sFile = App.Path & "\" & "Cabecera.txt"
ilin = 0

Set oPrint = New clsPrintFile

Close #1
Open sFile For Output As #1
    
Plin Chr(15)
For i = 1 To Val(txtPaginas.Text)

    Plin "HILANDERIA DE ALGODON PERUANO S.A."
    Plin "AREA DE CONFECCIONES"
    Plin "AV. LAS LOMAS 801"
    Plin "-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Plin "                                                                                                           PLANILLA DE OBREROS"
    Plin "                                                                                              Correspondiente a la semana :"
    Plin "-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Plin "                                      PART.  DIAS HRS. PART. *******************************I   N  G   R  E   S  O   S *********************  TOTAL   ************  EGRESOS  *******     TOTAL    NETO  *******CONTRIBUCIONES** TOTAL"
    Plin "Codigo         Apellidos y Nombres    BASICA TRAB TRAB SEMA. PART.   ASIG. H.E.  H.E 25% H.E. 35%    H.E. 100%  INCEN  REMUN.   DESTA  OTROS  DE       ONP  AFP      OTROS   REFRIG      DE       A     ESSALUD I.E.S.  SENA."
    Plin "                                                             DOMIN.   FAM. CANT.  S/.    CANT S/.    CANT. S/.  TIVO   .VACAC.   JO     ING  PARTIC.   13%           DCTO                DCTO     PAGAR                       CONTRI"
    Plin "-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------" & Chr(12)
Next
Close #1

Set oPrint = New clsPrintFile

'For i = 1 To Val(txtPaginas.Text)
'    oPrint.SendPrint sPlantilla
'Next

oPrint.SendPrint (sFile)
Set oPrint = Nothing

Unload Me

Exit Sub
errx:
    errores Err.Number
End Sub



Private Sub txtPaginas_GotFocus()
    SelectionText txtPaginas
End Sub

Private Sub txtPaginas_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt4.SetFocus
    End If
End Sub
