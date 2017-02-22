VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frm_Regularizacion_Marcaciones_Cotton_Bell 
   Caption         =   "Regularizacion Marcaciones Cottob Bell"
   ClientHeight    =   1650
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4905
   LinkTopic       =   "Form1"
   ScaleHeight     =   1650
   ScaleWidth      =   4905
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1245
      TabIndex        =   0
      Top             =   720
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegulariza_Marcaciones_Cotton_Bell.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      Caption         =   "Regularizacion de Marcaciones Cotton Bell"
      Height          =   300
      Left            =   975
      TabIndex        =   1
      Top             =   195
      Width           =   3210
   End
End
Attribute VB_Name = "frm_Regularizacion_Marcaciones_Cotton_Bell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

Case "ACEPTAR"
    Grabar

Case "SALIR"
    Unload Me
End Select

End Sub

Private Sub Grabar()

On Error GoTo errx
Dim sSql As String


sSql = "EXEC VASIST..REGULARIZA_MARCAS_ERRADAS"
ExecuteSQL cCONNECT, sSql
Unload Me
Exit Sub
errx:
    Aviso Err.Description, 1

End Sub
