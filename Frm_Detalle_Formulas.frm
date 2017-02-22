VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Detalle_Formulas 
   Caption         =   "Form1"
   ClientHeight    =   4140
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10140
   LinkTopic       =   "Form1"
   ScaleHeight     =   4140
   ScaleWidth      =   10140
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2310
      Left            =   8880
      TabIndex        =   2
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"Frm_Detalle_Formulas.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8895
      Begin GridEX20.GridEX GridEX1 
         Height          =   3735
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   8730
         _ExtentX        =   15399
         _ExtentY        =   6588
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Detalle_Formulas.frx":012C
         Column(2)       =   "Frm_Detalle_Formulas.frx":01F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Formulas.frx":0298
         FormatStyle(2)  =   "Frm_Detalle_Formulas.frx":03D0
         FormatStyle(3)  =   "Frm_Detalle_Formulas.frx":0480
         FormatStyle(4)  =   "Frm_Detalle_Formulas.frx":0534
         FormatStyle(5)  =   "Frm_Detalle_Formulas.frx":060C
         FormatStyle(6)  =   "Frm_Detalle_Formulas.frx":06C4
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Formulas.frx":07A4
      End
   End
End
Attribute VB_Name = "Frm_Detalle_Formulas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"

Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub

Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub

Case "SALIR"
    Unload Me


End Select
End Sub
