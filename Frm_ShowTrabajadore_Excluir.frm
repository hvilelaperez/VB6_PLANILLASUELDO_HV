VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_ShowTrabajadore_Excluir 
   Caption         =   "Trabajadores Sin Pago"
   ClientHeight    =   4335
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11205
   LinkTopic       =   "Form1"
   ScaleHeight     =   4335
   ScaleWidth      =   11205
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1710
      Left            =   9960
      TabIndex        =   2
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   3016
      Custom          =   $"Frm_ShowTrabajadore_Excluir.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4335
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9975
      Begin GridEX20.GridEX GridEX1 
         Height          =   4095
         Left            =   40
         TabIndex        =   1
         Top             =   120
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   7223
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_ShowTrabajadore_Excluir.frx":00DE
         Column(2)       =   "Frm_ShowTrabajadore_Excluir.frx":01A6
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ShowTrabajadore_Excluir.frx":024A
         FormatStyle(2)  =   "Frm_ShowTrabajadore_Excluir.frx":0382
         FormatStyle(3)  =   "Frm_ShowTrabajadore_Excluir.frx":0432
         FormatStyle(4)  =   "Frm_ShowTrabajadore_Excluir.frx":04E6
         FormatStyle(5)  =   "Frm_ShowTrabajadore_Excluir.frx":05BE
         FormatStyle(6)  =   "Frm_ShowTrabajadore_Excluir.frx":0676
         ImageCount      =   0
         PrinterProperties=   "Frm_ShowTrabajadore_Excluir.frx":0756
      End
   End
End
Attribute VB_Name = "Frm_ShowTrabajadore_Excluir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"

Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
Case "SALIR"
    Unload Me
End Select
End Sub
