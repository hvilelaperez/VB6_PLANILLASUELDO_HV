VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form Frm_VacCancelaciones 
   Caption         =   "Cancelacion De Vacaciones"
   ClientHeight    =   6645
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11910
   LinkTopic       =   "Form1"
   ScaleHeight     =   6645
   ScaleWidth      =   11910
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      Height          =   5175
      Left            =   10560
      TabIndex        =   6
      Top             =   960
      Width           =   1335
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   1110
         Left            =   70
         TabIndex        =   7
         Top             =   360
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   1958
         Custom          =   $"Frm_VacCancelaciones.frx":0000
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11895
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   10560
         TabIndex        =   4
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1080
         TabIndex        =   3
         Top             =   360
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   "yyyy MM"
         Format          =   66912259
         CurrentDate     =   38672
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Width           =   630
      End
   End
   Begin VB.Frame Frame1 
      Height          =   5295
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   10575
      Begin GridEX20.GridEX GridEX2 
         Height          =   2055
         Left            =   0
         TabIndex        =   8
         Top             =   2760
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   3625
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ScrollToolTipColumn=   ""
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_VacCancelaciones.frx":008A
         Column(2)       =   "Frm_VacCancelaciones.frx":0152
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_VacCancelaciones.frx":01F6
         FormatStyle(2)  =   "Frm_VacCancelaciones.frx":032E
         FormatStyle(3)  =   "Frm_VacCancelaciones.frx":03DE
         FormatStyle(4)  =   "Frm_VacCancelaciones.frx":0492
         FormatStyle(5)  =   "Frm_VacCancelaciones.frx":056A
         FormatStyle(6)  =   "Frm_VacCancelaciones.frx":0622
         ImageCount      =   0
         PrinterProperties=   "Frm_VacCancelaciones.frx":0702
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4935
         Left            =   0
         TabIndex        =   5
         Top             =   120
         Width           =   10455
         _ExtentX        =   18441
         _ExtentY        =   8705
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_VacCancelaciones.frx":08DA
         Column(2)       =   "Frm_VacCancelaciones.frx":09A2
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_VacCancelaciones.frx":0A46
         FormatStyle(2)  =   "Frm_VacCancelaciones.frx":0B7E
         FormatStyle(3)  =   "Frm_VacCancelaciones.frx":0C2E
         FormatStyle(4)  =   "Frm_VacCancelaciones.frx":0CE2
         FormatStyle(5)  =   "Frm_VacCancelaciones.frx":0DBA
         FormatStyle(6)  =   "Frm_VacCancelaciones.frx":0E72
         ImageCount      =   0
         PrinterProperties=   "Frm_VacCancelaciones.frx":0F52
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5040
      Top             =   6360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_VacCancelaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
DTPicker1.Value = Date
Set GridEX2.ADORecordset = CargarRecordSetDesconectado("select Modo_Cancelacion,Descripcion as Descripcion from Rh_Modo_Cancelacion", cCONNECT)
    
GridEX2.ColumnAutoResize = True
  
GridEX2.ActAsDropDown = True
GridEX2.BoundColumnIndex = 1
GridEX2.ReplaceColumnIndex = 2
   
  
GridEX2.Columns("Modo_Cancelacion").Visible = False
  
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

Case "BUSCAR"
    mostrar
End Select

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

Case "GRABAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Grabar
Case "SALIR"
    Unload Me
End Select
End Sub


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

    GridEX1.DefaultGroupMode = jgexDGMExpanded


    strSQL = "Rh_Muestra_Vacaciones_Programadas '" & Format(DTPicker1, "yyyy") & "','" & Format(DTPicker1, "mm") & "'"


    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.FrozenColumns = 7

      
    GridEX1.Columns("Periodo").Width = 600
    GridEX1.Columns("Periodo").Caption = "Periodo"
    GridEX1.Columns("Periodo").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Codigo").Width = 600
    GridEX1.Columns("Codigo").Caption = "Codigo"
    GridEX1.Columns("Codigo").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Apellido_Paterno").Width = 1400
    GridEX1.Columns("Apellido_Paterno").Caption = "Apell Paterno"
    GridEX1.Columns("Apellido_Paterno").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Apellido_Materno").Width = 1400
    GridEX1.Columns("Apellido_Materno").Caption = "Apell Materno"
    GridEX1.Columns("Apellido_Materno").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Nombre_Trabajador").Width = 1500
    GridEX1.Columns("Nombre_Trabajador").Caption = "Nombre"
    GridEX1.Columns("Nombre_Trabajador").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Fec_Ingreso").Width = 1100
    GridEX1.Columns("Fec_Ingreso").Caption = " FecIngreso"
    GridEX1.Columns("Fec_Ingreso").HeaderAlignment = jgexAlignCenter
    
        
    GridEX1.Columns("Fec_Minima").Width = 0
    GridEX1.Columns("Fec_Maxima").Width = 0
       
    
    GridEX1.Columns("Fec_programada").Width = 1100
    GridEX1.Columns("Fec_programada").Caption = " FecProgramada"
    GridEX1.Columns("Fec_programada").HeaderAlignment = jgexAlignCenter
    
    
    GridEX1.Columns("Dias_Efectivos_Trabajados").Width = 900
    GridEX1.Columns("Dias_Efectivos_Trabajados").Caption = " Dias Trabaj"
    GridEX1.Columns("Dias_Efectivos_Trabajados").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Dias_Compensados").Width = 900
    GridEX1.Columns("Dias_Compensados").Caption = " Dias_Compen"
    GridEX1.Columns("Dias_Compensados").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Sel").ColumnType = jgexCheckBox
    GridEX1.Columns("Sel").Width = 1000
    GridEX1.Columns("Sel").Caption = "Sel"
    
    With GridEX1.Columns("Modo_Cancelacion")
    .TextAlignment = jgexAlignLeft
    .EditType = jgexEditCombo
    Set .DropDownControl = GridEX2
    End With

    

    
    
    
    
    
    
    
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub





Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
If GridEX1.Columns("Sel").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If

If GridEX1.Columns("Modo_Cancelacion").Index = ColIndex And GridEX1.Value(GridEX1.Columns("sel").Index) = -1 Then
        Cancel = False
End If


End Sub



Sub Grabar()
Dim sql As String
On Error GoTo hand

GridEX1.MoveFirst
For I = 1 To GridEX1.RowCount
If GridEX1.Value(GridEX1.Columns("sel").Index) = -1 Then

 sql = "Rh_Up_Vacaciones_Canceladas '002','" & GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index) & "','" & GridEX1.Value(GridEX1.Columns("Periodo").Index) & _
 "','" & Left(GridEX1.Value(GridEX1.Columns("Modo_Cancelacion").Index), 3) & "'"
 
 Call ExecuteSQL(cCONNECT, sql)
End If
 
GridEX1.MoveNext
Next
 
 mostrar
 
Exit Sub
hand:
    SALVAR_CABECERA = False
    ErrorHandler Err, "Grabar Conceptos"
End Sub


