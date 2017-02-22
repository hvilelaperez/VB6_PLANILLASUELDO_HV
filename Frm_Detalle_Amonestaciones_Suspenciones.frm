VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_Detalle_Amonestaciones_Suspenciones 
   Caption         =   "Detalle Tardanzas "
   ClientHeight    =   6435
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   15450
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   Picture         =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":0000
   ScaleHeight     =   6435
   ScaleWidth      =   15450
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX2 
      Height          =   2055
      Left            =   4200
      TabIndex        =   3
      Top             =   4800
      Width           =   4455
      _ExtentX        =   7858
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
      Column(1)       =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":0BBE
      Column(2)       =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":0C86
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":0D2A
      FormatStyle(2)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":0E62
      FormatStyle(3)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":0F12
      FormatStyle(4)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":0FC6
      FormatStyle(5)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":109E
      FormatStyle(6)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":1156
      ImageCount      =   0
      PrinterProperties=   "Frm_Detalle_Amonestaciones_Suspenciones.frx":1236
   End
   Begin VB.CommandButton CmdEliminar 
      Caption         =   "&Eliminar Suspension"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   1440
      Picture         =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":140E
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5280
      Width           =   1215
   End
   Begin VB.CommandButton CmdConfirmar 
      Caption         =   "&Confirmar Suspesion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      Picture         =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":2198
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5280
      Width           =   1215
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5175
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   15375
      _ExtentX        =   27120
      _ExtentY        =   9128
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":2D56
      Column(2)       =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":2E1E
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":2EC2
      FormatStyle(2)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":2FFA
      FormatStyle(3)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":30AA
      FormatStyle(4)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":315E
      FormatStyle(5)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":3236
      FormatStyle(6)  =   "Frm_Detalle_Amonestaciones_Suspenciones.frx":32EE
      ImageCount      =   0
      PrinterProperties=   "Frm_Detalle_Amonestaciones_Suspenciones.frx":33CE
   End
End
Attribute VB_Name = "Frm_Detalle_Amonestaciones_Suspenciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cod_fabrica, Tip_Trabajador, Cod_Trabajador, sTipo, ano, mes As String
Public Fecha As Date
Dim strSQL As String, Secuencia As String, Cod_Amonestacion As Integer

Public Sub Mostrar_Datos()

   strSQL = " EXEC RRHH_AMONESTACION_SUSPENCIONES  '" & Trim(sTipo) & "','" & Trim(cod_fabrica) & "','" & Trim(Tip_Trabajador) & "','" & Trim(Cod_Trabajador) & "','" & Format(Fecha, "dd/mm/yyyy") & "', '" & ano & "','" & mes & "'"
   
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Configurar_grilla
    
End Sub


Public Sub Configurar_grilla()
Dim strSQL As String

    GridEX1.Columns("Cod_Fabrica").Visible = False
    GridEX1.Columns("Tip_Trabajador").Width = False
    GridEX1.Columns("Cod_Trabajador").Width = False
    GridEX1.Columns("Trabajador").Width = False
    GridEX1.Columns("Cod_CenCost").Visible = False
    GridEX1.Columns("Centro_Costo").Width = False
    GridEX1.Columns("Cod_Amonestacion").Width = False
    GridEX1.Columns("Secuencia").Width = False
    GridEX1.Columns("Fec_inicio").Width = 2000
    GridEX1.Columns("Fec_fin").Width = 2000
    GridEX1.Columns("Min_Tardanzas").Width = 800
    GridEX1.Columns("sel").ColumnType = jgexCheckBox
    GridEX1.Columns("sel").Visible = True
    GridEX1.Columns("sel").Width = 500
    GridEX1.Columns("Tipo_Amonestacion").Width = 3500
'    GridEX1.Columns("Tipo_Amonestacion").EditType = jgexEditCombo
    
'    GridEX1.Columns("Tipo_Amonestacion").ValueList = LlenaCombo(cCONNECT, "select Descripcion_Amonestacion from RRHH_TIPO_AMONESTACION ")
    Set GridEX2.ADORecordset = CargarRecordSetDesconectado("select Cod_Amonestacion,Descripcion_Amonestacion from RRHH_TIPO_AMONESTACION", cCONNECT)
    
'    strSQL = "select Descripcion_Amonestacion from RRHH_TIPO_AMONESTACION"
'    LlenaCombo GridEX1.Columns("Tipo_Amonestacion").ValueList, strSQL, cCONNECT
    GridEX2.ColumnAutoResize = True
    GridEX2.ActAsDropDown = True
    GridEX2.BoundColumnIndex = 1
    GridEX2.ReplaceColumnIndex = 2
    
    GridEX2.Columns("Cod_Amonestacion").Visible = False
    GridEX2.Columns("Descripcion_Amonestacion").Width = 5000
    
 
    With GridEX1.Columns("Tipo_Amonestacion")
        .TextAlignment = jgexAlignLeft
        .EditType = jgexEditCombo
        Set .DropDownControl = GridEX2
    End With
 
    
    GridEX1.Columns("Observacion").Width = 3500

End Sub

Sub Visualizar_Datos()
 

    sTipo = "5"
    
           ano = Format(GridEX1.Value(GridEX1.Columns("FEC_INICIO").Index), "yyyy")
           mes = Format(GridEX1.Value(GridEX1.Columns("FEC_INICIO").Index), "mm")
    
      strSQL = " EXEC RRHH_AMONESTACION_SUSPENCIONES  '" & Trim(sTipo) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index)) & "','" & Format(GridEX1.Value(GridEX1.Columns("Fecha_Marcacion").Index), "dd/mm/yyyy") & "', '" & ano & "','" & mes & "'"
   
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Configurar_grilla

End Sub

Private Sub CmdConfirmar_Click()
If GridEX1.RowCount = 0 Then Exit Sub
sTipo = "I"

Call Guardar
End Sub

Sub Guardar()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim oRs As New ADODB.Recordset
Dim SQL As String


    sCodigo = ""
    GridEX1.Update
    Set oRs = GridEX1.ADORecordset
    oRs.MoveFirst
    Do While Not oRs.EOF



 
    
        If CBool(oRs.Fields("SEL").Value) = True Then


            If sTipo = "I" Then
                Secuencia = "000"
'                Cod_Amonestacion = Trim(GridEX1.Value(GridEX1.Columns("Cod_Amonestacion").Index))

            End If

            If sTipo = "D" Then
                Secuencia = Trim(GridEX1.Value(GridEX1.Columns("Secuencia").Index))
'                Cod_Amonestacion = Trim(GridEX1.Value(GridEX1.Columns("Cod_Amonestacion").Index))
            End If

'            Fec_Marcacion = Trim(GridEX1.Value(GridEX1.Columns("Fecha_Marcacion").Index))


'           sCodigo = sCodigo + "|" + CStr(Trim(oRs.Fields("#Pack").Value))

             SQL = "EXEC USP_RRHH_REGISTRO_AMONESTACIONES_SUSPENCIONES '" & Trim(sTipo) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Tip_Trabajador").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index)) & "','" & Trim(ano) & "','" & Trim(mes) & "','" & Trim(Secuencia) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_Amonestacion").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Observacion").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Fecha_Marcacion").Index)) & "'"
             ExecuteCommandSQL cCONNECT, SQL

        End If




        oRs.MoveNext
    Loop










    Visualizar_Datos

'    IMPRESION_REPORTE


Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error al registrar Amonestacion" & Space(4) & err.Description, vbCritical, "Amonestacion"

End Sub



Private Sub CmdEliminar_Click()
If GridEX1.RowCount = 0 Then Exit Sub
sTipo = "D"

Call Guardar
End Sub



Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Select Case ColIndex
        Case Is = GridEX1.Columns("Fec_inicio").Index
           Cancel = True
        Case Is = GridEX1.Columns("Fec_fin").Index
           Cancel = True
        Case Is = GridEX1.Columns("Fecha_Marcacion").Index
           Cancel = True
        Case Is = GridEX1.Columns("Min_Tardanzas").Index
           Cancel = True
        Case Is = GridEX1.Columns("Cant_Susp").Index
           Cancel = True
'        Case Is = GridEX1.Columns("Tipo_Amonestacion").Index
'           Cancel = True
'        Case Is = GridRollos.Columns("Calidad").Index
'           Cancel = False
'        Case Is = GridRollos.Columns("Observacion").Index
'           Cancel = False
'        Case Is = GridRollos.Columns("Und_Real").Index
'           Cancel = False
'        Case Is = GridRollos.Columns("Med_Real").Index
'           Cancel = False
'        Case Else
'           Cancel = True
        End Select
End Sub



Private Sub GridEX2_Click()
    Dim iPos, i As Integer, lvSW As Boolean, Fecha_Registro As Date

    GridEX1.Redraw = False
    lvSW = True
    
    Fecha_Registro = GridEX1.Value(GridEX1.Columns("Fecha_Marcacion").Index)

'    Serie = GridEX1.Value(GridEX1.Columns("Ser_Docum").Index)
'    Nro_Factura = GridEX1.Value(GridEX1.Columns("Num_Docum_Ventas").Index)

    GridEX1.MoveFirst
    For i = 0 To GridEX1.RowCount
    
        If Fecha_Registro = GridEX1.Value(GridEX1.Columns("Fecha_Marcacion").Index) Then
        
        
            'Cod_Amonestacion,Descripcion_Amonestacion
            If lvSW Then iPos = GridEX1.Row
            lvSW = False
            GridEX1.Value(GridEX1.Columns("Cod_Amonestacion").Index) = GridEX2.Value(GridEX2.Columns("Cod_Amonestacion").Index)
            GridEX1.Value(GridEX1.Columns("Tipo_Amonestacion").Index) = GridEX2.Value(GridEX2.Columns("Descripcion_Amonestacion").Index)
'            GridEX1.Value(GridEX1.Columns("Fecha_Marcacion").Index) = GridEX1.Value(GridEX1.Columns("Fecha_Marcacion").Index)
        End If
        GridEX1.MoveNext
    Next i
    GridEX1.Row = iPos
    GridEX1.Redraw = True
    SendKeys "{TAB}"
End Sub
