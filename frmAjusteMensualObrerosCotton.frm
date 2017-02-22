VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmAjusteMensualObrerosCotton 
   Caption         =   "Ajuste Mensual Obreros - Cotton"
   ClientHeight    =   7605
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10905
   LinkTopic       =   "Form1"
   ScaleHeight     =   7605
   ScaleWidth      =   10905
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraGenerar 
      Caption         =   "Generar"
      Height          =   2145
      Left            =   3705
      TabIndex        =   16
      Top             =   2655
      Visible         =   0   'False
      Width           =   3615
      Begin VB.Frame Frame3 
         Height          =   1035
         Left            =   255
         TabIndex        =   18
         Top             =   285
         Width           =   3015
         Begin VB.TextBox txtNumPlanillaGenerar 
            Height          =   345
            Left            =   1590
            TabIndex        =   20
            Top             =   360
            Width           =   990
         End
         Begin VB.Label Label4 
            Caption         =   "Num Planilla"
            Height          =   330
            Left            =   330
            TabIndex        =   19
            Top             =   405
            Width           =   1050
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   465
         TabIndex        =   17
         Top             =   1455
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~Aceptar~0~0~1~~0~False~False~Aceptar~~1~0~CANCELAR~True~True~Cancelar~1~0~3~~0~False~False~Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame fraModificar 
      Caption         =   "Modificar"
      Height          =   2145
      Left            =   3705
      TabIndex        =   11
      Top             =   2655
      Visible         =   0   'False
      Width           =   3615
      Begin VB.Frame Frame4 
         Height          =   990
         Left            =   435
         TabIndex        =   12
         Top             =   345
         Width           =   2820
         Begin VB.TextBox txtAjuste 
            Height          =   320
            Left            =   1560
            TabIndex        =   15
            Top             =   345
            Width           =   900
         End
         Begin VB.Label Label3 
            Caption         =   "Ajuste"
            Height          =   330
            Left            =   495
            TabIndex        =   14
            Top             =   375
            Width           =   930
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   600
         TabIndex        =   13
         Top             =   1455
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~Aceptar~0~0~1~~0~False~False~Aceptar~~1~0~CANCELAR~True~True~Cancelar~1~0~3~~0~False~False~Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame fraAjuste 
      Height          =   2145
      Left            =   3705
      TabIndex        =   6
      Top             =   2655
      Visible         =   0   'False
      Width           =   3615
      Begin VB.Frame Frame2 
         Height          =   1050
         Left            =   195
         TabIndex        =   8
         Top             =   225
         Width           =   3255
         Begin VB.TextBox txtNumPlanilla 
            Height          =   320
            Left            =   2160
            TabIndex        =   9
            Top             =   330
            Width           =   900
         End
         Begin VB.Label Label2 
            Caption         =   "Nro. Planilla a la cual se sumará  el ajuste"
            Height          =   375
            Left            =   120
            TabIndex        =   10
            Top             =   315
            Width           =   1905
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   585
         TabIndex        =   7
         Top             =   1440
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~1~0~3~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4650
      Left            =   270
      TabIndex        =   2
      Top             =   1890
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   8202
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmAjusteMensualObrerosCotton.frx":0000
      Column(2)       =   "frmAjusteMensualObrerosCotton.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmAjusteMensualObrerosCotton.frx":016C
      FormatStyle(2)  =   "frmAjusteMensualObrerosCotton.frx":02A4
      FormatStyle(3)  =   "frmAjusteMensualObrerosCotton.frx":0354
      FormatStyle(4)  =   "frmAjusteMensualObrerosCotton.frx":0408
      FormatStyle(5)  =   "frmAjusteMensualObrerosCotton.frx":04E0
      FormatStyle(6)  =   "frmAjusteMensualObrerosCotton.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmAjusteMensualObrerosCotton.frx":0678
   End
   Begin VB.Frame Frame1 
      Height          =   1380
      Left            =   285
      TabIndex        =   0
      Top             =   315
      Width           =   10320
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   345
         Left            =   1755
         TabIndex        =   5
         Top             =   495
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   609
         _Version        =   393216
         CustomFormat    =   "  yyyy   MMMMMMMMMM "
         Format          =   59572227
         CurrentDate     =   39239
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   435
         Left            =   8070
         TabIndex        =   4
         Top             =   465
         Width           =   1275
      End
      Begin VB.Label Label1 
         Caption         =   "Año/Mes"
         Height          =   345
         Left            =   765
         TabIndex        =   3
         Top             =   570
         Width           =   810
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1635
      TabIndex        =   1
      Top             =   6765
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   900
      Custom          =   $"frmAjusteMensualObrerosCotton.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   165
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmAjusteMensualObrerosCotton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************Autor Jose Flores*****************************
'***************************Fecha 07/06/2007******************************
Dim Strsql As String
Private Sub cmdBuscar_Click()
Call mostrar
End Sub

Sub mostrar()
On Error GoTo Fin

Strsql = " exec RH_CALCULA_AJUSTE_POR_SALARIO_MINIMO_OBREROS '" & Format(dtpAnoMes.Value, "YYYY") & "','" & Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "','O','','001','1','45','V'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)

 GridEX1.Columns("Codigo").Width = 800
 GridEX1.Columns("Nombre").Width = 3600
 GridEX1.Columns("Total").Width = 1000
 GridEX1.Columns("Semanas").Width = 1000
 GridEX1.Columns("Ajuste").Width = 1000
 GridEX1.Columns("Incentivos").Width = 1000
 GridEX1.Columns("Diario").Width = 1000
 GridEX1.Columns("Numero_Planilla").Width = 1000
 GridEX1.Columns("Numero_Planilla").Caption = "Num. Planilla"
 GridEX1.Columns("Cod_fabrica").Visible = False
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Form_Load()
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
     If GridEX1.RowCount = 0 Then Exit Sub
        Call Reporte
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Call ELIMINAR
    Case "MODIFICAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        txtAjuste.Text = GridEX1.Value(GridEX1.Columns("ajuste").Index)
        fraModificar.Visible = True
        txtAjuste.SetFocus
    Case "GENERAR"
        fraGenerar.Visible = True
        txtNumPlanillaGenerar.SetFocus
    Case "TRANSFERENCIA"
        Call Transferir
    Case "SALIR"
        Unload Me
End Select
End Sub
Sub Transferir()
    fraAjuste.Visible = True
    txtNumPlanilla.SetFocus
End Sub
Sub Generar()
On Error GoTo Fin
If MsgBox("Esta seguro de generar los datos", vbInformation + vbYesNo, "AVISO") = vbYes Then
      Strsql = " exec RH_CALCULA_AJUSTE_POR_SALARIO_MINIMO_OBREROS '" & Format(dtpAnoMes.Value, "YYYY") & "','" & Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "','O'," & Trim(txtNumPlanillaGenerar.Text) & ",'001','1','45','G'"
        If ExecuteSQL(cCONNECT, Strsql) = -1 Then
         MsgBox "Proceso culminado con éxito", vbInformation, "Información"
        End If
        txtNumPlanillaGenerar.Text = ""
        fraGenerar.Visible = False
        Call mostrar
 End If
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Call TransfierePlanilla
    Case "CANCELAR"
        txtNumPlanilla.Text = ""
        fraAjuste.Visible = False
End Select
End Sub

Sub TransfierePlanilla()
On Error GoTo Fin

If MsgBox("Esta seguro de hacer la transferencia", vbInformation + vbYesNo, "AVISO") = vbYes Then
      Strsql = " exec RH_CALCULA_AJUSTE_POR_SALARIO_MINIMO_OBREROS '" & Format(dtpAnoMes.Value, "YYYY") & "','" & Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "','O'," & Trim(txtNumPlanilla.Text) & ",'001','1','45','T'"
      If ExecuteSQL(cCONNECT, Strsql) = -1 Then
        txtNumPlanilla.Text = ""
        fraAjuste.Visible = False
        Call mostrar
        MsgBox "Los datos fueron transferidos exitosamente"
      End If
      
End If
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Call Actualizar
    Case "CANCELAR"
        fraModificar.Visible = False
End Select
End Sub

Sub ELIMINAR()
On Error GoTo Fin

If MsgBox("Esta seguro de eliminar el registro", vbInformation + vbYesNo, "AVISO") = vbYes Then
      Strsql = " exec rh_up_man_Ajuste_Minimo_Obreros 'D','" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("Mes").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & Left(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 1) & "','" & Right(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 4) & "'," & Trim(GridEX1.Value(GridEX1.Columns("ajuste").Index)) & ",'" & vusu & "'"
      Call ExecuteSQL(cCONNECT, Strsql)
      Call mostrar
 End If
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Actualizar()
On Error GoTo Fin

If MsgBox("Esta seguro de actualizar el registro", vbInformation + vbYesNo, "AVISO") = vbYes Then
      Strsql = " exec rh_up_man_Ajuste_Minimo_Obreros 'U','" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("Mes").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index) & "','" & Left(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 1) & "','" & Right(Trim(GridEX1.Value(GridEX1.Columns("CODIGO").Index)), 4) & "'," & Trim(txtAjuste.Text) & ",'" & vusu & "'"
      If ExecuteSQL(cCONNECT, Strsql) = -1 Then
       fraModificar.Visible = False
       Call mostrar
      End If
    
      
End If
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Call Generar
    Case "CANCELAR"
        fraGenerar.Visible = False
End Select
End Sub

Public Sub txtAjuste_GotFocus()
    SelectionText txtAjuste
End Sub
  
Private Sub txtAjuste_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
     FunctButt3.SetFocus
End If
End Sub

Private Sub txtNumPlanilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
     FunctButt2.SetFocus
End If
End Sub


Sub Reporte()
On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Ruta = ""

Ruta = vRuta & "\RptAjusteMensualObrerosCotton.xlt"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "/" & Format(dtpAnoMes.Value, "yyyy"), GridEX1.ADORecordset
Set oo = Nothing
Exit Sub
Errox:
    ErrorHandler Err, "Reporte"
End Sub

Private Sub txtNumPlanillaGenerar_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
     FunctButt4.SetFocus
End If
End Sub

