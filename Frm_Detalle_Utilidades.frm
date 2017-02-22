VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_Detalle_Utilidades 
   Caption         =   "Detalle Cuotas Prestamo"
   ClientHeight    =   7350
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9210
   LinkTopic       =   "Form1"
   ScaleHeight     =   7350
   ScaleWidth      =   9210
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2055
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9135
      Begin VB.OptionButton OPTACTIVOS 
         Caption         =   "Sólo Empleados Activos"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   1680
         Width           =   3735
      End
      Begin VB.OptionButton OPTCC 
         Caption         =   "Centro de Costo"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox Txt_Centro 
         Height          =   285
         Left            =   3120
         MaxLength       =   5
         TabIndex        =   17
         Top             =   1280
         Width           =   975
      End
      Begin VB.TextBox Txt_Descosto 
         Height          =   285
         Left            =   4080
         TabIndex        =   16
         Top             =   1280
         Width           =   3495
      End
      Begin VB.OptionButton Opt_Trabajador 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton Opt_Todos 
         Caption         =   "Todos"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3120
         MaxLength       =   1
         TabIndex        =   8
         Text            =   "E"
         Top             =   555
         Width           =   420
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   3600
         MaxLength       =   4
         TabIndex        =   7
         Top             =   555
         Width           =   780
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   4440
         TabIndex        =   6
         Top             =   555
         Width           =   3105
      End
      Begin VB.OptionButton Opt_Rango 
         Caption         =   "Rango"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   960
         Width           =   1455
      End
      Begin VB.TextBox Txt_Inicio 
         Height          =   285
         Left            =   3120
         MaxLength       =   4
         TabIndex        =   4
         Top             =   900
         Width           =   780
      End
      Begin VB.TextBox Txt_Fin 
         Height          =   285
         Left            =   4440
         MaxLength       =   4
         TabIndex        =   3
         Top             =   900
         Width           =   780
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   7680
         TabIndex        =   10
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
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   2205
         TabIndex        =   14
         Top             =   540
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Desde"
         Height          =   195
         Left            =   2280
         TabIndex        =   13
         Top             =   900
         Width           =   465
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Hasta"
         Height          =   195
         Left            =   3960
         TabIndex        =   12
         Top             =   900
         Width           =   420
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   2160
      Width           =   9135
      Begin GridEX20.GridEX GridEX1 
         Height          =   4335
         Left            =   75
         TabIndex        =   1
         Top             =   120
         Width           =   9015
         _ExtentX        =   15901
         _ExtentY        =   7646
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Detalle_Utilidades.frx":0000
         Column(2)       =   "Frm_Detalle_Utilidades.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Utilidades.frx":016C
         FormatStyle(2)  =   "Frm_Detalle_Utilidades.frx":02A4
         FormatStyle(3)  =   "Frm_Detalle_Utilidades.frx":0354
         FormatStyle(4)  =   "Frm_Detalle_Utilidades.frx":0408
         FormatStyle(5)  =   "Frm_Detalle_Utilidades.frx":04E0
         FormatStyle(6)  =   "Frm_Detalle_Utilidades.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Utilidades.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3600
      TabIndex        =   15
      Top             =   6840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Detalle_Utilidades.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_Detalle_Utilidades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sTipo_Trabajador As String
Public sCod_Trabajador  As String
Public ssec             As String
Public Snombres         As String
Public sTipo As String
Public sEmpresa As String
Public scod_Fabrica  As String
Public SANO  As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim ContaFilas_Boleta As Integer, vcod_trabajador As String
Dim ContaFilas_Resumen As Integer

Private Sub Form_Load()
'Dim sSeguridad As String
'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
'FunctButt1.FunctionsUser = sSeguridad
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
    Mostrar
End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
        If scod_Fabrica = "001" Then
            data_boleta
        End If
        If scod_Fabrica = "002" Then
            data_boleta1
        End If
Case "SALIR"
    Unload Me

End Select
End Sub


Sub data_boleta1()
Dim I As Long
Dim vTrabajador As String
Dim NetoaPagar As Double
Dim rs As New ADODB.Recordset
Dim fechatxt As String
fechatxt = ""



NetoaPagar = 0
Tipo_Impresion = False
vcod_trabajador = ""

Set rs = GetRecordset(cCONNECT, "RH_Utilidades_Detalle '" & scod_Fabrica & "','" & SANO & "','" & sTipo & "','" & Trim(TxtTip_Trabajador.Text) & "','" & Trim(TxtCod_Trabajador.Text) & "','" & Trim(Txt_Inicio.Text) & "','" & Trim(Txt_Fin.Text) & "'")
rs.MoveFirst

If rs.RecordCount Then
        
If rs!fecha_pago = "" Or IsNull(rs!fecha_pago) Then
    fechatxt = ""
Else
    fechatxt = rs!fecha_pago
End If
        
    For I = 1 To rs.RecordCount
        Set oPrint = New clsPrintFile
        Close #1
        Open "c:\BOLETA.txt" For Output As #1
    
        ilin = 0
        Plin Chr(15)
        Plin rs!raz_social
        Plin " "
        Plin " "
        Plin "                                                      LIQUIDACION DE LA PARTICIPACION                                                      "
        Plin "                                                    EN LAS UTILIDADES - EJERCICIO - " & rs!Ano
        Plin " "
        Plin " "
        Plin rs!raz_social & " empresa industrial con RUC No " & rs!num_ruc & ", en cumplimiento de lo dispuesto en el Decreto Legislativo"
        Plin " "
        Plin "No 892 articulo No 7, y articulo 16 del Decreto Supremo  009-98 TR hace entrega de la siguiente liquidacion, al trabajador: Codigo " & rs!cod_trabajador
        Plin " "
        Plin rs!empleado
        Plin " "
        Plin " "
        Plin "1.- Renta Neta del Ejecicio- antes del Impuesto                                                        S/.      " & LPad(Format(Trim(rs!Imp_Utilidad_Soles), "###,##0.00"), 15)
        Plin " "
        Plin "2.- Participacion a distribuir 10% Renta Neta                                                                   " & LPad(Format(Trim(rs!renta_neta), "###,##0.00"), 15)
        Plin " "
        Plin "3.- Dias efectivos y realmente laborados por todos los trabajadores año " & rs!Ano & "                                    " & LPad(Format(Trim(rs!tot_dias_efec), "###,##0"), 15)
        Plin " "
        Plin "4.- Dias efectivos y realmente laborados por el trabajador año " & rs!Ano & "                                             " & LPad(Format(Trim(rs!num_dias_efectivos_trabajador), "###,##0"), 15)
        
        Plin " "
        Plin "5.- Remuneraciones percibidas por todos los trabajadores año " & rs!Ano & "                                               " & LPad(Format(Trim(rs!Imp_Total_Remuneraciones_Percibidas), "###,##0.00"), 15)
        Plin " "
        Plin "6.- Remuneraciones percibidas por el trabajador año " & rs!Ano & "                                                        " & LPad(Format(Trim(rs!imp_remuneraciones), "###,##0.00"), 15)
        Plin " "
        Plin " "
        Plin "                                                      LIQUIDACION DE LA PARTICIPACION                                                      "
        Plin " "
        Plin " "
        Plin "1.- Por " & LPad(Trim(rs!num_dias_efectivos_trabajador), 3) & " dias laborados por el trabajador                                                           S/.      " & LPad(Format(Trim(rs!por_dias_efectivos_trabajados), "###,##0.00"), 15)
        Plin " "
        Plin "2.- Por S/." & RPad(Format(Trim(rs!imp_remuneraciones), "###,##0.00"), 11) & " percibidos por el trabajador                                                             " & LPad(Format(Trim(rs!por_remuneraciones_percibidas), "###,##0.00"), 15)
        Plin " "
        'Plin "3.- Interes Moratorio                                                                                                      0.00"
        Plin "3.- Interes Moratorio                                                                                  S/.      " & LPad(Format(Trim(rs!Imp_Interes_Moratorio), "###,##0.00"), 15)
        Plin "                                                                                                                     ________________"
        Plin ""
        
        Plin "    TOTAL A PAGAR                                                                                      S/.      " & LPad(Format(Trim(rs!total), "###,##0.00"), 15)
        Plin " "
        If SANO <> "2006" Then
            Plin "4.- RETENCIONES "
            Plin " "
        End If
        Plin "Pago a cuenta realizado según hoja Liquidacion de Utilidad Abril 2007                                  S/.      " & LPad(Format(Trim(rs!Imp_Pago_a_Cuenta), "###,##0.00"), 15)
        Plin " "
        Plin "Saldo Pagado el " & RPad(fechatxt, 25) & "                                                              S/.      " & LPad(Format((rs!total - rs!Imp_Pago_a_Cuenta), "###,##0.00"), 15)
'        Plin "    TOTAL A PAGAR                                                                                      S/.      " & LPad(Format(Trim(rs!total), "###,##0.00"), 15)
'        Plin " "
'        Plin "4.- RETENCIONES "
'        Plin " "
'        Plin "5.- Neto a Pagar                                                                                       S/.      " & LPad(Format(Trim(rs!total), "###,##0.00"), 15)
        Plin "                                                                                                                     ________________"
        Plin "                                                                                                                     ________________ "
        Plin " "
        Plin " "
        Plin "  Remanente generador por el trabajador                               " ' & fechatxt
        Plin "  S./ 0.00 "
       Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(rs!Tip_Trabajador) & rs!cod_trabajador)

            ContaFilas_Boleta = ContaFilas_Boleta + 1
            vcod_trabajador = UCase(rs!Tip_Trabajador) & rs!cod_trabajador


            rs.MoveNext

            If rs.EOF Then
                Exit Do
            End If
            If vcod_trabajador = UCase(rs!Tip_Trabajador) & rs!cod_trabajador Then
                I = I + 1
            End If
        Loop
        
        For Aux = ilin To (vNumFilas_Boleta - 4)
            Plin " "
        Next
        Plin " "
        Plin " "
        Plin " "
        Plin " "
        Plin " "
        Plin "                                  -----------------------------                ----------------------------         "
        Plin "                                         Por la Empresa                                El Trabajador"
        Plin " "
        Plin " "
        Plin " "
        Plin " "
        Plin "                                                                               " & "Lima, " & fechatxt
       
        'Plin Chr(12)
        If ilin > vNumFilas_Boleta Then
            Plin Chr(12)
            Tipo_Impresion = False
        Else
            If Tipo_Impresion = False Then
                For Aux = ilin To (vNumFilas_Boleta - 1)
                    Plin " "
                Next
                Tipo_Impresion = True
            Else
                Plin Chr(12)
                Tipo_Impresion = False
            End If
        End If
        
        Close #1
        

    EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")

    oPrint.SendPrint "c:\BOLETA1.txt"
    
    Set oPrint = Nothing


        ContaFilas_Boleta = 20
        vcod_trabajador = ""
        NetoaPagar = 0
                If rs.EOF Then
            Exit For
        End If
    Next
        Open "c:\BOLETA.txt" For Output As #1
        Plin " "
        Close #1

        Open "c:\BOLETA1.txt" For Output As #1
        Plin " "
        Close #1

End If
End Sub

Sub data_boleta()
Dim I As Long
Dim vTrabajador As String
Dim NetoaPagar As Double
Dim rs As New ADODB.Recordset
Dim fechatxt As String
fechatxt = ""



NetoaPagar = 0
Tipo_Impresion = False
vcod_trabajador = ""

Set rs = GetRecordset(cCONNECT, "RH_Utilidades_Detalle '" & scod_Fabrica & "','" & SANO & "','" & sTipo & "','" & Trim(TxtTip_Trabajador.Text) & "','" & Trim(TxtCod_Trabajador.Text) & "','" & Trim(Txt_Inicio.Text) & "','" & Trim(Txt_Fin.Text) & "'")
rs.MoveFirst

If rs.RecordCount Then
        
If rs!fecha_pago = " " Or IsNull(rs!fecha_pago) Then
    fechatxt = ""
Else
    fechatxt = rs!fecha_pago
End If
        
    For I = 1 To rs.RecordCount
        Set oPrint = New clsPrintFile
        Close #1
        Open "c:\BOLETA.txt" For Output As #1
    
        ilin = 0
        Plin Chr(15)
        Plin rs!raz_social
        Plin " "
        Plin " "
        Plin "                                                      LIQUIDACION DE LA PARTICIPACION                                                      "
        Plin "                                                    EN LAS UTILIDADES - EJERCICIO - " & rs!Ano
        Plin " "
        Plin " "
        Plin rs!raz_social & " empresa industrial con RUC No " & rs!num_ruc & ", en cumplimiento de lo dispuesto en el Decreto Legislativo"
        Plin " "
        Plin "No 892 articulo No 7, y articulo 16 del Decreto Supremo  009-98 TR hace entrega de la siguiente liquidacion, al trabajador: Codigo " & rs!cod_trabajador
        Plin " "
        Plin rs!empleado
        Plin " "
        Plin " "
        Plin "1.- Renta Neta del Ejecicio- antes del Impuesto                                                        S/.      " & LPad(Format(Trim(rs!Imp_Utilidad_Soles), "###,##0.00"), 15)
        Plin " "
        Plin "2.- Participacion a distribuir  5% Renta Neta                                                                   " & LPad(Format(Trim(rs!renta_neta), "###,##0.00"), 15)
        Plin " "
        Plin "3.- Dias efectivos y realmente laborados por todos los trabajadores año " & rs!Ano & "                                    " & LPad(Format(Trim(rs!tot_dias_efec), "###,##0"), 15)
        Plin " "
        Plin "4.- Dias efectivos y realmente laborados por el trabajador año " & rs!Ano & "                                             " & LPad(Format(Trim(rs!num_dias_efectivos_trabajador), "###,##0"), 15)
        
        Plin " "
        Plin "5.- Remuneraciones percibidas por todos los trabajadores año " & rs!Ano & "                                               " & LPad(Format(Trim(rs!Imp_Total_Remuneraciones_Percibidas), "###,##0.00"), 15)
        Plin " "
        Plin "6.- Remuneraciones percibidas por el trabajador año " & rs!Ano & "                                                        " & LPad(Format(Trim(rs!imp_remuneraciones), "###,##0.00"), 15)
        Plin " "
        Plin " "
        Plin "                                                      LIQUIDACION DE LA PARTICIPACION                                                      "
        Plin " "
        Plin " "
        Plin "1.- Por " & LPad(Trim(rs!num_dias_efectivos_trabajador), 3) & " dias laborados por el trabajador                                                           S/.      " & LPad(Format(Trim(rs!por_dias_efectivos_trabajados), "###,##0.00"), 15)
        Plin " "
        Plin "2.- Por S/." & RPad(Format(Trim(rs!imp_remuneraciones), "###,##0.00"), 11) & " percibidos por el trabajador                                                             " & LPad(Format(Trim(rs!por_remuneraciones_percibidas), "###,##0.00"), 15)
        Plin " "
        'Plin "3.- Interes Moratorio                                                                                                      0.00"
        Plin "3.- Interes Moratorio                                                                                  S/.      " & LPad(Format(Trim(rs!Imp_Interes_Moratorio), "###,##0.00"), 15)
        Plin "                                                                                                                     ________________"
        Plin ""
        
        Plin "    TOTAL A PAGAR                                                                                      S/.      " & LPad(Format(Trim(rs!total), "###,##0.00"), 15)
        Plin " "
        If SANO <> "2006" Then Plin ""
        Plin ""
        
        Plin ""
'If ano <> 2006 Pintar linea retenciones
'
'Pago a cuenta realizado según hoja Liquidacion de Utilidad Abril 2007            90.00
'
'Saldo Pagado el 23 de Junio del 2008                                                          10.00

        
        
        'Plin "    TOTAL A PAGAR                                                                                      S/.      " & LPad(Format(Trim(rs!total), "###,##0.00"), 15)
        'Plin " "
        'Plin "4.- RETENCIONES "
        'Plin " "
        'Plin "5.- Neto a Pagar                                                                                       S/.      " & LPad(Format(Trim(rs!total), "###,##0.00"), 15)
        Plin "                                                                                                                     ________________"
        Plin "                                                                                                                     ________________ "
        Plin " "
        Plin " "
        Plin "   "
        Plin "  "
       Do While (vcod_trabajador = "" Or vcod_trabajador = UCase(rs!Tip_Trabajador) & rs!cod_trabajador)

            ContaFilas_Boleta = ContaFilas_Boleta + 1
            vcod_trabajador = UCase(rs!Tip_Trabajador) & rs!cod_trabajador


            rs.MoveNext

            If rs.EOF Then
                Exit Do
            End If
            If vcod_trabajador = UCase(rs!Tip_Trabajador) & rs!cod_trabajador Then
                I = I + 1
            End If
        Loop
        
        For Aux = ilin To (vNumFilas_Boleta - 4)
            Plin " "
        Next
        Plin " "
        Plin " "
        Plin " "
        Plin " "
        Plin " "
        Plin "                                  -----------------------------                ----------------------------         "
        Plin "                                         Por la Empresa                                El Trabajador"
        Plin " "
        Plin " "
        Plin " "
        Plin " "
        Plin "                                                                               " & "Lima, " & fechatxt
        'Plin Chr(12)
        If ilin > vNumFilas_Boleta Then
            Plin Chr(12)
            Tipo_Impresion = False
        Else
            If Tipo_Impresion = False Then
                For Aux = ilin To (vNumFilas_Boleta - 1)
                    Plin " "
                Next
                Tipo_Impresion = True
            Else
                Plin Chr(12)
                Tipo_Impresion = False
            End If
        End If
        
        Close #1
        

        oPrint.SendPrint "c:\BOLETA.txt"
        Set oPrint = Nothing

        ContaFilas_Boleta = 20
        vcod_trabajador = ""
        NetoaPagar = 0
        If rs.EOF Then
            Exit For
        End If
    Next




'    EjecBatch (vRuta & "\ChangeEncode.exe -//-c:\boleta.txt-//-c:\boleta1.txt-//-windows-1252-//-ibm850-//-")
'
'    oPrint.SendPrint "c:\BOLETA1.txt"
'    Set oPrint = Nothing
'
'
'        ContaFilas_Boleta = 20
'        vcod_Trabajador = ""
'        NetoaPagar = 0
'                If Rs.EOF Then
'            Exit For
'        End If
'    Next
'        Open "c:\BOLETA.txt" For Output As #1
'        Plin " "
'        Close #1
'
'        Open "c:\BOLETA1.txt" For Output As #1
'        Plin " "
'        Close #1

End If
End Sub

Sub Mostrar()
Dim strSQL As String
On Error GoTo Fin

 
strSQL = "RH_Utilidades_Detalle '" & scod_Fabrica & "','" & SANO & "','" & sTipo & "','" & Trim(TxtTip_Trabajador.Text) & "','" & Trim(TxtCod_Trabajador.Text) & "','" & Trim(Txt_Inicio.Text) & "','" & Trim(Txt_Fin.Text) & "','" & Trim(Txt_Centro.Text) & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
Exit Sub

GridEX1.Columns("Cod_fabrica").Width = 0
GridEX1.Columns("Cod_fabrica").Caption = "CodFábrica"
GridEX1.Columns("Cod_fabrica").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("Ano").Width = 0
GridEX1.Columns("Ano").Caption = "Año"
GridEX1.Columns("Ano").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("tip_trabajador").Width = 600
GridEX1.Columns("tip_trabajador").Caption = "tipTrabajador"
GridEX1.Columns("tip_trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("cod_trabajador").Width = 900
GridEX1.Columns("cod_trabajador").Caption = "codTrabajador"
GridEX1.Columns("cod_trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("empleado").Width = 1600
GridEX1.Columns("empleado").Caption = "Empleado"
GridEX1.Columns("empleado").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("total").Width = 1600
GridEX1.Columns("total").Caption = "Imp Total Utilidades"
GridEX1.Columns("total").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("por_dias_efectivos_trabajados").Width = 1200
GridEX1.Columns("por_dias_efectivos_trabajados").Caption = "Por Dias Efectivos"
GridEX1.Columns("por_dias_efectivos_trabajados").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("por_remuneraciones_percibidas").Width = 1000
GridEX1.Columns("por_remuneraciones_percibidas").Caption = "Por Remuneracion Percibida"
GridEX1.Columns("por_remuneraciones_percibidas").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("num_dias_efectivos_trabajador").Width = 1200
GridEX1.Columns("num_dias_efectivos_trabajador").Caption = "Num Dias Efectivos"
GridEX1.Columns("num_dias_efectivos_trabajador").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("imp_remuneraciones").Width = 1000
GridEX1.Columns("imp_remuneraciones").Caption = "Imp Remuneraciones"
GridEX1.Columns("imp_remuneraciones").HeaderAlignment = jgexAlignCenter
        
GridEX1.Columns("num_dias_faltas").Width = 1300
GridEX1.Columns("num_dias_faltas").Caption = "Num Dias Faltas"
GridEX1.Columns("num_dias_faltas").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("num_dias_subsidios").Width = 1300
GridEX1.Columns("num_dias_subsidios").Caption = "Num Dias Subsidios"
GridEX1.Columns("num_dias_subsidios").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("num_dias_desc_medico").Width = 1300
GridEX1.Columns("num_dias_desc_medico").Caption = "Num Dias Desc Medico"
GridEX1.Columns("num_dias_desc_medico").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("num_dias_vacaciones").Width = 1300
GridEX1.Columns("num_dias_vacaciones").Caption = "Num Dias Vacaciones"
GridEX1.Columns("num_dias_vacaciones").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("num_dias_vacaciones").Width = 1300
GridEX1.Columns("num_dias_vacaciones").Caption = "Num Dias Vacaciones"
GridEX1.Columns("num_dias_vacaciones").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("renta_neta").Width = 0
GridEX1.Columns("renta_neta").Caption = "renta_neta"
GridEX1.Columns("renta_neta").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("tot_dias_efec").Width = 0
GridEX1.Columns("tot_dias_efec").Caption = "tot_dias_efec"
GridEX1.Columns("tot_dias_efec").HeaderAlignment = jgexAlignCenter
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar La Cuota De Este Trabajador"
    
    If MsgBox("Eliminar Esta Cuota Del Trabajador ", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Prestamo_Personal_Detalle 'D','" & scod_Fabrica & "','" & sTipo_Trabajador & "','" & sCod_Trabajador & "','" & ssec & "','" & GridEX1.Value(GridEX1.Columns("Cuota").Index) & "','','','','" & GridEX1.Value(GridEX1.Columns("Monto").Index) & _
    "','',''"
 
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub


Private Sub Opt_Rango_Click()
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Txt_Inicio = ""
Txt_Fin = ""
sTipo = "2"
Txt_Inicio.SetFocus
End Sub

Private Sub Opt_Todos_Click()
sTipo = "3"
End Sub

Private Sub Opt_Trabajador_Click()
sTipo = "1"
TxtCod_Trabajador.SetFocus
End Sub

Private Sub OPTACTIVOS_Click()
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Txt_Inicio = ""
Txt_Fin = ""
sTipo = "5"
FunctButt2.SetFocus
End Sub

Private Sub OPTCC_Click()
TxtCod_Trabajador = ""
TxtNom_Trabajador = ""
Txt_Inicio = ""
Txt_Fin = ""
sTipo = "4"
Txt_Centro.SetFocus
End Sub

Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    If Txt_Centro.Text = "" Then
        BuscaCosto 2
    End If
    FunctButt2.SetFocus
End If
End Sub


Public Sub BuscaCosto(opcion As String)
Dim rstAux As ADODB.Recordset
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    'strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "'"
      strSQL = "Rh_Muestra_CentroCosto '" & opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & scod_Fabrica & "'"

    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oPARENT = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 1000
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Centro = Trim(rstAux!cod_Cencost)
            Txt_Centro.Tag = Trim(rstAux!cod_Cencost)
            Txt_Descosto = Trim(rstAux!Descripcion)
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Centro De costo (" & opcion & ")"
End Sub


Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
    FunctButt1.SetFocus
End If
End Sub
Private Sub Txt_Fin_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_Fin = Format(Txt_Fin, "0000")
    FunctButt2.SetFocus
End If
End Sub

Private Sub Txt_Inicio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Txt_Inicio = Format(Txt_Inicio, "0000")
    Txt_Fin.SetFocus
End If
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(2)
    FunctButt2.SetFocus
End If

End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & TxtTip_Trabajador.Text & "' and cod_FABRICA = '" & scod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & TxtTip_Trabajador.Text & "%' and cod_trabajador like '%" & TxtCod_Trabajador.Text & "%' and cod_FABRICA = '" & scod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(TxtNom_Trabajador.Text) & "%' and cod_FABRICA = '" & scod_Fabrica & "' and tip_trabajador='" & TxtTip_Trabajador & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.gexLista.Columns("Tipo").Width = 600
oTipo.gexLista.Columns("Codigo").Width = 1000
oTipo.gexLista.Columns("nombre").Width = 5000

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Tipo").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("codigo").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
End If

Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(3)
    FunctButt2.SetFocus
End If
End Sub
