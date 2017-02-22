VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmDatosAdicionales 
   Caption         =   "Datos Adicionales"
   ClientHeight    =   3735
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9180
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3735
   ScaleWidth      =   9180
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   3045
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   5371
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmDatosAdicionales.frx":0000
      Column(2)       =   "frmDatosAdicionales.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDatosAdicionales.frx":016C
      FormatStyle(2)  =   "frmDatosAdicionales.frx":02A4
      FormatStyle(3)  =   "frmDatosAdicionales.frx":0354
      FormatStyle(4)  =   "frmDatosAdicionales.frx":0408
      FormatStyle(5)  =   "frmDatosAdicionales.frx":04E0
      FormatStyle(6)  =   "frmDatosAdicionales.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmDatosAdicionales.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   2160
      TabIndex        =   1
      Top             =   3120
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frmDatosAdicionales.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmDatosAdicionales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Pfabrica, Ptiptra, Pcodtra As String

Public Sub CargaDatos()

On Error GoTo Fin

strSQL = "RH_MAN_TG_OPERARIO_PERIODOS 'V','" & Pfabrica & "','" & Ptiptra & "','" & Pcodtra & "','','',null,null,'','','S','" & vusu & "','" & ComputerName & "'"


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("tipo_registro_periodo").Caption = "Tipo Registro"
GridEX1.Columns("descripcion").Caption = "Descripción Registro"
GridEX1.Columns("indicador_registro_periodo").Caption = "Indicador Código"
GridEX1.Columns("des_indicador_registro").Caption = "Indicador Descripción"
GridEX1.Columns("fec_inicio").Caption = "Fecha Inicio"
GridEX1.Columns("fec_final").Caption = "Fecha Fin"
GridEX1.Columns("cod_eps").Caption = "EPS Código"
GridEX1.Columns("des_eps").Caption = "EPS Descripción"
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Form_Load()
CargaDatos
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo Salvar_DatosErr
        Dim Fecini As Date
        Dim Fecfin As Date
        Dim fec As Integer
        If GridEX1.Value(GridEX1.Columns("fec_inicio").Index) <> "" Then
            Fecini = GridEX1.Value(GridEX1.Columns("fec_inicio").Index)
        Else
            Fecini = Date
        End If
        If GridEX1.Value(GridEX1.Columns("fec_final").Index) <> "" Then
                Fecfin = GridEX1.Value(GridEX1.Columns("fec_final").Index)
                If GridEX1.Value(GridEX1.Columns("fec_final").Index) = Date Then
                    fec = 1
                Else
                    fec = 2
                End If
        Else
                Fecfin = Date
                fec = 0
        End If

    Select Case ActionName
        
        Case "ADICIONAR"
            With frmDatosAdicionalesMant
                .Paccion = "I"
                .Pfabrica2 = Pfabrica
                .Ptiptra2 = Ptiptra
                .Pcodtra2 = Pcodtra
                .Caption = "Adicionar Datos para " & Ptiptra & "-" & Pcodtra
                .DTPicker1.Value = Date
                .DTPicker2.Value = Date
                .DTPicker2.Value = Null
                .Show 1
            End With
            
        Case "MODIFICAR"
            Dim FLG_PRIMER_REG As String
            FLG_PRIMER_REG = DevuelveCampo("SELECT DBO.TG_ES_PRIMER_REGISTRO_TIPO_PERIODO('" & Pfabrica & "','" & Ptiptra & "','" & Pcodtra & "','" & GridEX1.Value(GridEX1.Columns("tipo_registro_periodo").Index) & "')", cCONNECT)
                                    
            With frmDatosAdicionalesMant
                                    
                .Paccion = "U"
                .Pfabrica2 = Pfabrica
                .Ptiptra2 = Ptiptra
                .Pcodtra2 = Pcodtra
                .txtTipRegistro.Text = GridEX1.Value(GridEX1.Columns("tipo_registro_periodo").Index)
                .txtTipRegistro.Enabled = False
                .txtDesRegistro.Enabled = False
                .txtDesRegistro.Text = GridEX1.Value(GridEX1.Columns("descripcion").Index)
                .txtCodIndicador.Text = GridEX1.Value(GridEX1.Columns("indicador_registro_periodo").Index)
                .txtCodIndicador.Enabled = False
                .txtDesIndicador.Enabled = False
                .txtDesIndicador.Text = GridEX1.Value(GridEX1.Columns("des_indicador_registro").Index)
                If GridEX1.Value(GridEX1.Columns("tipo_registro_periodo").Index) = 4 Then
                    .AFP_Visible
                    .txtAFP_Cod.Text = GridEX1.Value(GridEX1.Columns("cod_afp").Index)
                    .txtAFP_Des.Text = Trim(DevuelveCampo("select descripcion from rh_afp_personal where cod_afp='" & GridEX1.Value(GridEX1.Columns("cod_afp").Index) & "'", cCONNECT))
                    .txtAFP_Cod.Enabled = False
                    .txtAFP_Des.Enabled = False
                End If
                .txtCodEps.Text = Trim(GridEX1.Value(GridEX1.Columns("cod_eps").Index))
                .txtCodEps.Enabled = False
                .txtDesEps.Enabled = False
                .txtDesEps.Text = Trim(GridEX1.Value(GridEX1.Columns("des_eps").Index))
                .DTPicker1.Value = Fecini
                .DTPicker1.Enabled = False
                
                If fec = 0 Then
                    .DTPicker2.Value = Date
                    .DTPicker2.Value = Null
                Else
                    .DTPicker2.Value = Fecfin
                End If
                .Caption = "Modificar Datos para " & Ptiptra & "-" & Pcodtra
                
                
                If FLG_PRIMER_REG = "S" Then
                    .txtCodIndicador.Enabled = True
                    .txtDesIndicador.Enabled = True
                End If
                
                .Show 1
            End With
        Case "ELIMINAR"
            If MsgBox("Desea Eliminar el registro", vbYesNo, "Mensaje del Sistema") = vbYes Then
                ExecuteCommandSQL cCONNECT, "RH_MAN_TG_OPERARIO_PERIODOS 'D','" & Pfabrica & "','" & Ptiptra & "','" & Pcodtra & "','" & Trim(GridEX1.Value(GridEX1.Columns("tipo_registro_periodo").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("indicador_registro_periodo").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("fec_inicio").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("fec_final").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("cod_eps").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("cod_AFP").Index)) & "','S','" & vusu & "','" & ComputerName & "'"
                
                Screen.MousePointer = vbDefault
                MsgBox "El registro fue eliminado.", vbInformation, "Mensaje"
                CargaDatos
            End If
        Case "SALIR"
            Unload Me
    End Select
    Exit Sub
Salvar_DatosErr:
Screen.MousePointer = vbDefault
ErrorHandler Err, "Datos Adicionales"
End Sub

