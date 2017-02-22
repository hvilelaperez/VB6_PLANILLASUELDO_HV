VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmReporte_ResumenSubsidios 
   Caption         =   "Resumen de Remuneraciones"
   ClientHeight    =   3045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6180
   LinkTopic       =   "Form1"
   ScaleHeight     =   3045
   ScaleWidth      =   6180
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Rango de Fechas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2325
      Left            =   435
      TabIndex        =   0
      Top             =   120
      Width           =   5175
      Begin VB.CheckBox ChkResu_Subsidio 
         Caption         =   "Mostrar Conceptos Resu Subsidio"
         Height          =   252
         Left            =   180
         TabIndex        =   10
         Top             =   1200
         Width           =   3015
      End
      Begin VB.TextBox Text2 
         Height          =   285
         Left            =   3675
         TabIndex        =   8
         Top             =   720
         Width           =   825
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   3690
         TabIndex        =   7
         Top             =   330
         Width           =   780
      End
      Begin MSComCtl2.DTPicker DTPInicial 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "mm-yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   0
         EndProperty
         Height          =   300
         Left            =   1125
         TabIndex        =   3
         Top             =   315
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   " yyyy"
         Format          =   108658691
         CurrentDate     =   38838
      End
      Begin MSComCtl2.DTPicker DTPFinal 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "mm-yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   0
         EndProperty
         Height          =   300
         Left            =   1125
         TabIndex        =   4
         Top             =   720
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         CustomFormat    =   " yyyy"
         Format          =   108658691
         CurrentDate     =   38838
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   1560
         TabIndex        =   9
         Top             =   1680
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmReporte_ResumenSubsidios.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         Caption         =   "Periodo Final:"
         Height          =   225
         Left            =   2505
         TabIndex        =   6
         Top             =   735
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Periodo Inicial:"
         Height          =   345
         Left            =   2505
         TabIndex        =   5
         Top             =   375
         Width           =   1125
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año Inicial:"
         Height          =   195
         Left            =   165
         TabIndex        =   2
         Top             =   375
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año Final:"
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   750
         Width           =   705
      End
   End
End
Attribute VB_Name = "frmReporte_ResumenSubsidios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public cod_fabrica As String
Public tipo_trabajador As String
Public cod_trabajador As String
Public fecha_ingreso As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
        Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub


Sub Reporte()
Dim oo As Object, sRuta As String
On Error GoTo AceptarErr

Screen.MousePointer = 11

If MsgBox("Imprimir utilizando Microsoft Excel?", vbQuestion + vbYesNo, "Imprimir Datos Empleados") = vbYes Then
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptResumenSubsidios.xlt"
    oo.Visible = True
    'oo.Run "Reporte", cCONNECT, "tj_muestra_rollos_calidades_3_4_por_rango_de_fechas '" & Format(DTPInicio.Value, "dd/mm/yyyy") & "','" & Format(DTPFin.Value, "dd/mm/yyyy") & "'", Format(DTPInicio.Value, "dd/mm/yyyy") & "," & Format(DTPFin.Value, "dd/mm/yyyy")
    oo.Run "Reporte", cCONNECT, "RH_MUESTRA_INGRESOS_TRABAJADOR '" & cod_fabrica & "','" & tipo_trabajador & "','" & cod_trabajador & "','" & Year(DTPInicial.Value) & "','" & StrZero(Text1.Text, 2) & "' ,'" & Year(DTPFinal.Value) & "','" & StrZero(Text2.Text, 2) & "','" & IIf(Me.ChkResu_Subsidio, "S", "") & "'", DTPInicial.Value, DTPFinal.Value, Text1.Text, Text2.Text
Else
    sRuta = vRuta & "\RptResumenSubsidios.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = sRuta
    oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    'oo.Run "Reporte", cCONNECT, "tj_muestra_rollos_calidades_3_4_por_rango_de_fechas '" & Format(DTPInicio.Value, "dd/mm/yyyy") & "','" & Format(DTPFin.Value, "dd/mm/yyyy") & "'", Format(DTPInicio.Value, "dd/mm/yyyy") & "," & Format(DTPFin.Value, "dd/mm/yyyy")
    oo.Run cCONNECT, "RH_MUESTRA_INGRESOS_TRABAJADOR '" & cod_fabrica & "','" & tipo_trabajador & _
           "','" & cod_trabajador & "','" & Year(DTPInicial.Value) & "','" & StrZero(Text1.Text, 2) & _
           "' ,'" & Year(DTPFinal.Value) & "','" & StrZero(Text2.Text, 2) & "','" & IIf(Me.ChkResu_Subsidio, "S", "") & "'", DTPInicial.Value, _
           DTPFinal.Value, Text1.Text, Text2.Text
End If
Screen.MousePointer = 0

Set oo = Nothing

Exit Sub
AceptarErr:
    MsgBox Err.Description, vbCritical
    Screen.MousePointer = 0
End Sub



Private Sub Text1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    Text2.SetFocus
End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    FunctButt1.SetFocus
End If

End Sub
