VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_Consulta_Conceptos_Extra 
   Caption         =   "Boleta De Pago"
   ClientHeight    =   8520
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12720
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8520
   ScaleWidth      =   12720
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Ingresos"
      Height          =   5775
      Left            =   30
      TabIndex        =   26
      Top             =   1140
      Width           =   4335
      Begin GridEX20.GridEX GridEX1 
         Height          =   5415
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   9551
         Version         =   "2.0"
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         UseEvenOddColor =   -1  'True
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Consulta_Conceptos_Extra.frx":0000
         Column(2)       =   "Frm_Consulta_Conceptos_Extra.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Consulta_Conceptos_Extra.frx":016C
         FormatStyle(2)  =   "Frm_Consulta_Conceptos_Extra.frx":02A4
         FormatStyle(3)  =   "Frm_Consulta_Conceptos_Extra.frx":0354
         FormatStyle(4)  =   "Frm_Consulta_Conceptos_Extra.frx":0408
         FormatStyle(5)  =   "Frm_Consulta_Conceptos_Extra.frx":04E0
         FormatStyle(6)  =   "Frm_Consulta_Conceptos_Extra.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Consulta_Conceptos_Extra.frx":0678
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Egresos"
      Height          =   5775
      Left            =   4470
      TabIndex        =   24
      Top             =   1140
      Width           =   4335
      Begin GridEX20.GridEX GridEX2 
         Height          =   5415
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   9551
         Version         =   "2.0"
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         UseEvenOddColor =   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Consulta_Conceptos_Extra.frx":0850
         Column(2)       =   "Frm_Consulta_Conceptos_Extra.frx":0918
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Consulta_Conceptos_Extra.frx":09BC
         FormatStyle(2)  =   "Frm_Consulta_Conceptos_Extra.frx":0AF4
         FormatStyle(3)  =   "Frm_Consulta_Conceptos_Extra.frx":0BA4
         FormatStyle(4)  =   "Frm_Consulta_Conceptos_Extra.frx":0C58
         FormatStyle(5)  =   "Frm_Consulta_Conceptos_Extra.frx":0D30
         FormatStyle(6)  =   "Frm_Consulta_Conceptos_Extra.frx":0DE8
         ImageCount      =   0
         PrinterProperties=   "Frm_Consulta_Conceptos_Extra.frx":0EC8
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Aportes Patrono"
      Height          =   5775
      Left            =   8910
      TabIndex        =   22
      Top             =   1140
      Width           =   3735
      Begin GridEX20.GridEX GridEX3 
         Height          =   5295
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   9340
         Version         =   "2.0"
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         UseEvenOddColor =   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Consulta_Conceptos_Extra.frx":10A0
         Column(2)       =   "Frm_Consulta_Conceptos_Extra.frx":1168
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Consulta_Conceptos_Extra.frx":120C
         FormatStyle(2)  =   "Frm_Consulta_Conceptos_Extra.frx":1344
         FormatStyle(3)  =   "Frm_Consulta_Conceptos_Extra.frx":13F4
         FormatStyle(4)  =   "Frm_Consulta_Conceptos_Extra.frx":14A8
         FormatStyle(5)  =   "Frm_Consulta_Conceptos_Extra.frx":1580
         FormatStyle(6)  =   "Frm_Consulta_Conceptos_Extra.frx":1638
         ImageCount      =   0
         PrinterProperties=   "Frm_Consulta_Conceptos_Extra.frx":1718
      End
   End
   Begin VB.Frame Frame4 
      Height          =   1095
      Left            =   30
      TabIndex        =   10
      Top             =   60
      Width           =   12615
      Begin VB.TextBox Txt_Codigo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         TabIndex        =   17
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox Txt_Trabajador 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         TabIndex        =   16
         Top             =   240
         Width           =   3375
      End
      Begin VB.TextBox Txt_CentroCosto 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         TabIndex        =   15
         Top             =   600
         Width           =   3375
      End
      Begin VB.TextBox Txt_Codigocosto 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         TabIndex        =   13
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox Txt_Clase_Planilla 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8040
         TabIndex        =   12
         Top             =   600
         Width           =   2055
      End
      Begin VB.TextBox Txt_Cod_Clase_Planilla 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7320
         TabIndex        =   11
         Top             =   600
         Width           =   735
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   7320
         TabIndex        =   14
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
         Format          =   107610113
         CurrentDate     =   38810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador"
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   240
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Centro De Costo"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   600
         Width           =   1170
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Ing"
         Height          =   195
         Left            =   6240
         TabIndex        =   19
         Top             =   240
         Width           =   720
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla"
         Height          =   195
         Left            =   6240
         TabIndex        =   18
         Top             =   600
         Width           =   930
      End
   End
   Begin VB.Frame Frame5 
      Height          =   975
      Left            =   30
      TabIndex        =   0
      Top             =   6900
      Width           =   12615
      Begin VB.TextBox Txt_Ingresos 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   3120
         TabIndex        =   4
         Text            =   "0.00"
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox Txt_Egresos 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   7560
         TabIndex        =   3
         Text            =   "0.0"
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox Txt_Patrono 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   11400
         TabIndex        =   2
         Text            =   "0.00"
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox Txt_Neto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   1
         EndProperty
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   3120
         TabIndex        =   1
         Text            =   "0.0"
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Total Ingresos"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1005
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Total Egresos"
         Height          =   195
         Left            =   4560
         TabIndex        =   7
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Total Aportes Patrono"
         Height          =   195
         Left            =   9000
         TabIndex        =   6
         Top             =   240
         Width           =   1545
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Neto Pagar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   6030
      TabIndex        =   9
      Top             =   7920
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_Consulta_Conceptos_Extra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Stip_planilla As String
Public Snum_corre_planilla As String
Public Stip_trabajador As String
Dim strSQL As String
Public scod_trabajador As String
Public scod_fabrica As String


Sub mostrar()
Dim strSQL As String
On Error GoTo Fin

 

strSQL = "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS_EXTRA '" & Stip_planilla & "','" & Snum_corre_planilla & "','" & scod_fabrica & "','" & Stip_trabajador & "','" & scod_trabajador & "','1'"
strSQL1 = "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS_EXTRA '" & Stip_planilla & "','" & Snum_corre_planilla & "','" & scod_fabrica & "','" & Stip_trabajador & "','" & scod_trabajador & "','2'"
strSql2 = "RH_MUESTRA_DETALLE_PLANILLA_CONCEPTOS_EXTRA '" & Stip_planilla & "','" & Snum_corre_planilla & "','" & scod_fabrica & "','" & Stip_trabajador & "','" & scod_trabajador & "','5'"


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL1, cCONNECT)
Set GridEX3.ADORecordset = CargarRecordSetDesconectado(strSql2, cCONNECT)

Txt_Ingresos = Format(GridEX1.Value(GridEX1.Columns("Total").Index), "#,##0.00")
Txt_Egresos = Format(GridEX2.Value(GridEX1.Columns("Total").Index), "#,##0.00")
Txt_Patrono = Format(GridEX3.Value(GridEX1.Columns("Total").Index), "#,##0.00")



Txt_Neto = Format(IIf(Txt_Ingresos = "", 0, Txt_Ingresos) - IIf(Txt_Egresos = "", 0, Txt_Egresos), "#,##0.00")



GridEX1.Columns("Tip_Planilla").Width = 0
GridEX1.Columns("Tip_Concepto").Width = 0
GridEX1.Columns("Cod_Concepto").Width = 0
GridEX1.Columns("Total").Width = 0

GridEX1.Columns("Concepto").Width = 500
GridEX1.Columns("Concepto").Caption = "Concepto"

GridEX1.Columns("Descripcion").Width = 1800
GridEX1.Columns("Descripcion").Caption = "Descripcion"

GridEX1.Columns("Importe").Width = 900
GridEX1.Columns("Importe").Caption = "Importe"
GridEX1.Columns("IMPORTE").Format = "###,##0.00"

GridEX1.Columns("Cantidad").Width = 700
GridEX1.Columns("Cantidad").Caption = "Cantidad"



GridEX2.Columns("Tip_Planilla").Width = 0
GridEX2.Columns("Tip_Concepto").Width = 0
GridEX2.Columns("Cod_Concepto").Width = 0
GridEX2.Columns("Total").Width = 0

GridEX2.Columns("Concepto").Width = 500
GridEX2.Columns("Concepto").Caption = "Concepto"

GridEX2.Columns("Descripcion").Width = 1800
GridEX2.Columns("Descripcion").Caption = "Descripcion"

GridEX2.Columns("Importe").Width = 900
GridEX2.Columns("Importe").Caption = "Importe"
GridEX2.Columns("IMPORTE").Format = "###,##0.00"

GridEX2.Columns("Cantidad").Width = 700
GridEX2.Columns("Cantidad").Caption = "Cantidad"


GridEX3.Columns("Tip_Planilla").Width = 0
GridEX3.Columns("Tip_Concepto").Width = 0
GridEX3.Columns("Cod_Concepto").Width = 0
GridEX3.Columns("Total").Width = 0

GridEX3.Columns("Concepto").Width = 500
GridEX3.Columns("Concepto").Caption = "Concepto"

GridEX3.Columns("Descripcion").Width = 1200
GridEX3.Columns("Descripcion").Caption = "Descripcion"

GridEX3.Columns("Importe").Width = 900
GridEX3.Columns("Importe").Caption = "Importe"

GridEX3.Columns("IMPORTE").Format = "###,##0.00"

GridEX3.Columns("Cantidad").Width = 700
GridEX3.Columns("Cantidad").Caption = "Cantidad"

    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "SALIR"
        Unload Me
End Select

End Sub

