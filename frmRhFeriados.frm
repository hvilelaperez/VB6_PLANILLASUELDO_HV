VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRhFeriados 
   Caption         =   "Feriados"
   ClientHeight    =   3924
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   8604
   LinkTopic       =   "Form1"
   ScaleHeight     =   3924
   ScaleWidth      =   8604
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3852
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   6972
      Begin VB.Frame fraFeriado 
         Caption         =   "Feriado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2172
         Left            =   240
         TabIndex        =   3
         Top             =   1080
         Width           =   6492
         Begin VB.Frame Frame3 
            Height          =   1212
            Left            =   120
            TabIndex        =   4
            Top             =   240
            Width           =   6252
            Begin VB.TextBox txtObservacion 
               Height          =   288
               Left            =   1320
               MaxLength       =   100
               TabIndex        =   9
               Top             =   670
               Width           =   4812
            End
            Begin MSComCtl2.DTPicker dtpFeriado 
               Height          =   276
               Left            =   1320
               TabIndex        =   6
               Top             =   300
               Width           =   1212
               _ExtentX        =   2138
               _ExtentY        =   487
               _Version        =   393216
               Format          =   56426497
               CurrentDate     =   39430
            End
            Begin VB.Label Label2 
               Caption         =   "Observacion  :"
               Height          =   252
               Left            =   120
               TabIndex        =   8
               Top             =   720
               Width           =   1452
            End
            Begin VB.Label Label1 
               Caption         =   "Dia Feriado"
               Height          =   252
               Left            =   120
               TabIndex        =   7
               Top             =   360
               Width           =   1332
            End
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   516
            Left            =   2040
            TabIndex        =   5
            Top             =   1560
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   910
            Custom          =   $"frmRhFeriados.frx":0000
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
         Height          =   3492
         Left            =   72
         TabIndex        =   2
         Top             =   192
         Width           =   6732
         _ExtentX        =   11875
         _ExtentY        =   6160
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   288
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmRhFeriados.frx":0093
         Column(2)       =   "frmRhFeriados.frx":015B
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmRhFeriados.frx":01FF
         FormatStyle(2)  =   "frmRhFeriados.frx":0337
         FormatStyle(3)  =   "frmRhFeriados.frx":03E7
         FormatStyle(4)  =   "frmRhFeriados.frx":049B
         FormatStyle(5)  =   "frmRhFeriados.frx":0573
         FormatStyle(6)  =   "frmRhFeriados.frx":062B
         ImageCount      =   0
         PrinterProperties=   "frmRhFeriados.frx":070B
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2316
      Left            =   7200
      TabIndex        =   0
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4085
      Custom          =   $"frmRhFeriados.frx":08E3
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRhFeriados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Saccion As String
Dim strSQL  As String

Private Sub dtpFeriado_CloseUp()
    Me.txtObservacion.SetFocus
End Sub
Private Sub dtpFeriado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Me.txtObservacion.SetFocus
        SelectionText Me.txtObservacion
    End If
End Sub


Private Sub Form_Load()
    mostrar
    Me.fraFeriado.Visible = False
End Sub


Public Sub mostrar()

On Error GoTo Fin

strSQL = "Rh_Feriados"


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.Columns(2).Width = 4700

        
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim Clave As String
Dim fnuevo As Boolean
Select Case ActionName
    Case "ADICIONAR"
        Saccion = "I"
        Me.fraFeriado.Visible = True
        Me.txtObservacion = ""
        Me.dtpFeriado.SetFocus
    Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
        Me.dtpFeriado.Value = GridEX1.Value(GridEX1.Columns("Dia").Index)
        Me.txtObservacion = GridEX1.Value(GridEX1.Columns("Observacion").Index)
        Me.fraFeriado.Visible = True
        Saccion = "M"
        Me.dtpFeriado.SetFocus
    Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
        On Error GoTo hand
         strSQL = "rh_UpDFeriados '" & "D" & "','" & _
                GridEX1.Value(GridEX1.Columns("Dia").Index) & "','" & _
                "" & "'"
         Call ExecuteSQL(cCONNECT, strSQL)
         MsgBox "Los Datos Fueron Procesados con Exito", vbOKOnly, "Elimina Feriado"
         mostrar
         Exit Sub
hand:
            ErrorHandler Err, "Elimnar Feriado"
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim Clave As String
Dim fnuevo As Boolean

Select Case ActionName
Case "GRABAR"
        Grabar
        
        If Saccion = "M" Then Clave = GridEX1.Value(GridEX1.Columns("Dia").Index)
        mostrar
        If Saccion = "M" Then fnuevo = GridEX1.Find(GridEX1.Columns("Dia").Index, jgexGreaterThanOrEqualTo, Clave)
                
                
        Me.fraFeriado.Visible = False
Case "CANCELAR"
        Me.fraFeriado.Visible = False
End Select
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.FunctButt2.SetFocus
    End If
End Sub


Sub Grabar()
Dim sql As String
On Error GoTo hand


 sql = "rh_UpDFeriados '" & Saccion & "','" & _
        Me.dtpFeriado & "','" & _
        Me.txtObservacion & "'"
        
 Call ExecuteSQL(cCONNECT, sql)
 
Exit Sub
hand:
    ErrorHandler Err, "Grabar Feriado"
End Sub

