VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmRptMuestraHorasExtrasArea 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Resumen de Horas Extras por Area"
   ClientHeight    =   2970
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6135
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   6135
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1905
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   5865
      Begin VB.TextBox Txt_Tipoplanilla 
         Height          =   285
         Left            =   1545
         TabIndex        =   5
         Top             =   615
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   2280
         TabIndex        =   4
         Top             =   615
         Width           =   2295
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2280
         TabIndex        =   3
         Top             =   270
         Width           =   2265
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1545
         MaxLength       =   3
         TabIndex        =   2
         Top             =   270
         Width           =   735
      End
      Begin MSComCtl2.DTPicker dtpIniAnoMes 
         Height          =   285
         Left            =   2280
         TabIndex        =   6
         Top             =   1080
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   104660995
         CurrentDate     =   37887
      End
      Begin MSComCtl2.DTPicker dtpFinAnoMes 
         Height          =   285
         Left            =   2265
         TabIndex        =   7
         Top             =   1440
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   104660995
         CurrentDate     =   37887
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Planilla"
         Height          =   195
         Left            =   250
         TabIndex        =   11
         Top             =   640
         Width           =   855
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica :"
         Height          =   195
         Left            =   255
         TabIndex        =   10
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Periodo Año-Mes Inicial"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   1665
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Periodo Año-Mes Final"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   1440
         Width           =   1590
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   0
      Top             =   2280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRptMuestraHorasExtrasArea.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   225
      Top             =   3210
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRptMuestraHorasExtrasArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim strSQL As String
    Public codigo As String, Descripcion As String, TipoAdd As String

Private Sub Form_Load()
    dtpIniAnoMes.Value = Date
    dtpFinAnoMes.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Call Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Txt_Tipoplanilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipoplanilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
    End If
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
    Dim iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    Select Case Opcion
        Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
        Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!Cod_Fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            Txt_Tipoplanilla.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Txt_Tipoplanilla.Text) & "' and Cod_Fabrica= '" & Txtcod_Fabrica.Text & "' "
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%'  and Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where  Cod_Fabrica= '" & Txtcod_Fabrica.Text & "'  ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Txt_Tipoplanilla = Trim(codigo)
                        Txt_Planilla = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
    Dim oo As Object

    If Len(Trim(Txtcod_Fabrica)) = 0 Then
        MsgBox "Seleccione Fábrica", vbCritical + vbOKOnly, "Sistema"
        Txtcod_Fabrica.SetFocus
        Exit Sub
    End If
    
    If Len(Trim(Txt_Tipoplanilla)) = 0 Then
        MsgBox "Seleccione Tipo de Planilla", vbCritical + vbOKOnly, "Sistema"
        Txt_Tipoplanilla.SetFocus
        Exit Sub
    End If
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open App.Path & "\RptResumenHorasExtrasPorArea.xltm"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", cCONNECT, Txtcod_Fabrica, Txt_Tipoplanilla, Txt_Planilla, Format(dtpIniAnoMes, "yyyy"), Format(dtpIniAnoMes, "mm"), Format(dtpFinAnoMes, "yyyy"), Format(dtpFinAnoMes, "mm")
    Set oo = Nothing

    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub
