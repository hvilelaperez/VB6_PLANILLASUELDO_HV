VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmOcupacionRTPS 
   Caption         =   "Ocupacion RTPS"
   ClientHeight    =   2580
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11160
   LinkTopic       =   "Form1"
   ScaleHeight     =   2580
   ScaleWidth      =   11160
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   10935
      Begin VB.TextBox txtCodCategoria4 
         Height          =   285
         Left            =   960
         TabIndex        =   6
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtCodCategoria3 
         Height          =   285
         Left            =   960
         TabIndex        =   4
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox txtCodCategoria2 
         Height          =   285
         Left            =   960
         TabIndex        =   2
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtCodCategoria1 
         Height          =   285
         Left            =   960
         TabIndex        =   0
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtDesCategoria4 
         Height          =   285
         Left            =   2160
         TabIndex        =   7
         Top             =   1320
         Width           =   8655
      End
      Begin VB.TextBox txtDesCategoria3 
         Height          =   285
         Left            =   2160
         TabIndex        =   5
         Top             =   960
         Width           =   8655
      End
      Begin VB.TextBox txtDesCategoria2 
         Height          =   285
         Left            =   2160
         TabIndex        =   3
         Top             =   600
         Width           =   8655
      End
      Begin VB.TextBox txtDesCategoria1 
         Height          =   285
         Left            =   2160
         TabIndex        =   1
         Top             =   240
         Width           =   8655
      End
      Begin VB.Label Label4 
         Caption         =   "Categ 4"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Categ 3"
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Categ 2"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Categ 1"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   240
         Width           =   855
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4320
      TabIndex        =   8
      Top             =   2040
      Width           =   3060
      _ExtentX        =   5398
      _ExtentY        =   900
      Custom          =   $"frmOcupacionRTPS.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1455
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmOcupacionRTPS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public codCategoria As String
Public DesCategoria As String
Dim strSQL As String




Private Sub Form_Load()
'Me.txtCodCategoria1.SetFocus
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Unload Me
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Private Sub txtCodCategoria1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodCategoria1.Text) = "" Then
            Call Me.BuscaCategoria1(3)
        Else
            Call Me.BuscaCategoria1(1)
        End If
    End If
End Sub
Private Sub txtDesCategoria1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtDesCategoria1.Text) = "" Then
            Call Me.BuscaCategoria1(3)
        Else
            Call Me.BuscaCategoria1(2)
        End If
    End If
End Sub



Public Sub BuscaCategoria1(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM tb_ocupacion where cod_b='00' and cod_c='000' and cod_d='00000' and "
    Me.txtCodCategoria1 = Trim(Me.txtCodCategoria1)
    Me.txtDesCategoria1 = Trim(Me.txtDesCategoria1)
    'sField = txtCod_Almacen
    Select Case opcion
    Case 1: strSQL = strSQL & " cod_ocupacion_RTPS   like '%" & Trim(Me.txtCodCategoria1.Text) & "%'  "
    Case 2: strSQL = strSQL & " descripcion  like '%" & Trim(Me.txtDesCategoria1.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM tb_ocupacion where cod_b='00' and cod_c='000' and cod_d='00000'"
    End Select
    
    
    Me.txtCodCategoria1 = ""
    Me.txtDesCategoria1 = ""
    With frmBusqGeneral3
        .Caption = "Busqueda de OCupacion RTPS"
        .Width = 10000
        .Ancho = "8000"
        .Frame1.Width = 9900
        .gexLista.Width = 9900
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexLista.RowCount
        Set rstAux = .gexLista.ADORecordset
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexLista.RowCount = 1 Then
            Codigo = .gexLista.Value(.gexLista.Columns("CODIGO").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            If Codigo = "00000000000" Then
                codCategoria = RTrim(Codigo)
                DesCategoria = RTrim(Descripcion)
                Unload Me
            Else
                Me.txtCodCategoria1 = RTrim(Codigo)
                Me.txtDesCategoria1 = RTrim(Descripcion)
                Me.txtCodCategoria2.SetFocus
            End If
        End If
        
            'FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtCodCategoria2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodCategoria2.Text) = "" Then
            Call Me.BuscaCategoria2(3)
        Else
            Call Me.BuscaCategoria2(1)
        End If
    End If
End Sub
Private Sub txtDesCategoria2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtDesCategoria2.Text) = "" Then
            Call Me.BuscaCategoria2(3)
        Else
            Call Me.BuscaCategoria2(2)
        End If
    End If
End Sub


Public Sub BuscaCategoria2(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM  tb_ocupacion  where cod_a='" & Mid(Me.txtCodCategoria1, 1, 1) & "' and cod_b<>'00' and cod_c='000' and cod_d='00000' and "
    
    Me.txtCodCategoria2 = Trim(Me.txtCodCategoria2)
    Me.txtDesCategoria2 = Trim(Me.txtDesCategoria2)
    'sField = txtCod_Almacen
    Select Case opcion
    Case 1: strSQL = strSQL & " cod_ocupacion_RTPS   like '%" & Trim(Me.txtCodCategoria2.Text) & "%'  "
    Case 2: strSQL = strSQL & " descripcion  like '%" & Trim(Me.txtDesCategoria2.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM tb_ocupacion where cod_a='" & Mid(Me.txtCodCategoria1, 1, 1) & "' and cod_b<>'00' and cod_c='000' and cod_d='00000'"
    End Select
    
    
    
    
    Me.txtCodCategoria2 = ""
    Me.txtDesCategoria2 = ""
    With frmBusqGeneral3
        .Caption = "Busqueda de OCupacion RTPS"
        .Width = 10000
        .Ancho = "8000"
        .Frame1.Width = 9900
        .gexLista.Width = 9900
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexLista.RowCount
        Set rstAux = .gexLista.ADORecordset
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexLista.RowCount = 1 Then
            Codigo = .gexLista.Value(.gexLista.Columns("CODIGO").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            Me.txtCodCategoria2 = RTrim(Codigo)
            Me.txtDesCategoria2 = RTrim(Descripcion)
            Me.txtCodCategoria3.SetFocus
        End If
        
            'FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub txtCodCategoria3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodCategoria3.Text) = "" Then
            Call Me.BuscaCategoria3(3)
        Else
            Call Me.BuscaCategoria3(1)
        End If
    End If
End Sub
Private Sub txtDesCategoria3_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtDesCategoria3.Text) = "" Then
            Call Me.BuscaCategoria3(3)
        Else
            Call Me.BuscaCategoria3(2)
        End If
    End If
End Sub


Public Sub BuscaCategoria3(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM  tb_ocupacion  where cod_a='" & Mid(Me.txtCodCategoria1, 1, 1) & "' and cod_b='" & Mid(Me.txtCodCategoria2, 2, 2) & "' and cod_c<>'000' and cod_d='00000' and "
    
    Me.txtCodCategoria3 = Trim(Me.txtCodCategoria3)
    Me.txtDesCategoria3 = Trim(Me.txtDesCategoria3)
    'sField = txtCod_Almacen
    Select Case opcion
    Case 1: strSQL = strSQL & " cod_ocupacion_RTPS   like '%" & Trim(Me.txtCodCategoria3.Text) & "%'  "
    Case 2: strSQL = strSQL & " descripcion  like '%" & Trim(Me.txtDesCategoria3.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM tb_ocupacion where cod_a='" & Mid(Me.txtCodCategoria1, 1, 1) & "' and cod_b='" & Mid(Me.txtCodCategoria2, 2, 2) & "' and cod_c<>'000' and cod_d='00000'"
    End Select
    
    
    
    
    Me.txtCodCategoria3 = ""
    Me.txtDesCategoria3 = ""
    With frmBusqGeneral3
        .Caption = "Busqueda de OCupacion RTPS"
        .Width = 10000
        .Ancho = "8000"
        .Frame1.Width = 9900
        .gexLista.Width = 9900
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexLista.RowCount
        Set rstAux = .gexLista.ADORecordset
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexLista.RowCount = 1 Then
            Codigo = .gexLista.Value(.gexLista.Columns("CODIGO").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            Me.txtCodCategoria3 = RTrim(Codigo)
            Me.txtDesCategoria3 = RTrim(Descripcion)
            Me.txtCodCategoria4.SetFocus
        End If
        
            'FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtCodCategoria4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCodCategoria4.Text) = "" Then
            Call Me.BuscaCategoria4(3)
        Else
            Call Me.BuscaCategoria4(1)
        End If
    End If
End Sub

Private Sub txtDesCategoria4_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtDesCategoria4.Text) = "" Then
            Call Me.BuscaCategoria4(3)
        Else
            Call Me.BuscaCategoria4(2)
        End If
    End If
End Sub

Public Sub BuscaCategoria4(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    
    strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM  tb_ocupacion  where cod_a='" & Mid(Me.txtCodCategoria1, 1, 1) & "' and cod_b='" & Mid(Me.txtCodCategoria2, 2, 2) & "' and cod_c='" & Mid(Me.txtCodCategoria3, 4, 3) & "' and cod_d<>'00000' and "
    
    Me.txtCodCategoria4 = Trim(Me.txtCodCategoria4)
    Me.txtDesCategoria4 = Trim(Me.txtDesCategoria4)
    'sField = txtCod_Almacen
    Select Case opcion
    Case 1: strSQL = strSQL & " cod_ocupacion_RTPS   like '%" & Trim(Me.txtCodCategoria4.Text) & "%'  "
    Case 2: strSQL = strSQL & " descripcion  like '%" & Trim(Me.txtDesCategoria4.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(cod_ocupacion_RTPS) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM tb_ocupacion where cod_a='" & Mid(Me.txtCodCategoria1, 1, 1) & "' and cod_b='" & Mid(Me.txtCodCategoria2, 2, 2) & "' and cod_c='" & Mid(Me.txtCodCategoria3, 4, 3) & "' and cod_d<>'00000'"
    End Select
    
    
    
    
    Me.txtCodCategoria4 = ""
    Me.txtDesCategoria4 = ""
    With frmBusqGeneral3
        .Caption = "Busqueda de OCupacion RTPS"
        .Width = 10000
        .Ancho = "8000"
        .Frame1.Width = 9900
        .gexLista.Width = 9900
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexLista.RowCount
        Set rstAux = .gexLista.ADORecordset
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexLista.RowCount = 1 Then
            Codigo = .gexLista.Value(.gexLista.Columns("CODIGO").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            Me.txtCodCategoria4 = RTrim(Codigo)
            Me.txtDesCategoria4 = RTrim(Descripcion)
            codCategoria = RTrim(Codigo)
            DesCategoria = RTrim(Descripcion)
            Me.FunctButt1.SetFocus
        End If
        
            'FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


