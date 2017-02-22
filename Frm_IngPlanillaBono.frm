VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_IngPlanillaBono 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generacion De Planilla"
   ClientHeight    =   5400
   ClientLeft      =   -15
   ClientTop       =   270
   ClientWidth     =   7740
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   7740
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5070
      TabIndex        =   4
      Top             =   4860
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   900
      Custom          =   $"Frm_IngPlanillaBono.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   490
      ControlSeparator=   10
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   4905
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   7725
      Begin VB.ComboBox Cbo_Clase 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   150
         TabIndex        =   2
         Top             =   1260
         Width           =   7425
      End
      Begin VB.TextBox Txt_Observaciones 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2655
         Left            =   150
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   3
         Top             =   1980
         Width           =   7425
      End
      Begin VB.Frame FraAnomes 
         Height          =   735
         Left            =   150
         TabIndex        =   7
         Top             =   180
         Width           =   7425
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   1110
            TabIndex        =   1
            Top             =   240
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   529
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "MMM yyyy"
            Format          =   105250819
            CurrentDate     =   38766
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "AÑO-MES"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   210
            TabIndex        =   8
            Top             =   300
            Width           =   705
         End
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Clase Planilla"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   150
         TabIndex        =   6
         Top             =   1020
         Width           =   1140
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   150
         TabIndex        =   5
         Top             =   1740
         Width           =   1260
      End
   End
End
Attribute VB_Name = "Frm_IngPlanillaBono"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Saccion As String
Public sTipo As String
Public scod_fabrica As String

Private Sub Cbo_Clase_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        KeyAscii = 0
        Txt_Observaciones.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Call Fillclase
    DTPicker1.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR": Call Grabar
        Case "CANCELAR": Unload Me
    End Select
End Sub


Private Sub Fillclase()
    Dim rstAux As ADODB.Recordset
   
    'strSQL = "select Cod_Clase_Planilla,Descripcion_Clase_Planilla from Rh_Clases_Planilla"
    strSQL = "RH_MUESTRA_Clases_Planilla_Bono '" & sTipo & "' "
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Clase.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Clase.AddItem !cod_clase_planilla & " - " & !Descripcion_Clase_Planilla
            .MoveNext
        Loop
        .Close
    End With
    If Cbo_Clase.ListCount > 0 Then Cbo_Clase.ListIndex = 0
    Set rstAux = Nothing
End Sub


Private Sub Txt_Observaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub


Sub Grabar()
    Dim sRows As Integer
    
    On Error GoTo hand
    
    Dim SANO As String
    Dim SMES As String
    Dim ssemana As String
    Dim SOPC As String
    
    If scod_fabrica = "001" Then
       SMES = Format(DTPicker1, "mm")
       SANO = Format(DTPicker1, "yyyy")
       ssemana = ""
    End If
    
    strSQL = "EXEC Rh_Up_Genera_Planilla_Bono   '" & Saccion & _
                                                "','" & scod_fabrica & _
                                                "','" & sTipo & _
                                                "','" & SANO & _
                                                "','" & SMES & _
                                                "','" & Left(Cbo_Clase, 2) & _
                                                "','" & Txt_Observaciones & _
                                                "','" & vusu & _
                                                "','" & ComputerName & _
                                                "','" & ssemana & _
                                                "','" & SOPC & "'"
        
    Call ExecuteSQL(cCONNECT, strSQL)
    Unload Me
              
Exit Sub
hand:
    ErrorHandler err, "Generacion Planilla"
End Sub




