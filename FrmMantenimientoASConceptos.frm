VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmMantenimientoASConceptos 
   Caption         =   "Conceptos de Asistencia"
   ClientHeight    =   8250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10620
   LinkTopic       =   "Form1"
   ScaleHeight     =   8250
   ScaleWidth      =   10620
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   10575
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   2295
      End
      Begin VB.CommandButton Cmd_Buscar 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   8280
         TabIndex        =   6
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica :"
         Height          =   195
         Left            =   480
         TabIndex        =   15
         Top             =   240
         Width           =   735
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   3525
      TabIndex        =   5
      Top             =   7680
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmMantenimientoASConceptos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3240
      Left            =   0
      TabIndex        =   8
      Top             =   4320
      Width           =   10545
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   6600
         TabIndex        =   42
         Top             =   720
         Width           =   3735
      End
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   6120
         TabIndex        =   41
         Top             =   720
         Width           =   495
      End
      Begin VB.Frame Frame19 
         Caption         =   "Unidad De Medida"
         Height          =   555
         Left            =   3120
         TabIndex        =   38
         Top             =   1080
         Width           =   3135
         Begin VB.OptionButton optdias 
            Caption         =   "Dias"
            Height          =   255
            Left            =   2160
            TabIndex        =   40
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton opthoras 
            Caption         =   "Horas"
            Height          =   255
            Left            =   720
            TabIndex        =   39
            Top             =   240
            Value           =   -1  'True
            Width           =   735
         End
      End
      Begin VB.CheckBox chk_HorSobretiempo 
         Caption         =   "H. Sobretiempo Trab."
         Height          =   375
         Left            =   6360
         TabIndex        =   37
         Top             =   2640
         Width           =   1575
      End
      Begin VB.CheckBox chk_DiasTrab 
         Caption         =   "Dias Trabajados"
         Height          =   375
         Left            =   3000
         TabIndex        =   36
         Top             =   2640
         Width           =   1335
      End
      Begin VB.CheckBox chk_HorOrdTrab 
         Caption         =   "Horas Ordiniarias Trab."
         Height          =   375
         Left            =   4560
         TabIndex        =   35
         Top             =   2640
         Width           =   1695
      End
      Begin VB.CheckBox chk_NoTrab 
         Caption         =   "No Trab. y No Subsi."
         Height          =   375
         Left            =   8160
         TabIndex        =   34
         Top             =   2640
         Width           =   1455
      End
      Begin VB.CheckBox chk_DescMedico 
         Caption         =   "Descanso Medico"
         Height          =   375
         Left            =   240
         TabIndex        =   33
         Top             =   2640
         Width           =   1095
      End
      Begin VB.CheckBox chk_Subsidio 
         Caption         =   "Subsidio"
         Height          =   252
         Left            =   1440
         TabIndex        =   32
         Top             =   2640
         Width           =   1215
      End
      Begin VB.CheckBox chk_Horas 
         Caption         =   "Horas"
         Height          =   255
         Left            =   8160
         TabIndex        =   31
         Top             =   2280
         Width           =   1215
      End
      Begin VB.CheckBox chk_Tareo 
         Caption         =   "Tareo"
         Height          =   255
         Left            =   4560
         TabIndex        =   30
         Top             =   2280
         Width           =   1695
      End
      Begin VB.CheckBox chk_Dominical 
         Caption         =   "Dominical"
         Height          =   255
         Left            =   6360
         TabIndex        =   29
         Top             =   2280
         Width           =   1215
      End
      Begin VB.TextBox txtfactordias 
         Height          =   285
         Left            =   3480
         TabIndex        =   27
         Top             =   720
         Width           =   975
      End
      Begin VB.TextBox txtSisteExter 
         Height          =   285
         Left            =   1080
         TabIndex        =   25
         Top             =   1200
         Width           =   1575
      End
      Begin VB.TextBox txtfactor 
         Height          =   285
         Left            =   1080
         TabIndex        =   23
         Top             =   720
         Width           =   855
      End
      Begin VB.CheckBox Chk_entsal 
         Caption         =   "Ent/Sal"
         Height          =   255
         Left            =   8160
         TabIndex        =   22
         Top             =   1920
         Width           =   1215
      End
      Begin VB.CheckBox chk_Principal 
         Caption         =   "Principal"
         Height          =   252
         Left            =   1440
         TabIndex        =   20
         Top             =   2280
         Width           =   1215
      End
      Begin VB.CheckBox Chk_Permisos 
         Caption         =   "Permisos"
         Height          =   255
         Left            =   6360
         TabIndex        =   19
         Top             =   1920
         Width           =   1215
      End
      Begin VB.CheckBox chk_Excepcion 
         Caption         =   "Excepcion"
         Height          =   255
         Left            =   240
         TabIndex        =   18
         Top             =   2280
         Width           =   1215
      End
      Begin VB.CheckBox chk_Inasistencia 
         Caption         =   "Inasist. Programada"
         Height          =   255
         Left            =   4560
         TabIndex        =   17
         Top             =   1920
         Width           =   1695
      End
      Begin VB.CheckBox chk_EspHoras 
         Caption         =   "Especial Horas"
         Height          =   255
         Left            =   3000
         TabIndex        =   14
         Top             =   2280
         Width           =   1455
      End
      Begin VB.CheckBox chk_automatico 
         Caption         =   "Man. Automatico"
         Height          =   255
         Left            =   1440
         TabIndex        =   13
         Top             =   1920
         Width           =   1575
      End
      Begin VB.CheckBox chk_eficiencia 
         Caption         =   "Calc. Eficiencia"
         Height          =   255
         Left            =   3000
         TabIndex        =   12
         Top             =   1920
         Width           =   1455
      End
      Begin VB.CheckBox Chk_Pagado 
         Caption         =   "Pagado"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   1920
         Width           =   1215
      End
      Begin VB.TextBox txtdescripcion 
         Height          =   285
         Left            =   3480
         TabIndex        =   4
         Top             =   240
         Width           =   3495
      End
      Begin VB.TextBox txtcodigo 
         Height          =   285
         Left            =   1080
         TabIndex        =   3
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Suspensión"
         Height          =   195
         Left            =   4800
         TabIndex        =   43
         Top             =   765
         Width           =   1185
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Factor Dias"
         Height          =   195
         Left            =   2280
         TabIndex        =   28
         Top             =   765
         Width           =   810
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Siste. Exter"
         Height          =   195
         Left            =   240
         TabIndex        =   26
         Top             =   1245
         Width           =   795
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Factor"
         Height          =   195
         Left            =   240
         TabIndex        =   24
         Top             =   765
         Width           =   450
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion "
         Height          =   195
         Left            =   2280
         TabIndex        =   21
         Top             =   285
         Width           =   885
      End
      Begin VB.Label Lbl_Cuenta 
         Height          =   255
         Left            =   4800
         TabIndex        =   16
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   285
         Width           =   495
      End
   End
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3405
      Left            =   0
      TabIndex        =   0
      Top             =   840
      Width           =   10560
      Begin GridEX20.GridEX gexLista 
         Height          =   3135
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   10335
         _ExtentX        =   18230
         _ExtentY        =   5530
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmMantenimientoASConceptos.frx":01A6
         FormatStyle(2)  =   "FrmMantenimientoASConceptos.frx":02DE
         FormatStyle(3)  =   "FrmMantenimientoASConceptos.frx":038E
         FormatStyle(4)  =   "FrmMantenimientoASConceptos.frx":0442
         FormatStyle(5)  =   "FrmMantenimientoASConceptos.frx":051A
         FormatStyle(6)  =   "FrmMantenimientoASConceptos.frx":05D2
         FormatStyle(7)  =   "FrmMantenimientoASConceptos.frx":06B2
         ImageCount      =   0
         PrinterProperties=   "FrmMantenimientoASConceptos.frx":06D2
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMantenimientoASConceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Strsql As String
Dim Stipo As String
Public suspension As String
Public codigo As String, Descripcion As String
Public Scod_Fabrica As String

Public Sub HABILITA_DATOS()
    If Stipo <> "U" Then
            Me.txtcodigo.Enabled = True
    Me.txtdescripcion.Enabled = True
    End If
    Me.txtfactor.Enabled = True
    Me.txtSisteExter.Enabled = True
    Me.txtfactordias.Enabled = True
    opthoras.Enabled = True
    optdias.Enabled = True
    Chk_Pagado.Enabled = True
    chk_automatico.Enabled = True
    chk_eficiencia.Enabled = True
    chk_Inasistencia.Enabled = True
    Chk_Permisos.Enabled = True
    Chk_entsal.Enabled = True
    chk_Excepcion.Enabled = True
    chk_Principal.Enabled = True
    chk_EspHoras.Enabled = True
    chk_Tareo.Enabled = True
    chk_Dominical.Enabled = True
    chk_Horas.Enabled = True
    chk_DescMedico.Enabled = True
    chk_Subsidio.Enabled = True
    chk_DiasTrab.Enabled = True
    chk_HorOrdTrab.Enabled = True
    chk_HorSobretiempo.Enabled = True
    chk_NoTrab.Enabled = True
    Txt_Tipo.Enabled = True
    Txt_Planilla.Enabled = True

End Sub

Public Sub INHABILITA_DATOS()
    Me.txtcodigo.Enabled = False
    Me.txtdescripcion.Enabled = False
    Me.txtfactor.Enabled = False
    Me.txtSisteExter.Enabled = False
    Me.txtfactordias.Enabled = False
    opthoras.Enabled = False
    optdias.Enabled = False
    Chk_Pagado.Enabled = False
    chk_automatico.Enabled = False
    chk_eficiencia.Enabled = False
    chk_Inasistencia.Enabled = False
    Chk_Permisos.Enabled = False
    Chk_entsal.Enabled = False
    chk_Excepcion.Enabled = False
    chk_Principal.Enabled = False
    chk_EspHoras.Enabled = False
    chk_Tareo.Enabled = False
    chk_Dominical.Enabled = False
    chk_Horas.Enabled = False
    chk_DescMedico.Enabled = False
    chk_Subsidio.Enabled = False
    chk_DiasTrab.Enabled = False
    chk_HorOrdTrab.Enabled = False
    chk_HorSobretiempo.Enabled = False
    chk_NoTrab.Enabled = False
    Txt_Tipo.Enabled = False
    Txt_Planilla.Enabled = False
       
End Sub

Sub CARGA_GRID()

    Strsql = "EXEC Hi_UP_MAN_AS_CONCEPTOS 'V','" & Txtcod_Fabrica & "','','','','','','','','','',0,'',0,'','','','','','','','','','','','',''"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    SetGeneralGridEX gexLista, 0, 1
    
     Call Configurar_Grid
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
    Else
        gexLista.Enabled = False
    End If

End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
    Me.txtcodigo.Text = gexLista.Value(gexLista.Columns("Cod_ConcepAsist").Index)
    Me.txtdescripcion = gexLista.Value(gexLista.Columns("Des_ConcepAsist").Index)
    Me.txtfactor = RTrim(gexLista.Value(gexLista.Columns("Factor").Index))
    
    Me.txtSisteExter.Text = gexLista.Value(gexLista.Columns("Cod_SisteExter").Index)
    Me.txtfactordias = gexLista.Value(gexLista.Columns("Factor_Dias").Index)
    
     If gexLista.Value(gexLista.Columns("Uni_Med").Index) = "H" Then
        opthoras.Value = True
    Else
        optdias.Value = True
    End If
     
    If gexLista.Value(gexLista.Columns("Flg_Pagado_NoPagado").Index) = "S" Then
        Chk_Pagado.Value = Checked
    Else
        Chk_Pagado.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Manual_Automatico").Index) = "A" Then
        chk_automatico.Value = Checked
    Else
        chk_automatico.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Inclusion_Calculo_Eficiencia").Index) = "S" Then
        chk_eficiencia.Value = Checked
    Else
        chk_eficiencia.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Inasist_progr").Index) = "S" Then
        chk_Inasistencia.Value = Checked
    Else
        chk_Inasistencia.Value = Unchecked
    End If
            
    If gexLista.Value(gexLista.Columns("Flg_Permisos").Index) = "S" Then
        Chk_Permisos.Value = Checked
    Else
        Chk_Permisos.Value = Unchecked
    End If
        
    If gexLista.Value(gexLista.Columns("Flg_EntSal").Index) = "S" Then
        Chk_entsal.Value = Checked
    Else
        Chk_entsal.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_excepcion").Index) = "S" Then
        chk_Excepcion.Value = Checked
    Else
        chk_Excepcion.Value = Unchecked
    End If
        
    If gexLista.Value(gexLista.Columns("Flg_Principal").Index) = "S" Then
        chk_Principal.Value = Checked
    Else
        chk_Principal.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Especial_Horas").Index) = "S" Then
        chk_EspHoras.Value = Checked
    Else
        chk_EspHoras.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Tareo").Index) = "S" Then
        chk_Tareo.Value = Checked
    Else
        chk_Tareo.Value = Unchecked
    End If
        
    If gexLista.Value(gexLista.Columns("Flg_Dominical").Index) = "S" Then
        chk_Dominical.Value = Checked
    Else
        chk_Dominical.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Horas").Index) = "S" Then
        chk_Horas.Value = Checked
    Else
        chk_Horas.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Descanso_Medico").Index) = "S" Then
        chk_DescMedico.Value = Checked
    Else
        chk_DescMedico.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Subsidio").Index) = "S" Then
        chk_Subsidio.Value = Checked
    Else
        chk_Subsidio.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Dias_Trabajados").Index) = "S" Then
        chk_DiasTrab.Value = Checked
    Else
        chk_DiasTrab.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Horas_Ordiniarias_Trabajadas").Index) = "S" Then
        chk_HorOrdTrab.Value = Checked
    Else
        chk_HorOrdTrab.Value = Unchecked
    End If
    
    If gexLista.Value(gexLista.Columns("Flg_Horas_Sobretiempo_Trabajadas").Index) = "S" Then
        chk_HorSobretiempo.Value = Checked
    Else
        chk_HorSobretiempo.Value = Unchecked
    End If
    
     Txt_Tipo = Trim(gexLista.Value(gexLista.Columns("cod_Tipo_Suspension").Index))
     Txt_Planilla = Trim(DevuelveCampo("select des_Tipo_Suspension from RH_Tipo_Suspension where cod_Tipo_Suspension='" & Trim(gexLista.Value(gexLista.Columns("cod_Tipo_Suspension").Index)) & "'", cCONNECT))
    
    If Trim(gexLista.Value(gexLista.Columns("Flg_Dia_No_Trabajados_y_No_Subsidiados").Index)) = "S" Then
        chk_NoTrab.Value = Checked
    Else
        chk_NoTrab.Value = Unchecked
    End If
    
    
    
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtcodigo.Text = ""
    Me.txtdescripcion = ""
    Me.txtfactor = ""
    Me.txtSisteExter.Text = ""
    Me.txtfactordias = ""
    opthoras.Value = True
    Chk_Pagado.Value = Unchecked
    chk_automatico.Value = Checked
    chk_eficiencia.Value = Unchecked
    chk_Inasistencia.Value = Unchecked
    Chk_Permisos.Value = Unchecked
    Chk_entsal.Value = Unchecked
    chk_Excepcion.Value = Unchecked
    chk_Principal.Value = Unchecked
    chk_EspHoras.Value = Unchecked
    chk_Tareo.Value = Unchecked
    chk_Dominical.Value = Unchecked
    chk_Horas.Value = Unchecked
    chk_DescMedico.Value = Unchecked
    chk_Subsidio.Value = Unchecked
    chk_DiasTrab.Value = Unchecked
    chk_HorOrdTrab.Value = Unchecked
    chk_HorSobretiempo.Value = Unchecked
    chk_NoTrab.Value = Unchecked
    Txt_Tipo = ""
    Txt_Planilla = ""
    suspension = ""
    
End Sub

Public Function VALIDA_DATOS() As Boolean
    VALIDA_DATOS = True

End Function

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    Con.ConnectionString = cCONNECT
    Con.Open
        Con.BeginTrans
        
        If chk_NoTrab = 1 And Txt_Tipo = "" Then
            MsgBox "Debe ingresar un tipo de suspensión"
            Exit Sub
        ElseIf chk_NoTrab = 0 And Txt_Tipo <> "" Then
            MsgBox "Debe Seleccionar la opcion No Trab. y No Subsi."
            Exit Sub
        End If
        
        Strsql = "EXEC Hi_UP_MAN_AS_CONCEPTOS '" & _
        Stipo & "','" & Txtcod_Fabrica & "','" & txtcodigo & _
        "','" & txtdescripcion & "','" & IIf(Chk_Pagado, "S", "N") & _
        "','" & IIf(chk_automatico, "A", "I") & "','" & IIf(chk_eficiencia, "S", "N") & "','" & IIf(chk_Inasistencia, "S", "N") & _
        "','" & IIf(Chk_Permisos, "S", "N") & "','" & IIf(Chk_entsal, "S", "N") & "','" & IIf(chk_Excepcion, "S", "N") & "'," & _
        Me.txtfactor & ",'" & txtSisteExter & "'," & txtfactordias & ",'" & IIf(chk_Principal, "S", "N") & "','" & IIf(chk_EspHoras, "S", "N") & _
        "','" & IIf(chk_Tareo, "S", "N") & "','" & IIf(chk_Dominical, "S", "N") & "','" & IIf(chk_Horas, "S", "N") & "','" & IIf(chk_DescMedico, "S", "N") & _
        "','" & IIf(chk_Subsidio, "S", "N") & "','" & IIf(opthoras, "H", "D") & "','" & IIf(chk_DiasTrab, "S", "N") & "','" & IIf(chk_HorOrdTrab, "S", "N") & _
        "','" & IIf(chk_HorSobretiempo, "S", "N") & "','" & IIf(chk_NoTrab, "S", "N") & "','" & Txt_Tipo.Text & "'"

        Con.Execute Strsql
        
        Con.CommitTrans
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Sub Eliminar_Datos()
 Dim Con As New ADODB.Connection
    On Error GoTo Eliminar_DatosErr

   
    Con.ConnectionString = cCONNECT
    Con.Open
    Con.BeginTrans
       
        Strsql = "EXEC Hi_UP_MAN_AS_CONCEPTOS '" & _
        Stipo & "','" & Txtcod_Fabrica & "','" & txtcodigo & _
        "','" & txtdescripcion & "','" & IIf(Chk_Pagado, "S", "N") & _
        "','" & IIf(chk_automatico, "A", "I") & "','" & IIf(chk_eficiencia, "S", "N") & "','" & IIf(chk_Inasistencia, "S", "N") & _
        "','" & IIf(Chk_Permisos, "S", "N") & "','" & IIf(Chk_entsal, "S", "N") & "','" & IIf(chk_Excepcion, "S", "N") & "'," & _
        Me.txtfactor & ",'" & txtSisteExter & "'," & txtfactordias & ",'" & IIf(chk_Principal, "S", "N") & "','" & IIf(chk_EspHoras, "S", "N") & _
        "','" & IIf(chk_Tareo, "S", "N") & "','" & IIf(chk_Dominical, "S", "N") & "','" & IIf(chk_Horas, "S", "N") & "','" & IIf(chk_DescMedico, "S", "N") & _
        "','" & IIf(chk_Subsidio, "S", "N") & "','" & IIf(opthoras, "H", "D") & "','" & IIf(chk_DiasTrab, "S", "N") & "','" & IIf(chk_HorOrdTrab, "S", "N") & _
        "','" & IIf(chk_HorSobretiempo, "S", "N") & "','" & IIf(chk_NoTrab, "S", "N") & "','" & Txt_Tipo.Text & "'"

      Con.Execute Strsql
    Con.CommitTrans
    

    
Exit Sub
Eliminar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    ErrorHandler Err, "Eliminar_Datos"

End Sub


Private Sub Cmd_Buscar_Click()
CARGA_GRID
Call INHABILITA_DATOS
End Sub

Private Sub Form_Load()
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)

MantFunc1.FunctionsUser = sSeguridad

Dim sql As String
sql = "select Cod_fabrica from Rh_SegConceptos where Cod_Usuario='" & vusu & "'"
Scod_Fabrica = Trim(DevuelveCampo(sql, cCONNECT))
If Scod_Fabrica = "***" Then
    Scod_Fabrica = "002"
End If

End Sub




Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim ELIMINAR As Integer
    Dim fnuevo As Boolean
    Dim clave As String
    Dim vRow As Long

    Select Case ActionName
        Case "ADICIONAR"
            Stipo = "I"
            If Txtcod_Fabrica.Text = "" Then
            MsgBox "Debe seleccionar una fabrica"
            Exit Sub
            End If
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            txtcodigo.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            Stipo = "U"
            clave = gexLista.Value(gexLista.Columns("Cod_ConcepAsist").Index)
            Call HABILITA_DATOS
            Me.txtfactor.SetFocus
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"

        Case "ELIMINAR"
            ELIMINAR = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
            If ELIMINAR = vbYes Then
                Stipo = "D"
                If VALIDA_DATOS Then
                    Call Eliminar_Datos
                    Call CARGA_GRID
                    Stipo = ""
                End If
            End If
        Case "GRABAR"
            If VALIDA_DATOS Then
                clave = txtcodigo.Text
                Call SALVAR_DATOS
                Call CARGA_GRID
                Call INHABILITA_DATOS
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                Stipo = ""
                fnuevo = gexLista.Find(gexLista.Columns("Cod_ConcepAsist").Index, jgexGreaterThanOrEqualTo, clave)
        
            End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
            fnuevo = gexLista.Find(gexLista.Columns("Cod_ConcepAsist").Index, jgexGreaterThanOrEqualTo, clave)
        
         Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub Configurar_Grid()

    Me.gexLista.Columns("COD_FABRICA").Width = "0"
    
    Me.gexLista.Columns("Cod_ConcepAsist").Caption = "Cod.Conceptos"
    Me.gexLista.Columns("Cod_ConcepAsist").Width = "1000"
    
    Me.gexLista.Columns("Des_ConcepAsist").Caption = "Des.Conceptos"
    Me.gexLista.Columns("Des_ConcepAsist").Width = "2500"
    
    Me.gexLista.Columns("Flg_Pagado_NoPagado").Caption = "Pagada"
    Me.gexLista.Columns("Flg_Pagado_NoPagado").Width = "500"
    
    Me.gexLista.Columns("Flg_Manual_Automatico").Caption = "Manual Aut."
    Me.gexLista.Columns("Flg_Manual_Automatico").Width = "500"
    
    Me.gexLista.Columns("Flg_Inclusion_Calculo_Eficiencia").Caption = "Incl.Calc.Efi."
    Me.gexLista.Columns("Flg_Inclusion_Calculo_Eficiencia").Width = "500"
    
    Me.gexLista.Columns("Flg_Inasist_progr").Caption = "Inasist.Prog."
    Me.gexLista.Columns("Flg_Inasist_progr").Width = "500"
    
    Me.gexLista.Columns("Flg_Permisos").Caption = "Permisos"
    Me.gexLista.Columns("Flg_Permisos").Width = "500"
     
        
    Me.gexLista.Columns("Flg_EntSal").Caption = "EntSal"
    Me.gexLista.Columns("Flg_EntSal").Width = "500"
    
    Me.gexLista.Columns("Flg_excepcion").Caption = "Excepcion"
    Me.gexLista.Columns("Flg_excepcion").Width = "500"
    
    Me.gexLista.Columns("Factor").Caption = "Factor"
    Me.gexLista.Columns("Factor").Width = "500"
    
    Me.gexLista.Columns("Cod_SisteExter").Caption = "SisteExter"
    Me.gexLista.Columns("Cod_SisteExter").Width = "500"
    
    
    '-----------------------
    Me.gexLista.Columns("Factor_Dias").Caption = "Fact.Dias"
    Me.gexLista.Columns("Factor_Dias").Width = "500"
    
    Me.gexLista.Columns("Flg_Principal").Caption = "Principal"
    Me.gexLista.Columns("Flg_Principal").Width = "500"
    
    Me.gexLista.Columns("Flg_Especial_Horas").Caption = "Esp.Horas"
    Me.gexLista.Columns("Flg_Especial_Horas").Width = "500"
    
    Me.gexLista.Columns("Flg_Tareo").Caption = "Tareo"
    Me.gexLista.Columns("Flg_Tareo").Width = "500"
    
    Me.gexLista.Columns("Flg_Dominical").Caption = "Dominical"
    Me.gexLista.Columns("Flg_Dominical").Width = "500"
    
    Me.gexLista.Columns("Flg_Horas").Caption = "Horas"
    Me.gexLista.Columns("Flg_Horas").Width = "500"
    
    Me.gexLista.Columns("Flg_Descanso_Medico").Caption = "Desc.Medico"
    Me.gexLista.Columns("Flg_Descanso_Medico").Width = "500"
     
        
    Me.gexLista.Columns("Flg_Subsidio").Caption = "Subsidio"
    Me.gexLista.Columns("Flg_Subsidio").Width = "500"
    
    Me.gexLista.Columns("Uni_Med").Caption = "Unid.Medida"
    Me.gexLista.Columns("Uni_Med").Width = "500"
    
    Me.gexLista.Columns("Flg_Dias_Trabajados").Caption = "DiasTrab."
    Me.gexLista.Columns("Flg_Dias_Trabajados").Width = "500"
    
    Me.gexLista.Columns("Flg_Horas_Ordiniarias_Trabajadas").Caption = "Horas.Ordi.Trab."
    Me.gexLista.Columns("Flg_Horas_Ordiniarias_Trabajadas").Width = "500"
    
    Me.gexLista.Columns("Flg_Horas_Sobretiempo_Trabajadas").Caption = "SobretiempoTrab."
    Me.gexLista.Columns("Flg_Horas_Sobretiempo_Trabajadas").Width = "500"
    
    Me.gexLista.Columns("Flg_Dia_No_Trabajados_y_No_Subsidiados").Caption = "No Lab./ No Subs."
    Me.gexLista.Columns("Flg_Dia_No_Trabajados_y_No_Subsidiados").Width = "500"
    
End Sub

Private Sub txtCod_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub


Private Sub Txt_canilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Txt_Cmaquina_KeyPress(KeyAscii As Integer)


End Sub

Private Sub txtDes_Calidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub



Private Sub Txt_Peso_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Txt_Concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Txt_cta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub BuscaFabrica(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    Strsql = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case opcion
    Case 1: Strsql = Strsql & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: Strsql = Strsql & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = Strsql
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
                        
               Cmd_Buscar.SetFocus
            End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtDes_canilla_KeyPress(KeyAscii As Integer)
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_SUSPENSION(3)
            
        Else
            Call Me.BUSCA_SUSPENSION(1)
        End If
        
    End If


    suspension = Txt_Tipo

End Sub

Public Sub BUSCA_SUSPENSION(Tipo As Integer)
Dim Strsql As String
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    Strsql = "SELECT des_Tipo_Suspension as 'Descripción' FROM  RH_Tipo_Suspension WHERE cod_Tipo_Suspension like '%" & Trim(Me.Txt_Tipo.Text) & "%'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_Tipo_Suspension as 'Código', des_Tipo_Suspension as 'Descripción' FROM RH_Tipo_Suspension WHERE des_Tipo_Suspension LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' ORDER BY cod_Tipo_Suspension"
                    Else
                        oTipo.sQuery = "SELECT cod_Tipo_Suspension as 'Código', des_Tipo_Suspension AS 'Descripción' FROM RH_Tipo_Suspension  group by cod_Tipo_Suspension,des_Tipo_Suspension ORDER BY cod_Tipo_Suspension"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaFabrica 1
End If
End Sub

Private Sub txtDes_concepto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtcodigo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtdescripcion.SetFocus
End If
End Sub

Private Sub txtdescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtfactor.SetFocus
End If
End Sub

Private Sub txtfactor_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtfactordias.SetFocus
End If

End Sub

Private Sub txtfactordias_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtSisteExter.SetFocus
End If
End Sub

Private Sub txtSisteExter_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    MantFunc1.SetFocus
End If

End Sub
