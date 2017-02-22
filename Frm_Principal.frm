VERSION 5.00
Begin VB.Form Frm_Principal 
   Caption         =   "Menu Principal"
   ClientHeight    =   8940
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15705
   LinkTopic       =   "Form1"
   ScaleHeight     =   8940
   ScaleWidth      =   15705
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command118 
      Caption         =   "Amonestaciones Masivas"
      Height          =   405
      Left            =   12930
      TabIndex        =   117
      Top             =   8400
      Width           =   2295
   End
   Begin VB.CommandButton Command117 
      Caption         =   "Bonos Reconocimiento"
      Height          =   375
      Left            =   6480
      TabIndex        =   116
      Top             =   8130
      Width           =   1995
   End
   Begin VB.CommandButton Command116 
      Caption         =   "Requisitoriados"
      Height          =   375
      Left            =   4350
      TabIndex        =   115
      Top             =   7860
      Width           =   1995
   End
   Begin VB.CommandButton Command115 
      Caption         =   "Mant. Trabajadores EPS"
      Height          =   405
      Left            =   12930
      TabIndex        =   114
      Top             =   7950
      Width           =   2295
   End
   Begin VB.CommandButton Command114 
      Caption         =   "Trabajadores con  Descuento en Comedor"
      Height          =   495
      Left            =   10800
      TabIndex        =   113
      Top             =   7800
      Width           =   1965
   End
   Begin VB.CommandButton Command113 
      Caption         =   "Asignar Trabajador Bonos"
      Height          =   375
      Left            =   8640
      TabIndex        =   112
      Top             =   7680
      Width           =   1995
   End
   Begin VB.CommandButton Command112 
      Caption         =   "Bonos Huachipa"
      Height          =   375
      Left            =   8640
      TabIndex        =   111
      Top             =   8070
      Width           =   1995
   End
   Begin VB.CommandButton Command111 
      Caption         =   "Ratio de Vacaciones"
      Height          =   375
      Left            =   6480
      TabIndex        =   110
      Top             =   7710
      Width           =   1995
   End
   Begin VB.CommandButton Command110 
      Caption         =   "Provisiones Contables"
      Height          =   375
      Left            =   6480
      TabIndex        =   109
      Top             =   7290
      Width           =   1995
   End
   Begin VB.CommandButton Command109 
      Caption         =   "Generar Planilla Excepcional"
      Height          =   405
      Left            =   12930
      TabIndex        =   108
      Top             =   7530
      Width           =   2295
   End
   Begin VB.CommandButton Command108 
      Caption         =   "Reporte Horas Extras"
      Height          =   345
      Left            =   12930
      TabIndex        =   107
      Top             =   7170
      Width           =   2295
   End
   Begin VB.CommandButton Command107 
      Caption         =   "Reporte Descuentos Planilla"
      Height          =   345
      Left            =   12930
      TabIndex        =   106
      Top             =   6810
      Width           =   2295
   End
   Begin VB.CommandButton Command106 
      Caption         =   "Porcentajes LBS"
      Height          =   375
      Left            =   10800
      TabIndex        =   105
      Top             =   6540
      Width           =   1965
   End
   Begin VB.CommandButton Command105 
      Caption         =   "Cierre de Asistencia"
      Height          =   375
      Left            =   10800
      TabIndex        =   104
      Top             =   6150
      Width           =   1965
   End
   Begin VB.CommandButton Command104 
      Caption         =   "Planilla Resumen Gerencial"
      Height          =   345
      Left            =   12930
      TabIndex        =   103
      Top             =   6450
      Width           =   2295
   End
   Begin VB.CommandButton Command103 
      Caption         =   "Listado Cambio Reg. Pensión"
      Height          =   495
      Left            =   10800
      TabIndex        =   102
      Top             =   7290
      Width           =   1965
   End
   Begin VB.CommandButton Command102 
      Caption         =   "Imprimir Fotocheck"
      Height          =   345
      Left            =   10800
      TabIndex        =   101
      Top             =   6930
      Width           =   1965
   End
   Begin VB.CommandButton Command101 
      Caption         =   "Indice de Variacion de Empleo"
      Height          =   345
      Left            =   12930
      TabIndex        =   100
      Top             =   6090
      Width           =   2295
   End
   Begin VB.CommandButton Command100 
      Caption         =   "Resumen de Ingresos"
      Height          =   345
      Left            =   12930
      TabIndex        =   99
      Top             =   5730
      Width           =   2265
   End
   Begin VB.CommandButton Command99 
      Caption         =   "Reporte Control Legajos"
      Height          =   375
      Left            =   12930
      TabIndex        =   98
      Top             =   5340
      Width           =   2265
   End
   Begin VB.CommandButton Command98 
      Caption         =   "Control de Legajos"
      Height          =   315
      Left            =   12930
      TabIndex        =   97
      Top             =   5010
      Width           =   2265
   End
   Begin VB.CommandButton Command97 
      Caption         =   "Articulos de Amonestacion"
      Height          =   465
      Left            =   12930
      TabIndex        =   96
      Top             =   4530
      Width           =   2265
   End
   Begin VB.CommandButton Command96 
      Caption         =   "Reporte Ratios de Gerencia"
      Height          =   465
      Left            =   12930
      TabIndex        =   95
      Top             =   4050
      Width           =   2265
   End
   Begin VB.CommandButton Command95 
      Caption         =   "Reporte Tardanza, Inasistencia, Suspensión"
      Height          =   465
      Left            =   12930
      TabIndex        =   94
      Top             =   3570
      Width           =   2250
   End
   Begin VB.CommandButton Command94 
      Caption         =   "Reporte Ausentismo Personal"
      Height          =   465
      Left            =   12915
      TabIndex        =   93
      Top             =   3105
      Width           =   2280
   End
   Begin VB.CommandButton Command93 
      Caption         =   "Command93"
      Height          =   405
      Left            =   12930
      TabIndex        =   92
      Top             =   2700
      Width           =   2265
   End
   Begin VB.CommandButton Command92 
      Caption         =   "Planilla Detallada Por Mes_Semana"
      Height          =   495
      Left            =   12930
      TabIndex        =   91
      Top             =   2190
      Width           =   2265
   End
   Begin VB.CommandButton Command91 
      Caption         =   "Calculo Subsidio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   12930
      TabIndex        =   90
      Top             =   1770
      Width           =   2265
   End
   Begin VB.CommandButton Command90 
      Caption         =   "Generar Planilla Bono"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   12930
      TabIndex        =   89
      Top             =   1350
      Width           =   2265
   End
   Begin VB.CommandButton Command89 
      Caption         =   "Reporte Planilla Resumida Mantenimiento"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   12930
      TabIndex        =   88
      Top             =   630
      Width           =   2265
   End
   Begin VB.CommandButton Command88 
      Caption         =   "Reporte Horas Extras por Area"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   12930
      TabIndex        =   87
      Top             =   120
      Width           =   2265
   End
   Begin VB.CommandButton Command87 
      Caption         =   "rpt de Ingresos Por Periodo"
      Height          =   405
      Left            =   8640
      TabIndex        =   86
      Top             =   6510
      Width           =   1995
   End
   Begin VB.CommandButton Command86 
      Caption         =   "mantenimiento Permisos"
      Height          =   495
      Left            =   4350
      TabIndex        =   85
      Top             =   6360
      Width           =   1995
   End
   Begin VB.CommandButton Command85 
      Caption         =   "&Proviciones"
      Height          =   375
      Left            =   10800
      TabIndex        =   84
      Top             =   5760
      Width           =   1965
   End
   Begin VB.CommandButton Command84 
      Caption         =   "&Mantenimiento Conceptos Amonestaciones"
      Height          =   525
      Left            =   6480
      TabIndex        =   83
      Top             =   6720
      Width           =   1995
   End
   Begin VB.CommandButton Command83 
      Caption         =   "Subsidios"
      Height          =   495
      Left            =   4350
      TabIndex        =   82
      Top             =   6870
      Width           =   1995
   End
   Begin VB.CommandButton Command82 
      Caption         =   "Generacion de Archivos T - Registro"
      Height          =   480
      Left            =   4350
      TabIndex        =   81
      Top             =   7380
      Width           =   2000
   End
   Begin VB.CommandButton Command81 
      Caption         =   "&Amonestaciones"
      Height          =   495
      Left            =   10800
      TabIndex        =   80
      Top             =   120
      Width           =   1965
   End
   Begin VB.CommandButton Command80 
      Caption         =   "Reporte Variacion de empleo"
      Height          =   615
      Left            =   2280
      TabIndex        =   79
      Top             =   7260
      Width           =   2000
   End
   Begin VB.CommandButton Command79 
      Caption         =   "Madre Gestante"
      Height          =   405
      Left            =   4350
      TabIndex        =   78
      Top             =   5940
      Width           =   1995
   End
   Begin VB.CommandButton Command65 
      Caption         =   "CALCULO DE QUINTA"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   10800
      TabIndex        =   77
      Top             =   5340
      Width           =   1965
   End
   Begin VB.CommandButton Command35 
      Caption         =   "Linea de Credito Personal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6480
      TabIndex        =   76
      Top             =   6210
      Width           =   2000
   End
   Begin VB.CommandButton Command78 
      Caption         =   "CALCULO DE UTILIDADES"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   10800
      TabIndex        =   75
      Top             =   4890
      Width           =   1965
   End
   Begin VB.CommandButton Command77 
      Caption         =   "CONSULTA DE TRABAJADOR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10800
      TabIndex        =   74
      Top             =   4380
      Width           =   1965
   End
   Begin VB.CommandButton Command76 
      Caption         =   "SUELDOS BASICOS TRABAJADORES"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4350
      TabIndex        =   73
      Top             =   5430
      Width           =   1995
   End
   Begin VB.CommandButton Command75 
      Caption         =   "minutos de tolerancia"
      Height          =   435
      Left            =   10800
      TabIndex        =   72
      Top             =   3420
      Width           =   1965
   End
   Begin VB.CommandButton Command74 
      Caption         =   "prueba"
      Height          =   405
      Left            =   10800
      TabIndex        =   71
      Top             =   3000
      Width           =   1965
   End
   Begin VB.CommandButton Command73 
      Caption         =   "Pago de Planilla"
      Height          =   405
      Left            =   10800
      TabIndex        =   70
      Top             =   2580
      Width           =   1965
   End
   Begin VB.CommandButton Command72 
      Caption         =   "Reporte por Centro de Costo - Aportaciones Especificaciones"
      Height          =   615
      Left            =   100
      TabIndex        =   69
      Top             =   7200
      Width           =   2000
   End
   Begin VB.CommandButton Command71 
      Caption         =   "Analisis Vacacional Trabajadores"
      Height          =   495
      Left            =   10800
      TabIndex        =   68
      Top             =   2070
      Width           =   1965
   End
   Begin VB.CommandButton Command70 
      Caption         =   "Provision Vacaciones"
      Height          =   492
      Left            =   10800
      TabIndex        =   67
      Top             =   1560
      Width           =   1965
   End
   Begin VB.CommandButton Command69 
      Caption         =   "Carga de Informacion"
      Height          =   405
      Left            =   10800
      TabIndex        =   66
      Top             =   1140
      Width           =   1965
   End
   Begin VB.CommandButton Command68 
      Caption         =   "centro costo"
      Height          =   375
      Left            =   8640
      TabIndex        =   65
      Top             =   7290
      Width           =   1995
   End
   Begin VB.CommandButton Command67 
      Caption         =   "FOTOCHECK"
      Height          =   345
      Left            =   8640
      TabIndex        =   64
      Top             =   6930
      Width           =   1995
   End
   Begin VB.CommandButton Command66 
      Caption         =   "Consultar Planilla [ECN]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10800
      TabIndex        =   63
      Top             =   630
      Width           =   1965
   End
   Begin VB.CommandButton Command64 
      Caption         =   "Consistencia Tareo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10800
      TabIndex        =   62
      Top             =   3870
      Width           =   1965
   End
   Begin VB.CommandButton Command63 
      Caption         =   "Nuevo Trabajador [ECN]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   8640
      TabIndex        =   61
      Top             =   5970
      Width           =   2000
   End
   Begin VB.CommandButton Command62 
      Caption         =   "Mantenimiento de Trabajadores [ECN]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   8640
      TabIndex        =   60
      Top             =   5400
      Width           =   2000
   End
   Begin VB.CommandButton Command61 
      Caption         =   "Provisiones Contables [ECN]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   8640
      TabIndex        =   59
      Top             =   4860
      Width           =   2000
   End
   Begin VB.CommandButton Command60 
      Caption         =   "------------"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   8640
      TabIndex        =   58
      Top             =   4440
      Width           =   2000
   End
   Begin VB.CommandButton Command59 
      Caption         =   "Promedio Semestral de Trabajadores"
      Height          =   492
      Left            =   8640
      TabIndex        =   57
      Top             =   3960
      Width           =   2000
   End
   Begin VB.CommandButton Command58 
      Caption         =   "Adelantos de Salario/Sueldo"
      Height          =   492
      Left            =   8640
      TabIndex        =   56
      Top             =   3480
      Width           =   2000
   End
   Begin VB.CommandButton Command57 
      Caption         =   "Transferencia de Ventas Tienda"
      Height          =   525
      Left            =   8640
      TabIndex        =   55
      Top             =   3000
      Width           =   2000
   End
   Begin VB.CommandButton Command56 
      Caption         =   "Marcaciones Sin Proceso"
      Height          =   525
      Left            =   8640
      TabIndex        =   54
      Top             =   2520
      Width           =   2000
   End
   Begin VB.CommandButton Command55 
      Caption         =   "Reporte de Prestamos"
      Height          =   492
      Left            =   8640
      TabIndex        =   53
      Top             =   2040
      Width           =   2000
   End
   Begin VB.CommandButton Command54 
      Caption         =   "Mantenimiento AS Conceptos"
      Height          =   492
      Left            =   8640
      TabIndex        =   52
      Top             =   1560
      Width           =   2000
   End
   Begin VB.CommandButton Command53 
      Caption         =   "Reporte de rtps Datos Trabajador"
      Height          =   492
      Left            =   8640
      TabIndex        =   51
      Top             =   1080
      Width           =   2000
   End
   Begin VB.CommandButton Command52 
      Caption         =   "Reporte de Vacaciones"
      Height          =   492
      Left            =   8640
      TabIndex        =   50
      Top             =   600
      Width           =   2000
   End
   Begin VB.CommandButton Command51 
      Caption         =   "Feriados"
      Height          =   492
      Left            =   8640
      TabIndex        =   49
      Top             =   120
      Width           =   2000
   End
   Begin VB.CommandButton Command50 
      Caption         =   "Consulta de Concepto Pagado en Rango de Periodo de Pago"
      Height          =   615
      Left            =   6480
      TabIndex        =   48
      Top             =   5580
      Width           =   1995
   End
   Begin VB.CommandButton Command49 
      Caption         =   "Reporte Costos Liquidacion"
      Height          =   495
      Left            =   2280
      TabIndex        =   47
      Top             =   6120
      Width           =   2000
   End
   Begin VB.CommandButton Command48 
      Caption         =   "Mantenimiento de Feriados"
      Height          =   495
      Left            =   2280
      TabIndex        =   46
      Top             =   5640
      Width           =   2000
   End
   Begin VB.CommandButton Command47 
      Caption         =   "Mantenimiento Remune Afec Conceptos"
      Height          =   615
      Left            =   6480
      TabIndex        =   45
      Top             =   4950
      Width           =   2000
   End
   Begin VB.CommandButton Command46 
      Caption         =   "Busqueda Ubigeo"
      Height          =   495
      Left            =   6480
      TabIndex        =   44
      Top             =   4440
      Width           =   2000
   End
   Begin VB.CommandButton Command45 
      Caption         =   "Reporte Ficha Trabajador"
      Height          =   495
      Left            =   6480
      TabIndex        =   43
      Top             =   3930
      Width           =   2000
   End
   Begin VB.CommandButton Command44 
      Caption         =   "Cargos"
      Height          =   615
      Left            =   6480
      TabIndex        =   42
      Top             =   3300
      Width           =   2000
   End
   Begin VB.CommandButton Command43 
      Caption         =   " Ajuste Mensual Obreros Cotton"
      Height          =   570
      Left            =   6480
      TabIndex        =   41
      Top             =   2730
      Width           =   2000
   End
   Begin VB.CommandButton Command42 
      Caption         =   "Mantenimiento Familiar"
      Height          =   615
      Left            =   6480
      TabIndex        =   40
      Top             =   2130
      Width           =   2000
   End
   Begin VB.CommandButton Command41 
      Caption         =   "Mant Pres Servicios"
      Height          =   495
      Left            =   6480
      TabIndex        =   39
      Top             =   1650
      Width           =   2000
   End
   Begin VB.CommandButton Command40 
      Caption         =   "Casilleros por Fabrica"
      Height          =   600
      Left            =   6480
      TabIndex        =   38
      Top             =   1050
      Width           =   2000
   End
   Begin VB.CommandButton Command39 
      Caption         =   "AFP Liquidacion Anual"
      Height          =   450
      Left            =   6480
      TabIndex        =   37
      Top             =   600
      Width           =   2000
   End
   Begin VB.CommandButton Command38 
      Caption         =   "Generacion de Archivos"
      Height          =   480
      Left            =   6480
      TabIndex        =   36
      Top             =   120
      Width           =   2000
   End
   Begin VB.CommandButton Command37 
      Caption         =   "Mantenimiento Motivo Baja Derecho habiente"
      Height          =   600
      Left            =   4350
      TabIndex        =   35
      Top             =   4830
      Width           =   2000
   End
   Begin VB.CommandButton Command36 
      Caption         =   "Mantenimiento Tipo Doc Patermidad"
      Height          =   525
      Left            =   4350
      TabIndex        =   34
      Top             =   4290
      Width           =   2000
   End
   Begin VB.CommandButton Command34 
      Caption         =   "Mantenimiento Tipo Pension"
      Height          =   585
      Left            =   4350
      TabIndex        =   33
      Top             =   3690
      Width           =   2000
   End
   Begin VB.CommandButton Command33 
      Caption         =   "Mantenimiento Tipo Trabajadores"
      Height          =   660
      Left            =   4350
      TabIndex        =   32
      Top             =   3030
      Width           =   2000
   End
   Begin VB.CommandButton Command32 
      Caption         =   "Generacion de Utilidades"
      Height          =   660
      Left            =   4350
      TabIndex        =   31
      Top             =   2370
      Width           =   2000
   End
   Begin VB.CommandButton Command31 
      Caption         =   "Mantenimiento Unidad Referencial"
      Height          =   660
      Left            =   4350
      TabIndex        =   30
      Top             =   1710
      Width           =   2000
   End
   Begin VB.CommandButton Command30 
      Caption         =   "Mantenimiento Subsidios"
      Height          =   615
      Left            =   2280
      TabIndex        =   29
      Top             =   6630
      Width           =   2000
   End
   Begin VB.CommandButton Command29 
      Caption         =   "Regulariza Marcaciones Cottob Bell"
      Height          =   630
      Left            =   4350
      TabIndex        =   28
      Top             =   1080
      Width           =   2000
   End
   Begin VB.CommandButton Command28 
      Caption         =   "Cargos Trabajadores"
      Height          =   510
      Left            =   4350
      TabIndex        =   27
      Top             =   600
      Width           =   2000
   End
   Begin VB.CommandButton Command27 
      Caption         =   "Depositos de CTS"
      Height          =   495
      Left            =   4350
      TabIndex        =   26
      Top             =   120
      Width           =   2000
   End
   Begin VB.CommandButton Command26 
      Caption         =   "Command26"
      Height          =   495
      Left            =   2280
      TabIndex        =   25
      Top             =   5160
      Width           =   2000
   End
   Begin VB.CommandButton Command25 
      Caption         =   "Trabajadores Cesados"
      Height          =   495
      Left            =   2280
      TabIndex        =   24
      Top             =   4680
      Width           =   2000
   End
   Begin VB.CommandButton Command24 
      Caption         =   "Comparativo"
      Height          =   495
      Left            =   2280
      TabIndex        =   23
      Top             =   4200
      Width           =   2000
   End
   Begin VB.CommandButton Command23 
      Caption         =   "SUELDOS"
      Height          =   495
      Left            =   2280
      TabIndex        =   22
      Top             =   3720
      Width           =   2000
   End
   Begin VB.CommandButton Command22 
      Caption         =   "Resumen Quinta"
      Height          =   600
      Left            =   2280
      TabIndex        =   21
      Top             =   3120
      Width           =   2000
   End
   Begin VB.CommandButton Command21 
      Caption         =   "Imprime Cabecera Planiilla"
      Height          =   600
      Left            =   2280
      TabIndex        =   20
      Top             =   2520
      Width           =   2000
   End
   Begin VB.CommandButton Command20 
      Caption         =   "Imprime Cabecera de Planilla Oficial"
      Height          =   600
      Left            =   2280
      TabIndex        =   19
      Top             =   1920
      Width           =   2000
   End
   Begin VB.CommandButton Command19 
      Caption         =   "Command19"
      Height          =   375
      Left            =   2280
      TabIndex        =   18
      Top             =   1560
      Width           =   2000
   End
   Begin VB.CommandButton Command18 
      Caption         =   "Imprime CTS"
      Height          =   495
      Left            =   2280
      TabIndex        =   17
      Top             =   1080
      Width           =   2000
   End
   Begin VB.CommandButton Command17 
      Caption         =   "Cargo"
      Height          =   495
      Left            =   2280
      TabIndex        =   16
      Top             =   600
      Width           =   2000
   End
   Begin VB.CommandButton Command16 
      Caption         =   "Base Impuestos"
      Height          =   495
      Left            =   2280
      TabIndex        =   15
      Top             =   120
      Width           =   2000
   End
   Begin VB.CommandButton Command15 
      Caption         =   "Detalle Semanal Conceptos"
      Height          =   495
      Left            =   100
      TabIndex        =   14
      Top             =   6720
      Width           =   2000
   End
   Begin VB.CommandButton Command14 
      Caption         =   "Utilidades"
      Height          =   495
      Left            =   100
      TabIndex        =   13
      Top             =   6240
      Width           =   2000
   End
   Begin VB.CommandButton Command13 
      Caption         =   "Afp"
      Height          =   495
      Left            =   100
      TabIndex        =   12
      Top             =   5760
      Width           =   2000
   End
   Begin VB.CommandButton Command12 
      Caption         =   "Comprobante"
      Height          =   495
      Left            =   100
      TabIndex        =   10
      Top             =   5280
      Width           =   2000
   End
   Begin VB.CommandButton Command11 
      Caption         =   "&Conceptos Fijos"
      Height          =   495
      Left            =   100
      TabIndex        =   11
      Top             =   4800
      Width           =   2000
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Horas"
      Height          =   495
      Left            =   100
      TabIndex        =   9
      Top             =   4320
      Width           =   2000
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Generacion De Planilla"
      Height          =   495
      Left            =   100
      TabIndex        =   8
      Top             =   3840
      Width           =   2000
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Ctta Corriente"
      Height          =   495
      Left            =   100
      TabIndex        =   7
      Top             =   3360
      Width           =   2000
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Trabajador"
      Height          =   495
      Left            =   100
      TabIndex        =   6
      Top             =   2880
      Width           =   2000
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Planilla Detallada"
      Height          =   495
      Left            =   100
      TabIndex        =   5
      Top             =   2430
      Width           =   2000
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Cancelaciones"
      Height          =   375
      Left            =   100
      TabIndex        =   4
      Top             =   2040
      Width           =   2000
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Vacaciones"
      Height          =   495
      Left            =   100
      TabIndex        =   3
      Top             =   1560
      Width           =   2000
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Plan Anual"
      Height          =   495
      Left            =   100
      TabIndex        =   1
      Top             =   1080
      Width           =   2000
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Conceptos"
      Height          =   495
      Left            =   100
      TabIndex        =   2
      Top             =   600
      Width           =   2000
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Reporte Costos"
      Height          =   495
      Left            =   90
      TabIndex        =   0
      Top             =   150
      Width           =   2000
   End
End
Attribute VB_Name = "Frm_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Frm_RptCostos.Show 1
'Frm_Toolbar.Buttom (1)

End Sub

Private Sub Command10_Click()
Frm_Show_RegistroHoras.Show 1
End Sub

Private Sub Command100_Click()
Frm_Resumen_Ingresos_Por_Rango.Show 1
End Sub

Private Sub Command101_Click()
Frm_RptIndiceVariacionEmpleo.Show 1
End Sub

Private Sub Command102_Click()
FrmImpFotocheck.Show 1
End Sub

Private Sub Command103_Click()
FrmRptCambioRegimenPension.Show 1
End Sub

Private Sub Command104_Click()
Frm_PlanillaResumenGerencial.Show 1
End Sub

Private Sub Command105_Click()
FrmCierreAsistencia.Show 1
End Sub

Private Sub Command106_Click()
Frm_MantenimientoPorcentajeLBS.Show 1
End Sub

Private Sub Command107_Click()
frmRptDescuentosPlanilla.Show 1
End Sub

Private Sub Command108_Click()
frmRptHorasExtrasPlanilla.Show 1
End Sub

Private Sub Command109_Click()
frm_Show_GenerarPlanillaExtra.Show 1
End Sub

Private Sub Command11_Click()
Frm_Show_Conceptos_Fijos.Show 1
End Sub

Private Sub Command110_Click()
Frm_RptProvisionesContables.Show 1
End Sub

Private Sub Command111_Click()
Frm_RptRatioVacaciones.Show 1
End Sub

Private Sub Command112_Click()
Frm_ProcesaBonosHuachipa.Show 1
End Sub

Private Sub Command113_Click()
FrmAsignarTrabajadorBonos.Show 1
End Sub

Private Sub Command114_Click()
FrmTrabajadorDescuentoComedor.Show 1
End Sub

Private Sub Command115_Click()
Frm_MantenimientoTrabajadoresEPS.Show 1
End Sub

Private Sub Command116_Click()
frmregistrarequisitoriado3.Show 1
End Sub

Private Sub Command117_Click()
Frm_RptBonoPorReconocimiento.Show 1
End Sub

Private Sub Command118_Click()
Frm_Amonestacion_Masiva.Show 1
End Sub

Private Sub Command12_Click()
Frm_Comprobante_Retenciones.Show 1
End Sub

Private Sub Command13_Click()
FrmMante_Afp.Show 1
End Sub

Private Sub Command14_Click()
Frm_Utilidades_Cotton.Show 1
End Sub

Private Sub Command15_Click()
Frm_Detalle_Semanal.Show 1
End Sub

Private Sub Command16_Click()
Frm_Base_Imponible_Impuestos.Show 1
End Sub

Private Sub Command17_Click()
Frm_ShowMante_Cargos.Show 1
End Sub

Private Sub Command18_Click()
  FrmCTS.Show 1
End Sub

Private Sub Command19_Click()
FrmRptPromedioHorasTrab.Show 1
End Sub

Private Sub Command2_Click()
FrmManteConceptos.Show 1
End Sub

Private Sub Command20_Click()
    Load frmImpCabecPlanillaOficial
    frmImpCabecPlanillaOficial.Show vbModal
    Set frmImpCabecPlanillaOficial = Nothing
End Sub

Private Sub Command22_Click()
  Frm_ShowQuinta.Show 1
End Sub

Private Sub Command23_Click()
Frm_Sueldos_Basicos.Show 1
End Sub

Private Sub Command24_Click()
Frm_Comparativo.Show 1
End Sub

Private Sub Command25_Click()
FrmMuestraTrabajadoresCesados.Show 1

End Sub

Private Sub Command26_Click()
Frm_SobretiempoMayores.Show 1
End Sub

Private Sub Command27_Click()
    Load frmCalculoCTS
    frmCalculoCTS.Show vbModal
    Set frmCalculoCTS = Nothing
End Sub

Private Sub Command28_Click()
Frm_Cargos_Trabajadores.Show 1
End Sub

Private Sub Command29_Click()
frm_Regularizacion_Marcaciones_Cotton_Bell.Show 1
End Sub

Private Sub Command3_Click()
Frm_Show_PlanVacaciones.Show 1
End Sub

Private Sub Command30_Click()
 Frm_MantenimientoSubsidios.Show 1
End Sub

Private Sub Command31_Click()
frmMantenimientoUnidad_Referencial.Show 1
End Sub



Private Sub Command33_Click()
Frm_MantenimientoTipoTrabajadores.Show 1
End Sub

Private Sub Command34_Click()
Frm_MantenimientoTipoPension.Show 1
End Sub

Private Sub Command35_Click()
  Frm_Show_LineaCredPersonal.Show 1
End Sub

Private Sub Command36_Click()
Frm_MantenimientoTipoDocPatermidad.Show 1
End Sub

Private Sub Command37_Click()
Frm_MantenimientoMotivoBajaDerechohabiente.Show 1
End Sub

Private Sub Command38_Click()
Frm_GenerarArchivoRTPS.Show 1

End Sub

Private Sub Command39_Click()
frm_AFP_Liquidacion_Anual.Show 1
End Sub

Private Sub Command4_Click()
Frm_ShowVacaciones.Show 1
End Sub

Private Sub Command40_Click()
frmCasillerosPorFabrica.Show

End Sub

Private Sub Command41_Click()
frm_MantePrestadoresServicios.Show 1
End Sub

Private Sub Command42_Click()
Frm_MantenimientoFamiliar.Show 1
End Sub

Private Sub Command43_Click()
frmAjusteMensualObrerosCotton.Show 1
End Sub

Private Sub Command44_Click()
Frm_Cargos_Trabajadores.txtFabrica = "001"
Frm_Cargos_Trabajadores.Show 1
End Sub

Private Sub Command46_Click()
    frm_Mantenimiento_Ubigeo.Show 1
End Sub

Private Sub Command47_Click()
frmMantenimientoRemuneracionesAfectoConceptos.Show 1
End Sub

Private Sub Command48_Click()
Frm_Adiciona_Feriados.Show 1
End Sub

Private Sub Command49_Click()
frm_RptCostosLiq.Show 1
End Sub

Private Sub Command5_Click()
Frm_VacCancelaciones.Show 1
End Sub

Private Sub Command50_Click()
    frmConceptosPlanillaxRangoPeriodo.Show 1
End Sub

Private Sub Command51_Click()
    frmRhFeriados.Show 1
End Sub

Private Sub Command52_Click()
frm_RptVacaciones.Show 1
End Sub

Private Sub Command53_Click()
frm_RTPSConsistencias.Show 1
End Sub

Private Sub Command54_Click()
FrmMantenimientoASConceptos.Show 1
End Sub

Private Sub Command55_Click()
Frm_RptPrestamos.Show 1
End Sub

Private Sub Command56_Click()
frmMarcacionesSinProceso.Show 1
End Sub

Private Sub Command57_Click()
FrmTransVentasTienda.Show 1
End Sub

Private Sub Command58_Click()
    Frm_RptAdelantoSueldoSalario.Show 1
End Sub

Private Sub Command59_Click()
    Frm_RptPromedioSemestralTrabajadores.Show 1
End Sub

Private Sub Command6_Click()
frm_show_planilla_Resumida.Show 1
End Sub

Private Sub Command60_Click()
'    frmRH_ManSobreTiempoCenCos.Show 1
End Sub

Private Sub Command61_Click()
    frmRptProvisionesContables.Show 1
End Sub

Private Sub Command62_Click()
    Frm_Show_Conceptos_Fijos.Show 1
End Sub

Private Sub Command63_Click()
    frmNuevoTrabajador.Show 1
End Sub

Private Sub Command64_Click()
    frm_Show_GenerarPlanilla.Show 1
End Sub



Private Sub Command65_Click()
    frm_Show_Calculo5ta.Show 1
End Sub

Private Sub Command66_Click()
    frm_Show_GenerarPlanilla.Show 1
End Sub

Private Sub Command67_Click()
Frm_fotocheck.Show 1
End Sub
Private Sub Command68_Click()
FrmManCentro_Costo.Show 1
End Sub

Private Sub Command69_Click()
FrmCargaCuentasHaberes_cts.Show 1
End Sub

Private Sub Command7_Click()
Frm_DatosTrabajador.Show 1
End Sub

Private Sub Command70_Click()
frmProvisionVacaciones.Show 1

End Sub

Private Sub Command71_Click()
    Frm_AnaVacTrab.Show 1
End Sub

Private Sub Command72_Click()
    Frm_RptCostosEspec.Show 1
End Sub

Private Sub Command73_Click()
    FrmPago_Planillas.Show 1
End Sub

Private Sub Command74_Click()
    Frm_Lectura_Permisos.Show 1
End Sub

Private Sub Command75_Click()
    frm_showPlanillaTolerancia.Show 1
End Sub

Private Sub Command76_Click()
    frmSueldosBasicosTrabajadores.Show 1
End Sub

Private Sub Command77_Click()
    frmConsultaTrabajador.Show 1
End Sub

Private Sub Command78_Click()
    frm_Show_GenerarUtilidades.Show 1
End Sub

Private Sub Command79_Click()
FrmMadreGestante.Show 1
End Sub

Private Sub Command8_Click()
    Frm_Show_cttaPersonal.Show 1
End Sub

Private Sub Command80_Click()
 Frm_Reporte_Variacion_Empleo_Anual.Show 1
End Sub

Private Sub Command81_Click()
Frm_Amonestaciones_Suspenciones.Show 1
End Sub

Private Sub Command82_Click()
Frm_GenerarArchivoRTPS_TREG.Show 1
End Sub

Private Sub Command83_Click()
Frm_MantenimientoSubsidios.Show 1
End Sub

Private Sub Command84_Click()
Frm_Mantenimiento_Amonestaciones.Show 1
End Sub

Private Sub Command85_Click()
Frm_Proviciones_Trabajadores.Show 1
End Sub

Private Sub Command86_Click()
Frm_Mantenimiento_Permisos.Show 1
End Sub

Private Sub Command87_Click()
    FrmRptResumenIngresosPorPeriodo.Show 1
End Sub

Private Sub Command88_Click()
    frmRptMuestraHorasExtrasArea.Show 1
End Sub

Private Sub Command89_Click()
    frm_show_planilla_Resumida_Manten.Show 1
End Sub

Private Sub Command9_Click()
    frm_Show_GenerarPlanilla.Show 1
End Sub

Private Sub Command90_Click()
    frm_Show_GenerarPlanillaBono.Show 1
End Sub

Private Sub Command91_Click()
    FrmCalculoSubsidio.Show 1
End Sub

Private Sub Command92_Click()
    Frm_Planilla_Detallada_Por_Semana.Show 1
End Sub

Private Sub Command93_Click()
Frm_Reporte_Marcaciones.Show 1
End Sub

Private Sub Command94_Click()
    Frm_RptIndiceAusentismoPersonal.Show 1
End Sub

Private Sub Command95_Click()
    Frm_RptInasistencia_Tardanza.Show 1
End Sub

Private Sub Command96_Click()
    Frm_Planilla_Ingresos_Por_Rango.Show 1
End Sub

Private Sub Command97_Click()
    Frm_Mantenimiento_Articulo_Amonestacion.Show 1
End Sub

Private Sub Command98_Click()
    Frm_SeguimientoLegajos.Show 1
End Sub

Private Sub Command99_Click()
    Frm_RptSeguimientoLegajos.Show 1
End Sub

Private Sub Form_Load()

'cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=ATESIS04;uid=sa;pwd=1234567890"""
'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=ONLY_STAR;Data Source=ATESIS04;uid=sa;pwd=1234567890"""

''cSEGURIDAD = "Provider=SQLOLEDB.1;Uid=sa;Pwd=1234567890;Initial Catalog=SEGURIDAD;Data Source=SERVERDATA"
''cCONNECT = "Provider=SQLOLEDB.1;Uid=sa;Pwd=1234567890;Initial Catalog=ONLY_STAR;Data Source=SERVERDATA"

'vusu = "sistemas"
'vemp = "01"

''''''''''''''

'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=ASISTENCIA030221;Data Source=192.168.1.37"
cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=ASISTENCIA;Data Source=192.168.1.9"
cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=seguridad;Data Source=SERVERDATA"

'cCONNECT = "Provider=SQLOLEDB.1;Persist Security Info=False;Initial Catalog=ONLY_STAR;Data Source=SERVERDATA;uid=sa;pwd=1234567890"
'cSEGURIDAD = "Provider=SQLOLEDB.1;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=SERVERDATA;uid=sa;pwd=1234567890"

    vper = "0001" 'PERFIL DE SISTEMAS

    vemp = "03"
    vemp1 = "07"
    vusu = "SISTEMAS" 'USUA
    vper = "0001"

'vRuta = App.Path
vRuta = "C:\Gestion de Pedidos"
''''''''''''''

End Sub
