VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Saldos_Mercaderia 
   Caption         =   "Saldos Mercaderia"
   ClientHeight    =   8190
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10635
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   10635
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8040
      TabIndex        =   3
      Top             =   7440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Saldos_Mercaderia.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   6015
      Left            =   0
      TabIndex        =   1
      Top             =   1440
      Width           =   10575
      Begin GridEX20.GridEX GridEX1 
         Height          =   5655
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   10335
         _ExtentX        =   18230
         _ExtentY        =   9975
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ScrollToolTipColumn=   ""
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Saldos_Mercaderia.frx":0096
         Column(2)       =   "Frm_Saldos_Mercaderia.frx":015E
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Saldos_Mercaderia.frx":0202
         FormatStyle(2)  =   "Frm_Saldos_Mercaderia.frx":033A
         FormatStyle(3)  =   "Frm_Saldos_Mercaderia.frx":03EA
         FormatStyle(4)  =   "Frm_Saldos_Mercaderia.frx":049E
         FormatStyle(5)  =   "Frm_Saldos_Mercaderia.frx":0576
         FormatStyle(6)  =   "Frm_Saldos_Mercaderia.frx":062E
         ImageCount      =   0
         PrinterProperties=   "Frm_Saldos_Mercaderia.frx":070E
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10575
      Begin VB.TextBox Txt_Tipo 
         Height          =   285
         Left            =   3240
         TabIndex        =   13
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox Txt_Planilla 
         Height          =   285
         Left            =   3960
         TabIndex        =   12
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Height          =   285
         Left            =   3960
         TabIndex        =   11
         Top             =   255
         Width           =   3705
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   3240
         MaxLength       =   3
         TabIndex        =   10
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Trabajador 
         Height          =   285
         Left            =   4515
         TabIndex        =   9
         Top             =   975
         Width           =   3105
      End
      Begin VB.TextBox TxtCod_Trabajador 
         Height          =   285
         Left            =   3675
         MaxLength       =   4
         TabIndex        =   8
         Top             =   975
         Width           =   780
      End
      Begin VB.TextBox TxtTip_Trabajador 
         Height          =   285
         Left            =   3240
         MaxLength       =   1
         TabIndex        =   7
         Top             =   975
         Width           =   420
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Planilla"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   1455
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   9120
         TabIndex        =   4
         Top             =   480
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Planilla"
         Height          =   195
         Left            =   1920
         TabIndex        =   16
         Top             =   600
         Width           =   495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica:"
         Height          =   195
         Left            =   1920
         TabIndex        =   15
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Trabajador:"
         Height          =   195
         Left            =   1920
         TabIndex        =   14
         Top             =   960
         Width           =   810
      End
   End
End
Attribute VB_Name = "Frm_Saldos_Mercaderia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "TRANSFERIR"

Case "SALIR"
    Unload Me
End Select

    


End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
    
End Select
End Sub
