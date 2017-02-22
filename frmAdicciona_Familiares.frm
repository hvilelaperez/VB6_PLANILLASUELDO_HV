VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAdicciona_Familiares 
   Caption         =   "Nuevo Familiar"
   ClientHeight    =   8130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8895
   LinkTopic       =   "Form1"
   ScaleHeight     =   8130
   ScaleWidth      =   8895
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   7455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8655
      Begin VB.Frame Frame3 
         Height          =   855
         Left            =   240
         TabIndex        =   20
         Top             =   3240
         Width           =   8055
         Begin VB.CheckBox Check1 
            Caption         =   "Trabaja Empresa"
            Height          =   255
            Left            =   120
            TabIndex        =   24
            Top             =   360
            Width           =   1815
         End
         Begin VB.CheckBox Chk_Pdt 
            Caption         =   "Autorizado PDT"
            Height          =   255
            Left            =   1920
            TabIndex        =   23
            Top             =   360
            Width           =   1815
         End
         Begin VB.CheckBox Check3 
            Caption         =   "Autorizado Por Gerencia"
            Height          =   255
            Left            =   3480
            TabIndex        =   22
            Top             =   360
            Width           =   2415
         End
         Begin VB.CheckBox Check2 
            Caption         =   "Depende De Usted"
            Height          =   255
            Left            =   6000
            TabIndex        =   21
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.TextBox txtNroDocIdentidad 
         Height          =   285
         Left            =   1560
         TabIndex        =   18
         Top             =   2835
         Width           =   2295
      End
      Begin VB.OptionButton optMasculino 
         Caption         =   "Masculino"
         Height          =   240
         Left            =   3840
         TabIndex        =   16
         Top             =   1920
         Width           =   1200
      End
      Begin VB.OptionButton optFemenino 
         Caption         =   "Femenino"
         Height          =   240
         Left            =   5160
         TabIndex        =   15
         Top             =   1920
         Width           =   1200
      End
      Begin VB.TextBox txtCodGradoInstruccion 
         Height          =   285
         Left            =   1560
         TabIndex        =   13
         Top             =   2400
         Width           =   615
      End
      Begin VB.TextBox txtDesGradoInstruccion 
         Height          =   285
         Left            =   2235
         TabIndex        =   12
         Top             =   2400
         Width           =   3435
      End
      Begin VB.TextBox txtCodParentesco 
         Height          =   285
         Left            =   1560
         TabIndex        =   8
         Top             =   1440
         Width           =   615
      End
      Begin VB.TextBox txtDesParentesco 
         Height          =   285
         Left            =   2235
         TabIndex        =   7
         Top             =   1440
         Width           =   3435
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1560
         TabIndex        =   6
         Top             =   1020
         Width           =   4095
      End
      Begin VB.TextBox txt_ApellidoMaterno 
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Top             =   600
         Width           =   2295
      End
      Begin VB.TextBox txt_ApellidoPaterno 
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Top             =   200
         Width           =   2295
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1800
         TabIndex        =   10
         Top             =   1920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   23789569
         CurrentDate     =   38785
      End
      Begin VB.Label Label7 
         Caption         =   "Nro Doc. Ident."
         Height          =   255
         Left            =   240
         TabIndex        =   19
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Sexo"
         Height          =   195
         Left            =   3240
         TabIndex        =   17
         Top             =   1920
         Width           =   360
      End
      Begin VB.Label Label5 
         Caption         =   "Grado Instruccion"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   2415
         Width           =   1335
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Nacimiento"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1920
         Width           =   1290
      End
      Begin VB.Label Label6 
         Caption         =   "Tipo Parentesco"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1455
         Width           =   1335
      End
      Begin VB.Label Label3 
         Caption         =   "Nombres"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1040
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Apellido Materno"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   645
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Apellido Paterno"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmAdicciona_Familiares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
