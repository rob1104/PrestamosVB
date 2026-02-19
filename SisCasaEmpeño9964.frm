VERSION 5.00
Begin VB.Form MBValidacionCambiatePagos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Nuevo Préstamo por Cambio a Pagos"
   ClientHeight    =   6660
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5685
   Icon            =   "SisCasaEmpeño9964.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6660
   ScaleWidth      =   5685
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FPeriodo 
      Height          =   6615
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   5595
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   2640
         TabIndex        =   0
         Top             =   6000
         Width           =   1395
      End
      Begin VB.CommandButton Cancelar 
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   4080
         TabIndex        =   1
         Top             =   6000
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "CAMBIO A PAGOS"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   240
         TabIndex        =   21
         Top             =   300
         Width           =   4995
      End
      Begin VB.Label Total 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   20
         Top             =   5400
         Width           =   2715
      End
      Begin VB.Label UltimoPago 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   19
         Top             =   4860
         Width           =   2715
      End
      Begin VB.Label PagoPlazo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   18
         Top             =   4320
         Width           =   2715
      End
      Begin VB.Label Interes 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   17
         Top             =   3780
         Width           =   2715
      End
      Begin VB.Label ValorComercial 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   16
         Top             =   3240
         Width           =   2715
      End
      Begin VB.Label Prestamo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   15
         Top             =   2700
         Width           =   2715
      End
      Begin VB.Label Pagos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   14
         Top             =   2160
         Width           =   1035
      End
      Begin VB.Label TipoPago 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   13
         Top             =   1620
         Width           =   2715
      End
      Begin VB.Label Plazo 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2640
         TabIndex        =   12
         Top             =   1080
         Width           =   2715
      End
      Begin VB.Label Label18 
         Caption         =   "Valor del Préstamo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   2820
         Width           =   3495
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   1740
         Width           =   3555
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   1200
         Width           =   3255
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   2
         Left            =   240
         TabIndex        =   3
         Top             =   2280
         Width           =   3735
      End
      Begin VB.Label Label19 
         Caption         =   "Valor Comercial:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   3360
         Width           =   3975
      End
      Begin VB.Label Label20 
         Caption         =   "% de Comisión:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   3900
         Width           =   3855
      End
      Begin VB.Label Label22 
         Caption         =   "Pago:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   240
         TabIndex        =   7
         Top             =   4440
         Width           =   3855
      End
      Begin VB.Label Label21 
         Caption         =   "Ultimo Pago:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   4980
         Width           =   3975
      End
      Begin VB.Label Label10 
         Caption         =   "Total a Pagar:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   240
         TabIndex        =   6
         Top             =   5520
         Width           =   4275
      End
   End
End
Attribute VB_Name = "MBValidacionCambiatePagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBValidacionCambiatePagos
'   ARCHIVO     : SisCasaEmpeño9964.frm
'   FUNCION     : OPCIONES: BOLETAS: VALIDACION DEL NUEVO PRESTAMO DE CAMBIO A PAGOS
'   FECHA INICIO: 15-JUN-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Aceptar
    SwESCAPE = True
    Unload Me
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    SwESCAPE = False
    Unload Me
End Sub
