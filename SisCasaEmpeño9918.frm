VERSION 5.00
Begin VB.Form MBValidacionAbonoCapital 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Nuevo Préstamo por Abono a Capital"
   ClientHeight    =   5055
   ClientLeft      =   6000
   ClientTop       =   885
   ClientWidth     =   5370
   Icon            =   "SisCasaEmpeño9918.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5055
   ScaleWidth      =   5370
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FPeriodo 
      Height          =   5115
      Left            =   0
      TabIndex        =   2
      Top             =   -60
      Width           =   5355
      Begin VB.CommandButton Cancelar 
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   1320
         TabIndex        =   1
         Top             =   4500
         Width           =   1095
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   120
         TabIndex        =   0
         Top             =   4500
         Width           =   1095
      End
      Begin VB.Image Image1 
         Height          =   660
         Left            =   1380
         Picture         =   "SisCasaEmpeño9918.frx":030A
         Top             =   240
         Width           =   2475
      End
      Begin VB.Label Vencimiento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   15
         Top             =   960
         Width           =   2295
      End
      Begin VB.Label Prestamo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   14
         Top             =   1920
         Width           =   2295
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
         Height          =   315
         Left            =   180
         TabIndex        =   13
         Top             =   1980
         Width           =   3255
      End
      Begin VB.Label Total 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   8
         Top             =   3840
         Width           =   2295
      End
      Begin VB.Label Comision 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   7
         Top             =   2880
         Width           =   2295
      End
      Begin VB.Label ValorComercial 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   6
         Top             =   2400
         Width           =   2295
      End
      Begin VB.Label Comisiones 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   5
         Top             =   3360
         Width           =   2295
      End
      Begin VB.Label TFechaVencimiento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   2880
         TabIndex        =   3
         Top             =   1440
         Width           =   2295
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha de Vencimiento:"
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
         Left            =   180
         TabIndex        =   4
         Top             =   1500
         Width           =   3255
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
         Height          =   315
         Left            =   180
         TabIndex        =   12
         Top             =   2460
         Width           =   2895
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
         Height          =   315
         Left            =   180
         TabIndex        =   11
         Top             =   2940
         Width           =   3015
      End
      Begin VB.Label Label22 
         Caption         =   "Comisiones:"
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
         TabIndex        =   10
         Top             =   3420
         Width           =   2955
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
         Left            =   180
         TabIndex        =   9
         Top             =   3900
         Width           =   2835
      End
      Begin VB.Label Label9 
         Caption         =   "Vencimiento a:"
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
         Left            =   180
         TabIndex        =   16
         Top             =   1020
         Width           =   3255
      End
   End
End
Attribute VB_Name = "MBValidacionAbonoCapital"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBValidacionAbonoCapital
'   ARCHIVO     : SisCasaEmpeño9930.frm
'   FUNCION     : OPCIONES: BOLETAS: VALIDACION DEL NUEVO PRESTAMO DEL ABONO A CAPITAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    SwESCAPE = True
    Unload Me
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    SwESCAPE = False
    Unload Me
End Sub
