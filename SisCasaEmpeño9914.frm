VERSION 5.00
Begin VB.Form MBBoletaAsignada 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Boleta Asignada"
   ClientHeight    =   5265
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8205
   Icon            =   "SisCasaEmpeño9914.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   8205
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   615
      Left            =   120
      TabIndex        =   0
      Top             =   4560
      Width           =   1635
   End
   Begin VB.Label LMetodo 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   675
      Left            =   0
      TabIndex        =   5
      Top             =   60
      Width           =   8175
   End
   Begin VB.Label LPrestamo 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   36
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   1755
      Left            =   0
      TabIndex        =   4
      Top             =   2640
      Width           =   8235
   End
   Begin VB.Label LImporte 
      Alignment       =   2  'Center
      Caption         =   "Importe del Préstamo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   615
      Left            =   -60
      TabIndex        =   3
      Top             =   1980
      Width           =   8235
   End
   Begin VB.Label LFolio 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   36
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   735
      Left            =   0
      TabIndex        =   2
      Top             =   1200
      Width           =   8235
   End
   Begin VB.Label LTitulo 
      Alignment       =   2  'Center
      Caption         =   "El Número de Folio asignado a la Boleta es"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   375
      Left            =   -60
      TabIndex        =   1
      Top             =   780
      Width           =   8235
   End
End
Attribute VB_Name = "MBBoletaAsignada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBBoletaAsignada
'   ARCHIVO     : SisCasaEmpeño9914.frm
'   FUNCION     : OPCIONES: BOLETAS: DESPLIEGA BOLETA ASIGNADA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    Unload Me
End Sub
