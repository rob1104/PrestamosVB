VERSION 5.00
Begin VB.Form MBMuestraBoleta 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Asignación de Folio"
   ClientHeight    =   3255
   ClientLeft      =   2580
   ClientTop       =   885
   ClientWidth     =   7035
   Icon            =   "SisCasaEmpeño9926.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3255
   ScaleWidth      =   7035
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   60
      TabIndex        =   0
      Top             =   2700
      Width           =   1335
   End
   Begin VB.Label LTitulo 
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
      ForeColor       =   &H00000000&
      Height          =   1395
      Left            =   0
      TabIndex        =   2
      Top             =   120
      Width           =   7035
   End
   Begin VB.Label LBoleta 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   1035
      Left            =   0
      TabIndex        =   1
      Top             =   1560
      Width           =   7035
   End
End
Attribute VB_Name = "MBMuestraBoleta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBMuestraBoleta
'   ARCHIVO     : SisCasaEmpeño9926.frm
'   FUNCION     : OPCIONES: BOLETAS: MUESTRA NUMEROS DE BOLETAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Acepto
    SwESCAPE = True
    Unload Me
End Sub
