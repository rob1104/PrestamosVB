VERSION 5.00
Begin VB.Form MBMuestraDolares 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5025
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7035
   Icon            =   "SisCasaEmpeño9927.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5025
   ScaleWidth      =   7035
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1440
      TabIndex        =   0
      Top             =   4500
      Width           =   1335
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   60
      TabIndex        =   1
      Top             =   4500
      Width           =   1335
   End
   Begin VB.Label Label4 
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
      ForeColor       =   &H00000000&
      Height          =   2535
      Left            =   0
      TabIndex        =   4
      Top             =   60
      Width           =   7035
   End
   Begin VB.Label LTotal 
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
      ForeColor       =   &H00000000&
      Height          =   795
      Left            =   0
      TabIndex        =   3
      Top             =   3600
      Width           =   7035
   End
   Begin VB.Label Label5 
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
      Height          =   915
      Left            =   0
      TabIndex        =   2
      Top             =   2640
      Width           =   7035
   End
End
Attribute VB_Name = "MBMuestraDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBMuestraDolares
'   ARCHIVO     : SisCasaEmpeño9927.frm
'   FUNCION     : OPCIONES: BOLETAS: MUESTRA MENSAJES VARIOS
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
Private Sub Cancelar_Click()
    '----- Cancelo
    SwESCAPE = False
    Unload Me
End Sub
