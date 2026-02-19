VERSION 5.00
Begin VB.Form MBPagoRealizado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Aviso"
   ClientHeight    =   4185
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11280
   Icon            =   "SisCasaEmpeño9910.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4185
   ScaleWidth      =   11280
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label LCambio 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   27.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   855
      Left            =   -60
      TabIndex        =   1
      Top             =   2580
      Width           =   11295
   End
   Begin VB.Label LTitulo 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   48
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   2595
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11235
   End
End
Attribute VB_Name = "MBPagoRealizado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBPagoRealizado
'   ARCHIVO     : SisCasaEmpeño9910.frm
'   FUNCION     : OPCIONES: BOLETAS: MENSAJE DE PAGO EFECTUADO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    Unload Me
End Sub

