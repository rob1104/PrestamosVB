VERSION 5.00
Begin VB.Form MBMuestraComentarioPlazo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Muestra Comentario del Plazo"
   ClientHeight    =   4680
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9810
   Icon            =   "SisCasaEmpeño9957.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4680
   ScaleWidth      =   9810
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   4140
      Width           =   1335
   End
   Begin VB.Label LComentario 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   3915
      Left            =   60
      TabIndex        =   1
      Top             =   120
      Width           =   9675
   End
End
Attribute VB_Name = "MBMuestraComentarioPlazo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBMuestraComentarioPlazo
'   ARCHIVO     : SisCasaEmpeño9957.frm
'   FUNCION     : OPCIONES: BOLETAS: MUESTRA NUEVO FOLIO
'   FECHA INICIO: 20-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    Unload Me
End Sub
