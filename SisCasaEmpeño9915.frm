VERSION 5.00
Begin VB.Form MBMensajeBoletaReportada 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Boleta Reportada"
   ClientHeight    =   4965
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7395
   Icon            =   "SisCasaEmpeño9915.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4965
   ScaleWidth      =   7395
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   615
      Left            =   60
      TabIndex        =   0
      Top             =   4260
      Width           =   1875
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      Caption         =   $"SisCasaEmpeño9915.frx":030A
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
      Height          =   3975
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   7155
   End
End
Attribute VB_Name = "MBMensajeBoletaReportada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBMensajeBoletaReportada
'   ARCHIVO     : SisCasaEmpeño9915.frm
'   FUNCION     : OPCIONES: BOLETAS: DESPLIEGA MENSAJE DE BOLETA REPORTADA (BLOQUEADA)
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    Unload Me
End Sub
Private Sub Form_Load()
    Screen.MousePointer = 0
End Sub
