VERSION 5.00
Begin VB.Form MEMuestraArchivo 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Muestra Archivo"
   ClientHeight    =   4785
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   9135
   ClipControls    =   0   'False
   Icon            =   "SisCasaEmpeño9938.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4785
   ScaleWidth      =   9135
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Salir 
      Caption         =   "&Salir"
      Height          =   975
      Left            =   2580
      Picture         =   "SisCasaEmpeño9938.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir"
      Top             =   3720
      Width           =   2355
   End
   Begin VB.CommandButton Explorador 
      Caption         =   "&Abrir Explorador de Windows"
      Height          =   975
      Left            =   180
      Picture         =   "SisCasaEmpeño9938.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Localizar Archivo Generado"
      Top             =   3720
      Width           =   2355
   End
   Begin VB.Label Label1 
      Caption         =   "Se Generó el Archivo Siguiente:"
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
      Height          =   375
      Left            =   180
      TabIndex        =   3
      Top             =   120
      Width           =   8775
   End
   Begin VB.Label Archivo 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   2835
      Left            =   180
      TabIndex        =   2
      Top             =   720
      Width           =   8775
   End
End
Attribute VB_Name = "MEMuestraArchivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEMuestraArchivo
'   ARCHIVO     : SisCasaEmpeño9938.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: MUESTRA ARCHIVO EN EL DISCO DE LA MAQUINA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim retVal
Private Sub Explorador_Click()
    retVal = Shell("Explorer " + RutaEXPORTADOS, 1)
End Sub
Private Sub Salir_Click()
    Unload Me
End Sub
