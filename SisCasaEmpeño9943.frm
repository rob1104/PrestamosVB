VERSION 5.00
Begin VB.Form MBMuestraCandidato 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Candidato a Restructruación"
   ClientHeight    =   6285
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8490
   Icon            =   "SisCasaEmpeño9943.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   8490
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1440
      TabIndex        =   0
      Top             =   5700
      Width           =   1335
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   60
      TabIndex        =   1
      Top             =   5700
      Width           =   1335
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Caption         =   "El Cliente es un Candidato a la REESTRUCTURACION del Préstamo"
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
      Height          =   3435
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   8475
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
      Height          =   975
      Left            =   -180
      TabIndex        =   3
      Top             =   4560
      Width           =   8655
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      Caption         =   "Importe a Prestar"
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   36
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   1035
      Left            =   -60
      TabIndex        =   2
      Top             =   3480
      Width           =   8535
   End
End
Attribute VB_Name = "MBMuestraCandidato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBMuestraCandidato
'   ARCHIVO     : SisCasaEmpeño9926.frm
'   FUNCION     : OPCIONES: BOLETAS: MUESTRA MENSAJES VARIOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Acepto la Reestructuración
    SwESCAPE = True
    Unload Me
End Sub
Private Sub Cancelar_Click()
    '----- Cancelo la Reestructuración
    SwESCAPE = False
    Unload Me
End Sub
