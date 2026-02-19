VERSION 5.00
Begin VB.Form MEMuestraFolioMostrador 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Nota de Mostrador"
   ClientHeight    =   4935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7020
   Icon            =   "SisCasaEmpeño9933.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   7020
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   4380
      Width           =   1335
   End
   Begin VB.Label TImporte 
      Alignment       =   2  'Center
      Caption         =   "Total Nota de Mostrador"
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
      Left            =   60
      TabIndex        =   4
      Top             =   2160
      Width           =   6975
   End
   Begin VB.Label LTotal 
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
      Height          =   1275
      Left            =   60
      TabIndex        =   3
      Top             =   2940
      Width           =   6975
   End
   Begin VB.Label LFolio 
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
      Left            =   60
      TabIndex        =   2
      Top             =   960
      Width           =   6975
   End
   Begin VB.Label TFolio 
      Alignment       =   2  'Center
      Caption         =   "Nota de Mostrador"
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
      Height          =   675
      Left            =   60
      TabIndex        =   1
      Top             =   120
      Width           =   6975
   End
End
Attribute VB_Name = "MEMuestraFolioMostrador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEMuestraFolioMostrador
'   ARCHIVO     : SisCasaEmpeño9933.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: MUESTRA FOLIO DE NOTA DE MOSTRADOR
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    Unload Me
End Sub
