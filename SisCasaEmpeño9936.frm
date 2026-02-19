VERSION 5.00
Begin VB.Form MEBusqueda 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Captura"
   ClientHeight    =   690
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   6630
   ClipControls    =   0   'False
   Icon            =   "SisCasaEmpeño9936.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   690
   ScaleWidth      =   6630
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Busca 
      Height          =   315
      Left            =   840
      TabIndex        =   0
      Top             =   180
      Width           =   5535
   End
   Begin VB.Label Label1 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   180
      TabIndex        =   1
      Top             =   240
      Width           =   915
   End
End
Attribute VB_Name = "MEBusqueda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEBusqueda
'   ARCHIVO     : SisCasaEmpeño9936.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: CAPTURA DE PALABRA A BUSCAR
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Busca_GotFocus()
    Busca.BackColor = YELLOW
    Busca.SelStart = 0
    Busca.SelLength = Len(Busca.Text)
End Sub
Private Sub Busca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       PalabraBuscar = ""
       Unload Me
    End If
End Sub
Private Sub Busca_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       PalabraBuscar = Busca.Text
       Unload Me
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Busca_LostFocus()
    Busca.BackColor = WHITE
End Sub

