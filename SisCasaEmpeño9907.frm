VERSION 5.00
Begin VB.Form MBAceptarPago 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Aceptar Pago"
   ClientHeight    =   1605
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6990
   Icon            =   "SisCasaEmpeño9907.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1605
   ScaleWidth      =   6990
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Index           =   0
      Left            =   4020
      TabIndex        =   0
      Top             =   840
      Width           =   2895
   End
   Begin VB.Label LTotal 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   4020
      TabIndex        =   3
      Top             =   180
      Width           =   2895
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Importe Recibido:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   900
      Width           =   3735
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Total a Pagar:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   120
      TabIndex        =   1
      Top             =   240
      Width           =   3735
   End
End
Attribute VB_Name = "MBAceptarPago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBAceptarPago
'   ARCHIVO     : SisCasaEmpeño9907.frm
'   FUNCION     : OPCIONES: BOLETAS: ACEPTAR PAGOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CantidadPASO = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Importe con más de 1 Punto DECIMAL
       If ValidaPuntos(Campo(0).Text) = "SI" Then
          MensajeError "El Importe es Inválido porque tiene más de 1 Punto Decimal"
          Campo(0).SelStart = 0
          Campo(0).SelLength = Len(Campo(0).Text)
          Campo(0).SetFocus
          Exit Sub
       End If
       CantidadPASO = Val(Campo(0).Text)
       Unload Me
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 14
    Campo(0).Text = "0.00"
    Screen.MousePointer = 0
End Sub
