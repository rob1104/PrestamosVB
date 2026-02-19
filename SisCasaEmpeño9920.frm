VERSION 5.00
Begin VB.Form MBCapturaPagosDolares 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Aceptar Pago de Dólares"
   ClientHeight    =   2580
   ClientLeft      =   2640
   ClientTop       =   4335
   ClientWidth     =   7650
   DrawMode        =   14  'Copy Pen
   Icon            =   "SisCasaEmpeño9920.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   2580
   ScaleWidth      =   7650
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Index           =   0
      Left            =   4740
      TabIndex        =   0
      Top             =   1980
      Width           =   2835
   End
   Begin VB.Image Image1 
      Height          =   660
      Left            =   2460
      Picture         =   "SisCasaEmpeño9920.frx":030A
      Top             =   120
      Width           =   2595
   End
   Begin VB.Label LTotal2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   4740
      TabIndex        =   5
      Top             =   1440
      Width           =   2835
   End
   Begin VB.Label LTotal1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   4740
      TabIndex        =   4
      Top             =   900
      Width           =   2835
   End
   Begin VB.Label Titulo4 
      Caption         =   "Importe Recibido:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   180
      TabIndex        =   3
      Top             =   2040
      Width           =   5295
   End
   Begin VB.Label Titulo3 
      Caption         =   "Total a Pagar:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   180
      TabIndex        =   1
      Top             =   1500
      Width           =   4995
   End
   Begin VB.Label Titulo2 
      Caption         =   "Cantidad de Dólares a Entregar:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   180
      TabIndex        =   2
      Top             =   960
      Width           =   5235
   End
End
Attribute VB_Name = "MBCapturaPagosDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaPagoDolares
'   ARCHIVO     : SisCasaEmpeño9920.frm
'   FUNCION     : OPCIONES: BOLETAS: ACEPTAR EL PAGO DE DOLARES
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
       CantidadPASO = Val(StripString(Campo(0).Text))
       Unload Me
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Form_Load()
    '----- Inicio de Forma
    Campo(0).MaxLength = 12
    Campo(0).Text = CantidadPASO
End Sub
