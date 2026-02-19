VERSION 5.00
Begin VB.Form MBCapturaInteres 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura"
   ClientHeight    =   1710
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7935
   Icon            =   "SisCasaEmpeño9905.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1710
   ScaleWidth      =   7935
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   1620
      TabIndex        =   1
      Top             =   900
      Width           =   6195
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1620
      TabIndex        =   0
      Top             =   540
      Width           =   855
   End
   Begin VB.Label Titulo2 
      Caption         =   "Motivo del Cambio:"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   960
      Width           =   1935
   End
   Begin VB.Label Titulo1 
      Caption         =   "Nueva Comisión:"
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   600
      Width           =   1935
   End
   Begin VB.Label Label8 
      Caption         =   "[ESC] para Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   180
      TabIndex        =   3
      Top             =   1320
      Width           =   2655
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "NUEVA COMISION"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   7695
   End
End
Attribute VB_Name = "MBCapturaInteres"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaInteres
'   ARCHIVO     : SisCasaEmpeño9905.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE NUEVO INTERES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CantidadPASO = 0
       MotivoPASO = "*"
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 1 Then
          '----- Valido Importe con más de 1 Punto DECIMAL
          If ValidaPuntos(Campo(0).Text) = "SI" Then
             MensajeError "El Importe de la COMISION es Inválido porque tiene más de 1 Punto Decimal"
             Campo(0).BackColor = YELLOW
             Campo(0).SelStart = 0
             Campo(0).SelLength = Len(Campo(0).Text)
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido que exista el Motivo del Cambio
          If Len(Trim(Campo(1).Text)) = 0 Then
             MensajeError "Debe de Existir el Motivo del Cambio de la Tasa de Interes"
             Campo(1).SetFocus
             Exit Sub
          End If
          '----- Guardo Valores Temporales
          CantidadPASO = Val(Campo(0).Text)
          MotivoPASO = Campo(1).Text
          Unload Me
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 6
    Campo(1).MaxLength = 60
    Campo(0).Text = CantidadPASO
    Screen.MousePointer = 0
End Sub
