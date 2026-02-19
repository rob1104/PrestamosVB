VERSION 5.00
Begin VB.Form MECapturaDescuento 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Captura"
   ClientHeight    =   1935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8775
   Icon            =   "SisCasaEmpeño9932.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   8775
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   435
      Left            =   1440
      TabIndex        =   3
      Top             =   1380
      Width           =   1275
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   120
      TabIndex        =   2
      Top             =   1380
      Width           =   1275
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   1620
      TabIndex        =   1
      Top             =   900
      Width           =   7035
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1620
      TabIndex        =   0
      Top             =   540
      Width           =   1695
   End
   Begin VB.Label LManual 
      Caption         =   "Descuento:"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   6
      Top             =   600
      Width           =   2415
   End
   Begin VB.Label LManual 
      Caption         =   "Motivo Descuento:"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   2415
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAPTURA DE DESCUENTO EN VENTA DE ELECTRONICOS"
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
      TabIndex        =   4
      Top             =   120
      Width           =   8535
   End
End
Attribute VB_Name = "MECapturaDescuento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECapturaComisiones
'   ARCHIVO     : SisCasaEmpeño9932.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: CAPTURA DE DESCUENTO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(0).Text) = "SI" Then
       MensajeError "El Importe del DESCUENTO es Inválido porque tiene más de 1 Punto Decimal"
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Guardo Valores Temporales
    CantidadPASO = Val(Format(Campo(0).Text, "00000000000000.00"))
    MotivoPASO = Campo(1).Text
    Unload Me
    Exit Sub
End Sub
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
          '----- Valido que Exista el Motivo de Cambio
          If Len(Trim(Campo(1).Text)) = 0 Then
             MensajeError "Debe de existir el Motivo del Cambio"
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar Cambio de Comisiones
    CantidadPASO = 0
    MotivoPASO = "*"
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 12
    Campo(1).MaxLength = 60
    '----- Inicializo Valores
    Campo(0).Text = Format(CantidadPASO, "###,##0.00")
    Screen.MousePointer = 0
End Sub

