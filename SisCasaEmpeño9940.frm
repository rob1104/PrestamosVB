VERSION 5.00
Begin VB.Form MECapturaPrecio 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Captura"
   ClientHeight    =   1680
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7470
   Icon            =   "SisCasaEmpeño9940.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1680
   ScaleWidth      =   7470
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1320
      TabIndex        =   0
      Top             =   780
      Width           =   1575
   End
   Begin VB.Label Label5 
      Caption         =   "Nuevo Precio:"
      Height          =   195
      Left            =   180
      TabIndex        =   3
      Top             =   840
      Width           =   1755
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
      Left            =   120
      TabIndex        =   2
      Top             =   1260
      Width           =   2715
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   495
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   7215
   End
End
Attribute VB_Name = "MECapturaPrecio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECapturaPrecio
'   ARCHIVO     : SisCasaEmpeño9940.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: CAPTURA DE NUEVO PRECIO DE PRODUCTOS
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
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       PrecioPASO = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido que el Precio sea mayor de CERO
          If Val(Campo(0).Text) = 0 Then
             MensajeError "El Precio debe ser MAYOR de CERO"
             Campo(0).Text = "0"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido Importe con más de 1 Punto DECIMAL
          If ValidaPuntos(Campo(0).Text) = "SI" Then
             MensajeError "El Importe del PRECIO es Inválido porque tiene más de 1 Punto Decimal"
             Campo(0).BackColor = YELLOW
             Campo(0).SelStart = 0
             Campo(0).SelLength = Len(Campo(0).Text)
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Actualizo Valores
          PrecioPASO = Val(Campo(0).Text)
          Unload Me
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 12
    '----- Pongo Datos en Campos
    Campo(0).Text = PrecioPASO
    Screen.MousePointer = 0
End Sub
