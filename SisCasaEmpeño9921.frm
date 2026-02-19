VERSION 5.00
Begin VB.Form MBCapturaDescripcionAdicional 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura"
   ClientHeight    =   2790
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8760
   Icon            =   "SisCasaEmpeño9921.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2790
   ScaleWidth      =   8760
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   435
      Left            =   1440
      TabIndex        =   2
      Top             =   2280
      Width           =   1275
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   120
      TabIndex        =   1
      Top             =   2280
      Width           =   1275
   End
   Begin VB.TextBox Campo 
      Height          =   1635
      Index           =   0
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   540
      Width           =   8535
   End
   Begin VB.Label Caracteres 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   7920
      TabIndex        =   5
      Top             =   2280
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Caracteres Capturados:"
      Height          =   195
      Left            =   6060
      TabIndex        =   4
      Top             =   2340
      Width           =   2055
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DESCRIPCION DE JOYERIA"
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
      TabIndex        =   3
      Top             =   120
      Width           =   8535
   End
End
Attribute VB_Name = "MBCapturaDescripcionAdicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaDescripcionAdicional
'   ARCHIVO     : SisCasaEmpeño9921.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE DESCRIPCION ADICIONAL DE JOYERIA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Guardo Valores Temporales
    If Vacio(Campo(0).Text) = "S" Then
       DescripcionAdicionalGLOBAL = "*"
    Else
       DescripcionAdicionalGLOBAL = Campo(0).Text
    End If
    Unload Me
    Exit Sub
End Sub
Private Sub Campo_Change(Index As Integer)
    Caracteres.Caption = Len(Campo(0).Text)
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       DescripcionAdicionalGLOBAL = "*"
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido que Exista la Descripción Adicional de Joyería
          If Len(Trim(Campo(0).Text)) = 0 Then
             MensajeError "Debe de existir la Descripción Adicional de Joyería"
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    DescripcionAdicionalGLOBAL = "*"
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 256
    Campo(0).Text = IIf(DescripcionAdicionalGLOBAL = "*", "", DescripcionAdicionalGLOBAL)
End Sub

