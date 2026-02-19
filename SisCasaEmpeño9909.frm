VERSION 5.00
Begin VB.Form MBCapturaRecargos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura"
   ClientHeight    =   2340
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8715
   Icon            =   "SisCasaEmpeño9909.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2340
   ScaleWidth      =   8715
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   435
      Left            =   1440
      TabIndex        =   4
      Top             =   1800
      Width           =   1275
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   120
      TabIndex        =   3
      Top             =   1800
      Width           =   1275
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   1
      Left            =   1500
      TabIndex        =   2
      Top             =   1320
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox TipoRecargo 
      Height          =   315
      ItemData        =   "SisCasaEmpeño9909.frx":030A
      Left            =   1500
      List            =   "SisCasaEmpeño9909.frx":030C
      TabIndex        =   0
      Top             =   600
      Width           =   2355
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   0
      Left            =   1500
      TabIndex        =   1
      Top             =   960
      Width           =   7095
   End
   Begin VB.Label LManual 
      Caption         =   "Recargo Manual:"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   1380
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.Label CantidadRecargo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   3960
      TabIndex        =   8
      Top             =   600
      Visible         =   0   'False
      Width           =   2115
   End
   Begin VB.Label LManual 
      Caption         =   "Motivo Cambio:"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   7
      Top             =   1020
      Width           =   2415
   End
   Begin VB.Label Label5 
      Caption         =   "Tipo de Recargo:"
      Height          =   195
      Left            =   120
      TabIndex        =   6
      Top             =   660
      Width           =   1815
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "RECARGOS"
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
      TabIndex        =   5
      Top             =   120
      Width           =   8475
   End
End
Attribute VB_Name = "MBCapturaRecargos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaRecargos
'   ARCHIVO     : SisCasaEmpeño9909.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE RECARGOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Valido que Exista el Motivo de Cambio de Recargos
    If Len(Trim(Campo(0).Text)) = 0 Then
       MensajeError "Debe de existir el Motivo del Cambio de Recargos"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido que Recargo Manual no sea Menor de CERO
    If Val(Campo(1).Text) < 0 And Val(Left(TipoRecargo.Text, 1)) = 2 Then
       MensajeError "La Cantidad del Recargo Manual NO puede ser MENOR de CERO"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Valido que Recargo Manual no este fuera de límites
    If Val(Campo(1).Text) > RecargoNormalGLOBAL And Val(Left(TipoRecargo.Text, 1)) = 2 Then
       MensajeError "La Cantidad del Recargo Manual NO puede ser MAYOR del Recargo NORMAL"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(1).Text) = "SI" Then
       MensajeError "El Importe de RECARGOS es Inválido porque tiene más de 1 Punto Decimal"
       Campo(1).BackColor = YELLOW
       Campo(1).SelStart = 0
       Campo(1).SelLength = Len(Campo(1).Text)
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Guardo Valores Temporales
    MotivoPASO = Campo(0).Text
    TipoRecargoGLOBAL = Val(Left(TipoRecargo.Text, 1))
    Select Case TipoRecargoGLOBAL
           Case Is = 1
                '----- Interes Corrido
                CantidadPASO = Val(StripString(CantidadRecargo.Caption))
           Case Is = 2
                '----- Captura Manual
                CantidadPASO = Val(Campo(1).Text)
    End Select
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
       TipoRecargoGLOBAL = 0
       MotivoPASO = "*"
       CantidadPASO = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido que Exista el Motivo de Cambio de Recargos
          If Len(Trim(Campo(0).Text)) = 0 Then
             MensajeError "Debe de existir el Motivo del Cambio de Recargos"
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       If Index = 1 Then
          '----- Valido que Recargo Manual no sea Menor de CERO
          If Val(Campo(1).Text) < 0 And Val(Left(TipoRecargo.Text, 1)) = 2 Then
             MensajeError "La Cantidad del Recargo Manual NO puede ser MENOR de CERO"
             Campo(1).SetFocus
             Exit Sub
          End If
          '----- Valido que Recargo Manual no este fuera de límites
          If Val(Campo(1).Text) > RecargoNormalGLOBAL And Val(Left(TipoRecargo.Text, 1)) = 2 Then
             MensajeError "La Cantidad del Recargo Manual NO puede ser MAYOR del Recargo NORMAL"
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar Cambio de Recargos
    TipoRecargoGLOBAL = 0
    MotivoPASO = "*"
    CantidadPASO = 0
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Cargo Tipos de Recargos
    TipoRecargo.AddItem "1: INTERES CORRIDO"
    TipoRecargo.AddItem "2: MANUAL"
    TipoRecargo.ListIndex = 0
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 60
    Campo(1).MaxLength = 14
    Campo(1).Text = "0.00"
    LManual(1).Visible = False
    Campo(1).Visible = False
    CantidadRecargo.Visible = False
    TipoRecargo_Click
    Screen.MousePointer = 0
End Sub
Private Sub TipoRecargo_Click()
    Select Case Val(Left(TipoRecargo.Text, 1))
           Case Is = 1
                '----- Interes Corrido
                CantidadRecargo.Caption = Format(RecargoCorridoGLOBAL, "$###,##0.00")
                CantidadRecargo.Visible = True
                LManual(1).Visible = False
                Campo(1).Visible = False
           Case Is = 2
                '----- Manual
                CantidadRecargo.Visible = False
                LManual(1).Visible = True
                Campo(1).Visible = True
    End Select
End Sub
Private Sub TipoRecargo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoRecargo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub

