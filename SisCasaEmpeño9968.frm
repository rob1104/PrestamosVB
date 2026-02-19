VERSION 5.00
Begin VB.Form MBCapturaCheques 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura"
   ClientHeight    =   1935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4665
   Icon            =   "SisCasaEmpeño9968.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   4665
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
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   1
      Left            =   1440
      TabIndex        =   1
      Top             =   900
      Width           =   1935
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   0
      Left            =   1440
      TabIndex        =   0
      Top             =   540
      Width           =   3075
   End
   Begin VB.Label LManual 
      Caption         =   "No. Cheque"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   6
      Top             =   600
      Width           =   2415
   End
   Begin VB.Label LManual 
      Caption         =   "Importe:"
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
      Caption         =   "C A P T U R A    D E    C H E Q U E S"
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
      Width           =   4395
   End
End
Attribute VB_Name = "MBCapturaCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaCheques
'   ARCHIVO     : SisCasaEmpeño9968.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE CHEQUES DE LA FEDERACION
'   FECHA INICIO: 18-NOV-2011
'   FECHA U.MOD.: 18-NOV-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Valido Cheque no Vacio
    If Vacio(Campo(0).Text) = "S" Then
       MensajeError "Cheque Inválido"
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(1).Text) = "SI" Then
       MensajeError "El Importe de la COMISION es Inválido porque tiene más de 1 Punto Decimal"
       Campo(1).BackColor = YELLOW
       Campo(1).SelStart = 0
       Campo(1).SelLength = Len(Campo(1).Text)
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Guardo Valores Temporales
    NoChequePASO = Campo(0).Text
    ImportePASO = Val(Format(Campo(1).Text, "00000000000000.00"))
    Unload Me
    Exit Sub
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "##########0.00")
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       NoChequePASO = ""
       ImportePASO = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido que Exista el Cheque
          If Len(Trim(Campo(0).Text)) = 0 Then
             MensajeError "Debe de existir el Número de Cheque"
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "$###,###,##0.00")
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar Cambio de Comisiones
    NoChequePASO = ""
    ImportePASO = 0
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 15
    Campo(1).MaxLength = 15
    Screen.MousePointer = 0
End Sub

