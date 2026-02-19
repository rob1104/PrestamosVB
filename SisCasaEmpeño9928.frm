VERSION 5.00
Begin VB.Form MBAceptarPagoConAbono 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Aceptar Pago y Abono a Capital"
   ClientHeight    =   2925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7035
   Icon            =   "SisCasaEmpeño9928.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2925
   ScaleWidth      =   7035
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
      Index           =   1
      Left            =   4080
      TabIndex        =   1
      Top             =   2160
      Width           =   2835
   End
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
      Left            =   4080
      TabIndex        =   0
      Top             =   840
      Width           =   2835
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Total más Abono:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   120
      TabIndex        =   7
      Top             =   1560
      Width           =   3795
   End
   Begin VB.Label LTotalAbono 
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
      Left            =   4080
      TabIndex        =   6
      Top             =   1500
      Width           =   2835
   End
   Begin VB.Label Label3 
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
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   120
      TabIndex        =   5
      Top             =   2220
      Width           =   3795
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
      Left            =   4080
      TabIndex        =   4
      Top             =   180
      Width           =   2835
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Abono a Capital:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   900
      Width           =   3795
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
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   3795
   End
End
Attribute VB_Name = "MBAceptarPagoConAbono"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBAceptarPagoConAbono
'   ARCHIVO     : SisCasaEmpeño9928.frm
'   FUNCION     : OPCIONES: BOLETAS: ACEPTAR EL PAGO CON ABONO A CAPITAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Campo_Change(Index As Integer)
    If Index = 0 Then
       If Val(Campo(0).Text) <> 0 Then
          LTotalAbono.Caption = Format(Val(StripString(LTotal.Caption)) + Val(Campo(0).Text), "$###,###,##0.00")
       End If
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).Text = Format(Val(StripString(Campo(Index).Text)), "#########0.00")
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CantidadPASO = 0
       AbonoPASO = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 1 Then
          '----- Valido Importe con más de 1 Punto DECIMAL
          If ValidaPuntos(Campo(0).Text) = "SI" Then
             MensajeError "El Importe del Abono es Inválido porque tiene más de 1 Punto Decimal"
             Campo(0).SelStart = 0
             Campo(0).SelLength = Len(Campo(0).Text)
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido Importe con más de 1 Punto DECIMAL
          If ValidaPuntos(Campo(1).Text) = "SI" Then
             MensajeError "El Importe Recibido es Inválido porque tiene más de 1 Punto Decimal"
             Campo(1).SelStart = 0
             Campo(1).SelLength = Len(Campo(1).Text)
             Campo(1).SetFocus
             Exit Sub
          End If
          AbonoPASO = Val(StripString(Campo(0).Text))
          CantidadPASO = Val(StripString(Campo(1).Text))
          Unload Me
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 0 Then
       If Val(Campo(0).Text) <> 0 Then
          LTotalAbono.Caption = Format(Val(StripString(LTotal.Caption)) + Val(Campo(0).Text), "$###,###,##0.00")
       End If
    End If
    Campo(Index).Text = Format(Val(Campo(0).Text), "$###,###,##0.00")
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 14
    Campo(1).MaxLength = 14
    Campo(0).Text = "0.00"
    Campo(1).Text = "0.00"
    Screen.MousePointer = 0
End Sub
