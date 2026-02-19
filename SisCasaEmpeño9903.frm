VERSION 5.00
Begin VB.Form MBPassword 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura"
   ClientHeight    =   555
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3540
   Icon            =   "SisCasaEmpeño9903.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   555
   ScaleWidth      =   3540
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Pass 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1140
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   120
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "Password:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   1995
   End
End
Attribute VB_Name = "MBPassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBPassword
'   ARCHIVO     : SisCasaEmpeño9903.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE PASSWORD
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Form_Load()
    Pass.MaxLength = 15
End Sub
Private Sub Pass_GotFocus()
    Pass.BackColor = YELLOW
    Pass.SelStart = 0
    Pass.SelLength = Len(Pass.Text)
    ValorFirst = Pass.Text
End Sub
Private Sub Pass_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       Pass.Text = ValorFirst
    End If
End Sub
Private Sub Pass_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       PasswordPaso = Pass.Text
       Unload Me
       Exit Sub
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Pass_LostFocus()
    Pass.BackColor = WHITE
End Sub
