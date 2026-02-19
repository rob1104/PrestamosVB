VERSION 5.00
Begin VB.Form MBCapturaRangos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - BOLETAS - Tabla de Comisiones de Pagos"
   ClientHeight    =   3225
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6330
   Icon            =   "SisCasaEmpeño9952.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3225
   ScaleWidth      =   6330
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox Categoria 
      Caption         =   "7. Plata"
      Height          =   195
      Index           =   6
      Left            =   180
      TabIndex        =   6
      Top             =   2400
      Width           =   2655
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   4
      Left            =   4860
      TabIndex        =   11
      Top             =   1980
      Width           =   555
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   3
      Left            =   4860
      TabIndex        =   10
      Top             =   1620
      Width           =   555
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   2
      Left            =   4860
      TabIndex        =   9
      Top             =   1260
      Width           =   555
   End
   Begin VB.CheckBox Categoria 
      Caption         =   "6. Varios"
      Height          =   195
      Index           =   5
      Left            =   180
      TabIndex        =   5
      Top             =   2100
      Width           =   2655
   End
   Begin VB.CheckBox Categoria 
      Caption         =   "5. Aparatos Electrónicos"
      Height          =   195
      Index           =   4
      Left            =   180
      TabIndex        =   4
      Top             =   1800
      Width           =   2655
   End
   Begin VB.CheckBox Categoria 
      Caption         =   "4. Autos / Motos"
      Height          =   195
      Index           =   3
      Left            =   180
      TabIndex        =   3
      Top             =   1500
      Width           =   2655
   End
   Begin VB.CheckBox Categoria 
      Caption         =   "3. Relojes Finos"
      Height          =   195
      Index           =   2
      Left            =   180
      TabIndex        =   2
      Top             =   1200
      Width           =   2655
   End
   Begin VB.CheckBox Categoria 
      Caption         =   "2. Brillantes"
      Height          =   195
      Index           =   1
      Left            =   180
      TabIndex        =   1
      Top             =   900
      Width           =   2655
   End
   Begin VB.CheckBox Categoria 
      Caption         =   "1. Oro"
      Height          =   195
      Index           =   0
      Left            =   180
      TabIndex        =   0
      Top             =   600
      Width           =   2655
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   1
      Left            =   4860
      TabIndex        =   8
      Top             =   900
      Width           =   1335
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   4860
      TabIndex        =   7
      Top             =   540
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "Comisión:"
      Height          =   195
      Left            =   3060
      TabIndex        =   18
      Top             =   2040
      Width           =   1935
   End
   Begin VB.Label Label3 
      Caption         =   "Límite Inferior MESES:"
      Height          =   195
      Left            =   3060
      TabIndex        =   17
      Top             =   1320
      Width           =   1995
   End
   Begin VB.Label Label2 
      Caption         =   "Límite Superior MESES:"
      Height          =   195
      Left            =   3060
      TabIndex        =   16
      Top             =   1680
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Límite Superior PESOS:"
      Height          =   195
      Left            =   3060
      TabIndex        =   15
      Top             =   960
      Width           =   1935
   End
   Begin VB.Label Label5 
      Caption         =   "Límite Inferior PESOS:"
      Height          =   195
      Left            =   3060
      TabIndex        =   14
      Top             =   600
      Width           =   1995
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
      TabIndex        =   13
      Top             =   2820
      Width           =   2655
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAPTURA DE COMISIONES POR RANGOS Y CATEGORIAS"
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
      TabIndex        =   12
      Top             =   120
      Width           =   6075
   End
End
Attribute VB_Name = "MBCapturaRangos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaRangos
'   ARCHIVO     : SisCasaEmpeño9952.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE RANGOS DE INTERESES POR CATEGORIA
'   FECHA INICIO: 10-FEB-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 0 Or Index = 1 Then
       Campo(Index).Text = Format(Campo(Index).Text, "##########0.00")
    End If
    If Index = 4 Then
       Campo(Index).Text = Format(Campo(Index).Text, "##0.00")
    End If
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Categoria01PASO = 0: Categoria02PASO = 0: Categoria03PASO = 0: Categoria04PASO = 0: Categoria05PASO = 0: Categoria06PASO = 0: Categoria07PASO = 0
       LIP = 0: LSP = 0: LIM = 0: LSM = 0: InteresPASO = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 4 Then
          '----- Valido que exista al menos una Categoría Marcada
          If Categoria(0).Value = 0 And Categoria(1).Value = 0 And Categoria(2).Value = 0 And Categoria(3).Value = 0 And Categoria(4).Value = 0 And Categoria(5).Value = 0 And Categoria(6).Value = 0 Then
             MensajeError "Debe de Existir al menos una Categoría Seleccionada"
             Categoria(0).SetFocus
             Exit Sub
          End If
          '----- Valido Rango de Pesos
          If Val(StripString(Campo(0).Text)) > Val(StripString(Campo(1).Text)) Then
             MensajeError "Rango de Pesos Inválido"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido Rango de Meses
          If Val(Campo(2).Text) > Val(Campo(3).Text) Then
             MensajeError "Rango de Meses Inválido"
             Campo(2).SetFocus
             Exit Sub
          End If
          '----- Guardo Valores Temporales
          Categoria01PASO = Categoria(0).Value
          Categoria02PASO = Categoria(1).Value
          Categoria03PASO = Categoria(2).Value
          Categoria04PASO = Categoria(3).Value
          Categoria05PASO = Categoria(4).Value
          Categoria06PASO = Categoria(5).Value
          Categoria07PASO = Categoria(6).Value
          LIP = Val(StripString(Campo(0).Text))
          LSP = Val(StripString(Campo(1).Text))
          LIM = Val(Campo(2).Text)
          LSM = Val(Campo(3).Text)
          InteresPASO = Val(Campo(4).Text)
          Unload Me
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index = 0 Or Index = 1 Then
       Campo(Index).Text = Format(Campo(Index).Text, "$##,###,##0.00")
    End If
    If Index = 4 Then
       Campo(Index).Text = Format(Campo(Index).Text, "##0.00")
    End If
End Sub
Private Sub Categoria_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Categoria01PASO = 0: Categoria02PASO = 0: Categoria03PASO = 0: Categoria04PASO = 0: Categoria05PASO = 0: Categoria06PASO = 0: Categoria07PASO = 0
       LIP = 0: LSP = 0: LIM = 0: LSM = 0: InteresPASO = 0
       Unload Me
    End If
End Sub
Private Sub Categoria_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 14
    Campo(1).MaxLength = 14
    Campo(2).MaxLength = 3
    Campo(3).MaxLength = 3
    Campo(4).MaxLength = 6
    '---- Pongo Valores Default
    Categoria(0).Value = Categoria01PASO
    Categoria(1).Value = Categoria02PASO
    Categoria(2).Value = Categoria03PASO
    Categoria(3).Value = Categoria04PASO
    Categoria(4).Value = Categoria05PASO
    Categoria(5).Value = Categoria06PASO
    Categoria(6).Value = Categoria07PASO
    Campo(0).Text = Format(LIP, "$##,###,##0.00")
    Campo(1).Text = Format(LSP, "$##,###,##0.00")
    Campo(2).Text = LIM
    Campo(3).Text = LSM
    Campo(4).Text = Format(InteresPASO, "##0.00")
    Screen.MousePointer = 0
End Sub
