VERSION 5.00
Begin VB.Form MMCapturaOroPlata 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - ORO Y PLATA - Captura"
   ClientHeight    =   2190
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8250
   Icon            =   "SisCasaEmpeño9953.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   8250
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   1
      Left            =   1860
      TabIndex        =   2
      Top             =   1200
      Width           =   1155
   End
   Begin VB.ComboBox TipoMoneda 
      Height          =   315
      Left            =   1860
      TabIndex        =   0
      Top             =   480
      Width           =   6315
   End
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   435
      Left            =   1440
      TabIndex        =   4
      Top             =   1680
      Width           =   1275
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   120
      TabIndex        =   3
      Top             =   1680
      Width           =   1275
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1860
      TabIndex        =   1
      Top             =   840
      Width           =   1155
   End
   Begin VB.Label LManual 
      Caption         =   "Precio X Gramo:"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   12
      Top             =   1260
      Width           =   2115
   End
   Begin VB.Label LTotal 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   375
      Left            =   3900
      TabIndex        =   9
      Top             =   1740
      Width           =   2235
   End
   Begin VB.Label LLey 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   375
      Left            =   3900
      TabIndex        =   8
      Top             =   1320
      Width           =   795
   End
   Begin VB.Label Label1 
      Caption         =   "Tipo de Oro y Plata:"
      Height          =   195
      Left            =   120
      TabIndex        =   7
      Top             =   540
      Width           =   1755
   End
   Begin VB.Label LManual 
      Caption         =   "Cantidad de Gramos:"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   900
      Width           =   2115
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAPTURA DE ORO Y PLATA"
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
      Top             =   60
      Width           =   8055
   End
   Begin VB.Label Label4 
      Caption         =   "Total:"
      Height          =   195
      Left            =   3300
      TabIndex        =   10
      Top             =   1800
      Width           =   1515
   End
   Begin VB.Label Label5 
      Caption         =   "Ley:"
      Height          =   195
      Left            =   3300
      TabIndex        =   11
      Top             =   1440
      Width           =   975
   End
End
Attribute VB_Name = "MMCapturaOroPlata"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MMCapturaOroPlata
'   ARCHIVO     : SisCasaEmpeño9953.frm
'   FUNCION     : OPCIONES: ORO Y PLATA: CAPTURA DE ORO Y PLATA
'   FECHA INICIO: 01-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Valido que Cantidad de Gramos sea Diferente y Mayor de CERO
    If Val(Campo(0).Text) <= 0 Then
       MensajeError "La Cantidad de Gramos NO puede ser MENOR de CERO"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido que el Precio X Gramo sea Diferente y Mayor de CERO
    If Val(Campo(1).Text) <= 0 Then
       MensajeError "EL Precio X Gramos NO puede ser MENOR de CERO"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(0).Text) = "SI" Then
       MensajeError "La Cantidad de Gramos es Inválida porque tiene más de 1 Punto Decimal"
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(1).Text) = "SI" Then
       MensajeError "El Precio X Gramo es Inválido porque tiene más de 1 Punto Decimal"
       Campo(1).BackColor = YELLOW
       Campo(1).SelStart = 0
       Campo(1).SelLength = Len(Campo(1).Text)
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Guardo Valores Temporales
    VarPaso1 = DameNumeroMoneda(TipoMoneda.Text)
    VarPaso6 = TipoMoneda.Text
    VarPaso2 = LLey.Caption
    VarPaso3 = Val(Format(Campo(1).Text, "00000000000000.00"))
    VarPaso4 = Val(Format(Campo(0).Text, "00000000000000.00"))
    VarPaso5 = Val(Format(LTotal.Caption, "00000000000000.00"))
    VarPaso7 = 0
    Unload Me
    Exit Sub
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 0 Then Campo(0).Text = Format(Campo(0).Text, "#######0.00")
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "#######0.00")
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       VarPaso1 = 0: VarPaso2 = 0: VarPaso3 = 0: VarPaso4 = 0: VarPaso5 = 0: VarPaso6 = "": VarPaso7 = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido que Cantidad de Gramos sea Diferente y Mayor de CERO
          If Val(Campo(0).Text) <= 0 Then
             MensajeError "La Cantidad de Gramos NO puede ser MENOR de CERO"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Calcula Total
          CalculaTotal
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 0 Then Campo(0).Text = Format(Campo(0).Text, "###,##0.00")
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "###,##0.00")
    CalculaTotal
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar Captura de Tipo de Moneda
    VarPaso1 = 0: VarPaso2 = 0: VarPaso3 = 0: VarPaso4 = 0: VarPaso5 = 0: VarPaso6 = "": VarPaso7 = 0
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Cargo Oro y Plata
    CargoOroPlata
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 10
    Campo(1).MaxLength = 10
    '----- Defino Valores
    If Val(VarPaso4) <> 0 Then Campo(0).Text = Format(VarPaso4, "###,##0.00")
    If Vacio(VarPaso6) = "N" Then TipoMoneda.Text = VarPaso6
    If Val(VarPaso2) <> 0 Then LLey.Caption = VarPaso2
    If Val(VarPaso5) <> 0 Then LTotal.Caption = Format(VarPaso5, "$###,##0.00")
    '----- Cotiza
    CotizaOroPlata
    If Val(VarPaso3) <> 0 Then Campo(1).Text = Format(VarPaso3, "$###,##0.00")
    Screen.MousePointer = 0
End Sub
Private Sub TipoMoneda_Click()
    '----- Cotiza
    CotizaOroPlata
End Sub
Private Sub TipoMoneda_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoMoneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Cotiza
       CotizaOroPlata
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CalculaTotal()
    '----- Calculo Total
    LTotal.Caption = Format(Val(Format(Campo(0).Text, "00000000000.00")) * Val(Format(Campo(1).Text, "00000000000.00")), "$###,##0.00")
    LTotal.Refresh
End Sub
Private Sub CargoOroPlata()
    '----- Cargo Oro y Plata
    Sql = "SELECT * FROM SICAECatalogoOroPlata ORDER BY Descripcion"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       TipoMoneda.Clear
       While Not D1.EOF
             '----- Agrego Tipo de Moneda
             TipoMoneda.AddItem Trim(D1!Descripcion)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       TipoMoneda.ListIndex = 0
    End If
End Sub
Private Sub CotizaOroPlata()
    '----- Cotización de Oro y Plata
    Sql = "SELECT * FROM SICAECatalogoOroPlata WHERE Descripcion = '" & Trim(TipoMoneda.Text) & "'"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Campo(1).Text = IIf(IsNull(D0!Precio), "$0.00", Format(D0!Precio, "$###,##0.00"))
       LLey.Caption = IIf(IsNull(D0!Ley), 0, D0!Ley)
       CalculaTotal
    End If
End Sub
