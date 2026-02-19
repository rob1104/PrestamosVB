VERSION 5.00
Begin VB.Form MJAceptarPagoVentaJoyeria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Aceptar Pago de Venta de Joyería"
   ClientHeight    =   6270
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7020
   Icon            =   "SisCasaEmpeño9922.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6270
   ScaleWidth      =   7020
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
      Index           =   3
      Left            =   4020
      TabIndex        =   0
      Top             =   1020
      Width           =   2895
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   60
      TabIndex        =   4
      Top             =   5700
      Width           =   1455
   End
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1560
      TabIndex        =   5
      Top             =   5700
      Width           =   1395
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
      Index           =   2
      Left            =   4020
      TabIndex        =   3
      Top             =   3660
      Width           =   2895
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
      Index           =   1
      Left            =   4020
      TabIndex        =   2
      Top             =   3000
      Width           =   2895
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
      Left            =   4020
      TabIndex        =   1
      Top             =   2340
      Width           =   2895
   End
   Begin VB.Label TipoDeVenta 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   26.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   735
      Left            =   0
      TabIndex        =   16
      Top             =   120
      Width           =   7035
   End
   Begin VB.Label TImporte 
      Alignment       =   1  'Right Justify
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
      TabIndex        =   15
      Top             =   1080
      Width           =   3735
   End
   Begin VB.Label LCambio 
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
      ForeColor       =   &H000080FF&
      Height          =   615
      Left            =   4020
      TabIndex        =   14
      Top             =   4980
      Width           =   2895
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Cambio:"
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
      TabIndex        =   13
      Top             =   5040
      Width           =   3735
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Total Pagado:"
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
      TabIndex        =   12
      Top             =   4380
      Width           =   3735
   End
   Begin VB.Label LPagado 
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
      ForeColor       =   &H000080FF&
      Height          =   615
      Left            =   4020
      TabIndex        =   11
      Top             =   4320
      Width           =   2895
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Importe Débito:"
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
      TabIndex        =   10
      Top             =   3720
      Width           =   3735
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Importe Voucher:"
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
      TabIndex        =   9
      Top             =   3060
      Width           =   3735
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
      ForeColor       =   &H000080FF&
      Height          =   615
      Left            =   4020
      TabIndex        =   8
      Top             =   1680
      Width           =   2895
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Importe Efectivo:"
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
      Top             =   2400
      Width           =   3735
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
      TabIndex        =   6
      Top             =   1740
      Width           =   3735
   End
End
Attribute VB_Name = "MJAceptarPagoVentaJoyeria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJAceptarPagoVentaJoyeria
'   ARCHIVO     : SisCasEmpeño9922.frm
'   FUNCION     : OPCIONES: JOYERIA: ACEPTAR EL PAGO DE VENTA DE JOYERIA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwInicio As Integer
Private Sub Aceptar_Click()
    '----- Valido Importe Recibido
    If Val(StripString(Campo(3).Text)) <> 0 Then
       If Val(StripString(Campo(3).Text)) > Val(StripString(LTotal.Caption)) Then
          MensajeError "El Importe a Pagar NO puede ser MAYOR del Total a Pagar"
          Campo(3).SetFocus
          Exit Sub
       End If
    End If
    '----- Valido Importe 0 con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(0).Text) = "SI" Then
       MensajeError "El Importe de EFECTIVO es Inválido porque tiene más de 1 Punto Decimal"
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Importe 1 con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(1).Text) = "SI" Then
       MensajeError "El Importe de VOUCHER es Inválido porque tiene más de 1 Punto Decimal"
       Campo(1).SelStart = 0
       Campo(1).SelLength = Len(Campo(1).Text)
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Valido Importe 2 con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(2).Text) = "SI" Then
       MensajeError "El Importe de DEBITO es Inválido porque tiene más de 1 Punto Decimal"
       Campo(2).SelStart = 0
       Campo(2).SelLength = Len(Campo(2).Text)
       Campo(2).SetFocus
       Exit Sub
    End If
    '----- Valido Importe 3 con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(3).Text) = "SI" Then
       MensajeError "El Importe es Inválido porque tiene más de 1 Punto Decimal"
       Campo(3).SelStart = 0
       Campo(3).SelLength = Len(Campo(3).Text)
       Campo(3).SetFocus
       Exit Sub
    End If
    '----- Aceptar Pago
    CantidadPASO01 = Val(StripString(Campo(0).Text))
    CantidadPASO02 = Val(StripString(Campo(1).Text))
    CantidadPASO03 = Val(StripString(Campo(2).Text))
    CantidadPASO04 = Val(StripString(Campo(3).Text))
    CantidadPASO05 = Val(StripString(LCambio.Caption))
    Unload Me
End Sub
Private Sub Campo_Change(Index As Integer)
    CalculaTotales
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).Text = Format(Campo(Index).Text, "########0.00")
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CantidadPASO01 = 0
       CantidadPASO02 = 0
       CantidadPASO03 = 0
       CantidadPASO04 = 0
       CantidadPASO05 = 0
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 3 Then
          If Val(StripString(Campo(3).Text)) <> 0 Then
             Select Case ModoPASO
                    Case Is = "C"
                         Campo(0).Text = Format(Campo(3).Text, "$###,##0.00")
                    Case Is = "V"
                         Campo(1).Text = Format(Campo(3).Text, "$###,##0.00")
                    Case Is = "D"
                         Campo(2).Text = Format(Campo(3).Text, "$###,##0.00")
             End Select
          End If
       End If
       CalculaTotales
       If Index = 3 Then
          Select Case ModoPASO
                 Case Is = "C"
                      Campo(0).SetFocus
                 Case Is = "V"
                      Campo(1).SetFocus
                 Case Is = "D"
                      Campo(2).SetFocus
                 Case Is = "M"
                      Campo(0).SetFocus
          End Select
       Else
          Sendkeys "{Tab}"
       End If
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).Text = Format(Campo(Index).Text, "$###,##0.00")
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar Pago
    CantidadPASO01 = 0
    CantidadPASO02 = 0
    CantidadPASO03 = 0
    CantidadPASO04 = 0
    CantidadPASO05 = 0
    Unload Me
End Sub
Private Sub Form_Activate()
    If SwInicio = 1 Then
       If Campo(3).Visible = False Then
          Select Case ModoPASO
                 Case Is = "C"
                      Campo(0).SetFocus
                      Campo(0).Text = LTotal.Caption
                 Case Is = "V"
                      Campo(1).SetFocus
                      Campo(1).Text = LTotal.Caption
                 Case Is = "D"
                      Campo(2).SetFocus
                      Campo(2).Text = LTotal.Caption
                 Case Is = "M"
                      Campo(0).SetFocus
          End Select
       End If
       Select Case ModoPASO
              Case Is = "C"
                   TipoDeVenta.Caption = "VENTA DE CONTADO"
              Case Is = "V"
                   TipoDeVenta.Caption = "VENTA CON VOUCHER"
              Case Is = "D"
                   TipoDeVenta.Caption = "VENTA DE DEBITO"
              Case Is = "M"
                   TipoDeVenta.Caption = "VENTA MIXTA"
       End Select
       SwInicio = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    SwInicio = 1
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 14
    Campo(1).MaxLength = 14
    Campo(2).MaxLength = 14
    Campo(3).MaxLength = 14
    Campo(0).Text = "$0.00"
    Campo(1).Text = "$0.00"
    Campo(2).Text = "$0.00"
    LPagado.Caption = "$0.00"
    LCambio.Caption = "$0.00"
    Screen.MousePointer = 0
End Sub
Private Sub CalculaTotales()
    '----- Caluclo Totales
    LPagado.Caption = Format(Val(StripString(Campo(0).Text)) + Val(StripString(Campo(1).Text)) + Val(StripString(Campo(2).Text)), "$###,##0.00")
    LPagado.Refresh
    If Val(StripString(Campo(3).Text)) <> 0 Then
       LCambio.Caption = Format(Val(StripString(LPagado.Caption)) - Val(StripString(Campo(3).Text)), "$###,###,##0.00")
    Else
       LCambio.Caption = Format(Val(StripString(LPagado.Caption)) - Val(StripString(LTotal.Caption)), "$###,###,##0.00")
    End If
    LCambio.Refresh
End Sub
