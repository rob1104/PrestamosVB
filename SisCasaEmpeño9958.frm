VERSION 5.00
Begin VB.Form MBCapturaDenominacion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura de Denominación de Billetes y Monedas"
   ClientHeight    =   8430
   ClientLeft      =   2580
   ClientTop       =   885
   ClientWidth     =   8985
   Icon            =   "SisCasaEmpeño9958.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8430
   ScaleWidth      =   8985
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FDenominacion 
      Height          =   4995
      Left            =   0
      TabIndex        =   16
      Top             =   3420
      Width           =   8955
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   16
         Left            =   5940
         TabIndex        =   13
         Top             =   3120
         Width           =   915
      End
      Begin VB.CommandButton Entrada 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Entrada"
         Height          =   495
         Left            =   1560
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   4320
         Width           =   1335
      End
      Begin VB.CommandButton Aceptar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   180
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   4320
         Width           =   1335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1320
         TabIndex        =   0
         Top             =   600
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1320
         TabIndex        =   1
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1320
         TabIndex        =   2
         Top             =   1320
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1320
         TabIndex        =   3
         Top             =   1680
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   4
         Left            =   1320
         TabIndex        =   4
         Top             =   2040
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   1320
         TabIndex        =   5
         Top             =   2400
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   9
         Left            =   5940
         TabIndex        =   6
         Top             =   600
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   10
         Left            =   5940
         TabIndex        =   7
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   11
         Left            =   5940
         TabIndex        =   8
         Top             =   1320
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   12
         Left            =   5940
         TabIndex        =   9
         Top             =   1680
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   13
         Left            =   5940
         TabIndex        =   10
         Top             =   2040
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   14
         Left            =   5940
         TabIndex        =   11
         Top             =   2400
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   15
         Left            =   5940
         TabIndex        =   12
         Top             =   2760
         Width           =   915
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   16
         Left            =   6960
         TabIndex        =   50
         Top             =   3120
         Width           =   1815
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.01:"
         Height          =   195
         Index           =   16
         Left            =   4680
         TabIndex        =   49
         Top             =   3180
         Width           =   1575
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "Captura de Denominación de BILLETES y MONEDAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   240
         TabIndex        =   45
         Top             =   180
         Width           =   7875
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $1,000:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   44
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   315
         Index           =   0
         Left            =   2340
         TabIndex        =   43
         Top             =   600
         Width           =   1995
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $500:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   42
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   315
         Index           =   1
         Left            =   2340
         TabIndex        =   41
         Top             =   960
         Width           =   1995
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $200:"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   40
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   315
         Index           =   2
         Left            =   2340
         TabIndex        =   39
         Top             =   1320
         Width           =   1995
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $100:"
         Height          =   195
         Index           =   3
         Left            =   180
         TabIndex        =   38
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   315
         Index           =   3
         Left            =   2340
         TabIndex        =   37
         Top             =   1680
         Width           =   1995
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $50:"
         Height          =   195
         Index           =   4
         Left            =   180
         TabIndex        =   36
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   315
         Index           =   4
         Left            =   2340
         TabIndex        =   35
         Top             =   2040
         Width           =   1995
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $20:"
         Height          =   195
         Index           =   5
         Left            =   180
         TabIndex        =   34
         Top             =   2460
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   315
         Index           =   5
         Left            =   2340
         TabIndex        =   33
         Top             =   2400
         Width           =   1995
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $10:"
         Height          =   195
         Index           =   9
         Left            =   4740
         TabIndex        =   32
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   9
         Left            =   6960
         TabIndex        =   31
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $5:"
         Height          =   195
         Index           =   10
         Left            =   4680
         TabIndex        =   30
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   10
         Left            =   6960
         TabIndex        =   29
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $2:"
         Height          =   195
         Index           =   11
         Left            =   4680
         TabIndex        =   28
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   11
         Left            =   6960
         TabIndex        =   27
         Top             =   1320
         Width           =   1815
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $1:"
         Height          =   195
         Index           =   12
         Left            =   4680
         TabIndex        =   26
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   12
         Left            =   6960
         TabIndex        =   25
         Top             =   1680
         Width           =   1815
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.50:"
         Height          =   195
         Index           =   13
         Left            =   4680
         TabIndex        =   24
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   13
         Left            =   6960
         TabIndex        =   23
         Top             =   2040
         Width           =   1815
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.20:"
         Height          =   195
         Index           =   14
         Left            =   4680
         TabIndex        =   22
         Top             =   2460
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   14
         Left            =   6960
         TabIndex        =   21
         Top             =   2400
         Width           =   1815
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.10:"
         Height          =   195
         Index           =   15
         Left            =   4680
         TabIndex        =   20
         Top             =   2820
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   315
         Index           =   15
         Left            =   6960
         TabIndex        =   19
         Top             =   2760
         Width           =   1815
      End
      Begin VB.Label LTotal 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   675
         Left            =   180
         TabIndex        =   18
         Top             =   3540
         Width           =   4155
      End
      Begin VB.Label LBillete 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   675
         Left            =   180
         TabIndex        =   17
         Top             =   2820
         Width           =   4155
      End
   End
   Begin VB.Label LTipo 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C000C0&
      Height          =   1215
      Left            =   0
      TabIndex        =   48
      Top             =   1080
      Width           =   8955
   End
   Begin VB.Label LImporte 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   48
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   1095
      Left            =   0
      TabIndex        =   47
      Top             =   2280
      Width           =   8955
   End
   Begin VB.Label LCaja 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   36
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   975
      Left            =   -60
      TabIndex        =   46
      Top             =   60
      Width           =   9015
   End
End
Attribute VB_Name = "MBCapturaDenominacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaDenominacion
'   ARCHIVO     : SisCasaEmpeño9958.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE DENOMINACION DE BILLETE Y MONEDAS
'   FECHA INICIO: 23-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VTotal As Double
Dim VBillete As Double
Dim SwVALIDA As Boolean
Dim FolioInventario As Long
Dim VMensajeBillete As String
Dim VImporte As Double
Dim VSignoANTERIOR As String
Private Sub Aceptar_Click()
    '----- Recalculo Totales
    CalculaTotales
    '----- Valido si es salida sin GRABAR
    If Vacio(LImporte.Caption) = "S" And VTotal = 0 Then
       '----- Salgo de la Captura de Denominación de Billete y Moneda
       SwSALIR = 0
       Unload Me
       Exit Sub
    End If
    '----- Valido Cantidades
    If Vacio(LImporte.Caption) = "N" Then
       If Val(Format(VTotal, "00000000000000.00")) <> Val(Format(LImporte.Caption, "00000000000000.00")) Then
          MensajeError "El Importe es DIFERENTE a la Suma de los Billetes y Monedas Capturadas"
          Campo(0).SetFocus
          Exit Sub
       End If
    End If
    '----- Valido Corte de Billete / Moneda de la Caja
    SwVALIDA = False
    ValidaCorteBilleteMoneda
    If SwVALIDA = True Then
       MensajeError "El Inventario de Billetes y Monedas de ésta Caja." & Salto & _
                    "Es INSUFICIENTE, favor de dotar la caja para poder" & Salto & _
                    "continuar con el movimiento" & Salto & Salto & Salto & VMensajeBillete
       Entrada.Visible = True
       Entrada.SetFocus
       Exit Sub
    End If
    '----- Afecto Inventario de Billete / Moneda de la Caja
    AfectaInventarioBilleteMoneda
    '----- Guardo Movimiento de Billete / Moneda de la Caja
    GuardoInventarioBilleteMoneda
    '----- Valido si Hay CAMBIO que regresar al Cliente
    Select Case ProvienePASO
           Case Is = "SALIDAS DE CAJA"
                '----- Mensaje de Movimiento Realizado con Exito
                MBPagoRealizado.LTitulo.Caption = "¡¡¡ Movimiento Realizado con Éxito !!!"
                MBPagoRealizado.LCambio.Caption = "Folio de Salida de Caja: " & FolioMovimientoPASO
                MBPagoRealizado.Show 1
                
           Case Is = "ENTRADAS A CAJA"
                '----- Mensaje de Movimiento Realizado con Exito
                MBPagoRealizado.LTitulo.Caption = "¡¡¡ Movimiento Realizado con Éxito !!!"
                MBPagoRealizado.LCambio.Caption = "Folio de Entrada a Caja: " & FolioMovimientoPASO
                MBPagoRealizado.Show 1
                
           Case Is = "GASTOS GENERALES"
                '----- Mensaje de Movimiento Realizado con Exito
                MBPagoRealizado.LTitulo.Caption = "¡¡¡ Movimiento Realizado con Éxito !!!"
                MBPagoRealizado.LCambio.Caption = "Folio de Gasto General: " & FolioMovimientoPASO
                MBPagoRealizado.Show 1
                
           Case Is = "APORTACIONES DE MONEDA NACIONAL"
                '----- Mensaje de Movimiento Realizado con Exito
                MBPagoRealizado.LTitulo.Caption = "¡¡¡ Movimiento Realizado con Éxito !!!"
                MBPagoRealizado.LCambio.Caption = "Folio de Aportación de M.N.: " & FolioMovimientoPASO
                MBPagoRealizado.Show 1
           
           Case Is = "RETIROS DE MONEDA NACIONAL"
                '----- Mensaje de Movimiento Realizado con Exito
                MBPagoRealizado.LTitulo.Caption = "¡¡¡ Movimiento Realizado con Éxito !!!"
                MBPagoRealizado.LCambio.Caption = "Folio de Retiro de M.N.: " & FolioMovimientoPASO
                MBPagoRealizado.Show 1
           
           Case Else
                If MensajePASO = "SI" Then
                   '----- Mensaje de Movimiento Realizado con Exito para el resto de los CASOS
                   MBPagoRealizado.LTitulo.Caption = "¡¡¡ Movimiento Realizado con Éxito !!!"
                   MBPagoRealizado.LCambio.Caption = "G r a c i a s !!!"
                   MBPagoRealizado.Show 1
                End If
    End Select
    DoEvents
    '----- Salgo de la Captura de Denominación de Billete y Moneda
    SwSALIR = 0
    Unload Me
End Sub
Private Sub Campo_Change(Index As Integer)
    Select Case Index
           Case Is = 0
                Denominacion(0) = Format(Val(Campo(0).Text) * 1000, "$###,###,##0.00")
           Case Is = 1
                Denominacion(1) = Format(Val(Campo(1).Text) * 500, "$###,###,##0.00")
           Case Is = 2
                Denominacion(2) = Format(Val(Campo(2).Text) * 200, "$###,###,##0.00")
           Case Is = 3
                Denominacion(3) = Format(Val(Campo(3).Text) * 100, "$###,###,##0.00")
           Case Is = 4
                Denominacion(4) = Format(Val(Campo(4).Text) * 50, "$###,###,##0.00")
           Case Is = 5
                Denominacion(5) = Format(Val(Campo(5).Text) * 20, "$###,###,##0.00")
           Case Is = 9
                Denominacion(9) = Format(Val(Campo(9).Text) * 10, "$###,###,##0.00")
           Case Is = 10
                Denominacion(10) = Format(Val(Campo(10).Text) * 5, "$###,###,##0.00")
           Case Is = 11
                Denominacion(11) = Format(Val(Campo(11).Text) * 2, "$###,###,##0.00")
           Case Is = 12
                Denominacion(12) = Format(Val(Campo(12).Text) * 1, "$###,###,##0.00")
           Case Is = 13
                Denominacion(13) = Format(Val(Campo(13).Text) * 0.5, "$###,###,##0.00")
           Case Is = 14
                Denominacion(14) = Format(Val(Campo(14).Text) * 0.2, "$###,###,##0.00")
           Case Is = 15
                Denominacion(15) = Format(Val(Campo(15).Text) * 0.1, "$###,###,##0.00")
           Case Is = 16
                Denominacion(16) = Format(Val(Campo(16).Text) * 0.01, "$###,###,##0.00")
    End Select
    '----- Calculo Total
    CalculaTotales
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Campo(Index).Text = ValorFirst
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 9 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 10 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 12 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 13 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 14 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 15 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 16 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Entrada_Click()
    '----- Entradas a Inventario de BILLETE/MONEDA
    ALTCantidadImportePASO = 0
    ALTCambioPASO = 0
    ALTMensajePASO = "SI"
    ALTNoCajaPASO = NumeroCAJA
    ALTProvienePASO = "ENTRADA A INVENTARIO BILLETES/MONEDA"
    ALTTipoPASO = "ENTRADA"
    ALTSignoPASO = "+"
    ALTFolioMovimientoPASO = 0
    ALTPagoPASO = 0
    MBCapturaDenominacionALTERNA.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
    MBCapturaDenominacionALTERNA.LImporte.Caption = ""
    MBCapturaDenominacionALTERNA.Show 1
    DoEvents
    Entrada.Visible = False
    MensajePASO = "SI"
    ProvienePASO = ""
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 8
    Campo(2).MaxLength = 8
    Campo(3).MaxLength = 8
    Campo(4).MaxLength = 8
    Campo(5).MaxLength = 8
    Campo(9).MaxLength = 8
    Campo(10).MaxLength = 8
    Campo(11).MaxLength = 8
    Campo(12).MaxLength = 8
    Campo(13).MaxLength = 8
    Campo(14).MaxLength = 8
    Campo(15).MaxLength = 8
    Campo(16).MaxLength = 8
    '----- Inicializo Valores
    Campo(0).Text = "0"
    Campo(1).Text = "0"
    Campo(2).Text = "0"
    Campo(3).Text = "0"
    Campo(4).Text = "0"
    Campo(5).Text = "0"
    Campo(9).Text = "0"
    Campo(10).Text = "0"
    Campo(11).Text = "0"
    Campo(12).Text = "0"
    Campo(13).Text = "0"
    Campo(14).Text = "0"
    Campo(15).Text = "0"
    Campo(16).Text = "0"
    SwSALIR = 1
    Entrada.Visible = False
    LTipo.Caption = ProvienePASO + Salto + " [ " + TipoPASO + " ] "
    LTipo.Refresh
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub CalculaTotales()
    '----- Calculo Totales de Denominación
    VTotal = 0: VBillete = 0
    '----- Sumo Importe en Pesos
    VTotal = VTotal + Val(Format(Denominacion(0).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(1).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(2).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(3).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(4).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(5).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(9).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(10).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(11).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(12).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(13).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(14).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(15).Caption, "000000000000000.00")) + _
                      Val(Format(Denominacion(16).Caption, "000000000000000.00"))
    '----- Sumo Cantidad de Billetes
    VBillete = VBillete + Val(Format(Campo(0).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(1).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(2).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(3).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(4).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(5).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(9).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(10).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(11).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(12).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(13).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(14).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(15).Text, "000000000000000.00")) + _
               VBillete + Val(Format(Campo(16).Text, "000000000000000.00"))
    '----- Despliego Valores
    LTotal.Caption = Format(VTotal, "$###,###,##0.00")
    LBillete.Caption = Format(VBillete, "###,##0")
End Sub
Private Sub ValidaCorteBilleteMoneda()
    '----- Valido que la Caja tenga Sufuciente Inventario de Billetes y Monedas en caso de SALIDAS
    If SignoPASO = "-" Then
       Set D3 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEInventarioBilletesMonedas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                "NoCaja = " & NoCajaPASO
       D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D3, "") = False Then
          If D3!B1000 < Val(Campo(0).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan los Billetes de $1,000.00"
          If D3!B500 < Val(Campo(1).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan los Billetes de $500.00"
          If D3!B200 < Val(Campo(2).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan los Billetes de $200.00"
          If D3!B100 < Val(Campo(3).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan los Billetes de $100.00"
          If D3!B50 < Val(Campo(4).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan los Billetes de $50.00"
          If D3!B20 < Val(Campo(5).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan los Billetes de $20.00"
          If D3!M10 < Val(Campo(9).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $10.00"
          If D3!M5 < Val(Campo(10).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $5.00"
          If D3!M2 < Val(Campo(11).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $2.00"
          If D3!M1 < Val(Campo(12).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $1.00"
          If D3!C50 < Val(Campo(13).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $0.50 Centavos"
          If D3!C20 < Val(Campo(14).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $0.20 Centavos"
          If D3!C10 < Val(Campo(15).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $0.10 Centavos"
          If D3!C01 < Val(Campo(16).Text) Then SwVALIDA = True: VMensajeBillete = "No se Completan las Monedas de $0.01 Centavos"
       Else
          SwVALIDA = True
          VMensajeBillete = "La Caja NO ha comenzado su Inventario de Billete y Moneda"
       End If
    End If
End Sub
Private Sub AfectaInventarioBilleteMoneda()
    '----- Verifico que sea el inicio del INVENTARIO
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEInventarioBilletesMonedas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
    D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = True Then
       Sql = "INSERT INTO SICAEInventarioBilletesMonedas(NoSucursal, NoCaja, B1000, B500, B200, B100, B50, B20, M100, M50, M20, M10, M5, M2, M1, C50, C20, C10, C01) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & NoCajaPASO & ", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)"
       SCONEXION.Execute (Sql)
    End If
    '----- Afecto el Inventario de Billetes y Monedas
    If Val(Campo(0).Text) <> 0 Then
       '----- Billetes de 1000 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET B1000 = B1000 " & SignoPASO & " " & Val(Campo(0).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(1).Text) <> 0 Then
       '----- Billetes de 500 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET B500 = B500 " & SignoPASO & " " & Val(Campo(1).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(2).Text) <> 0 Then
       '----- Billetes de 200 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET B200 = B200 " & SignoPASO & " " & Val(Campo(2).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(3).Text) <> 0 Then
       '----- Billetes de 100 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET B100 = B100 " & SignoPASO & " " & Val(Campo(3).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(4).Text) <> 0 Then
       '----- Billetes de 50 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET B50 = B50 " & SignoPASO & " " & Val(Campo(4).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(5).Text) <> 0 Then
       '----- Billetes de 20 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET B20 = B20 " & SignoPASO & " " & Val(Campo(5).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(9).Text) <> 0 Then
       '----- Monedas de 10 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET M10 = M10 " & SignoPASO & " " & Val(Campo(9).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(10).Text) <> 0 Then
       '----- Monedas de 5 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET M5 = M5 " & SignoPASO & " " & Val(Campo(10).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(11).Text) <> 0 Then
       '----- Monedas de 2 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET M2 = M2 " & SignoPASO & " " & Val(Campo(11).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(12).Text) <> 0 Then
       '----- Monedas de 1 Pesos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET M1 = M1 " & SignoPASO & " " & Val(Campo(12).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(13).Text) <> 0 Then
       '----- Monedas de 0.50 Centavos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET C50 = C50 " & SignoPASO & " " & Val(Campo(13).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(14).Text) <> 0 Then
       '----- Monedas de 0.20 Centavos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET C20 = C20 " & SignoPASO & " " & Val(Campo(14).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(15).Text) <> 0 Then
       '----- Monedas de 0.10 Centavos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET C10 = C10 " & SignoPASO & " " & Val(Campo(15).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
    If Val(Campo(16).Text) <> 0 Then
       '----- Monedas de 0.01 Centavos
       Sql = "UPDATE SICAEInventarioBilletesMonedas SET C01 = C01 " & SignoPASO & " " & Val(Campo(16).Text) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NoCajaPASO
       SCONEXION.Execute (Sql)
    End If
End Sub
Private Sub GuardoInventarioBilleteMoneda()
    '----- Determino Importe a Grabar
    If Vacio(LImporte.Caption) = "N" Then
       VImporte = Val(Format(LImporte.Caption, "00000000000000.00"))
    Else
       VImporte = Val(Format(LTotal.Caption, "00000000000000.00"))
    End If
    '----- Guardo Movimiento de Billetes y Monedas por Movimiento
    FolioInventario = DameFolioInventarioBilletesSiguiente(NoSucursalGLOBAL)
    Sql = "INSERT INTO SICAEMovimientosBilletesMonedas(NoSucursal, NoCaja, FolioMovimiento, Fecha, Hora, Tipo, Proviene, Folio, NoPago, NoUsuario, Importe, B1000, B500, B200, B100, B50, B20, M100, M50, M20, M10, M5, M2, M1, C50, C20, C10, C01) " & _
          "VALUES(" & NoSucursalGLOBAL & ", " & NoCajaPASO & ", " & FolioInventario & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(DeterminaHoraServidor(), "hh:mm:ss") & "', '" & TipoPASO & "', '" & ProvienePASO & "', " & FolioMovimientoPASO & ", " & _
           PagoPASO & ", " & NoUsuarioGLOBAL & ", " & VImporte & ", " & Val(Campo(0).Text) & ", " & Val(Campo(1).Text) & ", " & Val(Campo(2).Text) & ", " & Val(Campo(3).Text) & ", " & Val(Campo(4).Text) & ", " & Val(Campo(5).Text) & ", 0, 0, 0, " & _
           Val(Campo(9).Text) & ", " & Val(Campo(10).Text) & ", " & Val(Campo(11).Text) & ", " & Val(Campo(12).Text) & ", " & Val(Campo(13).Text) & ", " & Val(Campo(14).Text) & ", " & Val(Campo(15).Text) & ", " & Val(Campo(16).Text) & ")"
    SCONEXION.Execute (Sql)
End Sub
