VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCancelacionesMovimientos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Cancelaciones: Movimientos"
   ClientHeight    =   5580
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010601.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5580
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   30
      Top             =   4800
      Width           =   8775
      Begin VB.Label LTipoPrestamo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   11.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   660
         TabIndex        =   31
         Top             =   240
         Width           =   7695
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   8775
      Begin VB.ComboBox FechaPago 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3900
         TabIndex        =   29
         Top             =   300
         Width           =   3195
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   0
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "No. Pago:"
         Height          =   195
         Left            =   3060
         TabIndex        =   24
         Top             =   360
         Width           =   2535
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Boleta:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3075
      Left            =   60
      TabIndex        =   1
      Top             =   1740
      Width           =   8775
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   25
         Top             =   2400
         Width           =   7455
      End
      Begin VB.Label LImportePago 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   6900
         TabIndex        =   27
         Top             =   1680
         Width           =   1755
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   360
         TabIndex        =   26
         Top             =   2460
         Width           =   2115
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   240
         Top             =   2220
         Width           =   8295
      End
      Begin VB.Label LUsuario 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   22
         Top             =   1680
         Width           =   4035
      End
      Begin VB.Label LFechaBoleta 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3540
         TabIndex        =   20
         Top             =   1320
         Width           =   1755
      End
      Begin VB.Label LPrestamo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3540
         TabIndex        =   18
         Top             =   960
         Width           =   1755
      End
      Begin VB.Label LNoCliente 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   7500
         TabIndex        =   17
         Top             =   240
         Width           =   1155
      End
      Begin VB.Label LPagos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   6900
         TabIndex        =   16
         Top             =   960
         Width           =   615
      End
      Begin VB.Label LPeriodo 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   6900
         TabIndex        =   15
         Top             =   1320
         Width           =   1755
      End
      Begin VB.Label LMeses 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   14
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5460
         TabIndex        =   13
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   1380
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5460
         TabIndex        =   11
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label LBolsa 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   9
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label LIdentificacion 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   7
         Top             =   600
         Width           =   7395
      End
      Begin VB.Label LCliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   5
         Top             =   240
         Width           =   6135
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   2760
         TabIndex        =   19
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2760
         TabIndex        =   21
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   23
         Top             =   1740
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Importe del Pago:"
         Height          =   195
         Index           =   7
         Left            =   5460
         TabIndex        =   28
         Top             =   1740
         Width           =   1875
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   1535
      ButtonWidth     =   3096
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Cancela Movimientos"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   16
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   6060
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   16
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":46AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010601.frx":4F88
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   2
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   3
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasCancelacionesMovimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCancelacionesMovimientos
'   ARCHIVO     : SisCasaEmpeño0208010601.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CANCELACIONES: MOVIMIENTOS TRADICIONAL/PAGOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 03-JUL-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VUsuario As Integer
Dim VFechaPago As String
Dim VClienteIdentificacion As String
Dim VTipoPrestamo As String
Dim VImportePago As Double
Dim VEstatusRefrendo As String
Dim VCancelacion As Long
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
       If Index = 0 Then
          '----- Verifico si existe la Boleta
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                 "0 = (SELECT COUNT(*) FROM SICAEBoletasTradicional WHERE Folio = " & Val(Campo(0).Text) & " AND Estatus = 'AC')"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          '----- Cargo Datos de la Boleta
          If Datavacio(D1, "") = False Then
             VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
             VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
             VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
             Select Case VEstatusBoleta
                    Case Is = "EN"
                         Mensaje "La Boleta está Adjudicada": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CA"
                         Mensaje "La Boleta está Cancelada": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CN"
                         Mensaje "La Boleta está Cancelada por Asignación de Nuevo Folio": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CI"
                         Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CV"
                         Mensaje "La Boleta está Cancelada Virtualmente": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
             End Select
             '----- Determino Pagos
             Screen.MousePointer = 11
             FechaPago.Clear
             '----- Cargo Posibles Fechas de Pago
             Set D0 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                            "NoPago <> 0 AND " & _
                                                            "Estatus = 'A' ORDER BY NoPago DESC"
             D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D0, "") = False Then
                While Not D0.EOF
                      '----- Cargo Fecha y Número de Pago
                      FechaPago.AddItem Format(D0!NoPago, "000") + "  >" + Format(Mid(D0!FechaMovimiento, 7, 2) + "/" + Mid(D0!FechaMovimiento, 5, 2) + "/" + Mid(D0!FechaMovimiento, 1, 4), "dd-mmm-yyyy")
                      '----- Siguiente Registro
                      D0.MoveNext
                Wend
                FechaPago.ListIndex = 0
             Else
                MensajeError "Esta Boleta NO tiene Pagos Registrados"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             Screen.MousePointer = 0
          Else
             MensajeError "El Número de la Boleta NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub FechaPago_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub FechaPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Verifico si existe la Boleta
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Folio = " & Val(Campo(0).Text)
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       '----- Cargo Datos de la Boleta
       If Datavacio(D1, "") = False Then
          VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
          VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
          VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
          '----- Verifico si existe el Pago
          Set D2 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                         "NoPago = " & Val(Left(FechaPago.Text, 3)) & " AND " & _
                                                         "Estatus = 'A'"
          D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D2, "") = True Then
             MensajeError "El Número del Pago NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Obtengo la Fecha del Pago
             VFechaPago = IIf(IsNull(D2!FechaMovimiento), "", D2!FechaMovimiento)
             VImportePago = IIf(IsNull(D2!Importe), 0, D2!Importe)
          End If
          '----- Despliego Tipo de Prestamo
          If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
          '----- Despliego valores de la Boleta
          LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
          LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
          LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
          LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
          LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
          LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
          LImportePago.Caption = Format(VImportePago, "$##,###,##0.00")
          VUsuario = IIf(IsNull(D1!NoUsuario), 0, D1!NoUsuario)
          VEstatusRefrendo = DameEstatusTradicional(NoSucursalGLOBAL, Val(Campo(0).Text), Val(Left(FechaPago.Text, 3)))
          '----- Separo Letreros de Pagos y Tradicional
          If VTipoPrestamo = "PF" Then
             '----- Pagos
             LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
             LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
             LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
          Else
             '----- Tradicional
             LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
             LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
             LPagos.Caption = 1
          End If
          '----- Obtengo Usuario que hizo el Movimiento
          LUsuario.Caption = DameUsuario(VUsuario)
          Autorizacion = "*"
          '----- Valido que no haya un pago más abajo
          If HayPagosMayores(NoSucursalGLOBAL, Val(Campo(0).Text), Val(Left(FechaPago.Text, 3))) = "SI" Then
             Mensaje "Cancelación NO Procede debido a que existe un pago adelante" & Salto & _
                     "del que trata de cancelar, por favor verifique en el Historial del" & Salto & _
                     "Cliente para determinar el orden de la Cancealción"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido Cierre Diario
          If ValidaCierre(VFechaPago) = "SI" Then
             Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido que el Pago sea del dia de hoy
          If Val(VFechaPago) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
             '----- Obtengo Días hacia atrás
             Numero6 = CDate(FechaSISTEMA) - CDate(Mid(VFechaPago, 7, 2) + "/" + Mid(VFechaPago, 5, 2) + "/" + Mid(VFechaPago, 1, 4))
             '----- Solicito Número de Cancelación
             Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Cancelación" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Autorización de Cancelación", "")
             '----- Valido si Cancelaron o es menor de la Longitud Definida
             If Len(Trim(Autorizacion)) <> 19 Then
                Mensaje "Número de Autorización para Cancelación Inválido" & Salto & Salto & _
                        "Por Favor intente de Nuevo"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Obtengo Número de Autorización
             Numero1 = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
             Numero2 = NumeroFolio(Campo(0).Text)
             '----- Dias de Cancelación
             Numero3 = Mid(Autorizacion, 15, 1) + Mid(Autorizacion, 17, 1)
             '----- Número de Sucursal Real
             Numero4 = Format(NoSucursalGLOBAL, "000")
             '----- Número de Sucursal Capturada
             Numero7 = Mid(Autorizacion, 4, 1) + Mid(Autorizacion, 8, 1) + Mid(Autorizacion, 19, 1)
             '----- Número de Folio Capturado
             Numero8 = Mid(Autorizacion, 14, 1) + Mid(Autorizacion, 16, 1) + Mid(Autorizacion, 18, 1) + Mid(Autorizacion, 5, 1) + Mid(Autorizacion, 12, 1)
             Numero5 = Mid(Numero1, 1, 3) + Mid(Numero4, 1, 1) + Mid(Numero2, 4, 1) + "-" + _
                       Mid(Numero1, 4, 3) + Mid(Numero4, 2, 1) + Mid(Numero1, 7, 1) + Mid(Numero2, 5, 1) + "-" + _
                       Mid(Numero2, 1, 1) + Mid(Numero3, 1, 1) + Mid(Numero2, 2, 1) + Mid(Numero3, 2, 1) + Mid(Numero2, 3, 1) + Mid(Numero4, 3, 1)
             '----- Valido Días de Cancelación
             If Numero6 > Val(Numero3) Then
                Mensaje "La Cantidad de Días para Cancelar es MAYOR que la Autorizada: " & Numero6 & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido Número de Sucursal
             If Val(Numero4) <> Val(Numero7) Then
                Mensaje "Número de Sucursal de Autorización Inválida: " & Val(Numero7) & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido Número de Folio
             If Val(Numero2) <> Val(Numero8) Then
                Mensaje "Número de Folio a Cancelar Inválido" & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido Número de Autorización
             If Trim(Numero5) <> Trim(Autorizacion) Then
                Mensaje "Número de Autorización Inválido" & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
          End If
          '----- Habilito Motivo de Cancelación de Pago
          Campo(0).Enabled = False
          FechaPago.Enabled = False
          Campo(1).Enabled = True
          Campo(0).BackColor = WHITE
          Campo(1).SetFocus
          Exit Sub
       Else
          MensajeError "El Número de la Boleta NO Existe"
          Limpiar
          Campo(0).SetFocus
          Exit Sub
       End If
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 60
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si ya se le dio ENTER a la Fecha
                If Vacio(LCliente.Caption) = "S" Then
                   MensajeError "Favor de Teclear el ENTER al Número de Pago para obtener la Fechas posibles a Cancelar"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que este Capturado el Motivo de Cancelación del Pago
                If Val(Len(Campo(1).Text)) = 0 Then
                   MensajeError "El Motivo de la Cancelación del Pago es OBLIGATORIO"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Cancelación del Pago
                If Siono("Desea Confirmar la Cancelación del Pago ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cancelo el Pago en Caja
                   Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                                         "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                         "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                         "MotivoCancelacion = '" & Campo(1).Text & "' " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                               "NoPago = " & Val(Left(FechaPago.Text, 3)) & " AND " & _
                                                               "TipoPrestamo = '" & VTipoPrestamo & "'"
                   SCONEXION.Execute (Sql)
                   '----- Cancelo los Pagos Acumulados
                   Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                             "FechaMovimiento = '" & VFechaPago & "'"
                   SCONEXION.Execute (Sql)
                   '----- Activo Boletas dependiendo de si es Pago o Tradicional
                   If VTipoPrestamo = "PF" Then
                      '----- Activo el Pago
                      Sql = "UPDATE SICAEPagosFijos SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                            "NoPago = " & Val(Left(FechaPago.Text, 3))
                      SCONEXION.Execute (Sql)
                      '----- Cancelo Cambiate a Tradicional
                      Sql = "DELETE FROM SICAEBoletasCambiateTradicional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                              "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                              "Estatus = 'A'"
                      SCONEXION.Execute (Sql)
                      '----- Activo Liquidación Normal
                      If VEstatusBoleta = "FI" Or VEstatusBoleta = "FR" Or VEstatusBoleta = "FA" Or VEstatusBoleta = "FC" Then
                         Sql = "UPDATE SICAEBoletas SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "Folio = " & Val(Campo(0).Text)
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Cancelo Nota de Crédito Automática de PAGOS por ABONITOS
                      Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                         "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                         "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                         "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                         "MotivoCancelacion = 'POR CANCELACION DE PAGOS' " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                               "TipoPrestamo = 'PF' AND " & _
                                                               "FechaNota = '" & VFechaPago & "' AND " & _
                                                               "Autorizo IN ('GENERACION AUTOMATICA ABONITO-PAGOS NORMALES', " & _
                                                                            "'GENERACION AUTOMATICA ABONITO-PAGOS LIQUIDACION TOTAL', " & _
                                                                            "'GENERACION AUTOMATICA ABONITO-PAGOS ABONO A CAPITAL')"
                      SCONEXION.Execute (Sql)
                      '----- Revivo ABONITOS
                      ReviveABONITOS NoSucursalGLOBAL, VFechaPago, Val(Campo(0).Text)
                   Else
                      '***** R E F R E N D O (RE) *****
                      If VEstatusRefrendo = "RE" Then
                         '----- Elimino Posible Refrendo o Liquidación
                         Sql = "DELETE FROM SICAEBoletasTradicional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                         "Estatus = 'PE'"
                         SCONEXION.Execute (Sql)
                         '----- Activo el Refrendo
                         Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                                       "Refrendo = " & Val(Left(FechaPago.Text, 3))
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Nota de Crédito Automática de REFRENDO por BONIFICACION
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE REFRENDO' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo = 'GENERACION AUTOMATICA BONIFICACION POR REFRENDO'"
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Nota de Crédito Automática de REFRENDO por ABONITOS
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE REFREDNO' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo IN ('GENERACION AUTOMATICA ABONITO-TRADICIONAL POR REFRENDO')"
                         SCONEXION.Execute (Sql)
                         '----- Revivo ABONITOS
                         ReviveABONITOS NoSucursalGLOBAL, VFechaPago, Val(Campo(0).Text)
                      End If
                      '***** L I Q U I D A C I O N (LI, AC y CF) *****
                      If VEstatusRefrendo = "LI" Or VEstatusRefrendo = "AC" Or VEstatusRefrendo = "CF" Then
                         '----- Activo el Refrendo
                         Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                                       "Refrendo = " & Val(Left(FechaPago.Text, 3))
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Activo Liquidación Normal, Abono a Capital o Cambiate a Fijos
                      If VEstatusBoleta = "LI" Or VEstatusBoleta = "AC" Or VEstatusBoleta = "CF" Then
                         Sql = "UPDATE SICAEBoletas SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                            "TipoPrestamo = 'TR'"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Cancelo Nota de Crédito Automática de LIQUIDACION por BONIFICACION
                      If VEstatusBoleta = "LI" Then
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE LIQUIDACION' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo = 'GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION'"
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Nota de Crédito Automática de LIQUIDACION por ABONITOS
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE LIQUIDACION' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo IN ('GENERACION AUTOMATICA ABONITO-TRADICIONAL POR LIQUIDACION')"
                         SCONEXION.Execute (Sql)
                         '----- Revivo ABONITOS
                         ReviveABONITOS NoSucursalGLOBAL, VFechaPago, Val(Campo(0).Text)
                      End If
                      '----- Cancelo Nota de Crédito Automática de ABONO A CAPITAL por BONIFICACION
                      If VEstatusBoleta = "AC" Then
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE ABONO A CAPITAL' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo = 'GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL'"
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Nota de Crédito Automática de ABONO A CAPITAL por ABONITOS
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE ABONO A CAPITAL' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo IN ('GENERACION AUTOMATICA ABONITO-TRADICIONAL POR ABONO CAPITAL')"
                         SCONEXION.Execute (Sql)
                         '----- Revivo ABONITOS
                         ReviveABONITOS NoSucursalGLOBAL, VFechaPago, Val(Campo(0).Text)
                      End If
                      '----- Cancelo Nota de Crédito Automática de CAMBIO A PAGOS por BONIFICACION
                      If VEstatusBoleta = "CF" Then
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE CAMBIO PAGOS' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo = 'GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS'"
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Nota de Crédito Automática de CAMBIO A PAGOS por ABONITOS
                         Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                            "MotivoCancelacion = 'POR CANCELACION DE CAMBIO PAGOS' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                  "TipoPrestamo = 'TR' AND " & _
                                                                  "FechaNota = '" & VFechaPago & "' AND " & _
                                                                  "Autorizo IN ('GENERACION AUTOMATICA ABONITO-TRADICIONAL POR CAMBIO PAGOS')"
                         SCONEXION.Execute (Sql)
                         '----- Revivo ABONITOS
                         ReviveABONITOS NoSucursalGLOBAL, VFechaPago, Val(Campo(0).Text)
                      End If
                   End If
                   '----- Guardo Datos de Cancelación de Pago
                   VCancelacion = DameNumeroCancelacionSiguiente(NoSucursalGLOBAL)
                   Sql = "INSERT INTO SICAEPagosCancelados(NoCancelacion, FechaCancelacion, HoraCancelacion, TipoPrestamo, FolioBoleta, NoPago, MotivoCancelacion, NoUsuarioCancelacion, NoSucursal, Autorizacion, EstatusBoleta, EstatusRefrendo, TipoCancelacion, Cliente, Prestamo) " & _
                         "VALUES(" & VCancelacion & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & VTipoPrestamo & "', " & Val(Campo(0).Text) & ", " & Val(Left(FechaPago.Text, 3)) & ", '" & Campo(1).Text & "', " & NoUsuarioGLOBAL & ", " & NoSucursalGLOBAL & ", '" & Autorizacion & "', '" & VEstatusBoleta & "', '" & VEstatusRefrendo & "', 'N', '" & Trim(LCliente.Caption) & "', " & Val(Format(LPrestamo.Caption, "00000000000000.00")) & ")"
                   SCONEXION.Execute (Sql)
                   '----- Despliego Mensaje de Final
                   Mensaje "Cancelación de Pago realizado con Exito"
                   Screen.MousePointer = 0
                End If
                '----- Limpio Campos
                Limpiar
                Campo(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Cancelar Pagos
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LTipoPrestamo.Caption = ""
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LFechaBoleta.Caption = ""
    LUsuario.Caption = ""
    LImportePago.Caption = ""
    Autorizacion = "*"
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(0).Enabled = True
    Campo(1).Enabled = False
    FechaPago.Clear
    FechaPago.Enabled = True
End Sub
