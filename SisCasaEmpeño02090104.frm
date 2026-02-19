VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MJUtileriasVentasCancelaciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Utilerías: Ventas de Joyería: Cancelaciones"
   ClientHeight    =   5430
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño02090104.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5430
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   8775
      Begin VB.ComboBox FechaPago 
         Height          =   315
         Left            =   4920
         TabIndex        =   31
         Top             =   300
         Width           =   1875
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   2160
         TabIndex        =   0
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha de Pago:"
         Height          =   195
         Left            =   3660
         TabIndex        =   32
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Nota de Remisión:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3735
      Left            =   60
      TabIndex        =   2
      Top             =   1680
      Width           =   8775
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1140
         TabIndex        =   1
         Top             =   3060
         Width           =   7035
      End
      Begin VB.Label LFechaLimite 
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
         Left            =   4680
         TabIndex        =   29
         Top             =   1860
         Width           =   3915
      End
      Begin VB.Label LTotal 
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
         Left            =   1500
         TabIndex        =   27
         Top             =   2400
         Width           =   1815
      End
      Begin VB.Label LVendedor 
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
         Height          =   495
         Left            =   4680
         TabIndex        =   25
         Top             =   960
         Width           =   3915
      End
      Begin VB.Label LVoucher 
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
         Left            =   1500
         TabIndex        =   23
         Top             =   2040
         Width           =   1815
      End
      Begin VB.Label LDescuento 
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
         Left            =   1500
         TabIndex        =   21
         Top             =   1680
         Width           =   1815
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   300
         Top             =   2880
         Width           =   8175
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   540
         TabIndex        =   20
         Top             =   3120
         Width           =   2115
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
         Left            =   4680
         TabIndex        =   18
         Top             =   1500
         Width           =   3915
      End
      Begin VB.Label LFecha 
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
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label LSubTotal 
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
         Left            =   1500
         TabIndex        =   14
         Top             =   1320
         Width           =   1815
      End
      Begin VB.Label LModo 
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
         Left            =   4680
         TabIndex        =   13
         Top             =   600
         Width           =   1395
      End
      Begin VB.Label LFolioNota 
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
         Left            =   1500
         TabIndex        =   12
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label Label9 
         Caption         =   "Modo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   3480
         TabIndex        =   11
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Folio Nota:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   10
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label LTipoVenta 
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
         Left            =   1500
         TabIndex        =   8
         Top             =   600
         Width           =   1815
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
         Left            =   1500
         TabIndex        =   6
         Top             =   240
         Width           =   7095
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "Tipo Venta:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "SubTotal:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   15
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   6240
         TabIndex        =   17
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   3480
         TabIndex        =   19
         Top             =   1560
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión Voucher:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   24
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Descuento:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   22
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Total:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   26
         Top             =   2460
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Vendedor:"
         Height          =   195
         Index           =   10
         Left            =   3480
         TabIndex        =   28
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Límite:"
         Height          =   195
         Index           =   2
         Left            =   3480
         TabIndex        =   30
         Top             =   1920
         Width           =   2595
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   1588
      ButtonWidth     =   3757
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "           F6 Confirmar           "
            Object.ToolTipText     =   "Cancelación de Notas de Remisión de Ventas de Joyería"
            ImageIndex      =   21
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   5700
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   21
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":4EC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":579E
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":5AB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090104.frx":5DD2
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
Attribute VB_Name = "MJUtileriasVentasCancelaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJUtileriasVentasCancelacionesVentas
'   ARCHIVO     : SisCasaEmpeño02090104.frm
'   FUNCION     : OPCIONES: JOYERIA: UTILERIAS: VENTAS: CANCELACIONES DE VENTAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFechaMovimiento As String
Dim VTipoVenta As String
Dim VEstatusPago As String
Dim VAnioSalida As Integer
Dim VFolioSalida As Integer
Dim VFechaPaso As String
Dim VFechaPago As String
Dim VPago As Integer
Dim VCaja As Integer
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
       If Index = 0 Then
          KeyAscii = 0
          '----- Valido que exista la Nota de Remisión
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                              "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de la Nota de Remisión NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego valores de la Boleta
             LCliente.Caption = IIf(IsNull(D1!Cliente), "", D1!Cliente)
             LTipoVenta.Caption = IIf(IsNull(D1!TipoVenta), "", IIf(D1!TipoVenta = "T", "TOTAL", "SEPARADO"))
             LModo.Caption = IIf(IsNull(D1!Modo), "", DameModoPago(D1!Modo))
             LFecha.Caption = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             LFolioNota.Caption = IIf(IsNull(D1!FolioNota), "0", Trim(D1!FolioNota))
             LSubTotal.Caption = IIf(IsNull(D1!SubTotal), "$0.00", Format(D1!SubTotal, "$##,###,##0.00"))
             LDescuento.Caption = IIf(IsNull(D1!Descuento), "$0.00", Format(D1!Descuento, "$##,###,##0.00"))
             LVoucher.Caption = IIf(IsNull(D1!ComisionVoucher), "$0.00", Format(D1!ComisionVoucher, "$##,###,##0.00"))
             LTotal.Caption = IIf(IsNull(D1!TotalPagar), "$0.00", Format(D1!TotalPagar, "$##,###,##0.00"))
             LVendedor.Caption = IIf(IsNull(D1!NoVendedor), "", DameNombreVendedor(D1!NoVendedor))
             LUsuario.Caption = DameUsuario(D1!NoUsuario)
             LFechaLimite.Caption = IIf(IsNull(D1!FechaLimite), "", Format(Mid(D1!FechaLimite, 7, 2) + "/" + Mid(D1!FechaLimite, 5, 2) + "/" + Mid(D1!FechaLimite, 1, 4), "dd-mmm-yyyy"))
             VFechaMovimiento = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
             VTipoVenta = IIf(IsNull(D1!TipoVenta), "", D1!TipoVenta)
             VEstatusPago = IIf(IsNull(D1!EstatusPago), "", D1!EstatusPago)
             VAnioSalida = IIf(IsNull(D1!FechaMovimiento), 0, Val(Left(D1!FechaMovimiento, 4)))
             VFolioSalida = IIf(IsNull(D1!FolioSalida), 0, D1!FolioSalida)
             '----- Determino Pagos
             FechaPago.Clear
             If VTipoVenta = "T" Then
                '----- Cargo Fecha de Pago TOTAL
                FechaPago.AddItem "01: " + LFecha.Caption + " " + Format(D1!Caja, "00")
                FechaPago.ListIndex = 0
             Else
                '----- Cargo Posibles Fechas de Pago
                Set D0 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                                  "Estatus = 'A'"
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   While Not D0.EOF
                         '----- Cargo Fecha y Número de Pago
                         FechaPago.AddItem Format(D0!NoPago, "00") + ": " + Format(Mid(D0!FechaPago, 7, 2) + "/" + Mid(D0!FechaPago, 5, 2) + "/" + Mid(D0!FechaPago, 1, 4), "dd-mmm-yyyy") + " " + Format(D0!Caja, "00")
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                   FechaPago.ListIndex = 0
                Else
                   MensajeError "Esta Nota de Remisión NO tiene Pagos Registrados"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
             End If
             '----- Habilito Motivo de Cancelación de Pago
             Campo(0).Enabled = False
             Campo(0).BackColor = WHITE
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
       '----- Valido Cierre Diario
       If ValidaCierre(Format(Mid(FechaPago.Text, 5, 11), "yyyymmdd")) = "SI" Then
          Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
          Limpiar
          Campo(0).SetFocus
          Exit Sub
       End If
       '----- Valido que Fecha de Movimiento sea Hoy
       If Val(Format(Mid(FechaPago.Text, 5, 11), "yyyymmdd")) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
          '----- Obtengo Días hacia atrás
          Numero6 = CDate(FechaSISTEMA) - CDate(Mid(FechaPago.Text, 5, 11))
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
       '----- Establezco Controles
       FechaPago.Enabled = False
       Campo(1).Enabled = True
       Sendkeys "{Tab}"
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
                '----- Establezco Colores
                Campo(1).BackColor = WHITE
                '----- Verifico si se tecleo el Folio de la Nota de Remisión
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Nota de Remisión"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se dio ENTER a la Fecha de Pago
                If FechaPago.Enabled = True Then
                   MensajeError "Favor de Seleccionar el Número de Pago a Cancelar " & Salto & _
                                "dando un [ENTER] al Número de Pago y Fecha Requerido"
                   FechaPago.SetFocus
                   Exit Sub
                End If
                '----- Verifico el Motivo de la Cancelación
                If Vacio(Campo(1).Text) = "S" Then
                   MensajeError "Favor de Teclear el Motivo de la Cancelación de la Nota de Remisión"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para Cancelar Notas de Remisión
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización Cancelación de Nota Remisión"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Cancelar Notas de Remisión"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Obtengo Valores de Pago
                VFechaPago = Format(Mid(FechaPago.Text, 5, 11), "yyyymmdd")
                VPago = Val(Left(FechaPago.Text, 2))
                VCaja = Mid(FechaPago.Text, 17, 2)
                '----- Confirmar la Cancelación de la Nota de Remisión
                If Siono("Desea Cancelar la Nota de Remisión ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cancelo Nota de Remisión para TOTAL y SEPARADO
                   If (VTipoVenta = "T" Or VTipoVenta = "S") And Val(Left(FechaPago.Text, 2)) = 1 Then
                      Sql = "UPDATE SICAEVentasJoyeriaGeneral SET Estatus = 'C', " & _
                                                                 "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                 "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                 "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                 "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                       "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                                       "Estatus = 'A'"
                      SCONEXION.Execute (Sql)
                      '----- Afecto Salida de Billete/Moneda
                      AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "ENTRADA", VFechaPago, VCaja, "PAGO DE VENTA DE ELECTRONICOS", "-", 0
                   End If
                   '----- Cancelo Pago de Separado
                   If VTipoVenta = "S" And Val(Left(FechaPago.Text, 2)) = 1 Then
                      Sql = "UPDATE SICAEVentasJoyeriaPagos SET Estatus = 'C', " & _
                                                               "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                               "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                               "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                               "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                                     "NoPago = 1 AND " & _
                                                                     "Estatus = 'A' AND " & _
                                                                     "TipoVenta = 'S'"
                      SCONEXION.Execute (Sql)
                      '----- Afecto Salida de Billete/Moneda
                      AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "ENTRADA", VFechaPago, VCaja, "PAGO DE VENTA DE ELECTRONICOS", "-", 1
                   End If
                   '----- Cancelo Pagos Solamente
                   If Val(Left(FechaPago.Text, 2)) <> 1 Then
                      Sql = "UPDATE SICAEVentasJoyeriaPagos SET Estatus = 'C', " & _
                                                               "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                               "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                               "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                               "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                                     "NoPago = " & Val(Left(FechaPago.Text, 2)) & " AND " & _
                                                                     "Estatus = 'A' AND " & _
                                                                     "TipoVenta = 'P'"
                      SCONEXION.Execute (Sql)
                      '----- Afecto Salida de Billete/Moneda
                      AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "ENTRADA", VFechaPago, VCaja, "PAGO DE VENTA DE ELECTRONICOS", "-", VPago
                   End If
                   '------ Afectación del Inventario de Ventas
                   If (VTipoVenta = "T" Or VTipoVenta = "S") And Val(Left(FechaPago.Text, 2)) = 1 Then
                      '----- Cancelo Salida de Inventario de Ventas
                      Sql = "UPDATE SICAEInventarioJoyeriaSalidas SET Estatus = 'C', " & _
                                                                     "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                     "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                     "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                     "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "AnioSalida = " & VAnioSalida & " AND " & _
                                                                           "FolioSalida = " & VFolioSalida & " AND " & _
                                                                           "Estatus = 'A'"
                      SCONEXION.Execute (Sql)
                      '----- Afecto Inventario de Ventas
                      Set D2 = New ADODB.Recordset
                      Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                          "FolioRemision = " & Val(Campo(0).Text) & " " & _
                                                                          "ORDER BY Consecutivo"
                      D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                      If Datavacio(D2, "") = False Then
                         D2.MoveFirst
                         While Not D2.EOF
                               '----- Afecto Salidas de Inventario de Ventas
                               If SiAfectaInventarioJoyeria(D2!NoCategoriaJoyeria) = "S" Then
                                  AfectaInventarioJoyeria NoSucursalGLOBAL, D2!NoCategoriaJoyeria, D2!NoClasificacion, D2!Cantidad, "+"
                               End If
                               '----- Siguiente Registro
                               D2.MoveNext
                         Wend
                      End If
                   End If
                   '----- Cancelo Liquidación de Separado
                   If VTipoVenta = "S" And VEstatusPago = "S" Then
                      '----- Activo Nota de Remisión
                      Sql = "UPDATE SICAEVentasJoyeriaGeneral SET EstatusPago = 'N' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                         "FolioRemision = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Cancelo Liquidación
                      Sql = "UPDATE SICAEVentasJoyeriaPagos SET Estatus = 'C', " & _
                                                               "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                               "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                               "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                               "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                                     "NoPago = " & Val(Left(FechaPago.Text, 2)) & " AND " & _
                                                                     "Estatus = 'A' AND " & _
                                                                     "TipoVenta = 'L'"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Despliego Mensaje de Final
                   Mensaje "Nota de Remisión Cancelada con Exito"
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
           Case Is = 1  '----- Cancelar Notas de Remisión de Ventas
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LCliente.Caption = ""
    LTipoVenta.Caption = ""
    LModo.Caption = ""
    LFecha.Caption = ""
    LFolioNota.Caption = ""
    LSubTotal.Caption = ""
    LDescuento.Caption = ""
    LVoucher.Caption = ""
    LTotal.Caption = ""
    LVendedor.Caption = ""
    LUsuario.Caption = ""
    LFechaLimite.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    FechaPago.Clear
    FechaPago.Enabled = True
    Campo(0).Enabled = True
    Campo(1).Enabled = False
End Sub
