VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MJUtileriasVentasReimpresionTickets 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Utilerías: Ventas de Joyería: Reimpresión de Tickets"
   ClientHeight    =   4590
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño02090106.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4590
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
         Left            =   4980
         TabIndex        =   1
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
      Begin VB.Label Label1 
         Caption         =   "Folio de Nota de Remisión:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha de Pago:"
         Height          =   195
         Left            =   3720
         TabIndex        =   24
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   2895
      Left            =   60
      TabIndex        =   2
      Top             =   1680
      Width           =   8775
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
         TabIndex        =   22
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
         TabIndex        =   20
         Top             =   1680
         Width           =   1815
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
         TabIndex        =   23
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Descuento:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   21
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
            Object.ToolTipText     =   "Reimpresión de Tickets de Ventas de Joyería"
            ImageIndex      =   21
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   5040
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
            Picture         =   "SisCasaEmpeño02090106.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":4EC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":51DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":5AB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090106.frx":5DD2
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
Attribute VB_Name = "MJUtileriasVentasReimpresionTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJUtileriasVentasReimpresionTickets
'   ARCHIVO     : SisCasaEmpeño02090106.frm
'   FUNCION     : OPCIONES: JOYERIA: UTILERIAS: VENTAS: REIMPRESION DE TICKETS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 06-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VTipoVenta As String
Dim VImporteRecibido As Double
Dim VBolsa As Long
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
             Mensaje "El Número de la Nota de Remisión NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego valores de la Nota de Remisión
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
             VTipoVenta = IIf(IsNull(D1!TipoVenta), "", D1!TipoVenta)
             VImporteRecibido = IIf(IsNull(D1!PagoRecibido), 0, D1!PagoRecibido)
             CantidadPASO01 = IIf(IsNull(D1!ImporteEfectivo), 0, D1!ImporteEfectivo)
             CantidadPASO02 = IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher)
             CantidadPASO03 = IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
             CantidadPASO04 = CantidadPASO01 + CantidadPASO02 + CantidadPASO03
             VBolsa = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             '----- Determino Pagos
             FechaPago.Clear
             If VTipoVenta = "T" Then
                '----- Cargo Fecha de Pago TOTAL
                FechaPago.AddItem "01: " + LFecha.Caption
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
                         FechaPago.AddItem Format(D0!NoPago, "00") + ": " + Format(Mid(D0!FechaPago, 7, 2) + "/" + Mid(D0!FechaPago, 5, 2) + "/" + Mid(D0!FechaPago, 1, 4), "dd-mmm-yyyy")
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
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub FechaPago_Click()
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                      "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                      "NoPago = " & Val(Left(FechaPago.Text, 2)) & " AND " & _
                                                      "Estatus = 'A'"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Actualizo Usuario
       LUsuario.Caption = DameUsuario(D0!NoUsuario)
       LUsuario.Refresh
    End If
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
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido si el Sistema esta configurado para Tickets
                If ConTICKET = "NO" Then
                   Mensaje "El Sistema de Casas de Empeño SICAE no está" & Salto & _
                           "configurado para imprimir Tickets" & Salto & Salto & _
                           "Intente más Tarde "
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se tecleo el Folio de la Nota de Remisión
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Nota de Remisión"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la ReImpresión de la Nota de Remisión
                If Siono("Desea Reimprimir la Nota de Remisión ?") = True Then
                   Screen.MousePointer = 11
                   If VTipoVenta = "T" Then
                      '----- Ticket de Venta TOTAL
                      ImprimeTicketVenta Val(Campo(0).Text), 0
                   Else
                      If VTipoVenta = "S" And Val(Left(FechaPago.Text, 2)) = 1 Then
                         '----- Ticket de Venta de SEPARADO
                         ImprimeTicketVenta Val(Campo(0).Text), Val(Left(FechaPago.Text, 2))
                      Else
                         '----- Ticket de PAGO
                         ImprimeTicketPago Val(Campo(0).Text), Val(Left(FechaPago.Text, 2))
                      End If
                   End If
                   '----- Despliego Mensaje de Final
                   Mensaje "ReImpresión del Ticket de la Nota de Remisión realizado con Exito"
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
           Case Is = 1  '----- ReImpresión de Tickets de Ventas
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
    FechaPago.Clear
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketVenta(F As Long, NP As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro("====================", 20)
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    Printer.Print " " + AjustaCentro("====================", 20)
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro("NOTA DE REMISION", 20)
    If LTipoVenta.Caption = "SEPARADO" Then
       Printer.Print " " + AjustaCentro("S E P A R A D O", 20)
    Else
       Printer.Print " " + AjustaCentro("T O T A L", 20)
    End If
    Printer.Print "=== C O P I A ==="
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    If NP = 0 Then
       Printer.Print AjustaCentro("NUMERO " & F, 16)
    Else
       Printer.Print AjustaCentro("NUMERO " & F & "-" & NP, 16)
    End If
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " C L I E N T E: "
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " Folio de Nota: " & LFolioNota.Caption
    If NP <> 0 Then
       Printer.Print " Pago Número  : " & NP
    End If
    If VBolsa <> 0 Then
       Printer.Print " No. Bolsa    : " & VBolsa
    End If
    Printer.Print " "
    Printer.Print "   CANT.   C A T E G O R I A  "
    Printer.Print " -------- --------------------"
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "FolioRemision = " & F & " ORDER BY Consecutivo"
    D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       D3.MoveFirst
       While Not D3.EOF
             '----- Imprimo Detalle
             Printer.Print " " + AjustaDer(Format(D3!Cantidad, "#,##0.00"), 8) + " " + Left(DameNombreCategoriaJoyeria(D3!NoCategoriaJoyeria), 16) + " " + Left(DameNombreClasificacionJoyeria(D3!NoClasificacion), 3)
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    '----- Pago Recibido
    Printer.Print " "
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(LTotal.Caption, 14)
    If LTipoVenta.Caption = "SEPARADO" Then
       Printer.Print " SEPARADO     : " + AjustaDer(Format(CantidadPASO04, "$##,###,##0.00"), 14)
    End If
    Printer.Print " PAGO RECIBIDO: " + AjustaDer(Format(VImporteRecibido, "$##,###,##0.00"), 14)
    If LTipoVenta.Caption = "SEPARADO" Then
       If VImporteRecibido - CantidadPASO04 >= 0 Then
          Printer.Print " CAMBIO       : " + AjustaDer(Format(VImporteRecibido - CantidadPASO04, "$##,###,##0.00"), 14)
       Else
          Printer.Print " CAMBIO       : " + AjustaDer(Format(0, "$##,###,##0.00"), 14)
       End If
    Else
       If VImporteRecibido - Val(StripString(LTotal.Caption)) >= 0 Then
          Printer.Print " CAMBIO       : " + AjustaDer(Format(VImporteRecibido - Val(StripString(LTotal.Caption)), "$##,###,##0.00"), 14)
       Else
          Printer.Print " CAMBIO       : " + AjustaDer(Format(0, "$##,###,##0.00"), 14)
       End If
    End If
    If LModo.Caption = "MIXTO" Then
       If CantidadPASO01 <> 0 Then
          Printer.Print " EFECTIVO     : " + AjustaDer(Format(CantidadPASO01, "$##,###,##0.00"), 14)
       End If
       If CantidadPASO02 <> 0 Then
          Printer.Print " VOUCHER      : " + AjustaDer(Format(CantidadPASO02, "$##,###,##0.00"), 14)
       End If
       If CantidadPASO03 <> 0 Then
          Printer.Print " DEBITO       : " + AjustaDer(Format(CantidadPASO03, "$##,###,##0.00"), 14)
       End If
    End If
    If NP = 1 Then
       Printer.Print " SALDO A PAGAR: " + AjustaDer(Format(Val(StripString(LTotal.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03), "$##,###,##0.00"), 14)
       Printer.Print " FECHA LIMITE : " + LFechaLimite.Caption
    End If
    Printer.Print " "
    Printer.Print " TIPO DE PAGO : " + LModo.Caption
    Printer.Print " TIPO DE VENTA: " + LTipoVenta.Caption
    Printer.Print " "
    '----- Imprimo Final del Ticket
    Printer.Print " CAJA : " + AjustaIzq(LUsuario.Caption, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " VENDE: " + AjustaIzq(LVendedor.Caption, 23)
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketPago(F As Long, NP As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Obtengo Datos del Pago
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                       "FolioRemision = " & F & " AND " & _
                                                                       "NoPago = " & NP
    D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       '----- Imprimo Encabezado del Ticket
       Printer.Print " " + AjustaCentro("====================", 20)
       Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
       If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
          Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
       End If
       Printer.Print " " + AjustaCentro("====================", 20)
       If TicketGLOBAL = "LARGO" Then
          Printer.FontBold = False: Printer.FontSize = 10
          Printer.Print DatosTicketGLOBAL
          Printer.FontBold = True
       End If
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
       If D3!TipoVenta = "L" Then
          Printer.Print " " + AjustaCentro("LIQUIDACION  DE", 20)
          Printer.Print " " + AjustaCentro("S E P A R A D O", 20)
       Else
          Printer.Print " " + AjustaCentro("PAGO DE SEPARADO", 20)
       End If
       Printer.Print "=== C O P I A ==="
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
       Printer.Print AjustaCentro("PAGO " & F & "-" & NP, 16)
       Printer.FontSize = 10
       Printer.FontBold = False
       Printer.Print " "
       Printer.Print " C L I E N T E: "
       Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
       Printer.Print " Nota de Remisión: " & F
       If VBolsa <> 0 Then
          Printer.Print " No. Bolsa       : " & VBolsa
       End If
       If D3!TipoVenta = "L" Then
          Printer.Print " "
          Printer.Print "   CANT.   C A T E G O R I A  "
          Printer.Print " -------- --------------------"
          Set D4 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND FolioRemision = " & F & " ORDER BY Consecutivo"
          D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D4, "") = False Then
             D4.MoveFirst
             While Not D4.EOF
                   '----- Imprimo Detalle
                   Printer.Print " " + AjustaDer(Format(D4!Cantidad, "#,##0.00"), 8) + " " + Left(DameNombreCategoriaJoyeria(D4!NoCategoriaJoyeria), 16) + " " + Left(DameNombreClasificacionJoyeria(D4!NoClasificacion), 3)
                   '----- Siguiente Registro
                   D4.MoveNext
             Wend
          End If
       End If
       '----- Pago Recibido
       Printer.Print " "
       Printer.Print " TOTAL A PAGAR: " + AjustaDer(LTotal.Caption, 14)
       Printer.Print " IMPORTE PAGO : " + AjustaDer(Format(D3!ImporteEfectivo + D3!ImporteVoucher + D3!ImporteDebito, "$##,###,##0.00"), 14)
       Printer.Print " SALDO A PAGAR: " + AjustaDer(Format(D3!SaldoPagar, "$##,###,##0.00"), 14)
       Printer.Print " PAGO RECIBIDO: " + AjustaDer(Format(D3!ImporteRecibido, "$##,###,##0.00"), 14)
       If D3!TipoVenta = "L" Then
          If D3!ImporteRecibido > D3!SaldoPagar Then
             Printer.Print " CAMBIO       : " + AjustaDer(Format(D3!ImporteRecibido - D3!Importe, "$###,###,##0.00"), 14)
          Else
             Printer.Print " CAMBIO       : " + AjustaDer(Format(0, "$##,###,##0.00"), 14)
          End If
       Else
          If D3!ImporteRecibido > D3!ImporteEfectivo + D3!ImporteVoucher + D3!ImporteDebito Then
             Printer.Print " CAMBIO       : " + AjustaDer(Format(D3!ImporteRecibido - (D3!ImporteEfectivo + D3!ImporteVoucher + D3!ImporteDebito), "$###,###,##0.00"), 14)
          Else
             Printer.Print " CAMBIO       : " + AjustaDer(Format(0, "$##,###,##0.00"), 14)
          End If
       End If
       If D3!Modo = "M" Then
          If D3!ImporteEfectivo <> 0 Then
             Printer.Print " EFECTIVO     : " + AjustaDer(Format(D3!ImporteEfectivo, "$##,###,##0.00"), 14)
          End If
          If D3!ImporteVoucher <> 0 Then
             Printer.Print " VOUCHER      : " + AjustaDer(Format(D3!ImporteVoucher, "$##,###,##0.00"), 14)
          End If
          If D3!ImporteDebito <> 0 Then
             Printer.Print " DEBITO       : " + AjustaDer(Format(D3!ImporteDebito, "$##,###,##0.00"), 14)
          End If
       End If
       If D3!TipoVenta <> "L" Then
          Printer.Print " RESTO A PAGAR: " + AjustaDer(Format(D3!RestoPagar, "$##,###,##0.00"), 14)
       End If
       Printer.Print " "
       If D3!TipoVenta = "L" Then
          Printer.Print AjustaCentro("NOTA DE REMISION PAGADA", 30)
          Printer.Print AjustaCentro("EN SU TOTALIDAD", 30)
          Printer.Print " "
       End If
       '----- Imprimo Final del Ticket
       Printer.Print " CAJA : " + AjustaIzq(LUsuario.Caption, 15) + " " + Format(NumeroCAJA, "000")
       Printer.Print " VENDE: " + AjustaIzq(LVendedor.Caption, 23)
       Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
       Printer.EndDoc
    End If
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
