VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MSCapturaServicios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - SERVICIOS - Opciones: Captura de Servicios"
   ClientHeight    =   6210
   ClientLeft      =   2640
   ClientTop       =   4635
   ClientWidth     =   14235
   DrawMode        =   14  'Copy Pen
   Icon            =   "SisCasaEmpeño021101.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   14235
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameCaptura 
      Height          =   5295
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   14175
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   675
         Index           =   3
         Left            =   2220
         TabIndex        =   4
         Top             =   3300
         Width           =   3795
      End
      Begin VB.TextBox Campo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   675
         Index           =   2
         Left            =   2220
         TabIndex        =   3
         Top             =   2580
         Width           =   11775
      End
      Begin VB.TextBox Campo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C000&
         Height          =   675
         Index           =   1
         Left            =   2220
         TabIndex        =   2
         Top             =   1860
         Width           =   11775
      End
      Begin VB.ComboBox Servicio 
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
         Height          =   720
         Left            =   2220
         TabIndex        =   0
         Top             =   360
         Width           =   11835
      End
      Begin VB.TextBox Campo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   675
         Index           =   0
         Left            =   2220
         TabIndex        =   1
         Top             =   1140
         Width           =   11775
      End
      Begin VB.Label LImporte 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   1095
         Left            =   2220
         TabIndex        =   12
         Top             =   4020
         Width           =   3795
      End
      Begin VB.Label LComision 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   27.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   1815
         Left            =   6120
         TabIndex        =   11
         Top             =   3300
         Width           =   7875
      End
      Begin VB.Label Label5 
         Caption         =   "Autorización:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   180
         TabIndex        =   10
         Top             =   2580
         Width           =   5295
      End
      Begin VB.Label Label4 
         Caption         =   "Referencia:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   180
         TabIndex        =   9
         Top             =   1140
         Width           =   5295
      End
      Begin VB.Label Label2 
         Caption         =   "Servicio:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   180
         TabIndex        =   8
         Top             =   360
         Width           =   3255
      End
      Begin VB.Label Label1 
         Caption         =   "Importe:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   180
         TabIndex        =   7
         Top             =   3300
         Width           =   3675
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   14235
      _ExtentX        =   25109
      _ExtentY        =   1588
      ButtonWidth     =   3281
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Cancelación de Compras de Monedas"
            ImageIndex      =   17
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
      Top             =   8640
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":4FFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":5316
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021101.frx":5BF0
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Limpiar 
         Caption         =   "Limpiar Datos"
         Shortcut        =   {F7}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MSCapturaServicios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaServicios
'   ARCHIVO     : SisCasaEmpeño021101.frm
'   FUNCION     : OPCIONES: SERVICIOS: CAPTURA
'   FECHA INICIO: 01-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VComision As Double
Dim VTotal As Double
Dim VCambio As Double
Dim FolioSiguiente As Long
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 3 Then Campo(3).Text = Format(Campo(3).Text, "########0.00")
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
       If Index = 1 Then
          '----- Valido Confirmacion de Referencia
          If Val(Campo(0).Text) <> Val(Campo(1).Text) Then
             MensajeError "La Confirmación de la Referencia es Inválida"
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 3 Then Campo(3).Text = Format(Campo(3).Text, "$###,###,##0.00")
    If Index = 3 Then CalculaTotal
End Sub
Private Sub Form_Load()
    '----- Inicio de Forma
    Campo(0).MaxLength = 40
    Campo(1).MaxLength = 40
    Campo(2).MaxLength = 40
    Campo(3).MaxLength = 12
    '----- Limpiar Datos
    Limpiar
    '----- Cargar Servicios
    CargoServicios
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Valido Confirmacion de Referencia
    If Val(Campo(0).Text) <> Val(Campo(1).Text) Then
       MensajeError "La Confirmación de la Referencia es Inválida"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Valido Importe
    If Val(Format(Campo(3).Text, "000000000000.00")) = 0 Then
       MensajeError "El Importe NO puede ser CERO"
       Campo(3).SetFocus
       Exit Sub
    End If
    '----- Valido Autorización
    If Vacio(Campo(2).Text) = "S" Then
       If Siono("No hay ningún Valor en la Autorización" + Salto + Salto + "Desea continuar sin Autorizacion ?") = True Then
          Campo(2).Text = " "
       Else
          Campo(2).SetFocus
          Exit Sub
       End If
    End If
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(3).Text) = "SI" Then
       MensajeError "El Importe a Recibir es Inválido porque tiene más de 1 Punto Decimal"
       Campo(3).BackColor = YELLOW
       Campo(3).SelStart = 0
       Campo(3).SelLength = Len(Campo(3).Text)
       Campo(3).SetFocus
       Exit Sub
    End If
    '----- Aceptar Cobro
    If Siono("Desea Confirmar el Movimiento ?") = True Then
       '----- Aceptar Pago
       CalculaTotal
       CantidadPASO = 0
       MBAceptarPago.LTotal.Caption = Format(VTotal + VComision, "$###,##0.00")
       MBAceptarPago.Show 1
       '----- Valido Pago
       If CantidadPASO < (VTotal + VComision) Then
          MensajeError "El Importe Recibido es MENOR al Total a Pagar, Movimiento NO Procede"
          Servicio.SetFocus
          Exit Sub
       End If
       '----- Calculo Cambio
       VCambio = CantidadPASO - (VTotal + VComision)
       Screen.MousePointer = 11
       '----- Obtegno Número de Remisión Siguiente
       FolioSiguiente = DameNumeroFolioSiguienteServicios(NoSucursalGLOBAL)
       '----- Guardo Datos Generales
       Sql = "INSERT INTO SICAEPagosServicios(NoSucursal, NoPago, NoServicio, FechaPago, HoraPago, Referencia, Autorizacion, Importe, Comision, Total, ImporteRecibido, Cambio, NoUsuario, Caja, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, FechaAlta) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & DameNumeroServicio(Servicio.Text) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(DeterminaHoraServidor(), "hh:mm:ss") & "', '" & Trim(Campo(0).Text) & "', '" & Trim(Campo(2).Text) & "', " & Val(Format(VTotal, "00000000000000.00")) & ", " & _
             Val(Format(VComision, "00000000000000.00")) & ", " & Val(Format(VTotal + VComision, "00000000000000.00")) & ", " & Val(Format(CantidadPASO, "00000000000000.00")) & ", " & Val(Format(VCambio, "00000000000000.00")) & ", " & NoUsuarioGLOBAL & ", " & NumeroCAJA & ", 'A', 0, '*', ' ', ' ', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       '----- Impresión del Ticket
       If ConTICKET = "SI" Then
          ImprimeTicketServicio FolioSiguiente
       End If
       Screen.MousePointer = 0
       '----- Captura Denominación de BILLETE / MONEDA
       CantidadImportePASO = Val(Format(CantidadPASO, "00000000000000.00"))
       CambioPASO = 0
       If VCambio <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
       NoCajaPASO = NumeroCAJA
       ProvienePASO = "PAGO DE SERVICIOS"
       TipoPASO = "ENTRADA"
       SignoPASO = "+"
       FolioMovimientoPASO = FolioSiguiente
       PagoPASO = 0
       MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
       MBCapturaDenominacion.LImporte.Caption = Format(CantidadPASO, "$###,##0.00")
       MBCapturaDenominacion.Show 1
       DoEvents
       '----- Regreso Cambio
       If VCambio <> 0 Then
          CantidadImportePASO = Val(Format(VCambio, "00000000000000.00"))
          CambioPASO = 0
          MensajePASO = "SI"
          NoCajaPASO = NumeroCAJA
          ProvienePASO = "CAMBIO"
          TipoPASO = "SALIDA"
          SignoPASO = "-"
          FolioMovimientoPASO = 0
          PagoPASO = 0
          MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
          MBCapturaDenominacion.LImporte.Caption = Format(VCambio, "$###,##0.00")
          MBCapturaDenominacion.Show 1
          DoEvents
       End If
    End If
    Limpiar
    Servicio.SetFocus
End Sub
Private Sub Mnu_Opciones_Limpiar_Click()
    '----- Limpiar Datos
    Limpiar
    Servicio.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Servicio_Click()
    '----- Busco Comisión del Servicio
    VComision = DameComisionServicio(Servicio.Text)
    If VComision <> 0 Then
       LComision.Caption = "Por este Servicio se cobra una Comisión de " & Format(VComision, "$###,##0.00")
    Else
       LComision.Caption = "Por este Servicio NO se cobra ninguna Comisión"
    End If
    '----- Calculo Total
    CalculaTotal
End Sub
Private Sub Servicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Servicio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2  '----- Limpiar DAtos
                Mnu_Opciones_Limpiar_Click
           Case Is = 3  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub CargoServicios()
    '----- Cargo Servicios
    Sql = "SELECT * FROM SICAECatalogoServicios ORDER BY Descripcion"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Servicio.Clear
       While Not D1.EOF
             '----- Agrego Servicio
             Servicio.AddItem Trim(D1!Descripcion)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Servicio.ListIndex = 0
    End If
End Sub
Private Sub Limpiar()
    '----- Limpio Datos
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = ""
    Campo(3).Text = "$0.00"
    If Vacio(Servicio.Text) = "N" Then Servicio.ListIndex = 0
    LImporte.Caption = ""
    LComision.Caption = ""
End Sub
Private Sub CalculaTotal()
    '----- Calculo Total
    VTotal = Val(Format(Campo(3).Text, "000000000000.00"))
    If VTotal <> 0 Then
       LImporte.Caption = "Importe a Pagar" + Salto + Format(VTotal + VComision, "$###,##0.00")
    Else
       LImporte.Caption = "Importe a Pagar" + Salto + Format(VTotal, "$###,##0.00")
    End If
End Sub
Private Sub ImprimeTicketServicio(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("C A P T U R A    D E", 20)
    Printer.Print " " + AjustaCentro("S E R V I C I O S", 20)
    Printer.Print " ===================="
    Printer.FontSize = 18
    Printer.Print AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " Servicio: "
    Printer.Print " " + Left(Servicio.Text, 30)
    Printer.Print " Referencia: "
    Printer.Print " " + Left(Campo(0).Text, 30)
    If Vacio(Mid(Campo(0).Text, 30, 10)) = "N" Then
       Printer.Print " " + Mid(Campo(0).Text, 30, 10)
    End If
    Printer.Print " Autorización: "
    Printer.Print " " + Left(Campo(2).Text, 30)
    If Vacio(Mid(Campo(2).Text, 30, 10)) = "N" Then
       Printer.Print " " + Mid(Campo(2).Text, 30, 10)
    End If
    Printer.Print " "
    Printer.Print " Importe : " + AjustaDer(Format(VTotal, "$###,##0.00"), 15)
    Printer.Print " Comisión: " + AjustaDer(Format(VComision, "$###,##0.00"), 15)
    Printer.Print " Total   : " + AjustaDer(Format(VTotal + VComision, "$###,##0.00"), 15)
    Printer.Print " "
    Printer.FontSize = 10
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " (" & NumeroCAJA & ")"
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " " + AjustaCentro("¡Que tenga un bonito día!", 30)
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub



