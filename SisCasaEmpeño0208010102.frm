VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasFoliosIncrementar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Folios: Incrementar Nuevo Folio"
   ClientHeight    =   1815
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7290
   Icon            =   "SisCasaEmpeño0208010102.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1815
   ScaleWidth      =   7290
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolios 
      Height          =   1635
      Left            =   60
      TabIndex        =   4
      Top             =   1740
      Width           =   7155
      Begin VB.PictureBox Avance 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         ScaleHeight     =   315
         ScaleWidth      =   6855
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1080
         Width           =   6915
      End
      Begin VB.TextBox FolioFinal 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4020
         TabIndex        =   8
         Top             =   660
         Width           =   1635
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Incremento de Consecutivo de Folio MASIVO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   6855
      End
      Begin VB.Label FolioActual 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1200
         TabIndex        =   7
         Top             =   660
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "Folio Final:"
         Height          =   195
         Left            =   3060
         TabIndex        =   6
         Top             =   720
         Width           =   1035
      End
      Begin VB.Label Label1 
         Caption         =   "Folio Actual:"
         Height          =   195
         Left            =   180
         TabIndex        =   5
         Top             =   720
         Width           =   1035
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   0
      Top             =   900
      Width           =   7155
      Begin VB.Label LFechaPago 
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
         Left            =   1620
         TabIndex        =   3
         Top             =   300
         Width           =   5355
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Proceso:"
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   360
         Width           =   2055
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7290
      _ExtentX        =   12859
      _ExtentY        =   1588
      ButtonWidth     =   3493
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Incrementa Folios de Boletas"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "  F7 Incremento Rango  "
            Object.ToolTipText     =   "Incrementa Folio por Rango de Folios"
            ImageIndex      =   15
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
      Left            =   120
      Top             =   3660
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":3FB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":42D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":45EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":4A3C
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010102.frx":5316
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
         Caption         =   "Incrementa Folio por Rangos"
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
Attribute VB_Name = "MBUtileriasFoliosIncrementar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasFoliosIncrementar
'   ARCHIVO     : SisCasaEmpeño0208010102.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: FOLIOS: INCREMENTAR NUEVO FOLIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 23-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim FolioSiguiente As Long
Dim VFolioActual As Long
Dim VFolioConsecutivo As Long
Dim SwDOIT As Boolean
Private Sub FolioFinal_GotFocus()
    FolioFinal.BackColor = YELLOW
    FolioFinal.SelStart = 0
    FolioFinal.SelLength = Len(FolioFinal.Text)
    ValorFirst = FolioFinal.Text
End Sub
Private Sub FolioFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       FolioFinal.Text = ValorFirst
    End If
End Sub
Private Sub FolioFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub FolioFinal_LostFocus()
    FolioFinal.BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Inicializo Valores
    SwDOIT = False
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                If SwDOIT = False Then
                   '****************************************************************
                   '*                                                              *
                   '*     A s i g n a r    N u e v o    F o l i o    UNO X UNO     *
                   '*                                                              *
                   '****************************************************************
                   If Siono("Desea Incrementar el Folio de la Boleta ?") = True Then
                      Screen.MousePointer = 11
                      '----- Despliego Mensaje
                      Mensaje "Para ejecutar este Proceso es muy IMPORTANTE que no se mande ningún Nuevo Préstamo"
                      '----- Obtengo Nuevo Folio PAGOS
                      FolioSiguiente = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
                      '----- Genero Boleta en CERO
                      Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                            "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 'CI', " & NoUsuarioGLOBAL & ", 0, '*', ' ', " & NoUsuarioGLOBAL & ", 'CANCELACION DE BOLETA POR INCREMENTO DE FOLIO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, ' ', 0, 0, '*', ' ', ' ', ' ', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ' ', ' ', ' ', ' ', ' ', ' ', ' ', ' ', 0, 'NO', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', 0, 'NO', 0, 0, '*', ' ', 0, 0, 0, '" & DeterminaHoraServidor() & "', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ' ', ' ', ' ', 0, 0, 0, 0, 0, 'NO')"
                      SCONEXION.Execute (Sql)
                      '----- Genero Movimiento de Caja en CEROS
                      Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, TipoPrestamo, NoPago, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', 0, '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, " & NoUsuarioGLOBAL & ", " & NoUsuarioGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'CANCELACION DE BOLETA POR INCREMENTO DE FOLIO', 'C', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                      '----- GENERO un solo Pago en CEROS
                      Sql = "INSERT INTO SICAEPagosFijos(NoSucursal, Folio, NoPago, FechaVencimiento, SaldoInicial, Interes, InteresSinIVA, IVAInteres, Capital, SaldoFinal, PagoFijo, Estatus, FechaAlta, PAlmacenaje, PAdministracion, PCustodia, PInteresDividido, PIvaInteres) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 0, '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, 0, 0, 0, 0, 0, 'CI', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, 0, 0, 0)"
                      SCONEXION.Execute (Sql)
                      '----- Despliego el Número de Folio Asignado
                      Screen.MousePointer = 0
                      MBMuestraBoleta.LTitulo.Caption = "El Número de Folio de Boleta siguiente es"
                      MBMuestraBoleta.LBoleta.Caption = FolioSiguiente + 1
                      MBMuestraBoleta.Show 1
                   End If
                Else
                   '********************************************************************************************
                   '*                                                                                          *
                   '*     P r o c e s o    d e    I n c r e m e n t o    M A S I V O    d e    F o l i o s     *
                   '*                                                                                          *
                   '********************************************************************************************
                   '----- Proceso de Incremento MASIVO de Folios
                   If Siono("Desea Realizar el Incremento MASIVO de Folios de Boletas ?") = True Then
                      '----- Establezco Controles
                      FolioActual.Enabled = False
                      FolioFinal.Enabled = False
                      '----- Despliego Mensaje
                      Mensaje "Para ejecutar este Proceso es muy IMPORTANTE que no se mande ningún Nuevo Préstamo"
                      Screen.MousePointer = 11
                      Avance.Cls
                      Contador = 0
                      Registros = Val(FolioFinal.Text) - VFolioActual
                      '----- Proceso de Incremento
                      For VFolioConsecutivo = VFolioActual To Val(FolioFinal.Text)
                          '----- Barra de Avance
                          Contador = Contador + 1
                          UpdateStatus NARANJA, "FOLIOS BOLETAS  ", Avance, Contador / Registros, True
                          '----- Genero Boleta en CERO
                          Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", " & VFolioConsecutivo & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 'CI', " & NoUsuarioGLOBAL & ", 0, '*', ' ', " & NoUsuarioGLOBAL & ", 'CANCELACION DE BOLETA POR INCREMENTO DE FOLIO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, ' ', 0, 0, '*', ' ', ' ', ' ', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ' ', ' ', ' ', ' ', ' ', ' ', ' ', ' ', 0, 'NO', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', 0, 'NO', 0, 0, '*', ' ', 0, 0, 0, '" & DeterminaHoraServidor() & "', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ' ', ' ', ' ', 0, 0, 0, 0, 0, 'NO')"
                          SCONEXION.Execute (Sql)
                          '----- Genero Movimiento de Caja en CEROS
                          Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, TipoPrestamo, NoPago, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", " & VFolioConsecutivo & ", 'TR', 0, '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, " & NoUsuarioGLOBAL & ", " & NoUsuarioGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'CANCELACION DE BOLETA POR INCREMENTO DE FOLIO', 'C', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                          SCONEXION.Execute (Sql)
                          '----- GENERO un solo Pago en CEROS
                          Sql = "INSERT INTO SICAEPagosFijos(NoSucursal, Folio, NoPago, FechaVencimiento, SaldoInicial, Interes, InteresSinIVA, IVAInteres, Capital, SaldoFinal, PagoFijo, Estatus, FechaAlta, PAlmacenaje, PAdministracion, PCustodia, PInteresDividido, PIvaInteres) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", " & VFolioConsecutivo & ", 0, '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, 0, 0, 0, 0, 0, 'CI', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, 0, 0, 0)"
                          SCONEXION.Execute (Sql)
                      Next VFolioConsecutivo
                      '----- Despliego el Número de Folio Asignado
                      Screen.MousePointer = 0
                      MBMuestraBoleta.LTitulo.Caption = "El Número de Folio de Boleta siguiente es"
                      MBMuestraBoleta.LBoleta.Caption = VFolioConsecutivo
                      MBMuestraBoleta.Show 1
                      Unload Me
                      Exit Sub
                   End If
                End If
                
           Case Is = 2
                '----- Obtengo Nuevo Folio PAGOS
                VFolioActual = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
                '----- Despliego Folio Siguiente
                FolioActual.Caption = VFolioActual
                '----- Capturo Folio Final
                FolioFinal.Text = VFolioActual + 1
                FolioFinal.SetFocus
                '----- Modifico Forma
                Me.height = 4110
                DoEvents
                FolioFinal.SelStart = 0
                FolioFinal.SelLength = Len(FolioFinal.Text)
                SwDOIT = True
    
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Incrementar Consecutivo de Folio
                Opciones_Click 1
           Case Is = 2  '----- Incrementar Folio por Rango
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
