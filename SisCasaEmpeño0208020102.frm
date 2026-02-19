VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosFlujoCaja 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Flujo de Caja"
   ClientHeight    =   3225
   ClientLeft      =   2580
   ClientTop       =   1050
   ClientWidth     =   7305
   Icon            =   "SisCasaEmpeño0208020102.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3225
   ScaleWidth      =   7305
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1875
      Left            =   60
      TabIndex        =   9
      Top             =   900
      Width           =   7215
      Begin VB.ComboBox Caja 
         Height          =   315
         Left            =   1320
         TabIndex        =   4
         Top             =   660
         Width           =   5715
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   1
         Left            =   4080
         TabIndex        =   6
         Top             =   1380
         Width           =   1935
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   4080
         TabIndex        =   5
         Top             =   1020
         Width           =   1935
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5340
         Picture         =   "SisCasaEmpeño0208020102.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2580
         Picture         =   "SisCasaEmpeño0208020102.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin MSMask.MaskEdBox Fecha 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   1320
         TabIndex        =   0
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox Fecha 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   315
         Index           =   1
         Left            =   4080
         TabIndex        =   2
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Caption         =   "Fondo Fijo en Caja Dólares:"
         Height          =   195
         Left            =   1320
         TabIndex        =   14
         Top             =   1440
         Width           =   2955
      End
      Begin VB.Label Label3 
         Caption         =   "Fondo Fijo en Caja Moneda Nacional:"
         Height          =   195
         Left            =   1320
         TabIndex        =   13
         Top             =   1080
         Width           =   2835
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3120
         TabIndex        =   12
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label Label6 
         Caption         =   "Caja:"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   720
         Width           =   1935
      End
   End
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
      Left            =   60
      ScaleHeight     =   315
      ScaleWidth      =   7155
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2820
      Width           =   7215
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   7305
      _ExtentX        =   12885
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   3480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020102.frx":36BC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Imprimir 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBReportesDiariosFlujoCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosFlujoCaja
'   ARCHIVO     : SisCasaEmpeño0208020102.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: FLUJO DE CAJA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 27-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFondoFijoCajaMN As Double
Dim VFondoFijoCajaDLLS As Double
Dim VCantidades(80) As Double
Dim VSaldoInicial As Double
Dim VSaldoInicialDLLS As Double
Dim VSaldoInicialMN As Double
Dim VSaldoFinal As Double
Dim VImporteMNPagosEXPRESS As Double
Dim VImporteDLLSPagosEXPRESS As Double
Dim VDolares As Double
Dim VFechaDolares As String
Dim VFechaMonedaNacional As String
Dim VFechaCorte As String
Dim VFechaBuscar As String
Dim IDias As Integer
Dim VFechaSaldoInicial As String
Dim FolioSiguiente As Long
Dim VCaja As String
Dim VTituloAPORTACIONES As String
Dim VTituloRETIROS As String
Dim VTipoCorte As String
Dim VNumeroCaja As Integer
Dim VTipoREPORTE As String
Private Sub Caja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Caja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).Text = Format(Campo(Index).Text, "#######0.00")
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
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    Campo(Index).Text = Format(Campo(Index).Text, "$###,##0.00")
End Sub
Private Sub CatFechas_Click(Index As Integer)
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha(Index).Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha(Index).SetFocus
       Exit Sub
    End If
    Fecha(Index).Text = FechaPASO
    Fecha(Index).SetFocus
    Sendkeys "{Tab}"
End Sub
Private Sub Fecha_GotFocus(Index As Integer)
    Fecha(Index).BackColor = YELLOW
    Fecha(Index).SelStart = 0
    Fecha(Index).SelLength = Len(Fecha(Index).Text)
    ValorFirst = Fecha(Index).Text
End Sub
Private Sub Fecha_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Fecha(Index).Text = ValorFirst
    End If
    If KeyCode = KEY_F4 Then
       KeyCode = 0
       CatFechas_Click Index
    End If
End Sub
Private Sub Fecha_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If ValidaFecha(Fecha(Index).Text) = "N" Then
          MensajeError "Fecha Inválida"
          Fecha(Index).Text = ValorFirst
          Fecha(Index).SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus(Index As Integer)
    Fecha(Index).BackColor = WHITE
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Cargo Cajas
    CargaCajas
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Determino Longitudes de Campos
    Campo(0).MaxLength = 12
    Campo(1).MaxLength = 12
    '----- Obtengo Fondo Fijo de Caja en Moneda Nacional
    VFondoFijoCajaMN = DameFondoFijoCaja("MONEDA NACIONAL")
    '----- Obtengo Fondo Fijo de Caja en Dólares
    VFondoFijoCajaDLLS = DameFondoFijoCaja("DOLARES")
    '----- Defino Campos
    Campo(0).Text = Format(VFondoFijoCajaMN, "$###,##0.00")
    Campo(1).Text = Format(VFondoFijoCajaDLLS, "$###,##0.00")
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Obtengo Caja
    VCaja = Caja.Text
    VNumeroCaja = DameNumeroCaja(Caja.Text)
    '----- Valido Caja
    If VCaja <> "TODAS" And VCaja <> "CAJA 1" Then
       If VNumeroCaja = 0 Then
          MensajeError "Caja NO Existente"
          Caja.SetFocus
          Exit Sub
       End If
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Caja.Enabled = False
    Campo(0).Enabled = False
    Campo(1).Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Campo(0).BackColor = WHITE
    Campo(1).BackColor = WHITE
    Campo(0).Text = Format(Campo(0).Text, "$###,##0.00")
    Campo(1).Text = Format(Campo(1).Text, "$###,##0.00")
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Obtengo Saldos Iniciales
    If VCaja = "CAJA 1" Then
       VSaldoInicialDLLS = DameSaldoInicialDolares()
       VSaldoInicialMN = DameSaldoInicialMonedaNacional()
       VImporteMNPagosEXPRESS = 0
       VImporteDLLSPagosEXPRESS = 0
       VTipoREPORTE = "C"
    Else
       VSaldoInicialDLLS = 0
       VSaldoInicialMN = 0
       VImporteMNPagosEXPRESS = 0
       VImporteDLLSPagosEXPRESS = 0
       VTipoREPORTE = "N"
    End If
    '**************************************************************
    '*                                                            *
    '*     C O R T E    D E    M O N E D A    N A C I O N A L     *
    '*                                                            *
    '**************************************************************
    Registros = 51
    For I = 1 To 80: VCantidades(I) = 0: Next I
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteCorteDiarioBUFFER")
    '*********************
    '*                   *
    '*     P A G O S     *
    '*                   *
    '*********************
    '----- Obtengo Pagos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 1 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEBoletas.Estatus <> 'FC' AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEMovimientosCaja.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(1) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
    End If
    '----- Obtengo Pagos en Combinación con Cambio a Tradicional (Sumada a Pagos)
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 2 / Registros, True
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEBoletas.Estatus = 'FC' AND " & _
                   "SICAEPagosFijos.Estatus = 'PT' " & _
                   IIf(Caja.Text <> "TODAS", " AND SICAEMovimientosCaja.Caja = " & VNumeroCaja, "")
    Else
       Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEBoletas.Estatus = 'FC' AND " & _
                   "SICAEPagosFijos.Estatus = 'PT' " & _
                   IIf(Caja.Text <> "TODAS", " AND SICAEMovimientosCaja.Caja = " & VNumeroCaja, "")
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
    End If
    '----- Obtengo Almacenaje Cobrado en Liquidación TOTAL como PENALIZACION
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 3 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "TipoPago = 25 " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
    End If
    '----- Obtengo Pagos por Liquidación de Adjudicación
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 4 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalLiquidacion) AS SumaCapitalRestante, Sum(ComisionProporcional) AS SumaComisionProporcional, Sum(ComisionRestante) AS SumaComisionRestante " & _
          "FROM SICAEBoletasLiquidacionAdjudicacion " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
               "(FechaLiquidacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaLiquidacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(21) = IIf(IsNull(D1!SumaCapitalRestante), 0, D1!SumaCapitalRestante)
       VCantidades(22) = IIf(IsNull(D1!SumaComisionProporcional), 0, D1!SumaComisionProporcional)
    End If
    '----- Obtengo Recargos de Pagos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 5 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado " & _
          "FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "TipoPago = 1 " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(2) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
    End If
    '----- Obtengo Comisión por ReEstructura Préstamo
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 6 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado " & _
          "FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "Estatus = 'A' AND " & _
                "TipoPago = 2 " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(20) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
    End If
    '----- Obtengo Capital y Comisión por Cambio de Plan de Pago
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 7 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ValorProporcional) AS SValorProporcional, Sum(Prestamo) AS SPrestamo " & _
          "FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(FechaCancelada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "Estatus = 'A' " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(16) = IIf(IsNull(D1!SValorProporcional), 0, D1!SValorProporcional)
       VCantidades(17) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
    End If
    '----- Obtengo Comisión por Cambio a Tradicional
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 8 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ComisionProporcional) AS SComisionProporcional, Sum(CapitalCancelar) AS SCapitalCancelar " & _
          "FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
               "(FechaCambiate >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(18) = IIf(IsNull(D1!SComisionProporcional), 0, D1!SComisionProporcional)
       VCantidades(19) = IIf(IsNull(D1!SCapitalCancelar), 0, D1!SCapitalCancelar)
    End If
    '----- Obtengo Notas de Extravío
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 9 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado " & _
          "FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "TipoPago IN (3, 15) " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(11) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
    End If
    '----- Obtengo Préstamos Nuevos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 10 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SPrestamo " & _
          "FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
               "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(12) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
    End If
    '*********************************
    '*                               *
    '*     T R A D I C I O N A L     *
    '*                               *
    '*********************************
    '----- Obtengo Refrendos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 11 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS STotal " & _
          "FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 3 AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(4) = IIf(IsNull(D1!STotal), 0, D1!STotal)
    End If
    '----- Obtengo Recargos de Refrendos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 12 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SRecargos " & _
          "FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago = 11 AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(5) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
    End If
    '----- Obtengo Liquidaciones NUEVO
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 13 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SPrestamo, Sum(InteresTotal) AS SInteresTotal " & _
          "FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento IN (4,5,6) AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(6) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
       VCantidades(7) = IIf(IsNull(D1!SInteresTotal), 0, D1!SInteresTotal)
    End If
    '----- Obtengo Recargos de Liquidaciones NUEVO
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 14 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SRecargos " & _
          "FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago IN (12,13,14) AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(8) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
    End If
    '----- Obtengo Pagos por Liquidación de Adjudicación
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 15 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalLiquidacion) AS SumaCapitalRestante, Sum(ComisionProporcional) AS SumaComisionProporcional, Sum(ComisionRestante) AS SumaComisionRestante " & _
          "FROM SICAEBoletasLiquidacionAdjudicacion " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
               "(FechaLiquidacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaLiquidacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(43) = IIf(IsNull(D1!SumaCapitalRestante), 0, D1!SumaCapitalRestante)
       VCantidades(44) = IIf(IsNull(D1!SumaComisionProporcional), 0, D1!SumaComisionProporcional)
    End If
    '----- Obtengo Notas de Crédito Tradicional
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 16 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Cantidad) AS SNotas " & _
          "FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPrestamo = 'TR' AND " & _
               "(FechaNota >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaNota <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(23) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
    End If
    '----- Obtengo Notas de Crédito Fijos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 17 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Cantidad) AS SNotas " & _
          "FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPrestamo = 'PF' AND " & _
               "(FechaNota >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaNota <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(32) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
    End If
    '----- Obtengo Préstamos Nuevos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 18 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SPrestamo " & _
          "FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
               "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(13) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
    End If
    '**************************
    '*                        *
    '*     J O Y E R I A      *
    '*                        *
    '**************************
    '----- Obtengo Ventas de Joyería
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 19 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(TotalPagar) AS STotalPagar " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(26) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
    End If
    '----- Obtengo Separado y Pagos de Joyería
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 20 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaPagos.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasJoyeriaPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasJoyeriaPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(27) = VCantidades(27) + IIf(IsNull(D1!Importe), 0, D1!Importe)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Joyería
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 21 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaPagos.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasJoyeriaPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasJoyeriaPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(28) = VCantidades(28) + IIf(IsNull(D1!Importe), 0, D1!Importe)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*************************************************************************
    '*                                                                       *
    '*     D E P O S I T O   D E   V O U C H E R S   D E   J O Y E R I A     *
    '*                                                                       *
    '*************************************************************************
    '----- Obtengo Ventas de Joyería
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 22 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "Modo IN ('V','D','M') AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
    End If
    '----- Obtengo Separado y Pagos de Joyería
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 23 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaPagos.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('S','P') AND " & _
                "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasJoyeriaPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasJoyeriaPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Joyería
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 24 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaPagos.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasJoyeriaPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasJoyeriaPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***********************************
    '*                                 *
    '*     E L E C T R O N I C O S     *
    '*                                 *
    '***********************************
    '----- Obtengo Ventas de Electrónicos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 25 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(TotalPagar) AS STotalPagar " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(71) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
    End If
    '----- Obtengo Separado y Pagos de Electrónicos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 26 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasElectronicosPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasElectronicosPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(72) = VCantidades(72) + IIf(IsNull(D1!Importe), 0, D1!Importe)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Electrónicos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 27 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasElectronicosPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasElectronicosPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(73) = VCantidades(73) + IIf(IsNull(D1!Importe), 0, D1!Importe)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***********************************************************************************
    '*                                                                                 *
    '*     D E P O S I T O   D E   V O U C H E R S   D E   E L E C T R O N I C O S     *
    '*                                                                                 *
    '***********************************************************************************
    '----- Obtengo Ventas de Electrónicos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 28 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "Modo IN ('V','D','M') AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
    End If
    '----- Obtengo Separado y Pagos de Electrónicos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 29 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar , SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta IN ('S','P') AND " & _
                "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasElectronicosPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasElectronicosPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Electrónicos
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 30 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasElectronicosPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasElectronicosPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND SICAEVentasElectronicosPagos.Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*************************
    '*                       *
    '*     D O L A R E S     *
    '*                       *
    '*************************
    '----- Obtengo Venta de Dólares
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 31 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CantidadPesos) AS SVentaDolares " & _
          "FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 2 AND " & _
                "Estatus = 'A' AND " & _
               "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(9) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
    End If
    '----- Obtengo Compra de Dólares
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 32 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CantidadPesos) AS SCompraDolares " & _
          "FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 1 AND " & _
                "Estatus = 'A' AND " & _
               "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(14) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
    End If
    '----- Obtengo Movimientos de Venta de Dólares
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 33 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Count(Folio) AS MovVentaDolares " & _
          "FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 2 AND " & _
                "Estatus = 'A' AND " & _
               "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(46) = IIf(IsNull(D1!MovVentaDolares), 0, D1!MovVentaDolares)
    End If
    '----- Obtengo Movimientos de Compra de Dólares
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 34 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Count(Folio) AS MovCompraDolares " & _
          "FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 1 AND " & _
                "Estatus = 'A' AND " & _
               "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(47) = IIf(IsNull(D1!MovCompraDolares), 0, D1!MovCompraDolares)
    End If
    '*********************************************************************************************
    '*                                                                                           *
    '*     A P O R T A C I O N E S   Y   R E T I R O S   D E   M O N E D A   N A C I O N A L     *
    '*                                                                                           *
    '*********************************************************************************************
    If VCaja = "CAJA 1" Then
       '----- Obtengo Aportaciones Moneda Nacional
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 35 / Registros, True
       VTituloAPORTACIONES = "APORTACIONES DE CAJA CORP:"
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SAportaciones " & _
             "FROM SICAEAportacionesMonedaNacional " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 1 AND " & _
                  "(FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(10) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
       End If
       '----- Obtengo Retiros Moneda Nacional
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 36 / Registros, True
       VTituloRETIROS = "RETIROS DE CAJA CORP:"
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SRetiros " & _
             "FROM SICAERetirosMonedaNacional " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 1 AND " & _
                  "(FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(15) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
       End If
    Else
       '----- Obtengo Aportaciones Moneda Nacional
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 37 / Registros, True
       VTituloAPORTACIONES = "APORTACIONES DE CAJAS:"
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SAportaciones " & _
             "FROM SICAEAportacionesMonedaNacional " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 0 AND " & _
                  "(FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(10) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
       End If
       '----- Obtengo Retiros Moneda Nacional
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 38 / Registros, True
       VTituloRETIROS = "RETIROS DE CAJAS:"
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SRetiros " & _
             "FROM SICAERetirosMonedaNacional " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 0 AND " & _
                  "(FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(15) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
       End If
    End If
    '*******************************************
    '*                                         *
    '*     G A S T O S   G E N E R A L E S     *
    '*                                         *
    '*******************************************
    If VCaja = "CAJA 1" Then
       '----- Gastos Generales
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 39 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SGastosGenerales " & _
             "FROM SICAEGastosGenerales " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "GastoPorComprobar = 0 AND " & _
                  "(FechaGasto >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaGasto <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(29) = IIf(IsNull(D1!SGastosGenerales), 0, D1!SGastosGenerales)
       End If
       '----- Entradas a Caja
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 40 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SEntradas " & _
             "FROM SICAEGastosEntradasCaja " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                  "(FechaEntrada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaEntrada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(30) = IIf(IsNull(D1!SEntradas), 0, D1!SEntradas)
       End If
       '----- Salidas de Caja
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 41 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SSalidas " & _
             "FROM SICAEGastosSalidasCaja " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                  "(FechaSalida >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaSalida <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(33) = IIf(IsNull(D1!SSalidas), 0, D1!SSalidas)
       End If
       '----- Gastos por Comprobar
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 42 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SGastosComprobar " & _
             "FROM SICAEGastosGenerales " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "GastoPorComprobar = 1"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(31) = IIf(IsNull(D1!SGastosComprobar), 0, D1!SGastosComprobar)
       End If
    Else
       '----- Entradas a Caja
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 39 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SEntradas " & _
             "FROM SICAEGastosEntradasCaja " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "NoConcepto IN (19,22,23,24) AND " & _
                  "(FechaEntrada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaEntrada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(30) = IIf(IsNull(D1!SEntradas), 0, D1!SEntradas)
       End If
       '----- Salidas de Caja
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 40 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SSalidas " & _
             "FROM SICAEGastosSalidasCaja " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "NoConcepto IN (31,32,33) AND " & _
                  "(FechaSalida >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaSalida <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(33) = IIf(IsNull(D1!SSalidas), 0, D1!SSalidas)
       End If
    End If
    '***********************************
    '*                                 *
    '*     O R O    Y    P L A T A     *
    '*                                 *
    '***********************************
    '----- Compra de Oro y Plata
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 43 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Total) AS STotal " & _
          "FROM SICAEOroPlataGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus IN ('V', 'S') AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(39) = IIf(IsNull(D1!STotal), 0, D1!STotal)
    End If
    '*********************************************
    '*                                           *
    '*     C O R T E    D E    D O L A R E S     *
    '*                                           *
    '*********************************************
    '----- Obtengo Venta de Dólares
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 44 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CantidadDolares) AS SVentaDolares " & _
          "FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 2 AND " & _
                "Estatus = 'A' AND " & _
               "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(35) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
    End If
    '----- Obtengo Compra de Dólares
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 45 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(CantidadDolares) AS SCompraDolares " & _
          "FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 1 AND " & _
                "Estatus = 'A' AND " & _
               "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(36) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
    End If
    '----- Obtengo Tipo de Cambio Promedio de Venta de Dólares
    If VCantidades(35) <> 0 Then
       VCantidades(48) = Val(Format(VCantidades(9) / VCantidades(35), "00000000000.000000"))
    End If
    '----- Obtengo Tipo de Cambio Promedio de Compra de Dólares
    If VCantidades(36) <> 0 Then
       VCantidades(49) = Val(Format(VCantidades(14) / VCantidades(36), "00000000000.000000"))
    End If
    '----- Valido si el Tipo de Cambio Promedio de Compra de Dólares es CERO
    '----- Se debe de tomar el T.C.P. de Compra de un día anterior hábil
    If VCantidades(49) = 0 Then
       '----- Obtegno TCP Compra Promedio del Primer día hacia atras
       VCantidades(49) = DameTipoCambioPromedioCompraPrimero(Format(Fecha(0).Text, "yyyymmdd"))
    End If
    '----- Aportaciones y Retiros de Dólares para CAJA GENERAL
    If VCaja = "CAJA 1" Then
       '----- Obtengo Aportaciones de Dólares
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 46 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SAportaciones " & _
             "FROM SICAEAportacionesDolares " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 1 AND " & _
                  "(FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(37) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
       End If
       '----- Obtengo Retiro de Dólares
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 47 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SRetiros " & _
             "FROM SICAERetirosDolares " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 1 AND " & _
                  "(FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(38) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
       End If
    Else
       '----- Obtengo Aportaciones de Dólares
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 48 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SAportaciones " & _
             "FROM SICAEAportacionesDolares " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 0 AND " & _
                  "(FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(37) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
       End If
       '----- Obtengo Retiro de Dólares
       UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 49 / Registros, True
       Set D1 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SRetiros " & _
             "FROM SICAERetirosDolares " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Estatus = 'A' AND " & _
                   "CajaCorporativo = 0 AND " & _
                  "(FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                   IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          VCantidades(38) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
       End If
    End If
    '*************************************************
    '*                                               *
    '*     P A G O S    D E    S E R V I C I O S     *
    '*                                               *
    '*************************************************
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 50 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte, Sum(Comision) AS SumaComision " & _
          "FROM SICAEPagosServicios " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "Estatus = 'A' " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(75) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
       VCantidades(76) = IIf(IsNull(D1!SumaComision), 0, D1!SumaComision)
    End If
    '----- Determino Valores de PAGOS SERVICIOS para Reporte
    VCantidades(63) = VCantidades(75)
    VCantidades(64) = VCantidades(76)
    '***************************
    '*                         *
    '*     A B O N I T O S     *
    '*                         *
    '***************************
    UpdateStatus NARANJA, "CORTE DIARIO   ", Avance, 51 / Registros, True
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                "TipoPago IN (20) " & _
                IIf(Caja.Text <> "TODAS", " AND Caja = " & VNumeroCaja, "")
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VCantidades(77) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
    End If
    '----- Inserto Resultados en el Buffer de Impresión
    Sql = "INSERT INTO ReporteCorteDiarioBUFFER(Usuario, PagosFijosPagos, PagosFijosRecargos, PagosFijosRecuperacionEnajenacion, TradicionalRefrendosComision, TradicionalRefrendosRecargo, " & _
          "TradicionalLiquidacionCapital, TradicionalLiquidacionComision, TradicionalLiquidacionRecargo, VentasDolares, VentaOroVenta, VentaOroSeparado, VentaOroLiquidacion, Aportaciones, " & _
          "NotasExtravio, PagosFijosPrestamos, TradicionalPrestamos, CompraDolares, Retiros, FondoFijoCaja, ComisionCambioPlanPago, CancelacionCapitalPlanPago, CancelacionComisionCambiateTradicional, " & _
          "CancelacionCapitalCambiateTradicional, ComisionPrestaPrestaExpress, PagosCapitalLE, PagosComisionLE, Notascredito, TradicionalRecuperacionEnajenacion, TradicionalRecargosRecuperacionEnajenacion, " & _
          "GastosGenerales, EntradasCaja, GastosPorComprobar, NotasCreditoFijos, SalidasCaja, AbonoCapitalTradicional, CorteDolaresVentas, CorteDolaresCompras, CorteDolaresAportaciones, CorteDolaresRetiros, " & _
          "CorteDolaresFondoFijo, CorteDolaresSaldoInicial, SaldoInicialMN, FechaSaldoInicialMN, CompraMonedas, DepositosVoucher, GastosCambiate, TipoReporte, PagosCapitalTradicionalLE, PagosComisionTradicionalLE, " & _
          "MovimientosVentaDolares, MovimientosCompraDolares, TCPVentaDolares, TCPCompraDolares, PagosExpressImporteMN, PagosExpressComisionMN, PagosExpressDLLS, ImportePagosExpressMN, ImportePagosExpressDLLS, VentaElectronicosVenta, VentaElectronicosSeparado, VentaElectronicosLiquidacion, Abonitos) " & _
          "VALUES('" & Caja.Text & "', " & VCantidades(1) & ", " & VCantidades(2) & ", " & VCantidades(3) & ", " & VCantidades(4) & ", " & VCantidades(5) & ", " & VCantidades(6) & ", " & _
          VCantidades(7) & ", " & VCantidades(8) & ", " & VCantidades(9) & ", " & VCantidades(26) & ", " & VCantidades(27) & ", " & VCantidades(28) & ", " & VCantidades(10) & ", " & VCantidades(11) & ", " & _
          VCantidades(12) & ", " & VCantidades(13) & ", " & VCantidades(14) & ", " & VCantidades(15) & ", " & Val(StripString(Campo(0).Text)) & ", " & VCantidades(16) & ", " & VCantidades(17) & ", " & _
          VCantidades(18) & ", " & VCantidades(19) & ", " & VCantidades(20) & ", " & VCantidades(21) & ", " & VCantidades(22) & ", " & VCantidades(23) & ", " & VCantidades(24) & ", " & VCantidades(25) & ", " & _
          VCantidades(29) & ", " & VCantidades(30) & ", " & VCantidades(31) & ", " & VCantidades(32) & ", " & VCantidades(33) & ", " & VCantidades(34) & ", " & VCantidades(35) & ", " & VCantidades(36) & ", " & _
          VCantidades(37) & ", " & VCantidades(38) & ", " & Val(StripString(Campo(1).Text)) & ", " & VSaldoInicialDLLS & ", " & VSaldoInicialMN & ", '" & IIf(VFechaSaldoInicial = "N", " ", VFechaSaldoInicial) & "', " & _
          VCantidades(39) & ", " & VCantidades(41) & ", " & VCantidades(45) & ", '" & VTipoREPORTE & "', " & VCantidades(43) & ", " & VCantidades(44) & ", " & VCantidades(46) & ", " & VCantidades(47) & ", " & _
          VCantidades(48) & ", " & VCantidades(49) & ", " & VCantidades(63) & ", " & VCantidades(64) & ", " & VCantidades(65) & ", " & VImporteMNPagosEXPRESS & ", " & VImporteDLLSPagosEXPRESS & ", " & VCantidades(71) & ", " & VCantidades(72) & ", " & VCantidades(73) & ", " & VCantidades(77) & ")"
    SBUFFER.Execute (Sql)
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteCorteDiarioBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       SwSALIR = 0
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       Caja.Enabled = True
       Campo(0).Enabled = True
       Campo(1).Enabled = True
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    '----- Flujo de Caja
    SCRParametro = "": SCROrden = 0
    VCRParametros = 12
    VCRReporte = "Sicae0208020102.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "FLUJO DE CAJA"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "Caja": CRParametros(9) = VCaja
    TCRParametros(10) = "VTituloAportaciones": CRParametros(10) = VTituloAPORTACIONES
    TCRParametros(11) = "VTituloRetiros": CRParametros(11) = VTituloRETIROS
    Select Case Caja.Text
           Case Is = "TODAS"
                TCRParametros(12) = "TituloCorte": CRParametros(12) = "FLUJO DE CAJA TODAS LAS CAJAS"
           Case Is = "CAJA 1"
                TCRParametros(12) = "TituloCorte": CRParametros(12) = "FLUJO DE CAJA GENERAL CORPORATIVO"
           Case Else
                TCRParametros(12) = "TituloCorte": CRParametros(12) = "FULJO DE CAJA POR CAJA"
    End Select
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: FLUJO DE CAJA"
    '----- Ejecuto Reporte
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Caja.Enabled = True
    Campo(0).Enabled = True
    Campo(1).Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
    Exit Sub
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Function DameSaldoInicialDolares() As Double
    '----- Inicializo Valores
    DameSaldoInicialDolares = 0: VSaldoInicial = 0: VSaldoFinal = 0
    '----- Determino Fecha Inicial de Dólares
    VFechaDolares = DameFechaInicialSucursalDolares(NoSucursalGLOBAL)
    '----- Obtengo Fecha de Corte Actual
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VFechaCorte = IIf(IsNull(D1!FechaCorteDolares), "", Mid(D1!FechaCorteDolares, 7, 2) + "/" + Mid(D1!FechaCorteDolares, 5, 2) + "/" + Mid(D1!FechaCorteDolares, 1, 4))
    Else
       VFechaCorte = Format(VFechaDolares, "dd/mm/yyyy")
    End If
    '----- Obtengo Saldo Inicial según Registro
    VSaldoInicial = DameSaldoInicialDolaresARCHIVO(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"))
    '----- Calculo Días de Funcionamiento de la Sucursal
    If VFechaCorte = "N" Then
       Registros = 0
       DameSaldoInicialDolares = 0
       Exit Function
    Else
       Registros = CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) - CDate(VFechaCorte) - 1
    End If
    VFechaSaldoInicial = "N"
    '----- Valido si la Fechas
    If CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) <= CDate(VFechaCorte) Then
       '----- Determino Fecha de Saldo Inicial
       VFechaSaldoInicial = Format(CDate(Fecha(0).Text) - 1, "dd/mm/yyyy")
       '----- Obtengo Saldo Inicial de Dólares según Registro
       VSaldoFinal = DameSaldoFinalDolares(NoSucursalGLOBAL, Format(VFechaSaldoInicial, "yyyymmdd"))
    Else
       '----- Calculo Saldo Inicial de Dólares
       If VFechaDolares <> "N" Then
          '----- Calculo Días de Funcionamiento de la Sucursal
          Registros = CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) - CDate(VFechaCorte) - 1
          VSaldoFinal = 0
          Avance.Cls
          '----- Recorro todos los Días necesarios
          For IDias = 0 To Registros
              '----- Barra de Avance
              If Registros <> 0 Then
                 UpdateStatus NARANJA, "CALCULANDO SALDO DOLARES  ", Avance, IDias / Registros, True
              End If
              '----- Inicializo Cantidades
              For I = 1 To 10: VCantidades(I) = 0: Next I
              '----- Determio Fecha
              If IDias = 0 Then
                 VFechaBuscar = Format(VFechaCorte, "yyyymmdd")
                 VCantidades(1) = VSaldoInicial
              Else
                 VFechaBuscar = Format(CDate(VFechaCorte) + IDias, "yyyymmdd")
                 VCantidades(1) = VSaldoFinal
              End If
              '----- Obtengo Venta de Dólares
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(CantidadDolares) AS SVentaDolares FROM SICAEDolares " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoMovimiento = 2 AND " & _
                          "Estatus = 'A' AND " & _
                          "Fecha = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(2) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
              End If
              '----- Obtengo Aportaciones de Dólares
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesDolares " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "CajaCorporativo = 1 AND " & _
                          "FechaAportacion = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(3) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
              End If
              '----- Obtengo Compra de Dólares
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(CantidadDolares) AS SCompraDolares FROM SICAEDolares " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoMovimiento = 1 AND " & _
                          "Estatus = 'A' AND " & _
                          "Fecha = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(4) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
              End If
              '----- Obtengo Retiro de Dólares
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosDolares " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "CajaCorporativo = 1 AND " & _
                          "FechaRetiro = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(5) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
              End If
              '----- Calculo Saldo Final
              VSaldoFinal = VCantidades(1) + VCantidades(3) - VCantidades(5) + VCantidades(4) - VCantidades(2) + VCantidades(8)
              '----- Determino Fecha del Saldo Inicial
              VFechaSaldoInicial = Mid(VFechaBuscar, 7, 2) + "/" + Mid(VFechaBuscar, 5, 2) + "/" + Mid(VFechaBuscar, 1, 4)
          Next IDias
       Else
          VSaldoFinal = VSaldoInicial
       End If
    End If
    '----- Traspaso Saldo Final al Saldo Inicial
    DameSaldoInicialDolares = VSaldoFinal
End Function
Function DameSaldoInicialMonedaNacional() As Double
    '----- Inicializo Valores
    DameSaldoInicialMonedaNacional = 0
    VSaldoFinal = 0
    '----- Determino Fecha Inicial de Moneda Nacional
    VFechaMonedaNacional = DameFechaInicialSucursalMonedaNacional(NoSucursalGLOBAL)
    '----- Obtengo Fecha de Corte Actual
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VFechaCorte = IIf(IsNull(D1!FechaCorteMonedaNacional), "", Mid(D1!FechaCorteMonedaNacional, 7, 2) + "/" + Mid(D1!FechaCorteMonedaNacional, 5, 2) + "/" + Mid(D1!FechaCorteMonedaNacional, 1, 4))
    Else
       VFechaCorte = Format(VFechaMonedaNacional, "dd/mm/yyyy")
    End If
    '----- Calculo Días de Funcionamiento de la Sucursal
    If VFechaCorte = "N" Then
       Registros = 0
       DameSaldoInicialMonedaNacional = 0
       Exit Function
    End If
    '----- Obtengo Saldo Inicial según Registro
    VSaldoInicial = DameSaldoInicialMonedaNacionalARCHIVO(NoSucursalGLOBAL, Format(VFechaCorte, "yyyymmdd"))
    '----- Calculo Días de Funcionamiento de la Sucursal
    Registros = CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) - CDate(VFechaCorte) - 1
    VFechaSaldoInicial = "N"
    '----- Valido si la Fechas
    If CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) <= CDate(VFechaCorte) Then
       '----- Determino Fecha de Saldo Inicial
       VFechaSaldoInicial = Format(CDate(Fecha(0).Text) - 1, "dd/mm/yyyy")
       '----- Obtengo Saldo Inicial de Dólares según Registro
       VSaldoFinal = DameSaldoFinalMonedaNacional(NoSucursalGLOBAL, Format(VFechaSaldoInicial, "yyyymmdd"))
    Else
       '----- Calculo Saldo Inicial de Moneda Nacional
       If VFechaMonedaNacional <> "N" Then
          '----- Calculo Días de Funcionamiento de la Sucursal
          Registros = CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) - CDate(VFechaCorte) - 1
          VSaldoFinal = 0
          Avance.Cls
          '----- Recorro todos los Días necesarios
          For IDias = 0 To Registros
              '----- Barra de Avance
              If Registros <> 0 Then
                 UpdateStatus NARANJA, "CALCULANDO SALDO MONEDA NACIONAL  ", Avance, IDias / Registros, True
              End If
              '----- Inicializo Cantidades
              For I = 1 To 80: VCantidades(I) = 0: Next I
              '----- Determio Fecha
              If IDias = 0 Then
                 VFechaBuscar = Format(VFechaCorte, "yyyymmdd")
                 VCantidades(40) = VSaldoInicial
              Else
                 VFechaBuscar = Format(CDate(VFechaCorte) + IDias, "yyyymmdd")
                 VCantidades(40) = VSaldoFinal
              End If
              '********************
              '*                  *
              '*     P A G O S    *
              '*                  *
              '********************
              '----- Obtengo Pagos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                    "FROM SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEBoletas.Estatus <> 'FC' AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento = 2"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(1) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
              End If
              '----- Obtengo Pagos en Combinación con Cambiate a Tradicional (Sumada a Pagos)
              Set D1 = New ADODB.Recordset
              If PlataformaDATOS = "ACCESS" Then
                 Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                       "FROM (SICAEMovimientosCaja " & _
                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                     "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                             "SICAEBoletas.Estatus = 'FC' AND " & _
                             "SICAEPagosFijos.Estatus = 'PT'"
              Else
                 Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                       "FROM SICAEMovimientosCaja " & _
                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                     "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                             "SICAEBoletas.Estatus = 'FC' AND " & _
                             "SICAEPagosFijos.Estatus = 'PT'"
              End If
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
              End If
              '----- Obtengo Almacenaje cobrado por Liquidación TOTAL de PAGOS como PENALIZACION
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "TipoPago = 25"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
              End If
              '----- Obtengo Pagos por Liquidación de Adjudicación
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(CapitalLiquidacion) AS SumaCapitalRestante, Sum(ComisionProporcional) AS SumaComisionProporcional, Sum(ComisionRestante) AS SumaComisionRestante FROM SICAEBoletasLiquidacionAdjudicacion " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoPrestamo = 'PF' AND " & _
                          "FechaLiquidacion = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(21) = IIf(IsNull(D1!SumaCapitalRestante), 0, D1!SumaCapitalRestante)
                 VCantidades(22) = IIf(IsNull(D1!SumaComisionProporcional), 0, D1!SumaComisionProporcional)
              End If
              '----- Obtengo Recargos de Pagos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "TipoPago = 1"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(2) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
              End If
              '----- Obtengo Comisión por ReEstructura Préstamo
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "Estatus = 'A' AND " & _
                          "TipoPago = 2"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(20) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
              End If
              '----- Obtengo Capital y Comisión por Cambio de Plan de Pago
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ValorProporcional) AS SValorProporcional, Sum(Prestamo) AS SPrestamo FROM SICAEBoletasCanceladasVirtual " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "FechaCancelada = '" & VFechaBuscar & "' AND " & _
                          "Estatus = 'A'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(16) = IIf(IsNull(D1!SValorProporcional), 0, D1!SValorProporcional)
                 VCantidades(17) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
              End If
              '----- Obtengo Comisión por Cambiate a Plan Tradicional
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ComisionProporcional) AS SComisionProporcional, Sum(CapitalCancelar) AS SCapitalCancelar FROM SICAEBoletasCambiateTradicional " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaCambiate = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(18) = IIf(IsNull(D1!SComisionProporcional), 0, D1!SComisionProporcional)
                 VCantidades(19) = IIf(IsNull(D1!SCapitalCancelar), 0, D1!SCapitalCancelar)
              End If
              '----- Obtengo Notas de Extravío
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "TipoPago IN (3,15)"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(11) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
              End If
              '----- Obtengo Préstamos Nuevos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoPrestamo = 'PF' AND " & _
                          "Estatus <> 'CA' AND " & _
                          "Estatus <> 'CI' AND " & _
                          "Estatus <> 'CN' AND " & _
                          "FechaBoleta = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(12) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
              End If
              '*********************************
              '*                               *
              '*     T R A D I C I O N A L     *
              '*                               *
              '*********************************
              '----- Obtengo Refrendos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS STotal FROM SICAEMovimientosCaja " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoMovimiento = 3 AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(4) = IIf(IsNull(D1!STotal), 0, D1!STotal)
              End If
              '----- Obtengo Recargos de Refrendos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoPago = 11 AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(5) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
              End If
              '----- Obtengo Liquidaciones
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Prestamo) AS SPrestamo, Sum(InteresTotal) AS SInteresTotal FROM SICAEMovimientosCaja " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoMovimiento IN (4,5,6) AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(6) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                 VCantidades(7) = IIf(IsNull(D1!SInteresTotal), 0, D1!SInteresTotal)
              End If
              '----- Obtengo Recargos de Liquidaciones
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoPago IN (12,13,14) AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(8) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
              End If
              '----- Obtengo Pagos por Liquidación de Adjudicación
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(CapitalLiquidacion) AS SumaCapitalRestante, Sum(ComisionProporcional) AS SumaComisionProporcional, Sum(ComisionRestante) AS SumaComisionRestante FROM SICAEBoletasLiquidacionAdjudicacion " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoPrestamo = 'TR' AND " & _
                          "FechaLiquidacion = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(43) = IIf(IsNull(D1!SumaCapitalRestante), 0, D1!SumaCapitalRestante)
                 VCantidades(44) = IIf(IsNull(D1!SumaComisionProporcional), 0, D1!SumaComisionProporcional)
              End If
              '----- Obtengo Notas de Crédito Tradicional
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "TipoPrestamo = 'TR' AND " & _
                          "FechaNota = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(23) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
              End If
              '----- Obtengo Notas de Crédito Fijos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "TipoPrestamo = 'PF' AND " & _
                          "FechaNota = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(32) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
              End If
              '----- Obtengo Préstamos Nuevos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoPrestamo = 'TR' AND " & _
                          "Estatus <> 'CA' AND " & _
                          "Estatus <> 'CI' AND " & _
                          "Estatus <> 'CN' AND " & _
                          "FechaBoleta = '" & VFechaBuscar & "' "
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(13) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
              End If
              '*************************
              '*                       *
              '*     J O Y E R I A     *
              '*                       *
              '*************************
              '----- Obtengo Ventas de Joyería
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasJoyeriaGeneral " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoVenta = 'T' AND " & _
                          "Estatus IN ('A','E') AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(26) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
              End If
              '----- Obtengo Separado y Pagos de Joyería
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
                    "FROM SICAEVentasJoyeriaGeneral " & _
                    "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                          "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                    "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                          "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(27) = VCantidades(27) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '----- Obtengo Liquidaciones de Separado de Joyería
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
                    "FROM SICAEVentasJoyeriaGeneral " & _
                    "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                          "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                    "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                          "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(28) = VCantidades(28) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '*******************************************
              '*                                         *
              '*     DEPOSITO DE VOUCHERS DE JOYERIA     *
              '*                                         *
              '*******************************************
              '----- Obtengo Ventas de Joyería
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasJoyeriaGeneral " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoVenta = 'T' AND " & _
                          "Estatus IN ('A','E') AND " & _
                          "Modo IN ('V','D','M') AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
              End If
              '----- Obtengo Separado y Pagos de Joyería
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
                    "FROM SICAEVentasJoyeriaGeneral " & _
                    "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                          "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                    "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasJoyeriaPagos.TipoVenta IN ('S','P') AND " & _
                          "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                          "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '----- Obtengo Liquidaciones de Separado de Joyería
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
                    "FROM SICAEVentasJoyeriaGeneral " & _
                    "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                          "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                    "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                          "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                          "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '***********************************
              '*                                 *
              '*     E L E C T R O N I C O S     *
              '*                                 *
              '***********************************
              '----- Obtengo Ventas de Electrónicos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasElectronicosGeneral " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoVenta = 'T' AND " & _
                          "Estatus IN ('A','E') AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(71) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
              End If
              '----- Obtengo Separado y Pagos de Electrónicos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar , SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
                    "FROM SICAEVentasElectronicosGeneral " & _
                    "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                               "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                    "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                          "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(72) = VCantidades(72) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '----- Obtengo Liquidaciones de Separado de Electrónicos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
                    "FROM SICAEVentasElectronicosGeneral " & _
                    "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                               "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                    "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                          "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(73) = VCantidades(73) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '************************************************
              '*                                              *
              '*     DEPOSITO DE VOUCHERS DE ELECTRONICOS     *
              '*                                              *
              '************************************************
              '----- Obtengo Ventas de Electrónicos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasElectronicosGeneral " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoVenta = 'T' AND " & _
                          "Estatus IN ('A','E') AND " & _
                          "Modo IN ('V','D','M') AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
              End If
              '----- Obtengo Separado y Pagos de Electrónicos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
                    "FROM SICAEVentasElectronicosGeneral " & _
                    "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                               "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                    "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasElectronicosPagos.TipoVenta IN ('S','P') AND " & _
                          "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                          "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '----- Obtengo Liquidaciones de Separado de Electrónicos
              Set D1 = New ADODB.Recordset
              Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
                    "FROM SICAEVentasElectronicosGeneral " & _
                    "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                               "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                    "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                          "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                          "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                          "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 D1.MoveFirst
                 While Not D1.EOF
                       '----- Acumulo Importe
                       VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                       '----- Siguiente Registro
                       D1.MoveNext
                 Wend
              End If
              '*************************************
              '*                                   *
              '*     COMPRA - VENTA DE DOLARES     *
              '*                                   *
              '*************************************
              '----- Obtengo Venta de Dólares
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(CantidadPesos) AS SVentaDolares FROM SICAEDolares " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoMovimiento = 2 AND " & _
                          "Estatus = 'A' AND " & _
                          "Fecha = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(9) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
              End If
              '----- Obtengo Compra de Dólares
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(CantidadPesos) AS SCompraDolares FROM SICAEDolares " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "TipoMovimiento = 1 AND " & _
                          "Estatus = 'A' AND " & _
                          "Fecha = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(14) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
              End If
              '*****************************************************
              '*                                                   *
              '*     APORTACIONES Y RETIROS DE MONEDA NACIONAL     *
              '*                                                   *
              '*****************************************************
              '----- Obtengo Aportaciones Moneda Nacional
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesMonedaNacional " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "CajaCorporativo = 1 AND " & _
                          "FechaAportacion = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(10) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
              End If
              '----- Obtengo Retiros Moneda Nacional
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosMonedaNacional " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "CajaCorporativo = 1 AND " & _
                          "FechaRetiro = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(15) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
              End If
              '****************************
              '*                          *
              '*     GASTOS GENERALES     *
              '*                          *
              '****************************
              '----- Gastos Generales
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SGastosGenerales FROM SICAEGastosGenerales " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "GastoPorComprobar = 0 AND " & _
                          "FechaGasto = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(29) = IIf(IsNull(D1!SGastosGenerales), 0, D1!SGastosGenerales)
              End If
              '----- Entradas a Caja
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SEntradas FROM SICAEGastosEntradasCaja " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaEntrada = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(30) = IIf(IsNull(D1!SEntradas), 0, D1!SEntradas)
              End If
              '----- Salidas de Caja
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SSalidas FROM SICAEGastosSalidasCaja " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaSalida = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(33) = IIf(IsNull(D1!SSalidas), 0, D1!SSalidas)
              End If
              '***********************************
              '*                                 *
              '*     O R O    Y    P L A T A     *
              '*                                 *
              '***********************************
              '----- Compra de Oro y Plata
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Total) AS STotal FROM SICAEOroPlataGeneral " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus IN ('V', 'S') AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(39) = IIf(IsNull(D1!STotal), 0, D1!STotal)
              End If
              '*************************************************
              '*                                               *
              '*     P A G O S    D E    S E R V I C I O S     *
              '*                                               *
              '*************************************************
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(Importe) AS SumaImporte, Sum(Comision) AS SumaComision FROM SICAEPagosServicios " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "FechaPago = '" & VFechaBuscar & "' AND " & _
                          "Estatus = 'A'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(75) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
                 VCantidades(76) = IIf(IsNull(D1!SumaComision), 0, D1!SumaComision)
              End If
              '----- Determino Valores de PAGOS DE SERVICIOS para Reporte
              VCantidades(63) = VCantidades(75)
              VCantidades(64) = VCantidades(76)
              '***************************
              '*                         *
              '*     A B O N I T O S     *
              '*                         *
              '***************************
              Set D1 = New ADODB.Recordset
              Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                          "TipoPago IN (20)"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(77) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
              End If
              '----- Calculo Saldo Final
              VSaldoFinal = VCantidades(40) + VCantidades(1) + VCantidades(2) + VCantidades(3) + VCantidades(9) + VCantidades(26) + VCantidades(27) + VCantidades(28) + VCantidades(71) + VCantidades(72) + VCantidades(73) + _
                            VCantidades(10) + VCantidades(11) + VCantidades(34) + VCantidades(20) + VCantidades(16) + VCantidades(18) + VCantidades(4) + VCantidades(5) + _
                            VCantidades(6) + VCantidades(8) + VCantidades(24) + VCantidades(25) + VCantidades(30) + VCantidades(21) + VCantidades(22) + VCantidades(7) + VCantidades(43) + VCantidades(44) + VCantidades(63) + VCantidades(64) + VCantidades(77) - _
                            VCantidades(23) - VCantidades(32) - (VCantidades(12) - VCantidades(17) - VCantidades(19)) - VCantidades(13) - VCantidades(14) - VCantidades(15) - _
                            VCantidades(29) - VCantidades(33) - VCantidades(39) - VCantidades(41) - VCantidades(21) - VCantidades(22) - VCantidades(43) - VCantidades(44)
              '----- Determino Fecha del Saldo Inicial
              VFechaSaldoInicial = Mid(VFechaBuscar, 7, 2) + "/" + Mid(VFechaBuscar, 5, 2) + "/" + Mid(VFechaBuscar, 1, 4)
          Next IDias
       End If
    End If
    '----- Traspaso Saldo Final al Saldo Final
    DameSaldoInicialMonedaNacional = VSaldoFinal
End Function
Function DameTipoCambioPromedioCompraPrimero(F As String)
    '----- Obtengo Tipo de Cambio Promedio en caso de que el primer dia no haya Compra
    Dim VMaximo As Integer, Vintento As Integer, VFechaIntento As Date
    Dim VDolares As Double
    '----- Inicializo Valores
    VMaximo = 15
    Vintento = 1
    VFechaIntento = CDate(Mid(F, 7, 2) + "/" + Mid(F, 5, 2) + "/" + Mid(F, 1, 4)) - 1
    DameTipoCambioPromedioCompraPrimero = 0
    '----- Repito Proceso
RepitoProceso:
    '----- Valido los Intentos
    If Vintento > VMaximo Then
       DameTipoCambioPromedioCompraPrimero = DameCotizacionDolarCompraVenta(NoSucursalGLOBAL, "COMPRA")
       Exit Function
    End If
    '----- Busco Datos
    Set D2 = New ADODB.Recordset
    Sql = "SELECT NoSucursal, Fecha, TipoMovimiento, SUM(CantidadDolares) AS SumaDolares, SUM(CantidadPesos) AS SumaPesos " & _
          "FROM SICAEDolares " & _
          "WHERE Estatus = 'A' " & _
          "GROUP BY NoSucursal, Fecha, TipoMovimiento " & _
          "HAVING Fecha >= '" & Format(VFechaIntento, "yyyymmdd") & "' AND " & _
                  "NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "TipoMovimiento = 1 " & _
          "ORDER BY Fecha, TipoMovimiento"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- No hubo Compra el Primer Día
       VFechaIntento = VFechaIntento - 1
       Vintento = Vintento + 1
       GoTo RepitoProceso
    Else
       '----- Si hubo Compra el Primer Día
       VDolares = IIf(IsNull(D2!SumaDolares), 0, D2!SumaDolares)
       If VDolares = 0 Then
          VFechaIntento = VFechaIntento - 1
          Vintento = Vintento + 1
          GoTo RepitoProceso
       Else
          DameTipoCambioPromedioCompraPrimero = Val(Format(D2!SumaPesos / D2!SumaDolares, "00000000000000.000000"))
          Exit Function
       End If
    End If
End Function
Private Sub CargaCajas()
    '----- Cargo Cajas
    If Format(PerfilGLOBAL, ">") = "CAJA" Then
       Caja.Clear
       Caja.AddItem DameNombreCaja(NumeroCAJA)
       Caja.ListIndex = 0
       Exit Sub
    End If
    If Format(PerfilGLOBAL, ">") = "CAJA GENERAL" Then
       Caja.Clear
       Caja.AddItem DameNombreCaja(NumeroCAJA)
       Caja.ListIndex = 0
       Exit Sub
    End If
    If Format(PerfilGLOBAL, ">") = "GERENTE" Or Format(PerfilGLOBAL, ">") = "ADMINISTRADOR" Or UsuarioGLOBAL = "ADMINISTRADOR" Then
       Sql = "SELECT * FROM SICAECatalogoCajas ORDER BY NombreCaja"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          Caja.Clear
          Caja.AddItem "TODAS"
          While Not D1.EOF
                '----- Agrego caja
                Caja.AddItem Trim(D1!NombreCaja)
                '----- Siguiente Registro
                D1.MoveNext
          Wend
          Caja.ListIndex = 0
       End If
    End If
End Sub





