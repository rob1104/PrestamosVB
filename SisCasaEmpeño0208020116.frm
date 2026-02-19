VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosMovimientosExcel 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Movimientos en Excel"
   ClientHeight    =   2220
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9825
   Icon            =   "SisCasaEmpeño0208020116.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   9825
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   9735
      Begin VB.CheckBox GenerarArchivo 
         Caption         =   "Generación de Información en ARCHIVO"
         Height          =   255
         Left            =   5760
         TabIndex        =   9
         Top             =   360
         Width           =   3555
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2520
         Picture         =   "SisCasaEmpeño0208020116.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5220
         Picture         =   "SisCasaEmpeño0208020116.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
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
         Left            =   1260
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
         Left            =   3960
         TabIndex        =   3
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
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   8
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3000
         TabIndex        =   7
         Top             =   360
         Width           =   1155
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
      ScaleWidth      =   9675
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1800
      Width           =   9735
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9825
      _ExtentX        =   17330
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
      Left            =   120
      Top             =   2520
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
            Picture         =   "SisCasaEmpeño0208020116.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020116.frx":36BC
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
Attribute VB_Name = "MBReportesDiariosMovimientosExcel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosMovimientosExcel
'   ARCHIVO     : SisCasaEmpeño0208020116.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: MOVIMIENTOS EN EXCEL
'   FECHA INICIO: 18-JUN-2011
'   FECHA U.MOD.: 06-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim ExcelSheet As Object
Dim ArchivoExcel As String
Dim IDias As Integer
Dim VFecha As String
Dim VFechaProceso As String
Dim RegistrosDias As Integer
Dim VValores(400, 50) As Double
Dim VCapitalRecuperado As Double
Dim VInteresAlmacenaje As Double
Dim VInteresAdministracion As Double
Dim VInteresCustodia As Double
Dim VInteresInteresDividido As Double
Dim VInteresIvaInteres As Double
Dim VAjusteFinal As Double
Dim VAjuste As Double
Dim LBonificacion As String
Dim VBonificacion As Double
Dim PBonificacion As Double
Dim VAdjudicacionPAGADA As Double
Dim VCapital As Double
Dim VInteres As Double
Dim VImporte As Double
Dim VVencidosPF As Long
Dim VUniversoPF As Long
Dim VVencidosTR As Long
Dim VUniversoTR As Long
Dim VFechaVencido01 As String
Dim VFechaVencido15 As String
Dim VFechaVencido25 As String
Dim VFechaInicioMes As String
Dim retVal
Dim VBInteresAlmacenaje As Double
Dim VBInteresAdministracion As Double
Dim VBInteresCustodia As Double
Dim VBInteresInteresDividido As Double
Dim VBInteresIvaInteres As Double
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
    '----- Pongo Default de Fechas
    Fecha(0).Text = "01/01/" + Format(FechaSISTEMA, "yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Valido Generación de Archivo
    If Format(PerfilGLOBAL, ">") = "ADMINISTRADOR" Or UsuarioGLOBAL = "ADMINISTRADOR" Then
       GenerarArchivo.Visible = True
    Else
       GenerarArchivo.Visible = False
       GenerarArchivo.Value = 0
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub GenerarArchivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Calculo Días de Movimientos
    RegistrosDias = CDate(Format(Fecha(1).Text, "dd/mm/yyyy")) - CDate(Format(Fecha(0).Text, "dd/mm/yyyy"))
    If RegistrosDias > 400 Then
       MensajeError "Este Reporte solo Soporta un período de 400 Días Máximo entre la Fecha Inicial y la Fecha Final"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    GenerarArchivo.Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Defino Archivo de EXCEL
    ArchivoExcel = "PE" + Trim(Format(NoSucursalGLOBAL, "##0")) + ".xls"
    '----- Recorro todos los Días
    Screen.MousePointer = 11
    If GenerarArchivo.Value = 1 Then
      '**************************************************************************
      '*                                                                        *
      '*      CALCULO VALORES PARA GENERAR EL EXCEL Y EL ARCHIVO ACUMULADO      *
      '*                                                                        *
      '**************************************************************************
      '----- Valido Inicio de Mes
      If Val(Format(Fecha(0).Text, "dd")) = 1 Then
         VFechaInicioMes = Format("01/" + Format(Fecha(0).Text, "mm") + "/" + Format(Fecha(0).Text, "yyyy"), "yyyymmdd")
      Else
         VFechaInicioMes = Fecha(0).Text
      End If
      '----- Comienza Proceso Generación de Información
      For IDias = 0 To RegistrosDias
           '----- Inicializo Valores del Día
           For I = 1 To 50: VValores(IDias, I) = 0: Next I
           VAdjudicacionPAGADA = 0
           '----- Determino Fecha de Proceso y Vencimiento
           VFechaProceso = Format(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) + IDias, "yyyymmdd")
           VFechaVencido01 = Format(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) + IDias, "yyyymmdd")
           VFechaVencido15 = Format(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) + IDias + 15, "yyyymmdd")
           VFechaVencido25 = Format(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) + IDias + 25, "yyyymmdd")
           VFecha = Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)
           '----- Barra de Avance DIAS
           If RegistrosDias <> 0 Then
              UpdateStatus NARANJA, " DIA " & Format(VFecha, "dd-mmm-yyyy") & "    ", Avance, IDias / RegistrosDias, True
           Else
              UpdateStatus NARANJA, " DIA " & Format(VFecha, "dd-mmm-yyyy") & "    ", Avance, 1, True
           End If
           '*********************************************
           '*      F e c h a   d e   P r o c e s o      *
           '*********************************************
           VValores(IDias, 2) = Format(VFecha, "dd")
           VValores(IDias, 3) = Format(VFecha, "mm")
           VValores(IDias, 4) = Format(VFecha, "yyyy")
           '**********************************************************
           '*      C a r t e r a    F i n a l    d e l    D í a      *
           '**********************************************************
           VValores(IDias, 5) = DameSaldoFinalCapitalCartera(NoSucursalGLOBAL, VFechaProceso, 0)
           '**********************************************************************
           '*      C A R T E R A    D E    S I S T E M A    A N T E R I O R      *
           '**********************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEGastosGenerales " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaGasto <= '" & VFechaProceso & "' AND " & _
                       "NoConcepto = 35 AND " & _
                       "Estatus = 'A' AND " & _
                       "Pagado = 'NO'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 5) = VValores(IDias, 5) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
           End If
           '***********************************************
           '*      P r é s t a m o s   d e l   D í a      *
           '***********************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus <> 'CA' AND " & _
                       "Estatus <> 'CI' AND " & _
                       "Estatus <> 'CN' AND " & _
                       "FechaBoleta = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 6) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 7) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
           End If
           '***************************************************
           '*      P a g o s   d e l   D í a   P A G O S      *
           '***************************************************
           Set D1 = New ADODB.Recordset
           If PlataformaDATOS = "ACCESS" Then
              Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                           "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                           "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                           "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                           "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, SICAEBoletas.TipoPrestamo,  " & _
                           "SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, " & _
                           "SICAEPagosFijos.PIvaInteres " & _
                    "FROM (SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "' AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
           Else
              Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                           "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                           "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                           "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                           "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, SICAEBoletas.TipoPrestamo, " & _
                           "SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, " & _
                           "SICAEPagosFijos.PIvaInteres " & _
                    "FROM SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                    "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                  "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "' AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
           End If
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Recorro todos los registros seleccionados
              While Not D1.EOF
                    '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
                    If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
                    Else
                       '----- Obtengo Capital e Interes Recuparado
                       VCapitalRecuperado = 0: VInteresAlmacenaje = 0: VInteresAdministracion = 0: VInteresCustodia = 0: VInteresInteresDividido = 0: VInteresIvaInteres = 0
                       If D1!EstatusPagoFijo = "PT" Then
                          VCapitalRecuperado = D1!Capital
                          VInteresAlmacenaje = D1!PAlmacenaje
                          VInteresAdministracion = D1!PAdministracion
                          VInteresCustodia = D1!PCustodia
                          VInteresInteresDividido = D1!PInteresDividido
                          VInteresIvaInteres = D1!PIvaInteres
                       Else
                          VCapitalRecuperado = D1!Capital
                          If D1!EstatusBoleta = "FA" And D1!EstatusPagoFijo = "PC" Then
                             VInteresAlmacenaje = D1!PAlmacenaje
                          End If
                       End If
                       '----- Calculo Ajuste Final
                       VAjusteFinal = D1!Importe - (VCapitalRecuperado + (VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres))
                       '----- Ajuste Final
                       VInteresAlmacenaje = VInteresAlmacenaje - VAjusteFinal
                       '----- Cantidad de Pagos
                       VValores(IDias, 8) = VValores(IDias, 8) + 1
                       '----- Monto de Pago Total
                       VValores(IDias, 9) = VValores(IDias, 9) + VCapitalRecuperado + VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
                       '----- Capital Pagado
                       VValores(IDias, 10) = VValores(IDias, 10) + VCapitalRecuperado
                       '----- Almacenaje
                       VValores(IDias, 11) = VValores(IDias, 11) + VInteresAlmacenaje
                       '----- Interes
                       VValores(IDias, 12) = VValores(IDias, 12) + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido
                       '----- IVA Interes
                       VValores(IDias, 13) = VValores(IDias, 13) + VInteresIvaInteres
                    End If
                    '----- Siguiente Registro
                    D1.MoveNext
              Wend
           End If
           '***************************************************************
           '*      P a g o s   d e l   D í a   T R A D I C I O N A L      *
           '***************************************************************
           Set D1 = New ADODB.Recordset
           If PlataformaDATOS = "ACCESS" Then
              Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                           "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                           "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                           "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                           "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, " & _
                           "SICAEBoletas.Custodia, SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, SICAEBoletas.Prestamo " & _
                    "FROM (SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                          "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                          "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6) AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "'"
           Else
              Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                           "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                           "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                           "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                           "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, " & _
                           "SICAEBoletas.Custodia, SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, SICAEBoletas.Prestamo " & _
                    "FROM SICAEMovimientosCaja " & _
                    "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                          "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                          "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6) AND " & _
                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                          "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaProceso & "'    "
           End If
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              '----- Recorro todos los registros seleccionados
              While Not D1.EOF
                    '----- Determino Posible Bonificación
                    LBonificacion = ""
                    If D1!TipoMovimiento = 4 Then
                       LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION"
                    End If
                    If D1!TipoMovimiento = 5 Then
                       LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL"
                    End If
                    If D1!TipoMovimiento = 6 Then
                       LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS"
                    End If
                    '----- Verifico si Hay Bonificación
                    VBonificacion = DameBonificacionesTradicional(NoSucursalGLOBAL, D1!Folio, VFechaProceso, "TR", LBonificacion)
                    '----- Caclulo Total
                    If VBonificacion = 0 Then
                       '----- SIN BONIFICACION
                       VInteresAlmacenaje = D1!Almacenaje
                       VInteresAdministracion = D1!Administracion
                       VInteresCustodia = D1!Custodia
                       VInteresInteresDividido = D1!InteresDividido
                       VInteresIvaInteres = D1!IvaInteres
                    Else
                       '----- CON BONIFICACION
                       PBonificacion = Val(Format((VBonificacion / (D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres)), "000000000000000.00"))
                       VBInteresAdministracion = Val(Format(D1!Administracion * PBonificacion, "000000000000000.00"))
                       VBInteresCustodia = Val(Format(D1!Custodia * PBonificacion, "000000000000000.00"))
                       VBInteresInteresDividido = Val(Format(D1!InteresDividido * PBonificacion, "000000000000000.00"))
                       VBInteresIvaInteres = Val(Format(D1!IvaInteres * PBonificacion, "000000000000000.00"))
                       '----- Ajusto CENTAVOS
                       VAjuste = Val(Format(Val(Format(VBInteresAdministracion + VBInteresCustodia + VBInteresInteresDividido + VBInteresIvaInteres, "000000000000000.00")) - _
                                 Val(Format(VBonificacion, "000000000000000.00")), "000000000000000.00"))
                       VBInteresInteresDividido = VBInteresInteresDividido - VAjuste
                       '----- Resto Bonificación
                       VInteresAlmacenaje = Val(Format(D1!Almacenaje, "000000000000000.00"))
                       VInteresAdministracion = Val(Format(D1!Administracion - VBInteresAdministracion, "000000000000000.00"))
                       VInteresCustodia = Val(Format(D1!Custodia - VBInteresCustodia, "000000000000000.00"))
                       VInteresInteresDividido = Val(Format(D1!InteresDividido - VBInteresInteresDividido, "000000000000000.00"))
                       VInteresIvaInteres = Val(Format(D1!IvaInteres - VBInteresIvaInteres, "000000000000000.00"))
                    End If
                    '----- Cantidad de Pagos
                    VValores(IDias, 8) = VValores(IDias, 8) + 1
                    '----- Monto de Pago Total
                    VValores(IDias, 9) = VValores(IDias, 9) + D1!Prestamo + VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
                    '----- Capital Pagado
                    VValores(IDias, 10) = VValores(IDias, 10) + D1!Prestamo
                    '----- Almacenaje
                    VValores(IDias, 11) = VValores(IDias, 11) + VInteresAlmacenaje
                    '----- Interes
                    VValores(IDias, 12) = VValores(IDias, 12) + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido
                    '----- IVA Interes
                    VValores(IDias, 13) = VValores(IDias, 13) + VInteresIvaInteres
                    '----- Siguiente Registro
                    D1.MoveNext
              Wend
           End If
           '*********************************************
           '*      R e c a r g o s   d e l   D í a      *
           '*********************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(ImportePagado) AS SumaImporte FROM SICAEPagosAcumulados " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'A' AND " & _
                       "TipoPago IN (1,4,6,11,12,13,14) AND " & _
                       "FechaMovimiento = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 14) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
           End If
           '*******************************************************
           '*      E x t e m p o r á n e a s   d e l   D í a      *
           '*******************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios, Sum(LiquidacionCapitalExtemporanea + LiquidacionComisionExtemporanea) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "EstatusExtemporanea = 'LE' AND " & _
                       "FechaExtemporanea = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 16) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 17) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
           End If
           '*******************************************************************************************
           '*      A d j u d i c a c i o n e s   d e l   D í a    T R A D I C I O N A L    O R O      *
           '*******************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'EN' AND " & _
                       "NoCategoria IN (1,2,3,4,6,7) AND " & _
                       "TipoPrestamo = 'TR' AND " & _
                       "FechaEnajenacion = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 16) = VValores(IDias, 16) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 17) = VValores(IDias, 17) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
           End If
           '***********************************************************************************************
           '*      A d j u d i c a c i o n e s   d e l   D í a    P A G O S   T O T A L E S    O R O      *
           '***********************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'EN' AND " & _
                       "NoCategoria IN (1,2,3,4,6,7) AND " & _
                       "TipoPrestamo = 'PF' AND " & _
                       "FechaEnajenacion = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 16) = VValores(IDias, 16) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 17) = VValores(IDias, 17) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
           End If
           '***********************************************************************************************
           '*      A d j u d i c a c i o n e s   d e l   D í a    P A G O S   P A G A D A S    O R O      *
           '***********************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
                 "FROM SICAEBoletas " & _
                 "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                            "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
                 "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEBoletas.NoCategoria IN (1,2,3,4,6,7) AND " & _
                       "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                       "SICAEBoletas.Estatus = 'EN' AND " & _
                       "SICAEBoletas.FechaEnajenacion = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              While Not D1.EOF
                    '----- Obtengo Capital, Interes e Importe del Pago
                    VCapital = IIf(IsNull(D1!Capital), 0, Val(Format(D1!Capital, "000000000000.00")))
                    VInteres = IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
                    VImporte = IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000.00")))
                    '----- Calculo Ajuste
                    If VCapital <> 0 Or VInteres <> 0 Then
                       VAjuste = VImporte - (VCapital + VInteres)
                       VInteres = VInteres + VAjuste
                    End If
                    '----- Acumulo Valores
                    VAdjudicacionPAGADA = VAdjudicacionPAGADA + VCapital + VInteres
                    '----- Siguiente Registro
                    D1.MoveNext
              Wend
           End If
           '----- Resto Adjudicaciones PAGADAS
           VValores(IDias, 17) = VValores(IDias, 17) - VAdjudicacionPAGADA
           '**********************************************************************
           '*      P E R D I D O S   d e l   D í a    T R A D I C I O N A L      *
           '**********************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'EN' AND " & _
                       "NoCategoria IN (5) AND " & _
                       "TipoPrestamo = 'TR' AND " & _
                       "FechaEnajenacion = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 18) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 19) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
           End If
           '**************************************************************************
           '*      P E R D I D O S   d e l   D í a    P A G O S   T O T A L E S      *
           '**************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios, Sum(Prestamo + Interes) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'EN' AND " & _
                       "NoCategoria IN (5) AND " & _
                       "TipoPrestamo = 'PF' AND " & _
                       "FechaEnajenacion = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 18) = VValores(IDias, 18) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 19) = VValores(IDias, 19) + IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
           End If
           '**************************************************************************
           '*      P E R D I D O S   d e l   D í a    P A G O S   P A G A D A S      *
           '**************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
                 "FROM SICAEBoletas " & _
                 "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                            "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
                 "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                       "SICAEBoletas.NoCategoria IN (5) AND " & _
                       "SICAEBoletas.Estatus = 'EN' AND " & _
                       "SICAEBoletas.FechaEnajenacion = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              While Not D1.EOF
                    '----- Obtengo Capital, Interes e Importe del Pago
                    VCapital = IIf(IsNull(D1!Capital), 0, Val(Format(D1!Capital, "000000000000.00")))
                    VInteres = IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
                    VImporte = IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000.00")))
                    '----- Calculo Ajuste
                    If VCapital <> 0 Or VInteres <> 0 Then
                       VAjuste = VImporte - (VCapital + VInteres)
                       VInteres = VInteres + VAjuste
                    End If
                    '----- Acumulo Valores
                    VAdjudicacionPAGADA = VAdjudicacionPAGADA + VCapital + VInteres
                    '----- Siguiente Registro
                    D1.MoveNext
              Wend
           End If
           '----- Resto Adjudicaciones PAGADAS
           VValores(IDias, 19) = VValores(IDias, 19) - VAdjudicacionPAGADA
           '************************************************************
           '*      P r é s t a m o s   d e l   D í a    P A G O S      *
           '************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPrestamo = 'PF' AND " & _
                       "Estatus <> 'CA' AND " & _
                       "Estatus <> 'CI' AND " & _
                       "Estatus <> 'CN' AND " & _
                       "FechaBoleta = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 20) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '************************************************************************
           '*      P r é s t a m o s   d e l   D í a    T R A D I C I O N A L      *
           '************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPrestamo = 'TR' AND " & _
                       "Estatus <> 'CA' AND " & _
                       "Estatus <> 'CI' AND " & _
                       "Estatus <> 'CN' AND " & _
                       "FechaBoleta = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 21) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '*********************************************************************************************************************
           '*      G a s t o s    G e n e r a l e s   P e n d i e n t e s    m e n o s    C A R T E R A    A N T E R I O R      *
           '*********************************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEGastosGenerales " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaGasto <= '" & VFechaProceso & "' AND " & _
                       "NoConcepto <> 35 AND " & _
                       "Estatus = 'A' AND " & _
                       "Pagado = 'NO'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 24) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
           End If
           '*********************************************************************
           '*      S a l d o   d e   C a j a   G e n e r a l   C A J A   1      *
           '*********************************************************************
           VValores(IDias, 25) = DameSaldoCaja(1)
           '**********************************************************************************
           '*      S u m a   d e   A l m a c e n a j e,   I n t e r e s e s   e   I V A      *
           '**********************************************************************************
           VValores(IDias, 27) = VValores(IDias, 11) + VValores(IDias, 12) + VValores(IDias, 13)
           '***************************************************************************************
           '*      P r é s t a m o s   V i g e n t e s   N O   V E N C I D O S     P A G O S      *
           '***************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoPrestamo = 'PF' AND " & _
                       "FechaBoleta <= '" & VFechaProceso & "' AND " & _
                       "Estatus = 'PE'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VUniversoPF = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '----- Obtengo Vencido Total PAGOS
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaVencimiento < '" & VFechaProceso & "' AND " & _
                       "Estatus = 'PE'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VVencidosPF = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '----- Determino Préstamos Vigentes NO Vencidos
           VValores(IDias, 28) = VUniversoPF - VVencidosPF
           '***************************************************************************************************
           '*      P r é s t a m o s   V i g e n t e s   N O   V E N C I D O S     T R A D I C I O N A L      *
           '***************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaBoleta <= '" & VFechaProceso & "' AND " & _
                       "Estatus = 'PE' AND " & _
                       "TipoPrestamo = 'TR'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VUniversoTR = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '----- Vencido Tradicional
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'PE' AND " & _
                       "FechaVencimiento < '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VVencidosTR = VVencidosTR + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '----- Determino Préstamos Vigentes NO Vencidos
           VValores(IDias, 28) = VValores(IDias, 28) + (VUniversoTR - VVencidosTR)
           '*****************************************************************************************************
           '*      P r é s t a m o s    V E N C I D O S     P A G O S    E n t r e   1   y   1 5   D í a s      *
           '*****************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                      "(FechaVencimiento >= '" & VFechaVencido01 & "' AND " & _
                       "FechaVencimiento <= '" & VFechaVencido15 & "') AND " & _
                       "Estatus = 'PE'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 29) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '*****************************************************************************************************************
           '*      P r é s t a m o s    V E N C I D O S     T R A D I C I O N A L    E n t r e   1   y   1 5   D í a s      *
           '*****************************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'PE' AND " & _
                      "(FechaVencimiento >= '" & VFechaVencido01 & "' AND " & _
                       "FechaVencimiento <= '" & VFechaVencido15 & "')"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
               VValores(IDias, 29) = VValores(IDias, 29) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '*******************************************************************************************************
           '*      P r é s t a m o s    V E N C I D O S     P A G O S    E n t r e   1 5   y   2 5   D í a s      *
           '*******************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                      "(FechaVencimiento > '" & VFechaVencido15 & "' AND " & _
                       "FechaVencimiento <= '" & VFechaVencido25 & "') AND " & _
                       "Estatus = 'PE'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 30) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '*******************************************************************************************************************
           '*      P r é s t a m o s    V E N C I D O S     T R A D I C I O N A L    E n t r e   1 5   y   2 5   D í a s      *
           '*******************************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'PE' AND " & _
                      "(FechaVencimiento > '" & VFechaVencido15 & "' AND " & _
                       "FechaVencimiento <= '" & VFechaVencido25 & "')"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
               VValores(IDias, 30) = VValores(IDias, 30) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '*******************************************************************************************************
           '*      P r é s t a m o s    V E N C I D O S     P A G O S    M a y o r e s   d e   2 5   D í a s      *
           '*******************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEPagosFijos " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "FechaVencimiento > '" & VFechaVencido25 & "' AND " & _
                       "Estatus = 'PE'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 31) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '*******************************************************************************************************************
           '*      P r é s t a m o s    V E N C I D O S     T R A D I C I O N A L    M a y o r e s   d e   2 5   D í a s      *
           '*******************************************************************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT DISTINCT Count(Folio) AS Folios FROM SICAEBoletasTradicional " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus = 'PE' AND " & _
                       "FechaVencimiento > '" & VFechaVencido25 & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
               VValores(IDias, 31) = VValores(IDias, 31) + IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
           End If
           '*************************************************
           '*      C a p i t a l   d e   T r a b a j o      *
           '*************************************************
           VValores(IDias, 33) = CapitalTrabajoGLOBAL
           '*********************************************************
           '*      C o m p r a s   d e   O r o   y   P l a t a      *
           '*********************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(Folio) AS Folios, Sum(Total) AS SumaImporte FROM SICAEOroPlataGeneral " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Estatus IN ('V', 'S') AND " & _
                       "FechaMovimiento = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 34) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 35) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
           End If
           '*********************************************************
           '*      V e n t a s   d e   E l e c t r ó n i c o s      *
           '*********************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Count(FolioRemision) AS Folios, Sum(TotalPagar) AS SumaImporte FROM SICAEVentasElectronicosGeneral " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "TipoVenta = 'T' AND " & _
                       "Estatus IN ('A','E') AND " & _
                       "FechaMovimiento = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 36) = IIf(IsNull(D1!Folios), 0, Val(Format(D1!Folios, "00000000000000")))
              VValores(IDias, 37) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000.00")))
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
                       "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              D1.MoveFirst
              While Not D1.EOF
                    '----- Acumulo Importe y Folios
                    VValores(IDias, 36) = VValores(IDias, 36) + 1
                    VValores(IDias, 37) = VValores(IDias, 37) + IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000.00")))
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
                       "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              D1.MoveFirst
              While Not D1.EOF
                    '----- Acumulo Importe
                    VValores(IDias, 36) = VValores(IDias, 36) + 1
                    VValores(IDias, 37) = VValores(IDias, 37) + IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000000.00")))
                    '----- Siguiente Registro
                    D1.MoveNext
              Wend
           End If
           '*****************************
           '*      A b o n i t o s      *
           '*****************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEAbonitos " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Aplicado = 'NO'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 38) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
           End If
           '*********************************************************************
           '*      P r é s t a m o s   d e   C o m p r a s   d e l   D í a      *
           '*********************************************************************
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Periodo = 1 AND " & _
                       "NoCategoria = 1 AND " & _
                       "TipoPrestamo = 'TR' AND " & _
                       "Estatus <> 'CA' AND " & _
                       "Estatus <> 'CI' AND " & _
                       "Estatus <> 'CN' AND " & _
                       "FechaBoleta = '" & VFechaProceso & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 39) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
           End If
           '*************************************************************************
           '*      P r é s t a m o s   d e   C o m p r a s   A C U M U L A D O      *
           '*************************************************************************
           Select Case Weekday(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)))
                  Case Is = 1     '----- DOMINGO
                       VFechaInicioMes = VFechaProceso
                  Case Is = 2     '----- LUNES
                       VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 1, "yyyymmdd")
                  Case Is = 3     '----- MARTES
                       VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 2, "yyyymmdd")
                  Case Is = 4     '----- MIERCOLES
                       VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 3, "yyyymmdd")
                  Case Is = 5     '----- JUEVES
                       VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 4, "yyyymmdd")
                  Case Is = 6     '----- VIERNES
                       VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 5, "yyyymmdd")
                  Case Is = 7     '----- SABADO
                       VFechaInicioMes = Format(CDate(Mid(VFechaProceso, 7, 2) + "/" + Mid(VFechaProceso, 5, 2) + "/" + Mid(VFechaProceso, 1, 4)) - 6, "yyyymmdd")
           End Select
           Set D1 = New ADODB.Recordset
           Sql = "SELECT Sum(Prestamo) AS SumaImporte FROM SICAEBoletas " & _
                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "Periodo = 1 AND " & _
                       "NoCategoria = 1 AND " & _
                       "TipoPrestamo = 'TR' AND " & _
                       "Estatus <> 'CA' AND " & _
                       "Estatus <> 'CI' AND " & _
                       "Estatus <> 'CN' AND " & _
                      "(FechaBoleta >= '" & VFechaInicioMes & "' AND " & _
                       "FechaBoleta <= '" & VFechaProceso & "')"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 40) = IIf(IsNull(D1!SumaImporte), 0, Val(Format(D1!SumaImporte, "000000000000000.00")))
           End If
      Next IDias
    End If
    '----- Abro Archivo de EXCEL
    Set ExcelSheet = CreateObject("Excel.Sheet")
    ExcelSheet.Parent.Windows(1).Visible = True
    '----- Genero Encabezados
    GeneraEncabezados 1
    '----- Inicializo Valores
    Contador = 1
    Avance.Cls
    '----- Genero Archivo de EXCEL
    For IDias = 0 To RegistrosDias
        '----- Determino Fecha de Proceso
        VFecha = Format(CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) + IDias, "dd/mm/yyyy")
        '**************************************************************************
        '*                                                                        *
        '*      OBTENGO VALORES PARA GENERAR EL EXCEL Y EL ARCHIVO ACUMULADO      *
        '*                                                                        *
        '**************************************************************************
        If GenerarArchivo.Value = 0 Then
           '----- Barra de Avance DIAS
           If RegistrosDias <> 0 Then
              UpdateStatus NARANJA, " DIA " & Format(VFecha, "dd-mmm-yyyy") & "    ", Avance, IDias / RegistrosDias, True
           Else
              UpdateStatus NARANJA, " DIA " & Format(VFecha, "dd-mmm-yyyy") & "    ", Avance, 1, True
           End If
           '----- Inicializo Valores del Día
           For I = 1 To 50: VValores(IDias, I) = 0: Next I
           Set D1 = New ADODB.Recordset
           Sql = "SELECT * FROM SICAEMovimientosDiarios WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Fecha = '" & Format(VFecha, "yyyymmdd") & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = False Then
              VValores(IDias, 2) = IIf(IsNull(D1!Valor02), 0, D1!Valor02)
              VValores(IDias, 3) = IIf(IsNull(D1!Valor03), 0, D1!Valor03)
              VValores(IDias, 4) = IIf(IsNull(D1!Valor04), 0, D1!Valor04)
              VValores(IDias, 5) = IIf(IsNull(D1!Valor05), 0, D1!Valor05)
              VValores(IDias, 6) = IIf(IsNull(D1!Valor06), 0, D1!Valor06)
              VValores(IDias, 7) = IIf(IsNull(D1!Valor07), 0, D1!Valor07)
              VValores(IDias, 8) = IIf(IsNull(D1!Valor08), 0, D1!Valor08)
              VValores(IDias, 9) = IIf(IsNull(D1!Valor09), 0, D1!Valor09)
              VValores(IDias, 10) = IIf(IsNull(D1!Valor10), 0, D1!Valor10)
              VValores(IDias, 11) = IIf(IsNull(D1!Valor11), 0, D1!Valor11)
              VValores(IDias, 12) = IIf(IsNull(D1!Valor12), 0, D1!Valor12)
              VValores(IDias, 13) = IIf(IsNull(D1!Valor13), 0, D1!Valor13)
              VValores(IDias, 14) = IIf(IsNull(D1!Valor14), 0, D1!Valor14)
              VValores(IDias, 15) = IIf(IsNull(D1!Valor15), 0, D1!Valor15)
              VValores(IDias, 16) = IIf(IsNull(D1!Valor16), 0, D1!Valor16)
              VValores(IDias, 17) = IIf(IsNull(D1!Valor17), 0, D1!Valor17)
              VValores(IDias, 18) = IIf(IsNull(D1!Valor18), 0, D1!Valor18)
              VValores(IDias, 19) = IIf(IsNull(D1!Valor19), 0, D1!Valor19)
              VValores(IDias, 20) = IIf(IsNull(D1!Valor20), 0, D1!Valor20)
              VValores(IDias, 21) = IIf(IsNull(D1!Valor21), 0, D1!Valor21)
              VValores(IDias, 22) = IIf(IsNull(D1!Valor22), 0, D1!Valor22)
              VValores(IDias, 23) = IIf(IsNull(D1!Valor23), 0, D1!Valor23)
              VValores(IDias, 24) = IIf(IsNull(D1!Valor24), 0, D1!Valor24)
              VValores(IDias, 25) = IIf(IsNull(D1!Valor25), 0, D1!Valor25)
              VValores(IDias, 26) = IIf(IsNull(D1!Valor26), 0, D1!Valor26)
              VValores(IDias, 27) = IIf(IsNull(D1!Valor27), 0, D1!Valor27)
              VValores(IDias, 28) = IIf(IsNull(D1!Valor28), 0, D1!Valor28)
              VValores(IDias, 29) = IIf(IsNull(D1!Valor29), 0, D1!Valor29)
              VValores(IDias, 30) = IIf(IsNull(D1!Valor30), 0, D1!Valor30)
              VValores(IDias, 31) = IIf(IsNull(D1!Valor31), 0, D1!Valor31)
              VValores(IDias, 32) = IIf(IsNull(D1!Valor32), 0, D1!Valor32)
              VValores(IDias, 33) = IIf(IsNull(D1!Valor33), 0, D1!Valor33)
              VValores(IDias, 34) = IIf(IsNull(D1!Valor34), 0, D1!Valor34)
              VValores(IDias, 35) = IIf(IsNull(D1!Valor35), 0, D1!Valor35)
              VValores(IDias, 36) = IIf(IsNull(D1!Valor36), 0, D1!Valor36)
              VValores(IDias, 37) = IIf(IsNull(D1!Valor37), 0, D1!Valor37)
              VValores(IDias, 38) = IIf(IsNull(D1!Valor38), 0, D1!Valor38)
              VValores(IDias, 39) = IIf(IsNull(D1!Valor39), 0, D1!Valor39)
              VValores(IDias, 40) = IIf(IsNull(D1!Valor40), 0, D1!Valor40)
           End If
        Else
           '----- Barra de Avance DIAS
           If RegistrosDias <> 0 Then
              UpdateStatus NARANJA, " GENERANDO ARCHIVO DE EXCEL    ", Avance, IDias / RegistrosDias, True
           Else
              UpdateStatus NARANJA, " GENERANDO ARCHIVO DE EXCEL    ", Avance, 1, True
           End If
        End If
        '----- Inicializo Contador
        Contador = Contador + 1
        '----- Escribo Datos de una Fecha Específica
        FormatoFecha "A" & Contador
        ExcelSheet.Application.Cells(Contador, 1).Value = Format(VFecha, "mm/dd/yyyy")
        ExcelSheet.Application.Cells(Contador, 2).Value = VValores(IDias, 2)
        ExcelSheet.Application.Cells(Contador, 3).Value = VValores(IDias, 3)
        ExcelSheet.Application.Cells(Contador, 4).Value = VValores(IDias, 4)
        ExcelSheet.Application.Cells(Contador, 5).Value = VValores(IDias, 5)
        ExcelSheet.Application.Cells(Contador, 6).Value = VValores(IDias, 6)
        ExcelSheet.Application.Cells(Contador, 7).Value = VValores(IDias, 7)
        ExcelSheet.Application.Cells(Contador, 8).Value = VValores(IDias, 8)
        ExcelSheet.Application.Cells(Contador, 9).Value = VValores(IDias, 9)
        ExcelSheet.Application.Cells(Contador, 10).Value = VValores(IDias, 10)
        ExcelSheet.Application.Cells(Contador, 11).Value = VValores(IDias, 11)
        ExcelSheet.Application.Cells(Contador, 12).Value = VValores(IDias, 12)
        ExcelSheet.Application.Cells(Contador, 13).Value = VValores(IDias, 13)
        ExcelSheet.Application.Cells(Contador, 14).Value = VValores(IDias, 14)
        ExcelSheet.Application.Cells(Contador, 15).Value = ""
        ExcelSheet.Application.Cells(Contador, 16).Value = VValores(IDias, 16)
        ExcelSheet.Application.Cells(Contador, 17).Value = VValores(IDias, 17)
        ExcelSheet.Application.Cells(Contador, 18).Value = VValores(IDias, 18)
        ExcelSheet.Application.Cells(Contador, 19).Value = VValores(IDias, 19)
        ExcelSheet.Application.Cells(Contador, 20).Value = VValores(IDias, 20)
        ExcelSheet.Application.Cells(Contador, 21).Value = VValores(IDias, 21)
        ExcelSheet.Application.Cells(Contador, 22).Value = VValores(IDias, 22)
        ExcelSheet.Application.Cells(Contador, 23).Value = ""
        ExcelSheet.Application.Cells(Contador, 24).Value = VValores(IDias, 24)
        ExcelSheet.Application.Cells(Contador, 25).Value = VValores(IDias, 25)
        ExcelSheet.Application.Cells(Contador, 26).Value = ""
        ExcelSheet.Application.Cells(Contador, 27).Value = VValores(IDias, 27)
        ExcelSheet.Application.Cells(Contador, 28).Value = VValores(IDias, 28)
        ExcelSheet.Application.Cells(Contador, 29).Value = VValores(IDias, 29)
        ExcelSheet.Application.Cells(Contador, 30).Value = VValores(IDias, 30)
        ExcelSheet.Application.Cells(Contador, 31).Value = VValores(IDias, 31)
        ExcelSheet.Application.Cells(Contador, 32).Value = ""
        ExcelSheet.Application.Cells(Contador, 33).Value = VValores(IDias, 33)
        ExcelSheet.Application.Cells(Contador, 34).Value = VValores(IDias, 34)
        ExcelSheet.Application.Cells(Contador, 35).Value = VValores(IDias, 35)
        ExcelSheet.Application.Cells(Contador, 36).Value = VValores(IDias, 36)
        ExcelSheet.Application.Cells(Contador, 37).Value = VValores(IDias, 37)
        ExcelSheet.Application.Cells(Contador, 38).Value = VValores(IDias, 38)
        ExcelSheet.Application.Cells(Contador, 39).Value = VValores(IDias, 39)
        ExcelSheet.Application.Cells(Contador, 40).Value = VValores(IDias, 40)
        '----- Genero Registro
        If GenerarArchivo.Value = 1 Then
           Set D1 = New ADODB.Recordset
           Sql = "SELECT * FROM SICAEMovimientosDiarios WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Fecha = '" & Format(VFecha, "yyyymmdd") & "'"
           D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           If Datavacio(D1, "") = True Then
              '----- Inserto por Primera Vez
              Sql = "INSERT INTO SICAEMovimientosDiarios(NoSucursal, Fecha, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, " & _
                    "Valor21, Valor22, Valor23, Valor24, Valor25, Valor26, Valor27, Valor28, Valor29, Valor30, Valor31, Valor32, Valor33, Valor34, Valor35, Valor36, Valor37, Valor38, Valor39, Valor40) " & _
                    "VALUES(" & NoSucursalGLOBAL & ", '" & Format(VFecha, "yyyymmdd") & "', " & VValores(IDias, 1) & ", " & VValores(IDias, 2) & ", " & VValores(IDias, 3) & ", " & VValores(IDias, 4) & ", " & VValores(IDias, 5) & ", " & VValores(IDias, 6) & ", " & _
                    VValores(IDias, 7) & ", " & VValores(IDias, 8) & ", " & VValores(IDias, 9) & ", " & VValores(IDias, 10) & ", " & VValores(IDias, 11) & ", " & VValores(IDias, 12) & ", " & VValores(IDias, 13) & ", " & VValores(IDias, 14) & ", " & VValores(IDias, 15) & ", " & _
                    VValores(IDias, 16) & ", " & VValores(IDias, 17) & ", " & VValores(IDias, 18) & ", " & VValores(IDias, 19) & ", " & VValores(IDias, 20) & ", " & VValores(IDias, 21) & ", " & VValores(IDias, 22) & ", " & VValores(IDias, 23) & ", " & VValores(IDias, 24) & ", " & _
                    VValores(IDias, 25) & ", " & VValores(IDias, 26) & ", " & VValores(IDias, 27) & ", " & VValores(IDias, 28) & ", " & VValores(IDias, 29) & ", " & VValores(IDias, 30) & ", " & VValores(IDias, 31) & ", " & VValores(IDias, 32) & ", " & VValores(IDias, 33) & ", " & _
                    VValores(IDias, 34) & ", " & VValores(IDias, 35) & ", " & VValores(IDias, 36) & ", " & VValores(IDias, 37) & ", " & VValores(IDias, 38) & ", " & VValores(IDias, 39) & ", " & VValores(IDias, 40) & ")"
              Else
              '----- Se actualiza Registro
              Sql = "UPDATE SICAEMovimientosDiarios SET Valor01 = " & VValores(IDias, 1) & ", Valor02 = " & VValores(IDias, 2) & ", Valor03 = " & VValores(IDias, 3) & ", " & _
                                                       "Valor04 = " & VValores(IDias, 4) & ", Valor05 = " & VValores(IDias, 5) & ", Valor06 = " & VValores(IDias, 6) & ", " & _
                                                       "Valor07 = " & VValores(IDias, 7) & ", Valor08 = " & VValores(IDias, 8) & ", Valor09 = " & VValores(IDias, 9) & ", " & _
                                                       "Valor10 = " & VValores(IDias, 10) & ", Valor11 = " & VValores(IDias, 11) & ", Valor12 = " & VValores(IDias, 12) & ", " & _
                                                       "Valor13 = " & VValores(IDias, 13) & ", Valor14 = " & VValores(IDias, 14) & ", Valor15 = " & VValores(IDias, 15) & ", " & _
                                                       "Valor16 = " & VValores(IDias, 16) & ", Valor17 = " & VValores(IDias, 17) & ", Valor18 = " & VValores(IDias, 18) & ", " & _
                                                       "Valor19 = " & VValores(IDias, 19) & ", Valor20 = " & VValores(IDias, 20) & ", Valor21 = " & VValores(IDias, 21) & ", " & _
                                                       "Valor22 = " & VValores(IDias, 22) & ", Valor23 = " & VValores(IDias, 23) & ", Valor24 = " & VValores(IDias, 24) & ", " & _
                                                       "Valor25 = " & VValores(IDias, 25) & ", Valor26 = " & VValores(IDias, 26) & ", Valor27 = " & VValores(IDias, 27) & ", " & _
                                                       "Valor28 = " & VValores(IDias, 28) & ", Valor29 = " & VValores(IDias, 29) & ", Valor30 = " & VValores(IDias, 30) & ", " & _
                                                       "Valor31 = " & VValores(IDias, 31) & ", Valor32 = " & VValores(IDias, 32) & ", Valor33 = " & VValores(IDias, 33) & ", " & _
                                                       "Valor34 = " & VValores(IDias, 34) & ", Valor35 = " & VValores(IDias, 35) & ", Valor36 = " & VValores(IDias, 36) & ", " & _
                                                       "Valor37 = " & VValores(IDias, 37) & ", Valor38 = " & VValores(IDias, 38) & ", Valor39 = " & VValores(IDias, 39) & ", " & _
                                                       "Valor40 = " & VValores(IDias, 40) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Fecha = '" & Format(VFecha, "yyyymmdd") & "'"
           End If
           SCONEXION.Execute (Sql)
        End If
    Next IDias
    '----- Cambio Nombre de Hoja
    ExcelSheet.Sheets("Hoja1").Select
    ExcelSheet.Sheets("Hoja1").Name = "PE" + Trim(Format(NoSucursalGLOBAL, "##0"))
    '----- Cierro Excel
    ExcelSheet.SaveAs RutaEXPORTADOS + "Prueba.xls"
    ExcelSheet.Application.Quit
    Set ExcelSheet = Nothing
    '----- Renombro Archivo de EXCEL
    FileCopy RutaEXPORTADOS + "Prueba.xls", RutaEXPORTADOS + ArchivoExcel
    Kill RutaEXPORTADOS + "Prueba.xls"
    Screen.MousePointer = 0
    '----- Despliego Archivo de Excel
    If Dir(RutaEXPORTADOS + ArchivoExcel) <> "" Then
       Mensaje "Proceso de Generación de Movimientos en EXCEL terminada Exitosamente"
       retVal = Shell("Explorer " + RutaEXPORTADOS, 1)
    End If
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    GenerarArchivo.Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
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
Private Sub GeneraEncabezados(Linea As Integer)
    '----- Generación de Encabezado
     ExcelSheet.Application.Cells(Linea, 1).Value = "Fecha"
     ExcelSheet.Application.Cells(Linea, 2).Value = "Dia"
     ExcelSheet.Application.Cells(Linea, 3).Value = "Mes"
     ExcelSheet.Application.Cells(Linea, 4).Value = "Año"
     ExcelSheet.Application.Cells(Linea, 5).Value = "Cartera Final"
     ExcelSheet.Application.Cells(Linea, 6).Value = "Cantidad de Préstamos del Día"
     ExcelSheet.Application.Cells(Linea, 7).Value = "Monto de Préstamos del Día"
     ExcelSheet.Application.Cells(Linea, 8).Value = "Cantidad de Pagos de Día"
     ExcelSheet.Application.Cells(Linea, 9).Value = "Monto de Pagos del Día"
     ExcelSheet.Application.Cells(Linea, 10).Value = "Capital Pagado del Día"
     ExcelSheet.Application.Cells(Linea, 11).Value = "Almacenaje del Día"
     ExcelSheet.Application.Cells(Linea, 12).Value = "Intereses del Día"
     ExcelSheet.Application.Cells(Linea, 13).Value = "IVA del Día"
     ExcelSheet.Application.Cells(Linea, 14).Value = "Recargos del Día"
     ExcelSheet.Application.Cells(Linea, 15).Value = "Columna en BLANCO"
     ExcelSheet.Application.Cells(Linea, 16).Value = "Cantidad de Extemporaneos"
     ExcelSheet.Application.Cells(Linea, 17).Value = "Monto de Extemporaneos"
     ExcelSheet.Application.Cells(Linea, 18).Value = "Cantidad de Perdidos"
     ExcelSheet.Application.Cells(Linea, 19).Value = "Monto de Perdidos"
     ExcelSheet.Application.Cells(Linea, 20).Value = "Cantidad de Préstamos en PAGOS del Día"
     ExcelSheet.Application.Cells(Linea, 21).Value = "Cantidad de Préstamos TRADICIONALES del Día"
     ExcelSheet.Application.Cells(Linea, 22).Value = "Columna en CERO"
     ExcelSheet.Application.Cells(Linea, 23).Value = "Columna en BLANCO"
     ExcelSheet.Application.Cells(Linea, 24).Value = "Monto de Gastos Pendientes SIN Cartera ANTERIOR"
     ExcelSheet.Application.Cells(Linea, 25).Value = "Saldo en CAJA"
     ExcelSheet.Application.Cells(Linea, 26).Value = "Columna en BLANCO"
     ExcelSheet.Application.Cells(Linea, 27).Value = "Suma de Almacenaje, Intereses e IVA"
     ExcelSheet.Application.Cells(Linea, 28).Value = "Contratos Vigentes NO Vencidos"
     ExcelSheet.Application.Cells(Linea, 29).Value = "Contratos Vencidos de 1 - 15 Días"
     ExcelSheet.Application.Cells(Linea, 30).Value = "Contratos Vencidos de 16 - 25 Días"
     ExcelSheet.Application.Cells(Linea, 31).Value = "Contratos Vencidos Mayores de 25 Días"
     ExcelSheet.Application.Cells(Linea, 32).Value = "Columna en BLANCO"
     ExcelSheet.Application.Cells(Linea, 33).Value = "Capital de Trabajo"
     ExcelSheet.Application.Cells(Linea, 34).Value = "Cantidad de Compras menores de 100 Pesos"
     ExcelSheet.Application.Cells(Linea, 35).Value = "Monto de Compras menores de 100 Pesos"
     ExcelSheet.Application.Cells(Linea, 36).Value = "Cantidad de Ventas de ELECTRONICOS"
     ExcelSheet.Application.Cells(Linea, 37).Value = "Monto de Ventas de ELECTRONICOS"
     ExcelSheet.Application.Cells(Linea, 38).Value = "Monto Acumulado de ABONITOS no aplicados"
     ExcelSheet.Application.Cells(Linea, 39).Value = "Monto de Compra de ORO Préstamos a 1 Día"
     ExcelSheet.Application.Cells(Linea, 40).Value = "Monto Acumulado de Compras de ORO Préstamos a 1 Día"
End Sub
Private Sub FormatoFecha(Celda As String)
    '----- Formato de Fecha
    ExcelSheet.Application.Range(Celda + ":" + Celda).Select
    With ExcelSheet.Application.Selection
        .NumberFormat = "dd/mm/yyyy"
    End With
End Sub
