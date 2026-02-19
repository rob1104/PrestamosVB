VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosBoletasDiariasDeposito 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Relación de Boletas Diarias"
   ClientHeight    =   2220
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9510
   Icon            =   "SisCasaEmpeño0208020112.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   9510
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   9435
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5280
         Picture         =   "SisCasaEmpeño0208020112.frx":030A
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
         Left            =   2520
         Picture         =   "SisCasaEmpeño0208020112.frx":0614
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
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3060
         TabIndex        =   8
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   7
         Top             =   360
         Width           =   1695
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
      ScaleWidth      =   9375
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1800
      Width           =   9435
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   9510
      _ExtentX        =   16775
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
            Picture         =   "SisCasaEmpeño0208020112.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020112.frx":36BC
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
Attribute VB_Name = "MBReportesDiariosBoletasDiariasDeposito"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosBoletasDiariasDeposito
'   ARCHIVO     : SisCasaEmpeño0208020112.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: RELACION DE BOLETAS DIARIAS
'   FECHA INICIO: 04-MAY-2011
'   FECHA U.MOD.: 11-FEB-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VAjusteFinal As Double
Dim VInteres As Double
Dim VCompra As String
Dim VTotal As Double
Dim VFecha As String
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
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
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
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    DoEvents
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteDepositosBUFFER")
    '*******************************************
    '*                                         *
    '*     B O L E T A S    D I A R I A S      *
    '*                                         *
    '*******************************************
    CapitalGLOBAL = 0: AlmacenajeGLOBAL = 0: AdministracionGLOBAL = 0: CustodiaGLOBAL = 0: InteresDivididoGLOBAL = 0: IvaInteresGLOBAL = 0
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, " & _
                 "SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.Caja, " & _
                 "SICAEMovimientosCaja.HoraMovimiento, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, SICAEBoletas.Custodia, " & _
                 "SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, SICAEBoletas.Prestamo, SICAEMovimientosCaja.NoPago,SICAEBoletas.Estatus, " & _
                 "SICAEBoletas.Periodo, SICAEBoletas.NoCliente " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEMovimientosCaja.TipoMovimiento = 1 AND " & _
                "SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "BOLETAS DIARIAS  ", Avance, Contador / Registros, True
             '----- Caclulo Interes + IVA
             VInteres = D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres
             '----- Caclulo Total
             VTotal = D1!Prestamo + D1!Almacenaje + D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres
             '----- Defino si es Compra
             If D1!Periodo = 1 Then VCompra = "C" Else VCompra = " "
             '----- Convierto Fecha
             VFecha = Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy")
             '----- Inserto Pagos
             If D1!Estatus = "CA" Or D1!Estatus = "CN" Or D1!Estatus = "CI" Then
                '----- Boletas Canceladas
                Sql = "INSERT INTO ReporteDepositosBUFFER(Folio, NoPago, Capital, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, Interes, Total, Compra, DFecha, Fecha, NoCliente) " & _
                      "VALUES(" & D1!Folio & ", " & D1!NoPago & ", 0, 0, 0, 0, 0, 0, 0, 0, '" & VCompra & "', '" & VFecha & "', '" & D1!FechaMovimiento & "', " & D1!NoCliente & ")"
                SBUFFER.Execute (Sql)
             Else
                '----- Boletas Normales
                Sql = "INSERT INTO ReporteDepositosBUFFER(Folio, NoPago, Capital, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, Interes, Total, Compra, DFecha, Fecha, NoCliente) " & _
                      "VALUES(" & D1!Folio & ", " & D1!NoPago & ", " & D1!Prestamo & ", " & D1!Almacenaje & ", " & D1!Administracion & ", " & D1!Custodia & ", " & D1!InteresDividido & ", " & D1!IvaInteres & ", " & _
                      VInteres & ", " & VTotal & ", '" & VCompra & "', '" & VFecha & "', '" & D1!FechaMovimiento & "', " & D1!NoCliente & ")"
                SBUFFER.Execute (Sql)
                '----- Acumulo Valores Factura siempre y cuando NO esté CANCELADA
                CapitalGLOBAL = CapitalGLOBAL + D1!Prestamo
                AlmacenajeGLOBAL = AlmacenajeGLOBAL + D1!Almacenaje
                AdministracionGLOBAL = AdministracionGLOBAL + D1!Administracion
                CustodiaGLOBAL = CustodiaGLOBAL + D1!Custodia
                InteresDivididoGLOBAL = InteresDivididoGLOBAL + D1!InteresDividido
                IvaInteresGLOBAL = IvaInteresGLOBAL + D1!IvaInteres
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteDepositosBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Relación de Boletas Diarias para Depósito
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 8
       VCRReporte = "Sicae0208020112.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "RELACION DE BOLETAS DIARIAS PARA DEPOSITO"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: RELACION DE BOLETAS DIARIAS PARA DEPOSITO"
       MBReporteGeneral.Show 1
       '----- Muestro Captura de Factura siempre y cuando las fechas sean iguales
       TipoFactura = "BOLETAS"
       FechaPASO = Format(Fecha(1).Text, "dd/mm/yyyy")
       If Val(Format(Fecha(0).Text, "yyyymmdd")) = Val(Format(Fecha(1).Text, "yyyymmdd")) Then
          VFechaCONTRATO = "CONTRATOS DEL DIA: " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
       Else
          VFechaCONTRATO = "CONTRATOS DEL DIA: " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL DIA: " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       End If
       MBCapturaFactura.Show 1
       DoEvents
    Else
       MensajeError "No hay Datos para Imprimir"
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
