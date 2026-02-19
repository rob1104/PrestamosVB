VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEReportesVentasDetalle 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes de Ventas: Detalle de Ventas"
   ClientHeight    =   2250
   ClientLeft      =   2580
   ClientTop       =   1050
   ClientWidth     =   9180
   Icon            =   "SisCasaEmpeño0210060301.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   9180
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   9075
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5280
         Picture         =   "SisCasaEmpeño0210060301.frx":030A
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
         Picture         =   "SisCasaEmpeño0210060301.frx":0614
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
         Left            =   4020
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
         Left            =   3000
         TabIndex        =   8
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   7
         Top             =   360
         Width           =   1515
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
      ScaleWidth      =   8955
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1800
      Width           =   9015
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   9180
      _ExtentX        =   16193
      _ExtentY        =   1588
      ButtonWidth     =   3757
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "           F6 Confirmar           "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   10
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
      Left            =   180
      Top             =   3660
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060301.frx":34DA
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
Attribute VB_Name = "MEReportesVentasDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEReportesVentasDetalle
'   ARCHIVO     : SisCasaEmpeño0210060301.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES DE VENTAS: DETALLE DE VENTAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 21-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Dim VFechaOrden As String
Dim VTotal As Double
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
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM VentasClasificacionSubClasificacionBUFFER")
    '************************************
    '*                                  *
    '*      V E N T A    T O T A L      *
    '*                                  *
    '************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Estatus IN ('A','E') AND " & _
                                                             "TipoVenta = 'T' AND " & _
                                                            "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                             "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                                                             "ORDER BY FolioRemision"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "VENTAS TOTALES  ", Avance, Contador / Registros, True
             '----- Formateo Fecha de Movimiento
             VFecha = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             VFechaOrden = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
             '----- Inserto Buffer de Impresión
             Sql = "INSERT INTO VentasClasificacionSubClasificacionBUFFER(NoTipoVenta, TipoVenta, Folio, Cliente, Fecha, FechaOrden, Precio, Pagado, Importe, Cantidad) " & _
                   "VALUES(1, 'VENTA TOTAL', " & D1!FolioRemision & ", '" & D1!Cliente & "', '" & VFecha & "', '" & VFechaOrden & "', " & D1!TotalPagar & ", " & D1!TotalPagar & ", " & D1!TotalPagar - D1!TotalPagar & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '*******************************
    '*                             *
    '*      S E P A R A D O S      *
    '*                             *
    '*******************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosPagos.NoSucursal, SICAEVentasElectronicosPagos.FolioRemision, SICAEVentasElectronicosPagos.FechaPago, " & _
                 "Sum(SICAEVentasElectronicosPagos.Importe) AS SumaImporte, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosPagos.Estatus " & _
                 "FROM SICAEVentasElectronicosPagos " & _
                 "GROUP BY SICAEVentasElectronicosPagos.NoSucursal, SICAEVentasElectronicosPagos.FolioRemision, SICAEVentasElectronicosPagos.FechaPago, " & _
                          "SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosPagos.Estatus " & _
                 "HAVING SICAEVentasElectronicosPagos.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "(SICAEVentasElectronicosPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                        "SICAEVentasElectronicosPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                        "SICAEVentasElectronicosPagos.TipoVenta = 'S' AND " & _
                        "SICAEVentasElectronicosPagos.Estatus IN ('A','E')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "SEPARADOS  ", Avance, Contador / Registros, True
             '----- Formateo Fecha de Movimiento
             VFecha = IIf(IsNull(D1!FechaPago), "", Format(Mid(D1!FechaPago, 7, 2) + "/" + Mid(D1!FechaPago, 5, 2) + "/" + Mid(D1!FechaPago, 1, 4), "dd-mmm-yyyy"))
             VFechaOrden = IIf(IsNull(D1!FechaPago), "", D1!FechaPago)
             '----- Obtengo Valor Total de la Remisión
             VTotal = DameTotalRemision(D1!FolioRemision)
             '----- Inserto Buffer de Impresión
             Sql = "INSERT INTO VentasClasificacionSubClasificacionBUFFER(NoTipoVenta, TipoVenta, Folio, Cliente, Fecha, FechaOrden, Precio, Pagado, Importe, Cantidad) " & _
                   "VALUES(2, 'SEPARADOS', " & D1!FolioRemision & ", '" & DameClienteRemision(D1!FolioRemision) & "', '" & VFecha & "', '" & VFechaOrden & "', 0, " & _
                   D1!SumaImporte & ", " & VTotal - D1!SumaImporte & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***********************
    '*                     *
    '*      P A G O S      *
    '*                     *
    '***********************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosPagos.NoSucursal, SICAEVentasElectronicosPagos.FolioRemision, SICAEVentasElectronicosPagos.FechaPago, " & _
                 "Sum(SICAEVentasElectronicosPagos.Importe) AS SumaImporte, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosPagos.Estatus " & _
                 "FROM SICAEVentasElectronicosPagos " & _
                 "GROUP BY SICAEVentasElectronicosPagos.NoSucursal, SICAEVentasElectronicosPagos.FolioRemision, SICAEVentasElectronicosPagos.FechaPago, " & _
                          "SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosPagos.Estatus " & _
                 "HAVING SICAEVentasElectronicosPagos.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "(SICAEVentasElectronicosPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                        "SICAEVentasElectronicosPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                        "SICAEVentasElectronicosPagos.TipoVenta = 'P' AND " & _
                        "SICAEVentasElectronicosPagos.Estatus IN ('A','E')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS  ", Avance, Contador / Registros, True
             '----- Formateo Fecha de Movimiento
             VFecha = IIf(IsNull(D1!FechaPago), "", Format(Mid(D1!FechaPago, 7, 2) + "/" + Mid(D1!FechaPago, 5, 2) + "/" + Mid(D1!FechaPago, 1, 4), "dd-mmm-yyyy"))
             VFechaOrden = IIf(IsNull(D1!FechaPago), "", D1!FechaPago)
             '----- Obtengo Valor Total de la Remisión
             VTotal = DameTotalRemision(D1!FolioRemision)
             '----- Inserto Buffer de Impresión
             Sql = "INSERT INTO VentasClasificacionSubClasificacionBUFFER(NoTipoVenta, TipoVenta, Folio, Cliente, Fecha, FechaOrden, Precio, Pagado, Importe, Cantidad) " & _
                   "VALUES(3, 'PAGOS', " & D1!FolioRemision & ", '" & DameClienteRemision(D1!FolioRemision) & "', '" & VFecha & "', '" & VFechaOrden & "', 0, " & _
                   D1!SumaImporte & ", " & VTotal - D1!SumaImporte & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***************************************************************
    '*                                                             *
    '*      L I Q U I D A C I O N    D E    S E P A R A D O S      *
    '*                                                             *
    '***************************************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosPagos.NoSucursal, SICAEVentasElectronicosPagos.FolioRemision, SICAEVentasElectronicosPagos.FechaPago, " & _
                 "Sum(SICAEVentasElectronicosPagos.Importe) AS SumaImporte, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosPagos.Estatus " & _
                 "FROM SICAEVentasElectronicosPagos " & _
                 "GROUP BY SICAEVentasElectronicosPagos.NoSucursal, SICAEVentasElectronicosPagos.FolioRemision, SICAEVentasElectronicosPagos.FechaPago, " & _
                          "SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosPagos.Estatus " & _
                 "HAVING SICAEVentasElectronicosPagos.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                       "(SICAEVentasElectronicosPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                        "SICAEVentasElectronicosPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                        "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                        "SICAEVentasElectronicosPagos.Estatus IN ('A','E')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "LIQUIDACION DE SEPARADOS  ", Avance, Contador / Registros, True
             '----- Formateo Fecha de Movimiento
             VFecha = IIf(IsNull(D1!FechaPago), "", Format(Mid(D1!FechaPago, 7, 2) + "/" + Mid(D1!FechaPago, 5, 2) + "/" + Mid(D1!FechaPago, 1, 4), "dd-mmm-yyyy"))
             VFechaOrden = IIf(IsNull(D1!FechaPago), "", D1!FechaPago)
             '----- Obtengo Valor Total de la Remisión
             VTotal = DameTotalRemision(D1!FolioRemision)
             '----- Inserto Buffer de Impresión
             Sql = "INSERT INTO VentasClasificacionSubClasificacionBUFFER(NoTipoVenta, TipoVenta, Folio, Cliente, Fecha, FechaOrden, Precio, Pagado, Importe, Cantidad) " & _
                   "VALUES(4, 'LIQUIDACION DE SEPARADOS', " & D1!FolioRemision & ", '" & DameClienteRemision(D1!FolioRemision) & "', '" & VFecha & "', '" & VFechaOrden & "', " & _
                   VTotal & ", " & D1!SumaImporte & ", " & VTotal - D1!SumaImporte & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Avance.Cls
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM VentasClasificacionSubClasificacionBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       SwSALIR = 0
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    '----- Reporte de Detalle de Ventas de Electrónicos
    SCRParametro = "": SCROrden = 0
    VCRParametros = 8
    VCRReporte = "Sicae0210060301.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "DETALLE DE VENTAS"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONCIOS - REPORTE: DETALLE DE VENTAS"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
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
