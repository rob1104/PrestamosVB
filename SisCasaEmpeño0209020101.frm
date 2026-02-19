VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MJReportesVentasCategoriaClasificacion 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Reportes: Ventas: Ventas por Categoría y Clasificación"
   ClientHeight    =   2925
   ClientLeft      =   2580
   ClientTop       =   1050
   ClientWidth     =   8865
   Icon            =   "SisCasaEmpeño0209020101.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2925
   ScaleWidth      =   8865
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   60
      TabIndex        =   10
      Top             =   900
      Width           =   8775
      Begin SicaeMATAMOROS.AutoCompleteCombo Categoria 
         Height          =   315
         Left            =   1320
         TabIndex        =   7
         Top             =   1020
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo Vendedor 
         Height          =   315
         Left            =   1320
         TabIndex        =   6
         Top             =   660
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.CheckBox Inventario 
         Caption         =   "Afecta Inventario"
         Height          =   195
         Left            =   7140
         TabIndex        =   5
         Top             =   360
         Width           =   1575
      End
      Begin VB.CheckBox Acumulado 
         Caption         =   "Acumulado"
         Height          =   195
         Left            =   5880
         TabIndex        =   4
         Top             =   360
         Width           =   1155
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5340
         Picture         =   "SisCasaEmpeño0209020101.frx":030A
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
         Picture         =   "SisCasaEmpeño0209020101.frx":0614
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
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Label Label6 
         Caption         =   "Vendedor:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   720
         Width           =   1935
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
      ScaleWidth      =   8715
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   2460
      Width           =   8775
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   8865
      _ExtentX        =   15637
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
      Left            =   120
      Top             =   3120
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
            Picture         =   "SisCasaEmpeño0209020101.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0209020101.frx":34DA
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
Attribute VB_Name = "MJReportesVentasCategoriaClasificacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************************************
'
'   FORMA       : MJReportesVentasCategoriaClasificacion
'   ARCHIVO     : SisCasaEmpeño0209020101.frm
'   FUNCION     : OPCIONES: JOYERIA: REPORTES: VENTAS: VENTAS POR CATEGORIA Y CLASIFICACION
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*************************************************************************************************
Option Explicit
Dim VFecha As String
Dim VFechaOrden As String
Dim VTipoVenta As String
Dim VModo As String
Dim VAfecta As String
Dim SWContinua As Boolean
Dim Primero As Integer
Dim VTotalPagar As Double
Dim VImporte As Double
Private Sub Acumulado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Categoria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Categoria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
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
    '----- Cargo Vendedores
    CargaVendedores
    '----- Cargo Categorías de Joyería
    CargaCategoriasJoyeria
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Inventario.Value = 1
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Inventario_Click()
    CargaCategoriasJoyeria
End Sub
Private Sub Inventario_KeyPress(KeyAscii As Integer)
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
    '----- Valido Acumulado
    If Acumulado.Value = 1 And Inventario.Value = 0 Then
       MensajeError "El Reporte Acumualdo solo Aplica a Categorías que afecten Inventario"
       Inventario.SetFocus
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
    Vendedor.Enabled = False
    Categoria.Enabled = False
    Acumulado.Enabled = False
    Inventario.Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM VentasCategoriaClasificacionBUFFER")
    '----- Selecciono Datos de Venta General
    Set D1 = New ADODB.Recordset
    If Vendedor.Text = "TODOS" Then
       Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
             "Estatus IN ('A','E') AND TipoVenta = 'T' AND " & _
             "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
             "ORDER BY FolioRemision"
    Else
       Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
             "Estatus IN ('A','E') AND TipoVenta = 'T' AND " & _
             "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
             "NoVendedor = " & DameNumeroVendedor(Vendedor.Text) & " " & _
             "ORDER BY FolioRemision"
    End If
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
             UpdateStatus NARANJA, "VENTAS DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Formateo Fecha de Movimiento
             VFecha = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             VFechaOrden = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
             '----- Determino Tipo de Venta
             VTipoVenta = "VENTA TOTAL"
             '----- Determino el Modo de Pago
             VModo = DameModoPago(D1!Modo)
             '----- Selecciono Datos del Detalle de la Nota de Remisión
             Set D2 = New ADODB.Recordset
             If Categoria.Text = "TODAS" Then
                Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "FolioRemision = " & D1!FolioRemision & " " & _
                                                                    "ORDER BY NoClasificacion"
             Else
                Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "FolioRemision = " & D1!FolioRemision & " AND " & _
                                                                    "NoCategoriaJoyeria = " & DameNumeroCategoriaJoyeria(Categoria.Text) & " " & _
                                                                    "ORDER BY NoClasificacion"
             End If
             D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D2, "") = False Then
                Primero = 1: VTotalPagar = 0
                While Not D2.EOF
                      '----- Determino si Afecta Inventario o No
                      VAfecta = SiAfectaInventarioJoyeria(D2!NoCategoriaJoyeria)
                      SWContinua = False
                      If Inventario.Value = 1 Then
                         If VAfecta = "S" Then
                            SWContinua = True
                         End If
                      Else
                         If VAfecta = "N" Then
                            SWContinua = True
                         End If
                      End If
                      '----- Separo Acumulado y Detalle
                      If SWContinua = True Then
                         If Primero = 1 Then
                            VTotalPagar = D1!TotalPagar
                         End If
                         If Acumulado.Value = 0 Then
                            '----- Inserto Detalle de la Nota de Remisión
                            Sql = "INSERT INTO VentasCategoriaClasificacionBUFFER(TipoVenta, Folio, Cliente, NoBolsa, Modo, Fecha, FechaOrden, NoVendedor, NombreVendedor, NoCategoriaJoyeria, NombreCategoriaJoyeria, NoClasificacion, NombreClasificacion, Cantidad, Importe, Concepto, Pagado) " & _
                                  "VALUES('" & VTipoVenta & "', " & D1!FolioRemision & ", '" & D1!Cliente & "', " & D1!NoBolsa & ", '" & VModo & "', '" & VFecha & "', '" & VFechaOrden & "', " & D1!NoVendedor & ", '" & DameNombreVendedor(D1!NoVendedor) & "', " & D2!NoCategoriaJoyeria & ", '" & Trim(DameNombreCategoriaJoyeria(D2!NoCategoriaJoyeria)) & "', " & D2!NoClasificacion & ", '" & Trim(DameNombreClasificacionJoyeria(D2!NoClasificacion)) & "', " & D2!Cantidad & ", " & VTotalPagar & ", '" & D2!Concepto & "', " & VTotalPagar & ")"
                            SBUFFER.Execute (Sql)
                         Else
                            '----- Inserto Datos en Buffer de Impresión ACUMULADO
                            Set D3 = New ADODB.Recordset
                            Sql = "SELECT * FROM VentasCategoriaClasificacionBUFFER " & _
                                  "WHERE TipoVenta = '" & VTipoVenta & "' AND " & _
                                  "FechaOrden = '" & VFechaOrden & "' AND " & _
                                  "NoCategoriaJoyeria = " & D2!NoCategoriaJoyeria & " AND " & _
                                  "NoClasificacion = " & D2!NoClasificacion
                            D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                            If Datavacio(D3, "") = True Then
                               '----- Inserto Datos en Buffer de Impresión por Primera Vez
                               Sql = "INSERT INTO VentasCategoriaClasificacionBUFFER(TipoVenta, Fecha, FechaOrden, NoCategoriaJoyeria, NombreCategoriaJoyeria, NoClasificacion, NombreClasificacion, Cantidad, Importe, Pagado) " & _
                                     "VALUES('" & VTipoVenta & "', '" & VFecha & "', '" & VFechaOrden & "', " & D2!NoCategoriaJoyeria & ", '" & DameNombreCategoriaJoyeria(D2!NoCategoriaJoyeria) & "', " & D2!NoClasificacion & ", '" & DameNombreClasificacionJoyeria(D2!NoClasificacion) & "', " & D2!Cantidad & ", " & VTotalPagar & ", " & VTotalPagar & ")"
                            Else
                               '----- Incremento Cantidad de Gramos
                               Sql = "UPDATE VentasCategoriaClasificacionBUFFER SET Cantidad = Cantidad + " & D2!Cantidad & ", Importe = Importe + " & VTotalPagar & " " & _
                                     "WHERE TipoVenta = '" & VTipoVenta & "' AND " & _
                                     "FechaOrden = '" & VFechaOrden & "' AND " & _
                                     "NoCategoriaJoyeria = " & D2!NoCategoriaJoyeria & " AND " & _
                                     "NoClasificacion = " & D2!NoClasificacion
                            End If
                            SBUFFER.Execute (Sql)
                         End If
                         If Primero = 1 Then
                            VTotalPagar = 0
                            Primero = 0
                         End If
                      End If
                      '----- Siguiente Registro
                      D2.MoveNext
                Wend
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Selecciono Datos de Pagos y Liquidaciones de Separado
    Set D1 = New ADODB.Recordset
    If Vendedor.Text = "TODOS" Then
       Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.NoVendedor, SICAEVentasJoyeriaGeneral.TotalPagar, " & _
             "SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, " & _
             "SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaPagos.Modo, SICAEVentasJoyeriaGeneral.NoBolsa " & _
             "FROM SICAEVentasJoyeriaGeneral " & _
             "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                   "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
             "WHERE SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "(FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEVentasJoyeriaPagos.Estatus IN ('A','E')"
    Else
       Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.NoVendedor, SICAEVentasJoyeriaGeneral.TotalPagar, " & _
             "SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, " & _
             "SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaPagos.Modo, SICAEVentasJoyeriaGeneral.NoBolsa " & _
             "FROM SICAEVentasJoyeriaGeneral " & _
             "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                   "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
             "WHERE SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                  "(FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                   "SICAEVentasJoyeriaGeneral.NoVendedor = " & DameNumeroVendedor(Vendedor.Text)
    End If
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
             UpdateStatus NARANJA, "PAGOS Y LIQUIDACIONES  ", Avance, Contador / Registros, True
             '----- Formateo Fecha de Movimiento
             VFecha = IIf(IsNull(D1!FechaPago), "", Format(Mid(D1!FechaPago, 7, 2) + "/" + Mid(D1!FechaPago, 5, 2) + "/" + Mid(D1!FechaPago, 1, 4), "dd-mmm-yyyy"))
             VFechaOrden = IIf(IsNull(D1!FechaPago), "", D1!FechaPago)
             '----- Determino Tipo de Venta
             Select Case D1!TipoVenta
                    Case Is = "S"
                         VTipoVenta = "SEPARADO"
                    Case Is = "P"
                         VTipoVenta = "PAGO"
                    Case Is = "L"
                         VTipoVenta = "LIQUIDACION DE SEPARADO"
             End Select
             '----- Determino el Modo de Pago
             VModo = DameModoPago(D1!Modo)
             '----- Selecciono Datos del Detalle de la Nota de Remisión
             Set D2 = New ADODB.Recordset
             If Categoria.Text = "TODAS" Then
                Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "FolioRemision = " & D1!FolioRemision & " " & _
                                                                    "ORDER BY NoClasificacion"
             Else
                Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "FolioRemision = " & D1!FolioRemision & " AND " & _
                                                                    "NoCategoriaJoyeria = " & DameNumeroCategoriaJoyeria(Categoria.Text) & " " & _
                                                                    "ORDER BY NoClasificacion"
             End If
             D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D2, "") = False Then
                Primero = 1: VTotalPagar = 0: VImporte = 0
                While Not D2.EOF
                      '----- Determino si Afecta Inventario o No
                      VAfecta = SiAfectaInventarioJoyeria(D2!NoCategoriaJoyeria)
                      SWContinua = False
                      If Inventario.Value = 1 Then
                         If VAfecta = "S" Then
                            SWContinua = True
                         End If
                      Else
                         If VAfecta = "N" Then
                            SWContinua = True
                         End If
                      End If
                      '----- Separo Acumulado y Detalle
                      If SWContinua = True Then
                         If Primero = 1 Then
                            VTotalPagar = D1!TotalPagar
                            VImporte = D1!Importe
                         End If
                         If Acumulado.Value = 0 Then
                            '----- Inserto Detalle de la Nota de Remisión
                            Sql = "INSERT INTO VentasCategoriaClasificacionBUFFER(TipoVenta, Folio, Cliente, NoBolsa, Modo, Fecha, FechaOrden, NoVendedor, NombreVendedor, NoCategoriaJoyeria, NombreCategoriaJoyeria, NoClasificacion, NombreClasificacion, Cantidad, Importe, Concepto, Pagado) " & _
                                  "VALUES('" & VTipoVenta & "', " & D1!FolioRemision & ", '" & D1!Cliente & "', " & D1!NoBolsa & ", '" & VModo & "', '" & VFecha & "', '" & VFechaOrden & "', " & D1!NoVendedor & ", '" & DameNombreVendedor(D1!NoVendedor) & "', " & D2!NoCategoriaJoyeria & ", '" & Trim(DameNombreCategoriaJoyeria(D2!NoCategoriaJoyeria)) & "', " & D2!NoClasificacion & ", '" & Trim(DameNombreClasificacionJoyeria(D2!NoClasificacion)) & "', " & D2!Cantidad & ", " & VTotalPagar & ", '" & D2!Concepto & "', " & VImporte & ")"
                            SBUFFER.Execute (Sql)
                         Else
                            '----- Inserto Datos en Buffer de Impresión ACUMULADO
                            Set D3 = New ADODB.Recordset
                            Sql = "SELECT * FROM VentasCategoriaClasificacionBUFFER " & _
                                  "WHERE TipoVenta = '" & VTipoVenta & "' AND " & _
                                  "FechaOrden = '" & VFechaOrden & "' AND " & _
                                  "NoCategoriaJoyeria = " & D2!NoCategoriaJoyeria & " AND " & _
                                  "NoClasificacion = " & D2!NoClasificacion
                            D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                            If Datavacio(D3, "") = True Then
                               '----- Inserto Datos en Buffer de Impresión por Primera Vez
                               Sql = "INSERT INTO VentasCategoriaClasificacionBUFFER(TipoVenta, Fecha, FechaOrden, NoCategoriaJoyeria, NombreCategoriaJoyeria, NoClasificacion, NombreClasificacion, Cantidad, Importe, Pagado) " & _
                                     "VALUES('" & VTipoVenta & "', '" & VFecha & "', '" & VFechaOrden & "', " & D2!NoCategoriaJoyeria & ", '" & DameNombreCategoriaJoyeria(D2!NoCategoriaJoyeria) & "', " & D2!NoClasificacion & ", '" & DameNombreClasificacionJoyeria(D2!NoClasificacion) & "', " & D2!Cantidad & ", " & VTotalPagar & ", " & VImporte & ")"
                            Else
                               '----- Incremento Cantidad de Gramos
                               Sql = "UPDATE VentasCategoriaClasificacionBUFFER SET Cantidad = Cantidad + " & D2!Cantidad & ", Importe = Importe + " & VTotalPagar & " " & _
                                     "WHERE TipoVenta = '" & VTipoVenta & "' AND " & _
                                     "FechaOrden = '" & VFechaOrden & "' AND " & _
                                     "NoCategoriaJoyeria = " & D2!NoCategoriaJoyeria & " AND " & _
                                     "NoClasificacion = " & D2!NoClasificacion
                            End If
                            SBUFFER.Execute (Sql)
                         End If
                         If Primero = 1 Then
                            VTotalPagar = 0
                            VImporte = 0
                            Primero = 0
                         End If
                      End If
                      '----- Siguiente Registro
                      D2.MoveNext
                Wend
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Avance.Cls
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM VentasCategoriaClasificacionBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       Vendedor.Enabled = True
       Categoria.Enabled = True
       Acumulado.Enabled = True
       Inventario.Enabled = True
       SwSALIR = 0
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    '----- Reporte de Ventas de Joyería por Categoría y Clasificación
    SCRParametro = "": SCROrden = 0
    VCRParametros = 10
    If Acumulado.Value = 0 Then
       VCRReporte = "Sicae0209020101-01.RPT"
    Else
       VCRReporte = "Sicae0209020101-02.RPT"
    End If
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "VENTAS DE JOYERIA POR CATEGORIA Y CLASIFICACION " + IIf(Acumulado.Value = 0, "DETALLADO", "ACUMULADO")
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    TCRParametros(9) = "Vendedor": CRParametros(9) = Vendedor.Text
    TCRParametros(10) = "Categoria": CRParametros(10) = Categoria.Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - JOYERIA - REPORTE: VENTAS DE JOYERIA POR CATEGORIA Y CLASIFICACION " + IIf(Acumulado.Value = 0, "DETALLADO", "ACUMULADO")
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Vendedor.Enabled = True
    Categoria.Enabled = True
    Acumulado.Enabled = True
    Inventario.Enabled = True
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
Private Sub Vendedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Vendedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub CargaVendedores()
    '----- Cargo Vendedores
    Sql = "SELECT * FROM SICAECatalogoVendedores ORDER BY NombreVendedor"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Vendedor.Clear
       Vendedor.AddItem "TODOS"
       While Not D1.EOF
             '----- Agrego Vendedor
             Vendedor.AddItem Trim(D1!NombreVendedor)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Vendedor.ListIndex = 0
    End If
End Sub
Private Sub CargaCategoriasJoyeria()
    '----- Cargo Categorías de Joyería
    Sql = "SELECT * FROM SICAECatalogoCategoriasJoyeria WHERE AfectaInventario = " & Inventario.Value & " " & _
                                                       "ORDER BY NombreCategoriaJoyeria"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Categoria.Clear
       Categoria.AddItem "TODAS"
       While Not D1.EOF
             '----- Agrego Vendedor
             Categoria.AddItem Trim(D1!NombreCategoriaJoyeria)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Categoria.ListIndex = 0
    End If
End Sub

