VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEReportesOperativosConsumosDetallado 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes: Operativos: Consumos Detallado"
   ClientHeight    =   3780
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8430
   Icon            =   "SisCasaEmpeño0210060203.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   8430
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   2475
      Left            =   60
      TabIndex        =   11
      Top             =   900
      Width           =   8295
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   3
         Left            =   1260
         TabIndex        =   6
         Top             =   1320
         Width           =   6915
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5040
         Picture         =   "SisCasaEmpeño0210060203.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2520
         Picture         =   "SisCasaEmpeño0210060203.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.OptionButton Orden 
         Caption         =   "Por Descripción"
         Height          =   195
         Index           =   1
         Left            =   1380
         TabIndex        =   8
         Top             =   2100
         Width           =   1635
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   2
         Left            =   1260
         TabIndex        =   5
         Top             =   960
         Width           =   6915
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   0
         Left            =   1260
         TabIndex        =   4
         Top             =   600
         Width           =   6915
      End
      Begin VB.OptionButton Orden 
         Caption         =   "Por Código"
         Height          =   195
         Index           =   0
         Left            =   1380
         TabIndex        =   7
         Top             =   1800
         Value           =   -1  'True
         Width           =   1335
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
         Top             =   240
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
         Left            =   3780
         TabIndex        =   2
         Top             =   240
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         Caption         =   "Tipo de Salida:"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   1380
         Width           =   1755
      End
      Begin VB.Label Label5 
         Caption         =   "A Fecha:"
         Height          =   195
         Index           =   1
         Left            =   3000
         TabIndex        =   16
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "De Fecha:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   15
         Top             =   300
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Orden Reporte:"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   1920
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Sucursal:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label Label1 
         Caption         =   "Empresa:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   660
         Width           =   1635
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
      Height          =   315
      Left            =   60
      ScaleHeight     =   255
      ScaleWidth      =   8235
      TabIndex        =   10
      Top             =   3420
      Width           =   8295
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   8430
      _ExtentX        =   14870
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
      Left            =   60
      Top             =   4740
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
            Picture         =   "SisCasaEmpeño0210060203.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060203.frx":34DA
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
Attribute VB_Name = "MEReportesOperativosConsumosDetallado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEReportesOperativosConsumosDetallado
'   ARCHIVO     : SisCasaEmpeño0210060203.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES: OPERATIVOS: CONSUMOS DETALLADOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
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
Private Sub Datos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Datos_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
    Fecha(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    Screen.MousePointer = 11
    '----- Inicializo Fecha
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Determino Tipo de Salida
    Datos(3).AddItem "TODAS"
    Datos(3).AddItem "VENTAS"
    Datos(3).AddItem "TRASPASO"
    Datos(3).AddItem "INVENTARIO"
    Datos(3).ListIndex = 0
    '----- Cargo Empresas
    CargoEmpresas
    '----- Cargo Sucursales
    CargoSucursales
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Rango de Fechas
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fecha Inválido !!!!"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Frame1.Enabled = False
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ConsumoDetalleBUFFER")
    Sql1 = "": Sql2 = ""
    '----- Checo Sucursales
    If Datos(2).Text <> "TODAS" Then
       Sql1 = " AND SICAEMovimientosInventarioGeneral.NoSucursal = " & Val(Left(Datos(2).Text, 3)) & " "
    End If
    '----- Checo Tipo de Salida
    If Datos(3).Text <> "TODAS" Then
       Sql2 = " AND SICAEMovimientosInventarioGeneral.TipoSalida = '" & Trim(Datos(3).Text) & "' "
    End If
    '----- Selecciono Datos de Ordenes de Salida
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosInventarioGeneral.NoMovimiento, SICAEMovimientosInventarioGeneral.FechaMovimiento, SICAEMovimientosInventarioGeneral.NoEmpresa, SICAEMovimientosInventarioGeneral.NoSucursal, SICAEMovimientosInventarioGeneral.TipoMovimiento, SICAEMovimientosInventarioGeneral.NoNotaRemision, SICAEMovimientosInventarioGeneral.TipoSalida, SICAEMovimientosInventarioDetalle.NoClasificacion, SICAEMovimientosInventarioDetalle.NoSubClasificacion, SICAEMovimientosInventarioDetalle.NoCodigo, SICAECatalogoProductos.Descripcion, SICAEMovimientosInventarioDetalle.Cantidad, SICAEMovimientosInventarioDetalle.Costo, SICAEMovimientosInventarioDetalle.Precio " & _
          "FROM (SICAEMovimientosInventarioGeneral " & _
          "INNER JOIN SICAEMovimientosInventarioDetalle ON (SICAEMovimientosInventarioGeneral.NoMovimiento = SICAEMovimientosInventarioDetalle.NoMovimiento) AND " & _
                                                          "(SICAEMovimientosInventarioGeneral.TipoMovimiento = SICAEMovimientosInventarioDetalle.TipoMovimiento)) " & _
          "INNER JOIN SICAECatalogoProductos ON (SICAEMovimientosInventarioDetalle.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion) AND " & _
                                               "(SICAEMovimientosInventarioDetalle.NoClasificacion = SICAECatalogoProductos.NoClasificacion) AND " & _
                                               "(SICAEMovimientosInventarioDetalle.NoCodigo = SICAECatalogoProductos.NoCodigo) " & _
          "WHERE (SICAEMovimientosInventarioGeneral.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosInventarioGeneral.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                 "SICAEMovimientosInventarioGeneral.NoEmpresa = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                 "SICAEMovimientosInventarioGeneral.TipoMovimiento = 'S' AND " & _
                 "SICAEMovimientosInventarioGeneral.Estatus = 'A' " & Sql1 + Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Avance.Cls
       Contador = 0
       For I = 1 To Registros
           '----- Despliego Línea de Avance
           Contador = Contador + 1
           UpdateStatus NARANJA, "CONSUMO DETALLADO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Determino Fecha de Movimiento
           VFecha = Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy")
           '----- Inserto Datos en Buffer
           Sql = "INSERT INTO ConsumoDetalleBUFFER(NoMovimiento, TipoMovimiento, NoEmpresa, NombreEmpresa, NoSucursal, NombreSucursal, NoClasificacion, NoSubClasificacion, NoCodigo, Descripcion, Cantidad, Costo, Precio, FechaOrden, FechaMovimiento, NoNotaRemision, TipoSalida) " & _
                 "VALUES(" & D1!NoMovimiento & ", '" & D1!TipoMovimiento & "', " & Val(Left(Datos(0).Text, 3)) & ", '" & Trim(Mid(Datos(0).Text, 6, 60)) & "', " & D1!NoSucursal & ", '" & DameSucursal(D1!NoSucursal) & "', " & _
                 D1!NoClasificacion & ", " & D1!NoSubClasificacion & ", " & D1!NoCodigo & ", '" & D1!Descripcion & "', " & D1!Cantidad & ", " & D1!Costo & ", " & D1!Precio & ", '" & D1!FechaMovimiento & "', '" & VFecha & "', '" & D1!NoNotaRemision & "', '" & D1!TipoSalida & "')"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ConsumoDetalleBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Frame1.Enabled = True
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Impresión de los Consumos Detallados
    SCROrden = 0
    If Orden(0).Value = True Then
       SCRParametro = "NoCodigo"
    Else
       SCRParametro = "Descripcion"
    End If
    VCRParametros = 8
    VCRReporte = "Sicae0210060203.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "CONSUMOS DETALLADOS"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " & Format(Format(Fecha(0).Text, "dd/mmm/yyyy"), ">") & " AL " & Format(Format(Fecha(1).Text, "dd/mmm/yyyy"), ">")
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: CONSUMOS DETALLADOS"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Frame1.Enabled = True
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Orden_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       Fecha(0).SetFocus
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub CargoEmpresas()
    '----- Se Cargan todas las Empresas
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoEmpresas ORDER BY NoEmpresa"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Datos(0).Clear
       While Not D0.EOF
             '----- Cargo Nombre de la Empresa
             Datos(0).AddItem Format(D0!NoEmpresa, "000") + ": " + Trim(D0!NombreEMPRESA)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(0).ListIndex = 0
    End If
End Sub
Private Sub CargoSucursales()
    '----- Se Cargan todas las Sucursales
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDatosSucursales ORDER BY NombreSucursal"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Datos(2).Clear
       Datos(2).AddItem "TODAS"
       While Not D0.EOF
             '----- Cargo Sucursal
             Datos(2).AddItem Format(D0!NoSucursal, "000") + ": " + Trim(D0!NombreSucursal)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(2).ListIndex = 0
    End If
End Sub

