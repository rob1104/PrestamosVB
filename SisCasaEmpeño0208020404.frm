VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesOperativosCalculoUtilidadCambiaria 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Operativos: Cálculo de Utilidad Cambiaria"
   ClientHeight    =   2220
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8280
   Icon            =   "SisCasaEmpeño0208020404.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   8280
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   8175
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2520
         Picture         =   "SisCasaEmpeño0208020404.frx":030A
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
         Picture         =   "SisCasaEmpeño0208020404.frx":0614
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
      ScaleWidth      =   8115
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1800
      Width           =   8175
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8280
      _ExtentX        =   14605
      _ExtentY        =   1588
      ButtonWidth     =   3519
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar          "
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
      Left            =   360
      Top             =   2580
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
            Picture         =   "SisCasaEmpeño0208020404.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020404.frx":34DA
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
Attribute VB_Name = "MBReportesOperativosCalculoUtilidadCambiaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesOperativosCalculoUtilidadCambiaria
'   ARCHIVO     : SisCasaEmpeño0208020404.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: OPERATIVOS: CALCULO DE UTILIDAD CAMBIARIA
'   FECHA INICIO: 02-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Dim TCPCompra As Double
Dim TCPVenta As Double
Dim VSaldoInicial As Double
Dim VSaldoFinal As Double
Dim VCantidades(5) As Double
Dim VFechaDolares As String
Dim VFechaCorte As String
Dim VFechaSaldoInicial As String
Dim VFechaSaldoInicialFijo As String
Dim VFechaBuscar As String
Dim VSaldoInicialDolares As Double
Dim IDias As Long
Dim TCPCompraAnterior As Double
Dim TCPCompraPrimero As Double
Dim Primero As Integer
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
    '----- Obtengo Saldo Inicial de Dólares
    VSaldoInicialDolares = DameSaldoInicialDolares()
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteCalculoUtilidadBUFFER")
    Set D0 = New ADODB.Recordset
    '*************************************
    '*                                   *
    '*     Compra y Venta de Dólares     *
    '*                                   *
    '*************************************
    '----- Obtegno TCP Compra Promedio del Primer día hacia atras
    TCPCompraPrimero = DameTipoCambioPromedioCompraPrimero(Format(Fecha(0).Text, "yyyymmdd"))
    '----- Selecciono Datos de Compra y Venta de Dólares
    Sql = "SELECT NoSucursal, Fecha, TipoMovimiento, SUM(CantidadDolares) AS SumaDolares, SUM(CantidadPesos) AS SumaPesos " & _
          "FROM SICAEDolares " & _
          "WHERE Estatus = 'A' " & _
          "GROUP BY NoSucursal, Fecha, TipoMovimiento " & _
          "HAVING (Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                  "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                  "NoSucursal = " & NoSucursalGLOBAL & " " & _
          "ORDER BY Fecha, TipoMovimiento"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "UTILIDAD CAMBIARIA  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha Formateada
             VFecha = Format(Mid(D0!Fecha, 7, 2) + "/" + Mid(D0!Fecha, 5, 2) + "/" + Mid(D0!Fecha, 1, 4), "dd-mmm-yyyy")
             '----- Obtengo Tipo de Cambio Promedio
             If D0!TipoMovimiento = 1 Then
                '----- COMPRA DE DOLARES
                If D0!SumaDolares <> 0 Then
                   TCPCompra = Val(Format(D0!SumaPesos / D0!SumaDolares, "00000000000000.000000"))
                Else
                   TCPCompra = 0
                End If
             Else
                '----- VENTA DE DOLARES
                If D0!SumaDolares <> 0 Then
                   TCPVenta = Val(Format(D0!SumaPesos / D0!SumaDolares, "00000000000000.000000"))
                Else
                   TCPVenta = 0
                End If
             End If
             '----- Grabo Datos de Impresión
             If D0!TipoMovimiento = 1 Then
                '----- COMPRA DE DOLARES
                Set D1 = New ADODB.Recordset
                '----- Verifico si ya existe la Fecha
                Sql = "SELECT * FROM ReporteCalculoUtilidadBUFFER WHERE FechaOrden = '" & D0!Fecha & "'"
                D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   '----- Inserto Datos en el Buffer de Impresión por primera Vez COMPRA
                   Sql = "INSERT INTO ReporteCalculoUtilidadBUFFER(Fecha, FechaOrden, CompraDolares, TCPCompra, CompraPesos, VentaDolares, TCPVenta, VentaPesos, Aportaciones, Retiros, SaldoInicialDolares) " & _
                         "VALUES('" & VFecha & "', '" & D0!Fecha & "', " & D0!SumaDolares & ", " & TCPCompra & ", " & D0!SumaPesos & ", 0, 0, 0, 0, 0, " & VSaldoInicialDolares & ")"
                   SBUFFER.Execute (Sql)
                Else
                   '----- Actualizo Datos de COMPRA
                   Sql = "UPDATE ReporteCalculoUtilidadBUFFER SET CompraDolares = CompraDolares + " & D0!SumaDolares & ", " & _
                                                                 "TCPCompra = TCPCompra + " & TCPCompra & ", " & _
                                                                 "CompraPesos = CompraPesos + " & D0!SumaPesos & " " & _
                                                                 "WHERE FechaOrden = '" & D0!Fecha & "'"
                   SBUFFER.Execute (Sql)
                End If
             Else
                '----- VENTA DE DOLARES
                Set D1 = New ADODB.Recordset
                '----- Verifico si ya existe la Fecha
                Sql = "SELECT * FROM ReporteCalculoUtilidadBUFFER WHERE FechaOrden = '" & D0!Fecha & "'"
                D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   '----- Inserto Datos en el Buffer de Impresión por primera Vez VENTA
                   Sql = "INSERT INTO ReporteCalculoUtilidadBUFFER(Fecha, FechaOrden, CompraDolares, TCPCompra, CompraPesos, VentaDolares, TCPVenta, VentaPesos, Aportaciones, Retiros, SaldoInicialDolares) " & _
                         "VALUES('" & VFecha & "', '" & D0!Fecha & "', 0, 0, 0, " & D0!SumaDolares & ", " & TCPVenta & ", " & D0!SumaPesos & ", 0, 0, " & VSaldoInicialDolares & ")"
                   SBUFFER.Execute (Sql)
                Else
                   '----- Actualizo Datos de VENTA
                   Sql = "UPDATE ReporteCalculoUtilidadBUFFER SET VentaDolares = VentaDolares + " & D0!SumaDolares & ", " & _
                                                                 "TCPVenta = TCPVenta + " & TCPVenta & ", " & _
                                                                 "VentaPesos = VentaPesos + " & D0!SumaPesos & " " & _
                                                                 "WHERE FechaOrden = '" & D0!Fecha & "'"
                   SBUFFER.Execute (Sql)
                End If
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    '***********************************************
    '*                                             *
    '*     Aportaciones Corporativo de Dólares     *
    '*                                             *
    '***********************************************
    Set D0 = New ADODB.Recordset
    '----- Selecciono Datos de Aportaciones de Corporativo de Dólares
    Sql = "SELECT FechaAportacion, SUM(Importe) AS SImporte " & _
          "FROM SICAEAportacionesDolares " & _
          "WHERE CajaCorporativo = 1 AND " & _
                "Estatus = 'A' AND " & _
                "NoSucursal = " & NoSucursalGLOBAL & " " & _
          "GROUP BY FechaAportacion " & _
          "HAVING (FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                  "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "APORTACIONES  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha Formateada
             VFecha = Format(Mid(D0!FechaAportacion, 7, 2) + "/" + Mid(D0!FechaAportacion, 5, 2) + "/" + Mid(D0!FechaAportacion, 1, 4), "dd-mmm-yyyy")
             '----- APORTACIONES DE DOLARES
             Set D1 = New ADODB.Recordset
             '----- Verifico si ya existe la Fecha
             Sql = "SELECT * FROM ReporteCalculoUtilidadBUFFER WHERE FechaOrden = '" & D0!FechaAportacion & "'"
             D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = True Then
                '----- Inserto Datos en el Buffer de Impresión por primera Vez APORTACIONES
                Sql = "INSERT INTO ReporteCalculoUtilidadBUFFER(Fecha, FechaOrden, CompraDolares, TCPCompra, CompraPesos, VentaDolares, TCPVenta, VentaPesos, Aportaciones, Retiros, SaldoInicialDolares) " & _
                      "VALUES('" & VFecha & "', '" & D0!FechaAportacion & "', 0, 0, 0, 0, 0, 0, " & D0!SImporte & ", 0, " & VSaldoInicialDolares & ")"
                SBUFFER.Execute (Sql)
             Else
                '----- Actualizo Datos de APORTACION
                Sql = "UPDATE ReporteCalculoUtilidadBUFFER SET Aportaciones = Aportaciones + " & D0!SImporte & " " & _
                                                          "WHERE FechaOrden = '" & D0!FechaAportacion & "'"
                SBUFFER.Execute (Sql)
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    '******************************************
    '*                                        *
    '*     Retiros Corporativo de Dólares     *
    '*                                        *
    '******************************************
    Set D0 = New ADODB.Recordset
    '----- Selecciono Datos de Retiros de Corporativo de Dólares
    Sql = "SELECT FechaRetiro, SUM(Importe) AS SImporte " & _
          "FROM SICAERetirosDolares " & _
          "WHERE CajaCorporativo = 1 AND " & _
                "Estatus = 'A' AND " & _
                "NoSucursal = " & NoSucursalGLOBAL & " " & _
          "GROUP BY FechaRetiro " & _
          "HAVING (FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                  "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "RETIROS  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha Formateada
             VFecha = Format(Mid(D0!FechaRetiro, 7, 2) + "/" + Mid(D0!FechaRetiro, 5, 2) + "/" + Mid(D0!FechaRetiro, 1, 4), "dd-mmm-yyyy")
             '----- RETIROS DE DOLARES
             Set D1 = New ADODB.Recordset
             '----- Verifico si ya existe la Fecha
             Sql = "SELECT * FROM ReporteCalculoUtilidadBUFFER WHERE FechaOrden = '" & D0!FechaRetiro & "'"
             D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = True Then
                '----- Inserto Datos en el Buffer de Impresión por primera Vez RETIRO
                Sql = "INSERT INTO ReporteCalculoUtilidadBUFFER(Fecha, FechaOrden, CompraDolares, TCPCompra, CompraPesos, VentaDolares, TCPVenta, VentaPesos, Aportaciones, Retiros, SaldoInicialDolares) " & _
                      "VALUES('" & VFecha & "', '" & D0!FechaRetiro & "', 0, 0, 0, 0, 0, 0, 0, " & D0!SImporte & ", " & VSaldoInicialDolares & ")"
                SBUFFER.Execute (Sql)
             Else
                '----- Actualizo Datos de RETIRO
                Sql = "UPDATE ReporteCalculoUtilidadBUFFER SET Retiros = Retiros + " & D0!SImporte & " " & _
                                                          "WHERE FechaOrden = '" & D0!FechaRetiro & "'"
                SBUFFER.Execute (Sql)
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    '***********************************************************************
    '*                                                                     *
    '*     Verifico si hay Tipos de Cambio Promedio de Compra en CEROS     *
    '*                                                                     *
    '***********************************************************************
    Set D0 = New ADODB.Recordset
    '----- Selecciono Datos de Buffer para Verificar CEROS en Tipo de Cambio Promedio de Compra
    Sql = "SELECT * FROM ReporteCalculoUtilidadBUFFER ORDER BY FechaOrden"
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       Primero = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "VERIFICO CEROS  ", Avance, Contador / Registros, True
             '----- Valido la Primer Fecha
             If Primero = 0 Then
                If D0!TCPCompra = 0 Then
                   '----- Actualizo Datos de COMPRA
                   Sql = "UPDATE ReporteCalculoUtilidadBUFFER SET TCPCompra = " & TCPCompraPrimero & " " & _
                                                             "WHERE FechaOrden = '" & D0!FechaOrden & "'"
                   SBUFFER.Execute (Sql)
                End If
                Primero = 1
                TCPCompraAnterior = TCPCompraPrimero
             Else
                '----- Valido Tipo de Cambio Promedio de Compra
                If D0!TCPCompra = 0 Then
                   '----- Actualizo Datos de COMPRA
                   Sql = "UPDATE ReporteCalculoUtilidadBUFFER SET TCPCompra = " & TCPCompraAnterior & " " & _
                                                             "WHERE FechaOrden = '" & D0!FechaOrden & "'"
                   SBUFFER.Execute (Sql)
                End If
             End If
             '----- Guardo Valor Anterior
             If D0!TCPCompra <> 0 Then
                TCPCompraAnterior = D0!TCPCompra
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteCalculoUtilidadBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Reporte del Cálculo de Utilidad Cambiaria
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 9
       VCRReporte = "Sicae0208020403.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "CALCULO DE UTILIDAD CAMBIARIA"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(9) = "FechaSaldoInicial": CRParametros(9) = Format(VFechaSaldoInicialFijo, "dd-mmm-yyyy")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE CALCULO DE UTILIDAD CAMBIARIA"
       MBReporteGeneral.Show 1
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
       VFechaSaldoInicialFijo = Format(CDate(Fecha(0).Text) - 1, "dd/mm/yyyy")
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
              For I = 1 To 5: VCantidades(I) = 0: Next I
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
              Sql = "SELECT Sum(CantidadDolares) AS SVentaDolares " & _
                    "FROM SICAEDolares " & _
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
              Sql = "SELECT Sum(Importe) AS SAportaciones " & _
                    "FROM SICAEAportacionesDolares " & _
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
              Sql = "SELECT Sum(CantidadDolares) AS SCompraDolares " & _
                    "FROM SICAEDolares " & _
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
              Sql = "SELECT Sum(Importe) AS SRetiros " & _
                    "FROM SICAERetirosDolares " & _
                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                          "Estatus = 'A' AND " & _
                          "CajaCorporativo = 1 AND " & _
                          "FechaRetiro = '" & VFechaBuscar & "'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 VCantidades(5) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
              End If
              '----- Calculo Saldo Final
              VSaldoFinal = VCantidades(1) + VCantidades(3) - VCantidades(5) + VCantidades(4) - VCantidades(2)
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

