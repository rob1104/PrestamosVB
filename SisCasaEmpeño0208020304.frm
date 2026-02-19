VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBReportesAuditoriaBoletasVigentesCotizacion 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Auditoría: Boletas Vigentes con Cotización"
   ClientHeight    =   2520
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8100
   Icon            =   "SisCasaEmpeño0208020304.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   8100
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1155
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   7995
      Begin VB.ComboBox Usuario 
         Height          =   315
         Left            =   1020
         TabIndex        =   1
         Top             =   660
         Width           =   6795
      End
      Begin VB.ComboBox CategoriaPrestamo 
         Height          =   315
         Left            =   1020
         TabIndex        =   0
         Top             =   300
         Width           =   6795
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label Label3 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   360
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
      ScaleWidth      =   7935
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   2100
      Width           =   7995
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8100
      _ExtentX        =   14288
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
      Top             =   2760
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
            Picture         =   "SisCasaEmpeño0208020304.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020304.frx":2EC6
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
Attribute VB_Name = "MBReportesAuditoriaBoletasVigentesCotizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesAuditoriaBoletasVigentesCotizacion
'   ARCHIVO     : SisCasaEmpeño0208020304.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: AUDITORIA: BOLETAS VIGENTES CON COTIZACION
'   FECHA INICIO: 02-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDescripcion As String
Dim VCliente As String
Dim VTipoCliente As String
Dim VUsuario As String
Dim VFecha As String
Dim SwPrestamo As Boolean
Private Sub CategoriaPrestamo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub CategoriaPrestamo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Cargo Categorías Préstamos
    CargaCategoriasPrestamos
    '----- Cargo Usuarios
    CargoUsuarios
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    CategoriaPrestamo.Enabled = False
    Usuario.Enabled = False
    DoEvents
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Determino Usuario
    Sql1 = ""
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosBUFFER")
    Set D1 = New ADODB.Recordset
    '----- Selecciono Todos los Folios Vigentes
    If Trim(CategoriaPrestamo.Text) = "TODAS" Then
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Estatus = 'PE' " & Sql1 & _
                                              "ORDER BY Folio"
    Else
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "NoCategoria = " & Val(Left(CategoriaPrestamo.Text, 3)) & " AND " & _
                                              "Estatus = 'PE' " & Sql1 & _
                                              "ORDER BY Folio"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "BOLETAS VIGENTES CON COTIZACION    ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 60)
             VTipoCliente = DameClasificacionCliente(DameNumeroClasificacionCliente(D1!NoCliente))
             '----- Obtengo Factores
             If D1!NoCategoria = 1 Or D1!NoCategoria = 2 Or D1!NoCategoria = 3 Then
                '*****************************
                '*                           *
                '*     Categorías de Oro     *
                '*                           *
                '*****************************
                '----- Valido Descripciones Vacias
                If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
                SwPrestamo = False
                '----- Verifico 8 Kilates
                If D1!Valor01 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion01 & "', 1, '8K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor01 & ", " & D1!Costo01 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 Kilates
                If D1!Valor02 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion02 & "', 2, '10K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor02 & ", " & D1!Costo02 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 14 Kilates
                If D1!Valor03 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion03 & "', 3, '14K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor03 & ", " & D1!Costo03 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 18 Kilates
                If D1!Valor04 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion04 & "', 4, '18K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor04 & ", " & D1!Costo04 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 21 Kilates
                If D1!Valor05 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion05 & "', 5, '21K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor05 & ", " & D1!Costo05 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico ORO FINO
                If D1!Valor06 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion06 & "', 6, 'ORO FINO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor06 & ", " & D1!Costo06 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico MEDALLA
                If D1!Valor07 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion07 & "', 7, 'MEDALLA', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor07 & ", " & D1!Costo07 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2 PESOS ORO
                If D1!Valor08 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '2 PESOS ORO', 8, '$2 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor08 * 1.7 & ", " & D1!Costo08 / 1.7 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2.5 PESOS ORO
                If D1!Valor09 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '2.5 PESOS ORO', 9, '$2.5 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor09 * 2.1 & ", " & D1!Costo09 / 2.1 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 5 PESOS ORO
                If D1!Valor10 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '5 PESOS ORO', 10, '$5 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor10 * 4.1 & ", " & D1!Costo10 / 4.1 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 PESOS ORO
                If D1!Valor11 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '10 PESOS ORO', 11, '$10 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor11 * 8.3 & ", " & D1!Costo11 / 8.3 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 20 PESOS ORO
                If D1!Valor12 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '20 PESOS ORO', 12, '$20 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor12 * 16.6 & ", " & D1!Costo12 / 16.6 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 50 PESOS ORO
                If D1!Valor13 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '50 PESOS ORO', 13, '$50 ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & _
                         IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor13 * 41.6 & ", " & D1!Costo13 / 41.6 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
             Else
                '*******************************
                '*                             *
                '*     Resto de Categorías     *
                '*                             *
                '*******************************
                '----- Obtengo Descripción
                VDescripcion = DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio)
                '----- Inserto Datos en Buffer
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion01, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!Folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & VDescripcion & "', 0, ' ', " & D1!Prestamo & ", " & D1!Prestamo & ", " & D1!Interes & ", 0, 0, " & _
                      D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteMovimientosBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Reporte de Boletas Vigentes con Cotización
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 7
       VCRReporte = "Sicae0208020304.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "BOLETAS VIGENTES CON COTIZACION"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: BOLETAS VIGENTES CON COTIZACION"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Datos para Imprimir"
    End If
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    CategoriaPrestamo.Enabled = True
    Usuario.Enabled = True
    SwSALIR = 0
    CategoriaPrestamo.SetFocus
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
Private Sub Usuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Usuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CargaCategoriasPrestamos()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       CategoriaPrestamo.Clear
       CategoriaPrestamo.AddItem "TODAS"
       While Not D1.EOF
             '----- Agrego Categoría de Préstamo
             CategoriaPrestamo.AddItem Format(D1!NoCategoria, "000") + ": " + Trim(D1!NombreCategoria)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       CategoriaPrestamo.ListIndex = 0
    End If
End Sub
Private Sub CargoUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'ADMINISTRADOR' AND " & _
                                                           "Usuario <> 'CORPORATIVO' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Usuario.Clear
       Usuario.AddItem "TODOS"
       While Not D1.EOF
             '----- Agrego Usuario
             Usuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Usuario.ListIndex = 0
    End If
End Sub
