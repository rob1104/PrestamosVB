VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form MEUtileriasInterfasesImportacionEntradas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Utilerías: Interfases: Importación de Entradas a Inventario"
   ClientHeight    =   1800
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10515
   Icon            =   "SisCasaEmpeño0210050202.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   10515
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Clasificacion 
      Height          =   315
      Left            =   1620
      TabIndex        =   2
      Top             =   1380
      Width           =   8475
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Left            =   10140
      Picture         =   "SisCasaEmpeño0210050202.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Archivo"
      Top             =   1020
      Width           =   315
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   0
      Left            =   1620
      TabIndex        =   0
      Top             =   1020
      Width           =   8445
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   10515
      _ExtentX        =   18547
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
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   13
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   2100
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   13
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":27BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":2AD8
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":2DF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050202.frx":3244
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label2 
      Caption         =   "Clasificación:"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   1440
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Archivo a Importar:"
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   1080
      Width           =   2655
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MEUtileriasInterfasesImportacionEntradas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*******************************************************************************************************
'
'   FORMA       : MEUtileriasInterfasesImportacionEntradas
'   ARCHIVO     : SisCasaEmpeño0210050202.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: UTILERIAS: INTERFASES: IMPORTACION DE ENTRADAS A INVENTARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*******************************************************************************************************
Option Explicit
Dim VDatos01 As String
Dim VDatos_01 As String
Dim VDatos_02 As String
Dim VDatos_03 As String
Dim VDatos_04 As String
Dim VDatos_05 As String
Dim VDatos_06 As String
Dim VDatos_07 As String
Dim VDatos_08 As String
Dim VDatos_09 As String
Dim VDatos_10 As String
Dim VDatos_11 As String
Dim VDatos_12 As String
Dim VDatos_13 As String
Dim VDatos_14 As String
Dim VDatos_15 As String
Dim VDatos_16 As String
Dim VDatos_17 As String
Dim SWLectura As Boolean
Dim VMovimiento As Long
Dim VNoSalida As String
Private Sub Boton_Click()
    On Error GoTo ErrorDisco
    '----- Archivo de Texto
    CommonDialog1.InitDir = RutaEXPORTADOS
    CommonDialog1.Filter = "Archivos de Texto (*.TXT)|*.TXT|Todos (*.*)|*.*"
    CommonDialog1.FilterIndex = 0
    CommonDialog1.FileName = ""
    CommonDialog1.ShowOpen
    If Vacio(CommonDialog1.FileName) = "S" Then
       Campo(0).SetFocus
       Exit Sub
    End If
    Campo(0).Text = Format(CommonDialog1.FileName, ">")
    Campo(0).SetFocus
    Campo(0).SelStart = 0
    Campo(0).SelLength = Len(Campo(0).Text)
    Exit Sub
ErrorDisco:
    Screen.MousePointer = 0
    If Err = 32755 Or Err = 75 Then
       '----- Cancel Was Selected
       Campo(0).SetFocus
       Exit Sub
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       Campo(Index).Text = ValorFirst
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "10")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Clasificacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Clasificacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 180
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Valido si NO está vacio el campo del Archivo
    If Vacio(Trim(Campo(0).Text)) = "S" Then
       Mensaje "Nombre de Archivo Inválido"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido si NO existe el archivo
    If Dir(Trim(Campo(0).Text)) = "" Then
       Mensaje "Nombre de Archivo NO Existente en RUTA especificada: " & Trim(Campo(0).Text)
       Campo(0).Text = ""
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Campo(0).Enabled = False
    Clasificacion.Enabled = False
    DoEvents
    '----- Importación de Entradas a Inventario
    If Siono("Desea Continuar con la Importación de Entradas a Inventario ?") = True Then
       '----- Leo Archivo de Texto
       Open Trim(Campo(0).Text) For Input As #5
       SWLectura = False
       While SWLectura = False
             '----- Leo Línea por Línea
             Input #5, VDatos01
             '----- Valido GENS
             If Left(VDatos01, 7) = "TERGENS" Then
                MensajeError "Este Archivo ya fue PROCESADO por el Sistema de Casas de Eméño SICAE, Importación NO Procede"
                SWLectura = True
                Close #5
                Unload Me
                Exit Sub
             End If
             '----- Valido GENS
             If Left(VDatos01, 4) = "GENS" Then
                '----- Obtengo Datos Generales
                VDatos_01 = Format(FechaSISTEMA, "yyyymmdd")    '------ Fecha de Movimiento
                VDatos_02 = Mid(VDatos01, 13, 60)               '------ Quien Entrega
                VDatos_03 = Mid(VDatos01, 73, 60)               '------ Observación
                VDatos_04 = Mid(VDatos01, 133, 4)               '------ No. Empresa
                VDatos_05 = Mid(VDatos01, 137, 4)               '------ No. Cliente
                VNoSalida = Mid(VDatos01, 141, 10)              '------ No. Salida Inventario
                '----- Genero número de movimiento siguiente en ENTRADAS
                VMovimiento = DameNumeroMovimientoSiguienteEntradas("E")
                '----- Inserto Registro de Datos Generales
                Sql = "INSERT INTO SICAEMovimientosInventarioGeneral(NoMovimiento, FechaMovimiento, TipoMovimiento, TipoSucursal, QuienRecibe, QuienEntrega, NoEmpresa, NoCliente, NoSucursal, NoSalidaInventario, Observacion, FechaAlta, FechaUM, NoNotaRemision, TipoSalida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuario, HoraMovimiento)" & _
                      "VALUES(" & VMovimiento & ", '" & VDatos_01 & "', 'E', 0, '" & VDatos_02 & "', ' ', " & Val(VDatos_04) & ", " & Val(VDatos_05) & ", 0, '" & Val(VNoSalida) & "', '" & VDatos_03 & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '0', 'INTERFASE', 'A', 0, '*', ' ', ' ', " & NoUsuarioGLOBAL & ", '" & DeterminaHoraServidor() & "')"
                SCONEXION.Execute (Sql)
             End If
             '----- Valido DETS
             If Left(VDatos01, 4) = "DETS" Then
                '----- Obtengo Datos Detalle
                'VDatos_06 = Mid(VDatos01, 5, 4)                  '------ No. Clasificación
                VDatos_06 = Val(Left(Clasificacion.Text, 3))      '------ No. Clasificación  (TOMO EL DEL COMBO BOX POR CAMBIO DE JORGE CORONADO SILOS HECHO EL 18 DE MAYO DEL 2009)
                VDatos_07 = Mid(VDatos01, 9, 4)                   '------ No. Sub Clasificación
                VDatos_08 = Mid(VDatos01, 13, 4)                  '------ No. Proveedor
                VDatos_09 = Mid(VDatos01, 17, 10)                 '------ No. Codigo
                VDatos_10 = Mid(VDatos01, 27, 8)                  '------ Cantidad
                VDatos_11 = Mid(VDatos01, 35, 15)                 '------ Costo
                VDatos_12 = Mid(VDatos01, 50, 15)                 '------ Precio
                VDatos_13 = Mid(VDatos01, 65, 4)                  '------ UnidadMedida
                VDatos_14 = Mid(VDatos01, 69, 15)                 '------ CantidadUM
                VDatos_15 = Mid(VDatos01, 84, 15)                 '------ Reorden
                VDatos_16 = Mid(VDatos01, 99, 30)                 '------ Valuador
                VDatos_17 = Mid(VDatos01, 129, 255)               '------ Descripcion
                '----- Inserto Registro de Datos Detalle
                Sql = "INSERT INTO SICAEMovimientosInventarioDetalle(NoMovimiento, TipoMovimiento, NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, Costo, Precio, NoProveedor) " & _
                      "VALUES(" & VMovimiento & ", 'E', " & Val(VDatos_06) & ", " & Val(VDatos_07) & ", " & Val(VDatos_09) & ", " & Val(VDatos_10) & ", " & Val(VDatos_11) & ", " & Val(VDatos_12) & ", " & Val(VDatos_08) & ")"
                SCONEXION.Execute (Sql)
                '----- Afecto Inventario Producto por Producto
                AfectaInventarioProducto Val(VDatos_06), Val(VDatos_07), Trim(VDatos_09), "+", Val(VDatos_10)
                '----- Inserto Producto en el Catálogo de Productos
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(VDatos_06) & " AND " & _
                                                                 "NoSubClasificacion = " & Val(VDatos_07) & " AND " & _
                                                                 "NoCodigo = " & VDatos_09
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   '----- Inserto Producto
                   Sql = "INSERT INTO SICAECatalogoProductos(NoClasificacion, NoSubClasificacion, NoCodigo, Descripcion, UnidadMedida, CantidadUM, Costo, Precio, Reorden, FechaAlta, FechaUM, CodigoBarra, NoProveedor, Valuador) " & _
                         "VALUES(" & Val(VDatos_06) & ", " & Val(VDatos_07) & ", " & Val(VDatos_09) & ", '" & Trim(VDatos_17) & "', " & Val(VDatos_13) & ", " & _
                         Val(VDatos_14) & ", " & Val(VDatos_11) & ", " & Val(VDatos_12) & ", " & Val(VDatos_11) & ", '" & _
                         Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(VDatos_09) & ", " & Val(VDatos_08) & ", '" & Trim(VDatos_16) & "')"
                   SCONEXION.Execute (Sql)
                End If
             End If
             '----- Valido FIN ARCHIVO
             If Left(VDatos01, 11) = "FIN ARCHIVO" Then
                SWLectura = True
             End If
       Wend
       Close #5
       '----- Inutilizo Archivo de Salida de Inventario
       Open Trim(Campo(0).Text) + "TEMP" For Output As #6
       '----- Inutilizo Archivo de Salida de Inventario
       Open Trim(Campo(0).Text) For Input As #5
       SWLectura = False
       While SWLectura = False
             '----- Leo Línea por Línea
             Input #5, VDatos01
             '----- Valido GENS
             If Left(VDatos01, 4) = "GENS" Then
                Print #6, "TER" & VDatos01
             Else
                Print #6, VDatos01
             End If
             '----- Valido FIN ARCHIVO
             If Left(VDatos01, 11) = "FIN ARCHIVO" Then
                SWLectura = True
             End If
       Wend
       Close #5
       Close #6
       '----- Elimino Archivo Original
       Kill Trim(Campo(0).Text)
       '----- Renombro Archivo Modificado
       Name Trim(Campo(0).Text) + "TEMP" As Trim(Campo(0).Text)
       '----- Termino de Importación de Entradas a Inventario
       Mensaje "Importación de Entradas a Inventario TERMINADA con EXITO" & Salto & "El Número de Movimiento de Entrada asignado es: " & VMovimiento
    End If
    '----- Establezco Controles
    Clasificacion.Enabled = True
    Campo(0).Enabled = True
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1 '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub CargoClasificaciones()
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Clasificacion.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Clasificacion.AddItem Format(D0!NoClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Clasificacion.ListIndex = 0
    End If
End Sub

