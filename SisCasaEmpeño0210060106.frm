VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MEReportesCatalogoProductos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Reportes: Catálogos: Productos"
   ClientHeight    =   3195
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8430
   Icon            =   "SisCasaEmpeño0210060106.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   8430
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1755
      Left            =   60
      TabIndex        =   7
      Top             =   900
      Width           =   8295
      Begin VB.OptionButton Orden 
         Caption         =   "Por Descripción"
         Height          =   195
         Index           =   1
         Left            =   2760
         TabIndex        =   4
         Top             =   1380
         Width           =   1635
      End
      Begin VB.OptionButton Orden 
         Caption         =   "Por Código"
         Height          =   195
         Index           =   0
         Left            =   1500
         TabIndex        =   3
         Top             =   1380
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   1
         Top             =   600
         Width           =   6675
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   2
         Left            =   1500
         TabIndex        =   2
         Top             =   960
         Width           =   6675
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   0
         Top             =   240
         Width           =   6675
      End
      Begin VB.Label Label2 
         Caption         =   "Orden Reporte:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   1380
         Width           =   1215
      End
      Begin VB.Label Label8 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   660
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label Label1 
         Caption         =   "Proveedor:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   300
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
      TabIndex        =   6
      Top             =   2760
      Width           =   8295
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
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
      Top             =   3360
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
            Picture         =   "SisCasaEmpeño0210060106.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210060106.frx":2EC6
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
Attribute VB_Name = "MEReportesCatalogoProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEReportesCatalogoProductos
'   ARCHIVO     : SisCasaEmpeño0210060106.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: REPORTES: CATALOGOS: PRODUCTOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Datos_Click(Index As Integer)
    If Index = 1 Then
       CargoSubClasificaciones
    End If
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
    End If
End Sub
Private Sub Form_Load()
    Screen.MousePointer = 11
    '----- Cargo Proveedores
    CargoProveedores
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Cargo Sub Clasificaciones
    CargoSubClasificaciones
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Frame1.Enabled = False
    '----- Construyo selección de Filtros
    Sql1 = "": Sql2 = "": Sql3 = "": Sql4 = "": Sql5 = ""
    If Datos(0).Text <> "TODOS" Or Datos(1).Text <> "TODAS" Or Datos(2).Text <> "TODAS" Then
       Sql4 = " WHERE "
    End If
    If Datos(0).Text <> "TODOS" Then
       Sql1 = " NoProveedor = " & Val(Left(Datos(0).Text, 3))
    End If
    If Datos(1).Text <> "TODAS" Then
       If Vacio(Sql1) = "S" Then
          Sql2 = " NoClasificacion = " & Val(Left(Datos(1).Text, 3))
       Else
          Sql2 = " AND NoClasificacion = " & Val(Left(Datos(1).Text, 3))
       End If
    End If
    If Datos(2).Text <> "TODAS" Then
       If Vacio(Sql1) = "S" And Vacio(Sql2) = "S" Then
          Sql3 = " NoSubClasificacion = " & Val(Left(Datos(2).Text, 3))
       Else
          Sql3 = " AND NoSubClasificacion = " & Val(Left(Datos(2).Text, 3))
       End If
    End If
    Sql5 = Sql4 + Sql1 + Sql2 + Sql3
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM CatalogoProductosBUFFER")
    '----- Selecciono Datos de Clasificaciones
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoProductos " & Sql5 & " ORDER BY NoProveedor, NoClasificacion, NoSubClasificacion, NoCodigo"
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
           UpdateStatus NARANJA, "PRODUCTOS   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
           '----- Inserto Datos en Buffer
           Sql = "INSERT INTO CatalogoProductosBUFFER(NoClasificacion, NombreClasificacion, NoSubClasificacion, NombreSubClasificacion, NoProveedor, NombreProveedor, NoCodigo, Descripcion, UnidadMedida, NombreUnidadMedida, Costo, Precio, CodigoBarra) " & _
                 "VALUES(" & D1!NoClasificacion & ", '" & DameDescripcionClasificacion(D1!NoClasificacion) & "', " & D1!NoSubClasificacion & ", '" & DameDescripcionSubClasificacion(D1!NoClasificacion, D1!NoSubClasificacion) & "', " & D1!NoProveedor & ", '" & DameNombreProveedor(D1!NoProveedor) & "', " & _
                 D1!NoCodigo & ", '" & D1!Descripcion & "', " & D1!UnidadMedida & ", '" & DameDescripcionUnidadMedida(D1!UnidadMedida) & "', " & D1!Costo & ", " & D1!Precio & ", '" & D1!CodigoBarra & "')"
           SBUFFER.Execute (Sql)
           '----- Siguiente Registro
           D1.MoveNext
       Next I
       Avance.Cls
    End If
    D1.Close
    '----- Verifico que haya datos en el Reporte
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM CatalogoProductosBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       '----- Restablezco Controles
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Frame1.Enabled = True
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Exit Sub
    End If
    D2.Close
    Screen.MousePointer = 0
    '----- Impresión del Catálogo de Productos
    SCROrden = 0
    If Orden(0).Value = True Then
       SCRParametro = "NoCodigo"
    Else
       SCRParametro = "Descripcion"
    End If
    VCRParametros = 10
    VCRReporte = "Sicae0210060106.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = TituloElectronicosGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = "E L E C T R O N I C O S"
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "CATALOGO DE PRODUCTOS"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Proveedor": CRParametros(8) = Datos(0).Text
    TCRParametros(9) = "Clasificacion": CRParametros(9) = Datos(1).Text
    TCRParametros(10) = "SubClasificacion": CRParametros(10) = Datos(2).Text
    '--- -- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: CATALOGO DE PRODUCTOS"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Frame1.Enabled = True
    Datos(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Orden_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       Sendkeys "{Tab}"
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
Private Sub CargoProveedores()
    '----- Se Cargan todos los Proveedores
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoProveedores ORDER BY NombreProveedor"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Datos(0).Clear
       Datos(0).AddItem "TODOS"
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(0).AddItem Format(D0!NoProveedor, "000") + ": " + Trim(D0!NombreProveedor)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(0).ListIndex = 0
    End If
End Sub
Private Sub CargoClasificaciones()
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Datos(1).Clear
       Datos(1).AddItem "TODAS"
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(1).AddItem Format(D0!NoClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(1).ListIndex = 0
    End If
End Sub
Private Sub CargoSubClasificaciones()
    '----- Se Cargan todas las Sub Clasificaciones
    If Datos(1).Text = "TODAS" Then
       Datos(2).Clear
       Datos(2).AddItem "TODAS"
       Datos(2).ListIndex = 0
    Else
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Datos(1).Text, 3)) & " " & _
                                                           "ORDER BY Descripcion"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          Datos(2).Clear
          Datos(2).AddItem "TODAS"
          While Not D0.EOF
                '----- Cargo la Descripción
                Datos(2).AddItem Format(D0!NoSubClasificacion, "000") + ": " + Trim(D0!Descripcion)
                '----- Siguiente Registro
                D0.MoveNext
          Wend
          Datos(2).ListIndex = 0
       End If
    End If
End Sub

