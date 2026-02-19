VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MJCatalogosCotizacionVenta 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Catálogos: Cotización de Ventas de Joyería"
   ClientHeight    =   7950
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9285
   Icon            =   "SisCasaEmpeño02090303.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7950
   ScaleWidth      =   9285
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Clasificacion 
      Height          =   315
      Left            =   5580
      TabIndex        =   7
      Top             =   7200
      Width           =   2535
   End
   Begin VB.ComboBox CategoriaJoyeria 
      Height          =   315
      Left            =   1380
      TabIndex        =   2
      Top             =   7200
      Width           =   2895
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1380
      TabIndex        =   1
      Top             =   7560
      Width           =   1575
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   660
      Top             =   8100
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Data1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "SisCasaEmpeño02090303.frx":030A
      Height          =   6075
      Left            =   60
      TabIndex        =   0
      Top             =   960
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   10716
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "NombreCategoriaJoyeria"
         Caption         =   "Categoria"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "NombreClasificacion"
         Caption         =   "Clasificación"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "Importe"
         Caption         =   "Importe"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   2
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         ScrollBars      =   2
         AllowRowSizing  =   0   'False
         Locked          =   -1  'True
         BeginProperty Column00 
            Locked          =   -1  'True
            ColumnWidth     =   4199.811
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   2684.977
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1604.976
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   1588
      ButtonWidth     =   2672
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F1 Alta"
            Object.ToolTipText     =   "Alta"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F2 Baja"
            Object.ToolTipText     =   "Baja"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F3 Cambio"
            Object.ToolTipText     =   "Cambio"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F9 Salir          "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   8040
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
            Picture         =   "SisCasaEmpeño02090303.frx":031E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":0BF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":0F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":122C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":1546
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":1860
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":1B7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":1E94
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":21AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":2A88
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":2EDA
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":31F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02090303.frx":3646
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      Caption         =   "Clasificación:"
      Height          =   195
      Left            =   4500
      TabIndex        =   8
      Top             =   7260
      Width           =   1935
   End
   Begin VB.Label Label6 
      Caption         =   "No. Categoría:"
      Height          =   195
      Left            =   120
      TabIndex        =   6
      Top             =   7260
      Width           =   1935
   End
   Begin VB.Label Label4 
      Caption         =   "Importe:"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   7620
      Width           =   1935
   End
   Begin VB.Label Estatus 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6540
      TabIndex        =   4
      Top             =   7620
      Width           =   1515
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Alta 
         Caption         =   "Alta"
         Shortcut        =   {F1}
      End
      Begin VB.Menu Mnu_Opciones_Baja 
         Caption         =   "Baja"
         Shortcut        =   {F2}
      End
      Begin VB.Menu Mnu_Opciones_Cambio 
         Caption         =   "Cambio"
         Shortcut        =   {F3}
      End
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Cancelar 
         Caption         =   "Cancelar"
         Shortcut        =   {F7}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MJCatalogosCotizacionVenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJCatalogosCotizacionVenta
'   ARCHIVO     : SisCasaEmpeño02090303.frm
'   FUNCION     : OPCIONES: JOYERIA: CATALOGOS: COTIZACION DE VENTAS DE JOYERIA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim KeyFind01 As Integer
Dim KeyFind02 As Integer
Dim SwBuscar As Integer
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       CategoriaJoyeria.Text = IIf(IsNull(Data1.Recordset!NoCategoriaJoyeria), "", DameNombreCategoriaJoyeria(Data1.Recordset!NoCategoriaJoyeria))
       Clasificacion.Text = IIf(IsNull(Data1.Recordset!NoClasificacion), "", DameNombreClasificacionJoyeria(Data1.Recordset!NoClasificacion))
       Campo(0).Text = IIf(IsNull(Data1.Recordset!Importe), 0, Format(Data1.Recordset!Importe, "$##,##0.00"))
    Else
       Inicializa
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Campo(0).Enabled = False
    CategoriaJoyeria.Enabled = False
    Clasificacion.Enabled = False
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Campo(0).Enabled = True
    CategoriaJoyeria.Enabled = True
    Clasificacion.Enabled = True
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    Campo(0).Text = ""
    CategoriaJoyeria.ListIndex = 0
    If Vacio(Clasificacion.Text) = "N" Then Clasificacion.ListIndex = 0
End Sub
Private Sub Inicio()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = True
    Toolbar1.Buttons(2).Visible = True
    Toolbar1.Buttons(3).Visible = True
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = True
    Mnu_Opciones_Alta.Visible = True
    Mnu_Opciones_Baja.Visible = True
    Mnu_Opciones_Cambio.Visible = True
    Mnu_Opciones_Confirmar.Visible = False
    Mnu_Opciones_Cancelar.Visible = False
    Mnu_Opciones_Salir.Visible = True
End Sub
Private Sub CambiaIconos()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = False
    Toolbar1.Buttons(2).Visible = False
    Toolbar1.Buttons(3).Visible = False
    Toolbar1.Buttons(4).Visible = True
    Toolbar1.Buttons(5).Visible = True
    Toolbar1.Buttons(6).Visible = True
    Mnu_Opciones_Alta.Visible = False
    Mnu_Opciones_Baja.Visible = False
    Mnu_Opciones_Cambio.Visible = False
    Mnu_Opciones_Confirmar.Visible = True
    Mnu_Opciones_Cancelar.Visible = True
    Mnu_Opciones_Salir.Visible = True
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 0 Then
       Campo(0).Text = Format(Campo(0).Text, "#####0.00")
    End If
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
    If Index = 0 Then
       Campo(0).Text = Format(Campo(0).Text, "$##,##0.00")
    End If
End Sub
Private Sub CategoriaJoyeria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub CategoriaJoyeria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
       '----- Valido que no exista la Categoría y la Clasificación
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECotizacionJoyeria WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "NoCategoriaJoyeria = " & DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text) & " AND " & _
                                                        "NoClasificacion = " & DameNumeroClasificacionJoyeria(Clasificacion.Text)
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          MensajeError "Categoría y Clasificación de Ventas YA Existen"
          CategoriaJoyeria.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If SwBuscar = 0 Then
       LlenaCampos
    End If
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Usuarios Capturados
    If Vacio(Clasificacion.Text) = "S" Then
       Mensaje "NO puede haber Cotización de Joyería si no existe al menos" & Salto & _
               "una Clasificación dada de alta en el Catálogo"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaCampos
    SwGraba = 0
    SwBuscar = 0
    Estatus.Caption = ""
    '----- Cargo Categorías y Clasificaciones
    CargoCategoriasClasificaciones
    '----- Inicializo Valores
    Inicializa
    '----- Lleno Tabla de Cotización de Ventas
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT SICAECotizacionJoyeria.NoSucursal, SICAECotizacionJoyeria.NoCategoriaJoyeria, SICAECatalogoCategoriasJoyeria.NombreCategoriaJoyeria, SICAECotizacionJoyeria.NoClasificacion, SICAECatalogoClasificacionesJoyeria.NombreClasificacion, SICAECotizacionJoyeria.Importe " & _
             "FROM (SICAECotizacionJoyeria " & _
             "INNER JOIN SICAECatalogoCategoriasJoyeria ON SICAECotizacionJoyeria.NoCategoriaJoyeria = SICAECatalogoCategoriasJoyeria.NoCategoriaJoyeria) " & _
             "INNER JOIN SICAECatalogoClasificacionesJoyeria ON SICAECotizacionJoyeria.NoClasificacion = SICAECatalogoClasificacionesJoyeria.NoClasificacion"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 12
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '----- Valido si hay Movimientos pendientes antes de salir
    If SwGraba <> 0 Then
       If Siono("Existe un Movimiento Pendiente" & Salto & "Desea Cancelarlo ? ") = False Then
          Cancel = True
       End If
    End If
End Sub
Private Sub Mnu_Opciones_Alta_Click()
    '----- Alta de Cotización de Ventas
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GRIS
    CategoriaJoyeria.SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Cotización de Ventas
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay CATEGORIAS DE VENTAS COTIZADAS dadas de Alta"
       Exit Sub
    End If
    CambiaIconos
    DataGrid1.Enabled = False
    KeyFind01 = DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text)
    KeyFind02 = DameNumeroClasificacionJoyeria(Clasificacion.Text)
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = NARANJA
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    If Siono("Desea Continuar con la BAJA ? ") = True Then
       '----- Se realiza Baja Física
       Sql = "DELETE FROM SICAECotizacionJoyeria WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                      "NoCategoriaJoyeria = " & DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text) & " AND " & _
                                                      "NoClasificacion = " & DameNumeroClasificacionJoyeria(Clasificacion.Text)
       SCONEXION.Execute (Sql)
       SwGraba = 0
    End If
    Mnu_Principal(1).Enabled = True
    '----- Se retornan condiciones anteriores
    Refresca
    '----- Regreso Cambio
    If SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCategoriaJoyeria = " & KeyFind01
       Data1.Recordset.Find "NoClasificacion = " & KeyFind02
    End If
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.SetFocus
End Sub
Private Sub Mnu_Opciones_Cambio_Click()
    '----- Cambio de Cotizaciones de Joyería
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay CATEGORIAS DE VENTAS COTIZADAS dadas de Alta"
       Exit Sub
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    KeyFind01 = DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text)
    KeyFind02 = DameNumeroClasificacionJoyeria(Clasificacion.Text)
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLACK
    CategoriaJoyeria.Enabled = False
    Clasificacion.Enabled = False
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Movimiento
    DesactivaCampos
    Inicio
    Refresca
    '----- Regreso Cambio
    If SwGraba = 3 Or SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCategoriaJoyeria = " & KeyFind01
       Data1.Recordset.Find "NoClasificacion = " & KeyFind02
    End If
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Valido que no exista la Categoría y la Clasificación
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECotizacionJoyeria WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "NoCategoriaJoyeria = " & DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text) & " AND " & _
                                                                 "NoClasificacion = " & DameNumeroClasificacionJoyeria(Clasificacion.Text)
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   MensajeError "Categoría y Clasificación de Ventas YA Existen"
                   CategoriaJoyeria.SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Grabo Datos
                   KeyFind01 = DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text)
                   KeyFind02 = DameNumeroClasificacionJoyeria(Clasificacion.Text)
                   Sql = "INSERT INTO SICAECotizacionJoyeria(NoSucursal, NoCategoriaJoyeria, NoClasificacion, Importe, FechaAlta)" & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text) & ", " & DameNumeroClasificacionJoyeria(Clasificacion.Text) & ", " & Val(StripString(Campo(0).Text)) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                   SCONEXION.Execute (Sql)
                Else
                   CategoriaJoyeria.SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Actualizo Datos
                   Sql = "UPDATE SICAECotizacionJoyeria SET Importe = " & Val(StripString(Campo(0).Text)) & " " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCategoriaJoyeria = " & DameNumeroCategoriaJoyeria(CategoriaJoyeria.Text) & " AND " & _
                                                             "NoClasificacion = " & DameNumeroClasificacionJoyeria(Clasificacion.Text)
                   SCONEXION.Execute (Sql)
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
    End Select
    '----- Se Refresca Query
    Refresca
    '----- Regreso Cambio
    If SwGraba = 1 Or SwGraba = 3 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCategoriaJoyeria = " & KeyFind01
       Data1.Recordset.Find "NoClasificacion = " & KeyFind02
    End If
    SwBuscar = 0
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Alta
                Mnu_Opciones_Alta_Click
           Case Is = 2  '----- Baja
                Mnu_Opciones_Baja_Click
           Case Is = 3  '----- Cambio
                Mnu_Opciones_Cambio_Click
           Case Is = 4  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 5  '----- Cancelar
                Mnu_Opciones_Cancelar_Click
           Case Is = 6 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Refresca()
    '----- Refresca el Data Recordset del Catálogo
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub CargoCategoriasClasificaciones()
    '----- Cargo Categorías de Joyería
    Sql = "SELECT * FROM SICAECatalogoCategoriasJoyeria ORDER BY NombreCategoriaJoyeria"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       CategoriaJoyeria.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             CategoriaJoyeria.AddItem Trim(D1!NombreCategoriaJoyeria)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       CategoriaJoyeria.ListIndex = 0
    End If
    '----- Cargo Clasificaciones de Joyería
    Sql = "SELECT * FROM SICAECatalogoClasificacionesJoyeria ORDER BY NombreClasificacion"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Clasificacion.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             Clasificacion.AddItem Trim(D1!NombreClasificacion)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Clasificacion.ListIndex = 0
    End If
End Sub
