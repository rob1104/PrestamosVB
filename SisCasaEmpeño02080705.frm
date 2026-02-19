VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MECatalogosProductos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Opciones: Catálogos: Productos"
   ClientHeight    =   7980
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9885
   Icon            =   "SisCasaEmpeño02080705.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7980
   ScaleWidth      =   9885
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   7
      Left            =   1200
      TabIndex        =   17
      Top             =   7560
      Width           =   8535
   End
   Begin VB.ComboBox Proveedor 
      Height          =   315
      Left            =   1200
      TabIndex        =   16
      Top             =   7200
      Width           =   8535
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   6
      Left            =   4200
      TabIndex        =   9
      Top             =   5280
      Width           =   1875
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   5
      Left            =   5580
      TabIndex        =   15
      Top             =   6840
      Width           =   1215
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   4
      Left            =   3360
      TabIndex        =   14
      Top             =   6840
      Width           =   1395
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   3
      Left            =   1200
      TabIndex        =   13
      Top             =   6840
      Width           =   1455
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   2
      Left            =   6000
      TabIndex        =   12
      Top             =   6480
      Width           =   795
   End
   Begin VB.ComboBox UnidadMedida 
      Height          =   315
      Left            =   1200
      TabIndex        =   11
      Top             =   6480
      Width           =   3915
   End
   Begin VB.Frame Frame1 
      Height          =   1155
      Left            =   60
      TabIndex        =   25
      Top             =   900
      Width           =   9735
      Begin VB.CommandButton Ver 
         Caption         =   "&Ver"
         Height          =   795
         Left            =   8040
         Picture         =   "SisCasaEmpeño02080705.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Ver Productos"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton Otro 
         Caption         =   "&Cambiar"
         Height          =   795
         Left            =   8820
         Picture         =   "SisCasaEmpeño02080705.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Cambiar de Clasificación y Sub Clasificación"
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   1
         Top             =   660
         Width           =   5715
      End
      Begin VB.ComboBox Datos 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   0
         Top             =   300
         Width           =   6375
      End
      Begin VB.Label DSCC 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   315
         Left            =   7320
         TabIndex        =   35
         Top             =   660
         Width           =   555
      End
      Begin VB.Label Label3 
         Caption         =   "Sub Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   27
         Top             =   720
         Width           =   1755
      End
      Begin VB.Label Label8 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   26
         Top             =   360
         Width           =   1635
      End
   End
   Begin VB.TextBox Buscar 
      Height          =   315
      Left            =   720
      TabIndex        =   4
      Top             =   2160
      Width           =   9075
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   0
      Left            =   1200
      TabIndex        =   8
      Top             =   5280
      Width           =   1695
   End
   Begin VB.TextBox Campo 
      Height          =   795
      Index           =   1
      Left            =   1200
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   10
      Top             =   5640
      Width           =   8535
   End
   Begin VB.Frame Orden 
      BorderStyle     =   0  'None
      Height          =   1395
      Left            =   8100
      TabIndex        =   19
      Top             =   2520
      Width           =   1935
      Begin VB.OptionButton OAlfabetico 
         Caption         =   "Alfabético"
         Height          =   195
         Left            =   360
         TabIndex        =   7
         Top             =   840
         Width           =   1035
      End
      Begin VB.OptionButton ONumerico 
         Caption         =   "Código"
         Height          =   195
         Left            =   360
         TabIndex        =   6
         Top             =   540
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Orden del Catálogo"
         Height          =   195
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   1515
      End
      Begin VB.Shape Shape1 
         Height          =   1215
         Left            =   0
         Top             =   60
         Width           =   1695
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   780
      Top             =   9300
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
      Bindings        =   "SisCasaEmpeño02080705.frx":091E
      Height          =   2595
      Left            =   60
      TabIndex        =   5
      Top             =   2580
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   4577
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "NoCodigo"
         Caption         =   "No."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "000000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "Descripcion"
         Caption         =   "Descripción"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         ScrollBars      =   2
         AllowRowSizing  =   0   'False
         Locked          =   -1  'True
         BeginProperty Column00 
            Locked          =   -1  'True
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   5820.095
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   9885
      _ExtentX        =   17436
      _ExtentY        =   1588
      ButtonWidth     =   2593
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
            ImageIndex      =   10
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F9 Salir         "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   12
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   9240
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
            Picture         =   "SisCasaEmpeño02080705.frx":0932
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":120C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":1526
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":1840
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":1B5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":1E74
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":218E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":24A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":27C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":309C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":34EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080705.frx":3808
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label14 
      Caption         =   "Valuador:"
      Height          =   195
      Left            =   120
      TabIndex        =   36
      Top             =   7620
      Width           =   1515
   End
   Begin VB.Label Label13 
      Caption         =   "Proveedor:"
      Height          =   195
      Left            =   120
      TabIndex        =   34
      Top             =   7260
      Width           =   1515
   End
   Begin VB.Label Label12 
      Caption         =   "Código Barras:"
      Height          =   195
      Left            =   3060
      TabIndex        =   33
      Top             =   5340
      Width           =   1515
   End
   Begin VB.Label Label11 
      Caption         =   "Reorden:"
      Height          =   195
      Left            =   4860
      TabIndex        =   32
      Top             =   6900
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Precio:"
      Height          =   195
      Left            =   2820
      TabIndex        =   31
      Top             =   6900
      Width           =   1635
   End
   Begin VB.Label Label9 
      Caption         =   "Costo:"
      Height          =   195
      Left            =   120
      TabIndex        =   30
      Top             =   6900
      Width           =   1635
   End
   Begin VB.Label Label7 
      Caption         =   "Cantidad:"
      Height          =   195
      Left            =   5220
      TabIndex        =   29
      Top             =   6540
      Width           =   1335
   End
   Begin VB.Label Label6 
      Caption         =   "Uni. Medida: "
      Height          =   195
      Left            =   120
      TabIndex        =   28
      Top             =   6540
      Width           =   1515
   End
   Begin VB.Label Label2 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   120
      TabIndex        =   24
      Top             =   2220
      Width           =   2115
   End
   Begin VB.Label Label4 
      Caption         =   "No. Código:"
      Height          =   195
      Left            =   120
      TabIndex        =   22
      Top             =   5340
      Width           =   1635
   End
   Begin VB.Label Label5 
      Caption         =   "Descripción:"
      Height          =   195
      Left            =   120
      TabIndex        =   21
      Top             =   5700
      Width           =   2115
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
      Left            =   8160
      TabIndex        =   20
      Top             =   4860
      Width           =   1575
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
Attribute VB_Name = "MECatalogosProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECatalogosProductos
'   ARCHIVO     : SisCasaEmpeño02080705.frm
'   FUNCION     : CATALOGOS: PRODUCTOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 28-ENE-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim KeyFind As String
Dim SwBuscar As Integer
Dim SwInicio As Integer
Dim SwERROR As Integer
Dim SwCambio As Boolean
Dim CostoANTERIOR As Double
Dim PrecioANTERIOR As Double
Dim ProveedorANTERIOR As Integer
Dim VBajas As Long
Dim DSCCorta As String
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data1.Recordset!NoCodigo), "0", Trim(Data1.Recordset!NoCodigo))
       Campo(1).Text = IIf(IsNull(Data1.Recordset!Descripcion), "", Trim(Data1.Recordset!Descripcion))
       Campo(2).Text = IIf(IsNull(Data1.Recordset!CantidadUM), 0, Data1.Recordset!CantidadUM)
       Campo(3).Text = IIf(IsNull(Data1.Recordset!Costo), 0, Data1.Recordset!Costo)
       Campo(4).Text = IIf(IsNull(Data1.Recordset!Precio), 0, Data1.Recordset!Precio)
       Campo(5).Text = IIf(IsNull(Data1.Recordset!Reorden), 0, Data1.Recordset!Reorden)
       Campo(6).Text = IIf(IsNull(Data1.Recordset!CodigoBarra), "", Trim(Data1.Recordset!CodigoBarra))
       Campo(7).Text = IIf(IsNull(Data1.Recordset!Valuador), "", Trim(Data1.Recordset!Valuador))
       UnidadMedida.Text = IIf(IsNull(Data1.Recordset!UnidadMedida), "", Format(Data1.Recordset!UnidadMedida, "00" & ": " & DameDescripcionUnidadMedida(Data1.Recordset!UnidadMedida)))
       Proveedor.Text = IIf(IsNull(Data1.Recordset!NoProveedor), "", Format(Data1.Recordset!NoProveedor, "000" & ": " & DameNombreProveedor(Data1.Recordset!NoProveedor)))
       DoEvents
    Else
       Inicializa
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Orden.Enabled = True
    Buscar.Enabled = True
    For I = 0 To 7
        Campo(I).Enabled = False
    Next I
    UnidadMedida.Enabled = False
    Proveedor.Enabled = False
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Orden.Enabled = False
    Buscar.Enabled = False
    For I = 0 To 7
        Campo(I).Enabled = True
    Next I
    UnidadMedida.Enabled = True
    Proveedor.Enabled = True
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    For I = 0 To 7
        Campo(I).Text = ""
    Next I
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
Private Sub DesactivaIconos()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = False
    Toolbar1.Buttons(2).Visible = False
    Toolbar1.Buttons(3).Visible = False
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = True
    Mnu_Opciones_Alta.Visible = False
    Mnu_Opciones_Baja.Visible = False
    Mnu_Opciones_Cambio.Visible = False
    Mnu_Opciones_Confirmar.Visible = False
    Mnu_Opciones_Cancelar.Visible = False
    Mnu_Opciones_Salir.Visible = True
    Otro.Enabled = False
    Buscar.Enabled = False
    DataGrid1.Enabled = False
    Orden.Enabled = False
    For I = 0 To 7
        Campo(I).Enabled = False
    Next I
    UnidadMedida.Enabled = False
    Proveedor.Enabled = False
End Sub
Private Sub Buscar_Change()
    If Vacio(Buscar.Text) = "S" Then Exit Sub
    If Datavacio(Data1.Recordset, "") = True Then Exit Sub
    SwBuscar = 1
    Data1.Recordset.MoveFirst
    If OAlfabetico.Value = True Then
       '----- Búsqueda Alfabética
       Data1.Recordset.Find "Descripcion Like '" & Buscar.Text & "*'"
    Else
       '----- Búsqueda Numérica
       Data1.Recordset.Find "NoCodigo Like '" & Buscar.Text & "*'"
    End If
    SwBuscar = 0
    If Data1.Recordset.EOF = True Then
       Mensaje "Dato NO Encontrado en el Catálogo"
       Data1.Recordset.MoveFirst
       Buscar.BackColor = YELLOW
       Buscar.SelStart = 0
       Buscar.SelLength = Len(Buscar.Text)
       ValorFirst = Buscar.Text
    End If
    LlenaCampos
End Sub
Private Sub Buscar_GotFocus()
    Buscar.BackColor = YELLOW
    Buscar.SelStart = 0
    Buscar.SelLength = Len(Buscar.Text)
    ValorFirst = Buscar.Text
End Sub
Private Sub Buscar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Buscar.Text = ValorFirst
    End If
End Sub
Private Sub Buscar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       LlenaCampos
       DataGrid1.SetFocus
    End If
    If OAlfabetico.Value = True Then
       '----- Búsqueda Alfabética
       KeyAscii = SetKey(KeyAscii, "1")
    Else
       '----- Búsqueda Numérica
       KeyAscii = SetKey(KeyAscii, "1")
    End If
End Sub
Private Sub Buscar_LostFocus()
    Buscar.BackColor = WHITE
End Sub
Private Sub Campo_GotFocus(Index As Integer)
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
       If Index = 0 Then
          '----- Valido Campo NO vacio
          If Vacio(Campo(0).Text) = "S" Then Exit Sub
          '----- Valido longitud de Código
          If Len(Trim(Campo(0).Text)) <> 10 Then
             MensajeError "Longitud del Código de Producto Inválida"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido que no exista el Código de Producto
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                           "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " AND " & _
                                                           "NoCodigo = '" & Campo(0).Text & "'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             MensajeError "Código de Producto YA existente"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido Descripción CORTA de la Sub Clasificación
          If ValidaDescripcionCorta(DSCCorta, Campo(0).Text) = False Then
             MensajeError "Descripción CORTA de la Sub Clasificación MAL CAPTURADA en el Código de Producto"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Copio Código a Código de Barras
          Campo(6).Text = Campo(0).Text
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index = 0 Then
       If Vacio(Campo(0).Text) = "N" Then
          '----- Valido Descripción CORTA de la Sub Clasificación
          If ValidaDescripcionCorta(DSCCorta, Campo(0).Text) = False Then
             MensajeError "Descripción CORTA de la Sub Clasificación MAL CAPTURADA en el Código de Producto"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Copio Código a Código de Barras
          Campo(6).Text = Campo(0).Text
       End If
    End If
    If Index = 3 Then
       If Vacio(Campo(4).Text) = "S" Then
          Campo(4).Text = Campo(3).Text
       End If
    End If
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Buscar.SetFocus
    End If
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If SwBuscar = 0 Then
       LlenaCampos
    End If
End Sub
Private Sub Datos_Click(Index As Integer)
    If Index = 0 Then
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
    If KeyAscii = 13 And Index = 0 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
       Ver.SetFocus
    End If
End Sub
Private Sub Form_Activate()
    If SwInicio = 1 Then
       '----- Verifico si falta algun Catálogo
       Select Case SwERROR
              Case Is = 1
                   MensajeError "NO puede haber Captura de Productos porque no hay Clasificaciones dadas de Alta"
                   Unload Me
              Case Is = 2
                   MensajeError "NO puede haber Captura de Productos porque no hay Sub Clasificaciones dadas de Alta"
                   Unload Me
              Case Is = 3
                   MensajeError "NO puede haber Captura de Productos porque no hay Unidades de Medida dadas de Alta"
                   Unload Me
              Case Is = 4
                   MensajeError "NO puede haber Captura de Productos porque no hay Proveedores dados de Alta"
                   Unload Me
       End Select
       '----- Inicializo Campos
       Inicializa
       SwInicio = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaIconos
    SwGraba = 0
    SwBuscar = 0
    SwInicio = 1
    Estatus.Caption = ""
    SwERROR = 0
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Cargo Sub Clasificaciones
    CargoSubClasificaciones
    '----- Cargo Unidades de Medida
    CargoUnidadesMedida
    '----- Cargo Proveedores
    CargoProveedores
    If SwERROR <> 0 Then
       Exit Sub
    End If
    '----- Lleno Tabla de Productos Vacia
    Set D1 = New ADODB.Recordset
    SqlNUL = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = 0 AND " & _
                                                      "NoSubClasificacion = 0 AND " & _
                                                      "NoCodigo = '*' " & _
                                                      "ORDER BY NoCodigo"
    D1.Open SqlNUL, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Buscar.MaxLength = 60
    Campo(0).MaxLength = 10
    Campo(1).MaxLength = 255
    Campo(2).MaxLength = 6
    Campo(3).MaxLength = 12
    Campo(4).MaxLength = 12
    Campo(5).MaxLength = 6
    Campo(6).MaxLength = 13
    Campo(7).MaxLength = 30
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
    '----- Alta de Productos
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GREENAGUA
    UnidadMedida.ListIndex = 0
    Proveedor.ListIndex = 0
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Productos
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay PRODUCTOS dados de Alta"
       Exit Sub
    End If
    '----- Valido Cuantos Movimientos de Inventario existen con el Producto
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Count(NoCodigo) AS Cuantos FROM SICAEMovimientosInventarioDetalle WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                                                         "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " AND " & _
                                                                                         "NoCodigo = '" & Campo(0).Text & "'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VBajas = IIf(IsNull(D1!Cuantos), 0, D1!Cuantos)
       If VBajas > 0 Then
          MensajeError "Este Código de Producto Tiene " & VBajas & " Relaciones con Movimientos de Inventario, Baja NO Procede"
          Buscar.Text = ""
          Buscar.SetFocus
          Exit Sub
       End If
    End If
    CambiaIconos
    DataGrid1.Enabled = False
    Orden.Enabled = False
    KeyFind = Campo(0).Text
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = RED
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    If Siono("Desea Continuar con la BAJA ? ") = True Then
       '----- Se realiza Baja Física en Productos
       SCONEXION.Execute ("DELETE FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " AND NoCodigo = '" & Campo(0).Text & "'")
       SwGraba = 0
    End If
    Mnu_Principal(1).Enabled = True
    '----- Se retornan condiciones anteriores
    Refresca
    '----- Regreso Cambio
    If SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCodigo = '" & KeyFind & "'"
    End If
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Cambio_Click()
    '----- Cambio de Productos
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay PRODUCTOS dados de Alta"
       Exit Sub
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    KeyFind = Campo(0).Text
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLUE
    SwCambio = False
    PrecioANTERIOR = Val(Campo(3).Text)
    CostoANTERIOR = Val(Campo(4).Text)
    ProveedorANTERIOR = Val(Left(Proveedor.Text, 3))
    Campo(0).Enabled = False
    Campo(1).SetFocus
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Movimiento
    DesactivaCampos
    Inicio
    Refresca
    '----- Regreso Cambio
    If SwGraba = 3 Or SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCodigo = '" & KeyFind & "'"
    End If
    SwGraba = 0
    Estatus.Caption = ""
    Buscar.Text = ""
    LlenaCampos
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Validaciones para altas y cambios
    If SwGraba = 1 Or SwGraba = 3 Then
       '----- Valido longitud de Código
       If Len(Trim(Campo(0).Text)) <> 10 Then
          MensajeError "Longitud del Código de Producto Inválida"
          Campo(0).SetFocus
          Exit Sub
       End If
       '----- Valido Descripción del Producto
       If Vacio(Campo(1).Text) = "S" Then
          MensajeError "Debe de existir la Descripción del Producto"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido Nombre del Valuador
       If Vacio(Campo(7).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del Valuador"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido Nulos
       If Vacio(Campo(6).Text) = "S" Then Campo(6).Text = " "
    End If
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Valido Sub Grupo
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Debe de existir el Código del Producto"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Descripción CORTA de la Sub Clasificación
                If ValidaDescripcionCorta(DSCCorta, Campo(0).Text) = False Then
                   MensajeError "Descripción CORTA de la Sub Clasificación MAL CAPTURADA en el Código de Producto"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que no exista el Código del Producto
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                                 "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " AND " & _
                                                                 "NoCodigo = '" & Campo(0).Text & "'"
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   MensajeError "Código de Producto YA existente"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Estan los Datos Correctos ? ") = True Then
                   '----- Grabo Datos
                   Screen.MousePointer = 11
                   KeyFind = Campo(0).Text
                   Sql = "INSERT INTO SICAECatalogoProductos(NoClasificacion, NoSubClasificacion, NoCodigo, Descripcion, UnidadMedida, CantidadUM, Costo, Precio, Reorden, Fotografia, FechaAlta, FechaUM, CodigoBarra, NoProveedor, Valuador) " & _
                         "VALUES(" & Val(Left(Datos(0).Text, 3)) & ", " & Val(Left(Datos(1).Text, 3)) & ", '" & Campo(0).Text & "', '" & Campo(1).Text & "', " & Val(Left(UnidadMedida.Text, 2)) & ", " & _
                         Val(Campo(2).Text) & ", " & Val(Campo(3).Text) & ", " & Val(Campo(4).Text) & ", " & Val(Campo(5).Text) & ", 'F" & Left(Datos(0).Text, 3) & Left(Datos(1).Text, 3) & Campo(0).Text & "." & ExtensionFOTO & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Campo(6).Text & "', " & Val(Left(Proveedor.Text, 3)) & ", '" & Campo(7).Text & "')"
                   SCONEXION.Execute (Sql)
                   Screen.MousePointer = 0
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Estan los Datos Correctos ? ") = True Then
                   '----- Actualizo Datos
                   Screen.MousePointer = 11
                   Sql = "UPDATE SICAECatalogoProductos SET Descripcion = '" & Campo(1).Text & "', " & _
                                                           "UnidadMedida = " & Val(Left(UnidadMedida.Text, 2)) & ", " & _
                                                           "CantidadUM = " & Val(Campo(2).Text) & ", " & _
                                                           "Costo = " & Val(Campo(3).Text) & ", " & _
                                                           "Precio = " & Val(Campo(4).Text) & ", " & _
                                                           "Reorden = " & Val(Campo(5).Text) & ", " & _
                                                           "Fotografia = 'F" & Left(Datos(0).Text, 3) & Left(Datos(1).Text, 3) & Campo(0).Text & "." & ExtensionFOTO & "', " & _
                                                           "CodigoBarra = '" & Campo(5).Text & "', " & _
                                                           "NoProveedor = " & Val(Left(Proveedor.Text, 3)) & ", " & _
                                                           "Valuador = '" & Campo(7).Text & "', " & _
                                                           "FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                           "WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                                 "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " AND " & _
                                                                 "NoCodigo = '" & Campo(0).Text & "'"
                   SCONEXION.Execute (Sql)
                   Screen.MousePointer = 0
                Else
                   Campo(6).SetFocus
                   Exit Sub
                End If
    End Select
    '----- Se Refresca Query
    Refresca
    '----- Regreso Cambio
    If SwGraba = 1 Or SwGraba = 3 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCodigo = '" & KeyFind & "'"
    End If
    SwBuscar = 0
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    Buscar.Text = ""
    LlenaCampos
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub OAlfabetico_Click()
    '----- Orden del Catálogo Alfabético
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    D1.Open SqlALF, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
    Buscar.Text = ""
    Buscar.SetFocus
End Sub
Private Sub OAlfabetico_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    OAlfabetico_Click
End Sub
Private Sub ONumerico_Click()
    '----- Orden del Catálogo Numérico o Clave
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Screen.MousePointer = 0
    Buscar.Text = ""
    Buscar.SetFocus
End Sub
Private Sub ONumerico_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ONumerico_Click
End Sub
Private Sub Otro_Click()
    If SwGraba <> 0 Then
       If Siono("Existe un Movimiento Pendiente" & Salto & "Desea Cancelarlo ? ") = False Then
          Exit Sub
       End If
    End If
    '----- Otro Grupo
    Screen.MousePointer = 11
    '----- Lleno Tabla de Productos Vacia
    ONumerico.Value = True
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUL, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Establezco Controles
    DesactivaIconos
    Inicializa
    DSCC.Caption = ""
    Datos(0).Enabled = True
    Datos(1).Enabled = True
    Ver.Enabled = True
    SwGraba = 0
    Screen.MousePointer = 0
    KeyFind = 0
    Datos(0).SetFocus
End Sub
Private Sub Proveedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Proveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
    If ONumerico.Value = True Then
       D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Else
       D1.Open SqlALF, SCONEXION, adOpenKeyset, adLockOptimistic
    End If
    Set Data1.Recordset = D1
    DoEvents
End Sub
Private Sub UnidadMedida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub UnidadMedida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Ver_Click()
    '----- Valido si hay Clasificacion
    If Val(Left(Datos(0).Text, 3)) = 0 Then
       MensajeError "NO hay Clasificaciones dadas de Alta, Mantenimiento de Productos NO procede"
       Datos(0).SetFocus
       Exit Sub
    End If
    '----- Valido si hay Sub Clasificacion
    If Val(Left(Datos(1).Text, 3)) = 0 Then
       MensajeError "NO hay Sub Clasificaciones dadas de Alta, Mantenimiento de Productos NO procede"
       Datos(0).SetFocus
       Exit Sub
    End If
    '----- Cargo Productos
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                      "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " " & _
                                                      "ORDER BY NoCodigo"
    SqlALF = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " AND " & _
                                                      "NoSubClasificacion = " & Val(Left(Datos(1).Text, 3)) & " " & _
                                                      "ORDER BY Descripcion"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Obtengo Descripción Corta de la Sub Clasificación
    DSCCorta = DameDescripcionCortaSubClasificacion(Val(Left(Datos(0).Text, 3)), Val(Left(Datos(1).Text, 3)))
    DSCC.Caption = DSCCorta
    DSCC.Refresh
    '----- Establezco Controles
    Inicio
    Datos(0).Enabled = False
    Datos(1).Enabled = False
    Ver.Enabled = False
    Otro.Enabled = True
    DesactivaCampos
    Screen.MousePointer = 0
    Buscar.SetFocus
End Sub
Private Sub CargoClasificaciones()
    Datos(0).Clear
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY NoClasificacion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(0).AddItem Format(D0!NoClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(0).ListIndex = 0
    Else
       SwERROR = 1
    End If
End Sub
Private Sub CargoSubClasificaciones()
    '----- Se Cargan todas las Sub Clasificaciones
    Datos(1).Clear
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & Val(Left(Datos(0).Text, 3)) & " " & _
                                                        "ORDER BY NoSubClasificacion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             Datos(1).AddItem Format(D0!NoSubClasificacion, "000") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Datos(1).ListIndex = 0
    Else
       SwERROR = 2
    End If
End Sub
Private Sub CargoUnidadesMedida()
    UnidadMedida.Clear
    '----- Se Cargan todas las Unidades de Medida
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoUnidadesMedida ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             UnidadMedida.AddItem Format(D0!NoUnidadMedida, "00") + ": " + Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       UnidadMedida.ListIndex = 0
    Else
       SwERROR = 3
    End If
End Sub
Private Sub CargoProveedores()
    Proveedor.Clear
    '----- Se Cargan todos los Proveedores
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoProveedores ORDER BY NombreProveedor"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Cargo la Descripción
             Proveedor.AddItem Format(D0!NoProveedor, "000") + ": " + Trim(D0!NombreProveedor)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Proveedor.ListIndex = 0
    Else
       SwERROR = 4
    End If
End Sub

