VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MECatalogosProveedores 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Opciones: Catálogos: Proveedores"
   ClientHeight    =   7350
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10020
   Icon            =   "SisCasaEmpeño02080703.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   10020
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   16
      Left            =   1320
      TabIndex        =   6
      Top             =   4020
      Width           =   8595
   End
   Begin VB.ComboBox Pago 
      Height          =   315
      Left            =   8940
      TabIndex        =   21
      Top             =   6900
      Width           =   975
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   15
      Left            =   6420
      TabIndex        =   20
      Top             =   6900
      Width           =   735
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   14
      Left            =   1320
      TabIndex        =   19
      Top             =   6900
      Width           =   3855
   End
   Begin VB.TextBox Buscar 
      Height          =   315
      Left            =   720
      TabIndex        =   0
      Top             =   960
      Width           =   9195
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   13
      Left            =   1320
      TabIndex        =   18
      Top             =   6540
      Width           =   8595
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   12
      Left            =   6420
      TabIndex        =   17
      Top             =   6180
      Width           =   3495
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   11
      Left            =   1320
      TabIndex        =   16
      Top             =   6180
      Width           =   3855
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   10
      Left            =   6420
      TabIndex        =   15
      Top             =   5820
      Width           =   3495
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   9
      Left            =   1320
      TabIndex        =   14
      Top             =   5820
      Width           =   3855
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   8
      Left            =   6420
      TabIndex        =   13
      Top             =   5460
      Width           =   3495
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   7
      Left            =   1320
      TabIndex        =   12
      Top             =   5460
      Width           =   3855
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   6
      Left            =   6420
      TabIndex        =   11
      Top             =   5100
      Width           =   3495
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   5
      Left            =   1320
      TabIndex        =   10
      Top             =   5100
      Width           =   3855
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   4
      Left            =   6420
      TabIndex        =   9
      Top             =   4740
      Width           =   3495
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   3
      Left            =   1320
      TabIndex        =   8
      Top             =   4740
      Width           =   3855
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   2
      Left            =   1320
      TabIndex        =   7
      Top             =   4380
      Width           =   8595
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1320
      TabIndex        =   4
      Top             =   3660
      Width           =   735
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   2940
      TabIndex        =   5
      Top             =   3660
      Width           =   6975
   End
   Begin VB.Frame Orden 
      BorderStyle     =   0  'None
      Height          =   1275
      Left            =   8400
      TabIndex        =   23
      Top             =   1380
      Width           =   1635
      Begin VB.OptionButton OAlfabetico 
         Caption         =   "Alfabético"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   780
         Width           =   1035
      End
      Begin VB.OptionButton ONumerico 
         Caption         =   "Numérico"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   540
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Orden del Catálogo"
         Height          =   195
         Left            =   60
         TabIndex        =   27
         Top             =   120
         Width           =   1395
      End
      Begin VB.Line Line1 
         X1              =   -60
         X2              =   1500
         Y1              =   420
         Y2              =   420
      End
      Begin VB.Shape Shape1 
         Height          =   1155
         Left            =   0
         Top             =   0
         Width           =   1515
      End
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   720
      Top             =   8340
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
      Bindings        =   "SisCasaEmpeño02080703.frx":030A
      Height          =   2115
      Left            =   120
      TabIndex        =   1
      Top             =   1380
      Width           =   8235
      _ExtentX        =   14526
      _ExtentY        =   3731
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
         DataField       =   "NoProveedor"
         Caption         =   "No."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "NombreProveedor"
         Caption         =   "Nombre del Proveedor"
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
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   945.071
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   6675.024
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   10020
      _ExtentX        =   17674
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
            ImageIndex      =   12
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F9 Salir         "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   13
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   8100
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
            Picture         =   "SisCasaEmpeño02080703.frx":031E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":0BF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":0F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":122C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":1546
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":1860
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":1B7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":1E94
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":21AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":2A88
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":2EDA
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":332C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080703.frx":3646
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label10 
      Caption         =   "Razón Social:"
      Height          =   195
      Left            =   120
      TabIndex        =   44
      Top             =   4080
      Width           =   2115
   End
   Begin VB.Label Label20 
      Caption         =   "Pagos Suspendidos:"
      Height          =   195
      Left            =   7380
      TabIndex        =   43
      Top             =   6960
      Width           =   1995
   End
   Begin VB.Label Label19 
      Caption         =   "R.F.C.:"
      Height          =   195
      Left            =   120
      TabIndex        =   42
      Top             =   5880
      Width           =   1455
   End
   Begin VB.Label Label18 
      Caption         =   "Días:"
      Height          =   195
      Left            =   5340
      TabIndex        =   41
      Top             =   6960
      Width           =   975
   End
   Begin VB.Label Label17 
      Caption         =   "Condiciones:"
      Height          =   195
      Left            =   120
      TabIndex        =   40
      Top             =   6960
      Width           =   2115
   End
   Begin VB.Label Label16 
      Caption         =   "Giro:"
      Height          =   195
      Left            =   120
      TabIndex        =   39
      Top             =   6600
      Width           =   2115
   End
   Begin VB.Label Label15 
      Caption         =   "Fax:"
      Height          =   195
      Left            =   5340
      TabIndex        =   38
      Top             =   6240
      Width           =   2115
   End
   Begin VB.Label Label14 
      Caption         =   "Teléfono 2:"
      Height          =   195
      Left            =   120
      TabIndex        =   37
      Top             =   6240
      Width           =   2115
   End
   Begin VB.Label Label13 
      Caption         =   "Teléfono 1:"
      Height          =   195
      Left            =   5340
      TabIndex        =   36
      Top             =   5880
      Width           =   2115
   End
   Begin VB.Label Label12 
      Caption         =   "Pais:"
      Height          =   195
      Left            =   120
      TabIndex        =   35
      Top             =   5520
      Width           =   2115
   End
   Begin VB.Label Label11 
      Caption         =   "Estado:"
      Height          =   195
      Left            =   5340
      TabIndex        =   34
      Top             =   5160
      Width           =   2115
   End
   Begin VB.Label Label9 
      Caption         =   "Código Postal:"
      Height          =   195
      Left            =   5340
      TabIndex        =   33
      Top             =   5520
      Width           =   2115
   End
   Begin VB.Label Label8 
      Caption         =   "Municipio:"
      Height          =   195
      Left            =   120
      TabIndex        =   32
      Top             =   5160
      Width           =   2115
   End
   Begin VB.Label Label7 
      Caption         =   "Colonia:"
      Height          =   195
      Left            =   5340
      TabIndex        =   31
      Top             =   4800
      Width           =   2115
   End
   Begin VB.Label Label6 
      Caption         =   "Calle y Núm:"
      Height          =   195
      Left            =   120
      TabIndex        =   30
      Top             =   4800
      Width           =   2115
   End
   Begin VB.Label Label3 
      Caption         =   "Atención a:"
      Height          =   195
      Left            =   120
      TabIndex        =   29
      Top             =   4440
      Width           =   2115
   End
   Begin VB.Label Label2 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   120
      TabIndex        =   28
      Top             =   1020
      Width           =   2115
   End
   Begin VB.Label Label4 
      Caption         =   "No. Proveedor:"
      Height          =   195
      Left            =   120
      TabIndex        =   26
      Top             =   3720
      Width           =   1635
   End
   Begin VB.Label Label5 
      Caption         =   "Nombre:"
      Height          =   195
      Left            =   2220
      TabIndex        =   25
      Top             =   3720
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
      Left            =   8460
      TabIndex        =   24
      Top             =   3300
      Width           =   1455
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
Attribute VB_Name = "MECatalogosProveedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECatalogosProveedores
'   ARCHIVO     : SisCasaEmpeño02080703.frm
'   FUNCION     : CATALOGOS: PROVEEDORES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 28-ENE-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim KeyFind As Integer
Dim SwBuscar As Integer
Dim Sugerido As Integer
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data1.Recordset!NoProveedor), 0, Data1.Recordset!NoProveedor)
       Campo(1).Text = IIf(IsNull(Data1.Recordset!NombreProveedor), "", Trim(Data1.Recordset!NombreProveedor))
       Campo(2).Text = IIf(IsNull(Data1.Recordset!AtencionA), "", Trim(Data1.Recordset!AtencionA))
       Campo(3).Text = IIf(IsNull(Data1.Recordset!Calle), "", Trim(Data1.Recordset!Calle))
       Campo(4).Text = IIf(IsNull(Data1.Recordset!Colonia), "", Trim(Data1.Recordset!Colonia))
       Campo(5).Text = IIf(IsNull(Data1.Recordset!Municipio), "", Trim(Data1.Recordset!Municipio))
       Campo(6).Text = IIf(IsNull(Data1.Recordset!Estado), "", Trim(Data1.Recordset!Estado))
       Campo(7).Text = IIf(IsNull(Data1.Recordset!Pais), "", Trim(Data1.Recordset!Pais))
       Campo(8).Text = IIf(IsNull(Data1.Recordset!CodigoPostal), "", Trim(Data1.Recordset!CodigoPostal))
       Campo(9).Text = IIf(IsNull(Data1.Recordset!RFC), "", Trim(Data1.Recordset!RFC))
       Campo(10).Text = IIf(IsNull(Data1.Recordset!Telefono01), "", Trim(Data1.Recordset!Telefono01))
       Campo(11).Text = IIf(IsNull(Data1.Recordset!Telefono02), "", Trim(Data1.Recordset!Telefono02))
       Campo(12).Text = IIf(IsNull(Data1.Recordset!Fax), "", Trim(Data1.Recordset!Fax))
       Campo(13).Text = IIf(IsNull(Data1.Recordset!Giro), "", Trim(Data1.Recordset!Giro))
       Campo(14).Text = IIf(IsNull(Data1.Recordset!Condiciones), "", Trim(Data1.Recordset!Condiciones))
       Campo(15).Text = IIf(IsNull(Data1.Recordset!Dias), 0, Data1.Recordset!Dias)
       Campo(16).Text = IIf(IsNull(Data1.Recordset!RazonSocial), "", Trim(Data1.Recordset!RazonSocial))
       Pago.Text = IIf(IsNull(Data1.Recordset!PagoSuspendido), "NO", Trim(Data1.Recordset!PagoSuspendido))
    Else
       Inicializa
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Orden.Enabled = True
    Buscar.Enabled = True
    For I = 0 To 16
        Campo(I).Enabled = False
    Next I
    Pago.Enabled = False
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Orden.Enabled = False
    Buscar.Enabled = False
    For I = 0 To 16
        Campo(I).Enabled = True
    Next I
    Pago.Enabled = True
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    For I = 0 To 16
        Campo(I).Text = ""
    Next I
    Pago.ListIndex = 0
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
Private Sub Buscar_Change()
    If Vacio(Buscar.Text) = "S" Then Exit Sub
    If Datavacio(Data1.Recordset, "") = True Then Exit Sub
    SwBuscar = 1
    Data1.Recordset.MoveFirst
    If OAlfabetico.Value = True Then
       '----- Búsqueda Alfabética
       Data1.Recordset.Find "NombreProveedor Like '" & Buscar.Text & "*'"
    Else
       '----- Búsqueda Numérica
       Data1.Recordset.Find "NoProveedor = " & Val(Buscar.Text)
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
       KeyAscii = SetKey(KeyAscii, "6")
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
          '----- Valido que no exista el Proveedor
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoProveedores WHERE NoProveedor = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             MensajeError "Proveedor YA existente"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 8 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 9 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 10 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 12 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 13 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 14 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 15 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 16 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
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
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaCampos
    SwGraba = 0
    SwBuscar = 0
    Estatus.Caption = ""
    '----- Inicializo Combo de Pagos Suspendidos
    Pago.AddItem "NO"
    Pago.AddItem "SI"
    Pago.ListIndex = 0
    Inicializa
    '----- Lleno Tabla de Proveedores
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAECatalogoProveedores ORDER BY NoProveedor"
    SqlALF = "SELECT * FROM SICAECatalogoProveedores ORDER BY NombreProveedor"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Buscar.MaxLength = 60
    Campo(0).MaxLength = 3
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 60
    Campo(3).MaxLength = 60
    Campo(4).MaxLength = 30
    Campo(5).MaxLength = 30
    Campo(6).MaxLength = 30
    Campo(7).MaxLength = 30
    Campo(8).MaxLength = 6
    Campo(9).MaxLength = 15
    Campo(10).MaxLength = 20
    Campo(11).MaxLength = 20
    Campo(12).MaxLength = 20
    Campo(13).MaxLength = 60
    Campo(14).MaxLength = 60
    Campo(15).MaxLength = 3
    Campo(16).MaxLength = 60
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
    '----- Sugiero Número Siguientre
    Sugerido = 0
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Max(NoProveedor) AS Ultimo FROM SICAECatalogoProveedores"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Sugerido = IIf(IsNull(D1!Ultimo), 0, D1!Ultimo) + 1
    Else
       Sugerido = 1
    End If
    D1.Close
    '----- Alta de Proveedores
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GREENAGUA
    Campo(0).Text = Sugerido
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Proveedores
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay PROVEEDORES dados de Alta"
       Exit Sub
    End If
    '----- Valido solo ADMINISTRADOR
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       '----- Obtengo Número de Autorización
       Actual = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
       Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Movimientos de Proveedores al Departamento de Sistemas" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Movimientos a Proveedores", "")
       '----- Comparo Autorización
       If Val(Actual) <> Val(Autorizacion) Then
          Mensaje "Usted NO está Autorizado para hacer movimientos" & Salto & _
                  "al Catálogo de Proveedores"
          Exit Sub
       End If
    End If
    CambiaIconos
    DataGrid1.Enabled = False
    Orden.Enabled = False
    KeyFind = Val(Campo(0).Text)
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = RED
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    NBaja = DameCuantosRegistros("PROPRO", Campo(0).Text)
    If NBaja <> 0 Then
       Mensaje "BAJA No procede debido a que hay " & NBaja & " Productos relacionados a este Proveedor, primero se debe de eliminar toda dependencia para continuar con la baja"
    Else
       If Siono("Desea Continuar con la BAJA ? ") = True Then
          '----- Se realiza Baja Física
          Data1.Recordset.Delete adAffectCurrent
          SwGraba = 0
       End If
    End If
    Mnu_Principal(1).Enabled = True
    '----- Se retornan condiciones anteriores
    Refresca
    '----- Regreso Cambio
    If SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoProveedor = " & KeyFind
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
    '----- Cambio de Proveedores
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay PROVEEDORES dados de Alta"
       Exit Sub
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    KeyFind = Val(Campo(0).Text)
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLUE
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
       Data1.Recordset.Find "NoProveedor = " & KeyFind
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
       '----- Valido Nombre del Proveedor
       If Vacio(Campo(1).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del Proveedor"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido Nombre de Atención A
       If Vacio(Campo(2).Text) = "S" Then
          MensajeError "Debe de existir el Nombre de Atención A"
          Campo(2).SetFocus
          Exit Sub
       End If
       '----- Valido Condiciones
       If Vacio(Campo(14).Text) = "S" Then
          MensajeError "Deben de existir las Condiciones de Pago"
          Campo(14).SetFocus
          Exit Sub
       End If
       '----- Valido Días de Pago
       If Vacio(Campo(15).Text) = "S" Then
          MensajeError "Deben de existir los Días de Pago"
          Campo(15).SetFocus
          Exit Sub
       End If
       '----- Valido Razón Social
       If Vacio(Campo(16).Text) = "S" Then
          MensajeError "Debe de existir la Razón Social"
          Campo(16).SetFocus
          Exit Sub
       End If
       '----- Valido Campos Nulos
       Campo(3).Text = IIf(Vacio(Campo(3).Text) = "S", " ", Campo(3).Text)
       Campo(4).Text = IIf(Vacio(Campo(4).Text) = "S", " ", Campo(4).Text)
       Campo(5).Text = IIf(Vacio(Campo(5).Text) = "S", " ", Campo(5).Text)
       Campo(6).Text = IIf(Vacio(Campo(6).Text) = "S", " ", Campo(6).Text)
       Campo(7).Text = IIf(Vacio(Campo(7).Text) = "S", " ", Campo(7).Text)
       Campo(8).Text = IIf(Vacio(Campo(8).Text) = "S", " ", Campo(8).Text)
       Campo(9).Text = IIf(Vacio(Campo(9).Text) = "S", " ", Campo(9).Text)
       Campo(10).Text = IIf(Vacio(Campo(10).Text) = "S", " ", Campo(10).Text)
       Campo(11).Text = IIf(Vacio(Campo(11).Text) = "S", " ", Campo(11).Text)
       Campo(12).Text = IIf(Vacio(Campo(12).Text) = "S", " ", Campo(12).Text)
       Campo(13).Text = IIf(Vacio(Campo(13).Text) = "S", " ", Campo(13).Text)
    End If
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Valido Número de Proveedor
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Debe de existir el Número del Proveedor"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que no exista el Proveedor
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoProveedores WHERE NoProveedor = " & Val(Campo(0).Text)
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   MensajeError "Proveedor YA existente"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Estan los Datos Correctos ? ") = True Then
                   '----- Grabo Datos
                   KeyFind = Val(Campo(0).Text)
                   Sql = "INSERT INTO SICAECatalogoProveedores(NoProveedor, NombreProveedor, AtencionA, Calle, Colonia, Municipio, Estado, Pais, CodigoPostal, RFC, Telefono01, Telefono02, Fax, Giro, Condiciones, Dias, PagoSuspendido, FechaAlta, FechaUM, RazonSocial) " & _
                         "VALUES(" & Val(Campo(0).Text) & ", '" & Campo(1).Text & "', '" & Campo(2).Text & "', '" & Campo(3).Text & "', '" & Campo(4).Text & "', '" & Campo(5).Text & "', '" & Campo(6).Text & "', '" & Campo(7).Text & _
                         "', '" & Campo(8).Text & "', '" & Campo(9).Text & "', '" & Campo(10).Text & "', '" & Campo(11).Text & "', '" & Campo(12).Text & "', '" & Campo(13).Text & "', '" & Campo(14).Text & "', " & Val(Campo(15).Text) & _
                         ", '" & Trim(Pago.Text) & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Campo(16).Text & "')"
                   SCONEXION.Execute (Sql)
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Estan los Datos Correctos ? ") = True Then
                   '----- Actualizo Datos
                   Sql = "UPDATE SICAECatalogoProveedores SET NombreProveedor = '" & Campo(1).Text & "', " & _
                                                             "FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                             "AtencionA = '" & Campo(2).Text & "', " & _
                                                             "Calle = '" & Campo(3).Text & "', " & _
                                                             "Colonia = '" & Campo(4).Text & "', " & _
                                                             "Municipio = '" & Campo(5).Text & "', " & _
                                                             "Estado = '" & Campo(6).Text & "', " & _
                                                             "Pais = '" & Campo(7).Text & "', " & _
                                                             "CodigoPostal = '" & Campo(8).Text & "', " & _
                                                             "RFC = '" & Campo(9).Text & "', " & _
                                                             "Telefono01 = '" & Campo(10).Text & "', " & _
                                                             "Telefono02 = '" & Campo(11).Text & "', " & _
                                                             "Fax = '" & Campo(12).Text & "', " & _
                                                             "Giro = '" & Campo(13).Text & "', " & _
                                                             "Condiciones = '" & Campo(14).Text & "', " & _
                                                             "Dias = " & Val(Campo(15).Text) & ", " & _
                                                             "PagoSuspendido = '" & Trim(Pago.Text) & "', " & _
                                                             "RazonSocial = '" & Campo(16).Text & "' " & _
                                                         "WHERE NoProveedor = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                Else
                   Campo(1).SetFocus
                   Exit Sub
                End If
    End Select
    '----- Se Refresca Query
    Refresca
    '----- Regreso Cambio
    If SwGraba = 1 Or SwGraba = 3 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoProveedor = " & KeyFind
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
Private Sub Pago_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Pago_KeyPress(KeyAscii As Integer)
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
End Sub

