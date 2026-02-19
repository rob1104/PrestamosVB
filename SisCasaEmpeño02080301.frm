VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBCatalogosUsuarios 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Catálogos: Usuarios"
   ClientHeight    =   8775
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9705
   Icon            =   "SisCasaEmpeño02080301.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8775
   ScaleWidth      =   9705
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox Caja 
      Caption         =   "Solicitar Cambio de Caja al manejar Efectivo"
      Height          =   195
      Left            =   5280
      TabIndex        =   23
      Top             =   3960
      Width           =   3915
   End
   Begin VB.CheckBox Actividad 
      Caption         =   "Usuario Activo"
      Height          =   195
      Left            =   3600
      TabIndex        =   12
      Top             =   3960
      Width           =   1455
   End
   Begin VB.ComboBox Perfil 
      Height          =   315
      Left            =   1080
      TabIndex        =   11
      Top             =   3900
      Width           =   2355
   End
   Begin VB.CommandButton CambiarOpciones 
      Height          =   375
      Left            =   9240
      Picture         =   "SisCasaEmpeño02080301.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   10
      TabStop         =   0   'False
      ToolTipText     =   "Sustituir Nuevas Opciones"
      Top             =   3600
      Width           =   375
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   2760
      TabIndex        =   5
      Top             =   3180
      Width           =   2775
   End
   Begin VB.TextBox Campo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      IMEMode         =   3  'DISABLE
      Index           =   2
      Left            =   6540
      PasswordChar    =   "*"
      TabIndex        =   6
      Top             =   3180
      Width           =   2115
   End
   Begin VB.CommandButton Desmarcar 
      Height          =   375
      Left            =   9240
      Picture         =   "SisCasaEmpeño02080301.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   9
      TabStop         =   0   'False
      ToolTipText     =   "Deseleccionar todas las opciones"
      Top             =   3180
      Width           =   375
   End
   Begin VB.CommandButton Marcar 
      Height          =   375
      Left            =   8760
      Picture         =   "SisCasaEmpeño02080301.frx":091E
      Style           =   1  'Graphical
      TabIndex        =   8
      TabStop         =   0   'False
      ToolTipText     =   "Seleccionar todas las opciones"
      Top             =   3180
      Width           =   375
   End
   Begin VB.TextBox Buscar 
      Height          =   315
      Left            =   780
      TabIndex        =   0
      Top             =   960
      Width           =   8835
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1080
      TabIndex        =   4
      Top             =   3180
      Width           =   855
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   3
      Left            =   1080
      TabIndex        =   7
      Top             =   3540
      Width           =   7575
   End
   Begin VB.Frame Orden 
      BorderStyle     =   0  'None
      Height          =   1275
      Left            =   8100
      TabIndex        =   14
      Top             =   1380
      Width           =   1635
      Begin VB.OptionButton OAlfabetico 
         Caption         =   "Nombre"
         Height          =   195
         Left            =   300
         TabIndex        =   3
         Top             =   780
         Width           =   915
      End
      Begin VB.OptionButton ONumerico 
         Caption         =   "Número"
         Height          =   195
         Left            =   300
         TabIndex        =   2
         Top             =   540
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Orden del Catálogo"
         Height          =   195
         Left            =   60
         TabIndex        =   18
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
   Begin MSAdodcLib.Adodc Data0 
      Height          =   330
      Left            =   960
      Top             =   9060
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
      Caption         =   "Data 0"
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
      Bindings        =   "SisCasaEmpeño02080301.frx":0C28
      Height          =   1635
      Left            =   60
      TabIndex        =   1
      Top             =   1380
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   2884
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
         DataField       =   "NoUsuario"
         Caption         =   "No."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "NombreUsuario"
         Caption         =   "Nombre"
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
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   989.858
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   6345.071
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   9705
      _ExtentX        =   17119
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
            ImageIndex      =   11
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F9 Salir         "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   10
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   8940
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
            Picture         =   "SisCasaEmpeño02080301.frx":0C3C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":1516
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":1830
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":1B4A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":1E64
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":217E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":2498
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":27B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":2ACC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":33A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":36C0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080301.frx":3B12
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid Opciones 
      Bindings        =   "SisCasaEmpeño02080301.frx":3E2C
      CausesValidation=   0   'False
      Height          =   4275
      Left            =   120
      TabIndex        =   24
      Top             =   4440
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   7541
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Marca"
         Caption         =   "Marca"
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
      BeginProperty Column01 
         DataField       =   "NombreOpcion"
         Caption         =   "Opcion"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0000000000"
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
         RecordSelectors =   0   'False
         BeginProperty Column00 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   750.047
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   8370.143
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   3060
      Top             =   9060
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
      Caption         =   "Data 1"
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
   Begin VB.Label Label7 
      Caption         =   "Perfil:"
      Height          =   195
      Left            =   120
      TabIndex        =   22
      Top             =   3960
      Width           =   1035
   End
   Begin VB.Label Label3 
      Caption         =   "Usuario:"
      Height          =   195
      Left            =   2100
      TabIndex        =   21
      Top             =   3240
      Width           =   2115
   End
   Begin VB.Label Label6 
      Caption         =   "Password:"
      Height          =   195
      Left            =   5700
      TabIndex        =   20
      Top             =   3240
      Width           =   1755
   End
   Begin VB.Label Label2 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   120
      TabIndex        =   19
      Top             =   1020
      Width           =   2115
   End
   Begin VB.Label Label4 
      Caption         =   "No. Usuario:"
      Height          =   195
      Left            =   120
      TabIndex        =   17
      Top             =   3240
      Width           =   1635
   End
   Begin VB.Label Label5 
      Caption         =   "Nombre:"
      Height          =   195
      Left            =   120
      TabIndex        =   16
      Top             =   3600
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
      Left            =   8100
      TabIndex        =   15
      Top             =   2760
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
Attribute VB_Name = "MBCatalogosUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCatalogosUsuarios
'   ARCHIVO     : SisCasaEmnpeño02080301.frm
'   FUNCION     : OPCIONES: BOLETAS: CATALOGOS: USUARIOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim KeyFind As Integer
Dim SwBuscar As Integer
Dim O1 As Integer
Dim O2 As Integer
Dim O3 As Integer
Dim O4 As Integer
Dim O5 As Integer
Dim Sugerido As Integer
Dim ClaveOriginal As String
Dim UsuarioORIGINAL As String
Dim PasswordORIGINAL As String
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data0.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data0.Recordset!NoUsuario), 0, Data0.Recordset!NoUsuario)
       Campo(1).Text = IIf(IsNull(Data0.Recordset!Usuario), "", Trim(Data0.Recordset!Usuario))
       Campo(2).Text = IIf(IsNull(Data0.Recordset!CPassword), "", Encripta(Trim(Data0.Recordset!CPassword), "D"))
       Campo(3).Text = IIf(IsNull(Data0.Recordset!NombreUsuario), "", Trim(Data0.Recordset!NombreUsuario))
       Perfil.ListIndex = IIf(IsNull(Data0.Recordset!Perfil), 0, Data0.Recordset!Perfil - 1)
       Actividad.Value = IIf(IsNull(Data0.Recordset!Actividad), 0, Data0.Recordset!Actividad)
       Caja.Value = IIf(IsNull(Data0.Recordset!CambioCaja), 0, Data0.Recordset!CambioCaja)
       UsuarioORIGINAL = IIf(IsNull(Data0.Recordset!Usuario), "", Trim(Data0.Recordset!Usuario))
       PasswordORIGINAL = IIf(IsNull(Data0.Recordset!CPassword), "", Encripta(Trim(Data0.Recordset!CPassword), "D"))
       '----- Cargo Detalle de Opciones
       CargaDetalle
    Else
       Inicializa
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Orden.Enabled = True
    Buscar.Enabled = True
    For I = 0 To 3
        Campo(I).Enabled = False
    Next I
    Marcar.Enabled = False
    Desmarcar.Enabled = False
    CambiarOpciones.Enabled = False
    Perfil.Enabled = False
    Actividad.Enabled = False
    Caja.Enabled = False
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Orden.Enabled = False
    Buscar.Enabled = False
    For I = 0 To 3
        Campo(I).Enabled = True
    Next I
    Marcar.Enabled = True
    Desmarcar.Enabled = True
    CambiarOpciones.Enabled = True
    Perfil.Enabled = True
    Actividad.Enabled = True
    Caja.Enabled = True
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    For I = 0 To 3
        Campo(I).Text = ""
    Next I
    Actividad.Value = 0
    Caja.Value = 0
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM OpcionesBUFFER")
    RefrescoBuffer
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
Private Sub Actividad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Buscar_Change()
    If Vacio(Buscar.Text) = "S" Then Exit Sub
    If Datavacio(Data0.Recordset, "") = True Then Exit Sub
    SwBuscar = 1
    Data0.Recordset.MoveFirst
    If OAlfabetico.Value = True Then
       '----- Búsqueda Nombre
       Data0.Recordset.Find "NombreUsuario Like '" & Buscar.Text & CaracterBUSQUEDA & "'"
    Else
       '----- Búsqueda Número
       Data0.Recordset.Find "NoUsuario = " & Val(Buscar.Text)
    End If
    SwBuscar = 0
    If Data0.Recordset.EOF = True Then
       Mensaje "Dato NO Encontrado en el Catálogo"
       Data0.Recordset.MoveFirst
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
       '----- Búsqueda Nombre
       KeyAscii = SetKey(KeyAscii, "1")
    Else
       '----- Búsqueda Número
       KeyAscii = SetKey(KeyAscii, "6")
    End If
End Sub
Private Sub Buscar_LostFocus()
    Buscar.BackColor = WHITE
End Sub
Private Sub Caja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CambiarOpciones_Click()
    '----- Quito las Opciones que tiene actuales y pongo las nuevas
    CreaOpciones Val(Left(Perfil.Text, 2))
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
          '----- Valido que no exista el Número de Usuario
          Set D0 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE NoUsuario = " & Val(Campo(0).Text)
          D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D0, "") = False Then
             MensajeError "El Número del Usuario YA Existe"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       If Index = 1 Then
          '----- Valido Campo NO vacio
          If Vacio(Campo(1).Text) = "S" Then Exit Sub
          '----- Valido que no exista el Usuario en caso de ALTA
          If SwGraba = 1 Then
             Set D0 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "'"
             D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D0, "") = False Then
                MensajeError "Usuario YA Existe"
                Campo(1).Text = ""
                Campo(1).SetFocus
                Exit Sub
             End If
          End If
          '----- Valido que no exista el Usuario en Caso de CAMBIO
          If SwGraba = 3 Then
             If UsuarioORIGINAL <> Campo(1).Text Then
                Set D0 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "'"
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   MensajeError "Usuario YA Existe"
                   Campo(1).Text = ""
                   Campo(1).SetFocus
                   Exit Sub
                End If
             End If
          End If
       End If
       If Index = 2 Then
          '----- Valido Campo NO vacio
          If Vacio(Campo(2).Text) = "S" Then Exit Sub
          '----- Valido que no exista el Password y el Usuario en Caso de ALTA
          If SwGraba = 1 Then
             Set D0 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "' AND " & _
                                                                    "CPassword = '" & Encripta(Campo(2).Text, "E") & "'"
             D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D0, "") = False Then
                MensajeError "Password y Usuario YA Existen"
                Campo(1).Text = ""
                Campo(2).Text = ""
                Campo(1).SetFocus
                Exit Sub
             End If
          End If
          '----- Valido que no exista el Password y el Usuario en Caso de CAMBIO
          If SwGraba = 3 Then
             If UsuarioORIGINAL <> Campo(1).Text Or PasswordORIGINAL <> Campo(2).Text Then
                Set D0 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "' AND " & _
                                                                       "CPassword = '" & Encripta(Campo(2).Text, "E") & "'"
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   MensajeError "Password y Usuario YA Existen"
                   Campo(1).Text = ""
                   Campo(2).Text = ""
                   Campo(1).SetFocus
                   Exit Sub
                End If
             End If
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "1")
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
Private Sub Desmarcar_Click()
    '----- Desmarca todas las Opciones
    If Datavacio(Data1.Recordset, "") = False And Val(Left(Perfil.Text, 2)) = 8 Then
       SBUFFER.Execute ("UPDATE OpcionesBUFFER SET Marca = 'N'")
       '----- Refresco Datos del Grid
       RefrescoBuffer
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaCampos
    '----- Inicializo Valores
    SwGraba = 0
    SwBuscar = 0
    Estatus.Caption = ""
    ClaveOriginal = ""
    Opciones.Enabled = False
    Inicializa
    '----- Cargo Perfiles de Usuario
    Perfil.AddItem "01: CAJA"
    Perfil.AddItem "02: CAJA GENERAL"
    Perfil.AddItem "03: ARCHIVO"
    Perfil.AddItem "04: GERENTE"
    Perfil.AddItem "05: AUDITORIA"
    Perfil.AddItem "06: ADJUDICACION"
    Perfil.AddItem "07: CONTABILIDAD"
    Perfil.AddItem "08: MANUAL"
    Perfil.AddItem "09: JOYERIA"
    Perfil.AddItem "10: ELECTRONICOS"
    If UsuarioGLOBAL = "ADMINISTRADOR" Or Format(PerfilGLOBAL, ">") = "ADMINISTRADOR" Then
       Perfil.AddItem "11: ADMINISTRADOR"
    End If
    Perfil.ListIndex = 0
    '----- Lleno Tabla de Usuarios
    Set D0 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAECatalogoUsuariosGeneral ORDER BY NoUsuario"
    SqlALF = "SELECT * FROM SICAECatalogoUsuariosGeneral ORDER BY NombreUsuario"
    D0.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data0.Recordset = D0
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Buscar.MaxLength = 60
    Campo(0).MaxLength = 4
    Campo(1).MaxLength = 15
    Campo(2).MaxLength = 10
    Campo(3).MaxLength = 60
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
Private Sub Marcar_Click()
    '----- Marca Todas las Opciones
    If Datavacio(Data1.Recordset, "") = False And Val(Left(Perfil.Text, 2)) = 8 Then
       SBUFFER.Execute ("UPDATE OpcionesBUFFER SET Marca = 'S'")
       '----- Refresco Datos del Grid
       RefrescoBuffer
    End If
End Sub
Private Sub Mnu_Opciones_Alta_Click()
    '----- Sugiero Número Siguientre
    Sugerido = 0
    Set D0 = New ADODB.Recordset
    Sql = "SELECT Max(NoUsuario) AS Ultimo FROM SICAECatalogoUsuariosGeneral"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Sugerido = IIf(IsNull(D0!Ultimo), 0, D0!Ultimo) + 1
    Else
       Sugerido = 1
    End If
    D0.Close
    '----- Alta de Usuarios
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Perfil.ListIndex = 0
    CreaOpciones Val(Left(Perfil.Text, 2))
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GRIS
    Opciones.Enabled = True
    Actividad.Value = 1
    Campo(0).Text = Sugerido
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Usuarios
    If Datavacio(Data0.Recordset, "") = True Then
       MensajeError "NO hay USUARIOS dados de Alta"
       Exit Sub
    End If
    '----- Valido que NO se de de baja el Usuario Administrador
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       If Trim(Campo(1).Text) = "ADMINISTRADOR" Then
          Mensaje "El Usuario ADMINISTRADOR no puede ser dado de Baja del Sistema"
          Exit Sub
       End If
    End If
    '----- Valido que NO se de de baja el Usuario Corporativo
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       If Trim(Campo(1).Text) = "CORPORATIVO" Then
          Mensaje "El Usuario CORPORATIVO no puede ser dado de Baja del Sistema"
          Exit Sub
       End If
    End If
    '----- Obtengo Número de Autorización para Baja de Usuarios
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       Actual = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
       Autorizacion = InputBox("Por Favor solicite el Número de Autorización para dar de Baja Usuarios" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Autorización de Bajas de Usuarios", "")
       '----- Comparo Autorización
       If Val(Actual) <> Val(Autorizacion) Then
          Mensaje "Usted NO está Autorizado para dar de Baja Usuarios" & Salto & _
                  "en el Catálogo de Usuarios"
          Exit Sub
       End If
    End If
    '----- Establezco Controles
    CambiaIconos
    DataGrid1.Enabled = False
    Orden.Enabled = False
    KeyFind = Val(Campo(0).Text)
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = NARANJA
    Opciones.Enabled = True
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    NBaja = DameCuantosRegistros("USUBOL", Campo(0).Text)
    If NBaja <> 0 Then
       Mensaje "BAJA No procede debido a que hay " & NBaja & " Boletas con este Usuario, primero se debe de eliminar toda dependencia para continuar con la baja"
    Else
       If Siono("Desea Continuar con la BAJA ? ") = True Then
          '----- Se realiza Baja Física
          Sql = "DELETE FROM SICAECatalogoUsuariosGeneral WHERE NoUsuario = " & Val(Campo(0).Text)
          SCONEXION.Execute (Sql)
          '----- Se Elimina Detalle
          Sql = "DELETE FROM SICAECatalogoUsuariosDetalle WHERE NoUsuario = " & Val(Campo(0).Text)
          SCONEXION.Execute (Sql)
          SwGraba = 0
          '----- Se retornan condiciones anteriores
          Refresca
       End If
    End If
    Mnu_Principal(1).Enabled = True
    '----- Regreso Llave
    SwBuscar = 1
    If SwGraba = 2 Then
       Data0.Recordset.MoveFirst
       Data0.Recordset.Find "NoUsuario = " & KeyFind
    End If
    SwBuscar = 0
    DesactivaCampos
    Inicializa
    Inicio
    SwGraba = 0
    Estatus.Caption = ""
    LlenaCampos
    DataGrid1.BackColor = WHITE
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Cambio_Click()
    '----- Cambio de Usuarios
    If Datavacio(Data0.Recordset, "") = True Then
       MensajeError "NO hay USUARIOS dados de Alta"
       Exit Sub
    End If
    '----- Valido Cambio de ADMINISTRADOR y CORPORATIVO
    If UsuarioGLOBAL <> "ADMINISTRADOR" Then
       If Trim(Campo(1).Text) = "ADMINISTRADOR" Or Trim(Campo(1).Text) = "CORPORATIVO" Then
          Mensaje "Usuario EXCLUSIVO del Administrador del Sistema"
          Exit Sub
       End If
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    KeyFind = Val(Campo(0).Text)
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLACK
    Opciones.Enabled = True
    Campo(0).Enabled = False
    Campo(1).SetFocus
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Movimiento
    DesactivaCampos
    Inicio
    '----- Regreso Cambio
    If SwGraba = 3 Or SwGraba = 2 Then
       Data0.Recordset.MoveFirst
       Data0.Recordset.Find "NoUsuario = " & KeyFind
    End If
    SwGraba = 0
    Inicializa
    Estatus.Caption = ""
    Buscar.Text = ""
    LlenaCampos
    DataGrid1.BackColor = WHITE
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Validaciones para altas y cambios
    If SwGraba = 1 Or SwGraba = 3 Then
       '----- Valido el Usuario
       If Vacio(Campo(1).Text) = "S" Then
          MensajeError "Debe de existir el Usuario"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido el Password del Usuario
       If Vacio(Campo(2).Text) = "S" Then
          MensajeError "Debe de existir el Password del Usuario"
          Campo(2).SetFocus
          Exit Sub
       End If
       '----- Valido el Nombre del Usuario
       If Vacio(Campo(3).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del Usuario"
          Campo(3).SetFocus
          Exit Sub
       End If
       '----- Valido que no exista el Usuario en caso de ALTA
       If SwGraba = 1 Then
          Set D0 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "'"
          D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D0, "") = False Then
             MensajeError "Usuario YA Existe"
             Campo(1).Text = ""
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       '----- Valido que no exista el Usuario en Caso de CAMBIO
       If SwGraba = 3 Then
          If UsuarioORIGINAL <> Campo(1).Text Then
             Set D0 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "'"
             D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D0, "") = False Then
                MensajeError "Usuario YA Existe"
                Campo(1).Text = ""
                Campo(1).SetFocus
                Exit Sub
             End If
          End If
       End If
       '----- Valido que no exista el Password y el Usuario en Caso de ALTA
       If SwGraba = 1 Then
          Set D0 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "' AND " & _
                                                                 "CPassword = '" & Encripta(Campo(2).Text, "E") & "'"
          D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D0, "") = False Then
             MensajeError "Password y Usuario YA Existen"
             Campo(1).Text = ""
             Campo(2).Text = ""
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       '----- Valido que no exista el Password y el Usuario en Caso de CAMBIO
       If SwGraba = 3 Then
          If UsuarioORIGINAL <> Campo(1).Text Or PasswordORIGINAL <> Campo(2).Text Then
             Set D0 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & Campo(1).Text & "' AND " & _
                                                                    "CPassword = '" & Encripta(Campo(2).Text, "E") & "'"
             D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D0, "") = False Then
                MensajeError "Password y Usuario YA Existen"
                Campo(1).Text = ""
                Campo(2).Text = ""
                Campo(1).SetFocus
                Exit Sub
             End If
          End If
       End If
    End If
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Valido el Número de Usuario
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Debe de existir el Número de Usuario"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que no exista el Número de Usuario
                Set D0 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE NoUsuario = " & Val(Campo(0).Text)
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   MensajeError "Número de Usuario YA Existen"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Grabo Datos Generales
                   KeyFind = Val(Campo(0).Text)
                   Sql = "INSERT INTO SICAECatalogoUsuariosGeneral(NoUsuario, Usuario, CPassword, NombreUsuario, Perfil, Actividad, CambioCaja, FechaAlta, FechaUM) " & _
                         "VALUES(" & Val(Campo(0).Text) & ", '" & Campo(1).Text & "', '" & Trim(Encripta(Campo(2).Text, "E")) & "', '" & Campo(3).Text & "', " & Val(Left(Perfil.Text, 2)) & ", " & Actividad.Value & ", " & Caja.Value & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                   SCONEXION.Execute (Sql)
                   '----- Grabo Datos Detalle
                   GrabaDetalle
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Actualizo Datos Generales
                   Sql = "UPDATE SICAECatalogoUsuariosGeneral SET Usuario = '" & Campo(1) & "', " & _
                                                                 "NombreUsuario = '" & Campo(3).Text & "', " & _
                                                                 "CPassword = '" & Trim(Encripta(Campo(2).Text, "E")) & "', " & _
                                                                 "Perfil = " & Val(Left(Perfil.Text, 2)) & ", " & _
                                                                 "Actividad = " & Actividad.Value & ", " & _
                                                                 "CambioCaja = " & Caja.Value & " " & _
                                                                 "WHERE NoUsuario = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                   '----- Grabo Datos Detalle
                   GrabaDetalle
                Else
                   Campo(1).SetFocus
                   Exit Sub
                End If
    End Select
    '----- Se Refresca Query
    Refresca
    '----- Regreso Cambio
    SwBuscar = 1
    If SwGraba = 1 Or SwGraba = 3 Then
       Data0.Recordset.MoveFirst
       Data0.Recordset.Find "NoUsuario = " & KeyFind
    End If
    SwBuscar = 0
    DesactivaCampos
    Inicializa
    Inicio
    LlenaCampos
    SwGraba = 0
    Estatus.Caption = ""
    Buscar.Text = ""
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub OAlfabetico_Click()
    '----- Orden del Catálogo Alfabético
    Screen.MousePointer = 11
    Set D0 = New ADODB.Recordset
    D0.Open SqlALF, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data0.Recordset = D0
    Screen.MousePointer = 0
    Buscar.Text = ""
    Buscar.SetFocus
End Sub
Private Sub ONumerico_Click()
    '----- Orden del Catálogo Numérico o Clave
    Screen.MousePointer = 11
    Set D0 = New ADODB.Recordset
    D0.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data0.Recordset = D0
    Screen.MousePointer = 0
    Buscar.Text = ""
    Buscar.SetFocus
End Sub
Private Sub Opciones_DblClick()
    '----- Marcar / Desmarcar
    If SwGraba <> 0 And Val(Left(Perfil.Text, 2)) = 8 Then
       If Datavacio(Data1.Recordset, "") = False Then
          '----- Mantengo Valores de la Opción
          O1 = Data1.Recordset!Opcion
          O2 = Data1.Recordset!SOpcion
          O3 = Data1.Recordset!SSOpcion
          O4 = Data1.Recordset!SSSOpcion
          O5 = Data1.Recordset!SSSSOpcion
          If Data1.Recordset!Marca = "S" Then
             Sql = "UPDATE OpcionesBUFFER SET Marca = 'N' WHERE Sistema = 1 AND Opcion = " & O1 & " AND SOpcion = " & O2 & " AND SSOpcion = " & O3 & " AND SSSOpcion = " & O4 & " AND SSSSOpcion = " & O5
             SBUFFER.Execute (Sql)
          Else
             Sql = "UPDATE OpcionesBUFFER SET Marca = 'S' WHERE Sistema = 1 AND Opcion = " & O1 & " AND SOpcion = " & O2 & " AND SSOpcion = " & O3 & " AND SSSOpcion = " & O4 & " AND SSSSOpcion = " & O5
             SBUFFER.Execute (Sql)
          End If
       End If
       '----- Refresco Datos del Grid
       RefrescoBuffer
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Sistema = " & 2
       Data1.Recordset.Find "Opcion = " & O1
       Data1.Recordset.Find "SOpcion = " & O2
       Data1.Recordset.Find "SSOpcion = " & O3
       Data1.Recordset.Find "SSSOpcion = " & O4
       Data1.Recordset.Find "SSSSOpcion = " & O5
    End If
    Opciones.SetFocus
End Sub
Private Sub Opciones_GotFocus()
    Opciones.BackColor = YELLOW
End Sub
Private Sub Opciones_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       '----- ENTER para marcaje
       KeyCode = 0
       Opciones_DblClick
    End If
End Sub
Private Sub Opciones_LostFocus()
    Opciones.BackColor = WHITE
End Sub
Private Sub Perfil_Click()
    If SwGraba = 1 Or SwGraba = 3 Then
       '----- Creo Perfil de Usuario
       CreaOpciones Val(Left(Perfil.Text, 2))
    End If
End Sub
Private Sub Perfil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Perfil_KeyPress(KeyAscii As Integer)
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
    Screen.MousePointer = 11
    Set D0 = New ADODB.Recordset
    If ONumerico.Value = True Then
       D0.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Else
       D0.Open SqlALF, SCONEXION, adOpenKeyset, adLockOptimistic
    End If
    Set Data0.Recordset = D0
    Screen.MousePointer = 0
End Sub
Private Sub RefrescoBuffer()
    '----- Refresco Buffer
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM OpcionesBUFFER WHERE Sistema = 1 ORDER BY Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub CargaDetalle()
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM OpcionesBUFFER")
    '----- Se Cargan Opciones del Usuario
    Screen.MousePointer = 11
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoUsuariosDetalle WHERE NoUsuario = " & Val(Campo(0).Text)
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- Inserto Buffer
             Sql = "INSERT INTO OpcionesBUFFER(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Marca) " & _
                   "VALUES(" & D5!Sistema & ", " & D5!Opcion & ", " & D5!SOpcion & ", " & D5!SSOpcion & ", " & D5!SSSOpcion & ", " & D5!SSSSOpcion & ", '" & D5!NombreOpcion & "', '" & D5!Marca & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Refresco Datos del Grid
    RefrescoBuffer
    Opciones.Enabled = True
    Screen.MousePointer = 0
End Sub
Private Sub GrabaDetalle()
    '----- Elimino Datos Anteriores
    If SwGraba = 3 Then
       Sql = "DELETE FROM SICAECatalogoUsuariosDetalle WHERE NoUsuario = " & Val(Campo(0).Text)
       SCONEXION.Execute (Sql)
    End If
    '----- Grabo el Buffer
    Screen.MousePointer = 11
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM OpcionesBUFFER ORDER BY Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion"
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Cargo Opciones Originales
             Sql = "INSERT INTO SICAECatalogoUsuariosDetalle(Sistema, NoUsuario, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Marca) " & _
                   "VALUES(" & D5!Sistema & ", " & Val(Campo(0).Text) & ", " & D5!Opcion & ", " & D5!SOpcion & ", " & D5!SSOpcion & ", " & D5!SSSOpcion & ", " & D5!SSSSOpcion & ", '" & D5!NombreOpcion & "', '" & D5!Marca & "')"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
End Sub
Private Sub CreaOpciones(P As Integer)
    '----- Cargo Opciones
    Screen.MousePointer = 11
    '----- Elimino Buffer Original
    SBUFFER.Execute ("DELETE FROM OpcionesBuffer")
    '----- Creo Buffer con Opciones
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Perfil" & Format(P, "00") & " AS SPerfil, * FROM SICAECatalogoOpcionesSistemas"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- Cargo Opciones de Tabla
             Sql = "INSERT INTO OpcionesBuffer(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Marca) " & _
                   "VALUES(" & D5!Sistema & ", " & D5!Opcion & ", " & D5!SOpcion & ", " & D5!SSOpcion & ", " & D5!SSSOpcion & ", " & D5!SSSSOpcion & ", '" & D5!NombreOpcion & "', '" & D5!SPerfil & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Refresco Datos del Grid de Opciones
    RefrescoBuffer
    Screen.MousePointer = 0
End Sub
