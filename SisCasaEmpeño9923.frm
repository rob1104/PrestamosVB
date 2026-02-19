VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBCapturaCaja 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Registro de Caja"
   ClientHeight    =   6615
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4140
   Icon            =   "SisCasaEmpeño9923.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6615
   ScaleWidth      =   4140
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   60
      Top             =   6840
      Width           =   2475
      _ExtentX        =   4366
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
      Caption         =   "Data2"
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
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1440
      TabIndex        =   2
      Top             =   6060
      Width           =   1335
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   60
      TabIndex        =   1
      Top             =   6060
      Width           =   1335
   End
   Begin MSDataGridLib.DataGrid DRefrendos 
      Bindings        =   "SisCasaEmpeño9923.frx":030A
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   4035
      _ExtentX        =   7117
      _ExtentY        =   10398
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
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "Usuario"
         Caption         =   "Usuario de Caja"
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
         Locked          =   -1  'True
         BeginProperty Column00 
            Locked          =   -1  'True
            ColumnWidth     =   3449.764
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "MBCapturaCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaCaja
'   ARCHIVO     : SisCasaEmpéño9923.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE SOLICITUD DE CAJA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Aceptar Usuario
    UsuarioPASO = Data2.Recordset!Usuario
    Unload Me
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    UsuarioPASO = ""
    Unload Me
End Sub
Private Sub DRefrendos_DblClick()
    Aceptar_Click
End Sub
Private Sub DRefrendos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Aceptar.SetFocus
    End If
End Sub
Private Sub Form_Load()
    '----- Cargo Usuarios de Caja
    Screen.MousePointer = 11
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 ORDER BY Usuario"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    DRefrendos.BackColor = YELLOW
    Screen.MousePointer = 0
End Sub
