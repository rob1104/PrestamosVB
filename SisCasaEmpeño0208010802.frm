VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form MBUtileriasProcesosHistorialCliente 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Procesos: Historial del Cliente"
   ClientHeight    =   9540
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   13260
   Icon            =   "SisCasaEmpeño0208010802.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9540
   ScaleWidth      =   13260
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton LimpiarDatos 
      Caption         =   "&Limpiar Datos"
      Height          =   615
      Left            =   11940
      Picture         =   "SisCasaEmpeño0208010802.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   45
      TabStop         =   0   'False
      ToolTipText     =   "Limpiar Datos"
      Top             =   960
      Width           =   1275
   End
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   3120
      Top             =   9840
      Width           =   2175
      _ExtentX        =   3836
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
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   900
      Top             =   9840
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
   Begin VB.Frame FCaptura 
      Height          =   675
      Left            =   60
      TabIndex        =   7
      Top             =   900
      Width           =   11835
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   7920
         Picture         =   "SisCasaEmpeño0208010802.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   5460
         Picture         =   "SisCasaEmpeño0208010802.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   720
         Width           =   315
      End
      Begin VB.ComboBox TipoConsulta 
         Height          =   315
         Left            =   1320
         TabIndex        =   0
         Top             =   240
         Width           =   1935
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   4200
         TabIndex        =   1
         Top             =   240
         Width           =   7455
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
         Left            =   4200
         TabIndex        =   2
         Top             =   720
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
         Left            =   6660
         TabIndex        =   4
         Top             =   720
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
         Caption         =   "A Fecha:"
         Height          =   195
         Index           =   1
         Left            =   5940
         TabIndex        =   13
         Top             =   780
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "De Fecha:"
         Height          =   195
         Index           =   0
         Left            =   3420
         TabIndex        =   12
         Top             =   780
         Width           =   1155
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Consulta:"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label LBuscar 
         Caption         =   "Buscar:"
         Height          =   195
         Left            =   3540
         TabIndex        =   8
         Top             =   300
         Width           =   1275
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   13260
      _ExtentX        =   23389
      _ExtentY        =   1535
      ButtonWidth     =   3096
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Consultar Historial del Cliente"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "    F9 Salir    "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   12
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   9720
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
            Picture         =   "SisCasaEmpeño0208010802.frx":0C28
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":1502
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":181C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":1B36
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":1E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":216A
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":2484
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":279E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":2AB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":3392
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":36AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010802.frx":3AFE
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame FDatos 
      Height          =   7935
      Left            =   60
      TabIndex        =   11
      Top             =   1620
      Width           =   13155
      Begin TabDlg.SSTab Folder 
         Height          =   7635
         Left            =   2040
         TabIndex        =   14
         Top             =   180
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   13467
         _Version        =   393216
         Style           =   1
         Tab             =   2
         TabHeight       =   520
         TabCaption(0)   =   "   Datos Generales   "
         TabPicture(0)   =   "SisCasaEmpeño0208010802.frx":3E18
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "FrameTipoPrestamo(3)"
         Tab(0).Control(1)=   "DPagos"
         Tab(0).Control(2)=   "LDescripcion"
         Tab(0).Control(3)=   "LBoletinado(0)"
         Tab(0).Control(4)=   "LFechaProrroga"
         Tab(0).Control(5)=   "LFolioProrroga"
         Tab(0).Control(6)=   "Label8"
         Tab(0).Control(7)=   "LFolioEnajenacion"
         Tab(0).Control(8)=   "LFechaEnajenacion"
         Tab(0).Control(9)=   "LMotivo"
         Tab(0).Control(10)=   "LTotalPrestaPresta"
         Tab(0).Control(11)=   "LFolio"
         Tab(0).Control(12)=   "LFolioReestructuracion"
         Tab(0).Control(13)=   "LFolioAbonoCapital"
         Tab(0).Control(14)=   "LAbonoCapital"
         Tab(0).Control(15)=   "LUsuario"
         Tab(0).Control(16)=   "LPInteres"
         Tab(0).Control(17)=   "Label7"
         Tab(0).Control(18)=   "LTotal"
         Tab(0).Control(19)=   "LComision"
         Tab(0).Control(20)=   "LEstatus(0)"
         Tab(0).Control(21)=   "LCategoria"
         Tab(0).Control(22)=   "LFechaBoleta"
         Tab(0).Control(23)=   "LPrestamo"
         Tab(0).Control(24)=   "LNoCliente"
         Tab(0).Control(25)=   "LPagos"
         Tab(0).Control(26)=   "LPeriodo"
         Tab(0).Control(27)=   "LMeses"
         Tab(0).Control(28)=   "LBolsa"
         Tab(0).Control(29)=   "LIdentificacion"
         Tab(0).Control(30)=   "LCliente(0)"
         Tab(0).Control(31)=   "Label9(0)"
         Tab(0).Control(32)=   "Label11"
         Tab(0).Control(33)=   "Label13"
         Tab(0).Control(34)=   "Label9(1)"
         Tab(0).Control(35)=   "Label9(6)"
         Tab(0).Control(36)=   "Label9(4)"
         Tab(0).Control(37)=   "Label9(5)"
         Tab(0).Control(38)=   "Label9(2)"
         Tab(0).Control(39)=   "Label9(10)"
         Tab(0).Control(40)=   "Label9(3)"
         Tab(0).Control(41)=   "Label9(9)"
         Tab(0).Control(42)=   "Label9(11)"
         Tab(0).Control(43)=   "Label9(12)"
         Tab(0).Control(44)=   "FPP"
         Tab(0).Control(45)=   "AC"
         Tab(0).Control(46)=   "Label9(13)"
         Tab(0).Control(47)=   "LFolioCambiate"
         Tab(0).Control(48)=   "FCF"
         Tab(0).Control(49)=   "Label9(18)"
         Tab(0).Control(50)=   "Label9(19)"
         Tab(0).ControlCount=   51
         TabCaption(1)   =   "   Historia General del Cliente   "
         TabPicture(1)   =   "SisCasaEmpeño0208010802.frx":3E34
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FrameTipoPrestamo(1)"
         Tab(1).Control(1)=   "LBoletinado(1)"
         Tab(1).Control(2)=   "LEstatus(1)"
         Tab(1).Control(3)=   "Historial(1)"
         Tab(1).Control(4)=   "Historial(0)"
         Tab(1).Control(5)=   "LCliente(1)"
         Tab(1).Control(6)=   "Label3"
         Tab(1).Control(7)=   "Label1"
         Tab(1).Control(8)=   "Label9(7)"
         Tab(1).Control(9)=   "Label9(14)"
         Tab(1).ControlCount=   10
         TabCaption(2)   =   "   Desglose de Pagos   "
         TabPicture(2)   =   "SisCasaEmpeño0208010802.frx":3E50
         Tab(2).ControlEnabled=   -1  'True
         Tab(2).Control(0)=   "Label9(15)"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).Control(1)=   "Label9(8)"
         Tab(2).Control(1).Enabled=   0   'False
         Tab(2).Control(2)=   "Label4"
         Tab(2).Control(2).Enabled=   0   'False
         Tab(2).Control(3)=   "LCliente(2)"
         Tab(2).Control(3).Enabled=   0   'False
         Tab(2).Control(4)=   "LEstatus(2)"
         Tab(2).Control(4).Enabled=   0   'False
         Tab(2).Control(5)=   "LBoletinado(2)"
         Tab(2).Control(5).Enabled=   0   'False
         Tab(2).Control(6)=   "DesglosePagos"
         Tab(2).Control(6).Enabled=   0   'False
         Tab(2).Control(7)=   "FrameTipoPrestamo(2)"
         Tab(2).Control(7).Enabled=   0   'False
         Tab(2).ControlCount=   8
         Begin VB.Frame FrameTipoPrestamo 
            Height          =   975
            Index           =   3
            Left            =   -74820
            TabIndex        =   88
            Top             =   480
            Width           =   10635
            Begin VB.Label LTipoPrestamo 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Arial Black"
                  Size            =   12
                  Charset         =   0
                  Weight          =   900
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000080FF&
               Height          =   375
               Index           =   3
               Left            =   420
               TabIndex        =   89
               Top             =   360
               Width           =   9855
            End
         End
         Begin VB.Frame FrameTipoPrestamo 
            Height          =   795
            Index           =   2
            Left            =   180
            TabIndex        =   86
            Top             =   420
            Width           =   10575
            Begin VB.CommandButton Imprime 
               Caption         =   "&Imprime Desglose de Pagos"
               Height          =   495
               Left            =   120
               TabIndex        =   90
               Top             =   180
               Width           =   2715
            End
            Begin VB.Label LTipoPrestamo 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Arial Black"
                  Size            =   12
                  Charset         =   0
                  Weight          =   900
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000080FF&
               Height          =   375
               Index           =   2
               Left            =   3120
               TabIndex        =   87
               Top             =   240
               Width           =   7155
            End
         End
         Begin VB.Frame FrameTipoPrestamo 
            Height          =   795
            Index           =   1
            Left            =   -74880
            TabIndex        =   84
            Top             =   420
            Width           =   10755
            Begin VB.Label LTipoPrestamo 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Arial Black"
                  Size            =   12
                  Charset         =   0
                  Weight          =   900
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000080FF&
               Height          =   375
               Index           =   1
               Left            =   420
               TabIndex        =   85
               Top             =   240
               Width           =   9975
            End
         End
         Begin VB.Frame FrameTipoPrestamo 
            Height          =   915
            Index           =   0
            Left            =   -74820
            TabIndex        =   82
            Top             =   480
            Width           =   10275
            Begin VB.Label LTipoPrestamo 
               Alignment       =   1  'Right Justify
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000080FF&
               Height          =   255
               Index           =   0
               Left            =   420
               TabIndex        =   83
               Top             =   360
               Width           =   9615
            End
         End
         Begin MSDataGridLib.DataGrid DPagos 
            Bindings        =   "SisCasaEmpeño0208010802.frx":3E6C
            Height          =   1875
            Left            =   -74880
            TabIndex        =   16
            Top             =   5640
            Width           =   10635
            _ExtentX        =   18759
            _ExtentY        =   3307
            _Version        =   393216
            BackColor       =   16777215
            ForeColor       =   0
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
            ColumnCount     =   8
            BeginProperty Column00 
               DataField       =   "NoPago"
               Caption         =   "Pago"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   2058
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column01 
               DataField       =   "DFechaVencimiento"
               Caption         =   "Fecha Vence"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "dd-MMM-yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   2058
                  SubFormatType   =   3
               EndProperty
            EndProperty
            BeginProperty Column02 
               DataField       =   "SaldoInicial"
               Caption         =   "Saldo Inicial"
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
            BeginProperty Column03 
               DataField       =   "Capital"
               Caption         =   "Capital"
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
            BeginProperty Column04 
               DataField       =   "Interes"
               Caption         =   "Comisión"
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
            BeginProperty Column05 
               DataField       =   "SaldoFinal"
               Caption         =   "Saldo Final"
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
            BeginProperty Column06 
               DataField       =   "PagoFijo"
               Caption         =   "Pago"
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
            BeginProperty Column07 
               DataField       =   "Estatus"
               Caption         =   "Estatus"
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
               BeginProperty Column00 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   840.189
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   1470.047
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1425.26
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1305.071
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1425.26
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1365.165
               EndProperty
               BeginProperty Column06 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1244.976
               EndProperty
               BeginProperty Column07 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   720
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid DesglosePagos 
            Bindings        =   "SisCasaEmpeño0208010802.frx":3E80
            Height          =   4935
            Left            =   180
            TabIndex        =   46
            Top             =   2580
            Width           =   10635
            _ExtentX        =   18759
            _ExtentY        =   8705
            _Version        =   393216
            AllowUpdate     =   0   'False
            BackColor       =   16777215
            ForeColor       =   0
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
            ColumnCount     =   9
            BeginProperty Column00 
               DataField       =   "NoPago"
               Caption         =   "Pago"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   2058
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column01 
               DataField       =   "DFechaVencimiento"
               Caption         =   "Fecha Vence"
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
               DataField       =   "PagoFijo"
               Caption         =   "Pago a Realizar"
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
            BeginProperty Column03 
               DataField       =   "DFechaPago"
               Caption         =   "Fecha Pago"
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
            BeginProperty Column04 
               DataField       =   "PagoRealizado"
               Caption         =   "Pago Realizado"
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
            BeginProperty Column05 
               DataField       =   "Estatus"
               Caption         =   "Estatus"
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
            BeginProperty Column06 
               DataField       =   "DiasVencidos"
               Caption         =   "DV"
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
            BeginProperty Column07 
               DataField       =   "Recargos"
               Caption         =   "Recargos"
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
            BeginProperty Column08 
               DataField       =   "Usuario"
               Caption         =   "Usuario"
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
                  ColumnWidth     =   540.284
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   1184.882
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1230.236
               EndProperty
               BeginProperty Column03 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   1200.189
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1319.811
               EndProperty
               BeginProperty Column05 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   615.118
               EndProperty
               BeginProperty Column06 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   420.095
               EndProperty
               BeginProperty Column07 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1049.953
               EndProperty
               BeginProperty Column08 
                  Locked          =   -1  'True
                  ColumnWidth     =   2204.788
               EndProperty
            EndProperty
         End
         Begin VB.TextBox LDescripcion 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   975
            Left            =   -73740
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   15
            Top             =   4500
            Width           =   9495
         End
         Begin VB.Label LBoletinado 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   2
            Left            =   9600
            TabIndex        =   81
            Top             =   1320
            Width           =   1215
         End
         Begin VB.Label LBoletinado 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   -65400
            TabIndex        =   80
            Top             =   1320
            Width           =   1275
         End
         Begin VB.Label LBoletinado 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   0
            Left            =   -65400
            TabIndex        =   79
            Top             =   1980
            Width           =   1215
         End
         Begin VB.Label LFechaProrroga 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -66000
            TabIndex        =   78
            Top             =   4140
            Width           =   1815
         End
         Begin VB.Label LFolioProrroga 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -67500
            TabIndex        =   77
            Top             =   4140
            Width           =   1455
         End
         Begin VB.Label Label8 
            Caption         =   "Plazo:"
            Height          =   195
            Left            =   -68280
            TabIndex        =   76
            Top             =   4200
            Width           =   1455
         End
         Begin VB.Label LFolioEnajenacion 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -69720
            TabIndex        =   74
            Top             =   4140
            Width           =   1335
         End
         Begin VB.Label LFechaEnajenacion 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73020
            TabIndex        =   72
            Top             =   4140
            Width           =   1515
         End
         Begin VB.Label LEstatus 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   2
            Left            =   840
            TabIndex        =   70
            Top             =   1680
            Width           =   9975
         End
         Begin VB.Label LEstatus 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   -74160
            TabIndex        =   68
            Top             =   1680
            Width           =   10035
         End
         Begin VB.Label LMotivo 
            Caption         =   "Descripción:"
            Height          =   195
            Left            =   -74820
            TabIndex        =   26
            Top             =   4560
            Width           =   2115
         End
         Begin VB.Label LTotalPrestaPresta 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -66000
            TabIndex        =   67
            Top             =   3420
            Width           =   1815
         End
         Begin VB.Label LFolio 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73560
            TabIndex        =   65
            Top             =   1620
            Width           =   1215
         End
         Begin VB.Label LFolioReestructuracion 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -66000
            TabIndex        =   64
            Top             =   3780
            Width           =   1815
         End
         Begin VB.Label LFolioAbonoCapital 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73020
            TabIndex        =   62
            Top             =   3780
            Width           =   1515
         End
         Begin VB.Label LAbonoCapital 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73560
            TabIndex        =   61
            Top             =   3780
            Width           =   435
         End
         Begin VB.Label Historial 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   4935
            Index           =   1
            Left            =   -74940
            TabIndex        =   40
            Top             =   2580
            Width           =   5355
         End
         Begin VB.Label Historial 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   4935
            Index           =   0
            Left            =   -69540
            TabIndex        =   39
            Top             =   2580
            Width           =   5415
         End
         Begin VB.Label LUsuario 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -66600
            TabIndex        =   56
            Top             =   3060
            Width           =   2415
         End
         Begin VB.Label LPInteres 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -66600
            TabIndex        =   55
            Top             =   3420
            Width           =   555
         End
         Begin VB.Label Label7 
            Caption         =   "% Comisión:"
            Height          =   195
            Left            =   -67620
            TabIndex        =   54
            Top             =   3480
            Width           =   915
         End
         Begin VB.Label LTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73560
            TabIndex        =   52
            Top             =   3420
            Width           =   1695
         End
         Begin VB.Label LComision 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73560
            TabIndex        =   50
            Top             =   3060
            Width           =   1695
         End
         Begin VB.Label LCliente 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   2
            Left            =   840
            TabIndex        =   48
            Top             =   1320
            Width           =   8715
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "P A G O S    R E A L I Z A D O S"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   435
            Left            =   180
            TabIndex        =   47
            Top             =   2100
            Width           =   10635
         End
         Begin VB.Label LCliente 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   -74160
            TabIndex        =   43
            Top             =   1320
            Width           =   8715
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Historia de TRADICIONAL"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   375
            Left            =   -74940
            TabIndex        =   42
            Top             =   2160
            Width           =   5355
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Historia de PAGOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   375
            Left            =   -69540
            TabIndex        =   41
            Top             =   2160
            Width           =   5415
         End
         Begin VB.Label LEstatus 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   0
            Left            =   -70980
            TabIndex        =   28
            Top             =   2700
            Width           =   6795
         End
         Begin VB.Label LCategoria 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -70980
            TabIndex        =   27
            Top             =   3060
            Width           =   3195
         End
         Begin VB.Label LFechaBoleta 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -70980
            TabIndex        =   25
            Top             =   3420
            Width           =   3195
         End
         Begin VB.Label LPrestamo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73560
            TabIndex        =   24
            Top             =   2700
            Width           =   1695
         End
         Begin VB.Label LNoCliente 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -65400
            TabIndex        =   23
            Top             =   1620
            Width           =   1215
         End
         Begin VB.Label LPagos 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -67680
            TabIndex        =   22
            Top             =   2340
            Width           =   555
         End
         Begin VB.Label LPeriodo 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -65940
            TabIndex        =   21
            Top             =   2340
            Width           =   1755
         End
         Begin VB.Label LMeses 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -70980
            TabIndex        =   20
            Top             =   2340
            Width           =   1815
         End
         Begin VB.Label LBolsa 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73560
            TabIndex        =   19
            Top             =   2340
            Width           =   1695
         End
         Begin VB.Label LIdentificacion 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -73560
            TabIndex        =   18
            Top             =   1980
            Width           =   8055
         End
         Begin VB.Label LCliente 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   0
            Left            =   -71520
            TabIndex        =   17
            Top             =   1620
            Width           =   6015
         End
         Begin VB.Label Label9 
            Caption         =   "Cliente:"
            Height          =   195
            Index           =   0
            Left            =   -72180
            TabIndex        =   29
            Top             =   1680
            Width           =   1575
         End
         Begin VB.Label Label11 
            Caption         =   "Identificación:"
            Height          =   195
            Left            =   -74820
            TabIndex        =   30
            Top             =   2040
            Width           =   1575
         End
         Begin VB.Label Label13 
            Caption         =   "No. Bolsa:"
            Height          =   195
            Left            =   -74820
            TabIndex        =   31
            Top             =   2400
            Width           =   1575
         End
         Begin VB.Label Label9 
            Caption         =   "Plazo:"
            Height          =   195
            Index           =   1
            Left            =   -71760
            TabIndex        =   32
            Top             =   2400
            Width           =   1335
         End
         Begin VB.Label Label9 
            Caption         =   "Estatus:"
            Height          =   195
            Index           =   6
            Left            =   -71760
            TabIndex        =   33
            Top             =   2760
            Width           =   1335
         End
         Begin VB.Label Label9 
            Caption         =   "Préstamo:"
            Height          =   195
            Index           =   4
            Left            =   -74820
            TabIndex        =   35
            Top             =   2760
            Width           =   1875
         End
         Begin VB.Label Label9 
            Caption         =   "Fecha:"
            Height          =   195
            Index           =   5
            Left            =   -71760
            TabIndex        =   36
            Top             =   3480
            Width           =   1875
         End
         Begin VB.Label Label9 
            Caption         =   "Número de Pagos:"
            Height          =   195
            Index           =   2
            Left            =   -69060
            TabIndex        =   38
            Top             =   2400
            Width           =   1515
         End
         Begin VB.Label Label9 
            Caption         =   "Categoría:"
            Height          =   195
            Index           =   10
            Left            =   -71760
            TabIndex        =   37
            Top             =   3120
            Width           =   1935
         End
         Begin VB.Label Label9 
            Caption         =   "Tipo de Pago:"
            Height          =   195
            Index           =   3
            Left            =   -67080
            TabIndex        =   34
            Top             =   2400
            Width           =   1875
         End
         Begin VB.Label Label9 
            Caption         =   "Cliente:"
            Height          =   195
            Index           =   7
            Left            =   -74880
            TabIndex        =   44
            Top             =   1380
            Width           =   975
         End
         Begin VB.Label Label9 
            Caption         =   "Cliente:"
            Height          =   195
            Index           =   8
            Left            =   180
            TabIndex        =   49
            Top             =   1380
            Width           =   1035
         End
         Begin VB.Label Label9 
            Caption         =   "Comisión:"
            Height          =   195
            Index           =   9
            Left            =   -74820
            TabIndex        =   51
            Top             =   3120
            Width           =   1875
         End
         Begin VB.Label Label9 
            Caption         =   "Total a Pagar:"
            Height          =   195
            Index           =   11
            Left            =   -74820
            TabIndex        =   53
            Top             =   3480
            Width           =   1875
         End
         Begin VB.Label Label9 
            Caption         =   "Usuario:"
            Height          =   195
            Index           =   12
            Left            =   -67620
            TabIndex        =   57
            Top             =   3120
            Width           =   1515
         End
         Begin VB.Label FPP 
            Caption         =   "ReEstructura de Préstamo:"
            Height          =   195
            Left            =   -68280
            TabIndex        =   58
            Top             =   3840
            Width           =   2535
         End
         Begin VB.Label AC 
            Caption         =   "Abono a Capital:"
            Height          =   195
            Left            =   -74820
            TabIndex        =   59
            Top             =   3840
            Width           =   1635
         End
         Begin VB.Label Label9 
            Caption         =   "Folio:"
            Height          =   195
            Index           =   13
            Left            =   -74820
            TabIndex        =   66
            Top             =   1680
            Width           =   1875
         End
         Begin VB.Label LFolioCambiate 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   -69720
            TabIndex        =   63
            Top             =   3780
            Width           =   1335
         End
         Begin VB.Label FCF 
            Caption         =   "Folio Cambio (F/T):"
            Height          =   195
            Left            =   -71340
            TabIndex        =   60
            Top             =   3840
            Width           =   1935
         End
         Begin VB.Label Label9 
            Caption         =   "Estatus:"
            Height          =   195
            Index           =   14
            Left            =   -74880
            TabIndex        =   69
            Top             =   1740
            Width           =   1335
         End
         Begin VB.Label Label9 
            Caption         =   "Estatus:"
            Height          =   195
            Index           =   15
            Left            =   180
            TabIndex        =   71
            Top             =   1740
            Width           =   1335
         End
         Begin VB.Label Label9 
            Caption         =   "Fecha de Adjudicación:"
            Height          =   195
            Index           =   18
            Left            =   -74820
            TabIndex        =   73
            Top             =   4200
            Width           =   1875
         End
         Begin VB.Label Label9 
            Caption         =   "Folio de Adjudicación:"
            Height          =   195
            Index           =   19
            Left            =   -71340
            TabIndex        =   75
            Top             =   4200
            Width           =   1635
         End
      End
      Begin MSDataGridLib.DataGrid DFolios 
         Bindings        =   "SisCasaEmpeño0208010802.frx":3E94
         Height          =   7635
         Left            =   60
         TabIndex        =   6
         Top             =   180
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   13467
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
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
            DataField       =   "Folio"
            Caption         =   "Folio"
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
            MarqueeStyle    =   1
            ScrollBars      =   2
            BeginProperty Column00 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1289.764
            EndProperty
         EndProperty
      End
   End
   Begin MSAdodcLib.Adodc Data3 
      Height          =   330
      Left            =   5460
      Top             =   9840
      Width           =   2175
      _ExtentX        =   3836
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
      Caption         =   "Data3"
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
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   2
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasProcesosHistorialCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasProcesosHistorialCliente
'   ARCHIVO     : SisCasaEmpeño0208010802.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PROCESOS: HISTORIAL DEL CLIENTE
'   FECHA INICIO: 28-FEB-2011
'   FECHA U.MOD.: 06-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VUsuarioPago As String
Dim VFechaPago As String
Dim VPagoRealizado As Double
Dim VDiasVencidos As Integer
Dim VRecargos As Double
Dim VClienteIdentificacion As String
Dim VTipoPrestamo As String
Dim VImporte As Double
Dim VFechaPlazo As String
Dim VPInteres As Double
Dim VPeriodo As Integer
Dim VCB As String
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
       Opciones_Click 1
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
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

Private Sub DFolios_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Folder.SetFocus
    End If
End Sub
Private Sub DFolios_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    '----- Despliego Datos de la Boleta
    If Datavacio(Data1.Recordset, "") = False Then
       Screen.MousePointer = 11
       '----- Obtengo Datos del Cliente
       VClienteIdentificacion = DameNombreClienteIdentificacion(Data1.Recordset!NoCliente)
       '----- Datos Generales de Boletas
       VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
       VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
       VPInteres = IIf(IsNull(Data1.Recordset!PInteres), 0, Data1.Recordset!PInteres)
       LFolio.Caption = IIf(IsNull(Data1.Recordset!folio), 0, Data1.Recordset!folio)
       LNoCliente.Caption = IIf(IsNull(Data1.Recordset!NoCliente), 0, Data1.Recordset!NoCliente)
       LCliente(0).Caption = Mid(VClienteIdentificacion, 1, 60)
       LCliente(1).Caption = Mid(VClienteIdentificacion, 1, 60)
       LCliente(2).Caption = Mid(VClienteIdentificacion, 1, 60)
       LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
       LBolsa.Caption = IIf(IsNull(Data1.Recordset!NoBolsa), 0, Data1.Recordset!NoBolsa)
       LFechaBoleta.Caption = IIf(IsNull(Data1.Recordset!FechaBoleta), "", Format(Mid(Data1.Recordset!FechaBoleta, 7, 2) + "/" + Mid(Data1.Recordset!FechaBoleta, 5, 2) + "/" + Mid(Data1.Recordset!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
       LPrestamo.Caption = IIf(IsNull(Data1.Recordset!Prestamo), "$0.00", Format(Data1.Recordset!Prestamo, "$##,###,##0.00"))
       LComision.Caption = IIf(IsNull(Data1.Recordset!Interes), "$0.00", Format(Data1.Recordset!Interes, "$##,###,##0.00"))
       LTotal.Caption = Format(IIf(IsNull(Data1.Recordset!Prestamo), 0, Data1.Recordset!Prestamo) + IIf(IsNull(Data1.Recordset!Interes), 0, Data1.Recordset!Interes), "$##,###,##0.00")
       LPInteres.Caption = IIf(IsNull(Data1.Recordset!PInteres), 0, Data1.Recordset!PInteres)
       LCategoria.Caption = DameNombreCategoria(Data1.Recordset!NoCategoria)
       LDescripcion.Text = DameDescripcionBoleta(Data1.Recordset!NoSucursal, Data1.Recordset!folio)
       LEstatus(0).Caption = DameEstatusBoleta(VEstatusBoleta)
       LEstatus(1).Caption = DameEstatusBoleta(VEstatusBoleta)
       LEstatus(2).Caption = DameEstatusBoleta(VEstatusBoleta)
       LUsuario.Caption = DameUsuario(Data1.Recordset!NoUsuario)
       LFechaEnajenacion.Caption = IIf(IsNull(Data1.Recordset!FechaEnajenacion), "", IIf(Len(Trim(Data1.Recordset!FechaEnajenacion)) <> 0, Format(Mid(Data1.Recordset!FechaEnajenacion, 7, 2) + "/" + Mid(Data1.Recordset!FechaEnajenacion, 5, 2) + "/" + Mid(Data1.Recordset!FechaEnajenacion, 1, 4), "dd-mmm-yyyy"), "NO ADJUDICADA"))
       LFolioEnajenacion.Caption = IIf(IsNull(Data1.Recordset!FolioEnajenacion), 0, Data1.Recordset!FolioEnajenacion)
       VCB = EsClienteBoletinado(LCliente(0).Caption)
       If Left(VCB, 1) = "S" Then
          LBoletinado(0).Caption = "BOL"
          LBoletinado(0).ForeColor = NARANJA
          LBoletinado(1).Caption = "BOL"
          LBoletinado(1).ForeColor = NARANJA
          LBoletinado(2).Caption = "BOL"
          LBoletinado(2).ForeColor = NARANJA
       Else
          LBoletinado(0).Caption = "NO BOL"
          LBoletinado(0).ForeColor = BLACK
          LBoletinado(1).Caption = "NO BOL"
          LBoletinado(1).ForeColor = BLACK
          LBoletinado(2).Caption = "NO BOL"
          LBoletinado(2).ForeColor = BLACK
       End If
       '----- Obtengo Plazos
       LFolioProrroga.Caption = DameFolioPlazo(NoSucursalGLOBAL, Data1.Recordset!folio)
       VFechaPlazo = DameFechaPlazo(NoSucursalGLOBAL, Data1.Recordset!folio)
       If VFechaPlazo = "N" Then
          LFechaProrroga.Caption = "SIN FECHA"
       Else
          LFechaProrroga.Caption = Format(VFechaPlazo, "dd-mmm-yyyy")
       End If
       '----- Separo Letreros de Pagos y Tradicional
       If VTipoPrestamo = "PF" Then
          '----- Pagos
          FCF.Visible = True: FPP.Visible = True: LFolioCambiate.Visible = True: LFolioReestructuracion.Visible = True: LTotalPrestaPresta.Visible = True
          AC.Visible = False: LAbonoCapital.Visible = False: LFolioAbonoCapital.Visible = False
          LTipoPrestamo(1).Caption = "Préstamo en  P A G O S"
          LTipoPrestamo(2).Caption = "Préstamo en  P A G O S"
          LTipoPrestamo(3).Caption = "Préstamo en  P A G O S"
          LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
          LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
          LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
          LFolioReestructuracion.Caption = IIf(IsNull(Data1.Recordset!FolioReestructuracion), 0, Data1.Recordset!FolioReestructuracion)
          LTotalPrestaPresta.Caption = IIf(IsNull(Data1.Recordset!TotalPrestaPrestaExpress), "$0.00", Format(Data1.Recordset!TotalPrestaPrestaExpress, "$##,###,##0.00"))
          LFolioCambiate.Caption = IIf(IsNull(Data1.Recordset!FolioCambiate), 0, Data1.Recordset!FolioCambiate)
          '----- Determino Columnas
          DPagos.Columns(0).Caption = "Pago"
          DPagos.Columns(2).Visible = True
          DPagos.Columns(5).Visible = True
          DPagos.Columns(6).Visible = True
          '----- Datos de Pagos
          Set D2 = New ADODB.Recordset
          If PlataformaDATOS = "ACCESS" Then
             Sql = "SELECT *, Mid(FechaVencimiento,7,2) + '-' + Mid(FechaVencimiento,5,2) + '-' + Mid(FechaVencimiento,1,4) AS DFechaVencimiento " & _
                   "FROM SICAEPagosFijos WHERE NoSucursal = " & Data1.Recordset!NoSucursal & " AND " & _
                                              "Folio = " & Data1.Recordset!folio & " " & _
                                              "ORDER BY NoPago"
          Else
             Sql = "SELECT *, Substring(FechaVencimiento,7,2) + '-' + Substring(Datename(Month, Substring(FechaVencimiento,7,2) + '-' + Substring(FechaVencimiento,5,2) + '-' + Substring(FechaVencimiento,1,4)),1,3) + '-' + Substring(FechaVencimiento,1,4) AS DFechaVencimiento " & _
                   "FROM SICAEPagosFijos WHERE NoSucursal = " & Data1.Recordset!NoSucursal & " AND " & _
                                              "Folio = " & Data1.Recordset!folio & " " & _
                                              "ORDER BY NoPago"
          End If
          D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          Set Data2.Recordset = D2
          '----- Selecciono Desglose de Pagos
          SeleccionaPagos Data1.Recordset!NoSucursal, Data1.Recordset!folio
       Else
          '----- Tradicional
          AC.Visible = True: LAbonoCapital.Visible = True: LFolioAbonoCapital.Visible = True: LFolioCambiate.Visible = True: FCF.Visible = True
          FPP.Visible = False: LFolioReestructuracion.Visible = False: LTotalPrestaPresta.Visible = False
          LTipoPrestamo(1).Caption = "Préstamo  T R A D I C I O N A L"
          LTipoPrestamo(2).Caption = "Préstamo  T R A D I C I O N A L"
          LTipoPrestamo(3).Caption = "Préstamo  T R A D I C I O N A L"
          LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
          LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
          LPagos.Caption = 1
          LAbonoCapital.Caption = IIf(IsNull(Data1.Recordset!AbonoCapital), "", Trim(Data1.Recordset!AbonoCapital))
          LFolioAbonoCapital.Caption = IIf(IsNull(Data1.Recordset!FolioAbonoCapital), 0, Data1.Recordset!FolioAbonoCapital)
          LFolioCambiate.Caption = IIf(IsNull(Data1.Recordset!FolioCambiate), 0, Data1.Recordset!FolioCambiate)
          VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
          '----- Determino Columnas
          DPagos.Columns(0).Caption = "Refrendo"
          DPagos.Columns(2).Visible = False
          DPagos.Columns(5).Visible = False
          DPagos.Columns(6).Visible = False
          '----- Datos de Tradicional
          Set D2 = New ADODB.Recordset
          If PlataformaDATOS = "ACCESS" Then
             Sql = "SELECT *, Refrendo AS NoPago, Mid(FechaVencimiento,7,2) + '-' + Mid(FechaVencimiento,5,2) + '-' + Mid(FechaVencimiento,1,4) AS DFechaVencimiento " & _
                   "FROM SICAEBoletasTradicional WHERE NoSucursal = " & Data1.Recordset!NoSucursal & " AND " & _
                                                      "Folio = " & Data1.Recordset!folio & " ORDER BY Refrendo"
          Else
             Sql = "SELECT *, Refrendo AS NoPago, Substring(FechaVencimiento,7,2) + '-' + Substring(Datename(Month, Substring(FechaVencimiento,7,2) + '-' + Substring(FechaVencimiento,5,2) + '-' + Substring(FechaVencimiento,1,4)),1,3) + '-' + Substring(FechaVencimiento,1,4) AS DFechaVencimiento " & _
                   "FROM SICAEBoletasTradicional WHERE NoSucursal = " & Data1.Recordset!NoSucursal & " AND " & _
                                                      "Folio = " & Data1.Recordset!folio & " ORDER BY Refrendo"
          End If
          D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          Set Data2.Recordset = D2
          '----- Selecciono Desglose de Pagos
          SeleccionaPagos Data1.Recordset!NoSucursal, Data1.Recordset!folio
       End If
       Screen.MousePointer = 0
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
    Fecha(Index).BackColor = WHITE
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
End Sub
Private Sub Folder_Click(PreviousTab As Integer)
    If Trim(Folder.TabCaption(Folder.Tab)) = "Historia General del Cliente" Then
       '----- Consulta Adicional del Cliente
       If Vacio(Historial(0).Caption) = "S" Then
          Historial(0).Caption = DameHistorialClientePAGOS(Val(LNoCliente.Caption))
       End If
       If Vacio(Historial(1).Caption) = "S" Then
          Historial(1).Caption = DameHistorialClienteTRADICIONAL(Val(LNoCliente.Caption))
       End If
    End If
End Sub
Private Sub Folder_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Folder.SetFocus
    End If
End Sub
Private Sub Form_Load()
    '----- Defino Tipo de Consulta
    TipoConsulta.AddItem "1. FOLIO"
    TipoConsulta.AddItem "2. FECHA BOLETA"
    TipoConsulta.AddItem "3. DESCRIPCION"
    TipoConsulta.AddItem "4. CLIENTE"
    TipoConsulta.AddItem "5. PRESTAMO"
    TipoConsulta.AddItem "6. NUMERO BOLSA"
    TipoConsulta.ListIndex = 0
    '----- Defino Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 80
    '----- Establezco Controles
    FDatos.Enabled = False
    '----- Limpiar Datos
    Limpiar
End Sub
Private Sub Imprime_Click()
    '----- Consulta Adicional del Cliente
    If Vacio(Historial(0).Caption) = "S" Then
       Historial(0).Caption = DameHistorialClientePAGOS(Val(LNoCliente.Caption))
    End If
    If Vacio(Historial(1).Caption) = "S" Then
       Historial(1).Caption = DameHistorialClienteTRADICIONAL(Val(LNoCliente.Caption))
    End If
    SBUFFER.Execute ("DELETE FROM ReporteDescripcionBUFFER")
    '----- Inserto Descripción en Buffer de PASO
    Sql = "INSERT INTO ReporteDescripcionBUFFER(Clave, Descripcion, Historial01, Historial02) " & _
          "VALUES(1, '" & LDescripcion.Text & "', '" & Historial(1).Caption & "', '" & Historial(0).Caption & "')"
    SBUFFER.Execute (Sql)
    '----- Impresión del Desglose da Pagos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosEnajenacionBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Historial del Cliente
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 15
       VCRReporte = "Sicae0208010802.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "HISTORIAL DEL CLIENTE"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Folio": CRParametros(8) = LFolio.Caption
       TCRParametros(9) = "Cliente": CRParametros(9) = LCliente(0).Caption
       TCRParametros(10) = "Identificacion": CRParametros(10) = LIdentificacion.Caption
       TCRParametros(11) = "FechaBoleta": CRParametros(11) = LFechaBoleta.Caption
       TCRParametros(12) = "Prestamo": CRParametros(12) = LPrestamo.Caption
       TCRParametros(13) = "Comision": CRParametros(13) = LComision.Caption
       TCRParametros(14) = "Total": CRParametros(14) = LTotal.Caption
       TCRParametros(15) = "TipoPrestamo": CRParametros(15) = LTipoPrestamo(1).Caption
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: HISTORIAL DEL CLIENTE"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Historial del Cliente para Imprimir"
    End If
End Sub
Private Sub LDescripcion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       KeyCode = 0
    End If
End Sub
Private Sub LDescripcion_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub LimpiarDatos_Click()
    '----- Limpio Datos para volver a Consultar
    FCaptura.Enabled = True
    FDatos.Enabled = False
    Limpiar
    If Val(Left(TipoConsulta.Text, 1)) <> 2 Then
       Campo(0).SetFocus
    Else
       Fecha(0).SetFocus
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido Campo
                If Val(Left(TipoConsulta.Text, 1)) <> 2 Then
                   If Len(Trim(Campo(0).Text)) = 0 Then
                      MensajeError "Dato a Buscar Inválido"
                      Limpiar
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                End If
                '----- Valido Fechas de Selección
                If Val(Left(TipoConsulta.Text, 1)) = 2 Then
                   If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
                      MensajeError "Rango de Fechas Inválido"
                      Fecha(0).BackColor = WHITE
                      Fecha(1).BackColor = WHITE
                      Limpiar
                      Fecha(0).SetFocus
                      Exit Sub
                   End If
                End If
                '----- Restablezco Controles
                Campo(0).BackColor = WHITE
                '----- Generar Consulta
                Select Case Val(Left(TipoConsulta.Text, 1))
                       Case Is = 1
                            '----- Folio
                            Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(0).Text) & " " & _
                                                                   "ORDER BY Folio"
                       Case Is = 2
                            '----- Fecha Boleta
                            Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                                   "FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                                                                   "ORDER BY Folio"
                       Case Is = 3
                            '----- Descripción
                            Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "(Descripcion01 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' OR " & _
                                                                   "Descripcion02 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' OR " & _
                                                                   "Descripcion03 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' OR " & _
                                                                   "Descripcion04 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' OR " & _
                                                                   "Descripcion05 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' OR " & _
                                                                   "Descripcion06 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' OR " & _
                                                                   "Descripcion07 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' OR " & _
                                                                   "Descripcion08 LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "') " & _
                                                                   "ORDER BY Folio"
                       Case Is = 4
                            '----- Cliente
                            Sql = "SELECT SICAEBoletas.*, SICAECatalogoClientes.NombreCliente AS DNombreCliente, SICAECatalogoClientes.Identificacion AS DIdentificacion " & _
                                  "FROM SICAEBoletas " & _
                                  "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
                                  "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                        "SICAECatalogoClientes.NombreCliente LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' " & _
                                        "ORDER BY SICAEBoletas.Folio"
                       Case Is = 5
                            '----- Préstamo
                            Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Prestamo = " & Val(Campo(0).Text) & " " & _
                                                                   "ORDER BY Folio"
                       Case Is = 6
                            '----- Número de Bolsa
                            Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "NoBolsa = " & Val(Campo(0).Text) & " " & _
                                                                   "ORDER BY Folio"
                End Select
                '----- Selecciono Boletas a Consultar
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                Set Data1.Recordset = D1
                '----- Valido si hay Datos que buscar
                If Datavacio(D1, "") = True Then
                   MensajeError "NO hay Boletas para Consultar con los Datos Especificados"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si Consulto o Limpio Datos
                If FCaptura.Enabled = True Then
                   FCaptura.Enabled = False
                   FDatos.Enabled = True
                Else
                   FCaptura.Enabled = True
                   FDatos.Enabled = False
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                DFolios.SetFocus
                
           Case Is = 2
                Unload Me
    End Select
End Sub
Private Sub TipoConsulta_Click()
    If Val(Left(TipoConsulta.Text, 1)) = 2 Then
       LFecha(0).Top = 300
       LFecha(1).Top = 300
       Fecha(0).Top = 240
       Fecha(1).Top = 240
       CatFechas(0).Top = 240
       CatFechas(1).Top = 240
       LFecha(0).Visible = True
       LFecha(1).Visible = True
       Fecha(0).Visible = True
       Fecha(1).Visible = True
       CatFechas(0).Visible = True
       CatFechas(1).Visible = True
       Campo(0).Visible = False
       LBuscar.Visible = False
    Else
       LFecha(0).Visible = False
       LFecha(1).Visible = False
       Fecha(0).Visible = False
       Fecha(1).Visible = False
       CatFechas(0).Visible = False
       CatFechas(1).Visible = False
       LFecha(0).Top = 720
       LFecha(1).Top = 720
       Fecha(0).Top = 720
       Fecha(1).Top = 720
       CatFechas(0).Top = 720
       CatFechas(1).Top = 720
       Campo(0).Visible = True
       LBuscar.Visible = True
    End If
End Sub
Private Sub TipoConsulta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoConsulta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Consulta Historial Cliente
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LNoCliente.Caption = ""
    LCliente(0).Caption = ""
    LCliente(1).Caption = ""
    LCliente(2).Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LComision.Caption = ""
    LTotal.Caption = ""
    LPInteres.Caption = ""
    LFechaBoleta.Caption = ""
    LDescripcion.Text = ""
    LCategoria.Caption = ""
    LEstatus(0).Caption = ""
    LEstatus(1).Caption = ""
    LEstatus(2).Caption = ""
    LUsuario.Caption = ""
    LFolio.Caption = ""
    LFolioReestructuracion.Caption = ""
    LFolioAbonoCapital.Caption = ""
    LFolioCambiate.Caption = ""
    LAbonoCapital.Caption = ""
    LFechaEnajenacion.Caption = ""
    LFolioEnajenacion.Caption = ""
    LTotalPrestaPresta.Caption = ""
    LTipoPrestamo(0).Caption = ""
    LTipoPrestamo(1).Caption = ""
    LTipoPrestamo(2).Caption = ""
    LTipoPrestamo(3).Caption = ""
    LFolioProrroga.Caption = ""
    LFechaProrroga.Caption = ""
    Historial(0).Caption = ""
    Historial(1).Caption = ""
    LBoletinado(0).Caption = ""
    LBoletinado(0).ForeColor = BLACK
    LBoletinado(1).Caption = ""
    LBoletinado(1).ForeColor = BLACK
    LBoletinado(2).Caption = ""
    LBoletinado(2).ForeColor = BLACK
    Campo(0).Text = ""
    '----- Determino Columnas
    DPagos.Columns(0).Caption = "Pago"
    DPagos.Columns(2).Visible = True
    DPagos.Columns(5).Visible = True
    DPagos.Columns(6).Visible = True
    FCF.Visible = True: FPP.Visible = True: LFolioCambiate.Visible = True: LFolioReestructuracion.Visible = True
    AC.Visible = False: LAbonoCapital.Visible = False: LFolioAbonoCapital.Visible = False
    '----- Inicializo Folios
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = -1 AND Folio = -1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Inicializo Pagos
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = -1 AND Folio = -1"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    '----- Inicializo Desglose
    SBUFFER.Execute ("DELETE FROM PagosEnajenacionBUFFER")
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosEnajenacionBUFFER ORDER BY NoPago"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data3.Recordset = D3
End Sub
Private Sub SeleccionaPagos(S As Integer, F As Long)
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM PagosEnajenacionBUFFER")
    '----- Determino Tipo de Sistema
    If VTipoPrestamo = "PF" Then
       '**********************************
       '*                                *
       '*     Cargo Pago P A G O S       *
       '*                                *
       '**********************************
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                 "Folio = " & F & " " & _
                                                 "ORDER BY NoPago"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          D0.MoveFirst
          While Not D0.EOF
                VDiasVencidos = 0: VRecargos = 0
                If D0!Estatus = "PE" Then
                   '----- Calculo Días Vencidos
                   VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                   '----- Calculo Recargos Normales
                   VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                End If
                '----- Obtengo Datos del Pago
                VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
                DamePagoRealizado S, F, D0!NoPago
                '----- Inserto Pagos en Buffer
                Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, PagoFijo, DFechaPago, PagoRealizado, Usuario, Estatus, DiasVencidos, Recargos) " & _
                      "VALUES(" & D0!NoPago & ", '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", '" & VFechaPago & "', " & VPagoRealizado & ", '" & VUsuarioPago & "', '" & D0!Estatus & "', " & VDiasVencidos & ", " & VRecargos & ")"
                SBUFFER.Execute (Sql)
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Inserto Pago Cero (EMPEÑO)
       VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
       DamePagoRealizado S, F, 0
       '----- Inserto Pagos en Buffer
       Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, DFechaPago, PagoRealizado, Usuario, Estatus, PagoFijo) " & _
             "VALUES(0, '" & LFechaBoleta.Caption & "', '" & VFechaPago & "', " & VPagoRealizado & ", '" & VUsuarioPago & "', 'EM', " & Val(StripString(LPrestamo.Caption)) & ")"
       SBUFFER.Execute (Sql)
       '----- Inserto Almacenaje Cobrado en Liquidación Total como PENALIZACION
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEPagosAcumulados WHERE NoSucursal = " & S & " AND " & _
                                                      "FolioBoleta = " & F & " AND " & _
                                                      "Estatus = 'A' AND " & _
                                                      "TipoPago = 25"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Inserto Pagos en Buffer
          Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, DFechaPago, PagoRealizado, Usuario, Estatus, PagoFijo) " & _
                "VALUES(95, ' ', '" & Format(Mid(D0!FechaMovimiento, 7, 2) + "/" + Mid(D0!FechaMovimiento, 5, 2) + "/" + Mid(D0!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!ImportePagado & ", '" & DameUsuario(D0!NoUsuario) & "', 'PL', 0)"
          SBUFFER.Execute (Sql)
       End If
    Else
       '**************************************
       '*                                    *
       '*     Cargo Pagos de TRADICIONAL     *
       '*                                    *
       '**************************************
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                         "Folio = " & F & " AND " & _
                                                         "Estatus <> 'PE' " & _
                                                         "ORDER BY Refrendo"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          D0.MoveFirst
          While Not D0.EOF
                VDiasVencidos = 0: VRecargos = 0
                If D0!Estatus = "PE" Then
                   '----- Calculo Días Vencidos
                   VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                   '----- Calculo Recargos Normales
                   VRecargos = DameTotalRecargos(D0!capital + D0!Interes, VDiasVencidos)
                End If
                '----- Obtengo Datos del Pago
                VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
                DamePagoRealizado S, F, D0!REFRENDO
                '----- Determino Pago por Realizar
                VImporte = 0
                Select Case D0!Estatus
                       Case Is = "RE"
                            VImporte = D0!Interes
                       Case Is = "AC"
                            VImporte = D0!capital + D0!Interes
                       Case Is = "CF"
                            VImporte = D0!capital + D0!Interes
                End Select
                '----- Inserto Pagos en Buffer
                Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, DFechaPago, PagoRealizado, Usuario, Estatus, DiasVencidos, Recargos, PagoFijo) " & _
                      "VALUES(" & D0!REFRENDO & ", '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', '" & VFechaPago & "', " & VPagoRealizado & ", '" & VUsuarioPago & "', '" & D0!Estatus & "', " & VDiasVencidos & ", " & VRecargos & ", " & VImporte & ")"
                SBUFFER.Execute (Sql)
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Inserto Pago Cero (EMPEÑO)
       VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
       DamePagoRealizado S, F, 0
       '----- Inserto Pagos en Buffer
       Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, DFechaPago, PagoRealizado, Usuario, Estatus, PagoFijo) " & _
             "VALUES(0, '" & LFechaBoleta.Caption & "', '" & VFechaPago & "', " & VPagoRealizado & ", '" & VUsuarioPago & "', 'EM', " & Val(StripString(LPrestamo.Caption)) & ")"
       SBUFFER.Execute (Sql)
    End If
    '----- Selecciono Pagos
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosEnajenacionBUFFER ORDER BY NoPago"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data3.Recordset = D3
End Sub
Private Sub DamePagoRealizado(S As Integer, F As Long, P As Integer)
    '----- Cargo Pagos de Caja
    Set D4 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "NoPago = " & P & " AND " & _
                                                   "Estatus = 'A'"
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       VPagoRealizado = IIf(IsNull(D4!Importe), 0, D4!Importe)
       VFechaPago = IIf(IsNull(D4!FechaMovimiento), "", Format(Mid(D4!FechaMovimiento, 7, 2) + "/" + Mid(D4!FechaMovimiento, 5, 2) + "/" + Mid(D4!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
       VUsuarioPago = IIf(IsNull(D4!NoUsuario), "", DameUsuario(D4!NoUsuario))
    End If
End Sub

