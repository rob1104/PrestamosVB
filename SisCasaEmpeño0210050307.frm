VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEUtileriasVentasElectronicosHistorial 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Utilerías: Venta de Electrónicos: Historial de Ventas"
   ClientHeight    =   9600
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12540
   Icon            =   "SisCasaEmpeño0210050307.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9600
   ScaleWidth      =   12540
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   3000
      Top             =   9960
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
      Left            =   840
      Top             =   9960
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
   Begin VB.CommandButton LimpiarDatos 
      Caption         =   "&Limpiar Datos"
      Height          =   555
      Left            =   11220
      Picture         =   "SisCasaEmpeño0210050307.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   6
      TabStop         =   0   'False
      ToolTipText     =   "Limpiar Datos"
      Top             =   960
      Width           =   1275
   End
   Begin VB.Frame FCaptura 
      Height          =   675
      Left            =   60
      TabIndex        =   35
      Top             =   900
      Width           =   11055
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   4200
         TabIndex        =   1
         Top             =   240
         Width           =   6735
      End
      Begin VB.ComboBox TipoConsulta 
         Height          =   315
         Left            =   1320
         TabIndex        =   0
         Top             =   240
         Width           =   1935
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   5460
         Picture         =   "SisCasaEmpeño0210050307.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   7920
         Picture         =   "SisCasaEmpeño0210050307.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   720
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
      Begin VB.Label LBuscar 
         Caption         =   "Buscar:"
         Height          =   195
         Left            =   3540
         TabIndex        =   39
         Top             =   300
         Width           =   1275
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Consulta:"
         Height          =   195
         Left            =   180
         TabIndex        =   38
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label LFecha 
         Caption         =   "De Fecha:"
         Height          =   195
         Index           =   0
         Left            =   3420
         TabIndex        =   37
         Top             =   780
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "A Fecha:"
         Height          =   195
         Index           =   1
         Left            =   5940
         TabIndex        =   36
         Top             =   780
         Width           =   1155
      End
   End
   Begin VB.Frame FDatos 
      Height          =   7995
      Left            =   2220
      TabIndex        =   9
      Top             =   1560
      Width           =   10275
      Begin MSDataGridLib.DataGrid DPagos 
         Bindings        =   "SisCasaEmpeño0210050307.frx":0C28
         Height          =   4995
         Left            =   120
         TabIndex        =   8
         Top             =   2880
         Width           =   10035
         _ExtentX        =   17701
         _ExtentY        =   8811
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
            DataField       =   "FechaPago"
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
         BeginProperty Column03 
            DataField       =   "RestoPagar"
            Caption         =   "Resto a Pagar"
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
            DataField       =   "Estatus"
            Caption         =   "Estatus"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "TipoVenta"
            Caption         =   "Tipo Venta"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "Modo"
            Caption         =   "Modo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column07 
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
            MarqueeStyle    =   2
            ScrollBars      =   3
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   615.118
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1365.165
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
               Locked          =   -1  'True
               ColumnWidth     =   1425.26
            EndProperty
            BeginProperty Column05 
               Locked          =   -1  'True
               ColumnWidth     =   1785.26
            EndProperty
            BeginProperty Column06 
               Locked          =   -1  'True
               ColumnWidth     =   1530.142
            EndProperty
            BeginProperty Column07 
               Locked          =   -1  'True
               ColumnWidth     =   1755.213
            EndProperty
         EndProperty
      End
      Begin VB.Label LBolsa 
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
         Left            =   7740
         TabIndex        =   43
         Top             =   1500
         Width           =   2415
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
         Left            =   4680
         TabIndex        =   41
         Top             =   1860
         Width           =   5475
      End
      Begin VB.Label LFechaLimite 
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
         Left            =   4680
         TabIndex        =   33
         Top             =   1500
         Width           =   1995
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
         Left            =   1500
         TabIndex        =   31
         Top             =   2400
         Width           =   1815
      End
      Begin VB.Label LVendedor 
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
         Height          =   495
         Left            =   4680
         TabIndex        =   29
         Top             =   960
         Width           =   5475
      End
      Begin VB.Label LVoucher 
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
         Left            =   1500
         TabIndex        =   27
         Top             =   2040
         Width           =   1815
      End
      Begin VB.Label LDescuento 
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
         Left            =   1500
         TabIndex        =   25
         Top             =   1680
         Width           =   1815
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
         Left            =   4680
         TabIndex        =   23
         Top             =   2220
         Width           =   5475
      End
      Begin VB.Label LFechaMovimiento 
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
         Left            =   8520
         TabIndex        =   21
         Top             =   600
         Width           =   1635
      End
      Begin VB.Label LSubTotal 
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
         Left            =   1500
         TabIndex        =   19
         Top             =   1320
         Width           =   1815
      End
      Begin VB.Label LModo 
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
         Left            =   4680
         TabIndex        =   18
         Top             =   600
         Width           =   1995
      End
      Begin VB.Label LFolioNota 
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
         Left            =   1500
         TabIndex        =   17
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label Label9 
         Caption         =   "Modo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   3480
         TabIndex        =   16
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Folio Nota:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   15
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label LTipoVenta 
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
         Left            =   1500
         TabIndex        =   13
         Top             =   600
         Width           =   1815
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
         Left            =   1500
         TabIndex        =   11
         Top             =   240
         Width           =   8655
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   12
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "Tipo Venta:"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "SubTotal:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   20
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Index           =   5
         Left            =   6840
         TabIndex        =   22
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   3480
         TabIndex        =   24
         Top             =   2280
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión Voucher:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   28
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Descuento:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   26
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Total:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   30
         Top             =   2460
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Vendedor:"
         Height          =   195
         Index           =   10
         Left            =   3480
         TabIndex        =   32
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Límite:"
         Height          =   195
         Index           =   2
         Left            =   3480
         TabIndex        =   34
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   11
         Left            =   3480
         TabIndex        =   42
         Top             =   1920
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Index           =   12
         Left            =   6900
         TabIndex        =   44
         Top             =   1560
         Width           =   1575
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   12540
      _ExtentX        =   22119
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
            Object.ToolTipText     =   "Consulta de Historial de Ventas de Electrónicos"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   9900
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":0C3C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":1516
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":1830
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":1B4A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":1E64
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":217E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":2498
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":27B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":2ACC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":33A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":36C0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":3F9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":42B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":4B8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":4EA8
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":51C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":54DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":57F6
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050307.frx":5B10
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame FGrid 
      Height          =   7995
      Left            =   60
      TabIndex        =   40
      Top             =   1560
      Width           =   2115
      Begin MSDataGridLib.DataGrid DFolios 
         Bindings        =   "SisCasaEmpeño0210050307.frx":5E2A
         Height          =   7635
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   13467
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   16711680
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
            DataField       =   "FolioRemision"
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
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Consultar"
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
Attribute VB_Name = "MEUtileriasVentasElectronicosHistorial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'************************************************************************************************
'
'   FORMA       : MEUtileriasVentasElectronicosHistorial
'   ARCHIVO     : SisCasaEmpeño0210050307.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: UTILERIAS: VENTA DE ELECTRONICOS: HISTORIAL DE VENTAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 02-NOV-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'************************************************************************************************
Option Explicit
Dim VEstatus As String
Dim VEstatusPago As String
Dim VTipoVenta As String
Dim VModo As String
Dim VFechaPago As String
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
Private Sub DFolios_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    '----- Despliego Datos de la Boleta
    If Datavacio(Data1.Recordset, "") = False Then
       Screen.MousePointer = 11
       '----- Despliego valores de la Nota de Remisión
       LCliente.Caption = IIf(IsNull(Data1.Recordset!Cliente), "", Data1.Recordset!Cliente)
       LTipoVenta.Caption = IIf(IsNull(Data1.Recordset!TipoVenta), "", IIf(Data1.Recordset!TipoVenta = "T", "TOTAL", "SEPARADO"))
       LModo.Caption = IIf(IsNull(Data1.Recordset!Modo), "", DameModoPago(Data1.Recordset!Modo))
       LFechaMovimiento.Caption = IIf(IsNull(Data1.Recordset!FechaMovimiento), "", Format(Mid(Data1.Recordset!FechaMovimiento, 7, 2) + "/" + Mid(Data1.Recordset!FechaMovimiento, 5, 2) + "/" + Mid(Data1.Recordset!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
       LFolioNota.Caption = IIf(IsNull(Data1.Recordset!FolioNota), "0", Trim(Data1.Recordset!FolioNota))
       LBolsa.Caption = IIf(IsNull(Data1.Recordset!NoBolsa), 0, Data1.Recordset!NoBolsa)
       LSubTotal.Caption = IIf(IsNull(Data1.Recordset!Subtotal), "$0.00", Format(Data1.Recordset!Subtotal, "$##,###,##0.00"))
       LDescuento.Caption = IIf(IsNull(Data1.Recordset!Descuento), "$0.00", Format(Data1.Recordset!Descuento, "$##,###,##0.00"))
       LVoucher.Caption = Format(IIf(IsNull(Data1.Recordset!ComisionVoucher), 0, Data1.Recordset!ComisionVoucher) + IIf(IsNull(Data1.Recordset!ComisionDebito), 0, Data1.Recordset!ComisionDebito), "$##,###,##0.00")
       LTotal.Caption = IIf(IsNull(Data1.Recordset!TotalPagar), "$0.00", Format(Data1.Recordset!TotalPagar, "$##,###,##0.00"))
       LVendedor.Caption = IIf(IsNull(Data1.Recordset!DNoVendedor), "", DameNombreVendedor(Data1.Recordset!DNoVendedor))
       LUsuario.Caption = IIf(IsNull(Data1.Recordset!NoUsuario), "", DameUsuario(Data1.Recordset!NoUsuario))
       LFechaLimite.Caption = IIf(IsNull(Data1.Recordset!FechaLimite), "", Format(Mid(Data1.Recordset!FechaLimite, 7, 2) + "/" + Mid(Data1.Recordset!FechaLimite, 5, 2) + "/" + Mid(Data1.Recordset!FechaLimite, 1, 4), "dd-mmm-yyyy"))
       VEstatus = IIf(IsNull(Data1.Recordset!Estatus), "", Data1.Recordset!Estatus)
       VEstatusPago = IIf(IsNull(Data1.Recordset!EstatusPago), "", Data1.Recordset!EstatusPago)
       If VEstatus = "A" And VEstatusPago = "S" Then
          LEstatus.Caption = "NOTA DE REMISION LIQUIDADA"
       End If
       If VEstatus = "A" And VEstatusPago = "N" Then
          LEstatus.Caption = "NOTA DE REMISION POR PAGAR"
       End If
       If VEstatus = "A" And VEstatusPago = "C" Then
          LEstatus.Caption = "NOTA DE REMISION SEPARADO CANCELADO"
       End If
       If VEstatus = "C" Then
          LEstatus.Caption = "NOTA DE REMISION CANCELADA"
       End If
       If VEstatus = "E" Then
          LEstatus.Caption = "NOTA DE REMISION ENAJENADA"
       End If
       '----- Cargo Pagos de Nota de Remisión
       CargaPagos NoSucursalGLOBAL, Data1.Recordset!FolioRemision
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
       If Index = 1 Then
          Opciones_Click 1
          Exit Sub
       End If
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
    '----- Defino Tipo de Consulta
    TipoConsulta.AddItem "1. FOLIO"
    TipoConsulta.AddItem "2. FECHA"
    TipoConsulta.AddItem "3. CLIENTE"
    TipoConsulta.AddItem "4. TOTAL A PAGAR"
    TipoConsulta.AddItem "5. NUMERO BOLSA"
    TipoConsulta.ListIndex = 0
    '----- Defino Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 80
    '----- Establezco Controles
    FDatos.Enabled = False
    FGrid.Enabled = False
    '----- Limpiar Datos
    Limpiar
End Sub
Private Sub LimpiarDatos_Click()
    '----- Limpio Datos para volver a Consultar
    FCaptura.Enabled = True
    FDatos.Enabled = False
    FGrid.Enabled = False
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
                            Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "FolioRemision = " & Val(Campo(0).Text) & " " & _
                                                                                     "ORDER BY FolioRemision"
                       Case Is = 2
                            '----- Fecha
                            Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                    "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                                                     "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                                                                                     "ORDER BY FolioRemision"
                       Case Is = 3
                            '----- Cliente
                            Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "Cliente LIKE '" & CaracterBUSQUEDA & Trim(Campo(0).Text) & CaracterBUSQUEDA & "' " & _
                                                                                     "ORDER BY FolioRemision"
                       Case Is = 4
                            '----- Total a Pagar
                            Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "TotalPagar = " & Val(Campo(0).Text) & " " & _
                                                                                     "ORDER BY FolioRemision"
                       Case Is = 5
                            '----- Número de Bolsa
                            Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "NoBolsa = " & Val(Campo(0).Text) & " " & _
                                                                                     "ORDER BY FolioRemision"
                End Select
                '----- Selecciono Datos a Consultar
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                Set Data1.Recordset = D1
                '----- Valido si hay Datos que buscar
                If Datavacio(D1, "") = True Then
                   MensajeError "NO hay Notas de Remisión para Consultar con los Datos Especificados"
                   Limpiar
                   If Val(Left(TipoConsulta.Text, 1)) <> 2 Then
                      Campo(0).SetFocus
                   Else
                      Fecha(0).SetFocus
                   End If
                   Exit Sub
                End If
                '----- Verifico si Consulto o Limpio Datos
                If FCaptura.Enabled = True Then
                   FCaptura.Enabled = False
                   FDatos.Enabled = True
                   FGrid.Enabled = True
                Else
                   FCaptura.Enabled = True
                   FDatos.Enabled = False
                   FGrid.Enabled = False
                   Limpiar
                   If Val(Left(TipoConsulta.Text, 1)) <> 2 Then
                      Campo(0).SetFocus
                   Else
                      Fecha(0).SetFocus
                   End If
                   Exit Sub
                End If
                DFolios.SetFocus
                
           Case Is = 2
                Unload Me
                Exit Sub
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
           Case Is = 1  '----- Historial de Ventas de Electrónicos
                Opciones_Click 1
           Case Is = 2 '----- Salir
                Opciones_Click 2
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LCliente.Caption = ""
    LTipoVenta.Caption = ""
    LModo.Caption = ""
    LFechaMovimiento.Caption = ""
    LFolioNota.Caption = ""
    LSubTotal.Caption = ""
    LDescuento.Caption = ""
    LVoucher.Caption = ""
    LTotal.Caption = ""
    LVendedor.Caption = ""
    LUsuario.Caption = ""
    LFechaLimite.Caption = ""
    LEstatus.Caption = ""
    LBolsa.Caption = ""
    Campo(0).Text = ""
    Campo(0).Enabled = True
    '----- Elimino Pagos
    SBUFFER.Execute ("DELETE FROM PagosElectronicosHistorialBUFFER")
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosElectronicosHistorialBUFFER ORDER BY NoPago"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    '----- Limpio Folios
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE FolioRemision = 0"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub CargaPagos(S As Integer, N As Long)
    '----- Cargo Pagos de Nota de Remisión
    SBUFFER.Execute ("DELETE FROM PagosElectronicosHistorialBUFFER")
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosPagos WHERE NoSucursal = " & S & " AND " & _
                                                           "FolioRemision = " & N & " " & _
                                                           "ORDER BY NoPago"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       D0.MoveFirst
       While Not D0.EOF
             '----- Obtengo Fecha de Pago
             VFechaPago = Format(Mid(D0!FechaPago, 7, 2) + "/" + Mid(D0!FechaPago, 5, 2) + "/" + Mid(D0!FechaPago, 1, 4), "dd-mmm-yyyy")
             '----- Determino Estatus
             Select Case D0!Estatus
                    Case Is = "A"
                         VEstatus = "NORMAL"
                    Case Is = "C"
                         VEstatus = "CANCELADO"
                    Case Is = "E"
                         VEstatus = "ENAJENADO"
             End Select
             '----- Obtengo Tipo de Venta
             Select Case D0!TipoVenta
                    Case Is = "S"
                         VTipoVenta = "SEPARADO"
                    Case Is = "L"
                         VTipoVenta = "LIQUIDACION"
                    Case Is = "P"
                         VTipoVenta = "PAGO"
             End Select
             '----- Obtengo Modo de Venta
             VModo = DameModoPago(D0!Modo)
             '----- Inserto Pagos en Buffer
             Sql = "INSERT INTO PagosElectronicosHistorialBUFFER(NoPago, FechaPago, Importe, RestoPagar, Estatus, TipoVenta, Modo, Usuario) " & _
                   "VALUES(" & D0!NoPago & ", '" & VFechaPago & "', " & D0!Importe & ", " & D0!RestoPagar & ", '" & VEstatus & "', '" & VTipoVenta & "', '" & VModo & "', '" & DameUsuario(D0!NoUsuario) & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    '----- Selecciono Pagos
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosElectronicosHistorialBUFFER ORDER BY NoPago"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
End Sub
