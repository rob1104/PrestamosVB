VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MJCapturaVentasJoyeria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Opciones: Ventas de Joyería"
   ClientHeight    =   9270
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12225
   Icon            =   "SisCasaEmpeño0206.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9270
   ScaleWidth      =   12225
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   840
      Top             =   9900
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
      Height          =   1455
      Left            =   60
      TabIndex        =   12
      Top             =   840
      Width           =   12135
      Begin VB.CommandButton NotaMostrador 
         Height          =   315
         Left            =   3120
         Picture         =   "SisCasaEmpeño0206.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   41
         TabStop         =   0   'False
         ToolTipText     =   "Consultar cual es la última Nota de Mostrador"
         Top             =   600
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Left            =   8700
         Picture         =   "SisCasaEmpeño0206.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   2
         Left            =   10980
         TabIndex        =   7
         Top             =   960
         Width           =   1035
      End
      Begin VB.ComboBox Modo 
         Height          =   315
         Left            =   4380
         TabIndex        =   1
         Top             =   240
         Width           =   1335
      End
      Begin VB.ComboBox TipoVenta 
         Height          =   315
         Left            =   1620
         TabIndex        =   0
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   1620
         TabIndex        =   6
         Top             =   960
         Width           =   8475
      End
      Begin VB.ComboBox Vendedor 
         Height          =   315
         Left            =   4380
         TabIndex        =   5
         Top             =   600
         Width           =   7635
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   4
         Top             =   600
         Width           =   1455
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
         Left            =   7440
         TabIndex        =   2
         Top             =   240
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label LBolsa 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   10200
         TabIndex        =   40
         Top             =   1020
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "Modo:"
         Height          =   195
         Left            =   3540
         TabIndex        =   23
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label LFecha 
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
         Left            =   9120
         TabIndex        =   22
         Top             =   240
         Width           =   2895
      End
      Begin VB.Label Label3 
         Caption         =   "Tipo de Venta:"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   18
         Top             =   1020
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Movimiento:"
         Height          =   195
         Index           =   0
         Left            =   5820
         TabIndex        =   17
         Top             =   300
         Width           =   2055
      End
      Begin VB.Label Label2 
         Caption         =   "Vendedor:"
         Height          =   195
         Left            =   3540
         TabIndex        =   15
         Top             =   660
         Width           =   1215
      End
      Begin VB.Label LFolio 
         Caption         =   "Nota de Mostrador:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   660
         Width           =   1755
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   12225
      _ExtentX        =   21564
      _ExtentY        =   1588
      ButtonWidth     =   3863
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F4 Nota Mostrador"
            Object.ToolTipText     =   "Generación de Nota de Mostrador"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   " F5 Carga Nota Mostrador "
            Object.ToolTipText     =   "Carga de Nota de Motrador"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Acepta Pago"
            Object.ToolTipText     =   "Acepta Pago"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F8 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   9840
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":36BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":39D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":42B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":4B8A
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":4EA4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":577E
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":5BD0
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":64AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0206.frx":67C4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame FDatos 
      Height          =   6915
      Left            =   60
      TabIndex        =   16
      Top             =   2340
      Width           =   12135
      Begin VB.Frame FPagos 
         Height          =   3135
         Left            =   120
         TabIndex        =   30
         Top             =   3660
         Width           =   4515
         Begin MSDataGridLib.DataGrid Pagos 
            Bindings        =   "SisCasaEmpeño0206.frx":6ADE
            Height          =   1155
            Left            =   120
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   540
            Width           =   4275
            _ExtentX        =   7541
            _ExtentY        =   2037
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
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "NoPago"
               Caption         =   "No."
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "000"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   2058
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column01 
               DataField       =   "FechaPago"
               Caption         =   "Fecha"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   "0.00"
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
               Locked          =   -1  'True
               BeginProperty Column00 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   615.118
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  Locked          =   -1  'True
                  ColumnWidth     =   1454.74
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  Locked          =   -1  'True
                  ColumnWidth     =   1635.024
               EndProperty
            EndProperty
         End
         Begin VB.Label LFechaLimite 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   375
            Left            =   1920
            TabIndex        =   38
            Top             =   2640
            Width           =   2475
         End
         Begin VB.Label LSaldo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   375
            Left            =   1920
            TabIndex        =   34
            Top             =   2220
            Width           =   2475
         End
         Begin VB.Label LTotalPagos 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   375
            Left            =   1920
            TabIndex        =   33
            Top             =   1800
            Width           =   2475
         End
         Begin VB.Label TPagos 
            Caption         =   "Total Pagado:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   32
            Top             =   1860
            Width           =   2235
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            Caption         =   "Pagos Realizados"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   120
            TabIndex        =   31
            Top             =   180
            Width           =   4275
         End
         Begin VB.Label TSaldo 
            Caption         =   "Saldo a Pagar:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   35
            Top             =   2280
            Width           =   2175
         End
         Begin VB.Label TFechaLimite 
            Caption         =   "Fecha Límite:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   2700
            Width           =   2175
         End
      End
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Left            =   11220
         Picture         =   "SisCasaEmpeño0206.frx":6AF2
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Eliminar Conceptos a la Venta Detalle"
         Top             =   1140
         Width           =   795
      End
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Left            =   11220
         Picture         =   "SisCasaEmpeño0206.frx":6DFC
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Agregar Conceptos a la Venta Detalle"
         Top             =   240
         Width           =   795
      End
      Begin MSDataGridLib.DataGrid Detalle 
         Bindings        =   "SisCasaEmpeño0206.frx":7106
         Height          =   3375
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   5953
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
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "Cantidad"
            Caption         =   "Cantidad"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Concepto"
            Caption         =   "Concepto"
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
            DataField       =   "Categoria"
            Caption         =   "Categoría"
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
         BeginProperty Column05 
            DataField       =   "Cotizacion"
            Caption         =   "Cotización"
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
            MarqueeStyle    =   2
            ScrollBars      =   2
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1065.26
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   4259.906
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1454.74
            EndProperty
            BeginProperty Column03 
               Locked          =   -1  'True
               ColumnWidth     =   1950.236
            EndProperty
            BeginProperty Column04 
               Locked          =   -1  'True
               ColumnWidth     =   1649.764
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1620.284
            EndProperty
         EndProperty
      End
      Begin VB.Label LMinimo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   8640
         TabIndex        =   37
         Top             =   6360
         Width           =   2475
      End
      Begin VB.Label TMinimo 
         Alignment       =   1  'Right Justify
         Caption         =   "Mínimo para Separar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   4740
         TabIndex        =   36
         Top             =   6420
         Width           =   3855
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Cambio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   4740
         TabIndex        =   29
         Top             =   5220
         Width           =   3855
      End
      Begin VB.Label LCambio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   8640
         TabIndex        =   28
         Top             =   5160
         Width           =   2475
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "(-) Descuento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   4800
         TabIndex        =   27
         Top             =   4260
         Width           =   3795
      End
      Begin VB.Label LDescuento 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   8640
         TabIndex        =   26
         Top             =   4200
         Width           =   2475
      End
      Begin VB.Label LSubTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   8640
         TabIndex        =   24
         Top             =   3720
         Width           =   2475
      End
      Begin VB.Label LTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   8640
         TabIndex        =   20
         Top             =   4680
         Width           =   2475
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Total a Pagar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   4620
         TabIndex        =   21
         Top             =   4740
         Width           =   3975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Sub Total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   4680
         TabIndex        =   25
         Top             =   3780
         Width           =   3915
      End
   End
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   3000
      Top             =   9900
      Width           =   1995
      _ExtentX        =   3519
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
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Nota de Mostrador"
         Index           =   1
         Shortcut        =   {F4}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Carga Nota de Mostrador"
         Index           =   2
         Shortcut        =   {F5}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Acepta Pago"
         Index           =   3
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   4
         Shortcut        =   {F8}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   5
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MJCapturaVentasJoyeria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJCapturaVentasJoyeria
'   ARCHIVO     : SisCasaEmpeño0206.frm
'   FUNCION     : OPCIONES: JOYERIA: VENTA DE JOYERIA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim Sugerido As Double
Dim VFestivo As String
Dim VComisionVoucherCredito As Double
Dim VComisionVoucherDebito As Double
Dim VTelefono As String
Dim VTelefono01 As String
Dim VTelefono02 As String
Dim VSubTotal As Double
Dim VDescuento As Double
Dim VTotal As Double
Dim SWComision As Boolean
Dim VSaldo As Double
Dim VPagos As Double
Dim NoPagoSiguiente As Long
Dim VFechaLimite As String
Dim VFecha As String
Dim VTipoVenta As String
Dim SWCambiar As Boolean
Dim VFolioSalida As Long
Dim VFolioMostrador As Long
Dim VImporteRecibido As Double
Dim Primero As Integer
Dim FolioSiguiente As Long
Dim VCImporteVoucher As Double
Dim VCImporteDebito As Double
Dim VImporteCobrado As Double
Dim NotaMostradorPASO As String
Dim VCambio As Double
Private Sub Agregar_Click()
    '----- Agrego Concepto de Venta de Joyería
    CantidadPASO = 0: NoCategoriaPASO = 0: NoClasificacionPASO = 0: ConceptoPASO = "ORO": ImportePASO = 0: CotizacionPASO = 0
    SWTipoCaptura = "VENTA"
    MJCapturaConceptosVentaJoyeria.Show 1
    '----- Valido Captura
    If CantidadPASO <> 0 Then
       '----- Obtengo siguiente número de movimiento
       MovPASO = DameConsecutivoSiguiente()
       '----- Inserto Movimiento en el Buffer
       Sql = "INSERT INTO DetallesJoyeriaBUFFER(Consecutivo, Cantidad, NoCategoriaJoyeria, Categoria, NoClasificacion, NombreClasificacion, Concepto, Importe, Cotizacion) " & _
             "VALUES(" & MovPASO & ", " & CantidadPASO & ", " & NoCategoriaPASO & ", '" & DameNombreCategoriaJoyeria(NoCategoriaPASO) & "', " & NoClasificacionPASO & ", '" & DameNombreClasificacionJoyeria(NoClasificacionPASO) & "', '" & ConceptoPASO & "', " & ImportePASO & ", " & CotizacionPASO & ")"
       SBUFFER.Execute (Sql)
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro insertado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Consecutivo = " & MovPASO
       DoEvents
       CalculaTotales
    End If
    Agregar.SetFocus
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
    If KeyCode = KEY_F4 And Index = 0 And NotaMostrador.Visible = True Then
       KeyCode = 0
       NotaMostrador_Click
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido Campo de Nota de Remisión
          If Val(Campo(0).Text) = 0 Then
             Campo(0).SelStart = 0: Campo(0).SelLength = Len(Campo(0).Text)
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Cargo Pagos en Caso de Haber
          If TipoVenta.Text = "PAGOS" Then
             '----- Valido si existe la Nota de Remisión
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "FolioRemision = " & Val(Campo(0).Text)
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = True Then
                MensajeError "El Número de la Nota de Remisión NO Existe"
                Campo(0).SelStart = 0: Campo(0).SelLength = Len(Campo(0).Text)
                Campo(0).SetFocus
                Exit Sub
             Else
                '----- Valido si la Nota de Remisión ya está Adjudicada
                If D1!Estatus = "E" Then
                   Mensaje "La Nota de Remisión ya fue Adjudicada"
                   Campo(0).SelStart = 0: Campo(0).SelLength = Len(Campo(0).Text)
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si la Nota de Remisión está Cancelada
                If D1!Estatus = "C" Then
                   Mensaje "La Nota de Remisión está Cancelada"
                   Campo(0).SelStart = 0: Campo(0).SelLength = Len(Campo(0).Text)
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si la Nota de Remisión ya está Pagada
                If D1!EstatusPago = "S" Then
                   Mensaje "Nota de Remisión Pagada en su Totalidad"
                   Campo(0).SelStart = 0: Campo(0).SelLength = Len(Campo(0).Text)
                   Campo(0).SetFocus
                   Exit Sub
                End If
             End If
             '----- Cargo Pagos realizados
             CargoPagos NoSucursalGLOBAL, Val(Campo(0).Text)
             '----- Cargo Detalle de Venta
             CargoDetalleVenta NoSucursalGLOBAL, Val(Campo(0).Text)
             '----- Establezco Controles
             TipoVenta.Enabled = False
             Campo(0).Enabled = False
             Toolbar1.Buttons(2).Enabled = False
             Opciones(2).Enabled = False
             Pagos.Enabled = True
             Modo.SetFocus
             Exit Sub
          Else
             '----- Establezco Controles
             Toolbar1.Buttons(2).Enabled = False
             Opciones(2).Enabled = False
          End If
       End If
       If Index = 1 Then
          '----- Valido Campo de Cliente
          If Vacio(Campo(1).Text) = "S" Then
             Campo(1).SelStart = 0: Campo(1).SelLength = Len(Campo(1).Text)
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub CatFechas_Click()
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha.Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha.SetFocus
       Exit Sub
    End If
    Fecha.Text = FechaPASO
    Fecha.SetFocus
    LFecha.Caption = Format(Fecha.Text, "dddd, mmmm dd yyyy")
    Sendkeys "{Tab}"
End Sub
Private Sub Detalle_DblClick()
    HazCambioCantidad
End Sub
Private Sub Detalle_GotFocus()
    If Datavacio(Data1.Recordset, "") = True Then
       If Agregar.Enabled = True Then Agregar.SetFocus
       Exit Sub
    End If
End Sub
Private Sub Detalle_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       HazCambioCantidad
    End If
End Sub
Private Sub Fecha_GotFocus()
    Fecha.BackColor = YELLOW
    Fecha.SelStart = 0
    Fecha.SelLength = Len(Fecha.Text)
    ValorFirst = Fecha.Text
End Sub
Private Sub Fecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Fecha.Text = ValorFirst
    End If
    If KeyCode = KEY_F4 Then
       KeyCode = 0
       CatFechas_Click
    End If
End Sub
Private Sub Fecha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If ValidaFecha(Fecha.Text) = "N" Then
          MensajeError "Fecha Inválida"
          Fecha.Text = ValorFirst
          Fecha.SetFocus
          Exit Sub
       End If
       LFecha.Caption = Format(Fecha.Text, "dddd, mmmm dd yyyy")
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus()
    Fecha.BackColor = WHITE
    If ValidaFecha(Fecha.Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha.SetFocus
       Fecha.Text = ValorFirst
       Exit Sub
    End If
    LFecha.Caption = Format(Fecha.Text, "dddd, mmmm dd yyyy")
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Vendedores Capturados
    If Vacio(Vendedor.Text) = "S" Then
       Mensaje "NO puede haber Ventas si no existe al menos un Vendedor" & Salto & _
               "dado de alta en el Catálogo de Vendedores"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Despliego Fecha
    LFecha.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    Fecha.Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '---- Dejo la Captura de Fecha solo a Administrador
    Fecha.Enabled = False
    CatFechas.Enabled = False
    '----- Despliego Tipo de Captura
    Me.Caption = Me.Caption + "     [ " + TipoVentaGLOBAL + " ]"
    '----- Defino Tipo de Venta
    TipoVenta.AddItem "TOTAL"
    TipoVenta.AddItem "SEPARADO"
    If TipoVentaGLOBAL = "CAJA" Then
       TipoVenta.AddItem "PAGOS"
    End If
    TipoVenta.ListIndex = 0
    '----- Defino Tipo de Venta
    Modo.AddItem "CONTADO"
    Modo.AddItem "VOUCHER"
    Modo.AddItem "DEBITO"
    Modo.AddItem "MIXTO"
    Modo.ListIndex = 0
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 9
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 9
    '----- Obtengo Parámetros
    ObtengoParametros
    '----- Cargo Vendedores
    CargoVendedores
    '----- Limpiar Datos
    Limpiar
End Sub
Private Sub LDescuento_DblClick()
    '----- Pido Autorización para hacer un Descuento en la Venta de Joyería
    If TipoVenta.Text <> "PAGOS" Then
       If Val(StripString(LSubTotal.Caption)) <> 0 Then
          SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
          SWAutorizado = False
          NoUsuarioAutorizoGLOBAL = 0
          MBCapturaUsuario.Caption = "    SICAE - JOYERIA - Autorización Descuento"
          MBCapturaUsuario.Show 1
          DoEvents
          If SWAutorizado = False Then
             Mensaje "Usted NO tiene permiso para hacer Descuentos en la Venta"
             Exit Sub
          End If
          '----- Determino Descuento en la Venta de Joyería
          CantidadPASO = Round(Val(StripString(LTotal.Caption)) * 0.05, 0): MotivoPASO = "*"
          MBCapturaComisiones.Titulo.Caption = "Captura de Descuento en Venta"
          MBCapturaComisiones.LManual(1).Caption = "Descuento:"
          MBCapturaComisiones.LManual(0).Caption = "Motivo Descuento:"
          MBCapturaComisiones.Show 1
          DoEvents
          '----- Despliego Descuento
          MotivoDescuentoPASO = MotivoPASO
          NoUsuarioReporteGLOBAL = NoUsuarioAutorizoGLOBAL
          LDescuento.Caption = Format(CantidadPASO, "$###,##0.00")
          LDescuento.Refresh
          CalculaTotales
       End If
    End If
End Sub
Private Sub Modo_Click()
    CalculaTotales
End Sub
Private Sub Modo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Modo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub NotaMostrador_Click()
    '----- Consulta de la siguiente Nota de Mostrador
    NotaMostradorPASO = DameNumeroFolioNotaSiguienteVentaJoyeria(NoSucursalGLOBAL)
    MBMuestraFolio.Caption = "   SICAE - JOYERIA - Nota de Mostrador Siguiente"
    MBMuestraFolio.TFolio.Caption = "Nota de Mostrador POSIBLE"
    MBMuestraFolio.LFolio.Caption = NotaMostradorPASO
    MBMuestraFolio.Show 1
    DoEvents
    Campo(0).Text = NotaMostradorPASO
    Vendedor.SetFocus
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '***********************************************
                '*                                             *
                '*     N O T A    D E    M O S T R A D O R     *
                '*                                             *
                '***********************************************
                '----- Valido Cliente
                If Vacio(Campo(1).Text) = "S" Then
                   MensajeError "Favor de Teclear el Nombre del Cliente"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido si hay Conceptos Capturados
                If Datavacio(Data1.Recordset, "") = True Then
                   MensajeError "NO Existe ningún Concepto de Venta Capturado"
                   Agregar.SetFocus
                   Exit Sub
                End If
                '----- Confirmar Nota de Mostrador
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   '----- Guardo Movimiento
                   Screen.MousePointer = 11
                   '----- Obtengo Fecha Límite de Pago
                   VFecha = Format(DameFechaVencimientoTradicional(CDate(FechaSISTEMA), 30, VFestivo), "yyyymmdd")
                   '----- Obtegno Número de Remisión Siguiente
                   FolioSiguiente = DameNumeroFolioSiguienteMostrador(NoSucursalGLOBAL, FechaSISTEMA)
                   '----- Guardo Datos Generales de la Venta
                   Sql = "INSERT INTO SICAEVentasJoyeriaGeneralMostrador(NoSucursal, FolioRemision, TipoVenta, Modo, FechaMovimiento, FolioNota, NoVendedor, Cliente, PComisionVoucher, PComisionDebito, SubTotal, Descuento, ComisionVoucher, ComisionDebito, TotalPagar, Estatus, NoUsuario, NoUsuarioDescuento, MotivoDescuento, FechaDescuento, NoUsuarioComision, MotivoComision, FechaComision, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, EstatusPago, FechaLimite, NoBolsa, ImporteEfectivo, ImporteVoucher, ImporteDebito, Caja, HoraMovimiento) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Left(TipoVenta.Text, 1) & "', '" & Left(Modo.Text, 1) & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yymmdd") + Format(FolioSiguiente, "000") & "', " & Val(Left(Vendedor.Text, 3)) & ", '" & Trim(Campo(1).Text) & "', " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & Val(StripString(LSubTotal.Caption)) & ", " & Val(StripString(LDescuento.Caption)) & ", 0, 0, " & _
                         Val(StripString(LTotal.Caption)) & ", 'A', " & NoUsuarioGLOBAL & ", " & NoUsuarioReporteGLOBAL & ", '" & MotivoDescuentoPASO & "', '" & IIf(NoUsuarioReporteGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', " & NoUsuarioComisionGLOBAL & ", '" & MotivoComisionPASO & "', '" & IIf(NoUsuarioComisionGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, '*', ' ', ' ', '" & IIf(TipoVenta.Text = "TOTAL", "S", "N") & "', '" & VFecha & "', " & Val(Campo(2).Text) & ", 0, 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Detalle de la Venta
                   GuardoDetalleVentaMostrador NoSucursalGLOBAL, FolioSiguiente, FechaSISTEMA
                   '----- Impresión del Ticket
                   If ConTICKET = "SI" Then
                      ImprimeTicketMostrador FolioSiguiente
                   End If
                   Screen.MousePointer = 0
                   '----- Despliego Mensaje de Final
                   MJMuestraVentaJoyeria.Caption = "   SICAE - JOYERIA - Nota de Mostrador"
                   MJMuestraVentaJoyeria.TFolio.Caption = "Nota de Mostrador"
                   MJMuestraVentaJoyeria.LFolio.Caption = FolioSiguiente
                   MJMuestraVentaJoyeria.TImporte.Caption = "Total Nota de Mostrador"
                   MJMuestraVentaJoyeria.LTotal.Caption = LTotal.Caption
                   MJMuestraVentaJoyeria.Show 1
                End If
                Limpiar
                TipoVenta.SetFocus
                
           Case Is = 2
                '************************************************************
                '*                                                          *
                '*     C A R G O    N O T A    D E    M O S T R A D O R     *
                '*                                                          *
                '********1****************************************************
                FolioPASO = 0: FechaNotaPASO = ""
                MJCapturaNotaMostrador.Show 1
                If FolioPASO = 0 Then
                   MensajeError "Número de Nota de Mostrador Inválida"
                   TipoVenta.SetFocus
                   Exit Sub
                End If
                '----- Valido que existe la Nota de Mostrador
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEVentasJoyeriaGeneralMostrador WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "FolioRemision = " & FolioPASO & " AND " & _
                                                                             "FechaMovimiento = '" & Format(FechaNotaPASO, "yyyymmdd") & "'"
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Número de la Nota de Mostrador NO Existe en Fecha Determinada"
                   TipoVenta.SetFocus
                   Exit Sub
                Else
                   If D1!Estatus = "T" Then
                      MensajeError "Nota de Mostrador convertida a Nota de Remisión"
                      TipoVenta.SetFocus
                      Exit Sub
                   End If
                End If
                '----- Cargo Nota de Mostrador
                SWCambiar = False
                CargoDetalleVentaMostrador NoSucursalGLOBAL, FolioPASO, FechaNotaPASO
                '----- Estasblezco Controles
                VFolioMostrador = FolioPASO
                Campo(0).Enabled = False
                Toolbar1.Buttons(2).Enabled = False
                Opciones(2).Enabled = False
                Pagos.Enabled = False
                Agregar.Enabled = False
                Quitar.Enabled = False
                TipoVenta.Enabled = False
                Vendedor.Enabled = False
                Campo(1).SetFocus
                
           Case Is = 3
                '************************************
                '*                                  *
                '*     A C E P T A R    P A G O     *
                '*                                  *
                '************************************
                '----- Valido Número de Nota de Remisión
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Favor de Teclear el Número de la Nota de Remisión proporcionado por el Vendedor"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si hay Conceptos Capturados
                If Datavacio(Data1.Recordset, "") = True Then
                   MensajeError "NO Existe ningún Concepto de Venta Capturado"
                   If Agregar.Enabled = True Then Agregar.SetFocus Else Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Tipo de Venta
                If TipoVenta.Text <> "PAGOS" Then
                   '*******************************************************
                   '*                                                     *
                   '*     V E N T A   T O T A L   Y   S E P A R A D O     *
                   '*                                                     *
                   '*******************************************************
                   '----- Valido Cliente
                   If Vacio(Campo(1).Text) = "S" Then
                      MensajeError "Favor de Teclear el Nombre del Cliente proporcionado por el Vendedor"
                      Campo(1).SetFocus
                      Exit Sub
                   End If
                   '----- Aceptar Pago
                   If Siono("Desea Confirmar el Movimiento ?") = True Then
                      CantidadPASO01 = 0: CantidadPASO02 = 0: CantidadPASO03 = 0: CantidadPASO04 = 0: CantidadPASO05 = 0: NoPagoSiguiente = 0
                      ModoPASO = Left(Modo.Text, 1)
                      MJAceptarPagoVentaJoyeria.LTotal.Caption = LTotal.Caption
                      If TipoVenta.Text = "SEPARADO" Then
                         MJAceptarPagoVentaJoyeria.Campo(3).Text = LMinimo.Caption
                         MJAceptarPagoVentaJoyeria.TImporte.Caption = "Importe Separado:"
                         MJAceptarPagoVentaJoyeria.TImporte.Visible = True
                         MJAceptarPagoVentaJoyeria.Campo(3).Visible = True
                         MJAceptarPagoVentaJoyeria.Campo(3).Enabled = True
                      End If
                      If TipoVenta.Text = "TOTAL" Then
                         MJAceptarPagoVentaJoyeria.Campo(3).Text = "$0.00"
                         MJAceptarPagoVentaJoyeria.TImporte.Visible = False
                         MJAceptarPagoVentaJoyeria.Campo(3).Visible = False
                         MJAceptarPagoVentaJoyeria.Campo(3).Enabled = False
                      End If
                      MJAceptarPagoVentaJoyeria.Show 1
                      VImporteRecibido = CantidadPASO01 + CantidadPASO02 + CantidadPASO03
                      VCImporteVoucher = CantidadPASO02 - (CantidadPASO02 / (1 + (VComisionVoucherCredito / 100)))
                      VCImporteDebito = CantidadPASO03 - (CantidadPASO03 / (1 + (VComisionVoucherDebito / 100)))
                      LCambio.Caption = Format(CantidadPASO05, "$###,##0.00")
                      LCambio.Refresh
                      '----- Valido Cantidades en CERO
                      If VImporteRecibido = 0 Then
                         Mensaje "NO se aceptan Pagos en CERO"
                         Exit Sub
                      End If
                      '----- Valido Importe a Pagar en CERO
                      If TipoVenta.Text = "SEPARADO" Then
                         If CantidadPASO04 = 0 Then
                            Mensaje "El Importe de Separado NO puede ser CERO"
                            Exit Sub
                         End If
                      End If
                      '----- Valido Importe de Separado o Pago
                      If TipoVenta.Text = "SEPARADO" Then
                         If VImporteRecibido < CantidadPASO04 Then
                            Mensaje "El Importe de Separado es MAYOR al Total Recibido"
                            Exit Sub
                         End If
                      End If
                      '----- Valido Pago relacionado con Modo de Venta
                      If Modo.Text = "CONTADO" Then
                         '----- Valido Modo de la Venta
                         If CantidadPASO02 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "DEBITO" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO02 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "MIXTO" Then
                         If CantidadPASO01 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                         If CantidadPASO02 = 0 And CantidadPASO03 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      '----- Valido Voucher
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO04 <> 0 Then
                            If VImporteRecibido > CantidadPASO04 Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Importe del Separado"
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               Exit Sub
                            End If
                         End If
                      End If
                      '----- Valido Débito
                      If Modo.Text = "DEBITO" Then
                         If CantidadPASO04 <> 0 Then
                            If VImporteRecibido > CantidadPASO04 Then
                               MensajeError "En Transacciones de Débito el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Importe del Separado"
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Débito el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               Exit Sub
                            End If
                         End If
                      End If
                      '----- Valido Importe a Pagar
                      Select Case TipoVenta.Text
                             Case Is = "TOTAL"
                                  '----- Valido si la Cantidad Capturada Alcanza a Pagar
                                  If VImporteRecibido < Val(StripString(LTotal.Caption)) Then
                                     Mensaje "El Importe Recibido es MENOR al Total al Pagar" & Salto & Salto & _
                                             "Por favor Intente de Nuevo"
                                     Exit Sub
                                  End If
                                  '----- Ajusto Importe Recibido
                                  If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                                     CantidadPASO01 = Val(StripString(LTotal.Caption)) - CantidadPASO02 - CantidadPASO03
                                  End If
                                  
                             Case Is = "SEPARADO"
                                  '----- Valido si la Cantidad Capturada Alcanza a Pagar
                                  If VImporteRecibido >= Val(StripString(LTotal.Caption)) Then
                                     Mensaje "El Importe Recibido NO se puede considerar como SEPARADO" & Salto & Salto & _
                                             "Por favor Intente de Nuevo"
                                     Exit Sub
                                  End If
                                  '----- Valido que el pago se al menos del 20% del Total
                                  If CantidadPASO04 < Val(StripString(LMinimo.Caption)) Then
                                     Mensaje "El Importe Recibido es MENOR del 20% del Total a Pagar" & Salto & _
                                             "Mínimo a Pagar: " & LMinimo.Caption
                                  End If
                                  '----- Reconstruyo Efectivo
                                  If VImporteRecibido > CantidadPASO04 Then
                                     CantidadPASO01 = CantidadPASO01 - (VImporteRecibido - CantidadPASO04)
                                  End If
                                  '----- Calculo Saldo Pendiente de Pagar
                                  VSaldo = Val(StripString(LTotal.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03)
                      End Select
                      Screen.MousePointer = 11
                      '----- Obtengo Fecha Límite de Pago
                      VFecha = Format(DameFechaVencimientoTradicional(CDate(Fecha.Text), 30, VFestivo), "yyyymmdd")
                      VFolioSalida = 0
                      '----- Obtegno Número de Remisión Siguiente
                      FolioSiguiente = DameNumeroFolioSiguienteVenta(NoSucursalGLOBAL)
                      '----- Guardo Datos Generales de la Venta
                      Sql = "INSERT INTO SICAEVentasJoyeriaGeneral(NoSucursal, FolioRemision, TipoVenta, Modo, FechaMovimiento, FolioNota, NoVendedor, Cliente, PComisionVoucher, PComisionDebito, SubTotal, Descuento, ComisionVoucher, ComisionDebito, TotalPagar, PagoRecibido, FolioSalida, Estatus, NoUsuario, NoUsuarioDescuento, MotivoDescuento, FechaDescuento, NoUsuarioComision, MotivoComision, FechaComision, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, EstatusPago, FechaLimite, NoBolsa, ImporteEfectivo, ImporteVoucher, ImporteDebito, FechaEnajenacion, HoraEnajenacion, NoUsuarioEnajenacion, Caja, HoraMovimiento) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Left(TipoVenta.Text, 1) & "', '" & Left(Modo.Text, 1) & "', '" & Format(Fecha.Text, "yyyymmdd") & "', '" & Trim(Campo(0).Text) & "', " & Val(Left(Vendedor.Text, 3)) & ", '" & Trim(Campo(1).Text) & "', " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & Val(StripString(LSubTotal.Caption)) & ", " & Val(StripString(LDescuento.Caption)) & ", " & VCImporteVoucher & ", " & VCImporteDebito & ", " & _
                            Val(StripString(LTotal.Caption)) & ", " & VImporteRecibido & ", 0, 'A', " & NoUsuarioGLOBAL & ", " & NoUsuarioReporteGLOBAL & ", '" & MotivoDescuentoPASO & "', '" & IIf(NoUsuarioReporteGLOBAL = 0, " ", Format(Fecha.Text, "yyyymmdd")) & "', " & NoUsuarioComisionGLOBAL & ", '" & MotivoComisionPASO & "', '" & IIf(NoUsuarioComisionGLOBAL = 0, " ", Format(Fecha.Text, "yyyymmdd")) & "', 0, '*', ' ', ' ', '" & IIf(TipoVenta.Text = "TOTAL", "S", "N") & "', '" & VFecha & "', " & Val(Campo(2).Text) & ", " & CantidadPASO01 & ", " & CantidadPASO02 & ", " & CantidadPASO03 & ", ' ', ' ', 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                      '----- Guardo Datos de Pagos en caso de ser Separado
                      NoPagoSiguiente = 0
                      If TipoVenta.Text = "SEPARADO" Then
                         NoPagoSiguiente = DameNumeroPagoSiguienteVenta(NoSucursalGLOBAL, FolioSiguiente)
                         Sql = "INSERT INTO SICAEVentasJoyeriaPagos(NoSucursal, FolioRemision, NoPago, FechaPago, Importe, SaldoPagar, RestoPagar, Estatus, TipoVenta, Modo, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuario, ImporteRecibido, PComisionVoucher, PComisionDebito, ComisionVoucher, ComisionDebito, ImporteEfectivo, ImporteVoucher, ImporteDebito, FechaEnajenacion, HoraEnajenacion, NoUsuarioEnajenacion, Caja, HoraPago) " & _
                               "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & NoPagoSiguiente & ", '" & Format(Fecha.Text, "yyyymmdd") & "', " & CantidadPASO01 + CantidadPASO02 + CantidadPASO03 & ", " & VSaldo & ", " & VSaldo & ", 'A', 'S', '" & Left(Modo.Text, 1) & "', 0, '*', ' ', ' ', " & NoUsuarioGLOBAL & ", " & VImporteRecibido & ", " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & VCImporteVoucher & ", " & VCImporteDebito & ", " & CantidadPASO01 & ", " & CantidadPASO02 & ", " & CantidadPASO03 & ", ' ', ' ', 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Guardo Detalle de la Venta
                      GuardoDetalleVenta NoSucursalGLOBAL, FolioSiguiente
                      '----- Actualizo el Folio de Salida de Inventario en caso da Haber
                      If VFolioSalida <> 0 Then
                         Sql = "UPDATE SICAEVentasJoyeriaGeneral SET FolioSalida = " & VFolioSalida & " " & _
                                                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                      "FolioRemision = " & FolioSiguiente
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Marco Nota de Mostrador como Pagada
                      If VFolioMostrador <> 0 Then
                         Sql = "UPDATE SICAEVentasJoyeriaGeneralMostrador SET Estatus = 'T' " & _
                                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                               "FolioRemision = " & VFolioMostrador & " AND " & _
                                                                               "FechaMovimiento = '" & Format(FechaNotaPASO, "yyyymmdd") & "'"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Impresión del Ticket
                      If ConTICKET = "SI" Then
                         ImprimeTicketVenta FolioSiguiente, Val(Campo(0).Text), NoPagoSiguiente
                      End If
                      Screen.MousePointer = 0
                      '----- Valido Modo de Pago
                      If Modo.Text = "CONTADO" Then
                         '----- Calculo Cambio
                         If TipoVenta.Text = "TOTAL" Then
                            VCambio = VImporteRecibido - Val(Format(LTotal.Caption, "00000000000000.00"))
                         End If
                         '----- Captura Denominación de BILLETE / MONEDA
                         CantidadImportePASO = Val(Format(VImporteRecibido, "00000000000000.00"))
                         CambioPASO = 0
                         If VCambio <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
                         NoCajaPASO = NumeroCAJA
                         ProvienePASO = "PAGO DE VENTA DE JOYERIA"
                         TipoPASO = "ENTRADA"
                         SignoPASO = "+"
                         FolioMovimientoPASO = FolioSiguiente
                         PagoPASO = NoPagoSiguiente
                         MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                         MBCapturaDenominacion.LImporte.Caption = Format(VImporteRecibido, "$###,##0.00")
                         MBCapturaDenominacion.Show 1
                         DoEvents
                         '----- Regreso Cambio
                         If VCambio <> 0 Then
                            CantidadImportePASO = Val(Format(VCambio, "00000000000000.00"))
                            CambioPASO = 0
                            MensajePASO = "SI"
                            NoCajaPASO = NumeroCAJA
                            ProvienePASO = "CAMBIO"
                            TipoPASO = "SALIDA"
                            SignoPASO = "-"
                            FolioMovimientoPASO = 0
                            PagoPASO = 0
                            MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                            MBCapturaDenominacion.LImporte.Caption = Format(VCambio, "$###,##0.00")
                            MBCapturaDenominacion.Show 1
                            DoEvents
                         End If
                      End If
                   End If
                Else
                   '******************************************
                   '*                                        *
                   '*     P A G O S    P A R C I A L E S     *
                   '*                                        *
                   '******************************************
                   If Siono("Desea Confirmar el Movimiento ?") = True Then
                      CantidadPASO01 = 0: CantidadPASO02 = 0: CantidadPASO03 = 0: CantidadPASO04 = 0: CantidadPASO05 = 0: NoPagoSiguiente = 0
                      ModoPASO = Left(Modo.Text, 1)
                      MJAceptarPagoVentaJoyeria.TImporte.Caption = "Importe de Pago:"
                      MJAceptarPagoVentaJoyeria.TImporte.Visible = True
                      MJAceptarPagoVentaJoyeria.Campo(3).Visible = True
                      MJAceptarPagoVentaJoyeria.Campo(3).Enabled = True
                      MJAceptarPagoVentaJoyeria.LTotal.Caption = LSaldo.Caption
                      MJAceptarPagoVentaJoyeria.Campo(3).Text = "$0.00"
                      MJAceptarPagoVentaJoyeria.Show 1
                      VImporteRecibido = CantidadPASO01 + CantidadPASO02 + CantidadPASO03
                      VCImporteVoucher = CantidadPASO02 - (CantidadPASO02 / (1 + (VComisionVoucherCredito / 100)))
                      VCImporteDebito = CantidadPASO03 - (CantidadPASO03 / (1 + (VComisionVoucherDebito / 100)))
                      LCambio.Caption = Format(CantidadPASO05, "$###,##0.00")
                      LCambio.Refresh
                      '----- Valido si la Cantidad Capturada es menor al Pago
                      If VImporteRecibido <= 0 Then
                         Mensaje "El Importe Recibido debe de ser MAYOR de CERO" & Salto & Salto & _
                                 "Por favor Intente de Nuevo"
                         Pagos.SetFocus
                         Exit Sub
                      End If
                      '----- Valido Importe a Pagar en CERO
                      If CantidadPASO04 = 0 Then
                         Mensaje "El Importe del Pago NO puede ser CERO"
                         Exit Sub
                      End If
                      '----- Valido Importe de Separado o Pago
                      If VImporteRecibido < CantidadPASO04 Then
                         Mensaje "El Importe del Pago es MAYOR al Total Recibido"
                         Exit Sub
                      End If
                      '----- Valido Pago relacionado con Modo de Venta
                      If Modo.Text = "CONTADO" Then
                         If CantidadPASO02 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "DEBITO" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO02 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "MIXTO" Then
                         If CantidadPASO01 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                         If CantidadPASO02 = 0 And CantidadPASO03 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            Exit Sub
                         End If
                      End If
                      '----- Valido Voucher
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO04 <> 0 Then
                            If VImporteRecibido > CantidadPASO04 Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Importe del Separado"
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               Exit Sub
                            End If
                         End If
                      End If
                      '----- Valido Débito
                      If Modo.Text = "DEBITO" Then
                         If CantidadPASO04 <> 0 Then
                            If VImporteRecibido > CantidadPASO04 Then
                               MensajeError "En Transacciones de Débito el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Importe del Separado"
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Débito el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               Exit Sub
                            End If
                         End If
                      End If
                      '----- Valido si hay Cambio
                      If CantidadPASO04 = Val(StripString(LSaldo.Caption)) Then
                         '----- Ajusto Importe Recibido con Saldo
                         If VImporteRecibido > Val(StripString(LSaldo.Caption)) Then
                            CantidadPASO01 = Val(StripString(LSaldo.Caption)) - CantidadPASO02 - CantidadPASO03
                         End If
                      Else
                         '----- Ajusto Importe Recibido con Importe de Pago
                         If VImporteRecibido > CantidadPASO04 Then
                            CantidadPASO01 = CantidadPASO04 - CantidadPASO02 - CantidadPASO03
                         End If
                      End If
                      '----- Determino Tipo de Venta
                      If Val(StripString(LSaldo.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03) <= 0 Then
                         VTipoVenta = "L"
                      Else
                         VTipoVenta = "P"
                      End If
                      '----- Importe Cobrado
                      VImporteCobrado = IIf(VTipoVenta = "P", CantidadPASO01 + CantidadPASO02 + CantidadPASO03, Val(StripString(LSaldo.Caption)))
                      '----- Guardo Pago
                      Screen.MousePointer = 11
                      NoPagoSiguiente = DameNumeroPagoSiguienteVenta(NoSucursalGLOBAL, Val(Campo(0).Text))
                      Sql = "INSERT INTO SICAEVentasJoyeriaPagos(NoSucursal, FolioRemision, NoPago, FechaPago, Importe, SaldoPagar, RestoPagar, Estatus, TipoVenta, Modo, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuario, ImporteRecibido, PComisionVoucher, PComisionDebito, ComisionVoucher, ComisionDebito, ImporteEfectivo, ImporteVoucher, ImporteDebito, FechaEnajenacion, HoraEnajenacion, NoUsuarioEnajenacion, Caja, HoraPago) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & Val(Campo(0).Text) & ", " & NoPagoSiguiente & ", '" & Format(Fecha.Text, "yyyymmdd") & "', " & VImporteCobrado & ", " & Val(StripString(LSaldo.Caption)) & ", " & IIf(VTipoVenta = "P", Val(StripString(LSaldo.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03), 0) & ", 'A', '" & VTipoVenta & "', '" & Left(Modo.Text, 1) & "', 0, '*', ' ', ' ', " & NoUsuarioGLOBAL & ", " & VImporteRecibido & ", " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & VCImporteVoucher & ", " & VCImporteDebito & ", " & CantidadPASO01 & ", " & CantidadPASO02 & ", " & CantidadPASO03 & ", ' ', ' ', 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                      '----- Cambio Estatus de Pago en caso de estar pagado en su Totalidad
                      If Val(StripString(LSaldo.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03) <= 0 Then
                         Sql = "UPDATE SICAEVentasJoyeriaGeneral SET EstatusPago = 'S' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                            "FolioRemision = " & Val(Campo(0).Text)
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Impresión del Ticket
                      If ConTICKET = "SI" Then
                         ImprimeTicketPago Val(Campo(0).Text), NoPagoSiguiente
                      End If
                      '----- Marco Nota de Mostrador como Pagada
                      If VFolioMostrador <> 0 Then
                         Sql = "UPDATE SICAEVentasJoyeriaGeneralMostrador SET Estatus = 'T' " & _
                                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                               "FolioRemision = " & VFolioMostrador & " AND " & _
                                                                               "FechaMovimiento = '" & Format(FechaNotaPASO, "yyyymmdd") & "'"
                         SCONEXION.Execute (Sql)
                      End If
                      Screen.MousePointer = 0
                      '----- Valido Modo de Pago
                      If Modo.Text = "CONTADO" Then
                         '----- Calculo Cambio
                         VCambio = VImporteRecibido - VImporteCobrado
                         '----- Captura Denominación de BILLETE / MONEDA
                         CantidadImportePASO = Val(Format(VImporteCobrado, "00000000000000.00"))
                         CambioPASO = 0
                         If VCambio <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
                         NoCajaPASO = NumeroCAJA
                         ProvienePASO = "PAGO DE VENTA DE JOYERIA"
                         TipoPASO = "ENTRADA"
                         SignoPASO = "+"
                         FolioMovimientoPASO = Val(Campo(0).Text)
                         PagoPASO = NoPagoSiguiente
                         MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                         MBCapturaDenominacion.LImporte.Caption = Format(VImporteCobrado, "$###,##0.00")
                         MBCapturaDenominacion.Show 1
                         DoEvents
                         '----- Regreso Cambio
                         If VCambio <> 0 Then
                            CantidadImportePASO = Val(Format(VCambio, "00000000000000.00"))
                            CambioPASO = 0
                            MensajePASO = "SI"
                            NoCajaPASO = NumeroCAJA
                            ProvienePASO = "CAMBIO"
                            TipoPASO = "SALIDA"
                            SignoPASO = "-"
                            FolioMovimientoPASO = Val(Campo(0).Text)
                            PagoPASO = NoPagoSiguiente
                            MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                            MBCapturaDenominacion.LImporte.Caption = Format(VCambio, "$###,##0.00")
                            MBCapturaDenominacion.Show 1
                            DoEvents
                         End If
                      End If
                   End If
                End If
                Limpiar
                TipoVenta.SetFocus
                
           Case Is = 4
                '**************************************
                '*                                    *
                '*     L I M P I A R    D A T O S     *
                '*                                    *
                '**************************************
                Limpiar
                TipoVenta.SetFocus
                
           Case Is = 5
                '*********************
                '*                   *
                '*     S A L I R     *
                '*                   *
                '*********************
                Unload Me
    End Select
End Sub
Private Sub Quitar_Click()
    '----- Quitar Movimiento de Detalle
    If Datavacio(Data1.Recordset, "") = False Then
       If Siono("Concepto: " & Data1.Recordset!Concepto & Salto & Salto & "Desea Eliminar este Concepto ?") = True Then
          Data1.Recordset.Delete adAffectCurrent
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D1
          CalculaTotales
       End If
    End If
    Detalle.SetFocus
End Sub
Private Sub TipoVenta_Click()
    Select Case TipoVenta.Text
           Case Is = "PAGOS"
                Vendedor.Enabled = False
                Campo(1).Enabled = False
                Detalle.Enabled = False
                Agregar.Enabled = False
                Quitar.Enabled = False
                FPagos.Enabled = True
                FPagos.Visible = True
                TPagos.Visible = True
                LTotalPagos.Visible = True
                TSaldo.Visible = True
                LSaldo.Visible = True
                TFechaLimite.Visible = True
                LFechaLimite.Visible = True
                TMinimo.Visible = False
                LMinimo.Visible = False
                LBolsa.Visible = False
                Campo(2).Visible = False
                LBolsa.Enabled = False
                Campo(2).Enabled = False
                LFolio.Caption = "Nota de Remisión:"
                Campo(0).Text = ""
                NotaMostrador.Visible = False
                               
           Case Is = "TOTAL"
                Vendedor.Enabled = True
                Campo(1).Enabled = True
                Detalle.Enabled = True
                Agregar.Enabled = True
                Quitar.Enabled = True
                FPagos.Enabled = False
                FPagos.Visible = False
                TPagos.Visible = False
                LTotalPagos.Visible = False
                TSaldo.Visible = False
                LSaldo.Visible = False
                TFechaLimite.Visible = False
                LFechaLimite.Visible = False
                TMinimo.Visible = False
                LMinimo.Visible = False
                LBolsa.Visible = False
                Campo(2).Visible = False
                LBolsa.Enabled = False
                Campo(2).Enabled = False
                LFolio.Caption = "Nota de Mostrador:"
                NotaMostrador.Visible = True
                
           Case Is = "SEPARADO"
                Vendedor.Enabled = True
                Campo(1).Enabled = True
                Detalle.Enabled = True
                Agregar.Enabled = True
                Quitar.Enabled = True
                FPagos.Enabled = False
                FPagos.Visible = False
                TPagos.Visible = False
                LTotalPagos.Visible = False
                TSaldo.Visible = False
                LSaldo.Visible = False
                TFechaLimite.Visible = False
                LFechaLimite.Visible = False
                TMinimo.Visible = True
                LMinimo.Visible = True
                LBolsa.Visible = True
                Campo(2).Visible = True
                LBolsa.Enabled = True
                Campo(2).Enabled = True
                LFolio.Caption = "Nota de Mostrador:"
                NotaMostrador.Visible = True
    End Select
End Sub
Private Sub TipoVenta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoVenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Nota de Mostrador
                Opciones_Click 1
           Case Is = 2  '----- Cargar Nota de Mostrador
                Opciones_Click 2
           Case Is = 3  '----- Aceptar Pago
                Opciones_Click 3
           Case Is = 4  '----- Limpiar Datos
                Opciones_Click 4
           Case Is = 5  '----- Salir
                Opciones_Click 5
    End Select
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VComisionVoucherCredito = IIf(IsNull(D0!ComisionVoucher), 0, D0!ComisionVoucher)
       VComisionVoucherDebito = IIf(IsNull(D0!ComisionDebito), 0, D0!ComisionDebito)
       VFestivo = IIf(IsNull(D0!TomarFestivos), "N", Trim(D0!TomarFestivos))
       VTelefono01 = IIf(IsNull(D0!Telefono01), "", "Tel. " + Trim(D0!Telefono01))
       VTelefono02 = IIf(IsNull(D0!Telefono02), "", "Tel. " + Trim(D0!Telefono02))
       VTelefono = ""
       If Vacio(VTelefono01) = "N" Then
          VTelefono = AjustaCentro(VTelefono01, 30)
       End If
       If Vacio(VTelefono02) = "N" Then
          VTelefono = VTelefono + Salto + AjustaCentro(VTelefono02, 30)
       End If
    Else
       VComisionVoucherCredito = 0: VFestivo = "N": VComisionVoucherDebito = 0: VTelefono = ""
    End If
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LFecha.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    Fecha.Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    LFolio.Caption = "Nota de Mostrador:"
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = ""
    TipoVenta.ListIndex = 0
    Modo.ListIndex = 0
    LSubTotal.Caption = "$0.00"
    LDescuento.Caption = "$0.00"
    LTotal.Caption = "$0.00"
    LCambio.Caption = "$0.00"
    LTotalPagos.Caption = "$0.00"
    LSaldo.Caption = "$0.00"
    LMinimo.Caption = "$0.00"
    LFechaLimite.Caption = ""
    FolioPASO = 0
    VFolioMostrador = 0
    VFolioSalida = 0
    FolioSiguiente = 0
    MotivoDescuentoPASO = "*"
    MotivoComisionPASO = "*"
    NoUsuarioComisionGLOBAL = 0
    NoUsuarioReporteGLOBAL = 0
    TMinimo.Visible = False
    LMinimo.Visible = False
    TipoVenta.Enabled = True
    Modo.Enabled = True
    SWComision = False
    SWCambiar = True
    Pagos.Enabled = False
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM DetallesJoyeriaBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosJoyeriaBUFFER")
    '----- Inicializo Detalle de Captura
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Inicializo Pagos
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosJoyeriaBUFFER ORDER BY NoPago"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    '----- Defino Tipo de Captura
    If TipoVentaGLOBAL = "MOSTRADOR" Then
       '*****************************
       '*                           *
       '*     M O S T R A D O R     *
       '*                           *
       '*****************************
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = False
       Toolbar1.Buttons(3).Enabled = False
       Toolbar1.Buttons(4).Enabled = True
       Toolbar1.Buttons(5).Enabled = True
       Opciones(1).Enabled = True
       Opciones(2).Enabled = False
       Opciones(3).Enabled = False
       Opciones(4).Enabled = True
       Opciones(5).Enabled = True
       Campo(0).Text = "NUEVO"
       Campo(0).Enabled = False
    Else
       '*******************
       '*                 *
       '*     C A J A     *
       '*                 *
       '*******************
       Toolbar1.Buttons(1).Enabled = False
       Toolbar1.Buttons(2).Enabled = True
       Toolbar1.Buttons(3).Enabled = True
       Toolbar1.Buttons(4).Enabled = True
       Toolbar1.Buttons(5).Enabled = True
       Opciones(1).Enabled = False
       Opciones(2).Enabled = True
       Opciones(3).Enabled = True
       Opciones(4).Enabled = True
       Opciones(5).Enabled = True
       Campo(0).Enabled = True
    End If
End Sub
Private Sub Vendedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Vendedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CargoVendedores()
    '----- Cargo Vendedores
    Sql = "SELECT * FROM SICAECatalogoVendedores ORDER BY NombreVendedor"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Vendedor.Clear
       While Not D1.EOF
             '----- Agrego Vendedor
             Vendedor.AddItem Format(D1!NoVendedor, "000") + ": " + Trim(D1!NombreVendedor)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Vendedor.ListIndex = 0
    End If
End Sub
Private Sub CalculaTotales()
    '----- Inicializo Valores
    VSubTotal = 0: VDescuento = 0: VTotal = 0: VPagos = 0
    '----- Calculo Totales del Detalle de la Venta
    Set D3 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SImporte FROM DetallesJoyeriaBUFFER"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       VSubTotal = IIf(IsNull(D3!SImporte), 0, D3!SImporte)
    End If
    '----- Obtengo Descuento
    VDescuento = Val(StripString(LDescuento.Caption))
    '----- Calculo Total Venta
    VTotal = Val(Format(VSubTotal - VDescuento, "0000000000000.00"))
    '----- Actualizo Valores
    LSubTotal.Caption = Format(VSubTotal, "$###,###,##0.00")
    LTotal.Caption = Format(VTotal, "$###,###,##0.00")
    LMinimo.Caption = Format(Round(VTotal * 0.2, 0), "$###,###,##0.00")
    '----- Calculo Total de Pagos
    If TipoVenta.Text = "PAGOS" Then
       Set D3 = New ADODB.Recordset
       Sql = "SELECT Sum(Importe) AS SImporte FROM PagosJoyeriaBUFFER"
       D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D3, "") = False Then
          VPagos = IIf(IsNull(D3!SImporte), 0, D3!SImporte)
       End If
       LTotalPagos.Caption = Format(VPagos, "$###,###,##0.00")
       LSaldo.Caption = Format(Val(StripString(LTotal.Caption)) - VPagos, "$###,###,##0.00")
    End If
    DoEvents
End Sub
Private Sub HazCambioCantidad()
    '----- Proceso para Cambiar Concepto del Detalle de una Venta
    If SWCambiar = True Then
       If Datavacio(Data1.Recordset, "") = False Then
          CantidadPASO = Data1.Recordset!Cantidad
          NoCategoriaPASO = Data1.Recordset!NoCategoriaJoyeria
          ImportePASO = Data1.Recordset!Importe
          NoClasificacionPASO = Data1.Recordset!NoClasificacion
          ConceptoPASO = Data1.Recordset!Concepto
          CotizacionPASO = Data1.Recordset!Cotizacion
          SWTipoCaptura = "VENTA"
          MJCapturaConceptosVentaJoyeria.Show 1
          If CantidadPASO <> 0 Then
             Screen.MousePointer = 11
             '----- Conservo Valores de Moviento
             MovPASO = Data1.Recordset!Consecutivo
             '----- Actualizo Cantidad
             Sql = "UPDATE DetallesJoyeriaBUFFER SET Cantidad = " & CantidadPASO & ", " & _
                                                    "Concepto = '" & ConceptoPASO & "', " & _
                                                    "Importe = " & ImportePASO & ", " & _
                                                    "Cotizacion = " & CotizacionPASO & ", " & _
                                                    "NoCategoriaJoyeria = " & NoCategoriaPASO & ", " & _
                                                    "NoClasificacion = " & NoClasificacionPASO & ", " & _
                                                    "Categoria = '" & DameNombreCategoriaJoyeria(NoCategoriaPASO) & "', " & _
                                                    "NombreClasificacion = '" & DameNombreClasificacionJoyeria(NoClasificacionPASO) & "' " & _
                                                    "WHERE Consecutivo = " & MovPASO
             SBUFFER.Execute (Sql)
             '----- Refresco Grid
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
             D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
             Set Data1.Recordset = D1
             '----- Posiciono último registro cambiado
             Data1.Recordset.MoveFirst
             Data1.Recordset.Find "Consecutivo = " & MovPASO
             DoEvents
             CalculaTotales
             Detalle.SetFocus
             Screen.MousePointer = 0
          End If
       End If
    End If
End Sub
Private Sub GuardoDetalleVenta(S As Integer, F As Long)
    '----- Guardo Detalle de la Venta
    Primero = 0
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta del Buffer a Tabla Real
             Sql = "INSERT INTO SICAEVentasJoyeriaDetalle(NoSucursal, FolioRemision, Consecutivo, Cantidad, NoCategoriaJoyeria, NoClasificacion, Importe, Concepto, Cotizacion) " & _
                   "VALUES(" & S & ", " & F & ", " & D2!Consecutivo & ", " & D2!Cantidad & ", " & D2!NoCategoriaJoyeria & ", " & D2!NoClasificacion & ", " & D2!Importe & ", '" & D2!Concepto & "', " & D2!Cotizacion & ")"
             SCONEXION.Execute (Sql)
             '----- Genero Orden de Salida de Inventario de Joyería
             If SiAfectaInventarioJoyeria(D2!NoCategoriaJoyeria) = "S" Then
                If Primero = 0 Then
                   VFolioSalida = DameNumeroFolioInventario(S, Format(Fecha.Text, "yyyy"), "SALIDA")
                   Primero = 1
                End If
                '----- Inserto Salida Inventario
                Sql = "INSERT INTO SICAEInventarioJoyeriaSalidas(NoSucursal, AnioSalida, FolioSalida, Consecutivo, FechaSalida, NoCategoriaJoyeria, NoClasificacion, TipoSalida, Observacion, Cantidad, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion) " & _
                      "VALUES(" & S & ", " & Format(Fecha.Text, "yyyy") & ", " & VFolioSalida & ", " & D2!Consecutivo & ", '" & Format(Fecha.Text, "yyyymmdd") & "', " & D2!NoCategoriaJoyeria & ", " & D2!NoClasificacion & ", " & IIf(Trim(TipoVenta.Text) = "SEPARADO", 2, 1) & ", 'SALIDA POR VENTA CON FOLIO " & FolioSiguiente & "', " & D2!Cantidad & ", 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ')"
                SCONEXION.Execute (Sql)
                '----- Afecto Inventario
                AfectaInventarioJoyeria S, D2!NoCategoriaJoyeria, D2!NoClasificacion, D2!Cantidad, "-"
             End If
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub GuardoDetalleVentaMostrador(S As Integer, F As Long, Fec As String)
    '----- Guardo Detalle de la Venta Mostrador
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta del Buffer a Tabla Real de Mostrador
             Sql = "INSERT INTO SICAEVentasJoyeriaDetalleMostrador(NoSucursal, FolioRemision, Consecutivo, FechaMovimiento, Cantidad, NoCategoriaJoyeria, NoClasificacion, Importe, Concepto, Cotizacion) " & _
                   "VALUES(" & S & ", " & F & ", " & D2!Consecutivo & ", '" & Format(Fec, "yyyymmdd") & "', " & D2!Cantidad & ", " & D2!NoCategoriaJoyeria & ", " & D2!NoClasificacion & ", " & D2!Importe & ", '" & D2!Concepto & "', " & D2!Cotizacion & ")"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub CargoPagos(S As Integer, F As Long)
    '----- Elimino Buffer de Pagos
    SBUFFER.Execute ("DELETE FROM PagosJoyeriaBUFFER")
    '----- Cargo los Pagos de una misma Nota de Remisión
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & S & " AND " & _
                                                      "FolioRemision = " & F & " AND " & _
                                                      "Estatus = 'A' " & _
                                                      "ORDER BY NoPago"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Pagos hechos en el Buffer
             Sql = "INSERT INTO PagosJoyeriaBUFFER(NoPago, FechaPago, Importe) " & _
                   "VALUES(" & D2!NoPago & ", '" & Format(Mid(D2!FechaPago, 7, 2) + "/" + Mid(D2!FechaPago, 5, 2) + "/" + Mid(D2!FechaPago, 1, 4), "dd-mmm-yyyy") & "', " & D2!Importe & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
       '----- Refresco Pagos
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM PagosJoyeriaBUFFER ORDER BY NoPago"
       D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data2.Recordset = D2
    End If
End Sub
Private Sub CargoDetalleVenta(S As Integer, F As Long)
    '----- Elimino Buffer de Captura de Detalle
    SBUFFER.Execute ("DELETE FROM DetallesJoyeriaBUFFER")
    '----- Cargo Detalle de la Venta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & S & " AND " & _
                                                        "FolioRemision = " & F & " " & _
                                                        "ORDER BY Consecutivo"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta al Buffer
             Sql = "INSERT INTO DetallesJoyeriaBUFFER(Consecutivo, Cantidad, NoCategoriaJoyeria, Categoria, NoClasificacion, NombreClasificacion, Concepto, Importe, Cotizacion) " & _
                   "VALUES(" & D2!Consecutivo & ", " & D2!Cantidad & ", " & D2!NoCategoriaJoyeria & ", '" & DameNombreCategoriaJoyeria(D2!NoCategoriaJoyeria) & "', " & D2!NoClasificacion & ", '" & DameNombreClasificacionJoyeria(D2!NoClasificacion) & "', '" & D2!Concepto & "', " & D2!Importe & ", " & D2!Cotizacion & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
       '----- Refresco Detalle de Captura
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
    End If
    '----- Obtengo Datos Generales
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & S & " AND " & _
                                                        "FolioRemision = " & F
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       Select Case D2!Modo
              Case Is = "C"
                   Modo.ListIndex = 0
              Case Is = "V"
                   Modo.ListIndex = 1
              Case Is = "D"
                   Modo.ListIndex = 2
              Case Is = "M"
                   Modo.ListIndex = 3
       End Select
       Campo(1).Text = IIf(IsNull(D2!Cliente), "", Trim(D2!Cliente))
       Campo(2).Text = IIf(IsNull(D2!NoBolsa), 0, D2!NoBolsa)
       LDescuento.Caption = IIf(IsNull(D2!Descuento), "$0.00", Format(D2!Descuento, "$###,##0.00"))
       MotivoDescuentoPASO = IIf(IsNull(D2!MotivoDescuento), "*", Trim(D2!MotivoDescuento))
       NoUsuarioReporteGLOBAL = IIf(IsNull(D2!NoUsuarioDescuento), 0, D2!NoUsuarioDescuento)
       Vendedor.Text = Format(D2!NoVendedor, "000") + ": " + DameNombreVendedor(D2!NoVendedor)
       VFechaLimite = IIf(IsNull(D2!FechaLimite), "", Format(Mid(D2!FechaLimite, 7, 2) + "/" + Mid(D2!FechaLimite, 5, 2) + "/" + Mid(D2!FechaLimite, 1, 4), "dd-mmm-yyyy"))
       LFechaLimite.Caption = VFechaLimite
       LFechaLimite.Refresh
    End If
    CalculaTotales
End Sub
Private Sub CargoDetalleVentaMostrador(S As Integer, F As Long, Fec As String)
    '----- Elimino Buffer de Captura de Detalle
    SBUFFER.Execute ("DELETE FROM DetallesJoyeriaBUFFER")
    '----- Cargo Detalle de la Venta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaDetalleMostrador WHERE NoSucursal = " & S & " AND " & _
                                                                 "FolioRemision = " & F & " AND " & _
                                                                 "FechaMovimiento = '" & Format(Fec, "yyyymmdd") & "' " & _
                                                                 "ORDER BY Consecutivo"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta al Buffer
             Sql = "INSERT INTO DetallesJoyeriaBUFFER(Consecutivo, Cantidad, NoCategoriaJoyeria, Categoria, NoClasificacion, NombreClasificacion, Concepto, Importe, Cotizacion) " & _
                   "VALUES(" & D2!Consecutivo & ", " & D2!Cantidad & ", " & D2!NoCategoriaJoyeria & ", '" & DameNombreCategoriaJoyeria(D2!NoCategoriaJoyeria) & "', " & D2!NoClasificacion & ", '" & DameNombreClasificacionJoyeria(D2!NoClasificacion) & "', '" & D2!Concepto & "', " & D2!Importe & ", " & D2!Cotizacion & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
       '----- Refresco Detalle de Captura
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
    End If
    '----- Obtengo Datos Generales
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaGeneralMostrador WHERE NoSucursal = " & S & " AND " & _
                                                                 "FolioRemision = " & F & " AND " & _
                                                                 "FechaMovimiento = '" & Format(Fec, "yyyymmdd") & "'"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       TipoVenta.ListIndex = IIf(IsNull(D2!TipoVenta), 0, IIf(D2!TipoVenta = "T", 0, 1))
       Select Case D2!Modo
              Case Is = "C"
                   Modo.ListIndex = 0
              Case Is = "V"
                   Modo.ListIndex = 1
              Case Is = "D"
                   Modo.ListIndex = 2
              Case Is = "M"
                   Modo.ListIndex = 3
       End Select
       Campo(0).Text = IIf(IsNull(D2!FolioNota), "0", Trim(D2!FolioNota))
       Campo(1).Text = IIf(IsNull(D2!Cliente), " ", Trim(D2!Cliente))
       Campo(2).Text = IIf(IsNull(D2!NoBolsa), 0, D2!NoBolsa)
       Vendedor.Text = Format(D2!NoVendedor, "000") + ": " + DameNombreVendedor(D2!NoVendedor)
       LDescuento.Caption = IIf(IsNull(D2!Descuento), "$0.00", Format(D2!Descuento, "$###,##0.00"))
       MotivoDescuentoPASO = IIf(IsNull(D2!MotivoDescuento), "*", Trim(D2!MotivoDescuento))
       NoUsuarioReporteGLOBAL = IIf(IsNull(D2!NoUsuarioDescuento), 0, D2!NoUsuarioDescuento)
       VFechaLimite = IIf(IsNull(D2!FechaLimite), " ", Format(Mid(D2!FechaLimite, 7, 2) + "/" + Mid(D2!FechaLimite, 5, 2) + "/" + Mid(D2!FechaLimite, 1, 4), "dd-mmm-yyyy"))
       LFechaLimite.Caption = VFechaLimite
       LFechaLimite.Refresh
    End If
    CalculaTotales
End Sub
Private Sub ImprimeTicketVenta(F As Long, FN As Long, NP As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro("====================", 20)
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    Printer.Print " " + AjustaCentro("====================", 20)
    If Vacio(VTelefono) = "N" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print VTelefono
       Printer.FontBold = True
    End If
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro("NOTA DE REMISION", 20)
    If Trim(TipoVenta.Text) = "SEPARADO" Then
       Printer.Print " " + AjustaCentro("S E P A R A D O", 20)
    Else
       Printer.Print " " + AjustaCentro("T O T A L", 20)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    If NP = 0 Then
       Printer.Print AjustaCentro("NUMERO " & F, 16)
    Else
       Printer.Print AjustaCentro("NUMERO " & F & "-" & NP, 16)
    End If
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " C L I E N T E: "
    Printer.Print " " + AjustaIzq(Campo(1).Text, 30)
    Printer.Print " Folio de Nota: " & FN
    If NP <> 0 Then
       Printer.Print " Pago Número  : " & NP
    End If
    If Val(Campo(2).Text) <> 0 Then
       Printer.Print " No. Bolsa    : " & Campo(2).Text
    End If
    Printer.Print " "
    Printer.Print "   CANT.   C A T E G O R I A  "
    Printer.Print " -------- --------------------"
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       D3.MoveFirst
       While Not D3.EOF
             '----- Imprimo Detalle
             Printer.Print " " + AjustaDer(Format(D3!Cantidad, "#,##0.00"), 8) + " " + Left(D3!Categoria, 16) + " " + Left(D3!NombreClasificacion, 3)
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    '----- Pago Recibido
    Printer.Print " "
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(LTotal.Caption, 14)
    If Trim(TipoVenta.Text) = "SEPARADO" Then
       Printer.Print " SEPARADO     : " + AjustaDer(Format(CantidadPASO04, "$##,###,##0.00"), 14)
    End If
    Printer.Print " PAGO RECIBIDO: " + AjustaDer(Format(VImporteRecibido, "$##,###,##0.00"), 14)
    Printer.Print " CAMBIO       : " + AjustaDer(LCambio.Caption, 14)
    If Modo.Text = "MIXTO" Then
       If CantidadPASO01 <> 0 Then
          Printer.Print " EFECTIVO     : " + AjustaDer(Format(CantidadPASO01, "$##,###,##0.00"), 14)
       End If
       If CantidadPASO02 <> 0 Then
          Printer.Print " VOUCHER      : " + AjustaDer(Format(CantidadPASO02, "$##,###,##0.00"), 14)
       End If
       If CantidadPASO03 <> 0 Then
          Printer.Print " DEBITO       : " + AjustaDer(Format(CantidadPASO03, "$##,###,##0.00"), 14)
       End If
    End If
    If Trim(TipoVenta.Text) = "SEPARADO" Then
       Printer.Print " SALDO A PAGAR: " + AjustaDer(Format(VSaldo, "$##,###,##0.00"), 14)
       Printer.Print " FECHA LIMITE : " + Format(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4), "dd-mmm-yyyy")
    End If
    Printer.Print " "
    Printer.Print " TIPO DE PAGO : " + Trim(Modo.Text)
    Printer.Print " TIPO DE VENTA: " + Trim(TipoVenta.Text)
    Printer.Print " "
    '----- Imprimo Final del Ticket
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 18) + " (" & NumeroCAJA & ")"
    Printer.Print " VENDE: " + AjustaIzq(Mid(Vendedor.Text, 6, 23), 23)
    Printer.Print " FECHA: " + Format(Fecha.Text, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketPago(F As Long, FR As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro("====================", 20)
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    Printer.Print " " + AjustaCentro("====================", 20)
    If Vacio(VTelefono) = "N" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print VTelefono
       Printer.FontBold = True
    End If
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    If VTipoVenta = "L" Then
       Printer.Print " " + AjustaCentro("LIQUIDACION  DE", 20)
       Printer.Print " " + AjustaCentro("S E P A R A D O", 20)
    Else
       Printer.Print " " + AjustaCentro("PAGO DE SEPARADO", 20)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print AjustaCentro("PAGO " & F & "-" & FR, 16)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " C L I E N T E: "
    Printer.Print " " + AjustaIzq(Campo(1).Text, 30)
    Printer.Print " Nota de Remisión: " & F
    If Val(Campo(2).Text) <> 0 Then
       Printer.Print " No. Bolsa       : " & Campo(2).Text
    End If
    If VTipoVenta = "L" Then
       Printer.Print " "
       Printer.Print "   CANT.   C A T E G O R I A  "
       Printer.Print " -------- --------------------"
       Set D3 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesJoyeriaBUFFER ORDER BY Consecutivo"
       D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D3, "") = False Then
          D3.MoveFirst
          While Not D3.EOF
                '----- Imprimo Detalle
                Printer.Print " " + AjustaDer(Format(D3!Cantidad, "#,##0.00"), 8) + " " + Left(D3!Categoria, 16) + " " + Left(D3!NombreClasificacion, 3)
                '----- Siguiente Registro
                D3.MoveNext
          Wend
       End If
    End If
    Printer.Print " "
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(LTotal.Caption, 14)
    Printer.Print " IMPORTE PAGO : " + AjustaDer(Format(CantidadPASO04, "$##,###,##0.00"), 14)
    Printer.Print " SALDO A PAGAR: " + AjustaDer(LSaldo.Caption, 14)
    Printer.Print " PAGO RECIBIDO: " + AjustaDer(Format(VImporteRecibido, "$##,###,##0.00"), 14)
    Printer.Print " CAMBIO       : " + AjustaDer(LCambio.Caption, 14)
    If Modo.Text = "MIXTO" Then
       If CantidadPASO01 <> 0 Then
          Printer.Print " EFECTIVO     : " + AjustaDer(Format(CantidadPASO01, "$##,###,##0.00"), 14)
       End If
       If CantidadPASO02 <> 0 Then
          Printer.Print " VOUCHER      : " + AjustaDer(Format(CantidadPASO02, "$##,###,##0.00"), 14)
       End If
       If CantidadPASO03 <> 0 Then
          Printer.Print " DEBITO       : " + AjustaDer(Format(CantidadPASO03, "$##,###,##0.00"), 14)
       End If
    End If
    If VTipoVenta <> "L" Then
       Printer.Print " RESTO A PAGAR: " + AjustaDer(Format(Val(StripString(LSaldo.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03), "$##,###,##0.00"), 14)
    End If
    Printer.Print " "
    If VTipoVenta = "L" Then
       Printer.Print AjustaCentro("NOTA DE REMISION PAGADA", 30)
       Printer.Print AjustaCentro("EN SU TOTALIDAD", 30)
       Printer.Print " "
    End If
    '----- Imprimo Final del Ticket
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 18) + " (" & NumeroCAJA & ")"
    Printer.Print " VENDE: " + AjustaIzq(Mid(Vendedor.Text, 6, 23), 23)
    Printer.Print " FECHA: " + Format(Fecha.Text, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketMostrador(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro("====================", 20)
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    Printer.Print " " + AjustaCentro("====================", 20)
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro("NOTA DE MOSTRADOR", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print AjustaCentro(Format(FechaSISTEMA, "dd-mmm-yyyy"), 16)
    Printer.Print AjustaCentro("NUMERO " & F, 16)
    Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("Folio de Nota: " + Format(FechaSISTEMA, "yymmdd") + Format(F, "000"), 30)
    If Val(Campo(2).Text) <> 0 Then
       Printer.Print AjustaCentro("No. Bolsa: " & Campo(2).Text, 30)
    End If
    Printer.FontSize = 14
    Printer.Print AjustaCentro("TOTAL A PAGAR", 20)
    Printer.Print " " + AjustaCentro(LTotal.Caption, 20)
    Printer.FontSize = 10
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
