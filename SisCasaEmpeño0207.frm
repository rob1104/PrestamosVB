VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MECapturaVentasElectronicos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Ventas de Electrónicos"
   ClientHeight    =   9630
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12225
   Icon            =   "SisCasaEmpeño0207.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9630
   ScaleWidth      =   12225
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   840
      Top             =   10020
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
      Height          =   1815
      Left            =   60
      TabIndex        =   15
      Top             =   840
      Width           =   12135
      Begin VB.CommandButton NotaMostrador 
         Height          =   315
         Left            =   2700
         Picture         =   "SisCasaEmpeño0207.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         ToolTipText     =   "Consultar cual es la última Nota de Mostrador"
         Top             =   600
         Width           =   315
      End
      Begin VB.ComboBox Sucursal 
         Height          =   315
         Left            =   7020
         TabIndex        =   10
         Top             =   1320
         Width           =   4995
      End
      Begin VB.ComboBox Empresa 
         Height          =   315
         Left            =   1440
         TabIndex        =   9
         Top             =   1320
         Width           =   4635
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Left            =   8340
         Picture         =   "SisCasaEmpeño0207.frx":0614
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
         TabIndex        =   8
         Top             =   960
         Width           =   1035
      End
      Begin VB.ComboBox Modo 
         Height          =   315
         Left            =   3960
         TabIndex        =   1
         Top             =   240
         Width           =   1335
      End
      Begin VB.ComboBox TipoVenta 
         Height          =   315
         Left            =   1440
         TabIndex        =   0
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   7
         Top             =   960
         Width           =   8655
      End
      Begin VB.ComboBox Vendedor 
         Height          =   315
         Left            =   3960
         TabIndex        =   6
         Top             =   600
         Width           =   8055
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   4
         Top             =   600
         Width           =   1155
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
         Left            =   7080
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
      Begin VB.Label Label13 
         Caption         =   "Sucursal:"
         Height          =   195
         Left            =   6240
         TabIndex        =   45
         Top             =   1380
         Width           =   1815
      End
      Begin VB.Label Label6 
         Caption         =   "Empresa:"
         Height          =   195
         Left            =   180
         TabIndex        =   44
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label LBolsa 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   10200
         TabIndex        =   43
         Top             =   1020
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "Modo:"
         Height          =   195
         Left            =   3120
         TabIndex        =   26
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
         Left            =   8760
         TabIndex        =   25
         Top             =   240
         Width           =   3255
      End
      Begin VB.Label Label3 
         Caption         =   "Tipo de Venta:"
         Height          =   195
         Left            =   180
         TabIndex        =   22
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   21
         Top             =   1020
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Movimiento:"
         Height          =   195
         Index           =   0
         Left            =   5400
         TabIndex        =   20
         Top             =   300
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "Vendedor:"
         Height          =   195
         Left            =   3120
         TabIndex        =   18
         Top             =   660
         Width           =   1215
      End
      Begin VB.Label LFolio 
         Caption         =   "Nota Mostrador:"
         Height          =   195
         Left            =   180
         TabIndex        =   16
         Top             =   660
         Width           =   1755
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   12225
      _ExtentX        =   21564
      _ExtentY        =   1535
      ButtonWidth     =   3889
      ButtonHeight    =   1376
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
            Caption         =   "   F5 Carga Nota Mostrador   "
            Object.ToolTipText     =   "Carga de Nota de Motrador"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Aceptar Pago"
            Object.ToolTipText     =   "Aceptar Pago y terminar Transacción"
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
      Top             =   10080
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
            Picture         =   "SisCasaEmpeño0207.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":36BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":39D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":42B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":4B8A
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":4EA4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":577E
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":5BD0
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":64AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0207.frx":67C4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame FDatos 
      Height          =   6915
      Left            =   60
      TabIndex        =   19
      Top             =   2700
      Width           =   12135
      Begin VB.PictureBox Grabando 
         BackColor       =   &H000080FF&
         FillColor       =   &H000080FF&
         Height          =   1275
         Left            =   5280
         ScaleHeight     =   1215
         ScaleWidth      =   4155
         TabIndex        =   46
         Top             =   5160
         Visible         =   0   'False
         Width           =   4215
         Begin VB.Label DGrabando 
            Alignment       =   2  'Center
            BackColor       =   &H000080FF&
            Caption         =   "Grabando ......"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   555
            Left            =   300
            TabIndex        =   47
            Top             =   300
            Width           =   3675
         End
      End
      Begin VB.Frame FPagos 
         Height          =   3135
         Left            =   120
         TabIndex        =   33
         Top             =   3660
         Width           =   4515
         Begin MSDataGridLib.DataGrid Pagos 
            Bindings        =   "SisCasaEmpeño0207.frx":6ADE
            Height          =   1155
            Left            =   120
            TabIndex        =   14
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
            Left            =   2040
            TabIndex        =   41
            Top             =   2640
            Width           =   2355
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
            Left            =   2040
            TabIndex        =   37
            Top             =   2220
            Width           =   2355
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
            Left            =   2040
            TabIndex        =   36
            Top             =   1800
            Width           =   2355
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
            TabIndex        =   35
            Top             =   1860
            Width           =   2235
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            Caption         =   "P a g o s    R e a l i z a d o s"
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
            TabIndex        =   34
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
            TabIndex        =   38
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
            Left            =   180
            TabIndex        =   42
            Top             =   2700
            Width           =   2175
         End
      End
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Left            =   11220
         Picture         =   "SisCasaEmpeño0207.frx":6AF2
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Eliminar Aparato"
         Top             =   1080
         Width           =   795
      End
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Left            =   11220
         Picture         =   "SisCasaEmpeño0207.frx":6DFC
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Agregar Aparato"
         Top             =   240
         Width           =   795
      End
      Begin MSDataGridLib.DataGrid Detalle 
         Bindings        =   "SisCasaEmpeño0207.frx":7106
         Height          =   3375
         Left            =   120
         TabIndex        =   11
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
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "NoClasificacion"
            Caption         =   "Clas"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "NoSubClasificacion"
            Caption         =   "Sub Clas"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "NoCodigo"
            Caption         =   "No. Código"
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
         BeginProperty Column04 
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
         BeginProperty Column05 
            DataField       =   "Precio"
            Caption         =   "Precio"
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
               ColumnWidth     =   870.236
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   750.047
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   764.787
            EndProperty
            BeginProperty Column03 
               Locked          =   -1  'True
               ColumnWidth     =   1785.26
            EndProperty
            BeginProperty Column04 
               Locked          =   -1  'True
               ColumnWidth     =   4635.213
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1574.929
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
         TabIndex        =   40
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
         TabIndex        =   39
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
         TabIndex        =   32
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
         TabIndex        =   31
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
         TabIndex        =   30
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
         TabIndex        =   29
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
         TabIndex        =   27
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
         TabIndex        =   23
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
         TabIndex        =   24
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
         TabIndex        =   28
         Top             =   3780
         Width           =   3915
      End
   End
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   3000
      Top             =   9960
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
         Caption         =   "Aceptar Pago"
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
Attribute VB_Name = "MECapturaVentasElectronicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECapturaVentaElectronicos
'   ARCHIVO     : SisCasaEmpeño0207.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: VENTA DE ELECTRONICOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 11-MAR-2015 POR MARCOS VAZQUEZ
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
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
Dim VFolioMostrador As Long
Dim VImporteRecibido As Double
Dim Primero As Integer
Dim FolioSiguiente As Long
Dim FolioSiguienteInventario As Long
Dim VCImporteVoucher As Double
Dim VCImporteDebito As Double
Dim VImporteCobrado As Double
Dim VDescripcion01 As String
Dim VDescripcion02 As String
Dim VDescripcion03 As String
Dim VDescripcion04 As String
Dim VDescripcion05 As String
Dim VDescripcion06 As String
Dim VCambio As Double
Dim VTTotal As Double
Dim VTSubTotal As Double
Dim VTIva As Double
Dim VTDiferencia As Double
Private Sub Agregar_Click()
    '----- Agrego Concepto de Venta de Electrónicos
    NoClasificacionPASO = 0
    NoSubClasificacionPASO = 0
    NoCodigoPASO = 0
    DescripcionPASO = ""
    PrecioPASO = 0
    CantidadPASO = 1
    TipoMovimientoPASO = "S"
    MECapturaCodigosElectronicos.Show 1
    '----- Valido Captura
    If PrecioPASO <> 0 Then
       '----- Obtengo siguiente número de movimiento
       MovPASO = DameConsecutivoSiguienteELECTRONICOS()
       '----- Inserto Movimiento en el Buffer
       Sql = "INSERT INTO DetallesElectronicosBUFFER(Consecutivo, NoClasificacion, NoSubClasificacion, NoCodigo, Descripcion, Precio, Cantidad) " & _
             "VALUES(" & MovPASO & ", " & NoClasificacionPASO & ", " & NoSubClasificacionPASO & ", " & NoCodigoPASO & ", '" & DescripcionPASO & "', " & PrecioPASO & ", " & CantidadPASO & ")"
       SBUFFER.Execute (Sql)
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro insertado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Consecutivo = " & MovPASO
       DoEvents
       CalculaTotales
    Else
       Mensaje "El Producto Seleccionado NO Tiene PRECIO favor de verificar"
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
             Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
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
                '----- Valido si la Nota de Remisión tiene el Separado CANCELADO
                If D1!EstatusPago = "C" Then
                   Mensaje "A esta Nota de Remisión se le CANCELO el SEPARADO"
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
             '----- Valido que no existe el Folio de la Nota
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                      "FolioNota = '" & Val(Campo(0).Text) & "'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                MensajeError "El Número de Folio de la Nota YA Existe"
                Campo(0).SelStart = 0: Campo(0).SelLength = Len(Campo(0).Text)
                Campo(0).SetFocus
                Exit Sub
             End If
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
Private Sub Cliente_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Detalle_GotFocus()
    If Datavacio(Data1.Recordset, "") = True Then
       If Agregar.Enabled = True Then Agregar.SetFocus
       Exit Sub
    End If
End Sub
Private Sub Empresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Empresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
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
       Mensaje "NO puede haber Ventas de Electrónicos si no existe al menos un Vendedor" & Salto & _
               "dado de alta en el Catálogo de Vendedores"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Empresas Capturadas
    If Vacio(Empresa.Text) = "S" Then
       Mensaje "NO puede haber Ventas de Electrónicos si no existe al menos una Empresa" & Salto & _
               "dada de alta en el Catálogo de Empresas"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Sucursales Capturadas
    If Vacio(Sucursal.Text) = "S" Then
       Mensaje "NO puede haber Ventas de Electrónicos si no existe al menos una Sucursal" & Salto & _
               "dada de alta en el Catálogo de Sucursales"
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
    '----- Cargo Empresas
    CargoEmpresas
    '----- Cargo Sucursales
    CargoSucursales
    '----- Limpiar Datos
    Limpiar
End Sub
Private Sub LDescuento_DblClick()
    '----- Pido Autorización para hacer un Descuento en la Venta de Electrónicos
    If TipoVenta.Text <> "PAGOS" Then
       If Val(StripString(LSubTotal.Caption)) <> 0 Then
          SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
          SWAutorizado = False
          NoUsuarioAutorizoGLOBAL = 0
          MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización Descuento Electrónicos"
          MBCapturaUsuario.Show 1
          DoEvents
          If SWAutorizado = False Then
             Mensaje "Usted NO tiene permiso para hacer Descuentos en la Venta de Electrónicos"
             Exit Sub
          End If
          '----- Determino Descuento en la Venta de Electrónicos
          CantidadPASO = Round(Val(StripString(LTotal.Caption)) * 0.05, 0): MotivoPASO = "*"
          MECapturaDescuento.Show 1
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
    NotaMostradorPASO = DameNumeroFolioNotaSiguienteVenta(NoSucursalGLOBAL)
    MBMuestraFolio.Caption = "   SICAE - ELECTRONICOS - Nota de Mostrador Siguiente"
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
                   DespliegaGrabando
                   '----- Obtengo Fecha Límite de Pago
                   VFecha = Format(DameFechaVencimientoNOTA(CDate(FechaSISTEMA), 30), "yyyymmdd")
                   '----- Obtegno Número de Remisión Siguiente
                   FolioSiguiente = DameNumeroFolioSiguienteMostradorELECTRONICOS(NoSucursalGLOBAL, FechaSISTEMA)
                   '----- Guardo Datos Generales de la Venta
                   Sql = "INSERT INTO SICAEVentasElectronicosGeneralMostrador(NoSucursal, FolioRemision, TipoVenta, Modo, FechaMovimiento, FolioNota, DNoVendedor, DNoEmpresa, DNoSucursal, Cliente, PComisionVoucher, PComisionDebito, SubTotal, Descuento, ComisionVoucher, ComisionDebito, TotalPagar, Estatus, NoUsuario, NoUsuarioDescuento, MotivoDescuento, FechaDescuento, NoUsuarioComision, MotivoComision, FechaComision, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, EstatusPago, FechaLimite, NoBolsa, ImporteEfectivo, ImporteVoucher, ImporteDebito, Caja, HoraMovimiento) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Left(TipoVenta.Text, 1) & "', '" & Left(Modo.Text, 1) & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yymmdd") + Format(FolioSiguiente, "000") & "', " & Val(Left(Vendedor.Text, 3)) & ", " & Val(Left(Empresa.Text, 3)) & ", " & Val(Left(Sucursal.Text, 3)) & ", '" & Trim(Campo(1).Text) & "', " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & Val(StripString(LSubTotal.Caption)) & ", " & Val(StripString(LDescuento.Caption)) & ", 0, 0, " & _
                         Val(StripString(LTotal.Caption)) & ", 'A', " & NoUsuarioGLOBAL & ", " & NoUsuarioReporteGLOBAL & ", '" & MotivoDescuentoPASO & "', '" & IIf(NoUsuarioReporteGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', " & NoUsuarioComisionGLOBAL & ", '" & MotivoComisionPASO & "', '" & IIf(NoUsuarioComisionGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, '*', ' ', ' ', '" & IIf(TipoVenta.Text = "TOTAL", "S", "N") & "', '" & VFecha & "', " & Val(Campo(2).Text) & ", 0, 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Detalle de la Venta
                   GuardoDetalleVentaMostrador NoSucursalGLOBAL, FolioSiguiente, FechaSISTEMA
                   '----- Impresión del Ticket
                   If ConTICKET = "SI" Then
                      ImprimeTicketMostrador FolioSiguiente
                   End If
                   Screen.MousePointer = 0
                   QuitaGrabando
                   '----- Despliego Mensaje de Final
                   MEMuestraFolioMostrador.LFolio.Caption = FolioSiguiente
                   MEMuestraFolioMostrador.LTotal.Caption = LTotal.Caption
                   MEMuestraFolioMostrador.Show 1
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
                DoEvents
                If FolioPASO = 0 Then
                   MensajeError "Número de Nota de Mostrador Inválida"
                   TipoVenta.SetFocus
                   Exit Sub
                End If
                '----- Valido que existe la Nota de Mostrador
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEVentasElectronicosGeneralMostrador WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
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
                Empresa.Enabled = False
                Sucursal.Enabled = False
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
                   Agregar.SetFocus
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
                      MEAceptarPagoElectronicos.LTotal.Caption = LTotal.Caption
                      If TipoVenta.Text = "SEPARADO" Then
                         MEAceptarPagoElectronicos.Campo(3).Text = LMinimo.Caption
                         MEAceptarPagoElectronicos.TImporte.Caption = "Importe Separado:"
                         MEAceptarPagoElectronicos.TImporte.Visible = True
                         MEAceptarPagoElectronicos.Campo(3).Visible = True
                         MEAceptarPagoElectronicos.Campo(3).Enabled = True
                      End If
                      If TipoVenta.Text = "TOTAL" Then
                         MEAceptarPagoElectronicos.Campo(3).Text = "$0.00"
                         MEAceptarPagoElectronicos.TImporte.Visible = False
                         MEAceptarPagoElectronicos.Campo(3).Visible = False
                         MEAceptarPagoElectronicos.Campo(3).Enabled = False
                      End If
                      MEAceptarPagoElectronicos.Show 1
                      DoEvents
                      DespliegaGrabando
                      VImporteRecibido = CantidadPASO01 + CantidadPASO02 + CantidadPASO03
                      VCImporteVoucher = CantidadPASO02 - (CantidadPASO02 / (1 + (VComisionVoucherCredito / 100)))
                      VCImporteDebito = CantidadPASO03 - (CantidadPASO03 / (1 + (VComisionVoucherDebito / 100)))
                      LCambio.Caption = Format(CantidadPASO05, "$###,##0.00")
                      LCambio.Refresh
                      '----- Valido Cantidades en CERO
                      If VImporteRecibido = 0 Then
                         Mensaje "NO se aceptan Pagos en CERO": QuitaGrabando
                         Exit Sub
                      End If
                      '----- Valido Importe a Pagar en CERO
                      If TipoVenta.Text = "SEPARADO" Then
                         If CantidadPASO04 = 0 Then
                            Mensaje "El Importe de Separado NO puede ser CERO": QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      '----- Valido Importe de Separado o Pago
                      If TipoVenta.Text = "SEPARADO" Then
                         If VImporteRecibido < CantidadPASO04 Then
                            Mensaje "El Importe de Separado es MAYOR al Total Recibido": QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      '----- Valido Pago relacionado con Modo de Venta
                      If Modo.Text = "CONTADO" Then
                         '----- Valido Modo de la Venta
                         If CantidadPASO02 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta": QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta": QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "DEBITO" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO02 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta": QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "MIXTO" Then
                         If CantidadPASO01 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta": QuitaGrabando
                            Exit Sub
                         End If
                         If CantidadPASO02 = 0 And CantidadPASO03 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta": QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      '----- Valido Voucher
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO04 <> 0 Then
                            If VImporteRecibido > CantidadPASO04 Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Importe del Separado"
                               QuitaGrabando
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               QuitaGrabando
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
                               QuitaGrabando
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Débito el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               QuitaGrabando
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
                                     QuitaGrabando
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
                                     QuitaGrabando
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
                      VFecha = Format(DameFechaVencimientoNOTA(CDate(Fecha.Text), 30), "yyyymmdd")
                      '----- Obtegno Número de Remisión Siguiente
                      FolioSiguiente = DameNumeroFolioSiguienteVentaELECTRONICOS(NoSucursalGLOBAL)
                      '----- Guardo Datos Generales de la Venta
                      Sql = "INSERT INTO SICAEVentasElectronicosGeneral(NoSucursal, FolioRemision, TipoVenta, Modo, FechaMovimiento, FolioNota, DNoVendedor, DNoEmpresa, DNoSucursal, Cliente, PComisionVoucher, PComisionDebito, SubTotal, Descuento, ComisionVoucher, ComisionDebito, TotalPagar, PagoRecibido, FolioSalida, Estatus, NoUsuario, NoUsuarioDescuento, MotivoDescuento, FechaDescuento, NoUsuarioComision, MotivoComision, FechaComision, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, EstatusPago, FechaLimite, NoBolsa, ImporteEfectivo, ImporteVoucher, ImporteDebito, FechaEnajenacion, HoraEnajenacion, NoUsuarioEnajenacion, Caja, HoraMovimiento) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Left(TipoVenta.Text, 1) & "', '" & Left(Modo.Text, 1) & "', '" & Format(Fecha.Text, "yyyymmdd") & "', '" & Trim(Campo(0).Text) & "', " & Val(Left(Vendedor.Text, 3)) & ", " & Val(Left(Empresa.Text, 3)) & ", " & Val(Left(Sucursal.Text, 3)) & ", '" & Trim(Campo(1).Text) & "', " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & Val(StripString(LSubTotal.Caption)) & ", " & Val(StripString(LDescuento.Caption)) & ", " & VCImporteVoucher & ", " & VCImporteDebito & ", " & _
                            Val(StripString(LTotal.Caption)) & ", " & VImporteRecibido & ", 0, 'A', " & NoUsuarioGLOBAL & ", " & NoUsuarioReporteGLOBAL & ", '" & MotivoDescuentoPASO & "', '" & IIf(NoUsuarioReporteGLOBAL = 0, " ", Format(Fecha.Text, "yyyymmdd")) & "', " & NoUsuarioComisionGLOBAL & ", '" & MotivoComisionPASO & "', '" & IIf(NoUsuarioComisionGLOBAL = 0, " ", Format(Fecha.Text, "yyyymmdd")) & "', 0, '*', ' ', ' ', '" & IIf(TipoVenta.Text = "TOTAL", "S", "N") & "', '" & VFecha & "', " & Val(Campo(2).Text) & ", " & CantidadPASO01 & ", " & CantidadPASO02 & ", " & CantidadPASO03 & ", ' ', ' ', 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                      '----- Guardo Datos de Pagos en caso de ser Separado
                      NoPagoSiguiente = 0
                      If TipoVenta.Text = "SEPARADO" Then
                         NoPagoSiguiente = DameNumeroPagoSiguienteVentaELECTRONICOS(NoSucursalGLOBAL, FolioSiguiente)
                         Sql = "INSERT INTO SICAEVentasElectronicosPagos(NoSucursal, FolioRemision, NoPago, FechaPago, Importe, SaldoPagar, RestoPagar, Estatus, TipoVenta, Modo, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuario, ImporteRecibido, PComisionVoucher, PComisionDebito, ComisionVoucher, ComisionDebito, ImporteEfectivo, ImporteVoucher, ImporteDebito, FechaEnajenacion, HoraEnajenacion, NoUsuarioEnajenacion, Caja, HoraPago) " & _
                               "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & NoPagoSiguiente & ", '" & Format(Fecha.Text, "yyyymmdd") & "', " & CantidadPASO01 + CantidadPASO02 + CantidadPASO03 & ", " & VSaldo & ", " & VSaldo & ", 'A', 'S', '" & Left(Modo.Text, 1) & "', 0, '*', ' ', ' ', " & NoUsuarioGLOBAL & ", " & VImporteRecibido & ", " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & VCImporteVoucher & ", " & VCImporteDebito & ", " & CantidadPASO01 & ", " & CantidadPASO02 & ", " & CantidadPASO03 & ", ' ', ' ', 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Guardo Detalle de la Venta
                      GuardoDetalleVenta NoSucursalGLOBAL, FolioSiguiente
                      '----- Guardo Movimiento de Inventario
                      GuardoMovimientoInventario FolioSiguiente
                      '----- Impresión del Ticket
                      If ConTICKET = "SI" Then
                         ImprimeTicketVenta FolioSiguiente, Val(Campo(0).Text), NoPagoSiguiente
                      End If
                      '----- Marco Nota de Mostrador como Pagada
                      If VFolioMostrador <> 0 Then
                         Sql = "UPDATE SICAEVentasElectronicosGeneralMostrador SET Estatus = 'T' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                      "FolioRemision = " & VFolioMostrador & " AND " & _
                                                                                                      "FechaMovimiento = '" & Format(FechaNotaPASO, "yyyymmdd") & "'"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Quito Mensaje
                      QuitaGrabando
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
                         ProvienePASO = "PAGO DE VENTA DE ELECTRONICOS"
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
                            FolioMovimientoPASO = FolioSiguiente
                            PagoPASO = NoPagoSiguiente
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
                      MEAceptarPagoElectronicos.TImporte.Caption = "Importe de Pago:"
                      MEAceptarPagoElectronicos.TImporte.Visible = True
                      MEAceptarPagoElectronicos.Campo(3).Visible = True
                      MEAceptarPagoElectronicos.Campo(3).Enabled = True
                      MEAceptarPagoElectronicos.LTotal.Caption = LSaldo.Caption
                      MEAceptarPagoElectronicos.Campo(3).Text = "$0.00"
                      MEAceptarPagoElectronicos.Show 1
                      DoEvents
                      DespliegaGrabando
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
                         QuitaGrabando
                         Exit Sub
                      End If
                      '----- Valido Importe a Pagar en CERO
                      If CantidadPASO04 = 0 Then
                         Mensaje "El Importe del Pago NO puede ser CERO"
                         QuitaGrabando
                         Exit Sub
                      End If
                      '----- Valido Importe de Separado o Pago
                      If VImporteRecibido < CantidadPASO04 Then
                         Mensaje "El Importe del Pago es MAYOR al Total Recibido"
                         QuitaGrabando
                         Exit Sub
                      End If
                      '----- Valido Pago relacionado con Modo de Venta
                      If Modo.Text = "CONTADO" Then
                         If CantidadPASO02 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO03 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "DEBITO" Then
                         If CantidadPASO01 <> 0 Or CantidadPASO02 <> 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      If Modo.Text = "MIXTO" Then
                         If CantidadPASO01 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            QuitaGrabando
                            Exit Sub
                         End If
                         If CantidadPASO02 = 0 And CantidadPASO03 = 0 Then
                            MensajeError "El Importe Capturado NO concuerda con el Modo de la Venta"
                            QuitaGrabando
                            Exit Sub
                         End If
                      End If
                      '----- Valido Voucher
                      If Modo.Text = "VOUCHER" Then
                         If CantidadPASO04 <> 0 Then
                            If VImporteRecibido > CantidadPASO04 Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Importe del Separado"
                               QuitaGrabando
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Voucher el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               QuitaGrabando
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
                               QuitaGrabando
                               Exit Sub
                            End If
                         Else
                            If VImporteRecibido > Val(StripString(LTotal.Caption)) Then
                               MensajeError "En Transacciones de Débito el Importe Recibido" & Salto & _
                                            "NO puede ser mayor a la Venta"
                               QuitaGrabando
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
                      NoPagoSiguiente = DameNumeroPagoSiguienteVentaELECTRONICOS(NoSucursalGLOBAL, Val(Campo(0).Text))
                      Sql = "INSERT INTO SICAEVentasElectronicosPagos(NoSucursal, FolioRemision, NoPago, FechaPago, Importe, SaldoPagar, RestoPagar, Estatus, TipoVenta, Modo, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuario, ImporteRecibido, PComisionVoucher, PComisionDebito, ComisionVoucher, ComisionDebito, ImporteEfectivo, ImporteVoucher, ImporteDebito, FechaEnajenacion, HoraEnajenacion, NoUsuarioEnajenacion, Caja, HoraPago) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & Val(Campo(0).Text) & ", " & NoPagoSiguiente & ", '" & Format(Fecha.Text, "yyyymmdd") & "', " & VImporteCobrado & ", " & Val(StripString(LSaldo.Caption)) & ", " & IIf(VTipoVenta = "P", Val(StripString(LSaldo.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03), 0) & ", 'A', '" & VTipoVenta & "', '" & Left(Modo.Text, 1) & "', 0, '*', ' ', ' ', " & NoUsuarioGLOBAL & ", " & VImporteRecibido & ", " & VComisionVoucherCredito & ", " & VComisionVoucherDebito & ", " & VCImporteVoucher & ", " & VCImporteDebito & ", " & CantidadPASO01 & ", " & CantidadPASO02 & ", " & CantidadPASO03 & ", ' ', ' ', 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                      '----- Cambio Estatus de Pago en caso de estar pagado en su Totalidad
                      If Val(StripString(LSaldo.Caption)) - (CantidadPASO01 + CantidadPASO02 + CantidadPASO03) <= 0 Then
                         Sql = "UPDATE SICAEVentasElectronicosGeneral SET EstatusPago = 'S' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                 "FolioRemision = " & Val(Campo(0).Text)
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Impresión del Ticket
                      If ConTICKET = "SI" Then
                         ImprimeTicketPago Val(Campo(0).Text), NoPagoSiguiente
                      End If
                      '----- Marco Nota de Mostrador como Pagada
                      If VFolioMostrador <> 0 Then
                         Sql = "UPDATE SICAEVentasElectronicosGeneralMostrador SET Estatus = 'T' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                      "FolioRemision = " & VFolioMostrador & " AND " & _
                                                                                                      "FechaMovimiento = '" & Format(FechaNotaPASO, "yyyymmdd") & "'"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Quito Mensaje
                      QuitaGrabando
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
                         ProvienePASO = "PAGO DE VENTA DE ELECTRONICOS"
                         TipoPASO = "ENTRADA"
                         SignoPASO = "+"
                         FolioMovimientoPASO = Val(Campo(0).Text)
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
                TipoVenta_Click
                TipoVenta.SetFocus
                
           Case Is = 4
                '**************************************
                '*                                    *
                '*     L I M P I A R    D A T O S     *
                '*                                    *
                '**************************************
                Limpiar
                TipoVenta_Click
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
       If Siono("Desea Eliminar este Código ?") = True Then
          Data1.Recordset.Delete adAffectCurrent
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D1
          CalculaTotales
       End If
    End If
    Detalle.SetFocus
End Sub
Private Sub Sucursal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Sucursal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub TipoVenta_Click()
    Select Case TipoVenta.Text
           Case Is = "PAGOS"
                Vendedor.Enabled = False
                Empresa.Enabled = False
                Sucursal.Enabled = False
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
                LFolio.Caption = "Nota Remisión:"
                NotaMostrador.Visible = False
                
           Case Is = "TOTAL"
                Vendedor.Enabled = True
                Empresa.Enabled = True
                Sucursal.Enabled = True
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
                LFolio.Caption = "Nota Mostrador:"
                NotaMostrador.Visible = True
                
           Case Is = "SEPARADO"
                Vendedor.Enabled = True
                Empresa.Enabled = True
                Sucursal.Enabled = True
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
                LFolio.Caption = "Nota Mostrador:"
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
       VComisionVoucherCredito = 0: VComisionVoucherDebito = 0: VTelefono = ""
    End If
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LFecha.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    Fecha.Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    LFolio.Caption = "Nota Mostrador:"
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
    FolioSiguiente = 0
    MotivoDescuentoPASO = "*"
    MotivoComisionPASO = "*"
    NoUsuarioComisionGLOBAL = 0
    NoUsuarioReporteGLOBAL = 0
    VDescripcion01 = ""
    VDescripcion02 = ""
    VDescripcion03 = ""
    VDescripcion04 = ""
    TMinimo.Visible = False
    LMinimo.Visible = False
    TipoVenta.Enabled = True
    Modo.Enabled = True
    SWComision = False
    SWCambiar = True
    Pagos.Enabled = False
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM DetallesElectronicosBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosElectronicosBUFFER")
    '----- Inicializo Detalle de Captura
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Inicializo Pagos
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosElectronicosBUFFER ORDER BY NoPago"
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
       Campo(0).Text = ""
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
Private Sub CalculaTotales()
    '----- Inicializo Valores
    VSubTotal = 0: VDescuento = 0: VTotal = 0: VPagos = 0
    '----- Calculo Totales del Detalle de la Venta
    Set D3 = New ADODB.Recordset
    Sql = "SELECT Sum(Precio * Cantidad) AS SPrecio FROM DetallesElectronicosBUFFER"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       VSubTotal = IIf(IsNull(D3!SPrecio), 0, D3!SPrecio)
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
       Sql = "SELECT Sum(Importe) AS SImporte FROM PagosElectronicosBUFFER"
       D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D3, "") = False Then
          VPagos = IIf(IsNull(D3!SImporte), 0, D3!SImporte)
       End If
       LTotalPagos.Caption = Format(VPagos, "$###,###,##0.00")
       LSaldo.Caption = Format(Val(StripString(LTotal.Caption)) - VPagos, "$###,###,##0.00")
    End If
    DoEvents
End Sub
Private Sub GuardoDetalleVenta(S As Integer, F As Long)
    '----- Guardo Detalle de la Venta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta del Buffer a Tabla Real
             Sql = "INSERT INTO SICAEVentasElectronicosDetalle(NoSucursal, FolioRemision, Consecutivo, NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, Precio) " & _
                   "VALUES(" & S & ", " & F & ", " & D2!Consecutivo & ", " & D2!NoClasificacion & ", " & D2!NoSubClasificacion & ", " & D2!NoCodigo & ", " & D2!Cantidad & ", " & D2!Precio & ")"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub GuardoMovimientoInventario(NR As Long)
    '----- Guardo Movimiento de Inventario
    FolioSiguienteInventario = DameNumeroMovimientoSiguienteEntradas("S")
    Sql = "INSERT INTO SICAEMovimientosInventarioGeneral(NoMovimiento, FechaMovimiento, TipoMovimiento, QuienRecibe, QuienEntrega, NoEmpresa, NoSucursal, FechaAlta, FechaUM, Observacion, TipoSalida, NoNotaRemision, NoSalidaInventario, NoUsuario, HoraMovimiento, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion)" & _
          "VALUES(" & FolioSiguienteInventario & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'S', '" & Campo(1).Text & "', '" & Trim(Mid(Vendedor.Text, 6, 60)) & "', " & Val(Left(Empresa.Text, 3)) & ", " & Val(Left(Sucursal.Text, 3)) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', ' ', 'VENTA', '" & NR & "', '0', " & NoUsuarioGLOBAL & ", '" & DeterminaHoraServidor() & "', 'A', 0, '*', ' ', ' ')"
    SCONEXION.Execute (Sql)
    '----- Afecto Inventarfio
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Guardo Detalle de Movimiento de Inventario
             Sql = "INSERT INTO SICAEMovimientosInventarioDetalle(NoMovimiento, TipoMovimiento, NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, Costo, Precio, NoProveedor) " & _
                   "VALUES(" & FolioSiguienteInventario & ", 'S', " & D2!NoClasificacion & ", " & D2!NoSubClasificacion & ", " & D2!NoCodigo & ", " & D2!Cantidad & ", " & DameCostoProducto(D2!NoCodigo, D2!NoClasificacion, D2!NoSubClasificacion) & ", " & D2!Precio & ", " & DameProveedorProducto(D2!NoCodigo, D2!NoClasificacion, D2!NoSubClasificacion) & ")"
             SCONEXION.Execute (Sql)
             '----- Afecto Inventario
             AfectaInventarioVenta "-", D2!NoClasificacion, D2!NoSubClasificacion, D2!NoCodigo, D2!Cantidad
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
    '----- Actualizo Folio de Salida de Movimiento de Inventario
    Sql = "UPDATE SICAEVentasElectronicosGeneral SET FolioSalida = " & FolioSiguienteInventario & " WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                         "FolioRemision = " & NR
    SCONEXION.Execute (Sql)
End Sub
Private Sub GuardoDetalleVentaMostrador(S As Integer, F As Long, Fec As String)
    '----- Guardo Detalle de la Venta Mostrador
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta del Buffer a Tabla Real de Mostrador
             Sql = "INSERT INTO SICAEVentasElectronicosDetalleMostrador(NoSucursal, FolioRemision, Consecutivo, FechaMovimiento, NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, Precio) " & _
                   "VALUES(" & S & ", " & F & ", " & D2!Consecutivo & ", '" & Format(Fec, "yyyymmdd") & "', " & D2!NoClasificacion & ", " & D2!NoSubClasificacion & ", " & D2!NoCodigo & ", " & D2!Cantidad & ", " & D2!Precio & ")"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub CargoPagos(S As Integer, F As Long)
    '----- Elimino Buffer de Pagos
    SBUFFER.Execute ("DELETE FROM PagosElectronicosBUFFER")
    '----- Cargo los Pagos de una misma Nota de Remisión
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosPagos WHERE NoSucursal = " & S & " AND " & _
                                                           "FolioRemision = " & F & " AND " & _
                                                           "Estatus = 'A' " & _
                                                           "ORDER BY NoPago"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Pagos hechos en el Buffer
             Sql = "INSERT INTO PagosElectronicosBUFFER(NoPago, FechaPago, Importe) " & _
                   "VALUES(" & D2!NoPago & ", '" & Format(Mid(D2!FechaPago, 7, 2) + "/" + Mid(D2!FechaPago, 5, 2) + "/" + Mid(D2!FechaPago, 1, 4), "dd-mmm-yyyy") & "', " & D2!Importe & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
       '----- Refresco Pagos
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM PagosElectronicosBUFFER ORDER BY NoPago"
       D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data2.Recordset = D2
    End If
End Sub
Private Sub CargoDetalleVenta(S As Integer, F As Long)
    '----- Elimino Buffer de Captura de Detalle
    SBUFFER.Execute ("DELETE FROM DetallesElectronicosBUFFER")
    '----- Cargo Detalle de la Venta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosDetalle WHERE NoSucursal = " & S & " AND " & _
                                                             "FolioRemision = " & F & " " & _
                                                             "ORDER BY Consecutivo"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta al Buffer
             Sql = "INSERT INTO DetallesElectronicosBUFFER(Consecutivo, NoClasificacion, NoSubClasificacion, NoCodigo, Descripcion, Precio, Cantidad) " & _
                   "VALUES(" & D2!Consecutivo & ", " & D2!NoClasificacion & ", " & D2!NoSubClasificacion & ", " & D2!NoCodigo & ", '" & DameDescripcionProducto(D2!NoCodigo, D2!NoClasificacion, D2!NoSubClasificacion) & "', " & D2!Precio & ", " & D2!Cantidad & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
       '----- Refresco Detalle de Captura
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
    End If
    '----- Obtengo Datos Generales
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & S & " AND " & _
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
       Vendedor.Text = Format(D2!DNoVendedor, "000") + ": " + DameNombreVendedor(D2!DNoVendedor)
       Empresa.Text = Format(D2!DNoEmpresa, "000") + ": " + DameNombreEmpresa(D2!DNoEmpresa)
       Sucursal.Text = Format(D2!DNoSucursal, "000") + ": " + DameSucursal(D2!DNoSucursal)
       VFechaLimite = IIf(IsNull(D2!FechaLimite), "", Format(Mid(D2!FechaLimite, 7, 2) + "/" + Mid(D2!FechaLimite, 5, 2) + "/" + Mid(D2!FechaLimite, 1, 4), "dd-mmm-yyyy"))
       LFechaLimite.Caption = VFechaLimite
       LFechaLimite.Refresh
    End If
    CalculaTotales
End Sub
Private Sub CargoDetalleVentaMostrador(S As Integer, F As Long, Fec As String)
    '----- Elimino Buffer de Captura de Detalle
    SBUFFER.Execute ("DELETE FROM DetallesElectronicosBUFFER")
    '----- Cargo Detalle de la Venta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosDetalleMostrador WHERE NoSucursal = " & S & " AND " & _
                                                                      "FolioRemision = " & F & " AND " & _
                                                                      "FechaMovimiento = '" & Format(Fec, "yyyymmdd") & "' " & _
                                                                      "ORDER BY Consecutivo"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle de la Venta al Buffer
             Sql = "INSERT INTO DetallesElectronicosBUFFER(Consecutivo, NoClasificacion, NoSubClasificacion, NoCodigo, Descripcion, Precio, Cantidad) " & _
                   "VALUES(" & D2!Consecutivo & ", " & D2!NoClasificacion & ", " & D2!NoSubClasificacion & ", " & D2!NoCodigo & ", '" & DameDescripcionProducto(D2!NoCodigo, D2!NoClasificacion, D2!NoSubClasificacion) & "', " & D2!Precio & ", " & D2!Cantidad & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
       '----- Refresco Detalle de Captura
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
    End If
    '----- Obtengo Datos Generales
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneralMostrador WHERE NoSucursal = " & S & " AND " & _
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
       Vendedor.Text = Format(D2!DNoVendedor, "000") + ": " + DameNombreVendedor(D2!DNoVendedor)
       Empresa.Text = Format(D2!DNoEmpresa, "000") + ": " + DameNombreEmpresa(D2!DNoEmpresa)
       Sucursal.Text = Format(D2!DNoSucursal, "000") + ": " + DameSucursal(D2!DNoSucursal)
       LDescuento.Caption = IIf(IsNull(D2!Descuento), "$0.00", Format(D2!Descuento, "$###,##0.00"))
       MotivoDescuentoPASO = IIf(IsNull(D2!MotivoDescuento), "*", Trim(D2!MotivoDescuento))
       NoUsuarioReporteGLOBAL = IIf(IsNull(D2!NoUsuarioDescuento), 0, D2!NoUsuarioDescuento)
       VFechaLimite = IIf(IsNull(D2!FechaLimite), " ", Format(Mid(D2!FechaLimite, 7, 2) + "/" + Mid(D2!FechaLimite, 5, 2) + "/" + Mid(D2!FechaLimite, 1, 4), "dd-mmm-yyyy"))
       LFechaLimite.Caption = VFechaLimite
       LFechaLimite.Refresh
    End If
    CalculaTotales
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
Private Sub CargoEmpresas()
    '----- Se Cargan todas las Empresas
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoEmpresas ORDER BY NoEmpresa"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Empresa.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Empresa.AddItem Format(D0!NoEmpresa, "000") + ": " + Trim(D0!NombreEMPRESA)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Empresa.ListIndex = 0
    End If
End Sub
Private Sub CargoSucursales()
    '----- Se Cargan todas las Sucursales
    Dim NumeroSucursal As Integer
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal <> 'CORPORATIVO' ORDER BY NombreSucursal"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Sucursal.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Sucursal.AddItem Format(D0!NoSucursal, "000") + ": " + Trim(D0!NombreSucursal)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Sucursal.ListIndex = 0
       '----- Verifico si la Sucursal es igual al Catálogo
       NumeroSucursal = DameNumeroSucursal(NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL)
       If NumeroSucursal <> 0 Then
          Sucursal.Text = Format(NumeroSucursal, "000") + ": " + Trim(NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL)
       End If
    End If
End Sub
Private Sub DespliegaGrabando()
    '----- Despliego Grabando
    Grabando.Left = ((FDatos.width - Grabando.width) / 2) - 50
    Grabando.Top = ((FDatos.height - Grabando.height) / 2) - 550
    Grabando.Visible = True
    DoEvents
End Sub
Private Sub QuitaGrabando()
    Grabando.Visible = False
    DoEvents
End Sub
Private Sub ImprimeTicketVenta(F As Long, FN As Long, NP As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    '----- Imprimo Encabezado del Ticket
    Printer.FontSize = 10
    Printer.FontBold = True
    Printer.Print TicketElectronicosGLOBAL
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("P V ELECTRONICOS", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("NOTA DE REMISION", 20)
    If Trim(TipoVenta.Text) = "SEPARADO" Then
       Printer.Print " " + AjustaCentro("S E P A R A D O", 20)
    Else
       Printer.Print " " + AjustaCentro("T O T A L", 20)
    End If
    Printer.Print " ===================="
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
    Printer.Print "  C  DESCRIPCION DEL PRODUCTO "
    Printer.Print " --- -------------------------"
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       D3.MoveFirst
       While Not D3.EOF
             '----- Divido Descripción en 6 partes
             VDescripcion01 = Mid(D3!Descripcion, 1, 25)
             VDescripcion02 = Mid(D3!Descripcion, 26, 25)
             VDescripcion03 = Mid(D3!Descripcion, 51, 25)
             VDescripcion04 = Mid(D3!Descripcion, 76, 25)
             VDescripcion05 = Mid(D3!Descripcion, 101, 25)
             VDescripcion06 = Mid(D3!Descripcion, 126, 25)
             '----- Imprimo Descripción
             Printer.Print " " + AjustaDer(Format(D3!Cantidad, "##0"), 3) + " " + Trim(VDescripcion01)
             If Vacio(VDescripcion02) = "N" Then
                Printer.Print "     " + Trim(VDescripcion02)
             End If
             If Vacio(VDescripcion03) = "N" Then
                Printer.Print "     " + Trim(VDescripcion03)
             End If
             If Vacio(VDescripcion04) = "N" Then
                Printer.Print "     " + Trim(VDescripcion04)
             End If
             If Vacio(VDescripcion05) = "N" Then
                Printer.Print "     " + Trim(VDescripcion05)
             End If
             If Vacio(VDescripcion06) = "N" Then
                Printer.Print "     " + Trim(VDescripcion06)
             End If
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    '----- Pago Recibido
    Printer.Print " "
    VTTotal = Val(Format(LTotal.Caption, "0000000000000.00"))
    VTSubTotal = Val(Format(VTTotal / (1 + (IvaGLOBAL / 100)), "0000000000000.00"))
    VTIva = Val(Format(VTSubTotal * (IvaGLOBAL / 100), "0000000000000.00"))
    VTDiferencia = VTTotal - (VTSubTotal + VTIva)
    If VTDiferencia <> 0 Then
       VTIva = VTIva + VTDiferencia
    End If
    'Printer.Print " SUB-TOTAL    : " + AjustaDer(Format(VTSubTotal, "$##,###,##0.00"), 14)
    'Printer.Print " I.V.A. " & Format(IvaGLOBAL, "00") + "%   : " + AjustaDer(Format(VTIva, "$##,###,##0.00"), 14)
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(VTTotal, "$##,###,##0.00"), 14)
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
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " VENDE: " + AjustaIzq(Mid(Vendedor.Text, 6, 23), 23)
    Printer.Print " FECHA: " + Format(Fecha.Text, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " "
    Printer.Print " " + AjustaCentro("NO HAY CAMBIOS NI", 30)
    Printer.Print " " + AjustaCentro("DEVOLUCIONES POR SER", 30)
    Printer.Print " " + AjustaCentro("APARATOS USADOS", 30)
    Printer.Print " "
    Printer.Print " " + AjustaCentro("APARATOS SIN GARANTIA", 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " ______________________________"
    Printer.Print " " + AjustaCentro(Trim(Campo(1).Text), 30)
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
    '----- Imprimo Encabezado del Ticket
    Printer.FontName = "Courier New"
    Printer.FontSize = 10
    Printer.FontBold = True
    Printer.Print TicketElectronicosGLOBAL
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("P V ELECTRONICOS", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " ===================="
    If VTipoVenta = "L" Then
       Printer.Print " " + AjustaCentro("LIQUIDACION  DE", 20)
       Printer.Print " " + AjustaCentro("S E P A R A D O", 20)
    Else
       Printer.Print " " + AjustaCentro("PAGO DE SEPARADO", 20)
    End If
    Printer.Print " ===================="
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
       Printer.Print "  C  DESCRIPCION DEL PRODUCTO "
       Printer.Print " --- -------------------------"
       Set D3 = New ADODB.Recordset
       Sql = "SELECT * FROM DetallesElectronicosBUFFER ORDER BY Consecutivo"
       D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D3, "") = False Then
          D3.MoveFirst
          While Not D3.EOF
                '----- Divido Descripción en 6 partes
                VDescripcion01 = Mid(D3!Descripcion, 1, 25)
                VDescripcion02 = Mid(D3!Descripcion, 26, 25)
                VDescripcion03 = Mid(D3!Descripcion, 51, 25)
                VDescripcion04 = Mid(D3!Descripcion, 76, 25)
                VDescripcion05 = Mid(D3!Descripcion, 101, 25)
                VDescripcion06 = Mid(D3!Descripcion, 126, 25)
                '----- Imprimo Descripción
                Printer.Print " " + AjustaDer(Format(D3!Cantidad, "##0"), 3) + " " + Trim(VDescripcion01)
                If Vacio(VDescripcion02) = "N" Then
                   Printer.Print "     " + Trim(VDescripcion02)
                End If
                If Vacio(VDescripcion03) = "N" Then
                   Printer.Print "     " + Trim(VDescripcion03)
                End If
                If Vacio(VDescripcion04) = "N" Then
                   Printer.Print "     " + Trim(VDescripcion04)
                End If
                If Vacio(VDescripcion05) = "N" Then
                   Printer.Print "     " + Trim(VDescripcion05)
                End If
                If Vacio(VDescripcion06) = "N" Then
                   Printer.Print "     " + Trim(VDescripcion06)
                End If
                '----- Siguiente Registro
                D3.MoveNext
          Wend
       End If
    End If
    Printer.Print " "
    VTTotal = Val(Format(LTotal.Caption, "0000000000000.00"))
    VTSubTotal = Val(Format(VTTotal / (1 + (IvaGLOBAL / 100)), "0000000000000.00"))
    VTIva = Val(Format(VTSubTotal * (IvaGLOBAL / 100), "0000000000000.00"))
    VTDiferencia = VTTotal - (VTSubTotal + VTIva)
    If VTDiferencia <> 0 Then
       VTIva = VTIva + VTDiferencia
    End If
    'Printer.Print " SUB-TOTAL    : " + AjustaDer(Format(VTSubTotal, "$##,###,##0.00"), 14)
    'Printer.Print " I.V.A. " & Format(IvaGLOBAL, "00") + "%   : " + AjustaDer(Format(VTIva, "$##,###,##0.00"), 14)
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(VTTotal, "$##,###,##0.00"), 14)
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
    End If
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " " + AjustaCentro("NO HAY CAMBIOS NI", 30)
    Printer.Print " " + AjustaCentro("DEVOLUCIONES POR SER", 30)
    Printer.Print " " + AjustaCentro("APARATOS USADOS", 30)
    Printer.Print " "
    Printer.Print " " + AjustaCentro("APARATOS SIN GARANTIA", 30)
    Printer.Print " "
    Printer.Print " **************************** "
    Printer.Print "      Declaro  que  estoy  de "
    Printer.Print " acuerdo  que  la compra  del "
    Printer.Print " aparato arriba mencionado es "
    Printer.Print " usado y que  NO es responsa- "
    Printer.Print " bilidad de PRESTAMO  EXPRESS "
    Printer.Print " si este tiene  un  daño  por "
    Printer.Print " mal  funcionamiento  o   por "
    Printer.Print " desgaste.                    "
    Printer.Print " **************************** "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " ______________________________"
    Printer.Print " " + AjustaCentro(Trim(Campo(1).Text), 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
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
    '----- Imprimo Encabezado del Ticket
    Printer.FontSize = 10
    Printer.FontBold = True
    Printer.Print TicketElectronicosGLOBAL
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("P V ELECTRONICOS", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("NOTA DE MOSTRADOR", 20)
    Printer.Print " ===================="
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

