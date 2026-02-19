VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MECapturaSalidasInventario 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Captura de Salidas de Inventario"
   ClientHeight    =   8700
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12075
   Icon            =   "SisCasaEmpeño021002.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8700
   ScaleWidth      =   12075
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Clasificacion 
      Height          =   315
      Left            =   3120
      TabIndex        =   12
      Top             =   3900
      Width           =   8895
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   4
      Left            =   7260
      TabIndex        =   9
      Top             =   2820
      Width           =   2235
   End
   Begin VB.ComboBox TipoSalida 
      Height          =   315
      Left            =   3120
      TabIndex        =   8
      Top             =   2820
      Width           =   2175
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   3
      Left            =   3120
      TabIndex        =   7
      Top             =   2460
      Width           =   8895
   End
   Begin VB.PictureBox Grabando 
      BackColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   4800
      ScaleHeight     =   1035
      ScaleWidth      =   3555
      TabIndex        =   29
      Top             =   9900
      Visible         =   0   'False
      Width           =   3615
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "Grabando Datos, Espere un Momento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   735
         Left            =   120
         TabIndex        =   30
         Top             =   180
         Width           =   3255
      End
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   2
      Left            =   3120
      TabIndex        =   6
      Top             =   2100
      Width           =   8895
   End
   Begin VB.ComboBox Sucursal 
      Height          =   315
      Left            =   3120
      TabIndex        =   11
      Top             =   3540
      Width           =   8895
   End
   Begin VB.ComboBox Empresa 
      Height          =   315
      Left            =   3120
      TabIndex        =   10
      Top             =   3180
      Width           =   8895
   End
   Begin VB.CommandButton Imprimir 
      Caption         =   "&Imprimir"
      Height          =   915
      Left            =   11280
      Picture         =   "SisCasaEmpeño021002.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   16
      TabStop         =   0   'False
      ToolTipText     =   "Imprimir Salida de Inventario"
      Top             =   6240
      Width           =   735
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   3120
      TabIndex        =   5
      Top             =   1740
      Width           =   8895
   End
   Begin VB.CommandButton CatFechas 
      Height          =   315
      Left            =   6300
      Picture         =   "SisCasaEmpeño021002.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   4
      TabStop         =   0   'False
      ToolTipText     =   "Muestra Calendario"
      Top             =   1380
      Width           =   315
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "SisCasaEmpeño021002.frx":091E
      Height          =   3855
      Left            =   1800
      TabIndex        =   13
      Top             =   4320
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   6800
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
      ColumnCount     =   10
      BeginProperty Column00 
         DataField       =   "NoClasificacion"
         Caption         =   "Clas"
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
         DataField       =   "NoSubClasificacion"
         Caption         =   "SClas"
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
      BeginProperty Column02 
         DataField       =   "NoCodigo"
         Caption         =   "No. Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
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
      BeginProperty Column04 
         DataField       =   "Cantidad"
         Caption         =   "Cantidad"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "Precio"
         Caption         =   "Precio"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "Costo"
         Caption         =   "Costo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "DClasificacion"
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
      BeginProperty Column08 
         DataField       =   "DSubClasificacion"
         Caption         =   "Sub Clasificación"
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
      BeginProperty Column09 
         DataField       =   "DUnidadMedida"
         Caption         =   "Unidad de Medida"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         ScrollBars      =   3
         AllowRowSizing  =   0   'False
         Locked          =   -1  'True
         BeginProperty Column00 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   569.764
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   555.024
         EndProperty
         BeginProperty Column02 
            Locked          =   -1  'True
            ColumnWidth     =   1635.024
         EndProperty
         BeginProperty Column03 
            Locked          =   -1  'True
            ColumnWidth     =   4169.764
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   734.74
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1140.095
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   989.858
         EndProperty
         BeginProperty Column07 
            Locked          =   -1  'True
            ColumnWidth     =   3209.953
         EndProperty
         BeginProperty Column08 
            Locked          =   -1  'True
            ColumnWidth     =   3404.977
         EndProperty
         BeginProperty Column09 
            Locked          =   -1  'True
            ColumnWidth     =   3915.213
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Quitar 
      Caption         =   "&Quitar"
      Height          =   915
      Left            =   11280
      Picture         =   "SisCasaEmpeño021002.frx":0932
      Style           =   1  'Graphical
      TabIndex        =   15
      TabStop         =   0   'False
      ToolTipText     =   "Quitar Producto"
      Top             =   5280
      Width           =   735
   End
   Begin VB.CommandButton Agregar 
      Caption         =   "&Agregar"
      Height          =   915
      Left            =   11280
      Picture         =   "SisCasaEmpeño021002.frx":0C3C
      Style           =   1  'Graphical
      TabIndex        =   14
      TabStop         =   0   'False
      ToolTipText     =   "Agregar Producto"
      Top             =   4320
      Width           =   735
   End
   Begin VB.TextBox Buscar 
      Height          =   315
      Left            =   720
      TabIndex        =   0
      Top             =   960
      Width           =   975
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   3120
      TabIndex        =   2
      Top             =   1380
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   540
      Top             =   9900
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
      Bindings        =   "SisCasaEmpeño021002.frx":0F46
      Height          =   6795
      Left            =   60
      TabIndex        =   1
      Top             =   1380
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   11986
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
         DataField       =   "NoMovimiento"
         Caption         =   "No. Mov."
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         ScrollBars      =   2
         AllowRowSizing  =   0   'False
         Locked          =   -1  'True
         BeginProperty Column00 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1065.26
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   1588
      ButtonWidth     =   2910
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F1 Alta"
            Object.ToolTipText     =   "Alta"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Cancelar"
            Object.ToolTipText     =   "Cancelar"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          F9 Salir            "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   12
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   -60
      Top             =   9900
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
            Picture         =   "SisCasaEmpeño021002.frx":0F5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":1834
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":1B4E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":1E68
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":2182
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":249C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":27B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":2AD0
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":2DEA
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":36C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":3B16
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":43F0
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño021002.frx":470A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Data2 
      Height          =   390
      Left            =   2700
      Top             =   9900
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   688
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
      Left            =   5040
      TabIndex        =   3
      Top             =   1380
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   10
      Format          =   "dd/mm/yyyy"
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.Label Label15 
      Caption         =   "Clasificación:"
      Height          =   195
      Left            =   1860
      TabIndex        =   34
      Top             =   3960
      Width           =   1815
   End
   Begin VB.Label Label14 
      Caption         =   "No. Nota de Remisión:"
      Height          =   195
      Left            =   5520
      TabIndex        =   33
      Top             =   2880
      Width           =   1635
   End
   Begin VB.Label Label11 
      Caption         =   "Tipo Salida:"
      Height          =   195
      Left            =   1860
      TabIndex        =   32
      Top             =   2880
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Observación:"
      Height          =   195
      Left            =   1860
      TabIndex        =   31
      Top             =   2520
      Width           =   1635
   End
   Begin VB.Label Label7 
      Caption         =   "Empresa:"
      Height          =   195
      Left            =   1860
      TabIndex        =   26
      Top             =   3240
      Width           =   1875
   End
   Begin VB.Label Label10 
      Caption         =   "Quien Recibe:"
      Height          =   195
      Left            =   1860
      TabIndex        =   28
      Top             =   2160
      Width           =   1635
   End
   Begin VB.Label Label8 
      Caption         =   "Sucursal:"
      Height          =   195
      Left            =   1860
      TabIndex        =   27
      Top             =   3600
      Width           =   1815
   End
   Begin VB.Label Total 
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
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   8280
      TabIndex        =   25
      Top             =   8280
      Width           =   2715
   End
   Begin VB.Label Label6 
      Caption         =   "Total de Salida:"
      Height          =   195
      Left            =   7020
      TabIndex        =   24
      Top             =   8340
      Width           =   1755
   End
   Begin VB.Label Label3 
      Caption         =   "Quien Entrega:"
      Height          =   195
      Left            =   1860
      TabIndex        =   23
      Top             =   1800
      Width           =   1635
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "S A L I D A S   D E   I N V E N T A R I O "
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   1800
      TabIndex        =   22
      Top             =   960
      Width           =   10215
   End
   Begin VB.Label Label2 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   120
      TabIndex        =   21
      Top             =   1020
      Width           =   1035
   End
   Begin VB.Label Label4 
      Caption         =   "No. Movimiento:"
      Height          =   195
      Left            =   1860
      TabIndex        =   20
      Top             =   1440
      Width           =   1635
   End
   Begin VB.Label Label5 
      Caption         =   "Fecha:"
      Height          =   195
      Left            =   4380
      TabIndex        =   19
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Estatus 
      Alignment       =   1  'Right Justify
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
      Left            =   10440
      TabIndex        =   18
      Top             =   1380
      Width           =   1515
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Alta 
         Caption         =   "Alta"
         Shortcut        =   {F1}
      End
      Begin VB.Menu Mnu_Opciones_Cambio 
         Caption         =   "Cambio de Datos Generales"
         Shortcut        =   {F2}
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
Attribute VB_Name = "MECapturaSalidasInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MECapturaSalidasInventario
'   ARCHIVO     : SisCasaEmpeño021002.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: SALIDAS DE INVENTARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 04-AGO-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim Sugerido As Double
Dim SwGraba As Integer
Dim KeyFind As Double
Dim SwInicio As Integer
Dim SwERROR As Integer
Dim SwBuscar As Integer
Dim VFechaFiltro As String
Dim VClasificacion As Integer
Private Sub LlenaCampos()
    On Error GoTo ErrorDatos
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data1.Recordset!NoMovimiento), 0, Data1.Recordset!NoMovimiento)
       Campo(1).Text = IIf(IsNull(Data1.Recordset!QuienEntrega), "", Trim(Data1.Recordset!QuienEntrega))
       Campo(2).Text = IIf(IsNull(Data1.Recordset!QuienRecibe), "", Trim(Data1.Recordset!QuienRecibe))
       Campo(3).Text = IIf(IsNull(Data1.Recordset!Observacion), "", Trim(Data1.Recordset!Observacion))
       Campo(4).Text = IIf(IsNull(Data1.Recordset!NoNotaRemision), "", Trim(Data1.Recordset!NoNotaRemision))
       Fecha.Text = IIf(IsNull(Data1.Recordset!FechaMovimiento), "", Format(Mid(Data1.Recordset!FechaMovimiento, 7, 2) + "/" + Mid(Data1.Recordset!FechaMovimiento, 5, 2) + "/" + Mid(Data1.Recordset!FechaMovimiento, 1, 4), "dd/mm/yyyy"))
       Empresa.Text = IIf(IsNull(Data1.Recordset!NoEmpresa), "", DameNombreEmpresa(Data1.Recordset!NoEmpresa))
       Sucursal.Text = IIf(IsNull(Data1.Recordset!NoSucursal), "", DameSucursal(Data1.Recordset!NoSucursal))
       TipoSalida.Text = IIf(IsNull(Data1.Recordset!TipoSalida), "VENTA", Trim(Data1.Recordset!TipoSalida))
       VClasificacion = DameClasificacionMovimiento(Val(Campo(0).Text), "S")
       Clasificacion.Text = IIf(IsNull(VClasificacion), "", DameDescripcionClasificacion(VClasificacion))
       '----- Cargo Detalle del Movimiento
       CargaMovimiento Val(Campo(0).Text)
    Else
       Inicializa
    End If
    Exit Sub
ErrorDatos:
    If Err.Number = 3021 Then
       Refresca
       Exit Sub
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Buscar.Enabled = True
    Campo(0).Enabled = False
    Campo(1).Enabled = False
    Campo(2).Enabled = False
    Campo(3).Enabled = False
    Campo(4).Enabled = False
    Fecha.Enabled = False
    CatFechas.Enabled = False
    Empresa.Enabled = False
    Sucursal.Enabled = False
    Clasificacion.Enabled = False
    TipoSalida.Enabled = False
    DataGrid2.Enabled = False
    Agregar.Enabled = False
    Quitar.Enabled = False
    Imprimir.Enabled = True
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Buscar.Enabled = False
    Campo(0).Enabled = True
    Campo(1).Enabled = True
    Campo(2).Enabled = True
    Campo(3).Enabled = True
    Campo(4).Enabled = True
    Fecha.Enabled = True
    CatFechas.Enabled = True
    Empresa.Enabled = True
    Sucursal.Enabled = True
    Clasificacion.Enabled = True
    TipoSalida.Enabled = True
    DataGrid2.Enabled = True
    Agregar.Enabled = True
    Quitar.Enabled = True
    Imprimir.Enabled = False
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = ""
    Campo(3).Text = ""
    Campo(4).Text = ""
    Fecha.Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Total.Caption = ""
    '----- Refresco Datos del Grid de Detalle de la Entrada
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoClasificacion, NoSubClasificacion, NoCodigo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    '----- Determino Tipo de Salida
    TipoSalida.ListIndex = 0
End Sub
Private Sub Inicio()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = True
    Toolbar1.Buttons(2).Visible = False
    Toolbar1.Buttons(3).Visible = False
    Toolbar1.Buttons(4).Visible = True
    Mnu_Opciones_Alta.Visible = True
    Mnu_Opciones_Cambio.Visible = True
    Mnu_Opciones_Confirmar.Visible = False
    Mnu_Opciones_Cancelar.Visible = False
    Mnu_Opciones_Salir.Visible = True
End Sub
Private Sub CambiaIconos()
    '----- Activa y desactiva iconos y menus al iniciar el sistema
    Toolbar1.Buttons(1).Visible = False
    Toolbar1.Buttons(2).Visible = True
    Toolbar1.Buttons(3).Visible = True
    Toolbar1.Buttons(4).Visible = True
    Mnu_Opciones_Alta.Visible = False
    Mnu_Opciones_Cambio.Visible = False
    Mnu_Opciones_Confirmar.Visible = True
    Mnu_Opciones_Cancelar.Visible = True
    Mnu_Opciones_Salir.Visible = True
End Sub
Private Sub Agregar_Click()
    '----- Agrego Detalle de Movimiento
    CodigoPASO = 0
    DescripcionPASO = ""
    CantidadPASO = 1
    NoClasificacionPASO = DameNumeroClasificacion(Clasificacion.Text)
    NoSubClasificacionPASO = 0
    UnidadMedidaPASO = 0
    TipoMovimientoPASO = "S"
    CostoPASO = 0
    PrecioPASO = 0
    ProveedorPASO = 0
    MECapturaCodigo.Show 1
    '----- Valido Captura
    If CodigoPASO <> 0 Then
       '----- Inserto Código de Producto al Buffer
       Sql = "INSERT INTO MovimientosBUFFER(NoCodigo, Descripcion, Cantidad, NoClasificacion, DClasificacion, NoSubClasificacion, DSubClasificacion, UnidadMedida, DUnidadMedida, Costo, Precio, NoProveedor) " & _
             "VALUES (" & CodigoPASO & ", '" & DescripcionPASO & "', " & CantidadPASO & ", " & NoClasificacionPASO & ", '" & DameDescripcionClasificacion(NoClasificacionPASO) & "', " & NoSubClasificacionPASO & ", '" & DameDescripcionSubClasificacion(NoClasificacionPASO, NoSubClasificacionPASO) & "', " & UnidadMedidaPASO & ", '" & DameDescripcionUnidadMedida(UnidadMedidaPASO) & "', " & CostoPASO & ", " & PrecioPASO & ", " & ProveedorPASO & ")"
       SBUFFER.Execute (Sql)
       '----- Refresco Detalle de Movimiento
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoClasificacion, NoSubClasificacion, NoCodigo"
       D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data2.Recordset = D2
       '----- Posiciono último registro insertado
       Data2.Recordset.MoveFirst
       Data2.Recordset.Find "NoClasificacion = " & NoClasificacionPASO
       Data2.Recordset.Find "NoSubClasificacion = " & NoSubClasificacionPASO
       Data2.Recordset.Find "NoCodigo = " & CodigoPASO
       CalculaTotal
       DoEvents
    End If
    Agregar.SetFocus
End Sub
Private Sub Buscar_Change()
    If Vacio(Buscar.Text) = "S" Then Exit Sub
    If Datavacio(Data1.Recordset, "") = True Then Exit Sub
    SwBuscar = 1
    Data1.Recordset.MoveFirst
    '----- Búsqueda Numérica
    Data1.Recordset.Find "NoMovimiento = " & Val(Buscar.Text)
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
    '----- Búsqueda Numérica
    KeyAscii = SetKey(KeyAscii, "6")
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
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "1")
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
    Sendkeys "{Tab}"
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
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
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
Private Sub DataGrid2_GotFocus()
    If Datavacio(Data2.Recordset, "") = True Then
       If Agregar.Enabled = True Then Agregar.SetFocus
       Exit Sub
    End If
    DataGrid2.BackColor = YELLOW
End Sub
Private Sub DataGrid2_LostFocus()
    DataGrid2.BackColor = WHITE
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
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus()
    If ValidaFecha(Fecha.Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha.SetFocus
       Fecha.Text = ValorFirst
       Exit Sub
    End If
    Fecha.BackColor = WHITE
End Sub
Private Sub Form_Activate()
    If SwInicio = 1 Then
       SwERROR = 0
       '----- Verifico si falta algun Catálogo
       Select Case SwERROR
              Case Is = 1
                   MensajeError "NO puede haber Captura de Movimientos de Salidas de Inventario porque no hay Empresas dadas de Alta"
                   Screen.MousePointer = 0
                   Unload Me
                   Exit Sub
              Case Is = 2
                   MensajeError "NO puede haber Captura de Movimientos de Salidas de Inventario porque no hay Sucursales dadas de Alta"
                   Screen.MousePointer = 0
                   Unload Me
                   Exit Sub
              Case Is = 3
                   MensajeError "NO puede haber Captura de Movimientos de Salidas de Inventario porque no hay Clasificaciones dadas de Alta"
                   Screen.MousePointer = 0
                   Unload Me
                   Exit Sub
       End Select
       '----- Despliego Datos
       LlenaCampos
       SwInicio = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    Inicio
    DesactivaCampos
    SwGraba = 0
    SwBuscar = 0
    SwInicio = 1
    Estatus.Caption = ""
    VFechaFiltro = Format(FechaSISTEMA, "dd/mm/yyyy")
    Titulo.Caption = "S A L I D A S   D E   I N V E N T A R I O    Del " + Format(VFechaFiltro, "dd-mmm-yyyy")
    '----- Determino Tipos de Salida de Inventario
    TipoSalida.AddItem "VENTA"
    TipoSalida.AddItem "TRASPASO"
    TipoSalida.AddItem "INVENTARIO"
    TipoSalida.ListIndex = 0
    '----- Cargo Empresas
    CargoEmpresas
    '----- Cargo Sucursales
    CargoSucursales
    '----- Cargo Clasificaciones
    CargoClasificaciones
    '----- Inicializo Valores
    Inicializa
    '----- Lleno Tabla de Movimientos a Inventario (SALIDAS)
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = 'S' AND " & _
                                                                 "FechaMovimiento = '" & Format(VFechaFiltro, "yyyymmdd") & "' AND " & _
                                                                 "Estatus = 'A' " & _
                                                                 "ORDER BY NoMovimiento"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Se definen longitudes máximas de campos a capturar
    Buscar.MaxLength = 10
    Campo(0).MaxLength = 10
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 60
    Campo(3).MaxLength = 80
    Campo(4).MaxLength = 20
    '----- Despliego Datos
    LlenaCampos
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
Private Sub Imprimir_Click()
    '----- Valido que haya Movimientos que Imprimir
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay MOVIMIENTOS DE SALIDA dados de Alta, no procede la impresión"
       Exit Sub
    End If
    '----- Impresión del Movimiento de Salida
    SCRParametro = "": SCROrden = 0
    VCRParametros = 16
    VCRReporte = "Sicae021002.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "SALIDA DE INVENTARIO"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Movimiento": CRParametros(8) = Campo(0).Text
    TCRParametros(9) = "FechaMovimiento": CRParametros(9) = Format(Format(Fecha.Text, "dd/mmm/yyyy"), ">")
    TCRParametros(10) = "QuienEntrega": CRParametros(10) = Campo(1).Text
    TCRParametros(11) = "QuienRecibe": CRParametros(11) = Campo(2).Text
    TCRParametros(12) = "NombreEmpresa": CRParametros(12) = Empresa.Text
    TCRParametros(13) = "NombreSucursal": CRParametros(13) = Sucursal.Text
    TCRParametros(14) = "Observacion": CRParametros(14) = Campo(3).Text
    TCRParametros(15) = "TipoSalida": CRParametros(15) = TipoSalida.Text
    TCRParametros(16) = "NoNota": CRParametros(16) = Campo(4).Text
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - ELECTRONICOS - REPORTE: SALIDA DE INVENTARIO"
    MBReporteGeneral.Show 1
End Sub
Private Sub Mnu_Opciones_Alta_Click()
    '----- Sugiero Número Siguientre
    Sugerido = 0
    Set D1 = New ADODB.Recordset
    Sql = "SELECT Max(NoMovimiento) AS Ultimo FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = 'S'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Sugerido = IIf(IsNull(D1!Ultimo), 0, D1!Ultimo) + 1
    Else
       Sugerido = 1
    End If
    D1.Close
    '----- Alta de Movimientos a Inventario (SALIDAS)
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GRIS
    Empresa.ListIndex = 0
    Sucursal.ListIndex = 0
    Campo(0).Text = Sugerido
    Campo(0).Enabled = False
    Fecha.SetFocus
End Sub
Private Sub Mnu_Opciones_Cambio_Click()
    '----- Cambio de Movimientos a Inventario (SALIDAS)
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay MOVIMIENTOS DE SALIDA dados de Alta"
       Exit Sub
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    KeyFind = Val(Campo(0).Text)
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLACK
    Campo(0).Enabled = False
    Clasificacion.Enabled = False
    Agregar.Enabled = False
    Quitar.Enabled = False
    Imprimir.Enabled = False
    DataGrid1.Enabled = False
    Fecha.SetFocus
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Movimiento
    DesactivaCampos
    Inicio
    Refresca
    '----- Regreso Cambio
    If SwGraba = 3 Or SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoMovimiento = " & KeyFind
    End If
    SwGraba = 0
    Estatus.Caption = ""
    Buscar.Text = ""
    LlenaCampos
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    On Error GoTo ErrorFecha
    '----- Valido Nulos
    If Vacio(Campo(1).Text) = "S" Then Campo(1).Text = " "
    If Vacio(Campo(2).Text) = "S" Then Campo(2).Text = " "
    If Vacio(Campo(3).Text) = "S" Then Campo(3).Text = " "
    If Vacio(Campo(4).Text) = "S" Then Campo(4).Text = " "
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Valido que no exista el Movimiento de Inventario (SALIDA)
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = 'S' AND " & _
                                                                            "NoMovimiento = " & Val(Campo(0).Text)
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   '----- Cambio Número Siguiente
                   Set D0 = New ADODB.Recordset
                   Sql = "SELECT Max(NoMovimiento) AS Ultimo FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = 'S'"
                   D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D0, "") = False Then
                      Campo(0).Text = IIf(IsNull(D0!Ultimo), 0, D0!Ultimo) + 1
                   Else
                      Campo(0).Text = 1
                   End If
                   D0.Close
                   '----- Mando Mensaje
                   MensajeError "Número de Movimiento YA existente, favor de volver a confirmar el movimiento"
                   Fecha.SetFocus
                   Exit Sub
                End If
                '----- Alta
                If Siono("Estan los Datos Correctos ? ") = True Then
                   '----- Grabo Datos
                   DespliegaGrabando
                   KeyFind = Val(Campo(0).Text)
                   Sql = "INSERT INTO SICAEMovimientosInventarioGeneral(NoMovimiento, FechaMovimiento, TipoMovimiento, QuienRecibe, QuienEntrega, NoEmpresa, NoSucursal, FechaAlta, FechaUM, Observacion, TipoSalida, NoNotaRemision, NoSalidaInventario, NoUsuario, HoraMovimiento, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion)" & _
                         "VALUES(" & Val(Campo(0).Text) & ", '" & Format(Fecha.Text, "yyyymmdd") & "', 'S', '" & Campo(2).Text & "', '" & Campo(1).Text & "', " & DameNumeroEmpresa(Empresa.Text) & ", " & Val(Left(Sucursal.Text, 3)) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Campo(3).Text & "', '" & TipoSalida.Text & "', '" & Campo(4).Text & "', '0', " & NoUsuarioGLOBAL & ", '" & DeterminaHoraServidor() & "', 'A', 0, '*', ' ', ' ')"
                   SCONEXION.Execute (Sql)
                   '----- Grabo Detalle de Entrada a Inventario
                   GrabaMovimiento Val(Campo(0).Text)
                   '----- Afecto Inventario
                   AfectaInventario "-", "BUFFER", Val(Campo(0).Text), "S"
                   QuitaGrabando
                Else
                   Fecha.SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Estan los Datos Correctos ? ") = True Then
                   DespliegaGrabando
                   '----- Actualizo Datos
                   Sql = "UPDATE SICAEMovimientosInventarioGeneral SET FechaMovimiento = '" & Format(Fecha.Text, "yyyymmdd") & "', " & _
                                                                    "FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                    "QuienEntrega = '" & Campo(1).Text & "', " & _
                                                                    "QuienRecibe = '" & Campo(2).Text & "', " & _
                                                                    "NoEmpresa = " & DameNumeroEmpresa(Empresa.Text) & ", " & _
                                                                    "NoSucursal = " & DameNumeroSucursal(Sucursal.Text) & ", " & _
                                                                    "Observacion = '" & Campo(3).Text & "', " & _
                                                                    "TipoSalida = '" & TipoSalida.Text & "', " & _
                                                                    "NoNotaRemision = '" & Campo(4).Text & "' " & _
                                                                    "WHERE TipoMovimiento = 'S' AND " & _
                                                                          "NoMovimiento = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                   QuitaGrabando
                Else
                   Fecha.SetFocus
                   Exit Sub
                End If
    End Select
    '----- Se Refresca Query
    Refresca
    '----- Regreso Cambio
    If SwGraba = 1 Or SwGraba = 3 Then
       If Datavacio(Data1.Recordset, "") = False Then
          Data1.Recordset.MoveFirst
          Data1.Recordset.Find "NoMovimiento = " & KeyFind
       End If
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
    Exit Sub
ErrorFecha:
    If Err.Number = 3021 Then
       SwBuscar = 0
       DesactivaCampos
       Inicializa
       Inicio
       SwGraba = 0
       Estatus.Caption = ""
       Buscar.Text = ""
       LlenaCampos
       Buscar.SetFocus
       Exit Sub
    End If
    Mensaje "ERROR: " & Err.Number & Salto & "DESCRIPCION: " & Err.Description
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Quitar_Click()
    '----- Quitar Código de Producto del Movimiento
    If Datavacio(Data2.Recordset, "") = False Then
       If Siono("Código: " & Data2.Recordset!NoCodigo & Salto & "Descripción: " & Data2.Recordset!Descripcion & Salto & Salto & "Desea Eliminar este Código de Producto ?") = True Then
          '----- Elimino Registro
          Data2.Recordset.Delete adAffectCurrent
          '----- Refresco Grid de Detalle de Movimientos
          Set D2 = New ADODB.Recordset
          Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoClasificacion, NoSubClasificacion, NoCodigo"
          D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data2.Recordset = D2
          CalculaTotal
       End If
    End If
    DataGrid2.SetFocus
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
Private Sub TipoSalida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoSalida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Titulo_DblClick()
    '----- Cambio del Filtro de la Fecha
    If SwGraba = 0 Then
       FechaPASO = Format(VFechaFiltro, "dd/mm/yyyy")
       MBCapturaFecha.Show 1
       If Vacio(FechaPASO) = "S" Then
          Exit Sub
       End If
       DoEvents
       '----- Cambio Valores
       VFechaFiltro = FechaPASO
       Titulo.Caption = "S A L I D A S   D E    I N V E N T A R I O    Del " + Format(VFechaFiltro, "dd-mmm-yyyy")
       '----- Hago Filtro de Fechas
       Set D1 = New ADODB.Recordset
       SqlNUM = "SELECT * FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = 'S' AND " & _
                                                                      "FechaMovimiento = '" & Format(VFechaFiltro, "yyyymmdd") & "' AND " & _
                                                                      "Estatus = 'A' " & _
                                                                      "ORDER BY NoMovimiento"
       D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       DataGrid1.SetFocus
       LlenaCampos
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Alta
                Mnu_Opciones_Alta_Click
           Case Is = 2  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 3  '----- Cancelar
                Mnu_Opciones_Cancelar_Click
           Case Is = 4 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Refresca()
    '----- Refresca el Data Recordset del Catálogo
    Set D1 = New ADODB.Recordset
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub CargaMovimiento(NM As Long)
    '----- Se Carga Detalle del Movimiento en el Buffer
    Screen.MousePointer = 11
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    Set D3 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosInventarioDetalle.NoMovimiento, SICAEMovimientosInventarioDetalle.NoClasificacion, SICAEMovimientosInventarioDetalle.NoSubClasificacion, SICAEMovimientosInventarioDetalle.NoCodigo, SICAECatalogoProductos.Descripcion, SICAEMovimientosInventarioDetalle.Cantidad, SICAEMovimientosInventarioDetalle.Costo, SICAEMovimientosInventarioDetalle.Precio, SICAEMovimientosInventarioDetalle.NoProveedor, SICAECatalogoClasificaciones.Descripcion AS DClasificacion, SICAECatalogoSubClasificaciones.Descripcion AS DSubClasificacion, SICAECatalogoProductos.UnidadMedida, SICAECatalogoUnidadesMedida.Descripcion AS DUnidadMedida " & _
          "FROM (((SICAEMovimientosInventarioDetalle " & _
          "INNER JOIN SICAECatalogoProductos ON (SICAEMovimientosInventarioDetalle.NoSubClasificacion = SICAECatalogoProductos.NoSubClasificacion) AND " & _
                                               "(SICAEMovimientosInventarioDetalle.NoClasificacion = SICAECatalogoProductos.NoClasificacion) AND " & _
                                               "(SICAEMovimientosInventarioDetalle.NoCodigo = SICAECatalogoProductos.NoCodigo)) " & _
          "INNER JOIN SICAECatalogoUnidadesMedida ON SICAECatalogoProductos.UnidadMedida = SICAECatalogoUnidadesMedida.NoUnidadMedida) " & _
          "INNER JOIN SICAECatalogoClasificaciones ON SICAEMovimientosInventarioDetalle.NoClasificacion = SICAECatalogoClasificaciones.NoClasificacion) " & _
          "INNER JOIN SICAECatalogoSubClasificaciones ON (SICAEMovimientosInventarioDetalle.NoSubClasificacion = SICAECatalogoSubClasificaciones.NoSubClasificacion) AND (SICAEMovimientosInventarioDetalle.NoClasificacion = SICAECatalogoSubClasificaciones.NoClasificacion) " & _
          "WHERE SICAEMovimientosInventarioDetalle.NoMovimiento = " & NM & " AND " & _
                "SICAEMovimientosInventarioDetalle.TipoMovimiento = 'S' " & _
          "ORDER BY SICAEMovimientosInventarioDetalle.NoMovimiento, SICAEMovimientosInventarioDetalle.NoCodigo"
    D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       While Not D3.EOF
             Sql = "INSERT INTO MovimientosBUFFER(NoCodigo, Descripcion, Cantidad, NoClasificacion, DClasificacion, NoSubClasificacion, DSubClasificacion, UnidadMedida, DUnidadMedida, Costo, Precio, NoProveedor) " & _
                   "VALUES(" & D3!NoCodigo & ", '" & D3!Descripcion & "', " & D3!Cantidad & ", " & D3!NoClasificacion & ", '" & D3!DClasificacion & "', " & D3!NoSubClasificacion & ", '" & D3!DSubClasificacion & "', " & D3!UnidadMedida & ", '" & D3!DUnidadMedida & "', " & D3!Costo & ", " & D3!Precio & ", " & D3!NoProveedor & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    '----- Refresco Datos del Grid de Detalle del Movimiento
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoClasificacion, NoSubClasificacion, NoCodigo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    CalculaTotal
    Screen.MousePointer = 0
End Sub
Private Sub GrabaMovimiento(NM As Long)
    '----- Elimino Datos Anteriores
    Screen.MousePointer = 11
    If SwGraba = 3 Then
       Sql = "DELETE FROM SICAEMovimientosInventarioDetalle WHERE TipoMovimiento = 'S' AND " & _
                                                                 "NoMovimiento = " & NM
       SCONEXION.Execute (Sql)
    End If
    '----- Grabo el Buffer
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM MovimientosBUFFER"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       D3.MoveFirst
       While Not D3.EOF
             Sql = "INSERT INTO SICAEMovimientosInventarioDetalle(NoMovimiento, TipoMovimiento, NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, Costo, Precio, NoProveedor) " & _
                   "VALUES(" & NM & ", 'S', " & D3!NoClasificacion & ", " & D3!NoSubClasificacion & ", " & D3!NoCodigo & ", " & D3!Cantidad & ", " & D3!Costo & ", " & D3!Precio & ", " & D3!NoProveedor & ")"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
End Sub
Private Sub CalculaTotal()
    '----- Obtengo Total en Pesos
    Sql = "SELECT Sum(Cantidad * Precio) AS Suma FROM MovimientosBUFFER"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    '----- Despliego Total
    Total.Caption = Format(IIf(IsNull(D0!Suma), 0, D0!Suma), "$#,###,###,##0.00")
    DoEvents
End Sub
Private Sub CargoEmpresas()
    '----- Se Cargan todas las Empresas
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoEmpresas ORDER BY NombreEmpresa"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Empresa.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Empresa.AddItem Trim(D0!NombreEMPRESA)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Empresa.ListIndex = 0
    Else
       SwERROR = 1
    End If
End Sub
Private Sub CargoSucursales()
    '----- Se Cargan todas las Sucursales
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal <> 'CORPORATIVO' ORDER BY NombreSucursal"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Sucursal.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Sucursal.AddItem Trim(D0!NombreSucursal)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Sucursal.ListIndex = 0
    Else
       SwERROR = 2
    End If
End Sub
Private Sub CargoClasificaciones()
    '----- Se Cargan todas las Clasificaciones
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones ORDER BY Descripcion"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Clasificacion.Clear
       While Not D0.EOF
             '----- Cargo la Descripción
             Clasificacion.AddItem Trim(D0!Descripcion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Clasificacion.ListIndex = 0
    Else
       SwERROR = 3
    End If
End Sub
Private Sub DespliegaGrabando()
    '----- Despliego Grabando
    Grabando.Left = ((Me.width - Grabando.width) / 2) - 50
    Grabando.Top = ((Me.height - Grabando.height) / 2) - 550
    Grabando.Visible = True
    DoEvents
End Sub
Private Sub QuitaGrabando()
    Grabando.Visible = False
    DoEvents
End Sub
