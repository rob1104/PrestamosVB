VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form MBCatalogosClientes 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Catálogos: Clientes"
   ClientHeight    =   9660
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   11520
   Icon            =   "SisCasaEmpeño02080303.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9660
   ScaleWidth      =   11520
   StartUpPosition =   1  'CenterOwner
   Begin MSComDlg.CommonDialog CFoto 
      Left            =   3060
      Top             =   9900
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TabDlg.SSTab DatosCliente 
      Height          =   6015
      Left            =   60
      TabIndex        =   4
      Top             =   3600
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   10610
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "   Datos Generales   "
      TabPicture(0)   =   "SisCasaEmpeño02080303.frx":030A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label10"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label20"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label14"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label13"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label11"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label9"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label8"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label7"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label6"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label3"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label4"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label5"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label12"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Clasificacion"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Campo(10)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Campo(9)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Campo(8)"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Campo(7)"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Campo(6)"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Campo(5)"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Campo(4)"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Campo(3)"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Campo(2)"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Campo(0)"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Campo(1)"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "CredencialElector"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Campo(11)"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).ControlCount=   27
      TabCaption(1)   =   "   Credencial Elector FRENTE   "
      TabPicture(1)   =   "SisCasaEmpeño02080303.frx":0326
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameFoto(0)"
      Tab(1).Control(1)=   "Quitar(0)"
      Tab(1).Control(2)=   "Agregar(0)"
      Tab(1).Control(3)=   "LFotografia(0)"
      Tab(1).ControlCount=   4
      TabCaption(2)   =   "Credencial Elector REVERSO"
      TabPicture(2)   =   "SisCasaEmpeño02080303.frx":0342
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FrameFoto(1)"
      Tab(2).Control(1)=   "Quitar(1)"
      Tab(2).Control(2)=   "Agregar(1)"
      Tab(2).Control(3)=   "LFotografia(1)"
      Tab(2).ControlCount=   4
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   11
         Left            =   1380
         TabIndex        =   15
         Top             =   2340
         Width           =   9915
      End
      Begin VB.CheckBox CredencialElector 
         Caption         =   "Tiene Credencial de Elector en EXPEDIENTE"
         Height          =   195
         Left            =   5340
         TabIndex        =   18
         Top             =   3480
         Width           =   5895
      End
      Begin VB.PictureBox FrameFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   5115
         Index           =   1
         Left            =   -74940
         ScaleHeight     =   5055
         ScaleWidth      =   10335
         TabIndex        =   43
         Top             =   420
         Width           =   10395
         Begin VB.PictureBox Credencial 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   2115
            Index           =   1
            Left            =   120
            ScaleHeight     =   2115
            ScaleWidth      =   4035
            TabIndex        =   22
            Top             =   120
            Width           =   4035
         End
      End
      Begin VB.PictureBox FrameFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   5115
         Index           =   0
         Left            =   -74940
         ScaleHeight     =   5055
         ScaleWidth      =   10335
         TabIndex        =   42
         Top             =   420
         Width           =   10395
         Begin VB.PictureBox Credencial 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   1755
            Index           =   0
            Left            =   180
            ScaleHeight     =   1755
            ScaleWidth      =   3435
            TabIndex        =   19
            Top             =   240
            Width           =   3435
         End
      End
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Index           =   1
         Left            =   -64500
         Picture         =   "SisCasaEmpeño02080303.frx":035E
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Quitar Fotografía de Credencial de Elector"
         Top             =   1320
         Width           =   795
      End
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Index           =   1
         Left            =   -64500
         Picture         =   "SisCasaEmpeño02080303.frx":0668
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Agregar Fotografía de Credencial de Elector"
         Top             =   480
         Width           =   795
      End
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Index           =   0
         Left            =   -64500
         Picture         =   "SisCasaEmpeño02080303.frx":0972
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Quitar Fotografía de Credencial de Elector"
         Top             =   1320
         Width           =   795
      End
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Index           =   0
         Left            =   -64500
         Picture         =   "SisCasaEmpeño02080303.frx":0C7C
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Agregar Fotografía de Credencial de Elector"
         Top             =   480
         Width           =   795
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   3000
         TabIndex        =   6
         Top             =   540
         Width           =   8295
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1380
         TabIndex        =   5
         Top             =   540
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   2
         Left            =   1380
         TabIndex        =   7
         Top             =   900
         Width           =   9915
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   3
         Left            =   1380
         TabIndex        =   8
         Top             =   1260
         Width           =   4515
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   4
         Left            =   7020
         TabIndex        =   9
         Top             =   1260
         Width           =   4275
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   5
         Left            =   1380
         TabIndex        =   10
         Top             =   1620
         Width           =   4515
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   6
         Left            =   7020
         TabIndex        =   11
         Top             =   1620
         Width           =   4275
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   7
         Left            =   1380
         TabIndex        =   12
         Top             =   1980
         Width           =   795
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   8
         Left            =   3120
         TabIndex        =   13
         Top             =   1980
         Width           =   2775
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   9
         Left            =   7020
         TabIndex        =   14
         Top             =   1980
         Width           =   2235
      End
      Begin VB.TextBox Campo 
         Height          =   675
         Index           =   10
         Left            =   1380
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   16
         Top             =   2700
         Width           =   9915
      End
      Begin VB.ComboBox Clasificacion 
         Height          =   315
         Left            =   1380
         TabIndex        =   17
         Top             =   3420
         Width           =   3855
      End
      Begin VB.Label Label12 
         Caption         =   "Ocupación:"
         Height          =   195
         Left            =   180
         TabIndex        =   46
         Top             =   2400
         Width           =   2115
      End
      Begin VB.Label LFotografia 
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Index           =   1
         Left            =   -74940
         TabIndex        =   45
         Top             =   5640
         Width           =   11235
      End
      Begin VB.Label LFotografia 
         BorderStyle     =   1  'Fixed Single
         Height          =   255
         Index           =   0
         Left            =   -74940
         TabIndex        =   44
         Top             =   5640
         Width           =   11235
      End
      Begin VB.Label Label5 
         Caption         =   "Nombre:"
         Height          =   195
         Left            =   2280
         TabIndex        =   41
         Top             =   600
         Width           =   2115
      End
      Begin VB.Label Label4 
         Caption         =   "No. Cliente:"
         Height          =   195
         Left            =   180
         TabIndex        =   40
         Top             =   600
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   180
         TabIndex        =   39
         Top             =   960
         Width           =   2115
      End
      Begin VB.Label Label6 
         Caption         =   "Calle y Núm:"
         Height          =   195
         Left            =   180
         TabIndex        =   38
         Top             =   1320
         Width           =   2115
      End
      Begin VB.Label Label7 
         Caption         =   "Colonia:"
         Height          =   195
         Left            =   6120
         TabIndex        =   37
         Top             =   1320
         Width           =   2115
      End
      Begin VB.Label Label8 
         Caption         =   "Municipio:"
         Height          =   195
         Left            =   180
         TabIndex        =   36
         Top             =   1680
         Width           =   2115
      End
      Begin VB.Label Label9 
         Caption         =   "Código Postal:"
         Height          =   195
         Left            =   180
         TabIndex        =   35
         Top             =   2040
         Width           =   1815
      End
      Begin VB.Label Label11 
         Caption         =   "Estado:"
         Height          =   195
         Left            =   6120
         TabIndex        =   34
         Top             =   1680
         Width           =   2115
      End
      Begin VB.Label Label13 
         Caption         =   "Teléfono 1:"
         Height          =   195
         Left            =   2280
         TabIndex        =   33
         Top             =   2040
         Width           =   2115
      End
      Begin VB.Label Label14 
         Caption         =   "Teléfono 2:"
         Height          =   195
         Left            =   6060
         TabIndex        =   32
         Top             =   2040
         Width           =   2115
      End
      Begin VB.Label Label20 
         Caption         =   "Clasificación:"
         Height          =   195
         Left            =   180
         TabIndex        =   31
         Top             =   3480
         Width           =   1995
      End
      Begin VB.Label Label10 
         Caption         =   "Observación:"
         Height          =   195
         Left            =   180
         TabIndex        =   30
         Top             =   2760
         Width           =   1875
      End
   End
   Begin VB.TextBox Buscar 
      Height          =   315
      Left            =   720
      TabIndex        =   0
      Top             =   960
      Width           =   10695
   End
   Begin VB.Frame Orden 
      BorderStyle     =   0  'None
      Height          =   1275
      Left            =   9900
      TabIndex        =   26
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
         TabIndex        =   28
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
      Bindings        =   "SisCasaEmpeño02080303.frx":0F86
      Height          =   2115
      Left            =   60
      TabIndex        =   1
      Top             =   1380
      Width           =   9735
      _ExtentX        =   17171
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
         DataField       =   "NoCliente"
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
         DataField       =   "NombreCliente"
         Caption         =   "Nombre del Cliente"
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
            ColumnWidth     =   1335.118
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   7799.812
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   25
      Top             =   0
      Width           =   11520
      _ExtentX        =   20320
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
      Left            =   60
      Top             =   9840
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
            Picture         =   "SisCasaEmpeño02080303.frx":0F9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":1874
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":1B8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":1EA8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":21C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":24DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":27F6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":2B10
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":2E2A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":3704
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":3A1E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080303.frx":3E70
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      Caption         =   "Buscar:"
      Height          =   195
      Left            =   120
      TabIndex        =   29
      Top             =   1020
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
      Left            =   9900
      TabIndex        =   27
      Top             =   3240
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
Attribute VB_Name = "MBCatalogosClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCatalogosClientes
'   ARCHIVO     : SisCasaEmpeño02080303.frm
'   FUNCION     : OPCIONES: BOLETAS: CATALOGOS: CLIENTES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 20-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim KeyFind As Integer
Dim SwBuscar As Integer
Dim Sugerido As Integer
Dim SwCambio As Boolean
Dim NombreORIGINAL As String
Private Sub LlenaCampos()
    '----- Rutina para asociar la base de datos con los campos de captura
    If Datavacio(Data1.Recordset, "") = False Then
       Campo(0).Text = IIf(IsNull(Data1.Recordset!NoCliente), 0, Data1.Recordset!NoCliente)
       Campo(1).Text = IIf(IsNull(Data1.Recordset!NombreCliente), "", Trim(Data1.Recordset!NombreCliente))
       Campo(2).Text = IIf(IsNull(Data1.Recordset!Identificacion), "", Trim(Data1.Recordset!Identificacion))
       Campo(3).Text = IIf(IsNull(Data1.Recordset!Calle), "", Trim(Data1.Recordset!Calle))
       Campo(4).Text = IIf(IsNull(Data1.Recordset!Colonia), "", Trim(Data1.Recordset!Colonia))
       Campo(5).Text = IIf(IsNull(Data1.Recordset!Municipio), "", Trim(Data1.Recordset!Municipio))
       Campo(6).Text = IIf(IsNull(Data1.Recordset!Estado), "", Trim(Data1.Recordset!Estado))
       Campo(7).Text = IIf(IsNull(Data1.Recordset!CodigoPostal), "", Trim(Data1.Recordset!CodigoPostal))
       Campo(8).Text = IIf(IsNull(Data1.Recordset!Telefono01), "", Trim(Data1.Recordset!Telefono01))
       Campo(9).Text = IIf(IsNull(Data1.Recordset!Telefono02), "", Trim(Data1.Recordset!Telefono02))
       Campo(10).Text = IIf(IsNull(Data1.Recordset!Observacion), "", Trim(Data1.Recordset!Observacion))
       Campo(11).Text = IIf(IsNull(Data1.Recordset!Ocupacion), "", Trim(Data1.Recordset!Ocupacion))
       Clasificacion.ListIndex = IIf(IsNull(Data1.Recordset!Clasificacion), 0, Data1.Recordset!Clasificacion - 1)
       LFotografia(0).Caption = IIf(IsNull(Data1.Recordset!CredencialFRENTE), "", RutaFOTOSClientes + Trim(Data1.Recordset!CredencialFRENTE))
       LFotografia(1).Caption = IIf(IsNull(Data1.Recordset!CredencialREVERSO), "", RutaFOTOSClientes + Trim(Data1.Recordset!CredencialREVERSO))
       NombreORIGINAL = IIf(IsNull(Data1.Recordset!NombreCliente), "", Trim(Data1.Recordset!NombreCliente))
       CredencialElector.Value = IIf(IsNull(Data1.Recordset!Credencial), 0, Data1.Recordset!Credencial)
       '----- Despliego FRENTE
       If Dir(LFotografia(0).Caption) <> "" Then
          Screen.MousePointer = 11
          Set Credencial(0).Picture = LoadPicture(LFotografia(0).Caption)
          Screen.MousePointer = 0
       Else
          Set Credencial(0).Picture = LoadPicture()
       End If
       CentraFoto 0
       '----- Despliego REVERSO
       If Dir(LFotografia(1).Caption) <> "" Then
          Screen.MousePointer = 11
          Set Credencial(1).Picture = LoadPicture(LFotografia(1).Caption)
          Screen.MousePointer = 0
       Else
          Set Credencial(1).Picture = LoadPicture()
       End If
       CentraFoto 1
    Else
       Inicializa
    End If
End Sub
Private Sub DesactivaCampos()
    '----- Deshabilita los campos de captura
    DataGrid1.Enabled = True
    Orden.Enabled = True
    Buscar.Enabled = True
    For I = 0 To 11
        Campo(I).Enabled = False
    Next I
    CredencialElector.Enabled = False
    Clasificacion.Enabled = False
    Agregar(0).Enabled = False
    Agregar(1).Enabled = False
    Quitar(0).Enabled = False
    Quitar(1).Enabled = False
End Sub
Private Sub ActivaCampos()
    '----- Habilita los campos de captura
    DataGrid1.Enabled = False
    Orden.Enabled = False
    Buscar.Enabled = False
    For I = 0 To 11
        Campo(I).Enabled = True
    Next I
    CredencialElector.Enabled = True
    Clasificacion.Enabled = True
    Agregar(0).Enabled = True
    Agregar(1).Enabled = True
    Quitar(0).Enabled = True
    Quitar(1).Enabled = True
End Sub
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    For I = 0 To 11
        Campo(I).Text = ""
    Next I
    CredencialElector.Value = 0
    Clasificacion.ListIndex = 0
    LFotografia(0).Caption = ""
    LFotografia(1).Caption = ""
    Set Credencial(0).Picture = LoadPicture()
    Set Credencial(1).Picture = LoadPicture()
    SwCambio = False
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
Private Sub Agregar_Click(Index As Integer)
    '----- Agregar Credencial de Elector
    CFoto.Filter = "Imágenes (*." & ExtensionFOTO & ")|*." & ExtensionFOTO & "|Todas (*.*)|*.*"
    CFoto.FilterIndex = 0
    CFoto.FileName = ""
    CFoto.ShowOpen
    If Vacio(CFoto.FileName) = "S" Then
       Agregar(Index).SetFocus
       Exit Sub
    End If
    SwCambio = True
    LFotografia(Index).Caption = CFoto.FileName
    Set Credencial(Index).Picture = LoadPicture(LFotografia(Index).Caption)
    CentraFoto Index
    DatosCliente.SetFocus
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
       If Vacio(Buscar.Text) = "N" Then
          If Datavacio(Data1.Recordset, "") = False Then
             SwBuscar = 1
             Data1.Recordset.MoveFirst
             If OAlfabetico.Value = True Then
                '----- Búsqueda Alfabética
                Data1.Recordset.Find "NombreCliente Like '" & Buscar.Text & CaracterBUSQUEDA & "'"
             Else
                '----- Búsqueda Numérica
                Data1.Recordset.Find "NoCliente = '" & Buscar.Text & "'"
             End If
             SwBuscar = 0
             If Data1.Recordset.EOF = True Then
                Mensaje "Dato NO Encontrado en el Catálogo"
                Data1.Recordset.MoveFirst
                Buscar.BackColor = YELLOW
                Buscar.SelStart = 0
                Buscar.SelLength = Len(Buscar.Text)
                ValorFirst = Buscar.Text
                Buscar.SetFocus
                Exit Sub
             End If
          Else
             Buscar.SetFocus
             Exit Sub
          End If
       End If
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
          '----- Valido que no exista el Cliente
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             MensajeError "El Número del Cliente YA Existe"
             Campo(0).Text = ""
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       If Index = 1 Then
          '----- Valido que no exista el Nombre de Cliente en caso de ALTA
          If SwGraba = 1 Then
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & Campo(1).Text & "'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                MensajeError "El Nombre del Cliente YA Existe"
                Campo(1).Text = ""
                Campo(1).SetFocus
                Exit Sub
             End If
          End If
          '----- Valido que no exista el Nombre de Cliente en caso de CAMBIO
          If SwGraba = 3 Then
             If Trim(Campo(1).Text) <> NombreORIGINAL Then
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & Campo(1).Text & "'"
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = False Then
                   MensajeError "El Nombre del Cliente YA Existe"
                   Campo(1).Text = NombreORIGINAL
                   Campo(1).BackColor = YELLOW
                   Campo(1).SelStart = 0
                   Campo(1).SelLength = Len(Campo(1).Text)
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
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 8 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 9 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 10 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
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
       DatosCliente.SetFocus
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CredencialElector_KeyPress(KeyAscii As Integer)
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
Private Sub DatosCliente_Click(PreviousTab As Integer)
    If DatosCliente.Tab = 0 Then
       Clasificacion.SelStart = 0
       Clasificacion.SelLength = 0
    End If
End Sub
Private Sub DatosCliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If SwGraba <> 0 Then
          Select Case DatosCliente.Tab
                 Case Is = 0
                      If Campo(1).Enabled = True Then Campo(1).SetFocus
                 Case Is = 1
                      Agregar(0).SetFocus
                 Case Is = 2
                      Agregar(1).SetFocus
          End Select
       End If
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Form_Activate()
    '----- Valido si es una ALTA DIRECTA
    If Len(Trim(NombreClienteNUEVO)) <> 0 Then
       Mnu_Opciones_Alta_Click
       Exit Sub
    End If
    '----- Valido si es una EDICION DIRECTA
    If NumeroClienteEDICION <> 0 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCliente = " & NumeroClienteEDICION
       LlenaCampos
       DoEvents
       Mnu_Opciones_Cambio_Click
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
    '----- Cargo Clasificaciones de Clientes
    Clasificacion.AddItem "01: NUEVO"
    Clasificacion.AddItem "02: EXCELENTE"
    Clasificacion.AddItem "03: BUENO"
    Clasificacion.AddItem "04: REGULAR"
    Clasificacion.AddItem "05: MALO"
    Clasificacion.ListIndex = 0
    '----- Inicializo Valores
    Inicializa
    '----- Lleno Tabla de Clientes
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM SICAECatalogoClientes ORDER BY NoCliente"
    SqlALF = "SELECT * FROM SICAECatalogoClientes ORDER BY NombreCliente"
    D1.Open SqlNUM, SCONEXION, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Despliego Datos
    LlenaCampos
    '----- Se definen longitudes máximas de campos a capturar
    Buscar.MaxLength = 60
    Campo(0).MaxLength = 7
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 60
    Campo(3).MaxLength = 60
    Campo(4).MaxLength = 30
    Campo(5).MaxLength = 30
    Campo(6).MaxLength = 30
    Campo(7).MaxLength = 6
    Campo(8).MaxLength = 20
    Campo(9).MaxLength = 20
    Campo(10).MaxLength = 120
    Campo(11).MaxLength = 60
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
    '----- Alta de Clientes
    ActivaCampos
    CambiaIconos
    Inicializa
    SwGraba = 1
    Estatus.Caption = "ALTA"
    Estatus.ForeColor = GRIS
    Campo(0).Text = "NUEVO"
    Campo(0).Enabled = False
    '----- Valido si la Alta proviene de la Captura de Préstamos de Pagos
    If Len(Trim(NombreClienteNUEVO)) <> 0 Then
       Campo(1).Text = NombreClienteNUEVO
    End If
    Campo(5).Text = "MATAMOROS"
    Campo(6).Text = "TAMAULIPAS"
    Campo(1).SetFocus
End Sub
Private Sub Mnu_Opciones_Baja_Click()
    '----- Baja de Clientes
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay CLIENTES dados de Alta"
       Exit Sub
    End If
    CambiaIconos
    DataGrid1.Enabled = False
    Orden.Enabled = False
    KeyFind = Val(Campo(0).Text)
    SwGraba = 2
    Estatus.Caption = "BAJA"
    Estatus.ForeColor = NARANJA
    Toolbar1.Buttons(4).Visible = False
    Toolbar1.Buttons(5).Visible = False
    Toolbar1.Buttons(6).Visible = False
    Mnu_Principal(1).Enabled = False
    '----- Verifico si Procede Baja
    NBaja = DameCuantosRegistros("CLIBOL", Campo(0).Text)
    If NBaja <> 0 Then
       Mensaje "BAJA No procede debido a que hay " & NBaja & " Boletas con este Cliente, primero se debe de eliminar toda dependencia para continuar con la baja"
    Else
       If Siono("Desea Continuar con la BAJA ? ") = True Then
          '----- Se realiza Baja Física
          Sql = "DELETE FROM SICAECatalogoClientes WHERE NoCliente = " & Val(Campo(0).Text)
          SCONEXION.Execute (Sql)
          SwGraba = 0
       End If
    End If
    Mnu_Principal(1).Enabled = True
    '----- Se retornan condiciones anteriores
    Refresca
    '----- Regreso Cambio
    If SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCliente = " & KeyFind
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
    '----- Cambio de Clientes
    If Datavacio(Data1.Recordset, "") = True Then
       MensajeError "NO hay CLIENTES dados de Alta"
       Exit Sub
    End If
    ActivaCampos
    CambiaIconos
    SwGraba = 3
    SwCambio = False
    KeyFind = Val(Campo(0).Text)
    Estatus.Caption = "CAMBIO"
    Estatus.ForeColor = BLACK
    Campo(0).Enabled = False
    Campo(1).SetFocus
End Sub
Private Sub Mnu_Opciones_Cancelar_Click()
    '----- Cancelar Movimiento
    DesactivaCampos
    Inicio
    Refresca
    Inicializa
    '----- Regreso Cambio
    If SwGraba = 3 Or SwGraba = 2 Then
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoCliente = " & KeyFind
    End If
    SwGraba = 0
    Estatus.Caption = ""
    Buscar.Text = ""
    LlenaCampos
    '----- Valido salida Automática
    If AltaClienteNUEVO = True Or ClienteEDICION = True Then
       Unload Me
       Exit Sub
    End If
    Buscar.SetFocus
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Validaciones para altas y cambios
    If SwGraba = 1 Or SwGraba = 3 Then
       '----- Valido Nombre del Cliente
       If Vacio(Campo(1).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del Cliente"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido que no exista el Nombre de Cliente en caso de ALTA
       If SwGraba = 1 Then
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & Campo(1).Text & "'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             MensajeError "El Nombre del Cliente YA Existe"
             Campo(1).Text = ""
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       '----- Valido que no exista el Nombre de Cliente en caso de CAMBIO
       If SwGraba = 3 Then
          If Trim(Campo(1).Text) <> NombreORIGINAL Then
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & Campo(1).Text & "'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                MensajeError "El Nombre del Cliente YA Existe"
                Campo(1).Text = NombreORIGINAL
                Campo(1).BackColor = YELLOW
                Campo(1).SelStart = 0
                Campo(1).SelLength = Len(Campo(1).Text)
                Campo(1).SetFocus
                Exit Sub
             End If
          End If
       End If
       '----- Valido Identificación del Cliente
       If Vacio(Campo(2).Text) = "S" Then
          MensajeError "Debe de existir la Identificación del Cliente"
          Campo(2).SetFocus
          Exit Sub
       End If
       '----- Valido Calle
       If Vacio(Campo(3).Text) = "S" Then
          MensajeError "Debe de existir el Nombre de la Calle"
          Campo(3).SetFocus
          Exit Sub
       End If
       '----- Valido Colonia
       If Vacio(Campo(4).Text) = "S" Then
          MensajeError "Debe de existir el Nombre de la Colonia"
          Campo(4).SetFocus
          Exit Sub
       End If
       '----- Valido Municipio
       If Vacio(Campo(5).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del Municipio"
          Campo(5).SetFocus
          Exit Sub
       End If
       '----- Valido Estado
       If Vacio(Campo(6).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del Estado"
          Campo(6).SetFocus
          Exit Sub
       End If
       '----- Valido Código Postal
       If Vacio(Campo(7).Text) = "S" Then
          MensajeError "Debe de existir el Código Postal"
          Campo(7).SetFocus
          Exit Sub
       End If
       '----- Valido Ocupación
       If Vacio(Campo(11).Text) = "S" Then
          MensajeError "Debe de existir la Ocupación"
          Campo(11).SetFocus
          Exit Sub
       End If
       '----- Valido Campos Nulos
       Campo(8).Text = IIf(Vacio(Campo(8).Text) = "S", " ", Campo(8).Text)
       Campo(9).Text = IIf(Vacio(Campo(9).Text) = "S", " ", Campo(9).Text)
       Campo(10).Text = IIf(Vacio(Campo(10).Text) = "S", " ", Campo(10).Text)
    End If
    '----- Ejecuta Alta o Cambio
    Select Case SwGraba
           Case Is = 1
                '----- Alta
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Obtengo Número Siguiente de Cliente
                   Sugerido = DameNumeroClienteSiguiente()
                   '----- Grabo Datos
                   KeyFind = Sugerido
                   Sql = "INSERT INTO SICAECatalogoClientes(NoCliente, NombreCliente, Identificacion, Calle, Colonia, Municipio, Estado, CodigoPostal, Telefono01, Telefono02, Observacion, Clasificacion, FechaAlta, FechaUM, CredencialFRENTE, CredencialREVERSO, Credencial, Ocupacion)" & _
                         "VALUES(" & Sugerido & ", '" & Campo(1).Text & "', '" & Campo(2).Text & "', '" & Campo(3).Text & "', '" & Campo(4).Text & "', '" & Campo(5).Text & "', '" & Campo(6).Text & "', '" & Campo(7).Text & "', '" & Campo(8).Text & "', '" & Campo(9).Text & "', '" & _
                         Campo(10).Text & "', " & Val(Left(Clasificacion.Text, 2)) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'FCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO & "', 'RCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO & "', " & _
                         CredencialElector.Value & ", '" & Campo(11).Text & "')"
                   SCONEXION.Execute (Sql)
                   '----- Copio Credencial FRENTE
                   If Vacio(LFotografia(0).Caption) = "N" Then
                      '----- Reviso Credencial
                      If Dir(RutaFOTOSClientes + "FCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO) <> "" Then
                         Kill RutaFOTOSClientes + "FCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO
                      End If
                      FileCopy LFotografia(0).Caption, RutaFOTOSClientes + "FCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO
                   Else
                      '----- Se copia SIN IMAGEN por default
                      FileCopy RutaEJECUTABLES + "Sin Imagen.jpg", RutaFOTOSClientes + "FCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO
                   End If
                   '----- Copio Credencial REVERSO
                   If Vacio(LFotografia(1).Caption) = "N" Then
                      '----- Reviso Credencial
                      If Dir(RutaFOTOSClientes + "RCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO) <> "" Then
                         Kill RutaFOTOSClientes + "RCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO
                      End If
                      FileCopy LFotografia(1).Caption, RutaFOTOSClientes + "RCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO
                   Else
                      '----- Se copia SIN IMAGEN por default
                      FileCopy RutaEJECUTABLES + "Sin Imagen.jpg", RutaFOTOSClientes + "RCLIENTE" + Format(Sugerido, "00000000") + "." + ExtensionFOTO
                   End If
                   '----- Cargo Cliente Global
                   If AltaClienteNUEVO = True Then
                      NumeroClienteNUEVO = Sugerido
                      NombreClienteNUEVO = Campo(1).Text
                      IdentClienteNUEVO = Campo(2).Text
                      ClasClienteNUEVO = Val(Left(Clasificacion.Text, 2))
                   End If
                   '----- Despliego el Número de Cliente
                   MBMuestraCliente.LNombre.Caption = Campo(1).Text
                   MBMuestraCliente.LNumero.Caption = Sugerido
                   MBMuestraCliente.Show 1
                Else
                   Campo(1).SetFocus
                   Exit Sub
                End If
                
           Case Is = 3
                '----- Cambio
                If Siono("Están los Datos Correctos ? ") = True Then
                   '----- Actualizo Datos
                   Sql = "UPDATE SICAECatalogoClientes SET NombreCliente = '" & Campo(1).Text & "', FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                          "Identificacion = '" & Campo(2).Text & "', Calle = '" & Campo(3).Text & "', " & _
                                                          "Colonia = '" & Campo(4).Text & "', Municipio = '" & Campo(5).Text & "', " & _
                                                          "Estado = '" & Campo(6).Text & "', CodigoPostal = '" & Campo(7).Text & "', " & _
                                                          "Telefono01 = '" & Campo(8).Text & "', Telefono02 = '" & Campo(9).Text & "', " & _
                                                          "Observacion = '" & Campo(10).Text & "', Clasificacion = " & Val(Left(Clasificacion.Text, 2)) & ", " & _
                                                          "CredencialFRENTE = 'FCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO & "', " & _
                                                          "CredencialREVERSO = 'RCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO & "', " & _
                                                          "Credencial = " & CredencialElector & ", Ocupacion = '" & Campo(11).Text & "' " & _
                                                          "WHERE NoCliente = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                   '----- Reviso CREDENCIALES
                   If SwCambio = True Then
                      '----- Copio Credencial FRENTE
                      If Vacio(LFotografia(0).Caption) = "N" Then
                         '----- Reviso Credencial
                         If Dir(RutaFOTOSClientes + "FCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO) <> "" Then
                            Kill RutaFOTOSClientes + "FCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO
                         End If
                         FileCopy LFotografia(0).Caption, RutaFOTOSClientes + "FCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO
                      Else
                         '----- Se copia SIN IMAGEN por default
                         FileCopy RutaEJECUTABLES + "Sin Imagen.jpg", RutaFOTOSClientes + "FCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO
                      End If
                      '----- Copio Credencial REVERSO
                      If Vacio(LFotografia(1).Caption) = "N" Then
                         '----- Reviso Credencial
                         If Dir(RutaFOTOSClientes + "RCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO) <> "" Then
                            Kill RutaFOTOSClientes + "RCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO
                         End If
                         FileCopy LFotografia(1).Caption, RutaFOTOSClientes + "RCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO
                      Else
                         '----- Se copia SIN IMAGEN por default
                         FileCopy RutaEJECUTABLES + "Sin Imagen.jpg", RutaFOTOSClientes + "RCLIENTE" + Format(Campo(0).Text, "00000000") + "." + ExtensionFOTO
                      End If
                      DoEvents
                   End If
                   '----- Cargo Cliente Global
                   If AltaClienteNUEVO = True Then
                      NumeroClienteNUEVO = Sugerido
                      NombreClienteNUEVO = Campo(1).Text
                      IdentClienteNUEVO = Campo(2).Text
                      ClasClienteNUEVO = Val(Left(Clasificacion.Text, 2))
                   End If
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
       Data1.Recordset.Find "NoCliente = " & KeyFind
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
    '----- Valido salida Automática
    If AltaClienteNUEVO = True Or ClienteEDICION = True Then
       Unload Me
       Exit Sub
    End If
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
Private Sub Quitar_Click(Index As Integer)
    '----- Quito la Credencial
    Set Credencial(Index).Picture = LoadPicture()
    LFotografia(Index).Caption = ""
    SwCambio = True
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
Private Sub CentraFoto(Index As Integer)
    '----- Inicializo Posición de la Fotografía
    Credencial(Index).Left = 60
    Credencial(Index).Top = 60
    '----- Centro Foto dentro de Frame (PRINCIPAL)
    If Credencial(Index).width < FrameFoto(Index).width Then
       Credencial(Index).Left = ((FrameFoto(Index).width - Credencial(Index).width) / 2)
       Credencial(Index).Top = ((FrameFoto(Index).height - Credencial(Index).height) / 2)
    End If
End Sub

