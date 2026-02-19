VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form MBCatalogosConfiguracionParametros 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Catálogos: Configuración de Parámetros"
   ClientHeight    =   7440
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   11880
   Icon            =   "SisCasaEmpeño02080304.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7440
   ScaleWidth      =   11880
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   61
      Top             =   0
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          F9 Salir            "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   7620
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02080304.frx":2EC6
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   1200
      Top             =   7740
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
   Begin TabDlg.SSTab DatosSucursal 
      Height          =   6435
      Left            =   60
      TabIndex        =   41
      Top             =   960
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   11351
      _Version        =   393216
      Style           =   1
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      TabCaption(0)   =   "   Datos Generales de la Sucursal"
      TabPicture(0)   =   "SisCasaEmpeño02080304.frx":31E0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "TTicket"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label3"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label35"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label32"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label31"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label26"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label25"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label24"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label23"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label18"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label21"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label20"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label16"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label12"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label10"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label4"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Label15"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label14"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label13"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Label11"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Label9"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Label8"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Label7"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Label6"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Label5"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "Label19"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Label22"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "Label30"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Label34"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "Label36"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "Label37"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "Label38"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "Label39"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "Label40"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "Label41"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "DTicket"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "Campo(25)"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "Campo(24)"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "Campo(23)"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "Campo(22)"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "Campo(21)"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "Campo(20)"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "DiasFestivos"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).Control(43)=   "Campo(19)"
      Tab(0).Control(43).Enabled=   0   'False
      Tab(0).Control(44)=   "Campo(17)"
      Tab(0).Control(44).Enabled=   0   'False
      Tab(0).Control(45)=   "Campo(16)"
      Tab(0).Control(45).Enabled=   0   'False
      Tab(0).Control(46)=   "Campo(15)"
      Tab(0).Control(46).Enabled=   0   'False
      Tab(0).Control(47)=   "Campo(12)"
      Tab(0).Control(47).Enabled=   0   'False
      Tab(0).Control(48)=   "Campo(10)"
      Tab(0).Control(48).Enabled=   0   'False
      Tab(0).Control(49)=   "Campo(9)"
      Tab(0).Control(49).Enabled=   0   'False
      Tab(0).Control(50)=   "Campo(8)"
      Tab(0).Control(50).Enabled=   0   'False
      Tab(0).Control(51)=   "Campo(7)"
      Tab(0).Control(51).Enabled=   0   'False
      Tab(0).Control(52)=   "Campo(6)"
      Tab(0).Control(52).Enabled=   0   'False
      Tab(0).Control(53)=   "Campo(5)"
      Tab(0).Control(53).Enabled=   0   'False
      Tab(0).Control(54)=   "Campo(4)"
      Tab(0).Control(54).Enabled=   0   'False
      Tab(0).Control(55)=   "Campo(3)"
      Tab(0).Control(55).Enabled=   0   'False
      Tab(0).Control(56)=   "Campo(2)"
      Tab(0).Control(56).Enabled=   0   'False
      Tab(0).Control(57)=   "Campo(0)"
      Tab(0).Control(57).Enabled=   0   'False
      Tab(0).Control(58)=   "Campo(1)"
      Tab(0).Control(58).Enabled=   0   'False
      Tab(0).Control(59)=   "Campo(39)"
      Tab(0).Control(59).Enabled=   0   'False
      Tab(0).Control(60)=   "SCInicio"
      Tab(0).Control(60).Enabled=   0   'False
      Tab(0).Control(61)=   "SCFinal"
      Tab(0).Control(61).Enabled=   0   'False
      Tab(0).Control(62)=   "Campo(40)"
      Tab(0).Control(62).Enabled=   0   'False
      Tab(0).Control(63)=   "CambioCapital"
      Tab(0).Control(63).Enabled=   0   'False
      Tab(0).Control(64)=   "Campo(41)"
      Tab(0).Control(64).Enabled=   0   'False
      Tab(0).Control(65)=   "Campo(42)"
      Tab(0).Control(65).Enabled=   0   'False
      Tab(0).Control(66)=   "Campo(43)"
      Tab(0).Control(66).Enabled=   0   'False
      Tab(0).Control(67)=   "Campo(44)"
      Tab(0).Control(67).Enabled=   0   'False
      Tab(0).ControlCount=   68
      TabCaption(1)   =   "   Comisiones   "
      TabPicture(1)   =   "SisCasaEmpeño02080304.frx":31FC
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label33"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label1"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Label17(7)"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Label17(8)"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "Label17(9)"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Label17(10)"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "Label17(11)"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "DataGrid1"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "Agregar"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "Quitar"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "Campo(29)"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "Campo(30)"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "Campo(31)"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "Campo(32)"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "Campo(33)"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).ControlCount=   15
      TabCaption(2)   =   "   Recargos   "
      TabPicture(2)   =   "SisCasaEmpeño02080304.frx":3218
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Label17(6)"
      Tab(2).Control(1)=   "Label17(5)"
      Tab(2).Control(2)=   "Label17(4)"
      Tab(2).Control(3)=   "Label17(3)"
      Tab(2).Control(4)=   "Label17(2)"
      Tab(2).Control(5)=   "Label17(1)"
      Tab(2).Control(6)=   "Label17(0)"
      Tab(2).Control(7)=   "Label2"
      Tab(2).Control(8)=   "Tipo(2)"
      Tab(2).Control(9)=   "Tipo(6)"
      Tab(2).Control(10)=   "Campo(28)"
      Tab(2).Control(11)=   "Tipo(5)"
      Tab(2).Control(12)=   "Campo(27)"
      Tab(2).Control(13)=   "Tipo(4)"
      Tab(2).Control(14)=   "Campo(26)"
      Tab(2).Control(15)=   "Tipo(3)"
      Tab(2).Control(16)=   "Campo(18)"
      Tab(2).Control(17)=   "Campo(14)"
      Tab(2).Control(18)=   "Tipo(1)"
      Tab(2).Control(19)=   "Campo(13)"
      Tab(2).Control(20)=   "Tipo(0)"
      Tab(2).Control(21)=   "Campo(11)"
      Tab(2).ControlCount=   22
      TabCaption(3)   =   "   Datos de Electrónicos   "
      TabPicture(3)   =   "SisCasaEmpeño02080304.frx":3234
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Label27"
      Tab(3).Control(1)=   "Label28(0)"
      Tab(3).Control(2)=   "Label28(1)"
      Tab(3).Control(3)=   "Label28(2)"
      Tab(3).Control(4)=   "Label28(3)"
      Tab(3).Control(5)=   "Label28(4)"
      Tab(3).Control(6)=   "Campo(34)"
      Tab(3).Control(7)=   "Campo(35)"
      Tab(3).Control(8)=   "Campo(36)"
      Tab(3).Control(9)=   "Campo(37)"
      Tab(3).Control(10)=   "Campo(38)"
      Tab(3).ControlCount=   11
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   44
         Left            =   9540
         TabIndex        =   32
         Top             =   5220
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   43
         Left            =   4440
         TabIndex        =   25
         Top             =   5940
         Width           =   1335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   42
         Left            =   4440
         TabIndex        =   24
         Top             =   5580
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   41
         Left            =   4440
         TabIndex        =   23
         Top             =   5220
         Width           =   1335
      End
      Begin VB.CommandButton CambioCapital 
         Height          =   315
         Left            =   8640
         Picture         =   "SisCasaEmpeño02080304.frx":3250
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         ToolTipText     =   "Cambios a Capital de Trabajo"
         Top             =   3060
         Width           =   375
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   40
         Left            =   4140
         TabIndex        =   2
         Top             =   900
         Width           =   7335
      End
      Begin VB.ComboBox SCFinal 
         Height          =   315
         Left            =   10800
         TabIndex        =   31
         Top             =   4860
         Width           =   795
      End
      Begin VB.ComboBox SCInicio 
         Height          =   315
         Left            =   9540
         TabIndex        =   30
         Top             =   4860
         Width           =   795
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   39
         Left            =   6660
         TabIndex        =   13
         Top             =   3060
         Width           =   1875
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   38
         Left            =   -73980
         TabIndex        =   60
         Top             =   2400
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   37
         Left            =   -73980
         TabIndex        =   59
         Top             =   2040
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   36
         Left            =   -73980
         TabIndex        =   58
         Top             =   1680
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   35
         Left            =   -73980
         TabIndex        =   57
         Top             =   1320
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   34
         Left            =   -73980
         TabIndex        =   56
         Top             =   960
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   33
         Left            =   -70020
         TabIndex        =   40
         Top             =   4140
         Width           =   1035
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   32
         Left            =   -70020
         TabIndex        =   39
         Top             =   3780
         Width           =   1035
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   31
         Left            =   -72780
         TabIndex        =   38
         Top             =   4500
         Width           =   1035
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   30
         Left            =   -72780
         TabIndex        =   37
         Top             =   4140
         Width           =   1035
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   29
         Left            =   -72780
         TabIndex        =   36
         Top             =   3780
         Width           =   1035
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   11
         Left            =   -72840
         TabIndex        =   42
         Top             =   900
         Width           =   795
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Index           =   0
         Left            =   -71940
         TabIndex        =   43
         Top             =   900
         Width           =   615
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   13
         Left            =   -72840
         TabIndex        =   44
         Top             =   1260
         Width           =   795
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Index           =   1
         Left            =   -71940
         TabIndex        =   45
         Top             =   1260
         Width           =   615
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   14
         Left            =   -72840
         TabIndex        =   46
         Top             =   1620
         Width           =   795
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   18
         Left            =   -72840
         TabIndex        =   48
         Top             =   1980
         Width           =   795
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Index           =   3
         Left            =   -71940
         TabIndex        =   49
         Top             =   1980
         Width           =   615
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   26
         Left            =   -72840
         TabIndex        =   50
         Top             =   2340
         Width           =   795
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Index           =   4
         Left            =   -71940
         TabIndex        =   51
         Top             =   2340
         Width           =   615
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   27
         Left            =   -72840
         TabIndex        =   52
         Top             =   2700
         Width           =   795
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Index           =   5
         Left            =   -71940
         TabIndex        =   53
         Top             =   2700
         Width           =   615
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   28
         Left            =   -72840
         TabIndex        =   54
         Top             =   3060
         Width           =   795
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Index           =   6
         Left            =   -71940
         TabIndex        =   55
         Top             =   3060
         Width           =   615
      End
      Begin VB.ComboBox Tipo 
         Height          =   315
         Index           =   2
         Left            =   -71940
         TabIndex        =   47
         Top             =   1620
         Width           =   615
      End
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Left            =   -66840
         Picture         =   "SisCasaEmpeño02080304.frx":355A
         Style           =   1  'Graphical
         TabIndex        =   35
         TabStop         =   0   'False
         ToolTipText     =   "Quitar Condiciones de Comisiones"
         Top             =   1740
         Width           =   795
      End
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Left            =   -66840
         Picture         =   "SisCasaEmpeño02080304.frx":3864
         Style           =   1  'Graphical
         TabIndex        =   34
         TabStop         =   0   'False
         ToolTipText     =   "Agregar Condiciones de Comisiones"
         Top             =   840
         Width           =   795
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   4140
         TabIndex        =   1
         Top             =   540
         Width           =   7335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   1380
         TabIndex        =   0
         Top             =   540
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   2
         Left            =   1380
         TabIndex        =   3
         Top             =   1260
         Width           =   10095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   3
         Left            =   1380
         TabIndex        =   4
         Top             =   1620
         Width           =   3855
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   4
         Left            =   6660
         TabIndex        =   5
         Top             =   1620
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   5
         Left            =   1380
         TabIndex        =   6
         Top             =   1980
         Width           =   3855
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   6
         Left            =   6660
         TabIndex        =   7
         Top             =   1980
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   7
         Left            =   1380
         TabIndex        =   8
         Top             =   2340
         Width           =   3855
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   8
         Left            =   6660
         TabIndex        =   9
         Top             =   2340
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   9
         Left            =   1380
         TabIndex        =   10
         Top             =   2700
         Width           =   3855
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   10
         Left            =   6660
         TabIndex        =   11
         Top             =   2700
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   12
         Left            =   1380
         TabIndex        =   12
         Top             =   3060
         Width           =   3855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   15
         Left            =   1380
         TabIndex        =   15
         Top             =   3420
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   16
         Left            =   1380
         TabIndex        =   16
         Top             =   3780
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   17
         Left            =   1380
         TabIndex        =   17
         Top             =   4140
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   19
         Left            =   4440
         TabIndex        =   18
         Top             =   3420
         Width           =   1335
      End
      Begin VB.ComboBox DiasFestivos 
         Height          =   315
         Left            =   9540
         TabIndex        =   28
         Top             =   4140
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   20
         Left            =   4440
         TabIndex        =   19
         Top             =   3780
         Width           =   1335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   21
         Left            =   9540
         TabIndex        =   26
         Top             =   3420
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   22
         Left            =   9540
         TabIndex        =   27
         Top             =   3780
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   23
         Left            =   4440
         TabIndex        =   21
         Top             =   4500
         Width           =   1335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   24
         Left            =   4440
         TabIndex        =   20
         Top             =   4140
         Width           =   1335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   25
         Left            =   4440
         TabIndex        =   22
         Top             =   4860
         Width           =   1335
      End
      Begin VB.ComboBox DTicket 
         Height          =   315
         Left            =   9540
         TabIndex        =   29
         Top             =   4500
         Width           =   2055
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "SisCasaEmpeño02080304.frx":3B6E
         Height          =   2175
         Left            =   -74820
         TabIndex        =   33
         Top             =   840
         Width           =   7875
         _ExtentX        =   13891
         _ExtentY        =   3836
         _Version        =   393216
         AllowUpdate     =   0   'False
         ColumnHeaders   =   -1  'True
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
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "NoTabla"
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
            DataField       =   "Categorias"
            Caption         =   "Categorías"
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
            DataField       =   "LIPesos"
            Caption         =   "Lim. Inf"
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
            DataField       =   "LSPesos"
            Caption         =   "Lim. Sup."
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
            DataField       =   "LIMeses"
            Caption         =   "Lim. Inf."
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
         BeginProperty Column05 
            DataField       =   "LSMeses"
            Caption         =   "Lim. Sup."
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
         BeginProperty Column06 
            DataField       =   "Interes"
            Caption         =   "% Comisión"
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
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            ScrollBars      =   2
            AllowRowSizing  =   0   'False
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   689.953
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   1530.142
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1275.024
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1319.811
            EndProperty
            BeginProperty Column04 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   764.787
            EndProperty
            BeginProperty Column05 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column06 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   915.024
            EndProperty
         EndProperty
      End
      Begin VB.Label Label41 
         Caption         =   "Mínimo PAGO FACIL TRADICIONAL:"
         Height          =   195
         Left            =   6780
         TabIndex        =   118
         Top             =   5280
         Width           =   2955
      End
      Begin VB.Label Label40 
         Caption         =   "$ Com Cheques Federación:"
         Height          =   195
         Left            =   2280
         TabIndex        =   117
         Top             =   6000
         Width           =   2295
      End
      Begin VB.Label Label39 
         Caption         =   "% Com Cheques Federación:"
         Height          =   195
         Left            =   2280
         TabIndex        =   116
         Top             =   5640
         Width           =   2295
      End
      Begin VB.Label Label38 
         Caption         =   "Mínimo Cheques Federación:"
         Height          =   195
         Left            =   2280
         TabIndex        =   115
         Top             =   5280
         Width           =   2295
      End
      Begin VB.Label Label37 
         Caption         =   "A:"
         Height          =   195
         Left            =   10560
         TabIndex        =   114
         Top             =   4920
         Width           =   495
      End
      Begin VB.Label Label36 
         Caption         =   "DE:"
         Height          =   195
         Left            =   9180
         TabIndex        =   113
         Top             =   4920
         Width           =   735
      End
      Begin VB.Label Label34 
         Caption         =   "Salidas de Cartera:"
         Height          =   195
         Left            =   6780
         TabIndex        =   112
         Top             =   4920
         Width           =   3075
      End
      Begin VB.Label Label30 
         Caption         =   "Capital Trabajo:"
         Height          =   195
         Left            =   5400
         TabIndex        =   111
         Top             =   3120
         Width           =   1935
      End
      Begin VB.Label Label28 
         Caption         =   "Línea 05:"
         Height          =   195
         Index           =   4
         Left            =   -74820
         TabIndex        =   109
         Top             =   2460
         Width           =   2115
      End
      Begin VB.Label Label28 
         Caption         =   "Línea 04:"
         Height          =   195
         Index           =   3
         Left            =   -74820
         TabIndex        =   108
         Top             =   2100
         Width           =   2115
      End
      Begin VB.Label Label28 
         Caption         =   "Línea 03:"
         Height          =   195
         Index           =   2
         Left            =   -74820
         TabIndex        =   107
         Top             =   1740
         Width           =   2115
      End
      Begin VB.Label Label28 
         Caption         =   "Línea 02:"
         Height          =   195
         Index           =   1
         Left            =   -74820
         TabIndex        =   106
         Top             =   1380
         Width           =   2115
      End
      Begin VB.Label Label28 
         Caption         =   "Línea 01:"
         Height          =   195
         Index           =   0
         Left            =   -74820
         TabIndex        =   105
         Top             =   1020
         Width           =   2115
      End
      Begin VB.Label Label27 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "TITULO DE TICKET DE ELECTRONICOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   -74820
         TabIndex        =   104
         Top             =   540
         Width           =   5655
      End
      Begin VB.Label Label17 
         Caption         =   "I.V.A. Interés:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   11
         Left            =   -71520
         TabIndex        =   103
         Top             =   4200
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "Interés Dividido:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   10
         Left            =   -71520
         TabIndex        =   102
         Top             =   3840
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "Custodia:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   9
         Left            =   -74220
         TabIndex        =   101
         Top             =   4560
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "Administración:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   8
         Left            =   -74220
         TabIndex        =   100
         Top             =   4200
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "Almacenaje:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   7
         Left            =   -74220
         TabIndex        =   99
         Top             =   3840
         Width           =   1935
      End
      Begin VB.Label Label1 
         Caption         =   "Separación de Comisiones:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   -74820
         TabIndex        =   98
         Top             =   3180
         Width           =   5055
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "R E C A R G O S"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   -74700
         TabIndex        =   97
         Top             =   540
         Width           =   3375
      End
      Begin VB.Label Label17 
         Caption         =   "De 1 a 14 Días:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   -74580
         TabIndex        =   96
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "15 Días"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   -74580
         TabIndex        =   95
         Top             =   1320
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "De 16 a 19 Días:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   -74580
         TabIndex        =   94
         Top             =   1680
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "De 20 a 24 Días:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   3
         Left            =   -74580
         TabIndex        =   93
         Top             =   2040
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "De 25 a 29 Días:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   4
         Left            =   -74580
         TabIndex        =   92
         Top             =   2400
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "De 30 a 44 Días:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   5
         Left            =   -74580
         TabIndex        =   91
         Top             =   2760
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "De 45 Días o más:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   6
         Left            =   -74580
         TabIndex        =   90
         Top             =   3120
         Width           =   1935
      End
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Tabla de Comisiones solo para Préstamos de PAGOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   -74820
         TabIndex        =   89
         Top             =   480
         Width           =   7875
      End
      Begin VB.Label Label22 
         Caption         =   "Nombre de la Sucursal:"
         Height          =   195
         Left            =   2280
         TabIndex        =   88
         Top             =   600
         Width           =   2055
      End
      Begin VB.Label Label19 
         Caption         =   "No. Sucursal:"
         Height          =   195
         Left            =   240
         TabIndex        =   87
         Top             =   600
         Width           =   1635
      End
      Begin VB.Label Label5 
         Caption         =   "Razón Social:"
         Height          =   195
         Left            =   180
         TabIndex        =   86
         Top             =   1320
         Width           =   2115
      End
      Begin VB.Label Label6 
         Caption         =   "Calle y Núm:"
         Height          =   195
         Left            =   180
         TabIndex        =   85
         Top             =   1680
         Width           =   2115
      End
      Begin VB.Label Label7 
         Caption         =   "Colonia:"
         Height          =   195
         Left            =   5400
         TabIndex        =   84
         Top             =   1680
         Width           =   2115
      End
      Begin VB.Label Label8 
         Caption         =   "Municipio:"
         Height          =   195
         Left            =   180
         TabIndex        =   83
         Top             =   2040
         Width           =   2115
      End
      Begin VB.Label Label9 
         Caption         =   "Código Postal:"
         Height          =   195
         Left            =   180
         TabIndex        =   82
         Top             =   2400
         Width           =   2115
      End
      Begin VB.Label Label11 
         Caption         =   "Estado:"
         Height          =   195
         Left            =   5400
         TabIndex        =   81
         Top             =   2040
         Width           =   2115
      End
      Begin VB.Label Label13 
         Caption         =   "Teléfono 1:"
         Height          =   195
         Left            =   180
         TabIndex        =   80
         Top             =   2760
         Width           =   2115
      End
      Begin VB.Label Label14 
         Caption         =   "Teléfono 2:"
         Height          =   195
         Left            =   5400
         TabIndex        =   79
         Top             =   2760
         Width           =   2115
      End
      Begin VB.Label Label15 
         Caption         =   "Fax:"
         Height          =   195
         Left            =   240
         TabIndex        =   78
         Top             =   3120
         Width           =   2115
      End
      Begin VB.Label Label4 
         Caption         =   "R.F.C.:"
         Height          =   195
         Left            =   5400
         TabIndex        =   77
         Top             =   2400
         Width           =   1455
      End
      Begin VB.Label Label10 
         Caption         =   "% Comisión:"
         Height          =   195
         Left            =   180
         TabIndex        =   76
         Top             =   3480
         Width           =   1815
      End
      Begin VB.Label Label12 
         Caption         =   "% I.V.A.:"
         Height          =   195
         Left            =   180
         TabIndex        =   75
         Top             =   3840
         Width           =   1515
      End
      Begin VB.Label Label16 
         Caption         =   "% de Avaluo:"
         Height          =   195
         Left            =   180
         TabIndex        =   74
         Top             =   4200
         Width           =   1395
      End
      Begin VB.Label Label20 
         Caption         =   "Fondo Fijo Moneda Nacional:"
         Height          =   195
         Left            =   2280
         TabIndex        =   73
         Top             =   3480
         Width           =   2715
      End
      Begin VB.Label Label21 
         Caption         =   "Tomar en Cuenta los Días Festivos:"
         Height          =   195
         Left            =   6780
         TabIndex        =   72
         Top             =   4200
         Width           =   2895
      End
      Begin VB.Label Label18 
         Caption         =   "Costo Reporte por Extravío:"
         Height          =   195
         Left            =   2280
         TabIndex        =   71
         Top             =   3840
         Width           =   2595
      End
      Begin VB.Label Label23 
         Caption         =   "Días de Comercialización:"
         Height          =   195
         Left            =   6780
         TabIndex        =   70
         Top             =   3480
         Width           =   2955
      End
      Begin VB.Label Label24 
         Caption         =   "Días para Adjudicar:"
         Height          =   195
         Left            =   6780
         TabIndex        =   69
         Top             =   3840
         Width           =   3015
      End
      Begin VB.Label Label25 
         Caption         =   "Pesos"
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
         Height          =   195
         Left            =   5880
         TabIndex        =   68
         Top             =   3480
         Width           =   795
      End
      Begin VB.Label Label26 
         Caption         =   "Pesos"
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
         Height          =   195
         Left            =   5880
         TabIndex        =   67
         Top             =   3840
         Width           =   795
      End
      Begin VB.Label Label31 
         Caption         =   "Comisión Tarjeta de Crédito:"
         Height          =   195
         Left            =   2280
         TabIndex        =   66
         Top             =   4560
         Width           =   2295
      End
      Begin VB.Label Label32 
         Caption         =   "Fondo Fijo de Dólares:"
         Height          =   195
         Left            =   2280
         TabIndex        =   65
         Top             =   4200
         Width           =   2595
      End
      Begin VB.Label Label35 
         Caption         =   "Dólares"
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
         Height          =   195
         Left            =   5880
         TabIndex        =   64
         Top             =   4200
         Width           =   795
      End
      Begin VB.Label Label3 
         Caption         =   "Comisión Tarjeta de Débito:"
         Height          =   195
         Left            =   2280
         TabIndex        =   63
         Top             =   4920
         Width           =   2295
      End
      Begin VB.Label TTicket 
         Caption         =   "Tamaño de Ticket:"
         Height          =   195
         Left            =   6780
         TabIndex        =   62
         Top             =   4560
         Width           =   3075
      End
   End
   Begin VB.Label Label29 
      Caption         =   "Teléfono 2:"
      Height          =   195
      Left            =   5520
      TabIndex        =   110
      Top             =   3660
      Width           =   2115
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBCatalogosConfiguracionParametros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCatalogosParametrosSistema
'   ARCHIVO     : SisCasaEmpeño02080304.frm
'   FUNCION     : OPCIONES: BOLETAS: CATALOGOS: CONFIGURACION DE PARAMETROS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 21-FEB-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim SwGraba As Integer
Dim VC(7) As Integer
Dim Consecutivo As Long
Dim VClave As String
Dim VCapitalTrabajo As Double
Private Sub Inicializa()
    '----- Inicializa los campos de captura en blancos
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = ""
    Campo(3).Text = ""
    Campo(4).Text = ""
    Campo(5).Text = ""
    Campo(6).Text = ""
    Campo(7).Text = ""
    Campo(8).Text = ""
    Campo(9).Text = ""
    Campo(10).Text = ""
    Campo(11).Text = ""
    Campo(12).Text = ""
    Campo(13).Text = ""
    Campo(14).Text = ""
    Campo(15).Text = ""
    Campo(16).Text = ""
    Campo(17).Text = ""
    Campo(18).Text = ""
    Campo(19).Text = ""
    Campo(20).Text = ""
    Campo(21).Text = ""
    Campo(22).Text = ""
    Campo(23).Text = ""
    Campo(24).Text = ""
    Campo(25).Text = ""
    Campo(26).Text = ""
    Campo(27).Text = ""
    Campo(28).Text = ""
    Campo(29).Text = ""
    Campo(30).Text = ""
    Campo(31).Text = ""
    Campo(32).Text = ""
    Campo(33).Text = ""
    Campo(34).Text = ""
    Campo(35).Text = ""
    Campo(36).Text = ""
    Campo(37).Text = ""
    Campo(38).Text = ""
    Campo(39).Text = ""
    Campo(40).Text = ""
    Campo(41).Text = ""
    Campo(42).Text = ""
    Campo(43).Text = ""
    Campo(44).Text = ""
    DiasFestivos.ListIndex = 0
    DTicket.ListIndex = 0
    SCInicio.ListIndex = 0
    SCFinal.ListIndex = 0
    Tipo(0).ListIndex = 0
    Tipo(1).ListIndex = 0
    Tipo(2).ListIndex = 0
    Tipo(3).ListIndex = 0
    Tipo(4).ListIndex = 0
    Tipo(5).ListIndex = 0
    Tipo(6).ListIndex = 0
    '----- Refresco Datos del Grid
    SBUFFER.Execute ("DELETE FROM CatalogoSucursalesTablaBUFFER")
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM CatalogoSucursalesTablaBUFFER ORDER BY NoTabla"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub Agregar_Click()
    '----- Agregar Rangos a Tabla de Intereses por Categoría
    Categoria01PASO = 0: Categoria02PASO = 0: Categoria03PASO = 0: Categoria04PASO = 0: Categoria05PASO = 0: Categoria06PASO = 0: Categoria07PASO = 0
    LIP = 0: LSP = 0: LIM = 0: LSM = 0: InteresPASO = 0
    MBCapturaRangos.Show 1
    '----- Valido Captura
    If InteresPASO <> 0 Then
       '----- Sumo uno al Consecutivo de Rangos
       Consecutivo = DameNumeroTablaSiguiente()
       '----- Realizo Query de Inserción
       Sql = "INSERT INTO CatalogoSucursalesTablaBUFFER(NoTabla, Categorias, LIPesos, LSPesos, LIMeses, LSMeses, Interes) " & _
             "VALUES (" & Consecutivo & ", '" & DameCategoria(Categoria01PASO, Categoria02PASO, Categoria03PASO, Categoria04PASO, Categoria05PASO, Categoria06PASO, Categoria07PASO) & "', " & LIP & ", " & LSP & ", " & LIM & ", " & LSM & ", " & InteresPASO & ")"
       SBUFFER.Execute (Sql)
       '----- Refresco Detalle de Pólizas
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM CatalogoSucursalesTablaBUFFER ORDER BY NoTabla"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro insertado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoTabla = " & Consecutivo
    End If
    Agregar.SetFocus
End Sub
Private Sub CambioCapital_Click()
    '----- Cambio de Capital de Trabajo
    MBCatalogosCapitalTrabajo.Show 1
    DoEvents
    '----- Actualizo Capital de Trabajo
    VCapitalTrabajo = DameCapitalTrabajoREAL(NoSucursalGLOBAL)
    Campo(39).Text = Format(VCapitalTrabajo, "$###,###,##0.00")
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 19 Or Index = 20 Or Index = 24 Or Index = 39 Or Index = 41 Or Index = 43 Or Index = 44 Then
       Campo(Index).Text = Format(Campo(Index).Text, "#########0.00")
    End If
    If Index = 11 Or Index = 13 Or Index = 14 Or Index = 18 Or Index = 26 Or Index = 27 Or Index = 28 Then
       Campo(Index).Text = Format(Campo(Index).Text, "##0.00")
    End If
    If Index = 29 Or Index = 30 Or Index = 31 Or Index = 32 Or Index = 33 Or Index = 42 Then
       Campo(Index).Text = Format(Campo(Index).Text, "##0.00")
    End If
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
       If Index = 44 Then
          DatosSucursal.SetFocus
          Exit Sub
       Else
          Sendkeys "{Tab}"
       End If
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
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 12 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 13 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 14 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 15 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 16 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 17 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 18 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 19 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 20 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 21 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 22 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 23 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 24 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 25 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 26 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 27 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 28 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 29 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 30 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 31 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 32 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 33 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 34 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 35 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 36 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 37 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 38 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 39 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 40 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 41 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 42 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 43 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 44 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index = 19 Or Index = 20 Or Index = 24 Or Index = 39 Or Index = 41 Or Index = 43 Or Index = 44 Then
       Campo(Index).Text = Format(Campo(Index).Text, "$###,###,##0.00")
    End If
    If Index = 11 Or Index = 13 Or Index = 14 Or Index = 18 Or Index = 26 Or Index = 27 Or Index = 28 Then
       Campo(Index).Text = Format(Campo(Index).Text, "##0.00")
    End If
    If Index = 29 Or Index = 30 Or Index = 31 Or Index = 32 Or Index = 33 Or Index = 42 Then
       Campo(Index).Text = Format(Campo(Index).Text, "##0.00")
    End If
    If Index = 33 Then
       DatosSucursal.SetFocus
    End If
    If Index = 38 Then
       DatosSucursal.SetFocus
    End If
End Sub
Private Sub DataGrid1_DblClick()
    If Datavacio(Data1.Recordset, "") = False Then
       HazCambioCantidad
    End If
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
    If Datavacio(Data1.Recordset, "") = True Then
       Agregar.SetFocus
    End If
End Sub
Private Sub DataGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       If Datavacio(Data1.Recordset, "") = False Then
          HazCambioCantidad
       End If
    End If
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub DatosSucursal_Click(PreviousTab As Integer)
    If DatosSucursal.Tab = 0 Then
       DiasFestivos.SelStart = 0
       DiasFestivos.SelLength = 0
       DTicket.SelStart = 0
       DTicket.SelLength = 0
       SCInicio.SelStart = 0
       SCInicio.SelLength = 0
       SCFinal.SelStart = 0
       SCFinal.SelLength = 0
    End If
    If DatosSucursal.Tab = 2 Then
       Tipo(0).SelStart = 0
       Tipo(0).SelLength = 0
       Tipo(1).SelStart = 0
       Tipo(1).SelLength = 0
       Tipo(2).SelStart = 0
       Tipo(2).SelLength = 0
       Tipo(3).SelStart = 0
       Tipo(3).SelLength = 0
       Tipo(4).SelStart = 0
       Tipo(4).SelLength = 0
       Tipo(5).SelStart = 0
       Tipo(5).SelLength = 0
       Tipo(6).SelStart = 0
       Tipo(6).SelLength = 0
    End If
End Sub
Private Sub DatosSucursal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If DatosSucursal.Tab = 0 Then
          Campo(0).SetFocus
       End If
       If DatosSucursal.Tab = 1 Then
          Agregar.SetFocus
       End If
       If DatosSucursal.Tab = 2 Then
          Campo(11).SetFocus
       End If
       If DatosSucursal.Tab = 3 Then
          Campo(34).SetFocus
       End If
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub DiasFestivos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub DiasFestivos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub DTicket_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub DTicket_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    SwGraba = 3
    '----- Inicializo Combo de Días Festivos
    DiasFestivos.AddItem "NO"
    DiasFestivos.AddItem "SI"
    DiasFestivos.ListIndex = 0
    '----- Inicializo Tamaño de Ticket
    DTicket.AddItem "CORTO"
    DTicket.AddItem "LARGO"
    DTicket.ListIndex = 0
    '----- Inicializo Salidas de Cartera INICIO
    SCInicio.AddItem "DOM"
    SCInicio.AddItem "LUN"
    SCInicio.AddItem "MAR"
    SCInicio.AddItem "MIE"
    SCInicio.AddItem "JUE"
    SCInicio.AddItem "VIE"
    SCInicio.AddItem "SAB"
    SCInicio.ListIndex = 0
    '----- Inicializo Salidas de Cartera FINAL
    SCFinal.AddItem "DOM"
    SCFinal.AddItem "LUN"
    SCFinal.AddItem "MAR"
    SCFinal.AddItem "MIE"
    SCFinal.AddItem "JUE"
    SCFinal.AddItem "VIE"
    SCFinal.AddItem "SAB"
    SCFinal.ListIndex = 0
    '----- Determino Tipos de Recargos
    Tipo(0).AddItem "D"
    Tipo(0).AddItem "T"
    Tipo(0).ListIndex = 0
    Tipo(1).AddItem "D"
    Tipo(1).AddItem "T"
    Tipo(1).ListIndex = 0
    Tipo(2).AddItem "D"
    Tipo(2).AddItem "T"
    Tipo(2).ListIndex = 0
    Tipo(3).AddItem "D"
    Tipo(3).AddItem "T"
    Tipo(3).ListIndex = 0
    Tipo(4).AddItem "D"
    Tipo(4).AddItem "T"
    Tipo(4).ListIndex = 0
    Tipo(5).AddItem "D"
    Tipo(5).AddItem "T"
    Tipo(5).ListIndex = 0
    Tipo(6).AddItem "D"
    Tipo(6).AddItem "T"
    Tipo(6).ListIndex = 0
    '----- Selecciono Datos de la Sucursal
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    '----- Cargo Parámetros del Sistema
    If Datavacio(D1, "") = False Then
       Campo(0).Text = IIf(IsNull(D1!NoSucursal), 0, D1!NoSucursal)
       Campo(1).Text = IIf(IsNull(D1!Sucursal), "", Trim(D1!Sucursal))
       Campo(2).Text = IIf(IsNull(D1!RazonSocial), "", Trim(D1!RazonSocial))
       Campo(3).Text = IIf(IsNull(D1!Calle), "", Trim(D1!Calle))
       Campo(4).Text = IIf(IsNull(D1!Colonia), "", Trim(D1!Colonia))
       Campo(5).Text = IIf(IsNull(D1!Municipio), "", Trim(D1!Municipio))
       Campo(6).Text = IIf(IsNull(D1!Estado), "", Trim(D1!Estado))
       Campo(7).Text = IIf(IsNull(D1!CodigoPostal), "", Trim(D1!CodigoPostal))
       Campo(8).Text = IIf(IsNull(D1!RFC), "", Trim(D1!RFC))
       Campo(9).Text = IIf(IsNull(D1!Telefono01), "", Trim(D1!Telefono01))
       Campo(10).Text = IIf(IsNull(D1!Telefono02), "", Trim(D1!Telefono02))
       Campo(12).Text = IIf(IsNull(D1!Fax), "", Trim(D1!Fax))
       Campo(15).Text = IIf(IsNull(D1!Interes), 0, D1!Interes)
       Campo(16).Text = IIf(IsNull(D1!Iva), 0, D1!Iva)
       Campo(17).Text = IIf(IsNull(D1!Avaluo), 0, D1!Avaluo)
       Campo(19).Text = IIf(IsNull(D1!SaldoInicialCaja), "$0.00", Format(D1!SaldoInicialCaja, "$###,##0.00"))
       Campo(20).Text = IIf(IsNull(D1!CostoReporte), "$0.00", Format(D1!CostoReporte, "$##,##0.00"))
       Campo(21).Text = IIf(IsNull(D1!DiasComercializacion), 0, D1!DiasComercializacion)
       Campo(22).Text = IIf(IsNull(D1!DiasEnajenar), 0, D1!DiasEnajenar)
       Campo(23).Text = IIf(IsNull(D1!ComisionVoucher), 0, D1!ComisionVoucher)
       Campo(24).Text = IIf(IsNull(D1!FondoFijoDolares), "$0.00", Format(D1!FondoFijoDolares, "$###,##0.00"))
       Campo(25).Text = IIf(IsNull(D1!ComisionDebito), 0, D1!ComisionDebito)
       Campo(11).Text = IIf(IsNull(D1!Recargos01), "0.00", Format(D1!Recargos01, "##0.00"))
       Campo(13).Text = IIf(IsNull(D1!Recargos02), "0.00", Format(D1!Recargos02, "##0.00"))
       Campo(14).Text = IIf(IsNull(D1!Recargos03), "0.00", Format(D1!Recargos03, "##0.00"))
       Campo(18).Text = IIf(IsNull(D1!Recargos04), "0.00", Format(D1!Recargos04, "##0.00"))
       Campo(26).Text = IIf(IsNull(D1!Recargos05), "0.00", Format(D1!Recargos05, "##0.00"))
       Campo(27).Text = IIf(IsNull(D1!Recargos06), "0.00", Format(D1!Recargos06, "##0.00"))
       Campo(28).Text = IIf(IsNull(D1!Recargos07), "0.00", Format(D1!Recargos07, "##0.00"))
       Campo(29).Text = IIf(IsNull(D1!Almacenaje), "0.00", Format(D1!Almacenaje, "##0.00"))
       Campo(30).Text = IIf(IsNull(D1!Administracion), "0.00", Format(D1!Administracion, "##0.00"))
       Campo(31).Text = IIf(IsNull(D1!Custodia), "0.00", Format(D1!Custodia, "##0.00"))
       Campo(32).Text = IIf(IsNull(D1!InteresDividido), "0.00", Format(D1!InteresDividido, "##0.00"))
       Campo(33).Text = IIf(IsNull(D1!IvaInteres), "0.00", Format(D1!IvaInteres, "##0.00"))
       Campo(34).Text = IIf(IsNull(D1!LTE01), "", Trim(D1!LTE01))
       Campo(35).Text = IIf(IsNull(D1!LTE02), "", Trim(D1!LTE02))
       Campo(36).Text = IIf(IsNull(D1!LTE03), "", Trim(D1!LTE03))
       Campo(37).Text = IIf(IsNull(D1!LTE04), "", Trim(D1!LTE04))
       Campo(38).Text = IIf(IsNull(D1!LTE05), "", Trim(D1!LTE05))
       Campo(39).Text = IIf(IsNull(D1!CapitalTrabajo), "$0.00", Format(D1!CapitalTrabajo, "$###,###,##0.00"))
       Campo(40).Text = IIf(IsNull(D1!SucursalAdicional), "", Trim(D1!SucursalAdicional))
       Campo(41).Text = IIf(IsNull(D1!MinimoCheque), "$0.00", Format(D1!MinimoCheque, "$###,###,##0.00"))
       Campo(42).Text = IIf(IsNull(D1!PorcentajeCheque), "0.00", Format(D1!PorcentajeCheque, "##0.00"))
       Campo(43).Text = IIf(IsNull(D1!ComisionCheque), "$0.00", Format(D1!ComisionCheque, "$###,###,##0.00"))
       Campo(44).Text = IIf(IsNull(D1!MinimoPagoFacil), "$0.00", Format(D1!MinimoPagoFacil, "$###,###,##0.00"))
       Tipo(0).Text = IIf(IsNull(D1!TipoRecargo01), "D", Trim(D1!TipoRecargo01))
       Tipo(1).Text = IIf(IsNull(D1!TipoRecargo02), "D", Trim(D1!TipoRecargo02))
       Tipo(2).Text = IIf(IsNull(D1!TipoRecargo03), "D", Trim(D1!TipoRecargo03))
       Tipo(3).Text = IIf(IsNull(D1!TipoRecargo04), "D", Trim(D1!TipoRecargo04))
       Tipo(4).Text = IIf(IsNull(D1!TipoRecargo05), "D", Trim(D1!TipoRecargo05))
       Tipo(5).Text = IIf(IsNull(D1!TipoRecargo06), "D", Trim(D1!TipoRecargo06))
       Tipo(6).Text = IIf(IsNull(D1!TipoRecargo07), "D", Trim(D1!TipoRecargo07))
       DiasFestivos.Text = IIf(IsNull(D1!TomarFestivos), "NO", Trim(D1!TomarFestivos))
       DTicket.Text = IIf(IsNull(D1!Ticket), "CORTO", Trim(D1!Ticket))
       SCInicio.Text = IIf(IsNull(D1!SCInicio), "DOM", Trim(D1!SCInicio))
       SCFinal.Text = IIf(IsNull(D1!SCFinal), "DOM", Trim(D1!SCFinal))
       '----- Valido Administrador
       If UsuarioGLOBAL = "ADMINISTRADOR" Then
          Campo(0).Enabled = True
       Else
          Campo(0).Enabled = False
       End If
       '----- Cargo Tabla de Intereses por Categoría y Rangos
       CargoTablaIntereses Val(Campo(0).Text)
    Else
       Inicializa
    End If
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 4
    Campo(1).MaxLength = 30
    Campo(2).MaxLength = 120
    Campo(3).MaxLength = 60
    Campo(4).MaxLength = 30
    Campo(5).MaxLength = 30
    Campo(6).MaxLength = 30
    Campo(7).MaxLength = 6
    Campo(8).MaxLength = 15
    Campo(9).MaxLength = 20
    Campo(10).MaxLength = 20
    Campo(11).MaxLength = 6
    Campo(12).MaxLength = 20
    Campo(13).MaxLength = 6
    Campo(14).MaxLength = 6
    Campo(15).MaxLength = 6
    Campo(16).MaxLength = 6
    Campo(17).MaxLength = 6
    Campo(18).MaxLength = 6
    Campo(19).MaxLength = 12
    Campo(20).MaxLength = 12
    Campo(21).MaxLength = 3
    Campo(22).MaxLength = 3
    Campo(23).MaxLength = 6
    Campo(24).MaxLength = 12
    Campo(25).MaxLength = 6
    Campo(26).MaxLength = 6
    Campo(27).MaxLength = 6
    Campo(28).MaxLength = 6
    Campo(29).MaxLength = 6
    Campo(30).MaxLength = 6
    Campo(31).MaxLength = 6
    Campo(32).MaxLength = 6
    Campo(33).MaxLength = 6
    Campo(34).MaxLength = 30
    Campo(35).MaxLength = 30
    Campo(36).MaxLength = 30
    Campo(37).MaxLength = 30
    Campo(38).MaxLength = 30
    Campo(39).MaxLength = 50
    Campo(40).MaxLength = 30
    Campo(41).MaxLength = 15
    Campo(42).MaxLength = 6
    Campo(43).MaxLength = 15
    Campo(44).MaxLength = 15
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Valido Comisiones
    If Val(Campo(15).Text) <> Val(Campo(29).Text) + Val(Campo(30).Text) + Val(Campo(31).Text) + Val(Campo(32).Text) + Val(Campo(33).Text) Then
       Mensaje "La Suma del Desglose de las Comisiones es DIFERENTE"
       Campo(15).SetFocus
       Exit Sub
    End If
    '----- Validaciones para altas y cambios
    If SwGraba = 3 Then
       '----- Valido Número de la Sucursal
       If Val(Campo(0).Text) = 0 Then
          MensajeError "Debe de existir el Número de la Sucursal"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido Nombre de la Sucursal
       If Vacio(Campo(1).Text) = "S" Then
          MensajeError "Debe de existir el Nombre de la Sucursal"
          Campo(1).SetFocus
          Exit Sub
       End If
       '----- Valido Razón Social
       If Vacio(Campo(2).Text) = "S" Then
          MensajeError "Debe de existir la Razón Social"
          Campo(2).SetFocus
          Exit Sub
       End If
       '----- Valido Procentaje de Interes
       If Val(Campo(15).Text) = 0 Then
          MensajeError "El Porcentaje de Interes debe ser Mayor de CERO"
          Campo(15).SetFocus
          Exit Sub
       End If
       '----- Valido Porcentaje de I.V.A.
       If Val(Campo(16).Text) = 0 Then
          MensajeError "El Porcentaje de I.V.A. debe ser Mayor de CERO"
          Campo(16).SetFocus
          Exit Sub
       End If
       '----- Valido Porcentaje de Avaluo
       If Val(Campo(17).Text) = 0 Then
          MensajeError "El Porcentaje de Avaluo debe ser Mayor de CERO"
          Campo(17).SetFocus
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
       Campo(12).Text = IIf(Vacio(Campo(12).Text) = "S", " ", Campo(12).Text)
       Campo(34).Text = IIf(Vacio(Campo(34).Text) = "S", " ", Campo(34).Text)
       Campo(35).Text = IIf(Vacio(Campo(35).Text) = "S", " ", Campo(35).Text)
       Campo(36).Text = IIf(Vacio(Campo(36).Text) = "S", " ", Campo(36).Text)
       Campo(37).Text = IIf(Vacio(Campo(37).Text) = "S", " ", Campo(37).Text)
       Campo(38).Text = IIf(Vacio(Campo(38).Text) = "S", " ", Campo(38).Text)
       Campo(40).Text = IIf(Vacio(Campo(40).Text) = "S", " ", Campo(40).Text)
    End If
    '----- Ejecuta Alta o Cambio
    If Siono("Están los Datos Correctos ? ") = True Then
       '----- Actualizo Datos de Sucursales
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          '----- Inserto Parámetros del Sistema por Primera Vez
          Sql = "INSERT INTO SICAECatalogoSucursales(SysKey, NoSucursal, Sucursal, RazonSocial, Calle, Colonia, Municipio, Estado, CodigoPostal, RFC, Telefono01, Telefono02, Fax, Interes, IVA, Avaluo, SaldoInicialCaja, TomarFestivos, CostoReporte, DiasComercializacion, DiasEnajenar, FechaAlta, FechaUM, NoUsuarioUM, ComisionVoucher, FondoFijoDolares, ComisionDebito, Ticket, " & _
                "Recargos01, Recargos02, Recargos03, Recargos04, Recargos05, Recargos06, Recargos07, TipoRecargo01, TipoRecargo02, TipoRecargo03, TipoRecargo04, TipoRecargo05, TipoRecargo06, TipoRecargo07, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, LTE01, LTE02, LTE03, LTE04, LTE05, CapitalTrabajo, SCInicio, SCFinal, SucursalAdicional, MinimoCheque, PorcentajeCheque, ComisionCheque, MinimoPagoFacil)" & _
                "VALUES(1, " & Val(Campo(0).Text) & ", '" & Campo(1).Text & "', '" & Campo(2).Text & "', '" & Campo(3).Text & "', '" & Campo(4).Text & "', '" & Campo(5).Text & "', '" & Campo(6).Text & "', '" & Campo(7).Text & "', '" & Campo(8).Text & "', '" & Campo(9).Text & "', '" & Campo(10).Text & "', '" & Campo(12).Text & "', " & Val(Campo(15).Text) & ", " & Val(Campo(16).Text) & ", " & _
                Val(Campo(17).Text) & ", " & Val(StripString(Campo(19).Text)) & ", '" & Trim(DiasFestivos.Text) & "', " & Val(StripString(Campo(20).Text)) & ", " & Val(Campo(21).Text) & ", " & Val(Campo(22).Text) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & NoUsuarioGLOBAL & ", " & Val(Campo(23).Text) & ", " & Val(StripString(Campo(24).Text)) & ", " & _
                Val(Campo(25).Text) & ", '" & Trim(DTicket.Text) & "', " & Val(Campo(11).Text) & ", " & Val(Campo(13).Text) & ", " & Val(Campo(14).Text) & ", " & Val(Campo(18).Text) & ", " & Val(Campo(26).Text) & ", " & Val(Campo(27).Text) & ", " & Val(Campo(28).Text) & ", '" & Trim(Tipo(0).Text) & "', '" & Trim(Tipo(1).Text) & "', '" & Trim(Tipo(2).Text) & "', '" & Trim(Tipo(3).Text) & "', '" & _
                Trim(Tipo(4).Text) & "', '" & Trim(Tipo(5).Text) & "', '" & Trim(Tipo(6).Text) & "', " & Val(Campo(29).Text) & ", " & Val(Campo(30).Text) & ", " & Val(Campo(31).Text) & ", " & Val(Campo(32).Text) & ", " & Val(Campo(33).Text) & ", '" & Campo(34).Text & "', '" & Campo(35).Text & "', '" & Campo(36).Text & "', '" & Campo(37).Text & "', '" & Campo(38).Text & "', " & _
                Val(Format(Campo(39).Text, "0000000000000.00")) & ", '" & SCInicio.Text & "', '" & SCFinal.Text & "', '" & Campo(40).Text & "', " & Val(Format(Campo(41).Text, "0000000000000.00")) & ", " & Val(Campo(42).Text) & ", " & Val(Format(Campo(43).Text, "0000000000000.00")) & ", " & Val(Format(Campo(44).Text, "0000000000000.00")) & ")"
          SCONEXION.Execute (Sql)
       Else
          '----- Actualizo Parámetros del Sistema
          Sql = "UPDATE SICAECatalogoSucursales SET Sucursal = '" & Campo(1).Text & "', FechaUM = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                   "RazonSocial = '" & Campo(2).Text & "', Calle = '" & Campo(3).Text & "', Colonia = '" & Campo(4).Text & "', " & _
                                                   "Municipio = '" & Campo(5).Text & "', Estado = '" & Campo(6).Text & "', CodigoPostal = '" & Campo(7).Text & "', " & _
                                                   "RFC = '" & Campo(8).Text & "', Telefono01 = '" & Campo(9).Text & "', Telefono02 = '" & Campo(10).Text & "', " & _
                                                   "Fax = '" & Campo(12).Text & "', Interes = " & Val(Campo(15).Text) & ", IVA = " & Val(Campo(16).Text) & ", " & _
                                                   "Avaluo = " & Val(Campo(17).Text) & ", SaldoInicialCaja = " & Val(StripString(Campo(19).Text)) & ", " & _
                                                   "CostoReporte = " & Val(StripString(Campo(20).Text)) & ", DiasComercializacion = " & Val(Campo(21).Text) & ", " & _
                                                   "DiasEnajenar = " & Val(Campo(22).Text) & ", ComisionVoucher = " & Val(Campo(23).Text) & ", TomarFestivos = '" & Trim(DiasFestivos.Text) & "', " & _
                                                   "NoUsuarioUM = " & NoUsuarioGLOBAL & ", FondoFijoDolares = " & Val(StripString(Campo(24).Text)) & ", " & _
                                                   "ComisionDebito = " & Val(Campo(25).Text) & ", Ticket = '" & Trim(DTicket.Text) & "', SucursalAdicional = '" & Campo(40).Text & "', " & _
                                                   "Recargos01 = " & Val(Campo(11).Text) & ", Recargos02 = " & Val(Campo(13).Text) & ", Recargos03 = " & Val(Campo(14).Text) & ", " & _
                                                   "Recargos04 = " & Val(Campo(18).Text) & ", Recargos05 = " & Val(Campo(26).Text) & ", Recargos06 = " & Val(Campo(27).Text) & ", " & _
                                                   "Recargos07 = " & Val(Campo(28).Text) & ", TipoRecargo01 = '" & Trim(Tipo(0).Text) & "', TipoRecargo02 = '" & Trim(Tipo(1).Text) & "', " & _
                                                   "TipoRecargo03 = '" & Trim(Tipo(2).Text) & "', TipoRecargo04 = '" & Trim(Tipo(3).Text) & "', TipoRecargo05 = '" & Trim(Tipo(4).Text) & "', " & _
                                                   "TipoRecargo06 = '" & Trim(Tipo(5).Text) & "', TipoRecargo07 = '" & Trim(Tipo(6).Text) & "', Almacenaje = " & Val(Campo(29).Text) & ",  " & _
                                                   "Administracion = " & Val(Campo(30).Text) & ", Custodia = " & Val(Campo(31).Text) & ", InteresDividido = " & Val(Campo(32).Text) & ", IvaInteres = " & Val(Campo(33).Text) & ", " & _
                                                   "LTE01 = '" & Campo(34).Text & "', LTE02 = '" & Campo(35).Text & "', LTE03 = '" & Campo(36).Text & "', LTE04 = '" & Campo(37).Text & "', LTE05 = '" & Campo(38).Text & "', " & _
                                                   "CapitalTrabajo = " & Val(Format(Campo(39).Text, "00000000000000.00")) & ", SCInicio = '" & SCInicio.Text & "', SCFinal = '" & SCFinal.Text & "', " & _
                                                   "MinimoCheque = " & Val(Format(Campo(41).Text, "00000000000000.00")) & ", PorcentajeCheque = " & Val(Campo(42).Text) & ", ComisionCheque = " & Val(Format(Campo(43).Text, "0000000000000.00")) & ", " & _
                                                   "MinimoPagoFacil = " & Val(Format(Campo(44).Text, "0000000000000.00")) & " " & _
                                                   "WHERE SysKey = 1"
          SCONEXION.Execute (Sql)
       End If
       '----- Grabo Tabla de Intereses
       GraboTablaIntereses Val(Campo(0).Text)
       '----- Verifico si existe la Tabla de Intereses de Sucursales
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoSucursalesTabla"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          '----- Inserto Tabla de Intereses para Pagos
          Sql = "INSERT INTO SICAECatalogoSucursalesTabla(SysKey, NoSucursal, NoTabla, NoCategoria01, NoCategoria02, NoCategoria03, NoCategoria04, NoCategoria05, NoCategoria06, NoCategoria07, LimiteInferiorPesos, LimiteSuperiorPesos, LimiteInferiorMeses, LimiteSuperiorMeses, Interes) " & _
                "VALUES(1, " & Val(Campo(0).Text) & ", 1, 1, 1, 1, 0, 1, 1, 1, 1, 250000, 1, 3, 20)"
          SCONEXION.Execute (Sql)
          Sql = "INSERT INTO SICAECatalogoSucursalesTabla(SysKey, NoSucursal, NoTabla, NoCategoria01, NoCategoria02, NoCategoria03, NoCategoria04, NoCategoria05, NoCategoria06, NoCategoria07, LimiteInferiorPesos, LimiteSuperiorPesos, LimiteInferiorMeses, LimiteSuperiorMeses, Interes) " & _
                "VALUES(1, " & Val(Campo(0).Text) & ", 2, 1, 1, 1, 0, 1, 1, 1, 1, 250000, 4, 6, 16)"
          SCONEXION.Execute (Sql)
          Sql = "INSERT INTO SICAECatalogoSucursalesTabla(SysKey, NoSucursal, NoTabla, NoCategoria01, NoCategoria02, NoCategoria03, NoCategoria04, NoCategoria05, NoCategoria06, NoCategoria07, LimiteInferiorPesos, LimiteSuperiorPesos, LimiteInferiorMeses, LimiteSuperiorMeses, Interes) " & _
                "VALUES(1, " & Val(Campo(0).Text) & ", 3, 1, 1, 1, 0, 1, 1, 1, 1, 250000, 7, 12, 14)"
          SCONEXION.Execute (Sql)
          Sql = "INSERT INTO SICAECatalogoSucursalesTabla(SysKey, NoSucursal, NoTabla, NoCategoria01, NoCategoria02, NoCategoria03, NoCategoria04, NoCategoria05, NoCategoria06, NoCategoria07, LimiteInferiorPesos, LimiteSuperiorPesos, LimiteInferiorMeses, LimiteSuperiorMeses, Interes) " & _
                "VALUES(1, " & Val(Campo(0).Text) & ", 4, 0, 0, 0, 1, 0, 0, 0, 1, 800000, 1, 12, 8)"
          SCONEXION.Execute (Sql)
       End If
       '----- Actualizo Datos de Ticket
       ObtengoParametros
       '----- Despliego Sucursal
       MBMenuPrincipal.Caption = "    SICAE - Sistema de Casas de Empeño  - 4.02.21 -   Sucursal   " & NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL + " [" + Format(NoSucursalGLOBAL, "00") + "]     Fecha de Cierre: " & Format(DameFechaUltimoCierre(NoSucursalGLOBAL), "dd-mmm-yyyy")
       '----- Genero Clave Dinámica en base a Sucursal Capturada
       ClaveDinamicaGLOBAL = ClaveDinamica(Format(FechaSISTEMA, "yyyymmdd"), Format(Val(Campo(0).Text), "000"))
       SwGraba = 0
    End If
    Unload Me
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub Quitar_Click()
    '----- Quitar Rango Seleccionado
    If Datavacio(Data1.Recordset, "") = False Then
       If Siono("Categorías: " & Data1.Recordset!Categorias & Salto & "Interes: " & Data1.Recordset!Interes & Salto & Salto & "Desea Eliminar este Rango ?") = True Then
          '----- Elimino Registro
          Data1.Recordset.Delete adAffectCurrent
          '----- Refresco Grid de Detalle de Pólizas
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM CatalogoSucursalesTablaBUFFER ORDER BY NoTabla"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D1
       End If
    End If
    DataGrid1.SetFocus
End Sub
Private Sub SCFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub SCFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
       Exit Sub
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub SCInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub SCINICIO_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Tipo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Tipo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 6 Then
          DatosSucursal.SetFocus
       Else
          Sendkeys "{Tab}"
       End If
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       NoSucursalGLOBAL = IIf(IsNull(D0!NoSucursal), 0, D0!NoSucursal)
       NombreSucursalGLOBAL = IIf(IsNull(D0!Sucursal), "", Trim(D0!Sucursal))
       NombreSucursalAdicionalGLOBAL = IIf(IsNull(D0!SucursalAdicional), "", Trim(D0!SucursalAdicional))
       RazonSocialGLOBAL = IIf(IsNull(D0!RazonSocial), "", Trim(D0!RazonSocial))
       DiasEnajenarGLOBAL = IIf(IsNull(D0!DiasEnajenar), 0, D0!DiasEnajenar)
       IvaGLOBAL = IIf(IsNull(D0!Iva), 0, D0!Iva)
       MinimoPagoFacilGLOBAL = IIf(IsNull(D0!MinimoPagoFacil), 0, D0!MinimoPagoFacil)
       TicketGLOBAL = IIf(IsNull(D0!Ticket), "CORTO", Trim(D0!Ticket))
       Dato01 = IIf(IsNull(D0!RazonSocial), "", Trim(D0!RazonSocial))
       Dato02 = IIf(IsNull(D0!Calle), "", Trim(D0!Calle))
       Dato03 = IIf(IsNull(D0!Colonia), "", Trim(D0!Colonia))
       Dato04 = IIf(IsNull(D0!Municipio), "", Trim(D0!Municipio))
       Dato05 = IIf(IsNull(D0!Estado), "", Trim(D0!Estado))
       Dato06 = IIf(IsNull(D0!CodigoPostal), "", Trim(D0!CodigoPostal))
       Dato07 = IIf(IsNull(D0!RFC), "", Trim(D0!RFC))
       Dato08 = IIf(IsNull(D0!LTE01), "", Trim(D0!LTE01))
       Dato09 = IIf(IsNull(D0!LTE02), "", Trim(D0!LTE02))
       Dato10 = IIf(IsNull(D0!LTE03), "", Trim(D0!LTE03))
       Dato11 = IIf(IsNull(D0!LTE04), "", Trim(D0!LTE04))
       Dato12 = IIf(IsNull(D0!LTE05), "", Trim(D0!LTE05))
       CapitalTrabajoGLOBAL = IIf(IsNull(D0!CapitalTrabajo), 0, D0!CapitalTrabajo)
       PorcentajeChequeGLOBAL = IIf(IsNull(D0!PorcentajeCheque), 0, D0!PorcentajeCheque)
       MinimoChequeGLOBAL = IIf(IsNull(D0!MinimoCheque), 0, D0!MinimoCheque)
       ComisionChequeGLOBAL = IIf(IsNull(D0!ComisionCheque), 0, D0!ComisionCheque)
       '----- Construyo Datos del Ticket
       If TicketGLOBAL = "LARGO" Then
          DatosTicketGLOBAL = ""
          DatosTicketGLOBAL = AjustaCentro(Mid(Dato01, 1, 30), 30)
          If Val(Len(Mid(Trim(Dato01), 31, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato01, 31, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato02), 1, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato02, 1, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato02), 31, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato02, 31, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato03), 1, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato03, 1, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato04) + " " + Trim(Dato05) + " " + Trim(Dato06), 1, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Trim(Dato04) + " " + Trim(Dato05) + " " + Trim(Dato06), 1, 30), 30)
          End If
          If Val(Len(Trim(Dato07))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro("R.F.C. " + Trim(Dato07), 30)
          End If
       Else
          DatosTicketGLOBAL = ""
       End If
       '----- Defino Ticket de Electrónicos Global
       TituloElectronicosGLOBAL = Dato08
       TicketElectronicosGLOBAL = AjustaCentro(Dato08, 30) + Salto
       If Vacio(Dato09) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato09, 30)
       End If
       If Vacio(Dato10) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato10, 30)
       End If
       If Vacio(Dato11) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato11, 30)
       End If
       If Vacio(Dato12) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato12, 30)
       End If
    Else
       TicketElectronicosGLOBAL = ""
       TituloElectronicosGLOBAL = ""
       DatosTicketGLOBAL = ""
       TicketGLOBAL = "CORTO"
       NoSucursalGLOBAL = 0
       NombreSucursalGLOBAL = ""
       NombreSucursalAdicionalGLOBAL = ""
       RazonSocialGLOBAL = ""
       DiasEnajenarGLOBAL = 0
       IvaGLOBAL = 0
       MinimoPagoFacilGLOBAL = 0
       CapitalTrabajoGLOBAL = 0
       PorcentajeChequeGLOBAL = 0
       MinimoChequeGLOBAL = 0
       ComisionChequeGLOBAL = 0
    End If
End Sub
Private Sub HazCambioCantidad()
    '----- Proceso para Cambiar el Detalle de un Rango de Intereses
    VC(1) = 0: VC(2) = 0: VC(3) = 0: VC(4) = 0: VC(5) = 0: VC(6) = 0: VC(7) = 0
    ObtengoCategoriasSeparadas Data1.Recordset!Categorias
    Categoria01PASO = VC(1)
    Categoria02PASO = VC(2)
    Categoria03PASO = VC(3)
    Categoria04PASO = VC(4)
    Categoria05PASO = VC(5)
    Categoria06PASO = VC(6)
    Categoria07PASO = VC(7)
    LIP = Data1.Recordset!LIPesos
    LSP = Data1.Recordset!LSPesos
    LIM = Data1.Recordset!LIMeses
    LSM = Data1.Recordset!LSMeses
    InteresPASO = Data1.Recordset!Interes
    MBCapturaRangos.Show 1
    If InteresPASO <> 0 Then
       Screen.MousePointer = 11
       '----- Conservo Valores de Número de Tabla
       Consecutivo = Data1.Recordset!NoTabla
       '----- Actualizo Partida
       Sql = "UPDATE CatalogoSucursalesTablaBUFFER SET Categorias = '" & DameCategoria(Categoria01PASO, Categoria02PASO, Categoria03PASO, Categoria04PASO, Categoria05PASO, Categoria06PASO, Categoria07PASO) & "', " & _
                                                      "LIPesos = " & LIP & ", " & _
                                                      "LSPesos = " & LSP & ", " & _
                                                      "LIMeses = " & LIM & ", " & _
                                                      "LSMeses = " & LSM & ", " & _
                                                      "Interes = " & InteresPASO & " " & _
                                                      "WHERE NoTabla = " & Consecutivo
       SBUFFER.Execute (Sql)
       '----- Refresco Grid
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM CatalogoSucursalesTablaBUFFER ORDER BY NoTabla"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro cambiado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "NoTabla = " & Consecutivo
       DoEvents
       DataGrid1.SetFocus
       Sendkeys "{Down}"
       Screen.MousePointer = 0
    End If
End Sub
Function DameCategoria(C1 As Integer, C2 As Integer, C3 As Integer, C4 As Integer, C5 As Integer, C6 As Integer, C7 As Integer) As String
    '----- Concateno Categorías para mostrar en Grid
    DameCategoria = ""
    If C1 <> 0 Then
       DameCategoria = DameCategoria & 1
    End If
    If C2 <> 0 Then
       If Vacio(DameCategoria) = "S" Then
          DameCategoria = DameCategoria & 2
       Else
          DameCategoria = DameCategoria & "/" & 2
       End If
    End If
    If C3 <> 0 Then
       If Vacio(DameCategoria) = "S" Then
          DameCategoria = DameCategoria & 3
       Else
          DameCategoria = DameCategoria & "/" & 3
       End If
    End If
    If C4 <> 0 Then
       If Vacio(DameCategoria) = "S" Then
          DameCategoria = DameCategoria & 4
       Else
          DameCategoria = DameCategoria & "/" & 4
       End If
    End If
    If C5 <> 0 Then
       If Vacio(DameCategoria) = "S" Then
          DameCategoria = DameCategoria & 5
       Else
          DameCategoria = DameCategoria & "/" & 5
       End If
    End If
    If C6 <> 0 Then
       If Vacio(DameCategoria) = "S" Then
          DameCategoria = DameCategoria & 6
       Else
          DameCategoria = DameCategoria & "/" & 6
       End If
    End If
    If C7 <> 0 Then
       If Vacio(DameCategoria) = "S" Then
          DameCategoria = DameCategoria & 7
       Else
          DameCategoria = DameCategoria & "/" & 7
       End If
    End If
    DameCategoria = DameCategoria & "/"
End Function
Private Sub ObtengoCategoriasSeparadas(C As String)
    Dim XX As Integer
    '----- Separo Categorías
    For XX = 1 To Len(C)
        If Mid(C, XX, 1) = "/" Then
           VC(Val(Mid(C, XX - 1, 1))) = 1
        End If
    Next XX
End Sub
Private Sub CargoTablaIntereses(S As Integer)
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM CatalogoSucursalesTablaBUFFER")
    '----- Se Cargan Intereses por Categoría y Rangos
    Screen.MousePointer = 11
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSucursalesTabla WHERE SysKey = 1 AND NoSucursal = " & S
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Inserto Buffer
             Sql = "INSERT INTO CatalogoSucursalesTablaBUFFER(NoTabla, Categorias, LIPesos, LSPesos, LIMeses, LSMeses, Interes) " & _
                   "VALUES(" & D0!NoTabla & ", '" & DameCategoria(D0!NoCategoria01, D0!NoCategoria02, D0!NoCategoria03, D0!NoCategoria04, D0!NoCategoria05, D0!NoCategoria06, D0!NoCategoria07) & "', " & D0!LimiteInferiorPesos & ", " & D0!LimiteSuperiorPesos & ", " & D0!LimiteInferiorMeses & ", " & D0!LimiteSuperiorMeses & ", " & D0!Interes & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    '----- Refresco Datos del Grid
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM CatalogoSucursalesTablaBUFFER ORDER BY NoTabla"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    DataGrid1.Enabled = True
    Screen.MousePointer = 0
End Sub
Private Sub GraboTablaIntereses(S As Integer)
    '----- Grabo el Buffer
    Screen.MousePointer = 11
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM CatalogoSucursalesTablaBUFFER ORDER BY NoTabla"
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Elimino Datos Anteriores
       Sql = "DELETE FROM SICAECatalogoSucursalesTabla WHERE SysKey = 1 AND " & _
                                                            "NoSucursal = " & S
       SCONEXION.Execute (Sql)
       '----- Primer Registro
       D0.MoveFirst
       '----- Inicializo Contador
       Contador = 0
       While Not D0.EOF
             '----- Incremento Contador
             Contador = Contador + 1
             '----- Obtengo Categorías Separadas
             VC(1) = 0: VC(2) = 0: VC(3) = 0: VC(4) = 0: VC(5) = 0: VC(6) = 0: VC(7) = 0
             ObtengoCategoriasSeparadas D0!Categorias
             '----- Agrego Interes
             Sql = "INSERT INTO SICAECatalogoSucursalesTabla(SysKey, NoSucursal, NoTabla, NoCategoria01, NoCategoria02, NoCategoria03, NoCategoria04, NoCategoria05, NoCategoria06, NoCategoria07, LimiteInferiorPesos, LimiteSuperiorPesos, LimiteInferiorMeses, LimiteSuperiorMeses, Interes) " & _
                   "VALUES(1, " & S & ", " & Contador & ", " & VC(1) & ", " & VC(2) & ", " & VC(3) & ", " & VC(4) & ", " & VC(5) & ", " & VC(6) & ", " & VC(7) & ", " & D0!LIPesos & ", " & D0!LSPesos & ", " & D0!LIMeses & ", " & D0!LSMeses & ", " & D0!Interes & ")"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
End Sub


