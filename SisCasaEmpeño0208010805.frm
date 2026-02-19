VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBUtileriasProcesosSaldos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Procesos: Saldos"
   ClientHeight    =   4785
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9480
   Icon            =   "SisCasaEmpeño0208010805.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4785
   ScaleWidth      =   9480
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FMonedaNacional 
      Height          =   1455
      Left            =   60
      TabIndex        =   20
      Top             =   2760
      Width           =   9375
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   3
         Left            =   4980
         Picture         =   "SisCasaEmpeño0208010805.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   600
         Width           =   315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   3720
         TabIndex        =   12
         Top             =   960
         Width           =   1575
      End
      Begin VB.CheckBox Saldos 
         Caption         =   "MONEDA NACIONAL"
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
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   7
         Top             =   300
         Width           =   2115
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   2
         Left            =   4980
         Picture         =   "SisCasaEmpeño0208010805.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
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
         Index           =   2
         Left            =   3720
         TabIndex        =   8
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
         Index           =   3
         Left            =   3720
         TabIndex        =   10
         Top             =   600
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label6 
         Caption         =   "Fecha de Inicio:"
         Height          =   195
         Left            =   2460
         TabIndex        =   28
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label8 
         Caption         =   "Saldo Inicial:"
         Height          =   195
         Left            =   2460
         TabIndex        =   27
         Top             =   1020
         Width           =   1455
      End
      Begin VB.Label VInicioMonedaNacional 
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
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   7800
         TabIndex        =   25
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "Fecha de Corte:"
         Height          =   195
         Left            =   2460
         TabIndex        =   24
         Top             =   300
         Width           =   1875
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Inicio Moneda Nacional:"
         Height          =   195
         Left            =   5520
         TabIndex        =   26
         Top             =   300
         Width           =   2655
      End
   End
   Begin VB.Frame FDolares 
      Height          =   1035
      Left            =   60
      TabIndex        =   19
      Top             =   1680
      Width           =   9375
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   1
         Left            =   3720
         TabIndex        =   6
         Top             =   600
         Width           =   1575
      End
      Begin VB.CheckBox Saldos 
         Caption         =   "DOLARES"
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
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Width           =   1395
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   4980
         Picture         =   "SisCasaEmpeño0208010805.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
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
         Index           =   1
         Left            =   3720
         TabIndex        =   4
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
      Begin VB.Label Label9 
         Caption         =   "Saldo Inicial:"
         Height          =   195
         Left            =   2460
         TabIndex        =   29
         Top             =   660
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Corte:"
         Height          =   195
         Left            =   2460
         TabIndex        =   23
         Top             =   300
         Width           =   1875
      End
      Begin VB.Label VInicioDolares 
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
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   7800
         TabIndex        =   21
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label4 
         Caption         =   "Fecha Inicio Dólares:"
         Height          =   195
         Left            =   5520
         TabIndex        =   22
         Top             =   300
         Width           =   2955
      End
   End
   Begin VB.PictureBox Avance 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   60
      ScaleHeight     =   315
      ScaleWidth      =   9315
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   4320
      Width           =   9375
   End
   Begin VB.Frame FCartera 
      Height          =   735
      Left            =   60
      TabIndex        =   13
      Top             =   900
      Width           =   9375
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   4980
         Picture         =   "SisCasaEmpeño0208010805.frx":0C28
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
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
         Left            =   3720
         TabIndex        =   1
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
      Begin VB.CheckBox Saldos 
         Caption         =   "CARTERA"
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
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   0
         Top             =   300
         Width           =   2115
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha de Corte:"
         Height          =   195
         Left            =   2460
         TabIndex        =   15
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label VInicioCartera 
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
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   7800
         TabIndex        =   17
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha Inicio Cartera:"
         Height          =   195
         Left            =   5520
         TabIndex        =   16
         Top             =   300
         Width           =   2715
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   9480
      _ExtentX        =   16722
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
            Object.ToolTipText     =   "Generación de Saldos "
            ImageIndex      =   20
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   21
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   5460
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   21
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":0F32
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":180C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":1B26
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":1E40
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":215A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":2474
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":278E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":2AA8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":2DC2
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":369C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":39B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":4290
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":45AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":48C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":4BDE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":4EF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":5212
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":552C
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":5E06
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":6120
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010805.frx":6572
            Key             =   ""
         EndProperty
      EndProperty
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
Attribute VB_Name = "MBUtileriasProcesosSaldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasProcesosSaldos
'   ARCHIVO     : SisCasaEmpeño0208010805.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PROCESOS: SALDOS
'   FECHA INICIO: 28-FEB-2011
'   FECHA U.MOD.: 27-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFechaCartera As String
Dim VFechaDolares As String
Dim VFechaMonedaNacional As String
Dim IDias As Long
Dim VVSaldoFinalCapitalPrestamos(7) As Double
Dim VVSaldoFinalInteresPrestamos(7) As Double
Dim VVSaldoFinalCapitalPagos(7) As Double
Dim VVSaldoFinalInteresPagos(7) As Double
Dim VVAjusteFinal(7) As Double
Dim VComisionPP As Double
Dim VCantidades(90) As Double
Dim VFechaBuscar As String
Dim VAjusteFinal As Double
Dim VCapital As Double
Dim VInteres As Double
Dim VImporte As Double
Dim VAjuste As Double
Dim VSaldoFinal As Double
Dim VSaldoInicial As Double
Dim ICategoria As Integer
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 0 Then Campo(0).Text = Format(Campo(0).Text, "########0.00")
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "########0.00")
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
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 0 Then Campo(0).Text = Format(Campo(0).Text, "$###,###,##0.00")
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "$###,###,##0.00")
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
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
    Fecha(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Inicializo Valores
    Campo(0).MaxLength = 14
    Campo(1).MaxLength = 14
    '----- Determino Fecha Inicial de Cartera
    VFechaCartera = DameFechaInicialSucursalCartera(NoSucursalGLOBAL)
    If VFechaCartera <> "N" Then
       VInicioCartera.Caption = Format(VFechaCartera, "dd-mmm-yyyy")
    Else
       VInicioCartera.Caption = "SIN DATOS"
    End If
    '----- Determino Fecha Inicial de Dólares
    VFechaDolares = DameFechaInicialSucursalDolares(NoSucursalGLOBAL)
    If VFechaDolares <> "N" Then
       VInicioDolares.Caption = Format(VFechaDolares, "dd-mmm-yyyy")
    Else
       VInicioDolares.Caption = "SIN DATOS"
    End If
    '----- Determino Fecha Inicial de Dólares
    VFechaMonedaNacional = DameFechaInicialSucursalMonedaNacional(NoSucursalGLOBAL)
    If VFechaMonedaNacional <> "N" Then
       VInicioMonedaNacional.Caption = Format(VFechaMonedaNacional, "dd-mmm-yyyy")
    Else
       VInicioMonedaNacional.Caption = "SIN DATOS"
    End If
    '----- Obtengo Fecha de Corte Actual
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       Fecha(2).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       Fecha(3).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       Campo(0).Text = "$0.00"
       Campo(1).Text = "$0.00"
    Else
       If Vacio(D1!FechaCorteCartera) = "N" Then Fecha(0).Text = Mid(D1!FechaCorteCartera, 7, 2) + "/" + Mid(D1!FechaCorteCartera, 5, 2) + "/" + Mid(D1!FechaCorteCartera, 1, 4) Else Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       If Vacio(D1!FechaCorteDolares) = "N" Then Fecha(1).Text = Mid(D1!FechaCorteDolares, 7, 2) + "/" + Mid(D1!FechaCorteDolares, 5, 2) + "/" + Mid(D1!FechaCorteDolares, 1, 4) Else Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       If Vacio(D1!FechaCorteMonedaNacional) = "N" Then Fecha(2).Text = Mid(D1!FechaCorteMonedaNacional, 7, 2) + "/" + Mid(D1!FechaCorteMonedaNacional, 5, 2) + "/" + Mid(D1!FechaCorteMonedaNacional, 1, 4) Else Fecha(2).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       If Vacio(D1!FechaInicioMonedaNacional) = "N" Then Fecha(3).Text = Mid(D1!FechaInicioMonedaNacional, 7, 2) + "/" + Mid(D1!FechaInicioMonedaNacional, 5, 2) + "/" + Mid(D1!FechaInicioMonedaNacional, 1, 4) Else Fecha(3).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
       Campo(0).Text = Format(D1!SaldoInicialMonedaNacional, "$###,###,##0.00")
       Campo(1).Text = Format(D1!SaldoInicialDolares, "$###,###,##0.00")
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    If Index = 1 Then
       '----- Valido que Haya al menos una Selección
       If Saldos(0).Value = 0 And Saldos(1).Value = 0 And Saldos(2).Value = 0 Then
          MensajeError "Debe de haber al menos una Selección de Generación de Saldos"
          Saldos(0).SetFocus
          Exit Sub
       End If
       '----- Valido si desea Continuar con el Proceso de Generación de Saldos
       If Siono("Desea Continuar con este Proceso ?") = False And Index = 1 Then
          Saldos(0).SetFocus
          Exit Sub
       End If
       '----- Quito Colores
       Fecha(0).BackColor = WHITE
       Fecha(1).BackColor = WHITE
       Fecha(2).BackColor = WHITE
       Fecha(3).BackColor = WHITE
       Campo(0).BackColor = WHITE
       Campo(1).BackColor = WHITE
       '----- Establezco Controles
       Fecha(0).Enabled = False
       Fecha(1).Enabled = False
       Fecha(2).Enabled = False
       Fecha(3).Enabled = False
       CatFechas(0).Enabled = False
       CatFechas(1).Enabled = False
       CatFechas(2).Enabled = False
       CatFechas(3).Enabled = False
       Campo(0).Enabled = False
       Campo(1).Enabled = False
       Saldos(0).Enabled = False
       Saldos(1).Enabled = False
       Saldos(2).Enabled = False
       Mnu_Principal.Enabled = False
       Toolbar1.Buttons(1).Enabled = False
       Toolbar1.Buttons(2).Enabled = False
       DoEvents
    End If
    '----- Ejecuto Opción Seleccionada
    Select Case Index
           Case Is = 1
                Screen.MousePointer = 11
                '**********************************************
                '*                                            *
                '*     Generación de Saldos de la CARTERA     *
                '*                                            *
                '**********************************************
                If Saldos(0).Value = 1 Then
                   '----- Generación de Saldos de Cartera
                   If VFechaCartera <> "N" Then
                      '----- Elimino Saldos de Cartera
                      SCONEXION.Execute ("DELETE FROM SICAESaldosCartera")
                      '----- Calculo Días de Funcionamiento de la Sucursal
                      Registros = CDate(Format(Fecha(0).Text, "dd/mm/yyyy")) - CDate(VFechaCartera)
                      Avance.Cls
                      '----- Inicializar Acumuladores por Categoría
                      For I = 1 To 7
                          VVAjusteFinal(I) = 0
                          VVSaldoFinalCapitalPrestamos(I) = 0
                          VVSaldoFinalInteresPrestamos(I) = 0
                          VVSaldoFinalCapitalPagos(I) = 0
                          VVSaldoFinalInteresPagos(I) = 0
                      Next I
                      '----- Recorro todos los Días necesarios
                      For IDias = 0 To Registros
                          '----- Barra de Avance
                          If Registros <> 0 Then
                             If Vacio(VFechaBuscar) = "N" Then
                                UpdateStatus NARANJA, "GENERACION CARTERA:   " & Format(Mid(VFechaBuscar, 7, 2) + "/" + Mid(VFechaBuscar, 5, 2) + "/" + Mid(VFechaBuscar, 1, 4), "dd-mmm-yyyy") & "     " & Format(IDias, "##,##0") & " / " & Format(Registros, "##,##0") & "        ", Avance, IDias / Registros, True
                             End If
                          End If
                          '----- Obtengo Cartera X Categoría
                          For ICategoria = 1 To 7
                              '----- Inicializo Cantidades
                              For I = 1 To 90: VCantidades(I) = 0: Next I
                              VComisionPP = 0
                              '----- Determio Fecha
                              If IDias = 0 Then
                                 VFechaBuscar = Format(VFechaCartera, "yyyymmdd")
                                 VCantidades(1) = 0
                                 VCantidades(2) = 0
                                 VCantidades(75) = 0
                                 VCantidades(76) = 0
                              Else
                                 VFechaBuscar = Format(CDate(VFechaCartera) + IDias, "yyyymmdd")
                                 VCantidades(1) = VVSaldoFinalCapitalPrestamos(ICategoria)
                                 VCantidades(2) = VVSaldoFinalInteresPrestamos(ICategoria)
                                 VCantidades(75) = VVSaldoFinalCapitalPagos(ICategoria)
                                 VCantidades(76) = VVSaldoFinalInteresPagos(ICategoria)
                              End If
                              '*********************
                              '*                   *
                              '*     P A G O S     *
                              '*                   *
                              '*********************
                              '----- Obtengo Préstamos Nuevos
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "TipoPrestamo = 'PF' AND " & _
                                          "Estatus <> 'CA' AND " & _
                                          "Estatus <> 'CI' AND " & _
                                          "Estatus <> 'CN' AND " & _
                                          "FechaBoleta = '" & VFechaBuscar & "' AND " & _
                                          "NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(3) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
                                 VCantidades(4) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                              End If
                              '----- Obtengo Pagos
                              Set D1 = New ADODB.Recordset
                              If PlataformaDATOS = "ACCESS" Then
                                 Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
                                       "FROM (SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              Else
                                 Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusCaja, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta " & _
                                       "FROM SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              End If
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 '----- Recorro todos los registros seleccionados
                                 While Not D1.EOF
                                       If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
                                       Else
                                          '----- Obtengo Capital e Interes Recuperado
                                          If D1!EstatusPagoFijo = "PT" Then
                                             VCantidades(5) = VCantidades(5) + IIf(IsNull(D1!capital), 0, Val(Format(D1!capital, "000000000000.00")))
                                             VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
                                             VCantidades(32) = VCantidades(32) + D1!Importe
                                             VCantidades(33) = VCantidades(33) + D1!capital
                                             VCantidades(34) = VCantidades(34) + D1!InteresCapitalizado
                                          Else
                                             VCantidades(5) = VCantidades(5) + IIf(IsNull(D1!capital), 0, Val(Format(D1!capital, "000000000000.00")))
                                             VCantidades(32) = VCantidades(32) + D1!Importe
                                             VCantidades(33) = VCantidades(33) + D1!capital
                                          End If
                                       End If
                                       '----- Siguiente Registro
                                       D1.MoveNext
                                 Wend
                              End If
                              '----- Obtengo Comisión Proporcional por ReEstructura de Préstamo
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SUM(SICAEPagosAcumulados.ImportePagado) AS SumaPago " & _
                                    "FROM SICAEPagosAcumulados " & _
                                    "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
                                    "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEPagosAcumulados.TipoPago = 2 AND " & _
                                          "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                                          "SICAEPagosAcumulados.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 '----- Recorro todos los registros seleccionados
                                 While Not D1.EOF
                                       '----- Agrego Comisión de ReEstructura de Préstamo
                                       VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                                       VComisionPP = VComisionPP + IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                                       '----- Siguiente Registro
                                       D1.MoveNext
                                 Wend
                              End If
                              '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SUM(SICAEBoletasCanceladasVirtual.ValorProporcional) AS SumaValorProporcional " & _
                                    "FROM SICAEBoletasCanceladasVirtual " & _
                                    "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
                                    "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEBoletasCanceladasVirtual.FechaCancelada = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 '----- Recorro todos los registros seleccionados
                                 While Not D1.EOF
                                       '----- Agrego Comisión por Cambio de Plan de Pago
                                       VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaValorProporcional), 0, Val(Format(D1!SumaValorProporcional, "000000000000.00")))
                                       '----- Siguiente Registro
                                       D1.MoveNext
                                 Wend
                              End If
                              '----- Obtengo Comisión Proporcional por Cambiate a Tradicional
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SUM(SICAEBoletasCambiateTradicional.ComisionProporcional) AS SumaComisionProporcional " & _
                                    "FROM SICAEBoletasCambiateTradicional " & _
                                    "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
                                    "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEBoletasCambiateTradicional.FechaCambiate = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 '----- Recorro todos los registros seleccionados
                                 While Not D1.EOF
                                       '----- Agrego Comisión por Cambiate a Tradicional
                                       VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaComisionProporcional), 0, Val(Format(D1!SumaComisionProporcional, "000000000000.00")))
                                       '----- Siguiente Registro
                                       D1.MoveNext
                                 Wend
                              End If
                              '----- Obtengo Cancelación de Comisión por Liquidación Total
                              Set D1 = New ADODB.Recordset
                              If PlataformaDATOS = "ACCESS" Then
                                 Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
                                       "FROM (SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                                     "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus = 'PC' AND " & _
                                             "SICAEBoletas.Estatus = 'FA' AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              Else
                                 Sql = "SELECT SUM(SICAEPagosFijos.PAlmacenaje + SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaInteres " & _
                                       "FROM SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                                                     "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus = 'PC' AND " & _
                                             "SICAEBoletas.Estatus = 'FA' AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              End If
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(29) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                              End If
                              '----- Obtengo Almacenaje Cobrado en Liquidación Total como PENALIZACION
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SUM(SICAEPagosAcumulados.ImportePagado) AS SumaPago " & _
                                    "FROM SICAEPagosAcumulados " & _
                                    "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
                                    "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEPagosAcumulados.TipoPago = 25 AND " & _
                                          "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                                          "SICAEPagosAcumulados.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(6) = VCantidades(6) + IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                                 VCantidades(89) = IIf(IsNull(D1!SumaPago), 0, Val(Format(D1!SumaPago, "000000000000.00")))
                              End If
                              '----- Obtengo Cancelación de Comisión por ReEstructura de Préstamo
                              Set D1 = New ADODB.Recordset
                              If PlataformaDATOS = "ACCESS" Then
                                 Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                                       "FROM (SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus = 'LV' AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              Else
                                 Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                                       "FROM SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus = 'LV' AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              End If
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(31) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                              End If
                              '----- Obtengo Cancelación de Comisión por Abono a Capital
                              Set D1 = New ADODB.Recordset
                              If PlataformaDATOS = "ACCESS" Then
                                 Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                                       "FROM (SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus = 'AC' AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              Else
                                 Sql = "SELECT SUM(SICAEMovimientosCaja.InteresCapitalizado) AS SumaInteres " & _
                                       "FROM SICAEMovimientosCaja " & _
                                       "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                                                     "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                       "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                                  "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                       "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                             "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                             "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                             "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                             "SICAEPagosFijos.Estatus = 'AC' AND " & _
                                             "SICAEBoletas.NoCategoria = " & ICategoria
                              End If
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(35) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                              End If
                              '----- Obtengo Cancelación de Capital y Comisión por Cambio de Plan de Pago
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SUM(SICAEBoletasCanceladasVirtual.Prestamo) AS SumaPrestamo, SUM(SICAEBoletasCanceladasVirtual.ComisionReal) AS SumaComisionReal " & _
                                    "FROM SICAEBoletasCanceladasVirtual " & _
                                    "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
                                    "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEBoletasCanceladasVirtual.FechaCancelada = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(27) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
                                 VCantidades(28) = IIf(IsNull(D1!SumaComisionReal), 0, Val(Format(D1!SumaComisionReal, "000000000000.00")))
                              End If
                              '----- Obtengo Cancelación de Comisión por Cambiate a Tradicional
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SUM(SICAEBoletasCambiateTradicional.CapitalCancelar) AS SumaCapitalCancelar, SUM(SICAEBoletasCambiateTradicional.ComisionReal) AS SumaComisionReal " & _
                                    "FROM SICAEBoletasCambiateTradicional " & _
                                    "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
                                    "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEBoletasCambiateTradicional.FechaCambiate = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(42) = IIf(IsNull(D1!SumaCapitalCancelar), 0, Val(Format(D1!SumaCapitalCancelar, "000000000000.00")))
                                 VCantidades(43) = IIf(IsNull(D1!SumaComisionReal), 0, Val(Format(D1!SumaComisionReal, "000000000000.00")))
                              End If
                              '----- Obtengo Adjudicaciones Recuperadas
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
                                    "FROM SICAEBoletas " & _
                                    "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                                                       "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
                                    "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEBoletas.TipoPrestamo = 'PF' AND " & _
                                          "SICAEBoletas.Estatus = 'EN' AND " & _
                                          "SICAEBoletas.FechaEnajenacion = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 While Not D1.EOF
                                       '----- Obtengo Capital, Interes e Importe del Pago
                                       VCapital = IIf(IsNull(D1!capital), 0, Val(Format(D1!capital, "000000000000.00")))
                                       VInteres = IIf(IsNull(D1!InteresCapitalizado), 0, Val(Format(D1!InteresCapitalizado, "000000000000.00")))
                                       VImporte = IIf(IsNull(D1!Importe), 0, Val(Format(D1!Importe, "000000000000.00")))
                                       '----- Calculo Ajuste
                                       If VCapital <> 0 Or VInteres <> 0 Then
                                          VAjuste = VImporte - (VCapital + VInteres)
                                          VInteres = VInteres + VAjuste
                                       End If
                                       '----- Acumulo Valores
                                       VCantidades(7) = VCantidades(7) + VCapital
                                       VCantidades(8) = VCantidades(8) + VInteres
                                       '----- Siguiente Registro
                                       D1.MoveNext
                                 Wend
                              End If
                              '----- Obtengo Adjudicaciones por Cobrar
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "TipoPrestamo = 'PF' AND " & _
                                          "Estatus = 'EN' AND " & _
                                          "FechaEnajenacion = '" & VFechaBuscar & "' AND " & _
                                          "NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(9) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00"))) - VCantidades(7)
                                 VCantidades(10) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00"))) - VCantidades(8)
                              End If
                              '*********************************
                              '*                               *
                              '*     T R A D I C I O N A L     *
                              '*                               *
                              '*********************************
                              '----- Obtengo Préstamos Nuevos
                              Set D1 = New ADODB.Recordset
Sql = "SELECT Sum(B.Prestamo) AS SumaCapital, Sum(B.Interes) AS SumaInteres FROM SICAEBoletas AS B " & _
      "WHERE B.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
            "B.TipoPrestamo = 'TR' AND " & _
            "B.Estatus <> 'CA' AND " & _
            "B.Estatus <> 'CI' AND " & _
            "B.Estatus <> 'CN' AND " & _
            "'" & VFechaBuscar & "' = B.FechaBoleta AND " & _
            "B.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(56) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
                                 VCantidades(57) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                              End If
                              '----- Obtengo Liquidaciones
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT SUM(SICAEMovimientosCaja.Prestamo) AS SumaPrestamo, SUM(SICAEMovimientosCaja.InteresTotal) AS SumaInteresTotal " & _
                                    "FROM SICAEMovimientosCaja " & _
                                    "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                               "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                    "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "SICAEMovimientosCaja.TipoMovimiento IN (4,5,6) AND " & _
                                          "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                          "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                          "SICAEBoletas.NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(59) = IIf(IsNull(D1!SumaPrestamo), 0, Val(Format(D1!SumaPrestamo, "000000000000.00")))
                                 VCantidades(60) = IIf(IsNull(D1!SumaInteresTotal), 0, Val(Format(D1!SumaInteresTotal, "000000000000.00")))
                              End If
                              '----- Obtengo Adjudicaciones
                              Set D1 = New ADODB.Recordset
                              Sql = "SELECT Sum(Prestamo) AS SumaCapital, Sum(Interes) AS SumaInteres FROM SICAEBoletas " & _
                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "TipoPrestamo = 'TR' AND " & _
                                          "Estatus = 'EN' AND " & _
                                          "FechaEnajenacion = '" & VFechaBuscar & "' AND " & _
                                          "NoCategoria = " & ICategoria
                              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                              If Datavacio(D1, "") = False Then
                                 VCantidades(61) = IIf(IsNull(D1!SumaCapital), 0, Val(Format(D1!SumaCapital, "000000000000.00")))
                                 VCantidades(62) = IIf(IsNull(D1!SumaInteres), 0, Val(Format(D1!SumaInteres, "000000000000.00")))
                              End If
                              '***********************************************
                              '*                                             *
                              '*     C A L C U L O    D E    S A L D O S     *
                              '*                                             *
                              '***********************************************
                              '----- Calculo Ajuste Final
                              VVAjusteFinal(ICategoria) = VCantidades(32) - (VCantidades(33) + VCantidades(34))
                              '----- Calculo Cartera
                              VVSaldoFinalCapitalPrestamos(ICategoria) = VCantidades(1) + VCantidades(3) + VCantidades(56)
                              VVSaldoFinalCapitalPagos(ICategoria) = VCantidades(75) + VCantidades(5) + VCantidades(9) + VCantidades(27) + VCantidades(42) + VCantidades(44) + VCantidades(59) + VCantidades(61) + VCantidades(71)
                              VVSaldoFinalInteresPrestamos(ICategoria) = VCantidades(2) + VCantidades(4) + VCantidades(57)
                              VVSaldoFinalInteresPagos(ICategoria) = VCantidades(76) - VCantidades(89) + (VCantidades(6) + VVAjusteFinal(ICategoria)) + VCantidades(10) + (VCantidades(31) - VComisionPP) + VCantidades(35) + VCantidades(28) + VCantidades(29) + VCantidades(43) + VCantidades(45) + VCantidades(46) + VCantidades(60) + VCantidades(62) + VCantidades(72) + VCantidades(73)
                              '------ Inserto Saldo Final de Cartera
                              Sql = "INSERT INTO SICAESaldosCartera(NoSucursal, Fecha, NoCategoria, CapitalPrestamos, InteresPrestamos, CapitalPagos, InteresPagos) " & _
                                    "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & ICategoria & ", " & VVSaldoFinalCapitalPrestamos(ICategoria) & ", " & VVSaldoFinalInteresPrestamos(ICategoria) & ", " & VVSaldoFinalCapitalPagos(ICategoria) & ", " & VVSaldoFinalInteresPagos(ICategoria) & ")"
                              SCONEXION.Execute (Sql)
                          Next ICategoria
                      Next IDias
                   End If
                   '----- Guardo Fechas de Corte del Control de Saldos de Cartera
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = True Then
                      Sql = "INSERT INTO SICAESaldosControl(NoSucursal, FechaCorteCartera, FechaCorteDolares, FechaCorteMonedaNacional, FechaInicioMonedaNacional, SaldoInicialMonedaNacional, SaldoInicialDolares) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", '" & Format(Fecha(0).Text, "yyyymmdd") & "', ' ', ' ', ' ', 0, 0)"
                   Else
                      Sql = "UPDATE SICAESaldosControl SET FechaCorteCartera = '" & Format(Fecha(0).Text, "yyyymmdd") & "' WHERE NoSucursal = " & NoSucursalGLOBAL
                   End If
                   SCONEXION.Execute (Sql)
                End If
                '*******************************************
                '*                                         *
                '*     Generación de Saldos de DOLARES     *
                '*                                         *
                '*******************************************
                If Saldos(1).Value = 1 Then
                   '----- Determino Saldo Inicial
                   VSaldoInicial = Val(Format(Campo(1).Text, "00000000000000.00"))
                   '----- Generación de Saldos de Dólares
                   If VFechaDolares <> "N" Then
                      '----- Calculo Días de Funcionamiento de la Sucursal
                      Registros = CDate(Format(Fecha(1).Text, "dd/mm/yyyy")) - CDate(VFechaDolares)
                      VSaldoFinal = 0
                      Avance.Cls
                      '----- Recorro todos los Días necesarios
                      For IDias = 0 To Registros
                          '----- Barra de Avance
                          If Registros <> 0 Then
                             UpdateStatus NARANJA, "GENERACION DOLARES  ", Avance, IDias / Registros, True
                          End If
                          '----- Inicializo Cantidades
                          For I = 1 To 10: VCantidades(I) = 0: Next I
                          '----- Determio Fecha
                          If IDias = 0 Then
                             VFechaBuscar = Format(VFechaDolares, "yyyymmdd")
                             VCantidades(1) = VSaldoInicial
                          Else
                             VFechaBuscar = Format(CDate(VFechaDolares) + IDias, "yyyymmdd")
                             VCantidades(1) = VSaldoFinal
                          End If
                          '----- Obtengo Venta de Dólares
                          Set D1 = New ADODB.Recordset
                          Sql = "SELECT Sum(CantidadDolares) AS SVentaDolares FROM SICAEDolares " & _
                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "TipoMovimiento = 2 AND " & _
                                      "Estatus = 'A' AND " & _
                                      "Fecha = '" & VFechaBuscar & "'"
                          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                          If Datavacio(D1, "") = False Then
                             VCantidades(2) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
                          End If
                          '----- Obtengo Aportaciones de Dólares
                          Set D1 = New ADODB.Recordset
                          Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesDolares " & _
                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "Estatus = 'A' AND " & _
                                      "CajaCorporativo = 1 AND " & _
                                      "FechaAportacion = '" & VFechaBuscar & "'"
                          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                          If Datavacio(D1, "") = False Then
                             VCantidades(3) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
                          End If
                          '----- Obtengo Compra de Dólares
                          Set D1 = New ADODB.Recordset
                          Sql = "SELECT Sum(CantidadDolares) AS SCompraDolares FROM SICAEDolares " & _
                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "TipoMovimiento = 1 AND " & _
                                      "Estatus = 'A' AND " & _
                                      "Fecha = '" & VFechaBuscar & "'"
                          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                          If Datavacio(D1, "") = False Then
                             VCantidades(4) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
                          End If
                          '----- Obtengo Retiro de Dólares
                          Set D1 = New ADODB.Recordset
                          Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosDolares " & _
                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "Estatus = 'A' AND " & _
                                      "CajaCorporativo = 1 AND " & _
                                      "FechaRetiro = '" & VFechaBuscar & "'"
                          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                          If Datavacio(D1, "") = False Then
                             VCantidades(5) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
                          End If
                          '----- Calculo Saldo Final
                          VSaldoFinal = VCantidades(1) + VCantidades(3) - VCantidades(5) + VCantidades(4) - VCantidades(2) + VCantidades(8)
                          '----- Guardo Saldos del Día
                          Set D1 = New ADODB.Recordset
                          Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                       "Fecha = '" & VFechaBuscar & "'"
                          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                          If Datavacio(D1, "") = True Then
                             Sql = "INSERT INTO SICAESaldosDolares(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                   "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & VCantidades(1) & ", " & VSaldoFinal & ")"
                          Else
                             Sql = "UPDATE SICAESaldosDolares SET SaldoInicial = " & VCantidades(1) & ", " & _
                                                                 "SaldoFinal = " & VSaldoFinal & " " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Fecha = '" & VFechaBuscar & "'"
                          End If
                          SCONEXION.Execute (Sql)
                      Next IDias
                      '----- Valido Saldos en Cero
                      Set D1 = New ADODB.Recordset
                      Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Fecha = '" & Format(Fecha(1).Text, "yyyymmdd") & "'"
                      D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                      If Datavacio(D1, "") = True Then
                         Sql = "INSERT INTO SICAESaldosDolares(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                               "VALUES(" & NoSucursalGLOBAL & ", '" & Format(Fecha(1).Text, "yyyymmdd") & "', " & Val(Format(Campo(1).Text, "00000000000000.00")) & ", " & Val(Format(Campo(1).Text, "00000000000000.00")) & ")"
                         SCONEXION.Execute (Sql)
                      End If
                   Else
                      '----- Elimino Registro Anterior
                      Sql = "DELETE FROM SICAESaldosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "Fecha = '" & Format(Fecha(1).Text, "yyyymmdd") & "'"
                      SCONEXION.Execute (Sql)
                      '----- Inserto Saldos en Cero
                      Sql = "INSERT INTO SICAESaldosDolares(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", '" & Format(Fecha(1).Text, "yyyymmdd") & "', " & Val(Format(Campo(1).Text, "00000000000000.00")) & ", " & Val(Format(Campo(1).Text, "00000000000000.00")) & ")"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Guardo Fechas de Corte del Control de Saldos de Dólares
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = True Then
                      Sql = "INSERT INTO SICAESaldosControl(NoSucursal, FechaCorteCartera, FechaCorteDolares, FechaCorteMonedaNacional, FechaInicioMonedaNacional, SaldoInicialMonedaNacional, SaldoInicialDolares) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", ' ', '" & Format(Fecha(1).Text, "yyyymmdd") & "', ' ', ' ', 0, " & Val(Format(Campo(1).Text, "00000000000000.00")) & ")"
                   Else
                      Sql = "UPDATE SICAESaldosControl SET FechaCorteDolares = '" & Format(Fecha(1).Text, "yyyymmdd") & "', " & _
                                                          "SaldoInicialDolares = " & Val(Format(Campo(1).Text, "00000000000000.00")) & " " & _
                                                          "WHERE NoSucursal = " & NoSucursalGLOBAL
                   End If
                   SCONEXION.Execute (Sql)
                End If
                '***************************************************
                '*                                                 *
                '*     Generación de Saldos de MONEDA NACIONAL     *
                '*                                                 *
                '***************************************************
                If Saldos(2).Value = 1 Then
                   '----- Determino Saldo Inicial
                   VSaldoInicial = Val(Format(Campo(0).Text, "00000000000000.00"))
                   '----- Calculo Días de Funcionamiento de la Sucursal
                   Registros = CDate(Format(Fecha(2).Text, "dd/mm/yyyy")) - CDate(Fecha(3).Text)
                   VSaldoFinal = 0
                   Avance.Cls
                   '----- Recorro todos los Días necesarios
                   For IDias = 0 To Registros
                       '----- Barra de Avance
                       If Registros <> 0 Then
                          UpdateStatus NARANJA, "GENERACION MONEDA NACIONAL  ", Avance, IDias / Registros, True
                       End If
                       '----- Inicializo Cantidades
                       For I = 1 To 90: VCantidades(I) = 0: Next I
                       '----- Determio Fecha
                       If IDias = 0 Then
                          VFechaBuscar = Format(Fecha(3).Text, "yyyymmdd")
                          VCantidades(40) = VSaldoInicial
                       Else
                          VFechaBuscar = Format(CDate(Fecha(3).Text) + IDias, "yyyymmdd")
                          VCantidades(40) = VSaldoFinal
                       End If
                       '*********************
                       '*                   *
                       '*     P A G O S     *
                       '*                   *
                       '*********************
                       '----- Obtengo Pagos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(SICAEMovimientosCaja.Importe) AS SumaImporte FROM SICAEMovimientosCaja " & _
                             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                   "SICAEBoletas.Estatus <> 'FC' AND " & _
                                   "SICAEMovimientosCaja.TipoMovimiento = 2"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(1) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
                       End If
                       '----- Obtengo Pago Pagos en Combinación con Cambiate a Tradicional (Sumada a Pagos)
                       Set D1 = New ADODB.Recordset
                       If PlataformaDATOS = "ACCESS" Then
                          Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                                "FROM (SICAEMovimientosCaja " & _
                                "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
                                "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                      "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                      "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                      "SICAEBoletas.Estatus = 'FC' AND " & _
                                      "SICAEPagosFijos.Estatus = 'PT'"
                       Else
                          Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
                                "FROM SICAEMovimientosCaja " & _
                                "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
                                "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
                                "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                      "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                                      "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                                      "SICAEBoletas.Estatus = 'FC' AND " & _
                                      "SICAEPagosFijos.Estatus = 'PT'"
                       End If
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
                       End If
                       '----- Obtengo Almacenaje Cobrado en Liquidación TOTAL como PENALIZACION
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                   "TipoPago = 25"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(1) = VCantidades(1) + IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                       End If
                       '----- Obtengo Recargos de Pago Pagos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                   "TipoPago = 1"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(2) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                       End If
                       '----- Obtengo Comisión por ReEstructura de Préstamo
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                   "Estatus = 'A' AND " & _
                                   "TipoPago = 2"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(20) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                       End If
                       '----- Obtengo Capital y Comisión por Cambio de Plan de Pago
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ValorProporcional) AS SValorProporcional, Sum(Prestamo) AS SPrestamo FROM SICAEBoletasCanceladasVirtual " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "FechaCancelada = '" & VFechaBuscar & "' AND " & _
                                   "Estatus = 'A'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(16) = IIf(IsNull(D1!SValorProporcional), 0, D1!SValorProporcional)
                          VCantidades(17) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                       End If
                       '----- Obtengo Comisión por Cambiate a Plan Tradicional
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ComisionProporcional) AS SComisionProporcional, Sum(CapitalCancelar) AS SCapitalCancelar FROM SICAEBoletasCambiateTradicional " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaCambiate = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(18) = IIf(IsNull(D1!SComisionProporcional), 0, D1!SComisionProporcional)
                          VCantidades(19) = IIf(IsNull(D1!SCapitalCancelar), 0, D1!SCapitalCancelar)
                       End If
                       '----- Obtengo Notas de Extravío
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                                   "TipoPago IN (3,15)"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(11) = IIf(IsNull(D1!SImportePagado), 0, D1!SImportePagado)
                       End If
                       '----- Obtengo Préstamos Nuevos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoPrestamo = 'PF' AND " & _
                                   "Estatus <> 'CA' AND " & _
                                   "Estatus <> 'CI' AND " & _
                                   "Estatus <> 'CN' AND " & _
                                   "FechaBoleta = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(12) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                       End If
                       '*********************************
                       '*                               *
                       '*     T R A D I C I O N A L     *
                       '*                               *
                       '*********************************
                       '----- Obtengo Refrendos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS STotal FROM SICAEMovimientosCaja " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento = 3 AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(4) = IIf(IsNull(D1!STotal), 0, D1!STotal)
                       End If
                       '----- Obtengo Recargos de Refrendos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoPago = 11 AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(5) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
                       End If
                       '----- Obtengo Liquidaciones
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Prestamo) AS SPrestamo, Sum(InteresTotal) AS SInteresTotal FROM SICAEMovimientosCaja " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento IN (4,5,6) AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(6) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                          VCantidades(7) = IIf(IsNull(D1!SInteresTotal), 0, D1!SInteresTotal)
                       End If
                       '----- Obtengo Recargos de Liquidaciones
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoPago IN (12,13,14) AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(8) = IIf(IsNull(D1!SRecargos), 0, D1!SRecargos)
                       End If
                       '----- Obtengo Notas de Crédito Tradicional
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "TipoPrestamo = 'TR' AND " & _
                                   "FechaNota = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(23) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
                       End If
                       '----- Obtengo Notas de Crédito Fijos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "TipoPrestamo = 'PF' AND " & _
                                   "FechaNota = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(32) = IIf(IsNull(D1!SNotas), 0, D1!SNotas)
                       End If
                       '----- Obtengo Préstamos Nuevos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoPrestamo = 'TR' AND " & _
                                   "Estatus <> 'CA' AND " & _
                                   "Estatus <> 'CI' AND " & _
                                   "Estatus <> 'CN' AND " & _
                                   "FechaBoleta = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(13) = IIf(IsNull(D1!SPrestamo), 0, D1!SPrestamo)
                       End If
                       '*************************
                       '*                       *
                       '*     J O Y E R I A     *
                       '*                       *
                       '*************************
                       '----- Obtengo Ventas de Joyería
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasJoyeriaGeneral " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoVenta = 'T' AND " & _
                                   "Estatus IN ('A','E') AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(26) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
                       End If
                       '----- Obtengo Separado y Pagos de Joyería
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota FROM SICAEVentasJoyeriaGeneral " & _
                             "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                             "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                                   "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(27) = VCantidades(27) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '----- Obtengo Liquidaciones de Separado de Joyería
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota FROM SICAEVentasJoyeriaGeneral " & _
                             "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                             "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                                   "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(28) = VCantidades(28) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '********************************
                       '*                              *
                       '*     DEPOSITO DE VOUCHERS     *
                       '*                              *
                       '********************************
                       '----- Obtengo Ventas de Joyería
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasJoyeriaGeneral " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoVenta = 'T' AND " & _
                                   "Estatus IN ('A','E') AND " & _
                                   "Modo IN ('V','D','M') AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
                       End If
                       '----- Obtengo Separado y Pagos de Joyería
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota FROM SICAEVentasJoyeriaGeneral " & _
                             "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                             "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                                   "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                                   "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '----- Obtengo Liquidaciones de Separado de Joyería
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota FROM SICAEVentasJoyeriaGeneral " & _
                             "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
                             "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                                   "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                                   "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '***********************************
                       '*                                 *
                       '*     E L E C T R O N I C O S     *
                       '*                                 *
                       '***********************************
                       '----- Obtengo Ventas de Electrónicos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasElectronicosGeneral " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoVenta = 'T' AND " & _
                                   "Estatus IN ('A','E') AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(71) = IIf(IsNull(D1!STotalPagar), 0, D1!STotalPagar)
                       End If
                       '----- Obtengo Separado y Pagos de Electrónicos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota FROM SICAEVentasElectronicosGeneral " & _
                             "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                             "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                                   "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(72) = VCantidades(72) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '----- Obtengo Liquidaciones de Separado de Electrónicos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota FROM SICAEVentasElectronicosGeneral " & _
                             "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                             "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                                   "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(73) = VCantidades(73) + IIf(IsNull(D1!Importe), 0, D1!Importe)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '************************************************
                       '*                                              *
                       '*     DEPOSITO DE VOUCHERS DE ELECTRONICOS     *
                       '*                                              *
                       '************************************************
                       '----- Obtengo Ventas de Electrónicos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasElectronicosGeneral " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoVenta = 'T' AND " & _
                                   "Estatus IN ('A','E') AND " & _
                                   "Modo IN ('V','D','M') AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!SImporteVoucher), 0, D1!SImporteVoucher) + IIf(IsNull(D1!SImporteDebito), 0, D1!SImporteDebito)
                       End If
                       '----- Obtengo Separado y Pagos de Electrónicos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota FROM SICAEVentasElectronicosGeneral " & _
                             "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                             "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                                   "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                                   "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '----- Obtengo Liquidaciones de Separado de Electrónicos
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.NoUsuario, SICAEVentasElectronicosGeneral.FolioNota FROM SICAEVentasElectronicosGeneral " & _
                             "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
                             "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                                   "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                                   "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                                   "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          D1.MoveFirst
                          While Not D1.EOF
                                '----- Acumulo Importe
                                VCantidades(41) = VCantidades(41) + IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                                '----- Siguiente Registro
                                D1.MoveNext
                          Wend
                       End If
                       '*************************************
                       '*                                   *
                       '*     COMPRA - VENTA DE DOLARES     *
                       '*                                   *
                       '*************************************
                       '----- Obtengo Venta de Dólares
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(CantidadPesos) AS SVentaDolares FROM SICAEDolares " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento = 2 AND " & _
                                   "Estatus = 'A' AND " & _
                                   "Fecha = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(9) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
                       End If
                       '----- Obtengo Compra de Dólares
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(CantidadPesos) AS SCompraDolares FROM SICAEDolares " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento = 1 AND " & _
                                   "Estatus = 'A' AND " & _
                                   "Fecha = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(14) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
                       End If
                       '*****************************************************
                       '*                                                   *
                       '*     APORTACIONES Y RETIROS DE MONEDA NACIONAL     *
                       '*                                                   *
                       '*****************************************************
                       '----- Obtengo Aportaciones Moneda Nacional
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesMonedaNacional " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "CajaCorporativo = 1 AND " & _
                                   "FechaAportacion = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(10) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
                       End If
                       '----- Obtengo Retiros Moneda Nacional
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosMonedaNacional " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "CajaCorporativo = 1 AND " & _
                                   "FechaRetiro = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(15) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
                       End If
                       '****************************
                       '*                          *
                       '*     GASTOS GENERALES     *
                       '*                          *
                       '****************************
                       '----- Gastos Generales
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SGastosGenerales FROM SICAEGastosGenerales " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "GastoPorComprobar = 0 AND " & _
                                   "FechaGasto = '" & VFechaBuscar & "' "
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(29) = IIf(IsNull(D1!SGastosGenerales), 0, D1!SGastosGenerales)
                       End If
                       '----- Entradas a Caja
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SEntradas FROM SICAEGastosEntradasCaja " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaEntrada = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(30) = IIf(IsNull(D1!SEntradas), 0, D1!SEntradas)
                       End If
                       '----- Salidas de Caja
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SSalidas FROM SICAEGastosSalidasCaja " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "FechaSalida = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(33) = IIf(IsNull(D1!SSalidas), 0, D1!SSalidas)
                       End If
                       '***********************************
                       '*                                 *
                       '*     O R O    Y    P L A T A     *
                       '*                                 *
                       '***********************************
                       '----- Compra de Oro y Plata
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Total) AS STotal FROM SICAEOroPlataGeneral " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus IN ('V', 'S') AND " & _
                                   "FechaMovimiento = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(39) = IIf(IsNull(D1!STotal), 0, D1!STotal)
                       End If
                       '**************************************
                       '*                                    *
                       '*     Obtengo Pagos de SERVICIOS     *
                       '*                                    *
                       '**************************************
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SumaImporte, Sum(Comision) AS SumaComision FROM SICAEPagosServicios " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "FechaPago = '" & VFechaBuscar & "' AND " & _
                                   "Estatus = 'A'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(77) = IIf(IsNull(D1!SumaImporte), 0, D1!SumaImporte)
                          VCantidades(78) = IIf(IsNull(D1!SumaComision), 0, D1!SumaComision)
                       End If
                       '----- Determino Valores de PAGOS DE SERVICIOS para Reporte
                       VCantidades(63) = VCantidades(77)
                       VCantidades(64) = VCantidades(78)
                       '----- Calculo Saldo Final
                       VSaldoFinal = VCantidades(40) + VCantidades(1) + VCantidades(2) + VCantidades(3) + VCantidades(9) + VCantidades(26) + VCantidades(27) + VCantidades(28) + VCantidades(71) + VCantidades(72) + VCantidades(73) + _
                                     VCantidades(10) + VCantidades(11) + VCantidades(34) + VCantidades(20) + VCantidades(16) + VCantidades(18) + VCantidades(4) + VCantidades(5) + _
                                     VCantidades(6) + VCantidades(8) + VCantidades(24) + VCantidades(25) + VCantidades(30) + VCantidades(21) + VCantidades(22) + VCantidades(7) + VCantidades(63) + VCantidades(64) - _
                                     VCantidades(23) - VCantidades(32) - (VCantidades(12) - VCantidades(17) - VCantidades(19)) - VCantidades(13) - VCantidades(14) - VCantidades(15) - _
                                     VCantidades(29) - VCantidades(33) - VCantidades(39) - VCantidades(41) - VCantidades(21) - VCantidades(22)
                       '----- Guardo Saldos del Día
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT * FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Fecha = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = True Then
                          Sql = "INSERT INTO SICAESaldosMonedaNacional(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & VCantidades(40) & ", " & VSaldoFinal & ")"
                       Else
                          
                          Sql = "UPDATE SICAESaldosMonedaNacional SET SaldoInicial = " & VCantidades(40) & ", " & _
                                                                     "SaldoFinal = " & VSaldoFinal & " " & _
                                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Fecha = '" & VFechaBuscar & "'"
                       End If
                       SCONEXION.Execute (Sql)
                   Next IDias
                   '----- Valido Saldos en Cero
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                       "Fecha = '" & Format(Fecha(2).Text, "yyyymmdd") & "'"
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = True Then
                      Sql = "INSERT INTO SICAESaldosMonedaNacional(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", '" & Format(Fecha(2).Text, "yyyymmdd") & "', " & Val(Format(Campo(0).Text, "00000000000000.00")) & ", 0)"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Guardo Fechas de Corte del Control de Saldos de Moneda Nacional
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & NoSucursalGLOBAL
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = True Then
                      Sql = "INSERT INTO SICAESaldosControl(NoSucursal, FechaCorteCartera, FechaCorteDolares, FechaCorteMonedaNacional, FechaInicioMonedaNacional, SaldoInicialMonedaNacional, SaldoInicialDolares) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", ' ', ' ', '" & Format(Fecha(2).Text, "yyyymmdd") & "', '" & Format(Fecha(3).Text, "yyyymmdd") & "', " & Val(Format(Campo(0).Text, "00000000000000.00")) & ", 0)"
                   Else
                      Sql = "UPDATE SICAESaldosControl SET FechaCorteMonedaNacional = '" & Format(Fecha(2).Text, "yyyymmdd") & "', " & _
                                                          "FechaInicioMonedaNacional = '" & Format(Fecha(3).Text, "yyyymmdd") & "', " & _
                                                          "SaldoInicialMonedaNacional = " & Val(Format(Campo(0).Text, "00000000000000.00")) & " " & _
                                                          "WHERE NoSucursal = " & NoSucursalGLOBAL
                   End If
                   SCONEXION.Execute (Sql)
                End If
                '----- Despliego Proceso Terminado
                Mensaje "El Proceso de Generación de Saldos terminó Exitosamente"
                Avance.Cls
                Fecha(0).Enabled = True
                Fecha(1).Enabled = True
                Fecha(2).Enabled = True
                Fecha(3).Enabled = True
                CatFechas(0).Enabled = True
                CatFechas(1).Enabled = True
                CatFechas(2).Enabled = True
                CatFechas(3).Enabled = True
                Campo(0).Enabled = True
                Campo(1).Enabled = True
                Saldos(0).Enabled = True
                Saldos(1).Enabled = True
                Saldos(2).Enabled = True
                Mnu_Principal.Enabled = True
                Toolbar1.Buttons(1).Enabled = True
                Toolbar1.Buttons(2).Enabled = True
                Screen.MousePointer = 0
                Saldos(0).SetFocus
           
           Case Is = 2
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Saldos_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Generación de Saldos
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub

