VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasProcesosReporteExtravio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Procesos: Reportes de Extravío"
   ClientHeight    =   5745
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8940
   Icon            =   "SisCasaEmpeño0208010801.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   8940
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   36
      Top             =   4980
      Width           =   8835
      Begin VB.Label LTipoPrestamo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   11.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   660
         TabIndex        =   37
         Top             =   240
         Width           =   7695
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   8835
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   720
         TabIndex        =   0
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label LFechaPago 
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
         Left            =   3840
         TabIndex        =   7
         Top             =   300
         Width           =   4815
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Left            =   2100
         TabIndex        =   5
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio:"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3255
      Left            =   60
      TabIndex        =   2
      Top             =   1740
      Width           =   8835
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1380
         TabIndex        =   1
         Top             =   2760
         Width           =   7335
      End
      Begin VB.Label LNoPago 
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
         Left            =   3600
         TabIndex        =   34
         Top             =   1680
         Width           =   795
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
         Left            =   6960
         TabIndex        =   32
         Top             =   2040
         Width           =   1755
      End
      Begin VB.Label LBoleta 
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
         Left            =   6960
         TabIndex        =   30
         Top             =   1680
         Width           =   1755
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   180
         TabIndex        =   29
         Top             =   2820
         Width           =   2115
      End
      Begin VB.Label LProximoPago 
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
         Left            =   3600
         TabIndex        =   27
         Top             =   2400
         Width           =   1755
      End
      Begin VB.Label LProximoVencimiento 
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
         Left            =   3600
         TabIndex        =   25
         Top             =   2040
         Width           =   1755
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
         Left            =   3600
         TabIndex        =   23
         Top             =   1320
         Width           =   1755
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
         Left            =   3600
         TabIndex        =   21
         Top             =   960
         Width           =   1755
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
         Left            =   7740
         TabIndex        =   20
         Top             =   240
         Width           =   975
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
         Left            =   6960
         TabIndex        =   19
         Top             =   960
         Width           =   615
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
         Left            =   6960
         TabIndex        =   18
         Top             =   1320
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
         Left            =   1380
         TabIndex        =   17
         Top             =   1320
         Width           =   1275
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5520
         TabIndex        =   16
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   15
         Top             =   1380
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5520
         TabIndex        =   14
         Top             =   1020
         Width           =   1335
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
         Left            =   1380
         TabIndex        =   12
         Top             =   960
         Width           =   1275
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
         Left            =   1380
         TabIndex        =   10
         Top             =   600
         Width           =   7335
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
         Left            =   1380
         TabIndex        =   8
         Top             =   240
         Width           =   6255
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   9
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   2820
         TabIndex        =   22
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2820
         TabIndex        =   24
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Próximo Vencimiento:"
         Height          =   195
         Index           =   6
         Left            =   1380
         TabIndex        =   26
         Top             =   2100
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Próximo Pago:"
         Height          =   195
         Index           =   7
         Left            =   1380
         TabIndex        =   28
         Top             =   2460
         Width           =   2535
      End
      Begin VB.Label Label9 
         Caption         =   "Boleta:"
         Height          =   195
         Index           =   8
         Left            =   5520
         TabIndex        =   31
         Top             =   1740
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   9
         Left            =   5520
         TabIndex        =   33
         Top             =   2100
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "No. Pago Próximo:"
         Height          =   195
         Index           =   10
         Left            =   1380
         TabIndex        =   35
         Top             =   1740
         Width           =   2595
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   8940
      _ExtentX        =   15769
      _ExtentY        =   1588
      ButtonWidth     =   3043
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "  F5 Genera Reporte  "
            Object.ToolTipText     =   "Genera Reporte por Extravío"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Quita Reporte"
            Object.ToolTipText     =   "Quita Reporte por Extravío"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Clientes"
            Object.ToolTipText     =   "Catálogo de Clientes"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F8 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   16
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   480
      Top             =   6420
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   18
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":4E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":516A
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010801.frx":5484
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Genera Reporte"
         Index           =   1
         Shortcut        =   {F5}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Quita Reporte"
         Index           =   2
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Catálogo de Clientes"
         Index           =   3
         Shortcut        =   {F7}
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
Attribute VB_Name = "MBUtileriasProcesosReporteExtravio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasProcesosReporteExtravio
'   ARCHIVO     : SisCasaEmpeño0208010801.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PROCESOS: REPORTES DE EXTRAVIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCostoReporte As Double
Dim VEstatusBoleta As String
Dim VProximoVencimiento As String
Dim VFechaBoleta As String
Dim VClienteIdentificacion As String
Dim ReportePAGADO As String
Dim FolioPago As Long
Dim VTipoPrestamo As String
Dim NoUsuarioCAJA As Integer
Dim VCambio As Double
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
          If Val(Campo(0).Text) <> 0 Then
             '----- Verifico si existe la Boleta
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                    "Folio = " & Val(Campo(0).Text)
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             '----- Cargo Datos de la Boleta
             If Datavacio(D1, "") = False Then
                VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
                VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
                VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
                Select Case VEstatusBoleta
                       Case Is = "EN"
                            Mensaje "La Boleta está Adjudicada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "LI"
                            Mensaje "La Boleta está Liquidada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "RE"
                            Mensaje "La Boleta está Refrendada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "AC"
                            Mensaje "La Boleta está Liquidada por Abono a Capital": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CA"
                            Mensaje "La Boleta está Cancelada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CN"
                            Mensaje "La Boleta está Cancelada por Asingación de Nuevo Folio": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CI"
                            Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CV"
                            Mensaje "La Boleta está Cancelada Virtualmente": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                End Select
                '----- Despliego Tipo de Prestamo
                If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
                '----- Despliego valores de la Boleta
                LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
                LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
                LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
                LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
                LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
                '----- Separo Letreros de Pagos y Tradicional
                If VTipoPrestamo = "PF" Then
                   '----- Pagos
                   LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                   LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                   '----- Determino Próximo Vencimiento
                   ProximoPago = 0: ProximoImporte = ""
                   VProximoVencimiento = DameProximoVencimiento(NoSucursalGLOBAL, Val(Campo(0).Text))
                   LProximoVencimiento.Caption = VProximoVencimiento
                   LProximoPago.Caption = ProximoImporte
                   LNoPago.Caption = ProximoPago
                Else
                   '----- Tradicional
                   ProximoPago = 0
                   LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                   LPagos.Caption = 1
                   LProximoVencimiento.Caption = Format(DameFechaVencimientoMetodoTradicional(NoSucursalGLOBAL, Val(Campo(0).Text)), "dd-mmm-yyyy")
                   LProximoPago.Caption = Format(DameProximoPagoTradicional(NoSucursalGLOBAL, Val(Campo(0).Text)), "$###,###,##0.00")
                   LNoPago.Caption = ProximoPago
                End If
             Else
                Limpiar
                MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido si la Boleta está Pagada o NO
             If ExisteReportePagado(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                LEstatus.Caption = "PAGADA"
             Else
                LEstatus.Caption = "NO PAGADA"
             End If
             '----- Valido si ya esta Reportada
             If ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                LBoleta.Caption = "REPORTADA"
                Toolbar1.Buttons(1).Enabled = False
                Campo(0).Enabled = False
                Campo(0).BackColor = WHITE
                LMotivo.Visible = True
                Campo(1).Visible = True
                Campo(1).SetFocus
                Exit Sub
             Else
                LBoleta.Caption = "NO REPORTADA"
                Toolbar1.Buttons(2).Enabled = False
                Campo(0).Enabled = False
                Campo(0).BackColor = WHITE
                Exit Sub
             End If
          Else
             Campo(0).SetFocus
             Exit Sub
          End If
          Sendkeys "{Tab}"
       End If
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 60
    '----- Obtengo Parámetros del Sistema
    ObtengoParametros
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Limpiar
                   Campo(0).Enabled = True
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que la Boleta NO esté Reportada
                If ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                   MensajeError "La Boleta YA esta Reportada"
                   Limpiar
                   Campo(0).Enabled = True
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Reporte
                If Siono("Desea Confirmar el Reporte por Extravío ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cobrar el Reporte de Extravío
                   CantidadPASO = 0
                   If Siono("Realizar Pago del Reporte en este Momento ?") = True Then
                      '----- Acepto Pago
                      ReportePAGADO = "S"
                      MBAceptarPago.LTotal.Caption = Format(VCostoReporte, "$##,##0.00")
                      MBAceptarPago.Show 1
                      '----- Valido Pago
                      If CantidadPASO < VCostoReporte Then
                         Mensaje "El Importe Recibido es menor del Costo del Reporte"
                         Limpiar
                         Campo(0).SetFocus
                         Exit Sub
                      End If
                      '----- Calculo Cambio
                      VCambio = CantidadPASO - VCostoReporte
                      '----- Guardo Pago de Reporte de Extravío
                      FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 3, " & VCostoReporte & ", " & VCostoReporte & ", 0, '*', 0, 'A', " & NoUsuarioGLOBAL & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                   Else
                      ReportePAGADO = "N"
                   End If
                   '----- Valido si la Boleta está REPORTADA el mismo día
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAEBoletasReportadas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "Folio = " & Val(Campo(0).Text)
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = True Then
                      '----- Genero REPORTE DE EXTRAVIO por PRIMERA VEZ
                      Sql = "INSERT INTO SICAEBoletasReportadas(NoSucursal, Folio, FechaReporte, NoUsuario, FechaTermino, MotivoTermino, FechaQuitoReporte, MotivoQuitoReporte, NoAutorizoQuitoReporte, Estatus, Pagado) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & Val(Campo(0).Text) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & NoUsuarioGLOBAL & ", ' ', '*', ' ', '*', 0, 'A', '" & ReportePAGADO & "')"
                   Else
                      '----- Solamente se Actualiza REPORTE DE EXTRAVIO
                      Sql = "UPDATE SICAEBoletasReportadas SET FechaReporte = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                              "NoUsuario = " & NoUsuarioGLOBAL & ", " & _
                                                              "FechaTermino = ' ', " & _
                                                              "MotivoTermino = '*', " & _
                                                              "FechaQuitoReporte = ' ', " & _
                                                              "MotivoQuitoReporte = '*', " & _
                                                              "NoAutorizoQuitoReporte = 0, " & _
                                                              "Estatus = 'A', " & _
                                                              "Pagado = '" & ReportePAGADO & "' " & _
                                                              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "Folio = " & Val(Campo(0).Text)
                   End If
                   SCONEXION.Execute (Sql)
                   '----- Imprimo el Ticket del Reporte por Extravío
                   If ConTICKET = "SI" Then
                      ImprimeTicketReporteExtravio Val(Campo(0).Text)
                   End If
                   '----- Valido si Capturo Denominación
                   If ReportePAGADO = "S" Then
                      '----- Captura Denominación de BILLETE / MONEDA
                      CantidadImportePASO = Val(Format(CantidadPASO, "00000000000000.00"))
                      CambioPASO = 0
                      If VCambio <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
                      NoCajaPASO = NumeroCAJA
                      ProvienePASO = "REPORTE DE EXTRAVIO"
                      TipoPASO = "ENTRADA"
                      SignoPASO = "+"
                      FolioMovimientoPASO = Val(Campo(0).Text)
                      PagoPASO = 0
                      MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                      MBCapturaDenominacion.LImporte.Caption = Format(CantidadPASO, "$###,##0.00")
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
                   Screen.MousePointer = 0
                End If
           
           Case Is = 2
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que la Boleta esté Reportada
                If ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text)) = "N" Then
                   MensajeError "La Boleta NO tiene ningún Reporte por Extravío"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que se haya capturado el motivo por el cual se quita el reporte de extravío
                If Len(Trim(Campo(1).Text)) = 0 Then
                   MensajeError "Favor de Capturar el motivo por el cual se quita el reporte"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para quitar Reporte por Extravío
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Reportes"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Quitar el Reporte de Extravío"
                   Exit Sub
                End If
                '----- Confirmar Quitar Reporte
                If Siono("Desea QUITAR el Reporte por Extravío ?") = True Then
                   '----- Cobro el Reporte de Extravío en caso de estar Pendiente
                   If LEstatus.Caption = "NO PAGADA" Then
                      '----- Acepto Pago
                      ReportePAGADO = "S"
                      CantidadPASO = 0
                      MBAceptarPago.LTotal.Caption = Format(VCostoReporte, "$##,##0.00")
                      MBAceptarPago.Show 1
                      '----- Valido Pago
                      If CantidadPASO < VCostoReporte Then
                         Mensaje "El Importe Recibido es MENOR del Costo del Reporte"
                         Limpiar
                         Campo(0).SetFocus
                         Exit Sub
                      End If
                      '----- Calculo Cambio
                      VCambio = CantidadPASO - VCostoReporte
                      '----- Pido Caja para cobro del Reporte de Extravío
                      UsuarioPASO = ""
                      MBCapturaCaja.Show 1
                      If UsuarioPASO = "" Then
                         Limpiar
                         Campo(0).SetFocus
                         Exit Sub
                      End If
                      NoUsuarioCAJA = DameNumeroUsuario(UsuarioPASO)
                      '----- Guardo Pago de Reporte de Extravío
                      FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 3, " & VCostoReporte & ", " & VCostoReporte & ", 0, '*', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                      '----- Captura Denominación de BILLETE / MONEDA
                      CantidadImportePASO = Val(Format(CantidadPASO, "00000000000000.00"))
                      CambioPASO = 0
                      If VCambio <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
                      NoCajaPASO = NumeroCAJA
                      ProvienePASO = "REPORTE DE EXTRAVIO"
                      TipoPASO = "ENTRADA"
                      SignoPASO = "+"
                      FolioMovimientoPASO = Val(Campo(0).Text)
                      PagoPASO = 0
                      MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                      MBCapturaDenominacion.LImporte.Caption = Format(CantidadPASO, "$###,##0.00")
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
                      '----- Imprimo Ticket de Pago de Reporte de Extravío
                      If ConTICKET = "SI" Then
                         ImprimeTicketPagoReporteExtravio
                      End If
                   End If
                   '----- Quito Reporte
                   Sql = "UPDATE SICAEBoletasReportadas SET FechaQuitoReporte = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                           "MotivoQuitoReporte = '" & Campo(1).Text & "', " & _
                                                           "NoAutorizoQuitoReporte = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                           "Estatus = 'Q', " & _
                                                           "Pagado = 'S' " & _
                                                           "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                 "Estatus = 'A'"
                   SCONEXION.Execute (Sql)
                   Screen.MousePointer = 0
                End If
                
           Case Is = 3
                '----- Mantenimiento al Catálogo de Clientes
                ClienteEDICION = False
                AltaClienteNUEVO = False
                NombreClienteNUEVO = ""
                NumeroClienteEDICION = 0
                MBCatalogosClientes.Show 1
                Exit Sub
                
           Case Is = 4
                '----- Limpiar Datos
                Limpiar
                Campo(0).Enabled = True
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 5
                Unload Me
                Exit Sub
    End Select
    '----- Limpio Campos
    Limpiar
    Campo(0).Enabled = True
    Campo(0).SetFocus
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Generar Reporte por Extravío
                Opciones_Click 1
           Case Is = 2  '----- Quitar Reporte por Extravío
                Opciones_Click 2
           Case Is = 3  '----- Catálogo de Clientes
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
       VCostoReporte = IIf(IsNull(D0!CostoReporte), 0, D0!CostoReporte)
    Else
       VCostoReporte = 0
    End If
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    NoUsuarioCAJA = 0
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LFechaBoleta.Caption = ""
    LProximoVencimiento.Caption = ""
    LProximoPago.Caption = ""
    LBoleta.Caption = ""
    LEstatus.Caption = ""
    LNoPago.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    ReportePAGADO = "N"
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Campo(0).BackColor = YELLOW
    LMotivo.Visible = False
    Campo(1).Visible = False
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketReporteExtravio(F As Long)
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
    Printer.Print " " + AjustaCentro("REPORTE POR EXTRAVIO", 20)
    If VTipoPrestamo = "PF" Then
       Printer.Print " " + AjustaCentro("BOLETA DE PAGOS", 20)
    Else
       Printer.Print " " + AjustaCentro("BOLETA TRADICIONAL", 20)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("BOLETA " & F, 16)
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " FECHA BOLETA : " + LFechaBoleta.Caption
    Printer.Print " PLAZO        : " + LMeses.Caption
    Printer.Print " TIPO DE PAGO : " + LPeriodo.Caption
    Printer.Print " NUM. DE PAGOS: " + LPagos.Caption
    Printer.Print " "
    Printer.Print "   AL MOMENTO DE LIQUIDAR  SU"
    Printer.Print "   BOLETA, FAVOR DE PRESENTAR"
    Printer.Print "   UNA IDENTIFICACION OFICIAL"
    Printer.Print " "
    If ReportePAGADO = "S" Then
       Printer.Print AjustaCentro("=== REPORTE PAGADO ===", 30)
    Else
       Printer.Print AjustaCentro("=REPORTE PENDIENTE DE PAGO=", 30)
    End If
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    Printer.Print " " + AjustaCentro(Trim(LIdentificacion.Caption), 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    '----- Impresión del Segundo Ticket
    If CantidadPASO <> 0 Then
       If CorteTicketGLOBAL = "SI" Then
          Printer.EndDoc
       Else
          Printer.Print " ": Printer.Print " ": Printer.Print " ": Printer.Print " "
       End If
       Printer.FontName = "Courier New"
       Printer.Print " TOTAL PAGADO:     " + AjustaDer(Format(VCostoReporte, "$###,##0.00"), 11)
       Printer.Print " IMPORTE RECIBIDO: " + AjustaDer(Format(CantidadPASO, "$###,##0.00"), 11)
       Printer.Print " CAMBIO:           " + AjustaDer(Format(CantidadPASO - VCostoReporte, "$###,##0.00"), 11)
    End If
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketPagoReporteExtravio()
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Impresión del Segundo Ticket
    Printer.FontName = "Courier New"
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " TOTAL PAGADO:     " + AjustaDer(Format(VCostoReporte, "$###,##0.00"), 11)
    Printer.Print " IMPORTE RECIBIDO: " + AjustaDer(Format(CantidadPASO, "$###,##0.00"), 11)
    Printer.Print " CAMBIO:           " + AjustaDer(Format(CantidadPASO - VCostoReporte, "$###,##0.00"), 11)
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

