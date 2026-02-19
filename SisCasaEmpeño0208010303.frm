VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasAdjudicacionHabilitacion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Adjudicación: Habilitación"
   ClientHeight    =   7650
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10725
   Icon            =   "SisCasaEmpeño0208010303.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7650
   ScaleWidth      =   10725
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   31
      Top             =   6900
      Width           =   10635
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
         Left            =   240
         TabIndex        =   32
         Top             =   240
         Width           =   10035
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   10635
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1200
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
         Left            =   4320
         TabIndex        =   7
         Top             =   300
         Width           =   6135
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Habilitación:"
         Height          =   195
         Left            =   2640
         TabIndex        =   5
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio Boleta:"
         Height          =   195
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   5175
      Left            =   60
      TabIndex        =   2
      Top             =   1740
      Width           =   10635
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
         Height          =   3015
         Left            =   1200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   2040
         Width           =   9315
      End
      Begin VB.Label LFechaEstatus 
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
         Left            =   8700
         TabIndex        =   30
         Top             =   1680
         Width           =   1755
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
         Left            =   1200
         TabIndex        =   28
         Top             =   1680
         Width           =   7395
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
         Left            =   6840
         TabIndex        =   26
         Top             =   1320
         Width           =   3615
      End
      Begin VB.Label LMotivo 
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   2100
         Width           =   2115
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
         Left            =   3480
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
         Left            =   3480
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
         Left            =   9240
         TabIndex        =   20
         Top             =   240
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
         Left            =   6840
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
         Left            =   8700
         TabIndex        =   18
         Top             =   960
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
         Left            =   1200
         TabIndex        =   17
         Top             =   1320
         Width           =   1395
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   7560
         TabIndex        =   16
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   15
         Top             =   1380
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5400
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
         Left            =   1200
         TabIndex        =   12
         Top             =   960
         Width           =   1395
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
         Left            =   1200
         TabIndex        =   10
         Top             =   600
         Width           =   9255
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
         Left            =   1200
         TabIndex        =   8
         Top             =   240
         Width           =   7995
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   2700
         TabIndex        =   22
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2700
         TabIndex        =   24
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Categoría:"
         Height          =   195
         Index           =   10
         Left            =   5400
         TabIndex        =   27
         Top             =   1380
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   29
         Top             =   1740
         Width           =   1335
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   10725
      _ExtentX        =   18918
      _ExtentY        =   1588
      ButtonWidth     =   3519
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          F6 Confirmar         "
            Object.ToolTipText     =   "Habilita Boleta"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos "
            ImageIndex      =   17
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   18
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   7800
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
            Picture         =   "SisCasaEmpeño0208010303.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":4B36
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":4E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":52A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010303.frx":5B7C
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
         Caption         =   "Limpiar Datos"
         Index           =   2
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   3
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasAdjudicacionHabilitacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasAdjudicacionHabilitacion
'   ARCHIVO     : SisCasaEmpeño0208010303.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: ADJUDICACION: HABILITACION
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VFechaPago As String
Dim VFechaBoleta As String
Dim VFechaAdjudicacion As String
Dim VFechaAutorizacion As String
Dim VClienteIdentificacion As String
Dim VTipoPrestamo As String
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
                '----- Valido que solo sean Boletas Adjudicadas o Canceladas
                If VEstatusBoleta = "EN" Or VEstatusBoleta = "CA" Or VEstatusBoleta = "CN" Then
                Else
                   Mensaje "La Boleta no está Adjudicada o Cancelada" & Salto & _
                           "por lo cual NO Procede la Habilitación"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Despliego Tipo de Prestamo
                If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
                '----- Despliego valores de la Boleta
                LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
                LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
                LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
                LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
                LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
                LCategoria.Caption = DameNombreCategoria(D1!NoCategoria)
                LDescripcion.Text = DameDescripcionBoleta(NoSucursalGLOBAL, Val(Campo(0).Text))
                LEstatus.Caption = DameEstatusBoleta(VEstatusBoleta)
                VFechaBoleta = IIf(IsNull(D1!FechaBoleta), "", D1!FechaBoleta)
                VFechaAdjudicacion = IIf(IsNull(D1!FechaEnajenacion), "", D1!FechaEnajenacion)
                If VEstatusBoleta = "CA" Or VEstatusBoleta = "CN" Then
                   LFechaEstatus.Caption = IIf(IsNull(D1!FechaCancelacion), "", Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy"))
                   VFechaAutorizacion = IIf(IsNull(D1!FechaCancelacion), "", D1!FechaCancelacion)
                Else
                   LFechaEstatus.Caption = IIf(IsNull(D1!FechaEnajenacion), "", Format(Mid(D1!FechaEnajenacion, 7, 2) + "/" + Mid(D1!FechaEnajenacion, 5, 2) + "/" + Mid(D1!FechaEnajenacion, 1, 4), "dd-mmm-yyyy"))
                   VFechaAutorizacion = IIf(IsNull(D1!FechaEnajenacion), "", D1!FechaEnajenacion)
                End If
                '----- Separo Letreros de Pagos y Tradicional
                If VTipoPrestamo = "PF" Then
                   '----- Pagos
                   LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                   LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                Else
                   '----- Tradicional
                   LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                   LPagos.Caption = 1
                End If
              Else
                MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Campo(0).SetFocus
                Exit Sub
              End If
              '----- Valido qie la Boleta sea de dia de hoy
              If Val(VFechaAutorizacion) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
                 Mensaje "Las Boletas Adjudicadas o Canceladas solo pueden ser Habilitadas el" & Salto & _
                         "mismo Día en que se generaron, Movimiento NO Procede"
                 Limpiar
                 Campo(0).SetFocus
                 Exit Sub
              End If
              '----- Me Posiciono en Descripción
              Campo(0).Enabled = False
              Campo(0).BackColor = WHITE
              LDescripcion.Enabled = True
              LDescripcion.SetFocus
              Exit Sub
          Else
              Campo(0).SetFocus
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Adjudicación
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub LDescripcion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub LDescripcion_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se tecleo el Folio de la Boleta por medio del Cliente
                If Len(Trim(LCliente.Caption)) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Adjudicación
                If Siono("Desea Confirmar la Habilitación de esta Boleta ?") = True Then
                   '----- Pido Autorización para la Habilitación de Boletas
                   SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                   SWAutorizado = False
                   NoUsuarioAutorizoGLOBAL = 0
                   MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Habilitación"
                   MBCapturaUsuario.Show 1
                   DoEvents
                   If SWAutorizado = False Then
                      Mensaje "Usted NO tiene permiso para Habilitar Boletas"
                      Limpiar
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                   Screen.MousePointer = 11
                   '----- Habilito Boleta Adjudicada Normal
                   If VEstatusBoleta = "EN" Then
                      '----- Cambio Boleta
                      Sql = "UPDATE SICAEBoletas SET Estatus = 'PE', " & _
                                                    "FechaEnajenacion = ' ', " & _
                                                    "NoUsuarioEnajenacion = 0, " & _
                                                    "FolioEnajenacion = 0 " & _
                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                          "Estatus = 'EN'"
                      SCONEXION.Execute (Sql)
                      '----- Reactivo PagoS o Refrendos según sea el caso
                      If VTipoPrestamo = "PF" Then
                         '----- Cambio PagoS
                         Sql = "UPDATE SICAEPagosFijos SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                               "Estatus = 'EN'"
                         SCONEXION.Execute (Sql)
                      Else
                         '----- Cambio Refrendos
                         Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                                       "Estatus = 'EN'"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Revivo ABONITO
                      ReviveABONITOSAdEx NoSucursalGLOBAL, Val(Campo(0).Text), "AD"
                      '----- Cancelo Pago Acumulado
                      Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                                "FechaMovimiento = '" & Format(FechaSISTEMA, "yyyymmdd") & "' AND " & _
                                                                                "TipoPago = 26"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Habilito Boleta Cancelada Normal
                   If VEstatusBoleta = "CA" Then
                      '----- Cambio Boleta
                      Sql = "UPDATE SICAEBoletas SET Estatus = 'PE', " & _
                                                    "NoAutorizoCancelar = 0, " & _
                                                    "MotivoCancelar = '*', " & _
                                                    "FechaCancelacion = ' ' " & _
                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                          "Estatus = 'CA'"
                      SCONEXION.Execute (Sql)
                      '----- Reactivo Pagos o Refrendos según sea el caso
                      If VTipoPrestamo = "PF" Then
                         '----- Cambio Pagos
                         Sql = "UPDATE SICAEPagosFijos SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                               "Estatus = 'CA'"
                         SCONEXION.Execute (Sql)
                      Else
                         '----- Cambio Refrendos
                         Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                                       "Estatus = 'CA'"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Cambio Movimientos de Caja
                      Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'A', " & _
                                                            "NoUsuarioCancelacion = 0, " & _
                                                            "MotivoCancelacion = '*', " & _
                                                            "FechaCancelacion = ' ' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                  "Estatus = 'C'"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Habilito Boleta Cancelada por Asignación de Nuevo Folio
                   If VEstatusBoleta = "CN" Then
                      '----- Cambio Boleta
                      Sql = "UPDATE SICAEBoletas SET Estatus = 'PE', " & _
                                                    "NoAutorizoCancelar = 0, " & _
                                                    "MotivoCancelar = '*', " & _
                                                    "FechaCancelacion = ' ' " & _
                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                          "Estatus = 'CN'"
                      SCONEXION.Execute (Sql)
                      '----- Reactivo Pagos o Refrendos según sea el caso
                      If VTipoPrestamo = "PF" Then
                         '----- Cambio Pagos
                         Sql = "UPDATE SICAEPagosFijos SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                               "Estatus = 'CN'"
                         SCONEXION.Execute (Sql)
                      Else
                         '----- Cambio Refrendos
                         Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                                       "Estatus = 'CN'"
                         SCONEXION.Execute (Sql)
                      End If
                      '----- Activar Movimiento en Caja
                      Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'A', " & _
                                                            "NoUsuarioCancelacion = 0, " & _
                                                            "MotivoCancelacion = ' ', " & _
                                                            "FechaCancelacion = ' ' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                  "Estatus = 'C'"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Boleta Habilitada
                   Mensaje "Boleta Habilitada con Exito"
                   Screen.MousePointer = 0
                End If
                '----- Limpio Campos
                Limpiar
                Campo(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Habilitación de Boletas
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LTipoPrestamo.Caption = ""
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LFechaBoleta.Caption = ""
    LDescripcion.Text = ""
    LCategoria.Caption = ""
    LEstatus.Caption = ""
    LFechaEstatus.Caption = ""
    Campo(0).Text = ""
    Campo(0).Enabled = True
    LDescripcion.Enabled = False
End Sub
