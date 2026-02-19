VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasFoliosCopiar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Folios: Copiar un Nuevo Folio"
   ClientHeight    =   5445
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010101.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5445
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   34
      Top             =   4680
      Width           =   8775
      Begin VB.Label LTipoPrestamo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   660
         TabIndex        =   35
         Top             =   240
         Width           =   7695
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   8775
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
         TabIndex        =   6
         Top             =   300
         Width           =   4815
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Left            =   2100
         TabIndex        =   4
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   2955
      Left            =   60
      TabIndex        =   1
      Top             =   1740
      Width           =   8775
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
         Left            =   3540
         TabIndex        =   32
         Top             =   1740
         Width           =   795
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
         Left            =   6900
         TabIndex        =   29
         Top             =   1740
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
         Left            =   6900
         TabIndex        =   28
         Top             =   2100
         Width           =   1755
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
         Left            =   3540
         TabIndex        =   26
         Top             =   2460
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
         Left            =   3540
         TabIndex        =   24
         Top             =   2100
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
         Left            =   3540
         TabIndex        =   22
         Top             =   1380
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
         Left            =   3540
         TabIndex        =   20
         Top             =   1020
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
         Left            =   7500
         TabIndex        =   19
         Top             =   300
         Width           =   1155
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
         Left            =   6900
         TabIndex        =   18
         Top             =   1020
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
         Left            =   6900
         TabIndex        =   17
         Top             =   1380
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
         Left            =   1320
         TabIndex        =   16
         Top             =   1380
         Width           =   1275
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5460
         TabIndex        =   15
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   14
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5460
         TabIndex        =   13
         Top             =   1080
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
         Left            =   1320
         TabIndex        =   11
         Top             =   1020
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
         Left            =   1320
         TabIndex        =   9
         Top             =   660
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
         Left            =   1320
         TabIndex        =   7
         Top             =   300
         Width           =   6075
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   2760
         TabIndex        =   21
         Top             =   1080
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2760
         TabIndex        =   23
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Próximo Vencimiento:"
         Height          =   195
         Index           =   6
         Left            =   1320
         TabIndex        =   25
         Top             =   2160
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Próximo Importe de Pago:"
         Height          =   195
         Index           =   7
         Left            =   1320
         TabIndex        =   27
         Top             =   2520
         Width           =   2535
      End
      Begin VB.Label Label9 
         Caption         =   "Boleta:"
         Height          =   195
         Index           =   8
         Left            =   5460
         TabIndex        =   30
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   9
         Left            =   5460
         TabIndex        =   31
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "No. Pago Próximo:"
         Height          =   195
         Index           =   10
         Left            =   1320
         TabIndex        =   33
         Top             =   1800
         Width           =   2595
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   1588
      ButtonWidth     =   3281
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Copia un Nuevo Folio de Boleta"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   17
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   5940
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   17
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":3FB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":4408
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010101.frx":4CE2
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
Attribute VB_Name = "MBUtileriasFoliosCopiar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasFoliosCopiar
'   ARCHIVO     : SisCasaEmpeño0208010101.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: FOLIOS: COPIAR UN NUEVO FOLIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 23-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VProximoVencimiento As String
Dim VClienteIdentificacion As String
Dim FolioSiguiente As Long
Dim VTipoPrestamo As String
Dim VCategoria As Integer
Dim VUsuario As String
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
                VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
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
                            Mensaje "La Boleta está Cancelada por Asignación de Nuevo Folio": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CI"
                            Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CV"
                            Mensaje "La Boleta está Cancelada Virtualmente": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                End Select
                '----- Valido que no esté Reportada
                If ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                   MensajeError "La Boleta está REPORTADA movimiento NO procede"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que no se haya hecho ningún Pago en TRADICIONAL
                If EsBoletaSinPagosTradicional(NoSucursalGLOBAL, Val(Campo(0).Text)) = "N" And VTipoPrestamo = "TR" Then
                   Mensaje "Este Movimiento NO procede debido a que la boleta tiene al menos un Refrendo Efectuado"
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
                '----- Valido si la Boleta está Pagada o NO
                If ExisteReportePagado(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                   LEstatus.Caption = "PAGADA"
                Else
                   LEstatus.Caption = "NO PAGADA"
                End If
                '----- Valido si ya esta Reportada
                If ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                   LBoleta.Caption = "REPORTADA"
                Else
                   LBoleta.Caption = "NO REPORTADA"
                End If
                '----- Desactivo Campo de Captura
                Campo(0).Enabled = False
                Campo(0).BackColor = WHITE
                Exit Sub
             Else
                Limpiar
                MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Campo(0).SetFocus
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
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Inicializo Valores
    Limpiar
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
                '----- Asignar Nuevo Folio
                If Siono("Desea Asignar un Nuevo Folio a la Boleta ?") = True Then
                   Screen.MousePointer = 11
                   If VTipoPrestamo = "PF" Then
                      '*********************
                      '*                   *
                      '*     P A G O S     *
                      '*                   *
                      '*********************
                      '----- Obtengo Nuevo Folio
                      FolioSiguiente = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
                      '----- Copio Boleta anterior a la Nueva
                      Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                            "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, TipoPrestamo, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, 'PE' AS Dato04, NoUsuario, 0 AS Dato06, ' ' AS Dato07, ' ' AS Dato08, 0 AS Dato09, ' ' AS Dato10, ' ' AS Dato11, 0 AS Dato12, ' ' AS Dato13, 0 AS Dato14, 0 AS Dato15, '*' AS Dato16, ' ' AS Dato17, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, " & _
                            "Descripcion08, NoTipoAparato, SistemaTradicional, Caja, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato18, Cambiate, DiasRegalo, 'NO' AS Dato19, 0 AS Dato20, 0 AS Dato21, '*' AS Dato22, ' ' AS Dato23, 0 AS Dato24, 0 AS Datos25, NoPromocion, '" & DeterminaHoraServidor() & "' AS Dato26, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil " & _
                            "FROM SICAEBoletas " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                  "TipoPrestamo = 'PF'"
                      SCONEXION.Execute (Sql)
                      '------ Copio Cotización de Boleta
                      Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03 FROM SICAEBoletasCotizacionOro " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Copio Movimientos de Caja
                      Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, TipoPrestamo, NoPago, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, TipoPrestamo, NoPago, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato05, TotalPagado, TotalRecibido, " & NumeroCAJA & " AS Dato06, '" & DeterminaHoraServidor() & "' AS Dato07 FROM SICAEMovimientosCaja " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & Val(Campo(0).Text) & " AND TipoPrestamo = 'PF'"
                      SCONEXION.Execute (Sql)
                      '----- Copio Pagos
                      Sql = "INSERT INTO SICAEPagosFijos(NoSucursal, Folio, NoPago, FechaVencimiento, SaldoInicial, Interes, InteresSinIVA, IVAInteres, Capital, SaldoFinal, PagoFijo, Estatus, FechaAlta, PAlmacenaje, PAdministracion, PCustodia, PInteresDividido, PIvaInteres) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, NoPago, FechaVencimiento, SaldoInicial, Interes, InteresSinIVA, IVAInteres, Capital, SaldoFinal, PagoFijo, Estatus, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03, " & _
                            "PAlmacenaje, PAdministracion, PCustodia, PInteresDividido, PIvaInteres " & _
                            "FROM SICAEPagosFijos " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                  "Folio = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Guardo Boleta por Imprimir
                      Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'PF')"
                      SCONEXION.Execute (Sql)
                      '----- Cancelo SICAEBoletas
                      Sql = "UPDATE SICAEBoletas SET Estatus = 'CN', " & _
                                                    "NoAutorizoCancelar = " & NoUsuarioGLOBAL & ", " & _
                                                    "MotivoCancelar = 'CANCELACION DE BOLETA POR ASIGNACION DE NUEVO FOLIO', " & _
                                                    "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Cancelo SICAEPagosFijos
                      Sql = "UPDATE SICAEPagosFijos SET Estatus = 'CN' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "Folio = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Cancelo SICAEMovimientosCaja
                      Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "MotivoCancelacion = 'CANCELACION DE BOLETA POR ASIGNACION DE NUEVO FOLIO' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "Folio = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Imprimo Ticket de Nuevo Folio
                      If ConTICKET = "SI" Then
                         ImprimeTicketBoleta FolioSiguiente, Val(Campo(0).Text)
                         '----- Imprimo el Ticket de Aparatos
                         If VCategoria = 5 Then
                            '----- Obtengo Datos de la Boleta
                            Set D7 = New ADODB.Recordset
                            Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & FolioSiguiente
                            D7.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                            '----- Verifico si hay Boleta
                            If Datavacio(D7, "") = False Then
                               VUsuario = IIf(IsNull(D1!NoUsuario), "", DameUsuario(D1!NoUsuario))
                               ImprimeTicketAparato FolioSiguiente, DameDescripcionTipoAparato(D7!NoTipoAparato), D7!Descripcion01, D7!Descripcion02, D7!Descripcion03, D7!Prestamo, D7!Interes, D7!Prestamo + D7!Interes, "PF", 0, 0, D7!Descripcion08
                            End If
                         End If
                      End If
                   Else
                      '*********************************
                      '*                               *
                      '*     T R A D I C I O N A L     *
                      '*                               *
                      '*********************************
                      '----- Obtengo Nuevo Folio
                      FolioSiguiente = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
                      '----- Copio Boleta anterior a la Nueva
                      Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                            "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, TipoPrestamo, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, 'PE' AS Dato04, NoUsuario, 0 AS Dato06, ' ' AS Dato07, ' ' AS Dato08, 0 AS Dato09, ' ' AS Dato10, ' ' AS Dato11, 0 AS Dato12, ' ' AS Dato13, 0 AS Dato14, 0 AS Dato15, '*' AS Dato16, ' ' AS Dato17, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, " & _
                            "Descripcion08, NoTipoAparato, SistemaTradicional, Caja, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato18, Cambiate, DiasRegalo, 'NO' AS Dato19, 0 AS Dato20, 0 AS Dato21, '*' AS Dato22, ' ' AS Dato23, 0 AS Dato24, 0 AS Dato25, NoPromocion, '" & DeterminaHoraServidor() & "' AS Dato26, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil " & _
                            "FROM SICAEBoletas " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                  "TipoPrestamo = 'TR'"
                      SCONEXION.Execute (Sql)
                      '------ Copio Cotización de Boleta
                      Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03 FROM SICAEBoletasCotizacionOro " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Copio Movimientos de Caja
                      Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, TipoPrestamo, NoPago, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, TipoPrestamo, NoPago, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato05, TotalPagado, TotalRecibido, " & NumeroCAJA & " AS Dato06, '" & DeterminaHoraServidor() & "' AS Dato07 FROM SICAEMovimientosCaja " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & Val(Campo(0).Text) & " AND TipoPrestamo = 'TR'"
                      SCONEXION.Execute (Sql)
                      '----- Genero Primer Refrendo
                      Sql = "INSERT INTO SICAEBoletasTradicional(NoSucursal, Folio, Refrendo, FechaMovimiento, FechaVencimiento, DiasReales, Capital, Interes, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, FechaAlta, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres) " & _
                            "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, Refrendo, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03, FechaVencimiento, DiasReales, Capital, Interes, Estatus, " & NoUsuarioGLOBAL & " AS Dato04, 0 AS Dato05, '*' AS Dato06, ' ' AS Dato07, ' ' AS Dato08, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato09, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres " & _
                            "FROM SICAEBoletasTradicional " & _
                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                  "Refrendo = 1"
                      SCONEXION.Execute (Sql)
                      '----- Guardo Boleta por Imprimir
                      Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR')"
                      SCONEXION.Execute (Sql)
                      '----- Cancelo Boleta Original
                      Sql = "UPDATE SICAEBoletas SET Estatus = 'CN', " & _
                                                    "NoAutorizoCancelar = " & NoUsuarioGLOBAL & ", " & _
                                                    "MotivoCancelar = 'CANCELACION DE BOLETA POR ASIGNACION DE NUEVO FOLIO', " & _
                                                    "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                          "TipoPrestamo = 'TR'"
                      SCONEXION.Execute (Sql)
                      '----- Cancelo Refrendo de Boleta Origianl
                      Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'CN' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                    "Folio = " & Val(Campo(0).Text)
                      SCONEXION.Execute (Sql)
                      '----- Cancelo Movimiento en Caja de Boleta Original
                      Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                                          "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                          "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                          "MotivoCancelacion = 'CANCELACION DE BOLETA POR ASIGNACION DE NUEVO FOLIO' " & _
                                                          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & Val(Campo(0).Text) & " AND TipoPrestamo = 'TR'"
                      SCONEXION.Execute (Sql)
                      '----- Imprimo el Ticket de Aparatos
                      If ConTICKET = "SI" Then
                         If VCategoria = 5 Then
                            '----- Obtengo Datos de la Boleta
                            Set D2 = New ADODB.Recordset
                            Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & FolioSiguiente
                            D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                            '----- Verifico si hay Boleta
                            If Datavacio(D2, "") = False Then
                               VUsuario = IIf(IsNull(D1!NoUsuario), "", DameUsuario(D1!NoUsuario))
                               ImprimeTicketAparato FolioSiguiente, DameDescripcionTipoAparato(D2!NoTipoAparato), D2!Descripcion01, D2!Descripcion02, D2!Descripcion03, D2!Prestamo, D2!Interes, D2!Prestamo + D2!Interes, "TR", 0, 0, D2!Descripcion08
                            End If
                         End If
                      End If
                   End If
                End If
                '----- Despliego el Número de Folio Asignado
                Screen.MousePointer = 0
                MBMuestraBoleta.LTitulo.Caption = "El Número de Folio asignado a la Boleta es"
                MBMuestraBoleta.LBoleta.Caption = FolioSiguiente
                MBMuestraBoleta.Show 1
           
           Case Is = 2
                Limpiar
                Campo(0).Enabled = True
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 3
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
           Case Is = 1  '----- Copiar un Nuevo Folio
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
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
    LProximoVencimiento.Caption = ""
    LProximoPago.Caption = ""
    LBoleta.Caption = ""
    LEstatus.Caption = ""
    LNoPago.Caption = ""
    Campo(0).Text = ""
    Campo(0).BackColor = YELLOW
End Sub
Private Sub ImprimeTicketAparato(F As Long, T1 As String, T2 As String, T3 As String, T4 As String, P As Double, C As Double, T As Double, TP As String, PF As Double, UP As Double, Cara As String)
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 27
    Printer.Print " " + AjustaCentro("BOLETA", 10)
    Printer.Print " " + AjustaCentro(Trim(Str(F)), 10)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 17
    Printer.Print " " + AjustaIzq(T1, 16)
    Printer.Print " " + AjustaIzq(T2, 16)
    Printer.Print " " + AjustaIzq(T3, 16)
    Printer.Print " " + AjustaIzq(T4, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " " + Mid(Cara, 1, 30)
    If Val(Len(Mid(Cara, 31, 30))) <> 0 Then
       Printer.Print " " + Mid(Cara, 31, 30)
    End If
    If Val(Len(Mid(Cara, 61, 30))) <> 0 Then
       Printer.Print " " + Mid(Cara, 61, 30)
    End If
    If Val(Len(Mid(Cara, 91, 30))) <> 0 Then
       Printer.Print " " + Mid(Cara, 91, 30)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(T, "$#,###,##0.00"), 13)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " CAJA : " + AjustaIzq(VUsuario, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.FontBold = False
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketBoleta(F As Long, BA As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("BOLETA " & F, 16)
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " Pago   F. Vence     Importe  "
    Printer.Print " ----- ----------- -----------"
    '----- Imprimo Pagos
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Folio = " & F & " ORDER BY NoPago"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       D0.MoveFirst
       While Not D0.EOF
             '----- Imprimo Pago
             Printer.Print " " + Format(D0!NoPago, "00") + "/" + Format(LPagos.Caption, "00") + " " + Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") + " " + AjustaDer(Format(D0!PagoFijo, "$###,##0.00"), 11)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " "
    Printer.Print " ASIGNACION DE NUEVO FOLIO"
    Printer.Print " PROVIENE DE BOLETA: " & BA
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    Printer.Print " " + AjustaCentro("¡Que tenga un bonito día!", 30)
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub



