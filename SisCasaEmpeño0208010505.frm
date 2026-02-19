VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCorreccionesUsuariosNotasCredito 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Correcciones: Usuarios de Notas de Crédito"
   ClientHeight    =   6150
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8865
   Icon            =   "SisCasaEmpeño0208010505.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   8865
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   36
      Top             =   5400
      Width           =   8775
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
      Height          =   795
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   8775
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   0
         Top             =   300
         Width           =   1335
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
         Left            =   4620
         TabIndex        =   27
         Top             =   300
         Width           =   4035
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Nota:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Left            =   2940
         TabIndex        =   28
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3735
      Left            =   60
      TabIndex        =   2
      Top             =   1680
      Width           =   8775
      Begin VB.ComboBox NuevoUsuario 
         Height          =   315
         Left            =   1560
         TabIndex        =   1
         Top             =   3060
         Width           =   6915
      End
      Begin VB.Label LAutorizo 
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
         Left            =   4020
         TabIndex        =   34
         Top             =   2400
         Width           =   4635
      End
      Begin VB.Label LImporte 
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
         Left            =   4020
         TabIndex        =   32
         Top             =   2040
         Width           =   1635
      End
      Begin VB.Label LFolioBoleta 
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
         TabIndex        =   30
         Top             =   600
         Width           =   1155
      End
      Begin VB.Label Label3 
         Caption         =   "Nuevo Usuario:"
         Height          =   195
         Left            =   300
         TabIndex        =   29
         Top             =   3120
         Width           =   1695
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   120
         Top             =   2880
         Width           =   8535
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
         Left            =   1260
         TabIndex        =   25
         Top             =   1680
         Width           =   1755
      End
      Begin VB.Label LComision 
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
         Left            =   1260
         TabIndex        =   23
         Top             =   1320
         Width           =   1755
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
         Left            =   4020
         TabIndex        =   21
         Top             =   1680
         Width           =   4635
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
         Left            =   4020
         TabIndex        =   19
         Top             =   1320
         Width           =   1635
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
         Left            =   1260
         TabIndex        =   17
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
         Left            =   7500
         TabIndex        =   16
         Top             =   240
         Width           =   1155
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
         TabIndex        =   15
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
         Left            =   6900
         TabIndex        =   14
         Top             =   1320
         Width           =   1755
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5820
         TabIndex        =   13
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   5820
         TabIndex        =   12
         Top             =   1380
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
         Left            =   4020
         TabIndex        =   10
         Top             =   960
         Width           =   1635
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
         Left            =   1260
         TabIndex        =   8
         Top             =   600
         Width           =   5175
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
         Left            =   1260
         TabIndex        =   6
         Top             =   240
         Width           =   6135
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   7
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   3180
         TabIndex        =   11
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   180
         TabIndex        =   18
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   3180
         TabIndex        =   20
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   3180
         TabIndex        =   22
         Top             =   1740
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Index           =   8
         Left            =   180
         TabIndex        =   26
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión:"
         Height          =   195
         Index           =   7
         Left            =   180
         TabIndex        =   24
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Folio Boleta:"
         Height          =   195
         Index           =   2
         Left            =   6480
         TabIndex        =   31
         Top             =   660
         Width           =   1515
      End
      Begin VB.Label Label9 
         Caption         =   "Importe de la Nota de Crédito:"
         Height          =   195
         Index           =   9
         Left            =   1260
         TabIndex        =   33
         Top             =   2100
         Width           =   3015
      End
      Begin VB.Label Label9 
         Caption         =   "Quién Autorizó la Nota de Crédito:"
         Height          =   195
         Index           =   10
         Left            =   1260
         TabIndex        =   35
         Top             =   2460
         Width           =   3195
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   8865
      _ExtentX        =   15637
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Correcciones de Usuarios de Notas de Crédito"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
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
      Left            =   300
      Top             =   7500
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
            Picture         =   "SisCasaEmpeño0208010505.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":4CE2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010505.frx":55BC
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
Attribute VB_Name = "MBUtileriasCorreccionesUsuariosNotasCredito"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCorreccionesUsuariosNotasCredito
'   ARCHIVO     : SisCasaEmpeño0208010505.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CORRECCIONES: USUARIOS DE NOTAS DE CREDITO
'   FECHA INICIO: 27-FEB-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VClienteIdentificacion As String
Dim VPeriodo As Integer
Dim VTipoPrestamo As String
Dim VFolioBoleta As Long
Dim VUsuario As Integer
Dim VImporte As Double
Dim VAutorizo As String
Dim VFechaMovimiento As String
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
       If Index = 0 Then
          KeyAscii = 0
          '----- Valido si ya existe una Nota de Crédito Vigente
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAENotasCredito WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                      "FolioNota = " & Val(Campo(0).Text) & " AND " & _
                                                      "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             Mensaje "La Boleta NO tiene una Nota de Crédito" & Salto & _
                     "por favor verifique"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             VFolioBoleta = IIf(IsNull(D1!FolioBoleta), 0, D1!FolioBoleta)
             VUsuario = IIf(IsNull(D1!NoUsuario), 0, D1!NoUsuario)
             VImporte = IIf(IsNull(D1!Cantidad), 0, D1!Cantidad)
             VAutorizo = IIf(IsNull(D1!Autorizo), "", Trim(D1!Autorizo))
             VFechaMovimiento = IIf(IsNull(D1!FechaNota), "", D1!FechaNota)
          End If
          '----- Verifico si existe la Boleta
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & VFolioBoleta
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             '----- Cargo Datos de la Boleta
             VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
             VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
             '------ Verifico Estatus de Boleta
             Select Case VEstatusBoleta
                    Case Is = "EN"
                         Mensaje "La Boleta está Adjudicada": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CA"
                         Mensaje "La Boleta está Cancelada": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CN"
                         Mensaje "La Boleta está Cancelada por Asignación de Nuevo Folio": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CI"
                         Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CV"
                         Mensaje "La Boleta está Cancelada Virtualmente": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
             End Select
             '----- Despliego Tipo de Prestamo
             If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
             '----- Obtengo Datos del Cliente
             VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
             '----- Despliego valores de la Boleta
             LFolioBoleta.Caption = VFolioBoleta
             LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
             LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
             LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
             LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
             LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
             LComision.Caption = IIf(IsNull(D1!Interes), "$0.00", Format(D1!Interes, "$##,###,##0.00"))
             LTotal.Caption = Format(Val(StripString(LPrestamo.Caption)) + Val(StripString(LComision.Caption)), "$##,###,##0.00")
             LUsuario.Caption = DameUsuario(VUsuario)
             LImporte.Caption = Format(VImporte, "$###,##0.00")
             LAutorizo.Caption = VAutorizo
             If VTipoPrestamo = "PF" Then
                LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                VPeriodo = IIf(IsNull(D1!Periodo), 0, DamePeriodoFijosDias(D1!Periodo))
             Else
                LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                LMeses.Caption = IIf(IsNull(D1!Periodo), "", D1!Periodo & " DIAS")
                VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
             End If
             '----- Valido Cierre Diario
             If ValidaCierre(VFechaMovimiento) = "SI" Then
                Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Habilito Datos de Captura
             Campo(0).Enabled = False
             NuevoUsuario.Enabled = True
             Campo(0).BackColor = WHITE
             Exit Sub
          Else
             MensajeError "El Número de la Boleta NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Usuarios Capturados
    If Vacio(NuevoUsuario.Text) = "S" Then
       Mensaje "NO puede haber Cambios de Usuarios si no existe al menos un Usuario" & Salto & _
               "dado de alta en el Catálogo de Usuarios"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Carga Usuarios
    CargoUsuarios
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub NuevoUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub NuevoUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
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
                '----- Valido que no sea el mismo Usuario
                If VUsuario = DameNumeroUsuario(NuevoUsuario.Text) Then
                   MensajeError "El Nuevo Usuario es el mismo que el Usuario Actual"
                   NuevoUsuario.SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Corrección del Usuario de la Nota de Crédito
                If Siono("Desea Confirmar este Cambio ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cambio el Usuario de Notas de Crédito
                   Sql = "UPDATE SICAENotasCredito SET NoUsuario = " & DameNumeroUsuario(NuevoUsuario.Text) & " " & _
                                                  "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "FolioNota = " & Val(Campo(0).Text) & " AND " & _
                                                        "EStatus = 'A'"
                   SCONEXION.Execute (Sql)
                   '----- Despliego Mensaje de Final
                   Mensaje "Corrección de Usuario realizado con Exito"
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
           Case Is = 1  '----- Correcciones de Usuarios de Notas de Crédito
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPrestamo.Caption = ""
    LComision.Caption = ""
    LTotal.Caption = ""
    LFechaBoleta.Caption = ""
    LUsuario.Caption = ""
    LTipoPrestamo.Caption = ""
    LFolioBoleta.Caption = ""
    LImporte.Caption = ""
    LAutorizo.Caption = ""
    Campo(0).Text = ""
    Campo(0).Enabled = True
    NuevoUsuario.Enabled = False
    If Vacio(NuevoUsuario.Text) = "N" Then NuevoUsuario.ListIndex = 0
End Sub
Private Sub CargoUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'ADMINISTRADOR' AND " & _
                                                           "Usuario <> 'CORPORATIVO' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       NuevoUsuario.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             NuevoUsuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       NuevoUsuario.ListIndex = 0
    End If
End Sub

