VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCorreccionesUsuariosBoletas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Correcciones: Usuarios de Boletas"
   ClientHeight    =   5565
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010501.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5565
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   28
      Top             =   4800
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
         TabIndex        =   29
         Top             =   240
         Width           =   7695
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   8775
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   3840
         TabIndex        =   1
         Top             =   300
         Width           =   555
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   0
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "No. Pago:"
         Height          =   195
         Left            =   3000
         TabIndex        =   26
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Boleta:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3075
      Left            =   60
      TabIndex        =   3
      Top             =   1740
      Width           =   8775
      Begin VB.ComboBox NuevoUsuario 
         Height          =   315
         Left            =   1620
         TabIndex        =   2
         Top             =   2400
         Width           =   6735
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   240
         Top             =   2220
         Width           =   8295
      End
      Begin VB.Label Label3 
         Caption         =   "Nuevo Usuario:"
         Height          =   195
         Left            =   420
         TabIndex        =   27
         Top             =   2460
         Width           =   1695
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
         Left            =   1320
         TabIndex        =   24
         Top             =   1740
         Width           =   3975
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
         Caption         =   "Usuario Actual:"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   25
         Top             =   1800
         Width           =   2595
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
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
            Object.ToolTipText     =   "Corrección de Usuarios"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "  F7 Limpiar Datos  "
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   16
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   6060
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   16
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":46AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010501.frx":4F88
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
Attribute VB_Name = "MBUtileriasCorreccionesUsuariosBoletas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCorreccionesUsuariosBoletas
'   ARCHIVO     : SisCasaEmpeño0208010501.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CORRECCIONES: USUARIOS DE BOLETAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VUsuario As Integer
Dim VFechaMovimiento As String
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
       If Index = 1 Then
          '----- Verifico si existe el Pago
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                         "NoPago = " & Val(Campo(1).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Pago NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             VUsuario = IIf(IsNull(D1!NoUsuario), 0, D1!NoUsuario)
             VFechaMovimiento = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
          End If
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
             Else
                '----- Tradicional
                ProximoPago = 0
                LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                LPagos.Caption = 1
             End If
             '----- Valido Cierre Diario
             If ValidaCierre(VFechaMovimiento) = "SI" Then
                Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Obtengo Usuario que hizo el Movimiento
             LUsuario.Caption = DameUsuario(VUsuario)
             '----- Habilito Usuario
             Campo(0).Enabled = False
             Campo(1).Enabled = False
             Campo(0).BackColor = WHITE
             Campo(1).BackColor = WHITE
             NuevoUsuario.Enabled = True
             NuevoUsuario.SetFocus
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
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "6")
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
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 3
    '----- Cargo Usuarios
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
    Else
       KeyAscii = 0
    End If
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
                '----- Confirmar Corrección de Usuario
                If Siono("Desea Confirmar este Cambio ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cambio el Usuario en Caja
                   Sql = "UPDATE SICAEMovimientosCaja SET NoUsuario = " & DameNumeroUsuario(NuevoUsuario.Text) & " " & _
                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                           "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                           "NoPago = " & Val(Campo(1).Text) & " AND " & _
                                                           "TipoPrestamo = '" & VTipoPrestamo & "'"
                   SCONEXION.Execute (Sql)
                   '----- Verifico si es el Pago CERO para también cambiar el origen de la Boleta
                   If Val(Campo(1).Text) = 0 Then
                      Sql = "UPDATE SICAEBoletas SET NoUsuario = " & DameNumeroUsuario(NuevoUsuario.Text) & " " & _
                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                          "TipoPrestamo = '" & VTipoPrestamo & "'"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Cambio el Usuario en Pagos Acumulados
                   If Vacio(VFechaMovimiento) = "N" And Val(Campo(1).Text) <> 0 Then
                      Sql = "UPDATE SICAEPagosAcumulados SET NoUsuario = " & DameNumeroUsuario(NuevoUsuario.Text) & " " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                              "FechaMovimiento = '" & VFechaMovimiento & "'"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Cambio el Usuario en Pagos Acumulados por Abono a Capital
                   If Vacio(VFechaMovimiento) = "N" And Val(Campo(1).Text) = 0 Then
                      Sql = "UPDATE SICAEPagosAcumulados SET NoUsuario = " & DameNumeroUsuario(NuevoUsuario.Text) & " " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                              "FechaMovimiento = '" & VFechaMovimiento & "' AND " & _
                                                              "TipoPago = 8"
                      SCONEXION.Execute (Sql)
                   End If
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
           Case Is = 1  '----- Correcciones de Usuarios de Boletas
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
    LUsuario.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = "0"
    If Vacio(NuevoUsuario.Text) = "N" Then NuevoUsuario.ListIndex = 0
    NuevoUsuario.Enabled = False
    Campo(0).Enabled = True
    Campo(1).Enabled = True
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
