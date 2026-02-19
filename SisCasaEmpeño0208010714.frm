VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasReimpresionPrestamoTradicional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Reimpresión de Ticketes: Préstamo Tradicional"
   ClientHeight    =   3960
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010714.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3960
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   8775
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
      Begin VB.Label Label1 
         Caption         =   "Folio de Boleta:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   2235
      Left            =   60
      TabIndex        =   1
      Top             =   1680
      Width           =   8775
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
         Left            =   1260
         TabIndex        =   22
         Top             =   1740
         Width           =   4035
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
         TabIndex        =   20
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
         TabIndex        =   18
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
         TabIndex        =   17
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
         TabIndex        =   16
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
         TabIndex        =   15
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
         Left            =   1260
         TabIndex        =   14
         Top             =   1380
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5460
         TabIndex        =   13
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5460
         TabIndex        =   11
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
         Left            =   1260
         TabIndex        =   9
         Top             =   1020
         Width           =   1335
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
         TabIndex        =   7
         Top             =   660
         Width           =   7395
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
         TabIndex        =   5
         Top             =   300
         Width           =   6135
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   2760
         TabIndex        =   19
         Top             =   1080
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2760
         TabIndex        =   21
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   23
         Top             =   1800
         Width           =   2595
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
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
            Caption         =   "         F6 Confirmar       "
            Object.ToolTipText     =   "Re-Impresión de Tickets de Vencimientos de Boleta"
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
      Left            =   120
      Top             =   4320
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
            Picture         =   "SisCasaEmpeño0208010714.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":49C8
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010714.frx":52A2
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
Attribute VB_Name = "MBUtileriasReimpresionPrestamoTradicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasReimpresionPrestamoTradicional
'   ARCHIVO     : SisCasaEmpeño0208010714.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: REIMPRESION DE TICKETS: PRESTAMO TRADICIONAL
'   FECHA INICIO: 07-MAY-2011
'   FECHA U.MOD.: 30-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VUsuario As Integer
Dim VFechaBoleta As String
Dim VClienteIdentificacion As String
Dim VFecha As String
Dim VFechaVencimiento As String
Dim VPeriodo As Integer
Dim VAceptarPagoFacil As String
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
          '----- Verifico si existe la Boleta
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                 "TipoPrestamo = 'TR'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          '----- Cargo Datos de la Boleta
          If Datavacio(D1, "") = False Then
             VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
             VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
             Select Case VEstatusBoleta
                    Case Is = "LI"
                         Mensaje "La Boleta está Liquidada": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "EN"
                         Mensaje "La Boleta está Adjudicada": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CA"
                         Mensaje "La Boleta está Cancelada": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CN"
                         Mensaje "La Boleta está Cancelada por Asingación de Nuevo Folio": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CI"
                         Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
                    Case Is = "CV"
                         Mensaje "La Boleta está Cancelada Virtualmente": Campo(0).Text = "": Campo(0).SetFocus
                         Exit Sub
             End Select
             '----- Despliego valores de la Boleta
             VAceptarPagoFacil = IIf(IsNull(D1!AceptarPagoFacil), "NO", Trim(D1!AceptarPagoFacil))
             LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
             LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
             LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
             LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             LMeses.Caption = IIf(IsNull(D1!Periodo), "", D1!Periodo & " DIAS")
             LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
             LPagos.Caption = 1
             LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
             LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
             VUsuario = IIf(IsNull(D1!NoUsuario), 0, D1!NoUsuario)
             VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
             '----- Obtengo Usuario que hizo el Movimiento
             LUsuario.Caption = DameUsuario(VUsuario)
             '----- Habilito Motivo de Cancelación de Pago
             Campo(0).Enabled = False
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
Private Sub Form_Load()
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
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido el Enter en el Folio
                If Len(Trim(LCliente.Caption)) = 0 Then
                   MensajeError "Favor de Teclear el [ENTER] en el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si el Sistema puede imprimir Ticket
                If ConTICKET = "NO" Then
                   Mensaje "El Sistema de Casas de Empeño SICAE no está" & Salto & _
                           "configurado para imprimir Tickets" & Salto & Salto & _
                           "Intente más Tarde"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Reimpresión de Préstamo Tradicional
                If Siono("Desea Imprimir Ticket de Préstamo Tradicional ?") = True Then
                   Screen.MousePointer = 11
                   '----- Imprime Ticket
                   ImprimeTicketPagoFacil Val(Campo(0).Text), VAceptarPagoFacil
                   '----- Despliego Mensaje de Final
                   Mensaje "Reimpresión de Ticket de Préstamo Tradicional realizado con Exito"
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
           Case Is = 1  '----- Reimprimir Ticket de Préstamo Tradcicional
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    VAceptarPagoFacil = "NO"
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
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketPagoFacil(F As Long, APF As String)
    Dim PFEInteres01 As Double
    Dim PFEInteres02 As Double
    Dim PFEInteres03 As Double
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
    Printer.Print " " + AjustaCentro("=== C O P I A ===", 20)
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    '----- Leo Boleta
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & F & " AND " & _
                                           "TipoPrestamo = 'TR'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Fecha Boleta
       VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
       '----- Obtengo Fecha Boleta
       VFechaBoleta = Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4)
       '----- Obtengo Fecha de Vencimiento
       VFechaVencimiento = Format(DameFechaVencimientoMetodoTradicional(NoSucursalGLOBAL, F), "dd-mmm-yyyy")
       '----- Calculo Valores
       PFEInteres01 = D1!Prestamo * (1.1)
       PFEInteres02 = D1!Prestamo * (1.15)
       PFEInteres03 = D1!Prestamo * (1.2)
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 27
       Printer.Print " " + AjustaCentro("BOLETA", 10)
       Printer.Print " " + AjustaCentro(Trim(Str(F)), 10)
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 17
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
       Printer.Print " C L I E N T E: " & D1!NoCliente
       Printer.Print " " + AjustaIzq(DameNombreCliente(D1!NoCliente), 30)
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
       Printer.Print " FECHA VENCIMIENTO: " & VFechaVencimiento
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
       Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(D1!Prestamo + D1!Interes, "$###,###,##0.00"), 15)
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
       If APF = "SI" Then
          Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
          Printer.Print AjustaCentro("=== PAGO FACIL EXPRESS ===", 30)
          Printer.Print ""
          Printer.Print AjustaCentro(" 1: " + Format(CDate(VFechaBoleta) + 15, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres01, "$###,##0.00"), 11), 30)
          Printer.Print AjustaCentro(" 2: " + Format(CDate(VFechaBoleta) + 21, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres02, "$###,##0.00"), 11), 30)
          Printer.Print AjustaCentro(" 3: " + Format(CDate(VFechaBoleta) + 30, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres03, "$###,##0.00"), 11), 30)
       End If
       If D1!NoCategoria = 5 Then
          Printer.Print " "
          Printer.Print " **************************** "
          Printer.Print "      Declaro  que  estoy  de "
          Printer.Print " acuerdo  que  el aparato que "
          Printer.Print " dejo  en  empeño  es usado y "
          Printer.Print " que NO es responsabilidad de "
          Printer.Print " PRESTAMO  EXPRESS  si   este "
          Printer.Print " tiene   un   daño   por  mal "
          Printer.Print " funcionamiento o desgaste.   "
          Printer.Print " **************************** "
       End If
       Printer.Print ""
       Printer.Print ""
       Printer.Print ""
       Printer.Print "_____________________________"
       Printer.Print AjustaCentro("F I R M A", 30)
       Printer.Print " "
       Printer.FontSize = 14
       Printer.FontBold = True
       Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
       Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
       Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
       Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
       Printer.FontSize = 10
       Printer.FontBold = False
       Printer.Print ""
       Printer.Print " CAJA : " + AjustaIzq(DameUsuario(D1!NoUsuario), 15) + " " + Format(D1!Caja, "000")
       Printer.Print " FECHA: " + Format(VFecha, "dd-mmm-yyyy") + " [" + Format(D1!Hora, "hh:mm") + "]"
       Printer.FontBold = False
       Printer.EndDoc
       Printer.FontName = FontANT
       Printer.FontSize = SizeANT
       '----- Valido Corte Ticket Global
       If CorteTicketGLOBAL = "NO" Then
          Mensaje "Teclee ENTER para Continuar"
       End If
    End If
End Sub

