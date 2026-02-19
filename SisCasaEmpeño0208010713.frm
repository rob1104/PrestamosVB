VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasReimpresionTicketsCompra 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Reimpresión de Ticketes: Compra de Oro, Plata y Aparatos"
   ClientHeight    =   4005
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9615
   Icon            =   "SisCasaEmpeño0208010713.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4005
   ScaleWidth      =   9615
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   9495
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1380
         TabIndex        =   0
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Boleta:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   3
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   2235
      Left            =   60
      TabIndex        =   1
      Top             =   1740
      Width           =   9495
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
         Left            =   8220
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
         Width           =   8115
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
         Width           =   6855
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
      Width           =   9615
      _ExtentX        =   16960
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
            Object.ToolTipText     =   "Reimpresión de Tickets de Compra de Oro, Plata y Aparatos"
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
      Left            =   180
      Top             =   4380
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
            Picture         =   "SisCasaEmpeño0208010713.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":49C8
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010713.frx":52A2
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
Attribute VB_Name = "MBUtileriasReimpresionTicketsCompra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************************
'
'   FORMA       : MBUtileriasReimpresionTicketsCompra
'   ARCHIVO     : SisCasaEmpeño0208010713.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: REIMPRESION DE TICKETS: COMPRA DE ORO, PLATA Y APARATOS
'   FECHA INICIO: 01-MAY-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*******************************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VTotalPagado As Double
Dim VTotalRecibido As Double
Dim VUsuario As Integer
Dim VHora As String
Dim VDescripcion As String
Dim VClienteIdentificacion As String
Dim VFechaVencimiento As String
Dim VCategoria As Integer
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
          '----- Verifico si existe la Boleta
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                 "TipoPrestamo = 'TR' AND " & _
                                                 "NoCategoria IN (1,5,7) AND " & _
                                                 "Periodo = 1"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          '----- Cargo Datos de la Boleta
          If Datavacio(D1, "") = False Then
             VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
             VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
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
             '----- Despliego valores de la Boleta
             LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
             LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
             LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
             LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             LMeses.Caption = IIf(IsNull(D1!Periodo), "", D1!Periodo & " DIAS")
             LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
             LPagos.Caption = 1
             LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
             LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
             VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
             '----- Obtengo Usuario que hizo el Movimiento
             LUsuario.Caption = DameUsuario(D1!NoUsuario)
             VUsuario = D1!NoUsuario
             VHora = D1!Hora
             '----- Habilito Motivo de Cancelación de Pago
             Campo(0).Enabled = False
             Campo(0).BackColor = WHITE
             Exit Sub
          Else
             MensajeError "Folio de Boleta NO Existe o no es una Compra"
             Campo(0).Text = ""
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
                '----- Verifico si se dio ENTER al Refrendo
                If Vacio(LCliente.Caption) = "S" Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si el Sistema esta configurado para Tickets
                If ConTICKET = "NO" Then
                   Mensaje "El Sistema de Casas de Empeño SICAE no está" & Salto & _
                           "configurado para imprimir Tickets" & Salto & Salto & _
                           "Intente más Tarde"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Reimpresión del Ticket de Compra de Oro, Plata y Aparatos
                If Siono("Desea Confirmar la Reimpresión del Ticket ?") = True Then
                   Screen.MousePointer = 11
                   If VCategoria = 1 Or VCategoria = 7 Then
                      '----- Re-Impresión del Ticket de Compra de Oro y Plata (COMPRA)
                      ImprimeTicketCompraOroPlata Val(Campo(0).Text)
                   Else
                      '----- Re-Impresión del Ticket de Compra de Aparatos (COMPRA)
                      ImprimeTicketCompraAparato Val(Campo(0).Text)
                   End If
                   '----- Despliego Mensaje de Final
                   Mensaje "Reimpresión del Ticket de Compra de Oro, Plata y Aparatos realizado con Exito"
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
           Case Is = 1  '----- Reimpresión de Tickets de Compra de Oro, Plata y Aparatos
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
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LFechaBoleta.Caption = ""
    LUsuario.Caption = ""
    VCategoria = 0
    Campo(0).Text = ""
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketCompraOroPlata(F As Long)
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print "===================="
    Printer.Print " " + AjustaCentro("PRESTAMO A 1 DIA", 20)
    Printer.Print "===================="
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 15
    Printer.Print AjustaCentro("=== C O P I A ===", 20)
    Printer.Print AjustaCentro("B O L E T A", 20)
    Printer.Print AjustaCentro(Trim(Str(F)), 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Descripción: "
    If VCategoria = 1 Then
       VDescripcion = DameDescripcionBoletaCompraOro(NoSucursalGLOBAL, F)
    Else
       VDescripcion = DameDescripcionBoletaCompraPlata(NoSucursalGLOBAL, F)
    End If
    Printer.Print " " + VDescripcion
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 13: Printer.FontBold = True
    Printer.Print AjustaCentro("Total: " + Trim(LPrestamo.Caption), 22)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print
    Printer.Print
    Printer.Print
    Printer.Print "______________________________"
    Printer.Print AjustaCentro("FIRMA", 30)
    Printer.Print
    Printer.Print " VALUADOR: " + AjustaIzq(DameUsuario(VUsuario), 19)
    Printer.Print " FECHA: " + LFechaBoleta.Caption + "  " + Format(VHora, "hh:mmampm")
    Printer.FontBold = False
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
End Sub
Private Sub ImprimeTicketCompraAparato(F As Long)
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print "===================="
    Printer.Print " " + AjustaCentro("PRESTAMO A 1 DIA", 20)
    Printer.Print "===================="
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 15
    Printer.Print AjustaCentro("=== C O P I A ===", 20)
    Printer.Print AjustaCentro("B O L E T A", 20)
    Printer.Print AjustaCentro(Trim(Str(F)), 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Descripción: "
    VDescripcion = DameDescripcionBoletaCompraAparato(NoSucursalGLOBAL, F)
    Printer.Print " " + Mid(VDescripcion, 1, 28)
    If Vacio(Mid(VDescripcion, 29, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 29, 28))
    End If
    If Vacio(Mid(VDescripcion, 57, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 57, 28))
    End If
    If Vacio(Mid(VDescripcion, 85, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 85, 28))
    End If
    If Vacio(Mid(VDescripcion, 113, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 113, 28))
    End If
    If Vacio(Mid(VDescripcion, 141, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 141, 28))
    End If
    If Vacio(Mid(VDescripcion, 169, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 169, 28))
    End If
    If Vacio(Mid(VDescripcion, 197, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 197, 28))
    End If
    If Vacio(Mid(VDescripcion, 225, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 225, 28))
    End If
    If Vacio(Mid(VDescripcion, 253, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 253, 28))
    End If
    If Vacio(Mid(VDescripcion, 281, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 281, 28))
    End If
    If Vacio(Mid(VDescripcion, 309, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 309, 28))
    End If
    If Vacio(Mid(VDescripcion, 337, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 337, 28))
    End If
    If Vacio(Mid(VDescripcion, 365, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 365, 28))
    End If
    If Vacio(Mid(VDescripcion, 393, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 393, 28))
    End If
    If Vacio(Mid(VDescripcion, 421, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 421, 28))
    End If
    If Vacio(Mid(VDescripcion, 449, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 449, 28))
    End If
    If Vacio(Mid(VDescripcion, 477, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 477, 28))
    End If
    If Vacio(Mid(VDescripcion, 505, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 505, 28))
    End If
    If Vacio(Mid(VDescripcion, 533, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 533, 28))
    End If
    If Vacio(Mid(VDescripcion, 561, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 561, 28))
    End If
    If Vacio(Mid(VDescripcion, 589, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 589, 28))
    End If
    If Vacio(Mid(VDescripcion, 617, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 617, 28))
    End If
    If Vacio(Mid(VDescripcion, 645, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 645, 28))
    End If
    If Vacio(Mid(VDescripcion, 673, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 673, 28))
    End If
    If Vacio(Mid(VDescripcion, 701, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 701, 28))
    End If
    If Vacio(Mid(VDescripcion, 729, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 729, 28))
    End If
    If Vacio(Mid(VDescripcion, 757, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 757, 28))
    End If
    If Vacio(Mid(VDescripcion, 785, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 785, 28))
    End If
    If Vacio(Mid(VDescripcion, 813, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 813, 28))
    End If
    If Vacio(Mid(VDescripcion, 841, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 841, 28))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 13: Printer.FontBold = True
    Printer.Print AjustaCentro("Total: " + Trim(LPrestamo.Caption), 22)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print
    Printer.Print
    Printer.Print
    Printer.Print "______________________________"
    Printer.Print AjustaCentro("FIRMA", 30)
    Printer.Print
    Printer.Print " VALUADOR: " + AjustaIzq(DameUsuario(VUsuario), 19)
    Printer.Print " FECHA: " + LFechaBoleta.Caption + "  " + Format(VHora, "hh:mmampm")
    Printer.FontBold = False
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
End Sub
