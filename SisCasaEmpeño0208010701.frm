VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasReimpresionMovimientosTradicional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Reimpresión de Tickets: Movimientos Tradicional"
   ClientHeight    =   4695
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010701.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4695
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   26
      Top             =   3900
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
         TabIndex        =   27
         Top             =   240
         Width           =   7695
      End
   End
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   8775
      Begin VB.ComboBox Datos 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3960
         TabIndex        =   25
         Top             =   300
         Width           =   4695
      End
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
         Caption         =   "Movimientos:"
         Height          =   195
         Index           =   0
         Left            =   2940
         TabIndex        =   24
         Top             =   360
         Width           =   2295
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
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Reimpresión de Tickets de Movimientos"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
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
      Left            =   60
      Top             =   5280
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
            Picture         =   "SisCasaEmpeño0208010701.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":4E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010701.frx":516A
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
Attribute VB_Name = "MBUtileriasReimpresionMovimientosTradicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************************************
'
'   FORMA       : MBUtileriasReimpresionMovimientosTradicional
'   ARCHIVO     : SisCasaEmpeño0208010701.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: REIMPRESION DE TICKETS: MOVIMIENTOS TRADICIONAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 30-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*************************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VTotalPagado As Double
Dim VTotalRecibido As Double
Dim VClienteIdentificacion As String
Dim VFechaVencimiento As String
Dim VPeriodo As Integer
Dim VFechaPago As String
Dim VCaja As Integer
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
       If Index = 0 Then
          KeyAscii = 0
          '----- Verifico si existe la Boleta
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                 "TipoPrestamo = 'TR'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          '----- Cargo Datos de la Boleta
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de la Boleta NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Cargo Refrendos y Liquidaciones
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                               "Estatus IN ('RE', 'LI') " & _
                                                               "ORDER BY Refrendo"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                Datos.Clear
                While Not D1.EOF
                      '----- Cargo Fecha
                      Datos.AddItem Format(D1!Refrendo, "00") & " / " & D1!Estatus & " / " & Format(Mid(D1!FechaVencimiento, 7, 2) & "/" & Mid(D1!FechaVencimiento, 5, 2) & "/" & Mid(D1!FechaVencimiento, 1, 4), "dd-mmm-yyyy")
                      '----- Siguiente Registro
                      D1.MoveNext
                Wend
                Datos.ListIndex = 0
             Else
                MensajeError "Este Folio NO tiene Movimientos Registrados"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Datos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Datos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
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
          LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L"
          '----- Despliego valores de la Boleta
          LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
          LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
          LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
          LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
          LMeses.Caption = IIf(IsNull(D1!Periodo), "", D1!Periodo & " DIAS")
          LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
          VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
          VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
          LPagos.Caption = 1
          LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
          LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
          '----- Obtengo Usuario que hizo el Movimiento
          LUsuario.Caption = DameUsuario(D1!NoUsuario)
          '----- Establezco Controles
          Campo(0).Enabled = False
          Campo(0).BackColor = WHITE
          Datos.Enabled = False
          Exit Sub
       Else
          MensajeError "El Número de la Boleta NO Existe"
          Limpiar
          Campo(0).SetFocus
          Exit Sub
       End If
    Else
       KeyAscii = 0
    End If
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
                   MensajeError "Favor de Teclear [ENTER] en Movimientos"
                   Datos.SetFocus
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
                '----- Confirmar ReImpresión del Ticket de Pago
                If Siono("Desea Confirmar la ReImpresión del Ticket ?") = True Then
                   Screen.MousePointer = 11
                   '----- ReImpresión del Ticket de Pago
                   ImprimeTicketPago Val(Campo(0).Text)
                   '----- Despliego Mensaje de Final
                   Mensaje "ReImpresión del Ticket de Movimientos realizado con Exito"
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
           Case Is = 1  '----- ReImpresión de Tickets de Movimientos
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
    Datos.Clear
    Campo(0).Enabled = True
    Datos.Enabled = True
End Sub
Private Sub ImprimeTicketPago(F As Long)
    Toolbar1.Buttons(1).Enabled = False: Toolbar1.Buttons(2).Enabled = False: Toolbar1.Buttons(3).Enabled = False
    Opciones(1).Enabled = False: Opciones(2).Enabled = False: Opciones(3).Enabled = False
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    VFechaPago = DameFechaPagoCaja(NoSucursalGLOBAL, Val(Campo(0).Text), Val(Left(Datos.Text, 2)))
    VUsuario = DameUsuarioPagoCaja(NoSucursalGLOBAL, Val(Campo(0).Text), Val(Left(Datos.Text, 2)))
    VCaja = DameCajaPagoCaja(NoSucursalGLOBAL, Val(Campo(0).Text), Val(Left(Datos.Text, 2)))
    '----- Obtengo Valores de la Boleta
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & Val(Campo(0).Text) & " AND " & _
                                           "TipoPrestamo = 'TR'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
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
       Printer.Print " " + AjustaCentro("=== C O P I A ===", 20)
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
       '----- Comienza la Impresión del Ticket
       Printer.FontSize = 18
       Printer.Print " " + AjustaCentro("BOLETA " & Val(Campo(0).Text), 16)
       Printer.FontSize = 14
       If Mid(Datos.Text, 6, 2) = "RE" Then
          Printer.Print " " + AjustaCentro("REFRENDO " & Val(Left(Datos.Text, 2)), 20)
       End If
       If Mid(Datos.Text, 6, 2) = "RE" Then
          VFechaVencimiento = DameFechaVencimientoMetodoTradicional(NoSucursalGLOBAL, Val(Campo(0).Text))
          If VFechaVencimiento <> "N" Then
             Printer.FontSize = 5
             Printer.Print " "
             Printer.FontSize = 14
             Printer.Print " " + AjustaCentro("FECHA VENCIMIENTO", 20)
             Printer.Print " " + AjustaCentro(Format(VFechaVencimiento, "dd-mmm-yyyy"), 20)
          End If
       End If
       If Mid(Datos.Text, 6, 2) = "LI" Then
          Printer.FontSize = 5
          Printer.Print " "
          Printer.FontSize = 14
          Printer.Print " " + AjustaCentro("LIQUIDACION", 20)
       End If
       Printer.FontSize = 5
       Printer.FontBold = False
       Printer.Print " "
       Printer.FontSize = 10
       Printer.Print " C L I E N T E: " & LNoCliente.Caption
       Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
       Printer.Print " "
       Printer.Print " NO. BOLSA: " & LBolsa.Caption
       Printer.Print " "
       '----- Imprimo Datos del Refrendo o Liquidación
       Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(D1!Prestamo + D1!Interes, "$###,##0.00"), 11)
       Printer.Print " "
       '----- Imprimo PAGO FÁCIL EXPRESS siempre y cuando sea a 30 DIAS
       If Mid(Datos.Text, 6, 2) = "RE" And D1!AceptarPagoFacil = "SI" Then
          Dim PFEInteres01 As Double
          Dim PFEInteres02 As Double
          Dim PFEInteres03 As Double
          PFEInteres01 = D1!Prestamo * (1.1)
          PFEInteres02 = D1!Prestamo * (1.15)
          PFEInteres03 = D1!Prestamo * (1.2)
          Printer.Print ""
          Printer.Print AjustaCentro("=== PAGO FACIL EXPRESS ===", 30)
          Printer.Print ""
          Printer.Print AjustaCentro(" 1: " + Format(CDate(VFechaPago) + 15, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres01, "$###,##0.00"), 11), 30)
          Printer.Print AjustaCentro(" 2: " + Format(CDate(VFechaPago) + 21, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres02, "$###,##0.00"), 11), 30)
          Printer.Print AjustaCentro(" 3: " + Format(CDate(VFechaPago) + 30, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres03, "$###,##0.00"), 11), 30)
          Printer.Print ""
       End If
       Printer.FontUnderline = True
       Printer.FontSize = 14
       Printer.Print " " + AjustaCentro(LMeses.Caption, 20)
       Printer.FontUnderline = False
       Printer.FontSize = 10
       '----- Impresión del Final del Ticket
       If VCategoria = 5 Then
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
       Printer.FontSize = 14
       Printer.FontBold = True
       Printer.Print " "
       Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
       Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
       Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
       Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
       Printer.FontSize = 10
       Printer.FontBold = False
       Printer.Print ""
       Printer.Print ""
       Printer.Print ""
       Printer.Print "_____________________________"
       Printer.Print AjustaCentro("F I R M A", 30)
       Printer.Print AjustaCentro(LCliente.Caption, 30)
       Printer.Print ""
       Printer.Print " CAJA : " + AjustaIzq(VUsuario, 15) + " " + Format(VCaja, "000")
       Printer.Print " FECHA: " + Format(VFechaPago, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
       Printer.FontSize = 10
       Printer.FontBold = False
       Printer.FontBold = False
       Printer.EndDoc
    End If
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
    '----- Impresión del Segundo Ticket de Pago en caso de existir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                   "NoPago = " & Val(Left(Datos.Text, 2))
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       VTotalPagado = IIf(IsNull(D2!TotalPagado), 0, D2!TotalPagado)
       VTotalRecibido = IIf(IsNull(D2!TotalRecibido), 0, D2!TotalRecibido)
       If VTotalRecibido <> 0 Then
          If CorteTicketGLOBAL = "SI" Then
             Printer.EndDoc
          Else
             Printer.Print " ": Printer.Print " ": Printer.Print " ": Printer.Print " "
          End If
          Printer.FontName = "Courier New"
          Printer.FontSize = 10
          Printer.Print " TOTAL PAGADO:     " + AjustaDer(Format(VTotalPagado, "$###,###,##0.00"), 11)
          Printer.Print " IMPORTE RECIBIDO: " + AjustaDer(Format(VTotalRecibido, "$###,###,##0.00"), 11)
          Printer.Print " CAMBIO:           " + AjustaDer(Format(VTotalRecibido - VTotalPagado, "$###,###,##0.00"), 11)
       End If
    End If
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    Toolbar1.Buttons(1).Enabled = True: Toolbar1.Buttons(2).Enabled = True: Toolbar1.Buttons(3).Enabled = True
    Opciones(1).Enabled = True: Opciones(2).Enabled = True: Opciones(3).Enabled = True
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

