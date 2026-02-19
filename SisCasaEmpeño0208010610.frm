VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCancelacionesMovimientosEspecialesPagos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Cancelaciones: Movimientos Especiales Pagos"
   ClientHeight    =   5325
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8850
   Icon            =   "SisCasaEmpeño0208010610.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   8850
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   26
      Top             =   4560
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
      Height          =   855
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   8775
      Begin VB.ComboBox TipoPago 
         Height          =   315
         Left            =   4140
         TabIndex        =   1
         Top             =   300
         Width           =   4455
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
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Left            =   3000
         TabIndex        =   6
         Top             =   360
         Width           =   2055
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
      Height          =   2835
      Left            =   60
      TabIndex        =   3
      Top             =   1740
      Width           =   8775
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   2
         Top             =   2100
         Width           =   7455
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   795
         Left            =   180
         Top             =   1860
         Width           =   8415
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   360
         TabIndex        =   25
         Top             =   2160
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
         Left            =   3540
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
         Left            =   3540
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
         Left            =   7500
         TabIndex        =   20
         Top             =   240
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
         Left            =   6900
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
         Left            =   1260
         TabIndex        =   17
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5460
         TabIndex        =   16
         Top             =   1380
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
         Left            =   5460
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
         Left            =   1260
         TabIndex        =   12
         Top             =   960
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
         TabIndex        =   10
         Top             =   600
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
         TabIndex        =   8
         Top             =   240
         Width           =   6135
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
         Left            =   2760
         TabIndex        =   22
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2760
         TabIndex        =   24
         Top             =   1380
         Width           =   1875
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   8850
      _ExtentX        =   15610
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Cancealción de Pagos Fijos Especiales"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   5940
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":50AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":5988
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":6262
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":66B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010610.frx":6F8E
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
Attribute VB_Name = "MBUtileriasCancelacionesMovimientosEspecialesPagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCancelacionesMovimientosEspecialesPagos
'   ARCHIVO     : SisCasaEmpeño0208010610.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CANCELACIONES: MOVIMIENTOS ESPECIALES PAGOS
'   FECHA INICIO: 27-FEB-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VProximoVencimiento As String
Dim VClienteIdentificacion As String
Dim VFechaBoleta As String
Dim VTipoPrestamo As String
Dim VFolioReestructuracion As Long
Dim VFolioCambioPlan As Long
Dim VFolioCambiate As Long
Dim VCancelacion As Long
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
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 60
    '----- Determino Tipos de Pagos
    TipoPago.AddItem "REESTRUCTURA DE PRESTAMO"
    TipoPago.AddItem "CAMBIO PLAN DE PAGO"
    TipoPago.AddItem "CAMBIO A TRADICIONAL"
    TipoPago.ListIndex = 0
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
                '----- Valido que se haya dado ENTER
                If Val(Len(LCliente.Caption)) = 0 Then
                   MensajeError "Favor de dar [ENTER] al Tipo de Pago"
                   TipoPago.SetFocus
                   Exit Sub
                End If
                '----- Valido que este Capturado el Motivo de Cancelación de la Boleta
                If Val(Len(Campo(1).Text)) = 0 Then
                   MensajeError "El Motivo de la Cancelación de la Boleta es OBLIGATORIO"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para la Cancelación de Pagos Especiales
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cancelación de Pagos Especiales"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Cancelar Pagos Especiales"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Establezco Controles
                Campo(1).BackColor = WHITE
                '----- Confirmar Cancelación de Pagos Especiales
                If Siono("Desea Confirmar la Cancelación de Pagos Especiales ?") = True Then
                   Screen.MousePointer = 11
                   Select Case TipoPago.Text
                          Case Is = "REESTRUCTURA DE PRESTAMO"
                               '***********************************
                               '*                                 *
                               '*     ReEstructura de PRESTAMO    *
                               '*                                 *
                               '***********************************
                               '----- Cancelo Boleta Nueva
                               Sql = "UPDATE SICAEBoletas SET Estatus = 'CA', " & _
                                                             "NoAutorizoCancelar = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                             "MotivoCancelar = '" & Campo(1).Text & "', " & _
                                                             "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                             "AbonoCapital = 'NO', FolioAbonoCapital = 0, FolioCambiate = 0 " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & VFolioReestructuracion & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Movimientos de Caja de Boleta Nueva
                               Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                                                     "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                     "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                     "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Folio = " & VFolioReestructuracion & " AND " & _
                                                                           "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Pagos Acumulados de Boleta Nueva
                               Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' " & _
                                                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                       "FolioBoleta = " & VFolioReestructuracion
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Pagos de Boleta PAGOS Boleta Nueva
                               Sql = "UPDATE SICAEPagosFijos SET Estatus = 'CA' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "Folio = " & VFolioReestructuracion
                               SCONEXION.Execute (Sql)
                               '----- Activo Boleta Anterior
                               Sql = "UPDATE SICAEBoletas SET Estatus = 'PE', " & _
                                                             "NoAutorizoCancelar = 0, " & _
                                                             "MotivoCancelar = '*', " & _
                                                             "FolioReestructuracion = 0, " & _
                                                             "TotalPrestaPrestaExpress = 0, " & _
                                                             "FechaCancelacion = ' ' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Selecciono los Pago LV
                               Set D1 = New ADODB.Recordset
                               Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                         "Estatus = 'LV' " & _
                                                                         "ORDER BY Folio, NoPago"
                               D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                               If Datavacio(D1, "") = False Then
                                  While Not D1.EOF
                                        '----- Elimino el Pago en Caja
                                        Sql = "DELETE FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "Folio = " & D1!Folio & " AND " & _
                                                                                     "NoPago = " & D1!NoPago & " AND " & _
                                                                                     "TipoPrestamo = '" & VTipoPrestamo & "'"
                                        SCONEXION.Execute (Sql)
                                        '----- Cancelo los Pagos Acumulados
                                        Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                  "FolioBoleta = " & D1!Folio & " AND " & _
                                                                                                  "FechaMovimiento = '" & VFechaBoleta & "'"
                                        SCONEXION.Execute (Sql)
                                        '----- Activo el Pago
                                        Sql = "UPDATE SICAEPagosFijos SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                              "Folio = " & D1!Folio & " AND " & _
                                                                                              "NoPago = " & D1!NoPago
                                        SCONEXION.Execute (Sql)
                                        '----- Guardo Datos de Cancelación de Pago
                                        VCancelacion = DameNumeroCancelacionSiguiente(NoSucursalGLOBAL)
                                        Sql = "INSERT INTO SICAEPagosCancelados(NoCancelacion, FechaCancelacion, HoraCancelacion, TipoPrestamo, FolioBoleta, NoPago, MotivoCancelacion, NoUsuarioCancelacion, NoSucursal, Autorizacion, EstatusBoleta, EstatusRefrendo, TipoCancelacion, Cliente, Prestamo) " & _
                                              "VALUES(" & VCancelacion & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PF', " & D1!Folio & ", " & D1!NoPago & ", '" & Campo(1).Text & "', " & NoUsuarioAutorizoGLOBAL & ", " & NoSucursalGLOBAL & ", '" & Autorizacion & "', 'FR', 'LV', 'E', '" & LCliente.Caption & "', " & Format(LPrestamo.Caption, "00000000000000.00") & ")"
                                        SCONEXION.Execute (Sql)
                                        '----- Siguiente Pago
                                        D1.MoveNext
                                  Wend
                               End If
                               
                          Case Is = "CAMBIO PLAN DE PAGO"
                               '**********************************
                               '*                                *
                               '*     Cambio de Plan de Pago     *
                               '*                                *
                               '**********************************
                               '----- Cancelo Boleta Nueva
                               Sql = "UPDATE SICAEBoletas SET Estatus = 'CA', " & _
                                                             "NoAutorizoCancelar = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                             "MotivoCancelar = '" & Campo(1).Text & "', " & _
                                                             "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                             "AbonoCapital = 'NO', FolioAbonoCapital = 0, FolioCambiate = 0 " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & VFolioCambioPlan & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Movimientos de Caja de Boleta Nueva
                               Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                                                     "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                     "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                     "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Folio = " & VFolioCambioPlan & " AND " & _
                                                                           "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Pagos Acumulados de Boleta Nueva
                               Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                         "FolioBoleta = " & VFolioCambioPlan & " AND " & _
                                                                                         "TipoPago = 5"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Pagos de Boleta PAGOS Boleta Nueva
                               Sql = "UPDATE SICAEPagosFijos SET Estatus = 'CA' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "Folio = " & VFolioCambioPlan
                               SCONEXION.Execute (Sql)
                               '----- Activo Boleta Anterior
                               Sql = "UPDATE SICAEBoletas SET Estatus = 'PE', " & _
                                                             "NoAutorizoCancelar = 0, MotivoCancelar = '*', FechaCancelacion = ' ', " & _
                                                             "NoAutorizoCambioPlan = 0, MotivoCambioPlan = '*', FechaCambioPlan = ' ' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Activo Pagos Anteriores
                               Sql = "UPDATE SICAEPagosFijos SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "Folio = " & Val(Campo(0).Text)
                               SCONEXION.Execute (Sql)
                               '----- Activo Movimientos en Caja
                               Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'A', " & _
                                                                     "NoUsuarioCancelacion = 0, " & _
                                                                     "MotivoCancelacion = '*', " & _
                                                                     "FechaCancelacion = ' ' " & _
                                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                           "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Cambio de Plan
                               Sql = "UPDATE SICAEBoletasCambioPlan SET Estatus = 'C', " & _
                                                                       "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                       "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                       "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                       "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "FolioBoleta = " & Val(Campo(0).Text)
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Canceladas Virtual
                               Sql = "UPDATE SICAEBoletasCanceladasVirtual SET Estatus = 'C', " & _
                                                                              "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                              "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                              "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                              "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                              "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                    "FolioOriginal = " & Val(Campo(0).Text)
                               SCONEXION.Execute (Sql)
                               '----- Guardo Datos de Cancelación de Pago
                               VCancelacion = DameNumeroCancelacionSiguiente(NoSucursalGLOBAL)
                               Sql = "INSERT INTO SICAEPagosCancelados(NoCancelacion, FechaCancelacion, HoraCancelacion, TipoPrestamo, FolioBoleta, NoPago, MotivoCancelacion, NoUsuarioCancelacion, NoSucursal, Autorizacion, EstatusBoleta, EstatusRefrendo, TipoCancelacion, Cliente, Prestamo) " & _
                                     "VALUES(" & VCancelacion & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PF', " & Val(Campo(0).Text) & ", 0, '" & Campo(1).Text & "', " & NoUsuarioAutorizoGLOBAL & ", " & NoSucursalGLOBAL & ", '" & Autorizacion & "', 'CV', ' ', 'E', '" & LCliente.Caption & "', " & Format(LPrestamo.Caption, "0000000000000.00") & ")"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Nota de Crédito Automática de PAGOS CAMBIO DE PLAN por ABONITOS
                               Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                                  "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                                  "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                  "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                                  "MotivoCancelacion = 'POR CANCELACION DE CAMBIO PLAN' " & _
                                                                  "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                        "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                        "TipoPrestamo = 'PF' AND " & _
                                                                        "FechaNota = '" & VFechaBoleta & "' AND " & _
                                                                        "Autorizo IN ('GENERACION AUTOMATICA ABONITO-PAGOS CAMBIO PLAN')"
                               SCONEXION.Execute (Sql)
                               '----- Revivo ABONITOS
                               ReviveABONITOS NoSucursalGLOBAL, VFechaBoleta, Val(Campo(0).Text)
                               
                          Case Is = "CAMBIO A TRADICIONAL"
                               '**********************************
                               '*                                *
                               '*     Cambiate a Tradicional     *
                               '*                                *
                               '**********************************
                               '----- Cancelo Cambiate a Tradicional
                               Sql = "UPDATE SICAEBoletasCambiateTradicional SET Estatus = 'C', " & _
                                                                                "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                                "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                                "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                                "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                      "FolioBoleta = " & Val(Campo(0).Text)
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Boleta Nueva
                               Sql = "UPDATE SICAEBoletas SET Estatus = 'CA', " & _
                                                             "NoAutorizoCancelar = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                             "MotivoCancelar = '" & Campo(1).Text & "', " & _
                                                             "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                             "AbonoCapital = 'NO', FolioAbonoCapital = 0, FolioCambiate = 0 " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & VFolioCambiate & " AND " & _
                                                                   "TipoPrestamo = 'TR'"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Movimientos de Caja de Boleta Nueva
                               Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                                                     "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                     "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                     "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Folio = " & VFolioCambiate & " AND " & _
                                                                           "TipoPrestamo = 'TR'"
                               SCONEXION.Execute (Sql)
                               '----- Cancelo Refrendos de Boleta Nueva
                               Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'CA', " & _
                                                                        "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                        "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                        "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                        "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                              "Folio = " & VFolioCambiate & " AND " & _
                                                                              "Refrendo = 1"
                               SCONEXION.Execute (Sql)
                               '----- Activo Boleta Anterior
                               Sql = "UPDATE SICAEBoletas SET Estatus = 'PE', " & _
                                                             "NoAutorizoCancelar = 0, " & _
                                                             "MotivoCancelar = '*', " & _
                                                             "FechaCancelacion = ' ', " & _
                                                             "FolioCambiate = 0 " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                               '----- Activo Pagos Anteriores FC
                               Set D1 = New ADODB.Recordset
                               Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                         "Estatus = 'PC' " & _
                                                                         "ORDER BY Folio, NoPago"
                               D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                               If Datavacio(D1, "") = False Then
                                  While Not D1.EOF
                                        '----- Elimino el Pago en Caja
                                        Sql = "DELETE FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "Folio = " & D1!Folio & " AND " & _
                                                                                     "NoPago = " & D1!NoPago & " AND " & _
                                                                                     "TipoPrestamo = '" & VTipoPrestamo & "'"
                                        SCONEXION.Execute (Sql)
                                        '----- Cancelo los Pagos Acumulados
                                        Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                  "FolioBoleta = " & D1!Folio & " AND " & _
                                                                                                  "FechaMovimiento = '" & VFechaBoleta & "'"
                                        SCONEXION.Execute (Sql)
                                        '----- Activo el Pago
                                        Sql = "UPDATE SICAEPagosFijos SET Estatus = 'PE' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                              "Folio = " & D1!Folio & " AND " & _
                                                                                              "NoPago = " & D1!NoPago
                                        SCONEXION.Execute (Sql)
                                        '----- Guardo Datos de Cancelación de Pago
                                        VCancelacion = DameNumeroCancelacionSiguiente(NoSucursalGLOBAL)
                                        Sql = "INSERT INTO SICAEPagosCancelados(NoCancelacion, FechaCancelacion, HoraCancelacion, TipoPrestamo, FolioBoleta, NoPago, MotivoCancelacion, NoUsuarioCancelacion, NoSucursal, Autorizacion, EstatusBoleta, EstatusRefrendo, TipoCancelacion, Cliente, Prestamo) " & _
                                              "VALUES(" & VCancelacion & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PF', " & D1!Folio & ", " & D1!NoPago & ", '" & Campo(1).Text & "', " & NoUsuarioAutorizoGLOBAL & ", " & NoSucursalGLOBAL & ", '" & Autorizacion & "', 'FC', 'PC', 'E', '" & LCliente.Caption & "', " & Format(LPrestamo.Caption, "00000000000000.00") & ")"
                                        SCONEXION.Execute (Sql)
                                        '----- Siguiente Pago
                                        D1.MoveNext
                                  Wend
                               End If
                               '----- Cancelo Nota de Crédito Automática de PAGOS CAMBIO TRADICIONAL por ABONITOS
                               Sql = "UPDATE SICAENotasCredito SET Estatus = 'C', " & _
                                                                  "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                                  "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                  "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                                  "MotivoCancelacion = 'POR CANCELACION DE CAMBIO A TRADICIONAL' " & _
                                                                  "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                        "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                                        "TipoPrestamo = 'PF' AND " & _
                                                                        "FechaNota = '" & VFechaBoleta & "' AND " & _
                                                                        "Autorizo IN ('GENERACION AUTOMATICA ABONITO-PAGOS CAMBIO TRADICIONAL')"
                               SCONEXION.Execute (Sql)
                               '----- Revivo ABONITOS
                               ReviveABONITOS NoSucursalGLOBAL, VFechaBoleta, Val(Campo(0).Text)
                   End Select
                   '----- Despliego Mensaje de Final
                   Mensaje "Pago Especial Cancelado con Exito"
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
Private Sub TipoPago_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Val(Campo(0).Text) <> 0 Then
          '----- Verifico si existe la Boleta
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          '----- Cargo Datos de la Boleta
          If Datavacio(D1, "") = False Then
             VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
             '----- Checo Boletas
             Select Case VEstatusBoleta
                    Case Is = "FI"
                         Mensaje "La Boleta está Liquidada Normalmente": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                         Exit Sub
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
             End Select
             '----- Valido Estatus de Boleta
             Select Case TipoPago.Text
                    Case Is = "REESTRUCTURA DE PRESTAMO"
                              If VEstatusBoleta <> "FR" Then
                                 MensajeError "La Boleta NO es una Liquidación por Reestructura de Préstamo"
                                 Limpiar
                                 Campo(0).SetFocus
                                 Exit Sub
                              End If
                              
                    Case Is = "CAMBIO PLAN DE PAGO"
                              If VEstatusBoleta <> "CV" Then
                                 MensajeError "La Boleta NO es una Liquidación por Cambio Plan de Pago"
                                 Limpiar
                                 Campo(0).SetFocus
                                 Exit Sub
                              End If
                              
                    Case Is = "CAMBIO A TRADICIONAL"
                              If VEstatusBoleta <> "FC" Then
                                 MensajeError "La Boleta NO es una Liquidación por Cambio a Tradicional"
                                 Limpiar
                                 Campo(0).SetFocus
                                 Exit Sub
                              End If
             End Select
             '----- Obtengo Valores
             VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
             VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
             '----- Despliego Tipo de Prestamo
             If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
             '----- Despliego Valores de la Boleta
             LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
             LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
             LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
             LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
             LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
             VFolioReestructuracion = IIf(IsNull(D1!FolioReestructuracion), 0, D1!FolioReestructuracion)
             VFolioCambiate = IIf(IsNull(D1!FolioCambiate), 0, D1!FolioCambiate)
             VFolioCambioPlan = DameFolioNuevoCambioPlanPago(NoSucursalGLOBAL, Val(Campo(0).Text))
             LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
             LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
             LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
          Else
             MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
             Exit Sub
          End If
          '----- Obtengo Fecha de Movimiento
          Select Case TipoPago.Text
                 Case Is = "REESTRUCTURA DE PRESTAMO"
                           VFechaBoleta = DameFechaReestructuraPrestamo(NoSucursalGLOBAL, VFolioReestructuracion)
                 Case Is = "CAMBIO PLAN DE PAGO"
                           VFechaBoleta = DameFechaCambioPlanPago(NoSucursalGLOBAL, Val(Campo(0).Text))
                 Case Is = "CAMBIO A TRADICIONAL"
                           VFechaBoleta = DameFechaCambiateTradicional(NoSucursalGLOBAL, Val(Campo(0).Text))
          End Select
          '----- Valido si Fecha de Movimiento NO Existe
          If VFechaBoleta = "N" Then
             Mensaje "Fecha de Movimiento Inválido o Incompleto, favor de comunicarse con el Proveedor del Sistema"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido Cierre Diario
          If ValidaCierre(VFechaBoleta) = "SI" Then
             Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido qie la Boleta sea de dia de hoy
          Autorizacion = "*"
          If Val(VFechaBoleta) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
             '----- Obtengo Días hacia atrás
             Numero6 = CDate(FechaSISTEMA) - CDate(Mid(VFechaBoleta, 7, 2) + "/" + Mid(VFechaBoleta, 5, 2) + "/" + Mid(VFechaBoleta, 1, 4))
             '----- Solicito Número de Cancelación
             Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Cancelación" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Autorización de Cancelación", "")
             '----- Valido si Cancelaron o es menor de la Longitud Definida
             If Len(Trim(Autorizacion)) <> 19 Then
                Mensaje "Número de Autorización para Cancelación Inválido" & Salto & Salto & _
                        "Por Favor intente de Nuevo"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Obtengo Número de Autorización
             Numero1 = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
             Numero2 = NumeroFolio(Campo(0).Text)
             '----- Dias de Cancelación
             Numero3 = Mid(Autorizacion, 15, 1) + Mid(Autorizacion, 17, 1)
             '----- Número de Sucursal Real
             Numero4 = Format(NoSucursalGLOBAL, "000")
             '----- Número de Sucursal Capturada
             Numero7 = Mid(Autorizacion, 4, 1) + Mid(Autorizacion, 8, 1) + Mid(Autorizacion, 19, 1)
             '----- Número de Folio Capturado
             Numero8 = Mid(Autorizacion, 14, 1) + Mid(Autorizacion, 16, 1) + Mid(Autorizacion, 18, 1) + Mid(Autorizacion, 5, 1) + Mid(Autorizacion, 12, 1)
             Numero5 = Mid(Numero1, 1, 3) + Mid(Numero4, 1, 1) + Mid(Numero2, 4, 1) + "-" + _
                       Mid(Numero1, 4, 3) + Mid(Numero4, 2, 1) + Mid(Numero1, 7, 1) + Mid(Numero2, 5, 1) + "-" + _
                       Mid(Numero2, 1, 1) + Mid(Numero3, 1, 1) + Mid(Numero2, 2, 1) + Mid(Numero3, 2, 1) + Mid(Numero2, 3, 1) + Mid(Numero4, 3, 1)
             '----- Valido Días de Cancelación
             If Numero6 > Val(Numero3) Then
                Mensaje "La Cantidad de Días para Cancelar es MAYOR que la Autorizada: " & Numero6 & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido Número de Sucursal
             If Val(Numero4) <> Val(Numero7) Then
                Mensaje "Número de Sucursal de Autorización Inválida: " & Val(Numero7) & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido Número de Folio
             If Val(Numero2) <> Val(Numero8) Then
                Mensaje "Número de Folio a Cancelar Inválido" & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido Número de Autorización
             If Trim(Numero5) <> Trim(Autorizacion) Then
                Mensaje "Número de Autorización Inválido" & Salto & Salto & _
                        "Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
          End If
          '---- Activo Motivo
          Campo(1).Enabled = True
          Campo(0).Enabled = False
          TipoPago.Enabled = False
          Campo(0).BackColor = WHITE
          Campo(1).SetFocus
       Else
          Campo(0).SetFocus
       End If
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Cancelación de Pagos Especiales PAGOS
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
    TipoPago.ListIndex = 0
    Autorizacion = "*"
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(1).Enabled = False
    Campo(0).Enabled = True
    TipoPago.Enabled = True
End Sub
