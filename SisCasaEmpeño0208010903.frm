VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasChequesCancelacion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Cheques de la Federación: Cancelaciones"
   ClientHeight    =   5985
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010903.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5985
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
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
         Left            =   2040
         TabIndex        =   0
         Top             =   300
         Width           =   1395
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
         Left            =   4200
         TabIndex        =   13
         Top             =   300
         Width           =   4455
      End
      Begin VB.Label Label1 
         Caption         =   "Número de Movimiento:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   3600
         TabIndex        =   14
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   4275
      Left            =   60
      TabIndex        =   2
      Top             =   1680
      Width           =   8775
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1140
         TabIndex        =   1
         Top             =   3540
         Width           =   7035
      End
      Begin VB.Label LFecha 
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
         Left            =   4320
         TabIndex        =   19
         Top             =   180
         Width           =   1695
      End
      Begin VB.Label LCheques 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   2715
         Left            =   4320
         TabIndex        =   17
         Top             =   540
         Width           =   4275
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
         Left            =   1320
         TabIndex        =   15
         Top             =   1260
         Width           =   1995
      End
      Begin VB.Label LComisionPesos 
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
         Left            =   1320
         TabIndex        =   11
         Top             =   900
         Width           =   1995
      End
      Begin VB.Label LComisionPorcentaje 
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
         Left            =   1320
         TabIndex        =   9
         Top             =   540
         Width           =   1995
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   300
         Top             =   3360
         Width           =   8175
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   540
         TabIndex        =   8
         Top             =   3600
         Width           =   2115
      End
      Begin VB.Label LSubTotal 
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
         Left            =   1320
         TabIndex        =   6
         Top             =   180
         Width           =   1995
      End
      Begin VB.Label Label9 
         Caption         =   "Sub Total:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión %:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Cheques:"
         Height          =   195
         Index           =   7
         Left            =   3480
         TabIndex        =   10
         Top             =   600
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión $:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   16
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Total:"
         Height          =   195
         Index           =   10
         Left            =   180
         TabIndex        =   18
         Top             =   1320
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   1
         Left            =   3480
         TabIndex        =   20
         Top             =   240
         Width           =   1635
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
            Object.ToolTipText     =   "Cancelación de Entradas a Caja"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   6300
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":5484
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":58D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010903.frx":61B0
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
Attribute VB_Name = "MBUtileriasChequesCancelacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasChequesCancelacion
'   ARCHIVO     : SisCasaEmpeño0208010903.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CHEQUES DE LA FEDERACION: CANCELACIONES
'   FECHA INICIO: 19-NOV-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Dim VCaja As Integer
Dim VFolioGasto As Long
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
          '----- Valido que exista la Entrada a Caja
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEChequesGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "NoMovimiento = " & Val(Campo(0).Text) & " AND " & _
                                                        "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Movimiento de Cheques de la Federación NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Cargo Datos del Cheque de la Federación
             LSubTotal.Caption = IIf(IsNull(D1!SubTotal), "$0.00", Format(D1!SubTotal, "$###,###,##0.00"))
             LComisionPorcentaje.Caption = IIf(IsNull(D1!ComisionPorcentaje), "0.00", Format(D1!ComisionPorcentaje, "##0.00"))
             LComisionPesos.Caption = IIf(IsNull(D1!ComisionPesos), "$0.00", Format(D1!ComisionPesos, "$###,###,##0.00"))
             LTotal.Caption = IIf(IsNull(D1!Total), "$0.00", Format(D1!Total, "$###,###,##0.00"))
             LFecha.Caption = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             LCheques.Caption = DameCHEQUES(NoSucursalGLOBAL, Val(Campo(0).Text))
             VFecha = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
             VCaja = IIf(IsNull(D1!Caja), 0, D1!Caja)
             VFolioGasto = IIf(IsNull(D1!FolioGasto), 0, D1!FolioGasto)
             '----- Valido Cierre Diario
             If ValidaCierre(VFecha) = "SI" Then
                Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Habilito Motivo de Cancelación
             Campo(0).Enabled = False
             Campo(1).Enabled = True
             Campo(0).BackColor = WHITE
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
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
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Establezco Colores
                Campo(1).BackColor = WHITE
                '----- Verifico si se tecleo el Movimiento del Cheque de la Federación
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Movimiento del Cheque de la Federación"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico el Motivo de la Cancelación
                If Val(Len(Campo(0).Text)) = 0 Then
                   MensajeError "Favor de Teclear el Motivo de la Cancelación"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para Cancelar Entradas a Caja
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización Cancelación de Cheques de la Federación"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Cancelar Cheques de la Federación"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Cancelación del Cheque de la Federación
                If Siono("Desea Cancelar este Movimiento ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cancelo Cheque de la Federacion GENERAL
                   Sql = "UPDATE SICAEChequesGeneral SET Estatus = 'C', " & _
                                                        "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                        "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                        "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                        "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "NoMovimiento = " & Val(Campo(0).Text) & " AND " & _
                                                              "Estatus = 'A'"
                   SCONEXION.Execute (Sql)
                   '----- Cancelo Cheque de la Federacion DETALLE
                   Sql = "UPDATE SICAEChequesDetalle SET Estatus = 'C' " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "NoMovimiento = " & Val(Campo(0).Text) & " AND " & _
                                                              "Estatus = 'A'"
                   SCONEXION.Execute (Sql)
                   '----- Cancelo Gasto Generado
                   Sql = "UPDATE SICAEGastosGenerales SET Estatus = 'C', " & _
                                                         "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                         "MotivoCancelacion = 'CANCELACION DE CHEQUE DE LA FEDERACION', " & _
                                                         "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                         "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "FolioGasto = " & VFolioGasto & " AND " & _
                                                               "Estatus = 'A'"
                   SCONEXION.Execute (Sql)
                   '----- Afecto Salida de Billete/Moneda
                   AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "SALIDA", VFecha, VCaja, "PAGO DE CHEQUES DE LA FEDERACION", "+", 0
                   '----- Despliego Mensaje de Final
                   Mensaje "Movimiento de Cheques de la Federación Cancelado con Exito"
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
           Case Is = 1  '----- Cancelar Movimientos de Cheques de la Federación
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LSubTotal.Caption = ""
    LComisionPorcentaje.Caption = ""
    LComisionPesos.Caption = ""
    LTotal.Caption = ""
    LFecha.Caption = ""
    LCheques.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(0).Enabled = True
    Campo(1).Enabled = False
End Sub
