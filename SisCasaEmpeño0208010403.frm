VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasFlujoEntradasCaja 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Flujo de Caja: Entradas a Caja"
   ClientHeight    =   5280
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010403.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5280
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFecha 
      Height          =   795
      Left            =   60
      TabIndex        =   11
      Top             =   900
      Width           =   8775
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
         Left            =   2160
         TabIndex        =   15
         Top             =   300
         Width           =   6435
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha de Entrada a Caja:"
         Height          =   195
         Left            =   180
         TabIndex        =   16
         Top             =   360
         Width           =   2355
      End
   End
   Begin VB.Frame FDatos 
      Height          =   3555
      Left            =   60
      TabIndex        =   10
      Top             =   1680
      Width           =   8775
      Begin VB.CheckBox PagoGasto 
         Caption         =   "Pago de un Gasto General"
         Height          =   195
         Left            =   1440
         TabIndex        =   9
         Top             =   3180
         Width           =   2835
      End
      Begin VB.ComboBox Caja 
         Height          =   315
         Left            =   4260
         TabIndex        =   3
         Top             =   1320
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   6
         Left            =   3000
         TabIndex        =   8
         Top             =   2760
         Width           =   5595
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   1440
         TabIndex        =   7
         Top             =   2760
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   4
         Left            =   1440
         TabIndex        =   6
         Top             =   2400
         Width           =   7155
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1440
         TabIndex        =   5
         Top             =   2040
         Width           =   7155
      End
      Begin VB.ComboBox TipoGasto 
         Height          =   315
         Left            =   1440
         TabIndex        =   0
         Top             =   240
         Width           =   7155
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   675
         Index           =   0
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   600
         Width           =   7155
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1440
         TabIndex        =   4
         Top             =   1680
         Width           =   7155
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   2
         Top             =   1320
         Width           =   1995
      End
      Begin VB.Label Label4 
         Caption         =   "Caja:"
         Height          =   195
         Left            =   3660
         TabIndex        =   22
         Top             =   1380
         Width           =   1635
      End
      Begin VB.Label Label9 
         Caption         =   "Adicional:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   21
         Top             =   2820
         Width           =   2655
      End
      Begin VB.Label Label3 
         Caption         =   "Recibido Por:"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   1740
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Concepto Flujo:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   300
         Width           =   1635
      End
      Begin VB.Label Label2 
         Caption         =   "Importe:"
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   1380
         Width           =   2115
      End
      Begin VB.Label LMotivo 
         Caption         =   "Observación:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   660
         Width           =   2115
      End
      Begin VB.Label Label9 
         Caption         =   "Entregado Por:"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   17
         Top             =   2100
         Width           =   2655
      End
      Begin VB.Label Label9 
         Caption         =   "Autorizado Por:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   20
         Top             =   2460
         Width           =   2655
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   12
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
            Object.ToolTipText     =   "Guarda Entradas a Caja"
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
      Left            =   120
      Top             =   5640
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
            Picture         =   "SisCasaEmpeño0208010403.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":4FFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010403.frx":58D6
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
Attribute VB_Name = "MBUtileriasFlujoEntradasCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasFlujoEntradasCaja
'   ARCHIVO     : SisCasaEmpeño0208010403.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: FLUJO DE CAJA: ENTRADAS A CAJA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim CLetras As String
Dim FolioSiguiente As Long
Dim FolioGasto As Long
Dim FolioEntrada As Long
Dim FechaPROCESO As String
Dim VGastoGENERAL As Double
Dim VGastoCONCEPTO As Integer
Dim VDiferencia As Double
Private Sub Caja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Caja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 1 Then
       Campo(1).Text = Format(Campo(1).Text, "###########0.00")
    End If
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
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 1 Then
       Campo(1).Text = Format(Campo(1).Text, "$###,###,##0.00")
    End If
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Tipos de Conceptos Capturados
    If Vacio(TipoGasto.Text) = "S" Then
       Mensaje "NO puede haber Entradas a Caja si no existe al menos" & Salto & _
               "un Concepto de Flujo de Caja dado de Alta"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Cajas Capturadas
    If Vacio(Caja.Text) = "S" Then
       Mensaje "NO puede haber Entradas a Caja si no existe al menos" & Salto & _
               "una Caja dada de Alta"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Proceso
    FechaPROCESO = FechaSISTEMA
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
    '----- Cargo Conceptos
    CargoConceptos
    '----- Cargo Cajas
    CargoCajas
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 120
    Campo(1).MaxLength = 15
    Campo(2).MaxLength = 60
    Campo(3).MaxLength = 60
    Campo(4).MaxLength = 60
    Campo(5).MaxLength = 20
    Campo(6).MaxLength = 60
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub LFechaPago_DblClick()
    '----- Determino Fecha de Movimiento
    If PrimerCierre() = "NO" Then
       If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "NO" Then
          If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
             '----- Verifico Autorización de Cambio de Fecha
             SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
             SWAutorizado = False
             NoUsuarioAutorizoGLOBAL = 0
             MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cambio de Fecha"
             MBCapturaUsuario.Show 1
             DoEvents
             If SWAutorizado = False Then
                Mensaje "Usted NO está autorizado para Cambiar la Fecha"
                Exit Sub
             End If
             '----- Retrocedo 1 día la Fecha de Proceso
             FechaPROCESO = FechaSISTEMACierre
          Else
             FechaPROCESO = FechaSISTEMA
          End If
       Else
          FechaPROCESO = FechaSISTEMA
       End If
    Else
       FechaPROCESO = FechaSISTEMA
    End If
    '----- Despliego Fecha de Proceso
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido Fecha Cerrada
                If ValidaCierre(Format(FechaPROCESO, "yyyymmdd")) = "SI" Then
                   MensajeError "Fecha CERRADA, Movimiento NO Procede"
                   Limpiar
                   TipoGasto.SetFocus
                   Exit Sub
                End If
                '----- Valido Observación
                If Vacio(Campo(0).Text) = "S" Then
                   MensajeError "Observación Inválida"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Importe
                If Val(Format(Campo(1).Text, "00000000000000.00")) = 0 Then
                   MensajeError "Importe Inválido"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido Importe con más de 1 Punto DECIMAL
                If ValidaPuntos(Campo(1).Text) = "SI" Then
                   MensajeError "El Importe es Inválido porque tiene más de 1 Punto Decimal"
                   Campo(1).BackColor = YELLOW
                   Campo(1).SelStart = 0
                   Campo(1).SelLength = Len(Campo(1).Text)
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido Recibido
                If Vacio(Campo(2).Text) = "S" Then
                   MensajeError "Nombre de Quién Recibió Inválido"
                   Campo(2).SetFocus
                   Exit Sub
                End If
                '----- Valido Entregado
                If Vacio(Campo(3).Text) = "S" Then
                   MensajeError "Nombre de Quién Entregó Inválido"
                   Campo(3).SetFocus
                   Exit Sub
                End If
                '----- Valido Autorizo
                If Vacio(Campo(4).Text) = "S" Then
                   MensajeError "Nombre de Quien Autorizó Inválido"
                   Campo(4).SetFocus
                   Exit Sub
                End If
                '----- Obtengo Importe del GASTO
                VGastoGENERAL = DameImporteGasto(NoSucursalGLOBAL, Val(Campo(5).Text))
                '----- Obtengo Concepto del GASTO
                VGastoCONCEPTO = DameConceptoGasto(NoSucursalGLOBAL, Val(Campo(5).Text))
                '----- Valido Pago de Gasto General
                If PagoGasto.Value = 1 Then
                   '----- Valido si se capturo el Folio de Gasto General
                   If Val(Campo(5).Text) = 0 Then
                      MensajeError "Folio de Gasto General NO Capturado"
                      Campo(5).SetFocus
                      Exit Sub
                   End If
                   '----- Valido Folio de Gasto
                   If DameGastoPagado(NoSucursalGLOBAL, Val(Campo(5).Text)) = "SI" Then
                      MensajeError "Folio de Gasto General Capturado YA esta PAGADO"
                      PagoGasto.SetFocus
                      Exit Sub
                   End If
                   '----- Valido si Folio de Gasto EXISTE
                   If DameGastoPagado(NoSucursalGLOBAL, Val(Campo(5).Text)) = "*" Then
                      MensajeError "Folio de Gasto General Capturado NO Existe"
                      Campo(5).SetFocus
                      Exit Sub
                   End If
                   '----- Valido Número de Concepto
                   If VGastoCONCEPTO <> 35 And VGastoCONCEPTO <> 17 Then
                      '----- Valido Importe ENTRADA contra Importe GASTO
                      If Val(Format(Campo(1).Text, "000000000000000.00")) <> VGastoGENERAL Then
                         MensajeError "Importe a Pagar del GASTO GENERAL es DIFERENTE al" & Salto & _
                                      "importe de la Entrada de Caja"
                         Campo(1).SetFocus
                         Exit Sub
                      End If
                   Else
                      '----- GASTO DE CARTERA FINAL DEL SISTEMA ANTERIOR
                      If Val(Format(Campo(1).Text, "000000000000000.00")) > VGastoGENERAL Then
                         MensajeError "Importe a Pagar del GASTO GENERAL es MAYOR al" & Salto & _
                                      "importe de la Entrada de Caja"
                         Campo(1).SetFocus
                         Exit Sub
                      End If
                   End If
                End If
                '----- Valido Nulos
                If Vacio(Campo(5).Text) = "S" Then Campo(5).Text = " "
                If Vacio(Campo(6).Text) = "S" Then Campo(6).Text = " "
                '----- Restablezco Colores
                For I = 0 To 6: Campo(I).BackColor = WHITE: Next I
                '----- Confirmar Entrada a Caja
                If Siono("Están los Datos Correctos ?") = True Then
                   Screen.MousePointer = 11
                   '----- Guardo Entrada a Caja
                   FolioSiguiente = DameFolioEntradaCaja(NoSucursalGLOBAL)
                   Sql = "INSERT INTO SICAEGastosEntradasCaja(NoSucursal, FolioEntrada, FechaEntrada, HoraEntrada, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioSalida) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaPROCESO, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & Campo(0).Text & "', " & Val(Format(Campo(1).Text, "00000000000000.00")) & ", '" & Campo(2).Text & "', '" & Campo(3).Text & "', '" & Campo(4).Text & "', " & DameNumeroConceptoFlujoCaja(TipoGasto.Text, "ENTRADA") & ", '" & Campo(5).Text & "', '" & Campo(6).Text & "', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroCaja(Caja.Text) & ", 'NO', 0)"
                   SCONEXION.Execute (Sql)
                   '----- Actualizo ENTRADA en como Pago de GASTO GENERAL
                   If PagoGasto.Value = 1 Then
                      '----- Actualizo GASTO GENERAL
                      Sql = "UPDATE SICAEGastosGenerales SET Pagado = 'SI', " & _
                                                            "FolioEntrada = " & FolioSiguiente & " " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioGasto = " & Val(Campo(5).Text)
                      SCONEXION.Execute (Sql)
                      '----- Calculo Diferencia de Importe
                      VDiferencia = VGastoGENERAL - Val(Format(Campo(1).Text, "000000000000000.00"))
                      '----- Pago PARCIAL de CARTERA FINAL DEL SISTEMA ANTERIOR
                      If VGastoCONCEPTO = 35 Then
                         If VDiferencia > 0 Then
                            '----- Generación Automática de GASTO PARCIAL
                            FolioGasto = DameFolioGastoGenetal(NoSucursalGLOBAL)
                            Sql = "INSERT INTO SICAEGastosGenerales(NoSucursal, FolioGasto, FechaGasto, HoraGasto, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, GastoPorComprobar, FolioGXC, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioEntrada) " & _
                                  "VALUES(" & NoSucursalGLOBAL & ", " & FolioGasto & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGO PARCIAL DE GASTO DE CARTETA FINAL DEL SISTEMA ANTERIOR', " & VDiferencia & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 35, ' ', ' ', 0, 0, 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroCaja(Caja.Text) & ", 'NO', 0)"
                            SCONEXION.Execute (Sql)
                            '----- Generación Automática de ENTRADA PARCIAL
                            FolioEntrada = DameFolioEntradaCaja(NoSucursalGLOBAL)
                            Sql = "INSERT INTO SICAEGastosEntradasCaja(NoSucursal, FolioEntrada, FechaEntrada, HoraEntrada, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioSalida) " & _
                                  "VALUES(" & NoSucursalGLOBAL & ", " & FolioEntrada & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGO PARCIAL DE GASTO DE CARTETA FINAL DEL SISTEMA ANTERIOR', " & VDiferencia & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 35, ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroCaja(Caja.Text) & ", 'NO', 0)"
                            SCONEXION.Execute (Sql)
                         End If
                      End If
                      '----- Pago PARCIAL de PRESTAMOS PERSONALES
                      If VGastoCONCEPTO = 17 Then
                         If VDiferencia > 0 Then
                            '----- Generación Automática de GASTO PARCIAL
                            FolioGasto = DameFolioGastoGenetal(NoSucursalGLOBAL)
                            Sql = "INSERT INTO SICAEGastosGenerales(NoSucursal, FolioGasto, FechaGasto, HoraGasto, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, GastoPorComprobar, FolioGXC, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioEntrada) " & _
                                  "VALUES(" & NoSucursalGLOBAL & ", " & FolioGasto & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGO PARCIAL DE PRESTAMOS PERSONALES', " & VDiferencia & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 17, ' ', ' ', 0, 0, 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroCaja(Caja.Text) & ", 'NO', 0)"
                            SCONEXION.Execute (Sql)
                            '----- Generación Automática de ENTRADA PARCIAL
                            FolioEntrada = DameFolioEntradaCaja(NoSucursalGLOBAL)
                            Sql = "INSERT INTO SICAEGastosEntradasCaja(NoSucursal, FolioEntrada, FechaEntrada, HoraEntrada, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioSalida) " & _
                                  "VALUES(" & NoSucursalGLOBAL & ", " & FolioEntrada & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGO PARCIAL DE PRESTAMOS PERSONALES', " & VDiferencia & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 17, ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroCaja(Caja.Text) & ", 'NO', 0)"
                            SCONEXION.Execute (Sql)
                         End If
                      End If
                   End If
                   '----- Captura Denominación de BILLETE / MONEDA
                   Screen.MousePointer = 0
                   CantidadImportePASO = Val(Format(Campo(1).Text, "00000000000000.00"))
                   CambioPASO = 0
                   MensajePASO = "SI"
                   NoCajaPASO = DameNumeroCaja(Caja.Text)
                   ProvienePASO = "ENTRADAS A CAJA"
                   TipoPASO = "ENTRADA"
                   SignoPASO = "+"
                   FolioMovimientoPASO = FolioSiguiente
                   PagoPASO = 0
                   MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & DameNumeroCaja(Caja.Text)
                   MBCapturaDenominacion.LImporte.Caption = Format(Campo(1).Text, "$###,###,##0.00")
                   MBCapturaDenominacion.Show 1
                   DoEvents
                   '----- Imprimo la Entrada a Caja
                   If ConTICKET = "SI" Then
                      If Siono("Desea Imprimir el Ticket?") = True Then
                         ImprimeTicketEntradaCaja FolioSiguiente
                      End If
                   End If
                End If
                '----- Limpio Campos
                Limpiar
                TipoGasto.ListIndex = 0
                TipoGasto.SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                TipoGasto.ListIndex = 0
                TipoGasto.SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub TipoGsto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub PagoGasto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub TipoGasto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Captura de Entradas a Caja
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = ""
    Campo(3).Text = ""
    Campo(4).Text = ""
    Campo(5).Text = ""
    Campo(6).Text = ""
    FechaPROCESO = FechaSISTEMA
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
    If Vacio(TipoGasto.Text) = "N" Then TipoGasto.ListIndex = 0
    If Vacio(Caja.Text) = "N" Then Caja.ListIndex = 0
End Sub
Private Sub ImprimeTicketEntradaCaja(F As Long)
    Toolbar1.Buttons(1).Enabled = False: Toolbar1.Buttons(2).Enabled = False: Toolbar1.Buttons(3).Enabled = False
    Opciones(1).Enabled = False: Opciones(2).Enabled = False: Opciones(3).Enabled = False
    '----- Cantidad en Letras
    CLetras = Left(MNLetters(Val(Format(Campo(1).Text, "00000000000000.00"))), 120)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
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
    Printer.Print " " + AjustaCentro("ENTRADA A CAJA", 20)
    Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("CONCEPTO DE FLUJO DE CAJA", 30)
    Printer.Print AjustaCentro(TipoGasto.Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("IMPORTE: " + Format(Val(Format(Campo(1).Text, "00000000000000.00")), "$###,##0.00"), 30)
    Printer.FontSize = 8
    Printer.Print " " + Trim(Mid(CLetras, 1, 35))
    If Val(Len(Mid(CLetras, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 36, 35))
    End If
    If Val(Len(Mid(CLetras, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 71, 35))
    End If
    If Val(Len(Mid(CLetras, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 106, 35))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("NUMERO DE CAJA: " + Caja.Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("O B S E R V A C I O N", 30)
    Printer.FontSize = 8
    Printer.Print " " + Trim(Mid(Campo(0).Text, 1, 35))
    If Val(Len(Mid(Campo(0).Text, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(Campo(0).Text, 36, 35))
    End If
    If Val(Len(Mid(Campo(0).Text, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(Campo(0).Text, 71, 35))
    End If
    If Val(Len(Mid(Campo(0).Text, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(Campo(0).Text, 106, 35))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("A U T O R I Z O", 30)
    Printer.FontSize = 8
    Printer.Print AjustaCentro(Trim(Mid(Campo(4).Text, 1, 35)), 35)
    If Val(Len(Mid(Campo(4).Text, 36, 35))) <> 0 Then
       Printer.Print AjustaCentro(Trim(Mid(Campo(4).Text, 36, 35)), 35)
    End If
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("RECIBIDO POR", 30)
    Printer.Print " " + AjustaCentro(Campo(2).Text, 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("ENTREGADO POR", 30)
    Printer.Print " " + AjustaCentro(Campo(3).Text, 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaPROCESO, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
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
Private Sub CargoConceptos()
    '----- Cargo Conceptos de Flujo de Caja
    Sql = "SELECT * FROM SICAECatalogoConceptos WHERE Tipo = 'ENTRADA' ORDER BY Descripcion"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       TipoGasto.Clear
       While Not D1.EOF
             '----- Agrego Concepto
             TipoGasto.AddItem Trim(D1!Descripcion)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       TipoGasto.ListIndex = 0
    End If
End Sub
Private Sub CargoCajas()
    '----- Cargo Cajas
    Sql = "SELECT * FROM SICAECatalogoCajas ORDER BY NombreCaja"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Caja.Clear
       While Not D1.EOF
             '----- Agrego Caja
             Caja.AddItem Trim(D1!NombreCaja)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Caja.ListIndex = 0
    End If
End Sub

