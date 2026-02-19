VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MMUtileriasOroPlataCancelaciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ORO Y PLATA - Opciones: Utilerías: Cancelación de Compras de Oro y Plata"
   ClientHeight    =   4065
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño02120201.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4065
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
         Left            =   1500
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
         Left            =   3720
         TabIndex        =   17
         Top             =   300
         Width           =   4935
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Compra:"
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
         Left            =   3060
         TabIndex        =   18
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   2355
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
         Top             =   1620
         Width           =   7035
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
         Left            =   6840
         TabIndex        =   15
         Top             =   600
         Width           =   1815
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   300
         Top             =   1440
         Width           =   8175
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   540
         TabIndex        =   14
         Top             =   1680
         Width           =   2115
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
         Left            =   1140
         TabIndex        =   12
         Top             =   960
         Width           =   4335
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
         Left            =   3720
         TabIndex        =   10
         Top             =   600
         Width           =   1755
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
         Left            =   1140
         TabIndex        =   8
         Top             =   600
         Width           =   1755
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
         Left            =   1140
         TabIndex        =   6
         Top             =   240
         Width           =   7515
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
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   3060
         TabIndex        =   11
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   180
         TabIndex        =   13
         Top             =   1020
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Index           =   8
         Left            =   5700
         TabIndex        =   16
         Top             =   660
         Width           =   1875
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
            Object.ToolTipText     =   "Cancelación de Compras de Monedas"
            ImageIndex      =   17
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
      Left            =   120
      Top             =   4500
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
            Picture         =   "SisCasaEmpeño02120201.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":4FFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":5316
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120201.frx":5BF0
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
Attribute VB_Name = "MMUtileriasOroPlataCancelaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MMUtileriasOroPlataCancelaciones
'   ARCHIVO     : SisCasaEmpeño02120201.frm
'   FUNCION     : OPCIONES: ORO Y PLATA: UTILERIAS: CANCELACION DE COMPRAS DE ORO Y PLATA
'   FECHA INICIO: 01-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Dim VCaja As Integer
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
          '----- Valido que exista el Folio de Compra de Oro y Plata
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEOroPlataGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                         "Estatus = 'V'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Folio de la Compra NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego Valores de la Boleta
             LCliente.Caption = IIf(IsNull(D1!Cliente), "", Trim(D1!Cliente))
             LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             LFecha.Caption = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             LTotal.Caption = IIf(IsNull(D1!Total), "$0.00", Format(D1!Total, "$##,###,##0.00"))
             LUsuario.Caption = DameUsuario(D1!NoUsuario)
             VFecha = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
             '----- Valido Cierre Diario
             If ValidaCierre(VFecha) = "SI" Then
                Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido que Fecha de Movimiento sea Hoy
             If Val(VFecha) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
                '----- Obtengo Días hacia atrás
                Numero6 = CDate(FechaSISTEMA) - CDate(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4))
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
             '----- Habilito Motivo de Cancelación de Compra de Oro y Plata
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
                '----- Verifico si se tecleo el Folio de la Compra
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Folio de la Compra"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico el Motivo de la Cancelación
                If Val(Len(Campo(0).Text)) = 0 Then
                   MensajeError "Favor de Teclear el Motivo de la Cancelación de la Compra"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Cancelación de la Compra
                If Siono("Desea Cancelar la Compra ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cancelo Datos Generales de Compra de Oro y Plata
                   Sql = "UPDATE SICAEOroPlataGeneral SET Estatus = 'C', " & _
                                                         "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                         "MotivoCancelacion = 'CANCELACION DE COMPRA DE ORO Y PLATA', " & _
                                                         "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                         "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                               "Estatus = 'V'"
                   SCONEXION.Execute (Sql)
                   '----- Cancelo Datos Detalle de Compra de Oro y Plata
                   Sql = "UPDATE SICAEOroPlataDetalle SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                             "Estatus = 'V'"
                   SCONEXION.Execute (Sql)
                   '----- Afecto Entrada de Billete/Moneda
                   AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "SALIDA", VFecha, VCaja, "COMPRA DE ORO Y PLATA", "+", 0
                   '----- Despliego Mensaje de Final
                   Mensaje "Compra de Oro y Plata Cancelada con Exito"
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
           Case Is = 1  '----- Cancelar Compras de Oro y Plata
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LCliente.Caption = ""
    LBolsa.Caption = ""
    LTotal.Caption = ""
    LFecha.Caption = ""
    LUsuario.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(0).Enabled = True
    Campo(1).Enabled = False
End Sub
