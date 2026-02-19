VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasAdjudicacionCancelacionRecuperacion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Adjudicación: Cancelación de Recuperación"
   ClientHeight    =   5190
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8865
   Icon            =   "SisCasaEmpeño0208010305.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5190
   ScaleWidth      =   8865
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   28
      Top             =   4440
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
         Left            =   180
         TabIndex        =   29
         Top             =   240
         Width           =   8175
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   8775
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1980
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
         Left            =   4140
         TabIndex        =   7
         Top             =   300
         Width           =   4455
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   3540
         TabIndex        =   5
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Recuperación:"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   2715
      Left            =   60
      TabIndex        =   2
      Top             =   1740
      Width           =   8775
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   1
         Top             =   2040
         Width           =   7455
      End
      Begin VB.Label LFolio 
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
         TabIndex        =   26
         Top             =   240
         Width           =   1035
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   795
         Left            =   180
         Top             =   1800
         Width           =   8415
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   360
         TabIndex        =   25
         Top             =   2100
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
         Left            =   7680
         TabIndex        =   20
         Top             =   600
         Width           =   975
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
         Width           =   6375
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
         Left            =   3000
         TabIndex        =   8
         Top             =   240
         Width           =   5655
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   2400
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
      Begin VB.Label Label9 
         Caption         =   "Folio Boleta:"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   27
         Top             =   300
         Width           =   1335
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   8865
      _ExtentX        =   15637
      _ExtentY        =   1588
      ButtonWidth     =   3360
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar        "
            Object.ToolTipText     =   "Cancela la Boleta Recuperada"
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
      Left            =   60
      Top             =   5640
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
            Picture         =   "SisCasaEmpeño0208010305.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":4E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":52A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010305.frx":5B7C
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
Attribute VB_Name = "MBUtileriasAdjudicacionCancelacionRecuperacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasAdjudicacionCancelacionRecuperacion
'   ARCHIVO     : SisCasaEmpeño0208010305.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: ADJUDICACION: CANCELACION DE RECUPERACIONES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VClienteIdentificacion As String
Dim VFecha As String
Dim VTipoPrestamo As String
Dim VFolio As Long
Dim VFolioNuevoPrestamo As Long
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
             '----- Verifico Folio de Recuperación
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletasRecuperadas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "FolioRecuperacion = " & Val(Campo(0).Text)
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = False Then
                VFolio = IIf(IsNull(D1!FolioBoleta), 0, D1!FolioBoleta)
                VFolioNuevoPrestamo = IIf(IsNull(D1!FolioNuevoPrestamo), 0, D1!FolioNuevoPrestamo)
                VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
                VFecha = IIf(IsNull(D1!FechaRecuperacion), "", D1!FechaRecuperacion)
             Else
                Mensaje "El Número de Folio de Recuperación NO Existe"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Verifico si existe la Boleta
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                    "Folio = " & VFolio & " AND " & _
                                                    "TipoPrestamo = '" & VTipoPrestamo & "'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             '----- Cargo Datos de la Boleta
             If Datavacio(D1, "") = False Then
                '----- Despliego Tipo de Prestamo
                If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
                '----- Despliego valores de la Boleta
                VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
                VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
                LFolio.Caption = VFolio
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
                   LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                   LPagos.Caption = 1
                End If
             Else
                MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido Cierre Diario
             If ValidaCierre(VFecha) = "SI" Then
                Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido qie la Boleta sea de dia de hoy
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
             '----- Activo Motivo
             Campo(1).Enabled = True
             Campo(0).Enabled = False
             Campo(0).BackColor = WHITE
          Else
             Campo(0).SetFocus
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
                '----- Verifico si se tecleo el Folio de Recuperación
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de Recuperación"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que este Capturado el Motivo de Cancelación de la Boleta Recuperada
                If Val(Len(Campo(1).Text)) = 0 Then
                   MensajeError "El Motivo de la Cancelación de la Boleta Recuperada es OBLIGATORIO"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para la Cancelación de Boletas Recuperadas
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cancelación de Boleta Recuperada"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Cancelar Boletas Recuperadas"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Cancelación de Boleta
                If Siono("Desea Confirmar la Cancelación de la Boleta Recuperada ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cancelo Boleta Recuperada
                   Sql = "UPDATE SICAEBoletasRecuperadas SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                            "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioRecuperacion = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                   '----- Cancelo Recargos
                   Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "FolioBoleta = " & VFolio & " AND " & _
                                                                             "TipoPago = " & IIf(VTipoPrestamo = "PF", 4, 6)
                   SCONEXION.Execute (Sql)
                   '----- Cancelo Préstamo Nuevo
                   If VFolioNuevoPrestamo <> 0 Then
                      '----- Cancelo Boleta Nueva solo en el caso de ser el mismo día de la Recuperacion de la Boleta
                      If Val(VFecha) = Val(Format(FechaSISTEMA, "yyyymmdd")) Then
                         '----- Cancelo Boleta Nueva
                         Sql = "UPDATE SICAEBoletas SET Estatus = 'CA', " & _
                                                       "NoAutorizoCancelar = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                       "MotivoCancelar = '" & Campo(1).Text & "', " & _
                                                       "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                       "AbonoCapital = 'NO', FolioAbonoCapital = 0, FolioCambiate = 0 " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Folio = " & VFolioNuevoPrestamo & " AND " & _
                                                             "TipoPrestamo = '" & VTipoPrestamo & "'"
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Movimientos de Caja
                         Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                                               "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                               "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                               "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "Folio = " & VFolioNuevoPrestamo & " AND " & _
                                                                     "TipoPrestamo = '" & VTipoPrestamo & "'"
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Pagos Acumulados
                         Sql = "UPDATE SICAEPagosAcumulados SET Estatus = 'C' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                   "FolioBoleta = " & VFolioNuevoPrestamo
                         SCONEXION.Execute (Sql)
                         '----- Cancelo Pagos o Refrendos según sea el caso
                         If VTipoPrestamo = "PF" Then
                            '----- Cancelo Pagos
                            Sql = "UPDATE SICAEPagosFijos SET Estatus = 'CA' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                  "Folio = " & VFolioNuevoPrestamo & " AND " & _
                                                                                  "Estatus = 'PE'"
                            SCONEXION.Execute (Sql)
                         Else
                            '----- Cancelo Refrendos
                            Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'CA' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                          "Folio = " & VFolioNuevoPrestamo & " AND " & _
                                                                                          "Estatus = 'PE'"
                            SCONEXION.Execute (Sql)
                         End If
                      End If
                   End If
                   '----- Despliego Mensaje de Final
                   Mensaje "Boleta Recuperada Cancelada con Exito"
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
           Case Is = 1  '----- Cancelar Boletas Recuperadas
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
    LFolio.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(1).Enabled = False
    Campo(0).Enabled = True
End Sub
