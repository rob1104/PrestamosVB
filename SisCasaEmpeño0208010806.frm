VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasProcesosNotasCredito 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Procesos: Notas de Crédito"
   ClientHeight    =   6225
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010806.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   38
      Top             =   5460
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
         TabIndex        =   39
         Top             =   240
         Width           =   7575
      End
   End
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   7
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
         TabIndex        =   33
         Top             =   300
         Width           =   4035
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Boleta:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   8
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Left            =   2940
         TabIndex        =   34
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3795
      Left            =   60
      TabIndex        =   6
      Top             =   1680
      Width           =   8775
      Begin SicaeMATAMOROS.AutoCompleteCombo Usuario 
         Height          =   315
         Left            =   1260
         TabIndex        =   3
         Top             =   3060
         Width           =   6915
         _ExtentX        =   12197
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1260
         TabIndex        =   2
         Top             =   2700
         Width           =   1815
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1260
         TabIndex        =   1
         Top             =   2340
         Width           =   6915
      End
      Begin VB.Label Label6 
         Caption         =   "Caja:"
         Height          =   195
         Left            =   480
         TabIndex        =   37
         Top             =   3120
         Width           =   1935
      End
      Begin VB.Label LDias 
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
         Left            =   7620
         TabIndex        =   5
         Top             =   2700
         Width           =   555
      End
      Begin VB.Label LMaximo 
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
         Left            =   5100
         TabIndex        =   4
         Top             =   2700
         Width           =   1815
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
         TabIndex        =   31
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
         TabIndex        =   29
         Top             =   1320
         Width           =   1755
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   1395
         Left            =   300
         Top             =   2220
         Width           =   8175
      End
      Begin VB.Label Label2 
         Caption         =   "Cantidad:"
         Height          =   195
         Left            =   480
         TabIndex        =   28
         Top             =   2760
         Width           =   2115
      End
      Begin VB.Label LMotivo 
         Caption         =   "Autorizo:"
         Height          =   195
         Left            =   480
         TabIndex        =   27
         Top             =   2400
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
         Left            =   4020
         TabIndex        =   25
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
         TabIndex        =   23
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
         Left            =   7440
         TabIndex        =   20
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
         TabIndex        =   19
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
         TabIndex        =   18
         Top             =   1320
         Width           =   1755
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5760
         TabIndex        =   17
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   5760
         TabIndex        =   16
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
         TabIndex        =   14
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
         TabIndex        =   12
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
         TabIndex        =   10
         Top             =   240
         Width           =   6135
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   180
         TabIndex        =   13
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   3120
         TabIndex        =   15
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   180
         TabIndex        =   22
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   3120
         TabIndex        =   24
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   3120
         TabIndex        =   26
         Top             =   1740
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Index           =   8
         Left            =   180
         TabIndex        =   32
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión:"
         Height          =   195
         Index           =   7
         Left            =   180
         TabIndex        =   30
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Monto Máximo a Bonificar:"
         Height          =   195
         Index           =   2
         Left            =   3120
         TabIndex        =   35
         Top             =   2760
         Width           =   2655
      End
      Begin VB.Label Label9 
         Caption         =   "Días:"
         Height          =   195
         Index           =   9
         Left            =   7080
         TabIndex        =   36
         Top             =   2760
         Width           =   675
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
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
            Object.ToolTipText     =   "Generación de Notas de Crédito"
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
      Left            =   240
      Top             =   7620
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
            Picture         =   "SisCasaEmpeño0208010806.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":49C8
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010806.frx":52A2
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
Attribute VB_Name = "MBUtileriasProcesosNotasCredito"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasProcesosNotasCredito
'   ARCHIVO     : SisCasaEmpeño0208010806.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PROCESOS: NOTAS DE CREDITO
'   FECHA INICIO: 27-FEB-2011
'   FECHA U.MOD.: 29-ENE-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VTotalPagado As Double
Dim VTotalRecibido As Double
Dim VClienteIdentificacion As String
Dim VFechaVencimiento As String
Dim FolioNota As Long
Dim VMaximo As Double
Dim VPeriodo As Integer
Dim VDias As Integer
Dim VTipoPrestamo As String
Dim VFechaLiquidacion As String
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
                                                      "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                      "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             Mensaje "La Boleta YA tiene una Nota de Crédito" & Salto & _
                     "NO Procede la generación de una nueva Nota"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Verifico si existe la Boleta
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             '----- Cargo Datos de la Boleta
             VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
             VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
             '----- Valido que la Boleta este Liquidada
             If VEstatusBoleta <> "LI" And VEstatusBoleta <> "FA" Then
                Mensaje "Para poder generar una Nota de Crédito la Boleta" & Salto & _
                        "debe de estar Liquidada, de otra manera NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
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
             '----- Obtengo Fecha de Liquidación de la Boleta
             If VTipoPrestamo = "PF" Then
                CantidadPASO = 0
                VFechaLiquidacion = DameFechaLiquidacionFijos(NoSucursalGLOBAL, Val(Campo(0).Text))
                If VFechaLiquidacion = "N" Then
                   Mensaje "La Liquidación de la Boleta NO Procede para la" & Salto & Salto & _
                           "Generación de una Nota de Crédito"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
             Else
                VFechaLiquidacion = DameFechaLiquidacionTradicional(NoSucursalGLOBAL, Val(Campo(0).Text))
             End If
             '----- Valido Fecha de Liquidación
             If Val(Format(VFechaLiquidacion, "yyyymmdd")) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
                '----- Obtengo Días hacia atrás
                Numero6 = CDate(FechaSISTEMA) - CDate(VFechaLiquidacion)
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
             '----- Despliego Tipo de Prestamo
             If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
             '----- Obtengo Datos del Cliente
             VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
             '----- Despliego valores de la Boleta
             LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
             LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
             LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
             LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
             LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
             LComision.Caption = IIf(IsNull(D1!Interes), "$0.00", Format(D1!Interes, "$##,###,##0.00"))
             LTotal.Caption = Format(Val(StripString(LPrestamo.Caption)) + Val(StripString(LComision.Caption)), "$##,###,##0.00")
             LUsuario.Caption = DameUsuario(D1!NoUsuario)
             If VTipoPrestamo = "PF" Then
                LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                VPeriodo = IIf(IsNull(D1!Periodo), 0, DamePeriodoFijosDias(D1!Periodo))
             Else
                LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                LMeses.Caption = IIf(IsNull(D1!Periodo), "", D1!Periodo & " DIAS")
                VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
             End If
             '----- Calculo Días de Bonificación
             If VTipoPrestamo = "TR" Then
                VDias = DameDiasBonificacionTradicional(NoSucursalGLOBAL, Val(Campo(0).Text))
             Else
                VDias = DameDiasBonificacionFijos(NoSucursalGLOBAL, Val(Campo(0).Text))
             End If
             '----- Valido Días
             If VDias = 0 Then
                MensajeError "La Boleta NO tiene posibilidades de tener una Bonificación de Comisiones"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido que Días Transcurridos como máximo no sea mayor del Périodo mínimo
             If VDias > VPeriodo Then VDias = VPeriodo
             LDias.Caption = VDias
             '----- Calculo Máximo a Bonificar
             If VTipoPrestamo = "TR" Then
                '----- Tradicional
                VMaximo = Round((Val(StripString(LComision.Caption)) / VPeriodo) * VDias, 0)
                LMaximo.Caption = Format(VMaximo, "$##,###,##0.00")
             Else
                '----- Fijos
                VMaximo = Round((CantidadPASO / VPeriodo) * VDias, 0)
                LMaximo.Caption = Format(VMaximo, "$##,###,##0.00")
             End If
             '----- Habilito Datos de Captura
             Campo(0).Enabled = False
             Campo(1).Enabled = True
             Campo(2).Enabled = True
             Usuario.Enabled = True
             Campo(0).BackColor = WHITE
             Exit Sub
          Else
             MensajeError "El Número de la Boleta NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       If Index = 2 Then
          '----- Valido Cantidad de la Nota de Crédito
          If VMaximo <> 0 Then
             If Val(Campo(2).Text) > VMaximo Then
                MensajeError "La Cantidad de la Nota de Crédito NO puede ser Mayor" & Salto & _
                             "del Monto Máximo a Bonificar"
                Campo(2).Text = "0"
                Campo(2).SelStart = 0: Campo(2).SelLength = Len(Campo(2).Text)
                Campo(2).SetFocus
                Exit Sub
             End If
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Usuarios Capturados
    If Vacio(Usuario.Text) = "S" Then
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
    Campo(1).MaxLength = 60
    Campo(2).MaxLength = 14
    '----- Carga Usuarios
    CargaUsuarios
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Restablezco Colores
                Campo(1).BackColor = WHITE
                Campo(2).BackColor = WHITE
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que el la cantidad de la Nota de Crédito no sea mayor del monto posible a bonificar
                If VMaximo <> 0 Then
                   If Val(Campo(2).Text) > VMaximo Then
                      MensajeError "La Cantidad de la Nota de Crédito NO puede ser Mayor" & Salto & _
                                   "del Monto Máximo a Bonificar"
                      Campo(2).Text = "0"
                      Campo(2).SelStart = 0: Campo(2).SelLength = Len(Campo(2).Text)
                      Campo(2).SetFocus
                      Exit Sub
                   End If
                End If
                '----- Valido que el la cantidad de la Nota de Crédito no sea CERO
                If Val(Campo(2).Text) <= 0 Then
                   MensajeError "La Cantidad de la Nota de Crédito NO puede ser Menor" & Salto & _
                                "o igual a CERO"
                   Campo(2).Text = "0"
                   Campo(2).SelStart = 0: Campo(2).SelLength = Len(Campo(2).Text)
                   Campo(2).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Nota de Crédito
                If Siono("Desea Confirmar la Nota de Crédito ?") = True Then
                   Screen.MousePointer = 11
                   '----- Guardo Nota de Crédito
                   FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
                   Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", '" & VTipoPrestamo & "', " & DameNumeroUsuario(Usuario.Text) & ", '" & Trim(Campo(1).Text) & "', " & Val(Campo(2).Text) & ", " & VMaximo & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                   SCONEXION.Execute (Sql)
                   '----- Imprimo la Nota de Crédito
                   If ConTICKET = "SI" Then
                      ImprimeTicketNotaCredito FolioNota
                   End If
                   '----- Despliego Mensaje de Final
                   Mensaje "Nota de Crédito realizada con Exito"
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
           Case Is = 1  '----- Notas de Crédito
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Usuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Usuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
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
    LMaximo.Caption = ""
    LDias.Caption = ""
    LTipoPrestamo.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = ""
    Campo(0).Enabled = True
    Campo(1).Enabled = False
    Campo(2).Enabled = False
    If Vacio(Usuario.Text) = "N" Then Usuario.ListIndex = 0
    Usuario.Enabled = False
End Sub
Private Sub ImprimeTicketNotaCredito(F As Long)
    Toolbar1.Buttons(1).Enabled = False: Toolbar1.Buttons(2).Enabled = False: Toolbar1.Buttons(3).Enabled = False
    Opciones(1).Enabled = False: Opciones(2).Enabled = False: Opciones(3).Enabled = False
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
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
    Printer.Print " " + "===================="
    Printer.Print " " + AjustaCentro("NOTA DE CREDITO", 20)
    If VTipoPrestamo = "PF" Then
       Printer.Print " " + AjustaCentro("PAGOS", 20)
    Else
       Printer.Print " " + AjustaCentro("TRADICIONAL", 20)
    End If
    Printer.Print " " + "===================="
    Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print " C L I E N T E: " & LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print "  NO. BOLETA    : " + AjustaDer(Val(Campo(0).Text), 11)
    Printer.Print "  PRESTAMO      : " + AjustaDer(LPrestamo.Caption, 11)
    Printer.Print "  COMISION      : " + AjustaDer(LComision.Caption, 11)
    Printer.Print "  TOTAL         : " + AjustaDer(LTotal.Caption, 11)
    Printer.Print "  BONIFICACION  : " + AjustaDer(Format(Val(Campo(2).Text), "$##,###,##0.00"), 11)
    Printer.Print "  RESTO COMISION: " + AjustaDer(Format(Val(StripString(LComision.Caption)) - Val(Campo(2).Text), "$##,###,##0.00"), 11)
    Printer.Print "  AUTORIZO"
    Printer.Print " " + Mid(Campo(1).Text, 1, 30)
    If Val(Len(Mid(Campo(1).Text, 31, 30))) <> 0 Then
       Printer.Print " " + Mid(Campo(1).Text, 31, 30)
    End If
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(Usuario.Text, 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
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
Private Sub CargaUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'ADMINISTRADOR' AND " & _
                                                           "Usuario <> 'CORPORATIVO' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Usuario.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             Usuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Usuario.ListIndex = 0
    End If
End Sub

