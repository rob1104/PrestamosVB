VERSION 5.00
Begin VB.Form MBDespliegaVencimientos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "    SICAE - BOLETAS - Tabla de Amortización de Pagos"
   ClientHeight    =   9840
   ClientLeft      =   -15
   ClientTop       =   270
   ClientWidth     =   12660
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "SisCasaEmpeño9948.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9840
   ScaleWidth      =   12660
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Imprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir Tabla de Amortización"
      Top             =   9300
      Width           =   1515
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   1800
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Aceptar"
      Top             =   9300
      Width           =   1515
   End
   Begin VB.TextBox Campo 
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   9075
      Left            =   60
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   60
      Width           =   12555
   End
End
Attribute VB_Name = "MBDespliegaVencimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBDespliegaVencimientos
'   ARCHIVO     : SisCasaEmpeño9948.frm
'   FUNCION     : OPCIONES: BOLETAS: DESPLIEGO VENCIMIENTOS DEL PLAN DE PAGO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Aceptar
    Unload Me
End Sub
Private Sub Campo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Campo_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub Imprimir_Click()
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosBUFFER")
    '----- Inserto Campo en Buffer
    Sql = "INSERT INTO ReporteMovimientosBUFFER(Descripcion01) VALUES('" & Campo.Text & "')"
    SBUFFER.Execute (Sql)
    '----- Verifico si hay datos que Imprimir
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteMovimientosBUFFER"
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = True Then
       Mensaje "NO hay Datos que Imprimir"
       D0.Close
       Campo.SetFocus
       Exit Sub
    End If
    D0.Close
    '----- Tabla de Amortización de Pagos
    SCRParametro = "": SCROrden = 0
    VCRParametros = 7
    VCRReporte = "Sicae9948.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "TABLA DE AMORTIZACION DE PAGOS"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: TABLA DE AMORTIZACION DE PAGOS"
    MBReporteGeneral.Show 1
End Sub
