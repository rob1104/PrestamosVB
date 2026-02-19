VERSION 5.00
Begin VB.Form MBCapturaFactura 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Impresión de Factura"
   ClientHeight    =   1320
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5010
   Icon            =   "SisCasaEmpeño9962.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1320
   ScaleWidth      =   5010
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   1800
      TabIndex        =   3
      Top             =   720
      Width           =   1635
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   1635
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1800
      TabIndex        =   0
      Top             =   120
      Width           =   1935
   End
   Begin VB.Label Titulo1 
      Caption         =   "Número de Factura:"
      Height          =   195
      Left            =   180
      TabIndex        =   1
      Top             =   180
      Width           =   1935
   End
End
Attribute VB_Name = "MBCapturaFactura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaFactura
'   ARCHIVO     : SisCasaEmpeño9962.frm
'   FUNCION     : OPCIONES: BOLETAS: IMPRESION DE FACTURA
'   FECHA INICIO: 07-MAY-2011
'   FECHA U.MOD.: 11-FEB-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim CLetras As String
Private Sub Aceptar_Click()
    '----- Valido Número de Factura
    If Vacio(Campo(0).Text) = "SI" Then
       MensajeError "Número de Factura Inválido"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Impresión de Factura
    If TipoFactura = "BOLETAS" Then
       Mensaje "Favor de Poner la FACTURA en la Impresora de Boletas"
       '----- Elimino Buffer de Impresión
       SBUFFER.Execute ("DELETE FROM FacturaBUFFER")
       '----- Obtengo Letras del Total
       CLetras = Left(MNLetters(InteresDivididoGLOBAL + IvaInteresGLOBAL + CustodiaGLOBAL + AdministracionGLOBAL), 120)
       '----- Inserto Datos en Buffer de Impresión
       Sql = "INSERT INTO FacturaBUFFER(NoFactura, Letrero01, Letrero02, Dia, Mes, Anio, Capital, Interes, Custodia, Iva, Administracion, PInteres, PCustodia, PAdministracion, Letras) " & _
             "VALUES('" & Campo(0).Text & "', '" & VFechaCONTRATO & "', '" & VFechaCONTRATO & "', " & Format(FechaPASO, "dd") & ", " & Format(FechaPASO, "mm") & ", " & Format(FechaPASO, "yyyy") & ", " & _
             CapitalGLOBAL + AlmacenajeGLOBAL & ", " & InteresDivididoGLOBAL & ", " & CustodiaGLOBAL & ", " & IvaInteresGLOBAL & ", " & _
             AdministracionGLOBAL & ", 4.5, 2.0, 3.0, '" & CLetras & "')"
       SBUFFER.Execute (Sql)
       '----- Verifico si hay Datos que Imprimir
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM FacturaBUFFER"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          '----- Adjudicaciones
          Screen.MousePointer = 0
          SCRParametro = "": SCROrden = 0
          VCRParametros = 0
          VCRReporte = "Sicae9962.RPT"
          '----- Ejecuto Reporte
          MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: FACTURA DE BOLETAS DIARIAS"
          MBReporteGeneral.Show 1
       End If
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       CantidadPASO = 0
       MotivoPASO = "*"
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 20
    Screen.MousePointer = 0
End Sub
