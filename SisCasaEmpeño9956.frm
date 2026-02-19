VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form MBMuestraCredencialCliente 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Muestra Credencial de Elector del Cliente"
   ClientHeight    =   9060
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10740
   Icon            =   "SisCasaEmpeño9956.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9060
   ScaleWidth      =   10740
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Imprimir 
      Caption         =   "&Imprimir"
      Height          =   495
      Left            =   1500
      TabIndex        =   1
      Top             =   8520
      Width           =   1335
   End
   Begin TabDlg.SSTab Cliente 
      Height          =   5775
      Left            =   0
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   2640
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   10186
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "   Credencial de Elector FRENTE   "
      TabPicture(0)   =   "SisCasaEmpeño9956.frx":030A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameFoto(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "   Credencial de Elector REVERSO   "
      TabPicture(1)   =   "SisCasaEmpeño9956.frx":0326
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameFoto(1)"
      Tab(1).ControlCount=   1
      Begin VB.PictureBox FrameFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   5115
         Index           =   0
         Left            =   120
         ScaleHeight     =   5055
         ScaleWidth      =   10335
         TabIndex        =   6
         Top             =   480
         Width           =   10395
         Begin VB.PictureBox Credencial 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   1755
            Index           =   0
            Left            =   180
            ScaleHeight     =   1755
            ScaleWidth      =   3435
            TabIndex        =   7
            Top             =   240
            Width           =   3435
         End
      End
      Begin VB.PictureBox FrameFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   5115
         Index           =   1
         Left            =   -74880
         ScaleHeight     =   5055
         ScaleWidth      =   10335
         TabIndex        =   4
         Top             =   480
         Width           =   10395
         Begin VB.PictureBox Credencial 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   1755
            Index           =   1
            Left            =   180
            ScaleHeight     =   1755
            ScaleWidth      =   3435
            TabIndex        =   5
            Top             =   240
            Width           =   3435
         End
      End
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   60
      TabIndex        =   0
      Top             =   8520
      Width           =   1335
   End
   Begin VB.Image Image1 
      Height          =   945
      Left            =   3360
      Picture         =   "SisCasaEmpeño9956.frx":0342
      Top             =   120
      Width           =   4425
   End
   Begin VB.Label LNombre 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   33.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   1455
      Left            =   0
      TabIndex        =   2
      Top             =   1140
      Width           =   10695
   End
End
Attribute VB_Name = "MBMuestraCredencialCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBMuestraCredencialCliente
'   ARCHIVO     : SisCasaEmpeño9956.frm
'   FUNCION     : OPCIONES: BOLETAS: MUESTRA CREDENCIAL DE ELECTOR DEL CLIENTE
'   FECHA INICIO: 05-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCliente As Double
Dim VCredencialFRENTE As String
Dim VCredencialREVERSO As String
Private Sub Aceptar_Click()
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Cargo Fotografías de Credencial de Elector
    VCliente = DameNumeroCliente(ClientePASO)
    '----- Obtengo Credencial
    VCredencialFRENTE = RutaFOTOSClientes + DameCredencialFRENTECliente(VCliente)
    VCredencialREVERSO = RutaFOTOSClientes + DameCredencialREVERSOCliente(VCliente)
    '----- Despliego FRENTE
    If Dir(VCredencialFRENTE) <> "" Then
       Screen.MousePointer = 11
       Set Credencial(0).Picture = LoadPicture(VCredencialFRENTE)
       Screen.MousePointer = 0
    Else
       Set Credencial(0).Picture = LoadPicture()
    End If
    CentraFoto 0
    '----- Despliego REVERSO
    If Dir(VCredencialREVERSO) <> "" Then
       Screen.MousePointer = 11
       Set Credencial(1).Picture = LoadPicture(VCredencialREVERSO)
       Screen.MousePointer = 0
    Else
       Set Credencial(1).Picture = LoadPicture()
    End If
    CentraFoto 1
End Sub
Private Sub Imprimir_Click()
    '----- Elimino Buffer
    Screen.MousePointer = 11
    SBUFFER.Execute ("DELETE FROM ClienteBUFFER")
    '----- Escribo Credenciales en BUFFER
    writeDBLogos1 VCredencialFRENTE, VCredencialREVERSO
    Delay 2
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ClienteBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Credencial de Elector
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 1
       VCRReporte = "SicaeCredencialElector.RPT"
       TCRParametros(1) = "Reporte": CRParametros(1) = VCRReporte
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: CREDENCIAL DE ELECTOR"
       MBReporteGeneral.Show 1
    End If
End Sub
Private Sub CentraFoto(Index As Integer)
    '----- Inicializo Posición de la Fotografía
    Credencial(Index).Left = 60
    Credencial(Index).Top = 60
    '----- Centro Foto dentro de Frame (PRINCIPAL)
    If Credencial(Index).width < FrameFoto(Index).width Then
       Credencial(Index).Left = ((FrameFoto(Index).width - Credencial(Index).width) / 2)
       Credencial(Index).Top = ((FrameFoto(Index).height - Credencial(Index).height) / 2)
    End If
End Sub
Private Sub writeDBLogos1(aVar1 As String, aVar2 As String)
    On Error GoTo writeDBLogos1Error
    Dim bytBLOB1() As Byte, bytBLOB2() As Byte
    Dim strImagePath1 As String, strImagePath2 As String
    Dim intNum1 As Integer, intNum2 As Integer
    Dim re As Recordset, strSQL As String
    strImagePath1 = aVar1
    strImagePath2 = aVar2
    '----- Abro BUFFER
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ClienteBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    D2.AddNew
    If strImagePath1 <> "" And strImagePath2 <> "" Then
       '----- Agrego Credencial FRENTE
       intNum1 = FreeFile
       Open strImagePath1 For Binary As #intNum1
       ReDim bytBLOB1(FileLen(strImagePath1))
       Get #intNum1, , bytBLOB1
       Close #1
       D2.Fields("CredencialFrente").AppendChunk bytBLOB1
       '------- Agrego Credencial REVERSO
       intNum2 = FreeFile
       Open strImagePath2 For Binary As #intNum2
       ReDim bytBLOB2(FileLen(strImagePath2))
       Get #intNum2, , bytBLOB2
       Close #1
       D2.Fields("CredencialReverso").AppendChunk bytBLOB2
       '----- Agrego Nombre de Cliente
       D2.Fields("NombreCliente") = ClientePASO
       '----- Actualizo Campos
       D2.Update
    End If
    D2.Close
    DoEvents
    Exit Sub
writeDBLogos1Error:
    Mensaje "ERROR: " & Err.Number & Salto & "DESCRIPCION: " & Err.Description
    Exit Sub
End Sub


