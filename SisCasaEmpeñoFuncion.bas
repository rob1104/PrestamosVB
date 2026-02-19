Attribute VB_Name = "Module3"
'********************************************************************************************
'
'   FORMA       : Module3
'   ARCHIVO     : SisCasaEmpeñoFuncion.frm
'   FUNCION     : FUNCIONES GENERALES DEL SISTEMA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 21-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Declare Function GetProfileString Lib "kernel32" Alias "GetProfileStringA" (ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal Nsize As Long) As Long
Declare Function WriteProfileString Lib "kernel32" Alias "WriteProfileStringA" (ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String) As Long
Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Long) As Long
Sub Sendkeys(Text$, Optional wait As Boolean = False) 'wrapper for Sendkeys which does not crash in the IDE under Windows Vista
    Dim WshShell
    Set WshShell = CreateObject("WScript.Shell")
    WshShell.Sendkeys Text, wait
    Set WshShell = Nothing
End Sub
Function SumaCaracteres(T1 As String, Lg As Integer) As String
    Dim Suma As Integer
    Suma = 0
    For I = 1 To Lg
        Suma = Suma + Val(Mid(T1, I, 1))
    Next I
    SumaCaracteres = Format(Suma, "00")
End Function
Function ConvierteFecha(Texto As String) As String
    ConvierteFecha = ""
    Dim X As Integer
    For I = 1 To 8
        X = (Val(Mid(Texto, I, 1)) * I) + I
        ConvierteFecha = ConvierteFecha + Format(X, "00")
    Next I
End Function
Function NumeroAutorizacion(Texto As String) As Long
    Dim Vector(16) As Long
    Dim Ind As Integer
    Dim X As Long
    For Ind = 1 To 16
        Vector(Ind) = Mid(Texto, Ind, 1)
    Next Ind
    X = 0
    For Ind = 1 To 16
        X = X + (Vector(Ind) * (Ind * 33)) + ((Ind - Vector(Ind)) * Ind) * (19 * (Ind * Ind))
    Next Ind
    NumeroAutorizacion = X
End Function
Function Datavacio(Dataset As Recordset, Mensaje01 As String) As Integer
    ' ----- Función que verifica si un data control, dynaset, tabla o snapshot esta vacio, además, envia un mensaje, si éste existe.
    If Dataset.EOF And Dataset.BOF Then
       If Mensaje01 <> "" Then
          Screen.MousePointer = 0
          Beep
          MsgBox Mensaje01, 0 + MB_ICONEXCLAMATION, "[ SICAE - Sistema de Casas de Empeño]"
       End If
       Datavacio = True
    Else
       Datavacio = False
    End If
End Function
Function ValidaPuntos(Param As String) As String
    '---- Checo si hay mas de un punto decimal en la captura
    Dim XX As Integer
    Dim VV As String
    Dim Cuenta As Integer
    XX = 0
    Cuenta = 0
    VV = Param
    While InStr(VV, ".")
          XX = InStr(VV, ".")
          If XX <> 0 Then
             Cuenta = Cuenta + 1
             If XX = 1 Then
                VV = Mid$(VV, 2, Len(VV) - 1)
             Else
                VV = Mid$(VV, 1, XX - 1) + Mid$(VV, XX + 1, Len(VV) - XX)
             End If
          End If
    Wend
    If Cuenta > 1 Then ValidaPuntos = "SI" Else ValidaPuntos = "NO"
End Function
Function SetKey(KeyAscii As Variant, TextFormat As Variant) As Integer
    '----- Validación de caracteres de captura
    SetKey = KeyAscii
    '----- El caracter pipe se elimina porque en SQL no es permitido
    If Chr$(KeyAscii) = "|" Then SetKey = 0
    Select Case TextFormat
           Case "0" '----- Acepta cualquier tecla
                If KeyAscii = 39 Or KeyAscii = 34 Or KeyAscii = 92 Then
                   '----- Elimina de la Captura las Comillas Simple, Doble y la Diagonal Inversa
                   Beep
                   SetKey = 0
                   Exit Function
                End If
                Exit Function
           Case "1" '----- Acepta Alfanumérico Mayusculas
                If KeyAscii = 39 Or KeyAscii = 34 Or KeyAscii = 92 Then
                   '----- Elimina de la Captura las Comillas Simple, Doble y la Diagonal Inversa
                   Beep
                   SetKey = 0
                   Exit Function
                End If
                SetKey = Asc(UCase(Chr$(KeyAscii)))
           Case "2" '----- Acepta Alfanumérico Minúsculas
                If KeyAscii = 39 Or KeyAscii = 34 Or KeyAscii = 92 Then
                   '----- Elimina de la Captura las Comillas Simple, Doble y la Diagonal Inversa
                   Beep
                   SetKey = 0
                   Exit Function
                End If
                SetKey = Asc(LCase(Chr$(KeyAscii)))
           Case "3" '----- Acepta Numérico con Decimales y Signo
                If ((KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 45 And KeyAscii <> 46 And KeyAscii <> 8 And KeyAscii <> 13) Then
                   Beep
                   SetKey = 0
                End If
           Case "4" '----- Acepta Numérico con Decimales y sin Signo
                If ((KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 46 And KeyAscii <> 8 And KeyAscii <> 13) Then
                   Beep
                   SetKey = 0
                End If
           Case "5" '----- Acepta Numérico Entero con Signo
                If ((KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 45 And KeyAscii <> 8 And KeyAscii <> 13) Then
                   Beep
                   SetKey = 0
                End If
           Case "6" '----- Acepta Numérico Entero sin Signo
                If ((KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 And KeyAscii <> 13) Then
                   Beep
                   SetKey = 0
                End If
           Case "7" '----- Campo solo Lectura no acepta captura
                SetKey = 0
           Case "8" '----- Acepta Alfabético Mayúscula y Minúscula
                If ((KeyAscii < 65 Or KeyAscii > 90) And (KeyAscii < 97 Or KeyAscii > 122) And KeyAscii <> 8 And KeyAscii <> 13) Then
                   Beep
                   SetKey = 0
                End If
           Case "9" '----- Acepta solo Alfabéticos en Mayúscula
                If ((KeyAscii < 65 Or KeyAscii > 90) And (KeyAscii < 97 Or KeyAscii > 122) And KeyAscii <> 8 And KeyAscii <> 13) Then
                   Beep
                   SetKey = 0
                Else
                   SetKey = Asc(UCase(Chr$(KeyAscii)))
                End If
           Case "10" '----- Acepta Alfanumérico Mayusculas y Diagonal Inversa
                If KeyAscii = 39 Or KeyAscii = 34 Then
                   '----- Elimina de la Captura las Comillas Simple y Doble
                   Beep
                   SetKey = 0
                   Exit Function
                End If
                SetKey = Asc(UCase(Chr$(KeyAscii)))
           Case "A" '----- Acepta solo Alfabéticos en Minúscula
                If ((KeyAscii < 65 Or KeyAscii > 90) And (KeyAscii < 97 Or KeyAscii > 122) And KeyAscii <> 8 And KeyAscii <> 13) Then
                   Beep
                   SetKey = 0
                Else
                   SetKey = Asc(LCase(Chr$(KeyAscii)))
                End If
           Case "B" '----- Acepta Alfanumérico Mayúsculas además del UnderScore o UnderLine
                If ((KeyAscii < 48 Or KeyAscii > 57) And (KeyAscii < 65 Or KeyAscii > 90) And (KeyAscii < 97 Or KeyAscii > 122) And KeyAscii <> 8 And KeyAscii <> 13 And KeyAscii <> 95) Then
                   Beep
                   SetKey = 0
                End If
           Case "C" '----- Acepta Alfanumérico Minúsculas además del UnderScore o UnderLine
                If ((KeyAscii < 65 Or KeyAscii > 90) And (KeyAscii < 97 Or KeyAscii > 122) And KeyAscii <> 8 And KeyAscii <> 13 And KeyAscii <> 95) Then
                   Beep
                   SetKey = 0
                End If
           Case "D" '----- Acepta caracteres para captura de fechas
                If ((KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 And KeyAscii <> 13 And KeyAscii <> 47) Then
                   Beep
                   SetKey = 0
                End If
    End Select
End Function
Function QuitaBlancos(StrY As String) As String
    Dim Pos As Long
    StrY = Trim(StrY)
    Do
       Pos = InStr(StrY, "  ")
       If Pos = 0 Then
          Exit Do
       End If
       If Pos = 1 Then
          StrY = Mid(StrY, Pos + 2, Len(StrY) - 2)
       Else
          StrY = Mid(StrY, 1, Pos - 1) + " " + Mid(StrY, Pos + 2, Len(StrY) - Pos - 1)
       End If
    Loop
    QuitaBlancos = StrY
End Function
Function MNLetters(CNumber As Double) As String
    '----- Conversión de Cantidad a Letras
    Dim BA(3, 9), Be(9), BC(9), KH(10, 10) As String
    Dim STCHE, N, T2, CE, TY As Double
    Dim P1, X, N3, L, I, J As Long
    Dim NU, SW, QD, GT2, Hpl As String
    BA(3, 1) = "UN"
    BA(3, 2) = "DOS"
    BA(3, 3) = "TRES"
    BA(3, 4) = "CUATRO"
    BA(3, 5) = "CINCO"
    BA(3, 6) = "SEIS"
    BA(3, 7) = "SIETE"
    BA(3, 8) = "OCHO"
    BA(3, 9) = "NUEVE"
    BA(2, 1) = "DIEZ"
    BA(2, 2) = "VEINTE"
    BA(2, 3) = "TREINTA"
    BA(2, 4) = "CUARENTA"
    BA(2, 5) = "CINCUENTA"
    BA(2, 6) = "SESENTA"
    BA(2, 7) = "SETENTA"
    BA(2, 8) = "OCHENTA"
    BA(2, 9) = "NOVENTA"
    BA(1, 1) = "CIENTO"
    BA(1, 2) = "DOSCIENTOS"
    BA(1, 3) = "TRESCIENTOS"
    BA(1, 4) = "CUATROCIENTOS"
    BA(1, 5) = "QUINIENTOS"
    BA(1, 6) = "SEISCIENTOS"
    BA(1, 7) = "SETECIENTOS"
    BA(1, 8) = "OCHOCIENTOS"
    BA(1, 9) = "NOVECIENTOS"
    Be(1) = "ONCE"
    Be(2) = "DOCE"
    Be(3) = "TRECE"
    Be(4) = "CATORCE"
    Be(5) = "QUINCE"
    Be(6) = "DIECISEIS"
    Be(7) = "DIECISIETE"
    Be(8) = "DIECIOCHO"
    Be(9) = "DIECINUEVE"
    BC(1) = "VEINTIUN"
    BC(2) = "VEINTIDOS"
    BC(3) = "VEINTITRES"
    BC(4) = "VEINTICUATRO"
    BC(5) = "VEINTICINCO"
    BC(6) = "VEINTISEIS"
    BC(7) = "VEINTISIETE"
    BC(8) = "VEINTIOCHO"
    BC(9) = "VEINTINUEVE"
    '----- RUTINA PARA CAMBIAR DE NUMEROS A LETRAS
    STCHE = CNumber
    N = STCHE
    TY = N
    P1 = Int(N)
    T2 = N - P1
    N = P1
    CE = T2
    NU = ""
    X = 0
    SW = "000000"
    If N < 1000000! Then
    Else
       P1 = Int(N / 1000000!)
       N = N - P1 * 1000000!
       SW = Str(P1)
       L = Len(SW)
       SW = "000000000000" + Mid(SW, 2, L - 1)
       SW = Right(SW, 6)
    End If
    QD = Str(N)
    L = Len(QD)
    QD = "000000000000000000" + Mid(QD, 2, L - 1)
    QD = Right(QD, 12)
    QD = Right(QD, 6)
    QD = SW + QD
    For I = 1 To 4
        For J = 1 To 3
            X = X + 1
            KH(I, J) = Mid(QD, X, 1)
        Next J
    Next I
    For I = 1 To 4
        N = Val(KH(I, 1)) + Val(KH(I, 2)) + Val(KH(I, 3))
        P1 = Val(KH(I, 1))
        T2 = Val(KH(I, 2))
        N3 = Val(KH(I, 3))
        If N = 0 Then
        Else
           X = P1 * 100 + T2 * 10 + N3
           If X = 100 Then
              NU = NU + "CIEN "
              GoTo 5330
           End If
           If KH(I, 1) = "0" Then
           Else
              X = Val(KH(I, 1))
              NU = NU + BA(1, X) + " "
           End If
           If KH(I, 2) = "0" Then GoTo 5270
           X = T2 * 10 + N3
           If X = 20 Then GoTo 5260
           If X < 11 Then GoTo 5260
           If X < 20 Then
              NU = NU + Be(N3) + " "
              GoTo 5330
           End If
           If X < 30 Then
              NU = NU + BC(N3) + " "
              GoTo 5330
           End If
5260:
           X = Val(KH(I, 2))
           NU = NU + BA(2, X) + " "
5270:
           If KH(I, 3) = "0" Then GoTo 5330
           If P1 + T2 + N3 = 1 Then
              NU = NU + " UN"
              GoTo 5330
           End If
           If P1 + T2 = 0 Then GoTo 5320
           If T2 = 0 Then GoTo 5320
           NU = NU + "Y "
5320:
           X = Val(KH(I, 3))
           NU = NU + BA(3, X) + " "
5330:
           If I = 1 Then NU = NU + " MIL "
           If I = 2 Then NU = NU + " MILLONES "
           If I = 3 Then NU = NU + " MIL "
        End If
    Next I
    NU = NU + " PESOS "
    T2 = Int(CE * 100 + 0.5)
    GT2 = Str(T2)
    L = Len(GT2)
    GT2 = "0000" + Mid(GT2, 2, L - 1)
    GT2 = Right(GT2, 2)
    NU = "(" + NU + " " + GT2 + "/100 M.N.)"
    NU = NU + String(30, " ")
    L = Len(NU)
    If Left(NU, 13) = "( UN MILLONES" Then NU = "(UN MILLON " + Mid(NU, 15, L - 15)
    N = TY
    MNLetters = NU
    Hpl = InStr(MNLetters, "UNO MIL")
    If Hpl <> 0 Then Mid(MNLetters, Hpl, 8) = "UN MIL "
    MNLetters = QuitaBlancos(MNLetters)
End Function
Function JustificaTexto(MString As String, Largo As Integer) As String
    Dim Temp As String
    Dim Cadena As String
    Dim J As Integer
    Temp = Space(Largo + 10)
    Cadena = Space(65000)
    J = Len(MString)
    For I = 1 To J
        If Mid(MString, I, 1) = Chr(13) Or Mid(MString, I, 1) = Chr(10) Or Mid(MString, I, 1) = Chr(141) Then
           MString = Mid(MString, 1, I - 1) + " " + Mid(MString, I + 1, J - I - 1)
        End If
        If Mid(MString, I, 1) = " " And Mid(MString, I + 1, 1) = " " Then
           MString = Mid(MString, 1, I) + Mid(MString, I + 2, J - I - 1)
           J = J - 1
           I = I - 1
        End If
    Next I
    J = 0: I = 1: Cadena = MString: MString = ""
    While Len(Cadena) > Largo
       Temp = Mid(Cadena, I, Largo)
       If Mid(Cadena, I + Largo, 1) <> " " Then
          I = Largo
          Do While Mid(Cadena, I, 1) <> " " And I > 0
             I = I - 1
          Loop
          If I <> 0 Then
             Temp = Mid(Cadena, 1, I - 1)
             I = I + 1
          Else
             Temp = Mid(Cadena, 1, Largo)
             I = Largo + 1
          End If
       Else
          I = Largo + 1
       End If
       Cadena = Mid(Cadena, I, Len(Cadena) - I + 1)
       I = 1
       Temp = Trim(Temp)
       Do While Len(Temp) < Largo
          If Mid(Temp, I, 1) = " " Then
             Temp = Mid(Temp, 1, I) + " " + Mid(Temp, I + 1, Len(Temp) - I)
             Do While Mid(Temp, I, 1) = " "
                I = I + 1
             Loop
          End If
          I = I + 1
          If I >= Len(Temp) Then
             I = 1
          End If
       Loop
       MString = MString + Temp
       I = 1
    Wend
    Cadena = Trim(Cadena)
    JustificaTexto = MString + Cadena
End Function
Function Siono(MsgX As String) As Integer
    Screen.MousePointer = 11
    Dim DgDefX As String
    Dim Response
    DgDefX = MB_YESNO + MB_ICONQUESTION + MB_DEFBUTTON2
    Beep
    Response = MsgBox(MsgX, DgDefX, "[ SICAE - Sistema de Casas de Empeño]")
    If Response = 6 Then
       Siono = True
    Else
       Siono = False
    End If
    Screen.MousePointer = 0
End Function
Sub MensajeError(Msg0 As String)
    Screen.MousePointer = 11
    Dim MsgX As String
    Dim DgDefX As String
    Dim Response
    MsgX = Msg0 + Chr$(13) + Chr$(10) + Chr$(13) + Chr$(10) + "Por Favor Verifique, Gracias"
    DgDefX = MB_OK + MB_ICONSTOP + MB_DEFBUTTON1
    Beep
    Response = MsgBox(MsgX, DgDefX, "[ SICAE - Sistema de Casas de Empeño] Información")
    Screen.MousePointer = 0
End Sub
Sub Mensaje(Msg0 As String)
    Dim DgDefX As String
    Dim Response
    Screen.MousePointer = 11
    DgDefX = MB_OK + MB_ICONEXCLAMATION + MB_DEFBUTTON1
    Beep
    Response = MsgBox(Msg0, DgDefX, "[ SICAE - Sistema de Casas de Empeño]")
    Screen.MousePointer = 0
End Sub
Function Encripta(Cadena As Variant, SwTipo As String) As String
    Dim Lg, Pos As Integer
    Dim Cadena2, Car As String
    Lg = Len(Cadena)
    Cadena2 = ""
    Select Case SwTipo
           Case Is = "E"
                Lg = Len(Cadena)
                Pos = 1
                For Pos = 1 To Lg
                    Car = Chr(Asc(Mid$(Cadena, Pos, 1)) + Lg)
                    Cadena2 = Cadena2 + Car
                Next Pos

           Case Is = "D"
                Pos = 1
                For Pos = 1 To Lg
                    Car = Chr(Asc(Mid$(Cadena, Pos, 1)) - Lg)
                    Cadena2 = Cadena2 + Car
                Next Pos
    End Select
    Encripta = Cadena2
End Function
Sub DisplayIt()
    Screen.MousePointer = 0
    Dim DgDefX, MsgX, ResponseX
    Dim HDate, HTime As String
    Dim Response
    Dim VV As String
    MsgX = "El Sistema ha detectado el ERROR: " & Err & " " & Salto & Salto & "SECCION: " & Seccion & Salto & "ERROR  : " & Error
    DgDefX = MB_OK + MB_ICONSTOP + MB_DEFBUTTON2
    HDate = Format(Format(Date, "dd-mmm-yyyy"), ">")
    HTime = Format(Time, "hh:mm:ss ampm")
    '----- Error en la RED
    If Err = 52 Or Err = 68 Or Err = 76 Or Err = 3051 Or Err = 3078 Then
       '----- Quito Comillas
       VV = QuitaComillas(Error)
       VV = AcomodaTexto(VV)
       '---- Escribe el error en disco
       If VV = "" Then
          VV = "No hay mensaje para este Error" + Salto
       End If
       '----- Error de RED
       MsgX = "El Sistema de Boletas ha detectado un malfuncionamiento de su conección a la RED." & Salto & Salto & "Favor de contactar a su Proveedor"
       '----- Mando Mensaje de Error
       Response = MsgBox(MsgX, DgDefX, "[ SICAE - Sistema de Casas de Empéño] Error")
       Open FileError For Append As #3
       Print #3, HDate & "  " & HTime & "   SECCION: " & Seccion & "   ERROR NUMERO: " & Err
       Print #3, VV
       Close #3
       '----- Me Salgo del Sistema
       Close
       End
    End If
    '----- Chequeo de Control
    If Err = 3008 Or Err = 3186 Or Err = 3260 Or Err = 3197 Or Err = 3261 Or Err = 3262 Then
       '----- Rutina de generación de números al Azar
       Dim Dice3
       Dim T&
       Randomize
       Dice3 = 6 * Rnd + 2
       T& = Timer + Dice3
       While T& > Timer
          DoEvents
       Wend
    Else
       '----- Quito Comillas
       VV = QuitaComillas(Error)
       VV = AcomodaTexto(VV)
       '---- Escribe el error en disco
       If VV = "" Then
          VV = "No hay mensaje para este Error" + Salto
       End If
       Response = MsgBox(MsgX, DgDefX, "[ SICAE - Sistema de Casas de Empeño] Error")
       Open FileError For Append As #3
       Print #3, HDate & "  " & HTime & "   SECCION: " & Seccion & "   ERROR NUMERO: " & Err
       Print #3, VV
       Close #3
    End If
End Sub
Function QuitaComillas(VV As String) As String
    '----- Quito las Comillas Simples y Dobles de un String Determinado
    QuitaComillas = ""
    Dim XX
    XX = 0
    While InStr(VV, "'")
          XX = InStr(VV, "'")
          If XX <> 0 Then
             If XX = 1 Then
                VV = Mid$(VV, 2, Len(VV) - 1)
             Else
                VV = Mid$(VV, 1, XX - 1) + IIf(Mid$(VV, XX + 1, 1) <> " ", " ", "") + Mid$(VV, XX + 1, Len(VV) - XX)
             End If
          End If
    Wend
    While InStr(VV, Chr$(34))
          XX = InStr(VV, Chr$(34))
          If XX <> 0 Then
             If XX = 1 Then
                VV = Mid$(VV, 2, Len(VV) - 1)
             Else
                VV = Mid$(VV, 1, XX - 1) + IIf(Mid$(VV, XX + 1, 1) <> " ", " ", "") + Mid$(VV, XX + 1, Len(VV) - XX)
             End If
          End If
    Wend
    QuitaComillas = Trim(VV)
End Function
Function AcomodaTexto(SS As String) As String
    SS = Trim(SS)
    Dim Res As String
    Dim Res1 As String
    Dim Res2 As String
    Dim Res3 As String
    Dim Res4 As String
    Dim Res5 As String
    Dim Res6 As String
    Dim Res7 As String
    Dim Res8 As String
    Dim Res9 As String
    Dim Res10 As String
    Res1 = Trim(Mid(SS, 1, 70))
    Res2 = Trim(Mid(SS, 71, 70))
    Res3 = Trim(Mid(SS, 141, 70))
    Res4 = Trim(Mid(SS, 211, 70))
    Res5 = Trim(Mid(SS, 281, 70))
    Res6 = Trim(Mid(SS, 315, 70))
    Res7 = Trim(Mid(SS, 421, 70))
    Res8 = Trim(Mid(SS, 491, 70))
    Res9 = Trim(Mid(SS, 561, 70))
    Res10 = Trim(Mid(SS, 631, 70))
    Res = Res1 + IIf(Vacio(Res1) = "S", "", Salto) + Res2 + IIf(Vacio(Res2) = "S", "", Salto) + Res3 + IIf(Vacio(Res3) = "S", "", Salto) + Res4 + IIf(Vacio(Res4) = "S", "", Salto) + Res5 + IIf(Vacio(Res5) = "S", "", Salto) + Res6 + IIf(Vacio(Res6) = "S", "", Salto) + Res7 + IIf(Vacio(Res7) = "S", "", Salto) + Res8 + IIf(Vacio(Res8) = "S", "", Salto) + Res9 + IIf(Vacio(Res9) = "S", "", Salto) + Res10
    AcomodaTexto = Res
End Function
Function AjustaIzq(StrX As String, Lng As Integer) As String
    Dim XY As Integer
    XY = Lng - Len(Trim(StrX))
    If XY > 0 Then
       AjustaIzq = Trim(StrX) + Space$(XY)
    Else
       AjustaIzq = Left(StrX, Lng)
    End If
End Function
Function AjustaDer(StrX As String, Lng As Integer) As String
    Dim XY As Integer
    XY = Lng - Len(Trim(StrX))
    If XY > 0 Then
       AjustaDer = Space(XY) + Trim(StrX)
    Else
       AjustaDer = Left(Trim(StrX), Lng)
    End If
End Function
Function AjustaCentro(StrYY As String, Lngt As Integer) As String
    Dim XYZ As Integer
    XYZ = (Lngt - Len(Trim(StrYY))) / 2
    If XYZ > 0 Then
       AjustaCentro = Space(XYZ) + Trim(StrYY) + Space(XYZ)
    Else
       AjustaCentro = Left(Trim(StrYY), Lngt)
    End If
    If Len(AjustaCentro) > Lngt Then
       AjustaCentro = Mid(AjustaCentro, 1, Lngt)
    End If
End Function
Function QuitaCerosIzquierda(StrZ As String) As String
    StrZ = Trim(StrZ)
    For I = 1 To Len(StrZ)
        If Left(StrZ, 1) <> "0" Then
           Exit For
        Else
           StrZ = Right(StrZ, Len(StrZ) - 1)
        End If
    Next I
    QuitaCerosIzquierda = StrZ
End Function
Function LongitudArchivo(NFile As Variant) As Double
    Dim CTLinea As Double
    Dim Lin As String
    CTLinea = 0
    Open NFile For Input As #10
    Do Until EOF(10)
       Line Input #10, Lin
       CTLinea = CTLinea + 1
    Loop
    Close #10
    LongitudArchivo = CTLinea
End Function
Function ValidaFecha(Texto As String) As String
    On Error GoTo ErrFecha
    If Texto = "__/__/____" Then
       ValidaFecha = "S"
       Exit Function
    End If
    Dim T1, T2, T3 As String
    Dim T4 As Date
    T1 = Mid(Texto, 1, 2)
    T2 = Mid(Texto, 4, 2)
    T3 = Mid(Texto, 7, 4)
    If Val(T1) = 0 Or Val(T2) = 0 Or Val(T3) = 0 Then
       ValidaFecha = "N"
       Exit Function
    End If
    T4 = CDate(Texto)
    ValidaFecha = "S"
    Exit Function
ErrFecha:
    If Err = 13 Then
       ValidaFecha = "N"
       Exit Function
    End If
End Function
Sub Delay(TiempoMensaje As Long)
    Dim SegundoANT, TNT As Integer
    SegundoANT = Second(Now())
    TNT = 0
    Do
       If SegundoANT <> Second(Now()) Then
          TNT = TNT + 1
          SegundoANT = Second(Now())
       End If
       If TNT >= TiempoMensaje Then Exit Do
    Loop
End Sub
Function ImpresoraPredeterminada() As String
    Screen.MousePointer = 11
    Dim lpAppName As String
    Dim lpKeyName As String
    Dim lpDefault As String
    Dim lpReturnedString As String
    Dim Nsize As Integer
    Dim Valid As Integer
    lpAppName$ = "windows"
    lpKeyName$ = "device"
    lpDefault$ = ""
    lpReturnedString$ = Space$(128)
    Nsize% = Len(lpReturnedString$)
    Valid% = GetProfileString(lpAppName$, lpKeyName$, lpDefault$, lpReturnedString$, Nsize%)
    ImpresoraPredeterminada = Trim$(Left$(lpReturnedString$, Valid%))
    Screen.MousePointer = 0
End Function
Function Vacio(AX As String) As String
    If Len(Trim(AX)) = 0 Then Vacio = "S" Else Vacio = "N"
End Function
Function ValidaLongitudArchivo(NArch As String) As Double
    Dim Datos As String
    Open NArch For Input As #10
    Line Input #10, Datos
    Close #10
    ValidaLongitudArchivo = Len(Datos)
End Function
Function ValidoRuta(Ruta As String) As String
    On Error GoTo ErrorRuta
    ValidoRuta = "S"
    If Right(Ruta, 1) <> "\" Then
       ValidoRuta = "N"
       Exit Function
    End If
    Open Ruta + "Temp.tmp" For Output As #10
    Close #10
    If Dir(Ruta + "Temp.tmp") <> "" Then
       Kill Ruta + "Temp.tmp"
    End If
    Exit Function
ErrorRuta:
    Screen.MousePointer = 0
    Close #10
    If Err.Number = 53 Or Err.Number = 76 Then
       ValidoRuta = "N"
       Resume Next
    End If
End Function
Function StripString(Param As String) As String
    '---- Qutia el signo de pesos de campos currency
    Dim XX As Integer
    Dim VV As String
    XX = 0
    VV = Param
    XX = InStr(VV, "$")
    If XX <> 0 Then
       If XX = 1 Then
          VV = Mid$(VV, 2, Len(VV) - 1)
       Else
          VV = Mid$(VV, XX, 1) = "0"
       End If
    End If
    XX = 0
    While InStr(VV, ",")
          XX = InStr(VV, ",")
          If XX <> 0 Then
             If XX = 1 Then
                VV = Mid$(VV, 2, Len(VV) - 1)
             Else
                VV = Mid$(VV, 1, XX - 1) + Mid$(VV, XX + 1, Len(VV) - XX)
             End If
          End If
    Wend
    StripString = VV
End Function
Function Redondea(NumeroRd As Double) As Double
    '----- Redondea una Cantidad Entera +10/-10
    Dim XTxt As String
    '----- Convierto a String el Número a Redondear
    XTxt = Format(NumeroRd, "00000000000000")
    '----- Valido si la Cantidad no debe ser redondeada
    If Val(Right(XTxt, 1)) = 0 Or Val(Right(XTxt, 1)) = 5 Then
       Redondea = Val(XTxt)
       Exit Function
    End If
    '----- Realizo Operación para Redondear Número
    If Val(Right(XTxt, 1)) >= 6 Then
       Redondea = Val(XTxt) + (10 - Val(Right(XTxt, 1)))
    Else
       Redondea = Val(XTxt) - Val(Right(XTxt, 1))
    End If
End Function
Function RedondeaCentavos(NumeroRd As Double) As Double
    '----- Redondea una Cantidad Entera en base a Centavos
    Dim XTxt As String
    '----- Convierto a String el Número a Redondear
    XTxt = Format(NumeroRd, "00000000000000.00")
    '----- Valido si la Cantidad no debe ser redondeada
    If Val(Right(XTxt, 2)) = 0 Then
       RedondeaCentavos = Val(XTxt)
    Else
       If Val(Right(XTxt, 1)) >= 5 Then
          If Val(Mid(XTxt, 16, 1)) = 9 Then
             RedondeaCentavos = Val(Mid(XTxt, 1, 14)) + 1
          Else
             RedondeaCentavos = Val(Mid(XTxt, 1, 14) + "." + Format(Val(Mid(XTxt, 16, 1)) + 1, "0") + "0")
          End If
       Else
          RedondeaCentavos = Val(Mid(XTxt, 1, 14) + "." + Mid(XTxt, 16, 1) + "0")
       End If
    End If
End Function
Function LimpiaMEMO(StrZ As String) As String
    Dim VV As String
    Dim XX As Integer
    VV = StrZ
    XX = 0
    While InStr(VV, Chr(13))
          XX = InStr(VV, Chr(13))
          If XX <> 0 Then
             If XX = 1 Then
                VV = Mid(VV, 2, Len(VV) - 1)
             Else
                VV = Mid(VV, 1, XX - 1) + Mid(VV, XX + 1, Len(VV) - XX)
             End If
          End If
    Wend
    While InStr(VV, Chr(10))
          XX = InStr(VV, Chr(10))
          If XX <> 0 Then
             If XX = 1 Then
                VV = Mid(VV, 2, Len(VV) - 1)
             Else
                VV = Mid(VV, 1, XX - 1) + Mid(VV, XX + 1, Len(VV) - XX)
             End If
          End If
    Wend
    While InStr(VV, Chr(0))
          XX = InStr(VV, Chr(0))
          If XX <> 0 Then
             If XX = 1 Then
                VV = Mid(VV, 2, Len(VV) - 1)
             Else
                VV = Mid(VV, 1, XX - 1) + Mid(VV, XX + 1, Len(VV) - XX)
             End If
          End If
    Wend
    LimpiaMEMO = VV
End Function
' Procedimiento: UpdateStatus
'
' "Llena" (según un porcentaje) el interior del PictureBox y
' muestra el porcentaje relleno
'
' ENTRADA: [Pic]         - PictureBox usado para la región de "relleno"
'          [SngPercent]  - Porcentaje de la forma que se rellenará
'          [FBorderCase] - Indica si el porcentaje especificado
'                          incluye o no al borde; es decir, exactamente el 0%
'                          o exactamente el 100%. A menos que FBorderCase sea
'                          True, se supondrá que los valores 0% y 100% serán
'                          "cercanos" a esos valores y en su lugar se usarán
'                          1% y 99%.
'
' Notas: establezca a True la propiedad AutoRedraw del PictureBox
'        de forma que se puedan volver a dibujar automáticamente
'        la barra de estado y el porcentaje, si es necesario
'-----------------------------------------------------------
Sub UpdateStatus(SCol As Variant, Msg As String, Pic As PictureBox, ByVal SngPercent As Single, Optional ByVal FBorderCase)
    Dim StrPercent As String
    Dim IntX As Integer
    Dim IntY As Integer
    Dim IntWidth As Integer
    Dim IntHeight As Integer
    Dim IntPercent
    If IsMissing(FBorderCase) Then FBorderCase = False
    '----- Para que esto funcione, necesitamos un fondo blanco y un primer plano de cualquier color (azul)
    Const ColBackground = &HFFFFFF '----- Blanco
    'Const ColForeground = SCol     '----- Azul
    Pic.ForeColor = SCol
    Pic.BackColor = ColBackground
    '----- Da formato al porcentaje y obtiene atributos de texto
    IntPercent = Int(100 * SngPercent + 0.5)
    '----- Nunca permite que el porcentaje sea 0 ó 100, a menos que sea exactamente
    '      ese valor. Esto impide, por ejemplo, que la barra de estado sea del 100%
    '      hasta que hayamos terminado completamente.
    If IntPercent = 0 Then
       If Not FBorderCase Then
          IntPercent = 1
       End If
    ElseIf IntPercent = 100 Then
       If Not FBorderCase Then
          IntPercent = 99
       End If
    End If
    If SngPercent = 0 Then
       StrPercent = Msg
    Else
       StrPercent = Msg + " " + Format$(IntPercent) & " %"
    End If
    IntWidth = Pic.TextWidth(StrPercent)
    IntHeight = Pic.TextHeight(StrPercent)
    '----- Ahora se establece intX e intY a la ubicación inicial para imprimir el porcentaje
    IntX = (Pic.width / 2) - (IntWidth / 2) - 30
    IntY = (Pic.height / 2) - (IntHeight / 2) - 30
    '----- Necesitamos dibujar un cuadro relleno con el color de fondo para
    '      evitar el porcentaje anterior (si hay alguno)
    Pic.DrawMode = 13 ' Copy Pen
    Pic.Line (IntX, IntY)-Step(IntWidth, IntHeight), Pic.BackColor, BF
    '----- Vuelve a la posición central de impresión e imprime el texto
    Pic.CurrentX = IntX
    Pic.CurrentY = IntY
    Pic.Print StrPercent
    '----- Ahora llena el cuadro con el color de cinta hasta el porcentaje deseado
    '      Si el porcentaje es 0, llena todo el cuadro con el color de fondo para limpiarlo
    '      Usa el valor "Not XOR" para cambiar el color del texto a blanco siempre que lo
    '      toquemos y para cambiar el color del fondo a azul siempre que lo toquemos.
    Pic.DrawMode = 10 ' Not XOR Pen
    If SngPercent > 0 Then
       Pic.Line (0, 0)-(Pic.width * SngPercent, Pic.height), Pic.ForeColor, BF
    Else
       Pic.Line (0, 0)-(Pic.width, Pic.height), Pic.BackColor, BF
    End If
    Pic.Refresh
    DoEvents
End Sub
Function DriveSerialNumber(ByVal Drive As String) As String
    '----- Obtengo el Número de Serie del Disco Duro
    Dim lAns As Long
    Dim lRet As Long
    Dim sVolumeName As String, sDriveType As String
    Dim sDrive As String
    Dim Paso As String
    sDrive = Drive
    sVolumeName = String$(255, Chr$(0))
    sDriveType = String$(255, Chr$(0))
    lRet = GetVolumeInformation(sDrive, sVolumeName, 255, lAns, 0, 0, sDriveType, 255)
    Paso = Format(Abs(lAns), "0000000000")
    DriveSerialNumber = Right(Paso, 8)
End Function
Function PrimerCodigo(Texto As String) As String
    '----- Primer Codigo de Encriptación de Seguridad de Sistema
    PrimerCodigo = ""
    Dim D51 As Long
    Dim D52 As Long
    Dim D53 As Long
    Dim D54 As Long
    Dim D55 As Long
    Dim D56 As Long
    Dim D57 As Long
    Dim D58 As Long
    '----- Par
    D51 = Val(Mid(Texto, 2, 1))
    D52 = Val(Mid(Texto, 1, 1))
    D53 = Val(Mid(Texto, 4, 1))
    D54 = Val(Mid(Texto, 3, 1))
    D55 = Val(Mid(Texto, 6, 1))
    D56 = Val(Mid(Texto, 5, 1))
    D57 = Val(Mid(Texto, 8, 1))
    D58 = Val(Mid(Texto, 7, 1))
    PrimerCodigo = Format(((D51 * 1) + (D52 * 5) + (D53 * 8) + (D54 * 2) + (D55 * 4) + (D56 * 6) + (D57 * 7) + (D58 * 3)) * (11 + 13 + 15 + 17 + 19 + 21 + 23 + 25), "00000")
End Function
Function SegundoCodigo(Texto As String) As String
    '----- Segundo Codigo de Encriptación de Seguridad de Sistema
    Dim Vector(8) As Long
    Dim Ind As Integer
    Dim X As Long
    For Ind = 1 To 8
        Vector(Ind) = Mid(Texto, Ind, 1)
    Next Ind
    X = 0
    For Ind = 1 To 8
        X = X + (Vector(Ind) * (Ind * 8)) + ((Ind - Vector(Ind)) * (Ind * 3)) * (16 * ((Ind * 4) * (Ind * 2)))
    Next Ind
    SegundoCodigo = Right(Format((Abs(X)), "0000000"), 5)
End Function
Function TercerCodigo(S As Integer) As String
    '----- Tercer Codigo de Encriptación de Seguridad de Sistema
    TercerCodigo = ""
    Dim X As Long
    X = S * CLng(1456)
    TercerCodigo = Right(Format(X, "000000000000"), 3)
End Function
Function DameCodigoFecha(F As String) As String
    '----- Algoritmo de Codigo a Fecha
    Dim X01 As String
    Dim X02 As String
    Dim X03 As String
    Dim X04 As String
    Dim Y01 As Integer
    Dim Y02 As Integer
    Dim Y03 As Integer
    Dim Y04 As Integer
    X01 = Mid(F, 1, 2)
    X02 = Mid(F, 3, 2)
    X03 = Mid(F, 5, 2)
    X04 = Mid(F, 7, 2)
    Y01 = (Val(X01) * 3)
    Y02 = (Val(X02) * 5)
    Y03 = (Val(X03) * 6)
    Y04 = (Val(X04) * 2)
    DameCodigoFecha = Format(Y01, "00") + _
                      Format(Y02, "00") + _
                      Format(Y03, "00") + _
                      Format(Y04, "00")
End Function
Function DameFechaCodigo(N As String) As String
    '----- Algoritmo de Codigo a Fecha
    Dim X01 As String
    Dim X02 As String
    Dim X03 As String
    Dim X04 As String
    Dim Y01 As Integer
    Dim Y02 As Integer
    Dim Y03 As Integer
    Dim Y04 As Integer
    X01 = Mid(N, 1, 2)
    X02 = Mid(N, 3, 2)
    X03 = Mid(N, 5, 2)
    X04 = Mid(N, 7, 2)
    Y01 = (Val(X01)) / 3
    Y02 = (Val(X02)) / 5
    Y03 = (Val(X03)) / 6
    Y04 = (Val(X04)) / 2
    DameFechaCodigo = Format(Y01, "00") + _
                      Format(Y02, "00") + _
                      Format(Y03, "00") + _
                      Format(Y04, "00")
End Function
Function EncriptaDLL(Cadena As Variant, SwTipo As String) As String
    '----- Encripta Datos de Seguridad
    Dim Lg, Pos As Integer
    Dim Cadena2, Car As String
    Dim NT As Long
    Lg = Len(Cadena)
    Cadena2 = ""
    Select Case SwTipo
           Case Is = "E"
                Lg = Len(Cadena)
                Pos = 1
                For Pos = 1 To Lg
                    Car = Format(((Asc(Mid$(Cadena, Pos, 1)) * 2) * 5), "000")
                    Cadena2 = Cadena2 + Car
                Next Pos

           Case Is = "D"
                Pos = 1
                For Pos = 1 To Lg Step 3
                    NT = Val(Mid$(Cadena, Pos, 3))
                    NT = (NT / 5) / 2
                    Car = Chr(NT)
                    Cadena2 = Cadena2 + Car
                Next Pos
    End Select
    EncriptaDLL = Cadena2
End Function
Sub GeneraArchivoSeguridad(R As String)
    '----- Genera Archivo de Seguridad
    Open "C:\CONFIGURACION SICAE\SICAE.DLL" For Output As #5
    Print #5, EncriptaDLL("UNAVEZIMAGINEQUELA3IDAERAUNPOCOINJUS2A", "E")
    Print #5, EncriptaDLL("DENTRODELA5COSASCOMOSEPRESENTANENESTOS", "E")
    Print #5, EncriptaDLL("DIAS2" + Mid(R, 1, 1) + "EN" + Mid(R, 2, 1) + "SDE" + Mid(R, 3, 1) + "OCU6A" + Mid(R, 4, 1) + "YREDICI" + Mid(R, 5, 1) + "ONEROC7AND8", "E")
    Print #5, EncriptaDLL("NOPUDEVERQUELA6COSASSOLOSONGU7RRASLODO", "E")
    Print #5, EncriptaDLL("FRIASTODASHICIERONQU7MIMENTENOFUERAHOY", "E")
    Print #5, EncriptaDLL("TECONTEQUEMISPENSAMIENTOSDEJANMUCHOQUE", "E")
    Print #5, EncriptaDLL("6J54J" + Mid(R, 13, 1) + "TE" + Mid(R, 14, 1) + "QVC" + Mid(R, 15, 1) + "15212" + Mid(R, 16, 1) + "2BGFDFR" + Mid(R, 17, 1) + "GFK494RK94E", "E")
    Print #5, EncriptaDLL("LOSHUMANO5QUESESDKJFEFSLLENOSDELOCA275", "E")
    Print #5, EncriptaDLL("DESEARCERCADELASILUSIONESPERDIDASUNIDA", "E")
    Print #5, EncriptaDLL("16538ER" + Mid(R, 7, 1) + "UNN4M" + Mid(R, 8, 1) + "RODIGNO" + Mid(R, 9, 1) + "EREC" + Mid(R, 10, 1) + "RDAR" + Mid(R, 11, 1) + "ORLASE", "E")
    Print #5, EncriptaDLL("ALADISTANCIATERRAMI4INAWALTERMERCADOES", "E")
    Print #5, EncriptaDLL("UNAP1RSONALLENADECOMP0EJOSTODO8VULETOS", "E")
    Print #5, EncriptaDLL("1474D" + Mid(R, 19, 1) + "23" + Mid(R, 20, 1) + "73B" + Mid(R, 21, 1) + "EDC34" + Mid(R, 22, 1) + "98JJKGH" + Mid(R, 23, 1) + "54FGF5" + Mid(R, 24, 1) & "7NGH", "E")
    Print #5, EncriptaDLL("POCASPASADASCONMUCHAGRACIAYM8CHAALEGRI", "E")
    Print #5, EncriptaDLL("AFUTILD9LASHOJASQUEC0ENALVIENTOGUNFIR9", "E")
    Close #5
End Sub
Function DameNumeroRegistro() As String
    On Error GoTo ErrorRegistro
    Dim A1 As String, A2 As String, A3 As String, A4 As String, A5 As String, A6 As String, A7 As String, A8 As String, A9 As String, A10 As String, A11 As String, A12 As String, A13 As String, A14 As String, A15 As String, AA As String, AB As String
    Dim AV1 As String
    Dim AV2 As String
    Dim AV3 As String
    Dim AV4 As String
    '----- Obtegno Número de Regisgtro del Sistema Encriptado
    If Dir("C:\CONFIGURACION SICAE\SICAE.DLL") <> "" Then
       Open "C:\CONFIGURACION SICAE\SICAE.DLL" For Input As #5
       Input #5, A1
       Input #5, A2
       Input #5, A3
       Input #5, A4
       Input #5, A5
       Input #5, A6
       Input #5, A7
       Input #5, A8
       Input #5, A9
       Input #5, A10
       Input #5, A11
       Input #5, A12
       Input #5, A13
       Input #5, A14
       Input #5, A15
       Close #5
       '----- Obtengo Primer Grupo
       AA = EncriptaDLL(A3, "D")
       AV1 = Mid(AA, 6, 1) + Mid(AA, 9, 1) + Mid(AA, 13, 1) + Mid(AA, 19, 1) + Mid(AA, 27, 1)
       '----- Obtengo Segundo Grupo
       AA = EncriptaDLL(A10, "D")
       AV2 = Mid(AA, 8, 1) + Mid(AA, 14, 1) + Mid(AA, 22, 1) + Mid(AA, 27, 1) + Mid(AA, 32, 1)
       '----- Obtengo Tercer Grupo
       AA = EncriptaDLL(A7, "D")
       AV3 = Mid(AA, 6, 1) + Mid(AA, 9, 1) + Mid(AA, 13, 1) + Mid(AA, 19, 1) + Mid(AA, 27, 1)
       '----- Obtengo Cuarto Grupo
       AA = EncriptaDLL(A13, "D")
       AV4 = Mid(AA, 6, 1) + Mid(AA, 9, 1) + Mid(AA, 13, 1) + Mid(AA, 19, 1) + Mid(AA, 27, 1) + Mid(AA, 34, 1)
       '----- Construyo el Registro Grabado
       DameNumeroRegistro = AV1 + "-" + AV2 + "-" + AV3 + "-" + AV4
    Else
       DameNumeroRegistro = ""
    End If
    Exit Function
ErrorRegistro:
    If Err.Number = 62 Then
       Close #5
       Kill "C:\CONFIGURACION SICAE\SICAE.DLL"
       MensajeError "Número de Licencia sin ACTUALIZAR"
       Close
       End
       Exit Function
    End If
    Mensaje "Error: " & Err.Number & Salto & "Descripción: " & Err.Description
    Close
    End
End Function
'*****************************************
'*                                       *
'*     FUNCIONES PROPIAS DEL SISTEMA     *
'*                                       *
'*****************************************
Function DameNumeroMovimientoSiguiente() As Integer
    '----- Obtengo Número de Movimiento Siguiente
    Sql = "SELECT Max(NoMovimiento) AS Maximo FROM MovimientosBUFFER"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroMovimientoSiguiente = IIf(IsNull(D5!Maximo), 1, D5!Maximo + 1)
    Else
       DameNumeroMovimientoSiguiente = 1
    End If
    D5.Close
End Function
Function ObtengoCotizacionOro() As String
    '----- Creo String de las Cotizaciones del Oro
    Sql = "SELECT * FROM SICAECotizacionOro WHERE SysKey = 1"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    ObtengoCotizacionOro = ""
    If Datavacio(D5, "") = False Then
       '----- Agrego Cotización de Oro
       ObtengoCotizacionOro = Space(100) & "COTIZACION DEL ORO   ::: 8K  [ Cliente Nuevo: " & Format(D5!CG8K1, "$##0.00") & " ]  [ Buen Cliente: " & Format(D5!CG8K2, "$##0.00") & " ]  [ Excelente Cliente: " & Format(D5!CG8K3, "$##0.00") & " ]  [ Compra: " & Format(D5!CG8K4, "$##0.00") & " ]  " & _
                              "::: 10K  [ Cliente Nuevo: " & Format(D5!CG10K1, "$##0.00") & " ]  [ Buen Cliente: " & Format(D5!CG10K2, "$##0.00") & " ]  [ Excelente Cliente: " & Format(D5!CG10K3, "$##0.00") & " ]  [ Compra: " & Format(D5!CG10K4, "$##0.00") & " ]  " & _
                              "::: 14K  [ Cliente Nuevo: " & Format(D5!CG14K1, "$##0.00") & " ]  [ Buen Cliente: " & Format(D5!CG14K2, "$##0.00") & " ]  [ Excelente Cliente: " & Format(D5!CG14K3, "$##0.00") & " ]  [ Compra: " & Format(D5!CG14K4, "$##0.00") & " ]  " & _
                              "::: 18K  [ Cliente Nuevo: " & Format(D5!CG18K1, "$##0.00") & " ]  [ Buen Cliente: " & Format(D5!CG18K2, "$##0.00") & " ]  [ Excelente Cliente: " & Format(D5!CG18K3, "$##0.00") & " ]  [ Compra: " & Format(D5!CG18K4, "$##0.00") & " ]  " & _
                              "::: ORO FINO  [ Cliente Nuevo: " & Format(D5!CGOroFino1, "$##0.00") & " ]  [ Buen Cliente: " & Format(D5!CGOroFino2, "$##0.00") & " ]  [ Excelente Cliente: " & Format(D5!CGOroFino3, "$##0.00") & " ]  [ Compra: " & Format(D5!CGOroFino4, "$##0.00") & " ]  " & _
                              "::: MEDALLA  [ Cliente Nuevo: " & Format(D5!CGMedalla1, "$##0.00") & " ]  [ Buen Cliente: " & Format(D5!CGMedalla2, "$##0.00") & " ]  [ Excelente Cliente: " & Format(D5!CGMedalla3, "$##0.00") & " ]  [ Compra: " & Format(D5!CGMedalla4, "$##0.00") & " ] :::"
    End If
    D5.Close
End Function
Function DameNombreSucursalLarga(K As Integer) As String
    '----- Obtengo Nombre de la Sucursal LARGA
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = " & K
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreSucursalLarga = IIf(IsNull(D5!Sucursal), "", Trim(D5!Sucursal) & "    Número de Sucursal:  " & D5!NoSucursal)
    Else
       DameNombreSucursalLarga = ""
    End If
    D5.Close
End Function
Function DameNombreSucursal(K As Integer) As String
    '----- Obtengo Nombre de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = " & K
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreSucursal = IIf(IsNull(D5!Sucursal), "", Trim(D5!Sucursal))
    Else
       DameNombreSucursal = ""
    End If
    D5.Close
End Function
Function DameNombreRazonSocial(K As Integer) As String
    '----- Obtengo Nombre de la Razón Social
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = " & K
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreRazonSocial = IIf(IsNull(D5!RazonSocial), "", Trim(D5!RazonSocial))
    Else
       DameNombreRazonSocial = ""
    End If
    D5.Close
End Function
Function DameNombreCliente(C As Double) As String
    '----- Obtengo Nombre del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreCliente = IIf(IsNull(D5!NombreCliente), "", Trim(D5!NombreCliente))
    Else
       DameNombreCliente = ""
    End If
    D5.Close
End Function
Function DameNumeroCliente(C As String) As Double
    '----- Obtengo Número del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroCliente = IIf(IsNull(D5!NoCliente), 0, D5!NoCliente)
    Else
       DameNumeroCliente = 0
    End If
    D5.Close
End Function
Function DameCredencialFRENTECliente(C As Double) As String
    '----- Obtengo Credencial FRENTE del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCredencialFRENTECliente = IIf(IsNull(D5!CredencialFRENTE), "", Trim(D5!CredencialFRENTE))
    Else
       DameCredencialFRENTECliente = ""
    End If
    D5.Close
End Function
Function DameCredencialREVERSOCliente(C As Double) As String
    '----- Obtengo Credencial REVERSO del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCredencialREVERSOCliente = IIf(IsNull(D5!CredencialREVERSO), "", Trim(D5!CredencialREVERSO))
    Else
       DameCredencialREVERSOCliente = ""
    End If
    D5.Close
End Function
Function DameIdentificacionCliente(C As Double) As String
    '----- Obtengo Nombre del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameIdentificacionCliente = IIf(IsNull(D5!Identificacion), "", Trim(D5!Identificacion))
    Else
       DameIdentificacionCliente = ""
    End If
    D5.Close
End Function
Function DameNombreClienteIdentificacion(C As Double) As String
    '----- Obtengo Nombre del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreClienteIdentificacion = IIf(IsNull(D5!NombreCliente), Space(60), AjustaIzq(D5!NombreCliente, 60)) + _
                                         IIf(IsNull(D5!Identificacion), Space(60), AjustaIzq(D5!Identificacion, 60))
    Else
       DameNombreClienteIdentificacion = Space(120)
    End If
    D5.Close
End Function
Function DameTelefonoCliente(C As Double) As String
    '----- Obtengo Teléfono del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameTelefonoCliente = IIf(IsNull(D5!Telefono01), "", Trim(D5!Telefono01))
    Else
       DameTelefonoCliente = ""
    End If
    D5.Close
End Function
Function DameHistorialClienteTRADICIONAL(NC As Long) As String
    '----- Obtengo Historial del Cliente en Sistema Tradicional
    Screen.MousePointer = 11
    Dim TPrestamo As Long
    Dim TPrestamoVivo As Long
    Dim TPrestamoVigente As Long
    Dim TPrestamoVencido As Long
    Dim TRefrendoPagar As Long
    Dim TRefrendoTerminado As Long
    Dim TLiquidacion As Long
    Dim TLiquidacionAC As Long
    Dim TLiquidacionCF As Long
    Dim TAdjudicacion As Long
    Dim TAdjudicacionCompra As Long
    Dim TAdjudicacionExtemporanea As Long
    Dim PPrestamo As Double
    Dim PPrestamoVivo As Double
    Dim PPrestamoVigente As Double
    Dim PPrestamoVencido As Double
    Dim PRefrendoTerminado As Double
    Dim PRefrendoPagar As Double
    Dim PLiquidacion As Double
    Dim PLiquidacionAC As Double
    Dim PLiquidacionCF As Double
    Dim PAdjudicacion As Double
    Dim PAdjudicacionCompra As Double
    Dim PAdjudicacionExtemporanea As Double
    Dim TBoletas As Long
    Dim PBoletas As Double
    '----- Inicializo Valores
    TPrestamo = 0: TPrestamoVivo = 0: TPrestamoVigente = 0: TPrestamoVencido = 0: TRefrendoTerminado = 0: TRefrendoPagar = 0: TLiquidacion = 0: TAdjudicacion = 0: TLiquidacionAC = 0: TLiquidacionCF = 0: TAdjudicacionCompra = 0: TAdjudicacionExtemporanea = 0
    PPrestamo = 0: PPrestamoVivo = 0: PPrestamoVigente = 0: PPrestamoVencido = 0: PRefrendoTerminado = 0: PRefrendoPagar = 0: PLiquidacion = 0: PAdjudicacion = 0: PLiquidacionAC = 0: PLiquidacionCF = 0: PAdjudicacionCompra = 0: PAdjudicacionExtemporanea = 0
    '----- Obtengo PRESTAMOS TERMINADOS
    Sql = "SELECT COUNT(Folio) AS TPrestamo, SUM(Prestamo + Interes) AS PPrestamo FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                                                         "NoCliente = " & NC & " AND " & _
                                                                                                        "(Estatus = 'LI' OR " & _
                                                                                                         "Estatus = 'AC' OR " & _
                                                                                                         "Estatus = 'CF')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TPrestamo = IIf(IsNull(D5!TPrestamo), 0, D5!TPrestamo)
       PPrestamo = IIf(IsNull(D5!PPrestamo), 0, D5!PPrestamo)
    End If
    '----- Obtengo PRESTAMOS VIVOS
    Sql = "SELECT COUNT(Folio) AS TPrestamoVivo, SUM(Prestamo + Interes) AS PPrestamoVivo FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                                                                 "NoCliente = " & NC & " AND " & _
                                                                                                                 "Estatus = 'PE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TPrestamoVivo = IIf(IsNull(D5!TPrestamoVivo), 0, D5!TPrestamoVivo)
       PPrestamoVivo = IIf(IsNull(D5!PPrestamoVivo), 0, D5!PPrestamoVivo)
    End If
    '----- Obtengo PRESTAMOS VIGENTES
    Sql = "SELECT COUNT(Folio) AS TPrestamoVigente, SUM(Prestamo + Interes) AS PPrestamoVigente FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                                                                       "NoCliente = " & NC & " AND " & _
                                                                                                                       "Estatus = 'PE' AND " & _
                                                                                                                       "FechaBoleta >= '" & Format(FechaSISTEMA, "yyyymmdd") & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TPrestamoVigente = IIf(IsNull(D5!TPrestamoVigente), 0, D5!TPrestamoVigente)
       PPrestamoVigente = IIf(IsNull(D5!PPrestamoVigente), 0, D5!PPrestamoVigente)
    End If
    '----- Obtengo PRESTAMOS VENCIDOS
    Sql = "SELECT COUNT(Folio) AS TPrestamoVencido, SUM(Prestamo + Interes) AS PPrestamoVencido FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                                                                       "NoCliente = " & NC & " AND " & _
                                                                                                                       "Estatus = 'PE' AND " & _
                                                                                                                       "FechaBoleta < '" & Format(FechaSISTEMA, "yyyymmdd") & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TPrestamoVencido = IIf(IsNull(D5!TPrestamoVencido), 0, D5!TPrestamoVencido)
       PPrestamoVencido = IIf(IsNull(D5!PPrestamoVencido), 0, D5!PPrestamoVencido)
    End If
    '----- Obtengo REFRENDOS POR PAGAR
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS TRefrendoPagar, SUM(SICAEBoletasTradicional.Interes) AS PRefrendoPagar FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'PE' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TRefrendoPagar = IIf(IsNull(D5!TRefrendoPagar), 0, D5!TRefrendoPagar)
       PRefrendoPagar = IIf(IsNull(D5!PRefrendoPagar), 0, D5!PRefrendoPagar)
    End If
    '----- Obtengo REFRENDOS TERMINADOS
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS TRefrendoTerminado, SUM(SICAEBoletasTradicional.Interes) AS PRefrendoTerminado FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'RE' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TRefrendoTerminado = IIf(IsNull(D5!TRefrendoTerminado), 0, D5!TRefrendoTerminado)
       PRefrendoTerminado = IIf(IsNull(D5!PRefrendoTerminado), 0, D5!PRefrendoTerminado)
    End If
    '----- Obtengo LIQUIDACIONES
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS TLiquidacion, SUM(SICAEBoletasTradicional.Capital + SICAEBoletasTradicional.Interes) AS PLiquidacion FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'LI' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TLiquidacion = IIf(IsNull(D5!TLiquidacion), 0, D5!TLiquidacion)
       PLiquidacion = IIf(IsNull(D5!PLiquidacion), 0, D5!PLiquidacion)
    End If
    '----- Obtengo ADJUDICACIONES NO COMPRAS
    Sql = "SELECT COUNT(Folio) AS TAdjudicacion, SUM(Prestamo + Interes) AS PAdjudicacion FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                                                                 "NoCliente = " & NC & " AND " & _
                                                                                                                 "Periodo <> 1 AND " & _
                                                                                                                "(Estatus = 'EN' OR " & _
                                                                                                                 "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TAdjudicacion = IIf(IsNull(D5!TAdjudicacion), 0, D5!TAdjudicacion)
       PAdjudicacion = IIf(IsNull(D5!PAdjudicacion), 0, D5!PAdjudicacion)
    End If
    '----- Obtengo ADJUDICACIONES SOLO COMPRAS
    Sql = "SELECT COUNT(Folio) AS TAdjudicacion, SUM(Prestamo + Interes) AS PAdjudicacion FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                                                                 "NoCliente = " & NC & " AND " & _
                                                                                                                 "Periodo = 1 AND " & _
                                                                                                                "(Estatus = 'EN' OR " & _
                                                                                                                 "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TAdjudicacionCompra = IIf(IsNull(D5!TAdjudicacion), 0, D5!TAdjudicacion)
       PAdjudicacionCompra = IIf(IsNull(D5!PAdjudicacion), 0, D5!PAdjudicacion)
    End If
    '----- Obtengo ADJUDICACIONES EXTEMPORANEAS
    Sql = "SELECT COUNT(Folio) AS TAdjudicacion, SUM(LiquidacionCapitalExtemporanea + LiquidacionComisionExtemporanea) AS PAdjudicacion " & _
          "FROM SICAEBoletas " & _
          "WHERE TipoPrestamo = 'TR' AND " & _
                "NoCliente = " & NC & " AND " & _
                "EstatusExtemporanea = 'LE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TAdjudicacionExtemporanea = IIf(IsNull(D5!TAdjudicacion), 0, D5!TAdjudicacion)
       PAdjudicacionExtemporanea = IIf(IsNull(D5!PAdjudicacion), 0, D5!PAdjudicacion)
    End If
    '----- Obtengo LIQUIDACIONES POR ABONO A CAPITAL
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS TLiquidacionAC, SUM(SICAEBoletasTradicional.Capital + SICAEBoletasTradicional.Interes) AS PLiquidacionAC FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'AC' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TLiquidacionAC = IIf(IsNull(D5!TLiquidacionAC), 0, D5!TLiquidacionAC)
       PLiquidacionAC = IIf(IsNull(D5!PLiquidacionAC), 0, D5!PLiquidacionAC)
    End If
    '----- Obtengo Recuperación de Boletas Adjudicadas
    Sql = "SELECT COUNT(SICAEBoletasRecuperadas.FolioRecuperacion) AS TBoletas, " & _
                 "SUM(SICAEBoletasRecuperadas.Capital + " & _
                     "SICAEBoletasRecuperadas.SubTotalComision + " & _
                     "SICAEBoletasRecuperadas.Recargos + " & _
                     "SICAEBoletasRecuperadas.Penalizacion - " & _
                     "SICAEBoletasRecuperadas.IvaComision) AS PBoletas FROM SICAEBoletasRecuperadas " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasRecuperadas.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasRecuperadas.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasRecuperadas.Estatus = 'A' AND " & _
                "SICAEBoletasRecuperadas.TipoPrestamo = 'TR' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TBoletas = IIf(IsNull(D5!TBoletas), 0, D5!TBoletas)
       PBoletas = IIf(IsNull(D5!PBoletas), 0, D5!PBoletas)
    End If
    '----- Construyo Campo de Consulta del Sistema Tradicional
    DameHistorialClienteTRADICIONAL = " PRESTAMOS TRADICIONAL   Folios       Importe    " + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "                          ------  -----------------" + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Préstamos Terminados..: " + AjustaDer(Format(TPrestamo, "##,##0"), 6) + "  " & AjustaDer(Format(PPrestamo, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Liquidaciones.........: " + AjustaDer(Format(TLiquidacion, "##,##0"), 6) + "  " & AjustaDer(Format(PLiquidacion, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Liquidaciones Ab. Cap.: " + AjustaDer(Format(TLiquidacionAC, "##,##0"), 6) + "  " & AjustaDer(Format(PLiquidacionAC, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Adjudicaciones Reales.: " + AjustaDer(Format(TAdjudicacion, "##,##0"), 6) + "  " & AjustaDer(Format(PAdjudicacion, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Adjudicaciones Compra.: " + AjustaDer(Format(TAdjudicacionCompra, "##,##0"), 6) + "  " & AjustaDer(Format(PAdjudicacionCompra, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Extemporáneas.........: " + AjustaDer(Format(TAdjudicacionExtemporanea, "##,##0"), 6) + "  " & AjustaDer(Format(PAdjudicacionExtemporanea, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Boletas Recuperadas...: " + AjustaDer(Format(TBoletas, "##,##0"), 6) + "  " & AjustaDer(Format(PBoletas, "$#,###,###,##0.00"), 17) + Salto + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Préstamos en Proceso..: " + AjustaDer(Format(TPrestamoVivo, "##,##0"), 6) + "  " & AjustaDer(Format(PPrestamoVivo, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "     Vigentes...........: " + AjustaDer(Format(TPrestamoVigente, "##,##0"), 6) + "  " & AjustaDer(Format(PPrestamoVigente, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "     Vencidos...........: " + AjustaDer(Format(TPrestamoVencido, "##,##0"), 6) + "  " & AjustaDer(Format(PPrestamoVencido, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "  Refrendos.............: " + AjustaDer(Format(TRefrendoTerminado + TRefrendoPagar, "##,##0"), 6) + "  " & AjustaDer(Format(PRefrendoTerminado + PRefrendoPagar, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "     Pagados............: " + AjustaDer(Format(TRefrendoTerminado, "##,##0"), 6) + "  " & AjustaDer(Format(PRefrendoTerminado, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteTRADICIONAL = DameHistorialClienteTRADICIONAL + "     Por Pagar..........: " + AjustaDer(Format(TRefrendoPagar, "##,##0"), 6) + "  " & AjustaDer(Format(PRefrendoPagar, "$#,###,###,##0.00"), 17)
    D5.Close
    Screen.MousePointer = 0
End Function
Function DameHistorialClienteBONIFICACIONES(S As Integer, NC As Double) As String
    '----- Obtengo el Historial de Bonificaciones de Tradicional y Pagos
    Dim TFolios As Long
    Dim PFolios As Long
    Dim TImporte As Double
    Dim PImporte As Double
    TFolios = 0: TImporte = 0: PFolios = 0: PImporte = 0
    '----- Obtengo Bonificaciones de Tradicional NUEVO
    Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusBoleta, " & _
          "SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.ImporteReal, SICAEPagosAcumulados.Estatus AS EstatusPago FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEBoletas.Estatus <> 'CA' AND " & _
                "SICAEBoletas.Estatus <> 'CI' AND " & _
                "SICAEBoletas.Estatus <> 'CN' AND " & _
                "SICAEBoletas.NoSucursal = " & S & " AND " & _
                "SICAEPagosAcumulados.TipoPago IN (6,11,12,13,14) AND " & _
                "SICAEPagosAcumulados.ImportePagado <> SICAEPagosAcumulados.ImporteReal AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Valores
             TFolios = TFolios + 1
             TImporte = TImporte + (IIf(IsNull(D5!ImporteReal), 0, D5!ImporteReal) - IIf(IsNull(D5!ImportePagado), 0, D5!ImportePagado))
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Notas de Crédito por Pagos Anticipados
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAENotasCredito.Cantidad) AS SumaImporte, Count(FolioNota) AS SumaFolios " & _
          "FROM SICAENotasCredito INNER JOIN SICAEBoletas ON SICAENotasCredito.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                            "SICAENotasCredito.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAENotasCredito.NoSucursal = " & S & " AND " & _
                "SICAENotasCredito.Estatus = 'A' AND " & _
                "SICAENotasCredito.TipoPrestamo = 'TR' AND " & _
                "SICAENotasCredito.Autorizo IN ('GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION','GENERACION AUTOMATICA BONIFICACION POR REFRENDO', " & _
                                               "'GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL','GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS') AND " & _
                "SICAEBoletas.NoCliente = " & NC
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Acumulo Valores
       TFolios = TFolios + IIf(IsNull(D5!SumaFolios), 0, D5!SumaFolios)
       TImporte = TImporte + IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    End If
    '----- Notas de Crédito por Abonitos en TRADICIONAL
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAENotasCredito.Cantidad) AS SumaImporte, Count(FolioNota) AS SumaFolios " & _
          "FROM SICAENotasCredito INNER JOIN SICAEBoletas ON SICAENotasCredito.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                            "SICAENotasCredito.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAENotasCredito.NoSucursal = " & S & " AND " & _
                "SICAENotasCredito.Estatus = 'A' AND " & _
                "SICAENotasCredito.TipoPrestamo = 'TR' AND " & _
                "SICAENotasCredito.Autorizo IN ('GENERACION AUTOMATICA ABONITO-TRADICIONAL POR REFRENDO','GENERACION AUTOMATICA ABONITO-TRADICIONAL POR LIQUIDACION', " & _
                                               "'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR ABONO CAPITAL','GENERACION AUTOMATICA ABONITO-TRADICIONAL POR CAMBIO PAGOS') AND " & _
                "SICAEBoletas.NoCliente = " & NC
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Acumulo Valores
       TFolios = TFolios + IIf(IsNull(D5!SumaFolios), 0, D5!SumaFolios)
       TImporte = TImporte + IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    End If
    '----- Obtengo Bonificaciones de Pagos
    Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusBoleta, " & _
          "SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.ImporteReal, SICAEPagosAcumulados.Estatus AS EstatusPago FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEBoletas.Estatus <> 'CA' AND " & _
                "SICAEBoletas.Estatus <> 'CI' AND " & _
                "SICAEBoletas.Estatus <> 'CN' AND " & _
                "SICAEBoletas.NoSucursal = " & S & " AND " & _
                "SICAEPagosAcumulados.TipoPago IN (1,4) AND " & _
                "SICAEPagosAcumulados.ImportePagado <> SICAEPagosAcumulados.ImporteReal AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Valores
             PFolios = PFolios + 1
             PImporte = PImporte + (IIf(IsNull(D5!ImporteReal), 0, D5!ImporteReal) - IIf(IsNull(D5!ImportePagado), 0, D5!ImportePagado))
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Notas de Crédito por Abonitos en PAGOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAENotasCredito.Cantidad) AS SumaImporte, Count(FolioNota) AS SumaFolios " & _
          "FROM SICAENotasCredito INNER JOIN SICAEBoletas ON SICAENotasCredito.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                                            "SICAENotasCredito.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAENotasCredito.NoSucursal = " & S & " AND " & _
                "SICAENotasCredito.Estatus = 'A' AND " & _
                "SICAENotasCredito.TipoPrestamo = 'PF' AND " & _
                "SICAENotasCredito.Autorizo IN ('GENERACION AUTOMATICA ABONITO-PAGOS NORMALES', " & _
                                               "'GENERACION AUTOMATICA ABONITO-PAGOS LIQUIDACION TOTAL', " & _
                                               "'GENERACION AUTOMATICA ABONITO-PAGOS ABONO CAPITAL', " & _
                                               "'GENERACION AUTOMATICA ABONITO-PAGOS CAMBIO PLAN', " & _
                                               "'GENERACION AUTOMATICA ABONITO-PAGOS CAMBIO TRADICIONAL') AND " & _
                "SICAEBoletas.NoCliente = " & NC
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Acumulo Valores
       PFolios = PFolios + IIf(IsNull(D5!SumaFolios), 0, D5!SumaFolios)
       PImporte = PImporte + IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    End If
    '----- Construyo Campo de Consulta de Bonificaciones
    DameHistorialClienteBONIFICACIONES = "  HISTORIA DE BONIFICACIONES" + Salto + Salto
    DameHistorialClienteBONIFICACIONES = DameHistorialClienteBONIFICACIONES + "      Sistema    Folios       Importe     " + Salto
    DameHistorialClienteBONIFICACIONES = DameHistorialClienteBONIFICACIONES + "   ------------  ------  -----------------" + Salto
    DameHistorialClienteBONIFICACIONES = DameHistorialClienteBONIFICACIONES + "   Tradicional   " + AjustaDer(Format(TFolios, "##,##0"), 6) + "  " & AjustaDer(Format(TImporte, "$#,###,###,##0.00"), 17) + Salto
    DameHistorialClienteBONIFICACIONES = DameHistorialClienteBONIFICACIONES + "   Pagos         " + AjustaDer(Format(PFolios, "##,##0"), 6) + "  " & AjustaDer(Format(PImporte, "$#,###,###,##0.00"), 17)
End Function
Function DameHistorialClientePAGOS(NC As Long) As String
    '----- Obtengo Historial del Cliente en Sistema
    Screen.MousePointer = 11
    Dim D5 As ADODB.Recordset
    Dim TPrestamo As Long
    Dim TPrestamoVivo As Long
    Dim TAdjudicacion As Long
    Dim TAdjudicacionExtemporanea As Long
    Dim PPrestamo As Double
    Dim PPrestamoVivo As Double
    Dim PPagado As Double
    Dim PNoPagado As Double
    Dim PCapital As Double
    Dim PInteres As Double
    Dim PRecuperado As Double
    Dim PAdjudicacion As Double
    Dim PAdjudicacionExtemporanea As Double
    Dim PVigente As Double
    Dim PVencido As Double
    Dim TVigente As Long
    Dim TVencido As Long
    Dim TBoletas As Long
    Dim PBoletas As Double
    '----- Inicializo Valores
    TPrestamo = 0: TPrestamoVivo = 0: TAdjudicacion = 0: TVigente = 0: TVencido = 0: TAdjudicacionExtemporanea = 0
    PPrestamo = 0: PPrestamoVivo = 0: PPagado = 0: PCapital = 0: PInteres = 0: PNoPagado = 0: PAdjudicacion = 0: PRecuperado = 0: PVigente = 0: PVencido = 0: TBoletas = 0: PBoletas = 0: PAdjudicacionExtemporanea = 0
    '----- Obtengo PRESTAMOS TERMINADOS
    Sql = "SELECT COUNT(Folio) AS TPrestamo, SUM(Prestamo + Interes) AS PPrestamo FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND " & _
                                                                                                         "NoCliente = " & NC & " AND " & _
                                                                                                        "(Estatus = 'FI' OR " & _
                                                                                                         "Estatus = 'FA' OR " & _
                                                                                                         "Estatus = 'FC' OR " & _
                                                                                                         "Estatus = 'FR' OR " & _
                                                                                                         "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TPrestamo = IIf(IsNull(D5!TPrestamo), 0, D5!TPrestamo)
       PPrestamo = IIf(IsNull(D5!PPrestamo), 0, D5!PPrestamo)
    End If
    '----- Obtengo Número de Folios de PRESTAMOS VIVOS
    Sql = "SELECT COUNT(Folio) AS TPrestamoVivo, SUM(Prestamo + Interes) AS PPrestamoVivo FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND " & _
                                                                                                                 "NoCliente = " & NC & " AND " & _
                                                                                                                 "Estatus = 'PE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TPrestamoVivo = IIf(IsNull(D5!TPrestamoVivo), 0, D5!TPrestamoVivo)
       PPrestamoVivo = IIf(IsNull(D5!PPrestamoVivo), 0, D5!PPrestamoVivo)
    End If
    '----- Obtengo ADJUDICACIONES
    Sql = "SELECT COUNT(Folio) AS TAdjudicacion, SUM(Prestamo + Interes) AS PAdjudicacion FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND " & _
                                                                                                                 "NoCliente = " & NC & " AND " & _
                                                                                                                "(Estatus = 'EN' OR " & _
                                                                                                                 "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TAdjudicacion = IIf(IsNull(D5!TAdjudicacion), 0, D5!TAdjudicacion)
       PAdjudicacion = IIf(IsNull(D5!PAdjudicacion), 0, D5!PAdjudicacion)
    End If
    '----- Obtengo ADJUDICACIONES EXTEMPORANEAS
    Sql = "SELECT COUNT(Folio) AS TAdjudicacion, SUM(LiquidacionCapitalExtemporanea + LiquidacionComisionExtemporanea) AS PAdjudicacion " & _
          "FROM SICAEBoletas " & _
          "WHERE TipoPrestamo = 'PF' AND " & _
                "NoCliente = " & NC & " AND " & _
                "EstatusExtemporanea = 'LE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TAdjudicacionExtemporanea = IIf(IsNull(D5!TAdjudicacion), 0, D5!TAdjudicacion)
       PAdjudicacionExtemporanea = IIf(IsNull(D5!PAdjudicacion), 0, D5!PAdjudicacion)
    End If
    '----- Obtengo No Pagado de PRESTAMOS VIVOS
    Sql = "SELECT SUM(PagoFijo) AS PNoPagado FROM SICAEPagosFijos WHERE Folio IN (SELECT Folio FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND " & _
                                                                                                                      "NoCliente = " & NC & " AND " & _
                                                                                                                      "Estatus = 'PE') AND " & _
                                                                                                                      "Estatus = 'PE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       PNoPagado = IIf(IsNull(D5!PNoPagado), 0, D5!PNoPagado)
    End If
    '----- Obtengo Vigente de PRESTAMOS VIVOS
    Sql = "SELECT COUNT(Folio) AS TVigente, SUM(PagoFijo) AS PVigente FROM SICAEPagosFijos WHERE Folio IN (SELECT Folio FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND NoCliente = " & NC & " AND Estatus = 'PE') " & _
          "AND Estatus = 'PE' AND FechaVencimiento >= '" & Format(FechaSISTEMA, "yyyymmdd") & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TVigente = IIf(IsNull(D5!TVigente), 0, D5!TVigente)
       PVigente = IIf(IsNull(D5!PVigente), 0, D5!PVigente)
    End If
    '----- Obtengo Vencido de PRESTAMOS VIVOS
    Sql = "SELECT COUNT(Folio) AS TVencido, SUM(PagoFijo) AS PVencido FROM SICAEPagosFijos WHERE Folio IN (SELECT Folio FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND NoCliente = " & NC & " AND Estatus = 'PE') " & _
          "AND Estatus = 'PE' AND FechaVencimiento < '" & Format(FechaSISTEMA, "yyyymmdd") & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TVencido = IIf(IsNull(D5!TVencido), 0, D5!TVencido)
       PVencido = IIf(IsNull(D5!PVencido), 0, D5!PVencido)
    End If
    '----- Obtengo No Pagado solo INTERES de PRESTAMOS VIVOS
    Sql = "SELECT SUM(Interes) AS PInteres FROM SICAEPagosFijos WHERE Folio IN (SELECT Folio FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND NoCliente = " & NC & " AND Estatus = 'PE') AND Estatus = 'PC'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       PInteres = IIf(IsNull(D5!PInteres), 0, D5!PInteres)
    End If
    '----- Agrego Capital a No Pagado
    PNoPagado = PNoPagado + PInteres
    '----- Obtengo Recuperado de ADJUDICACIONES
    Sql = "SELECT SUM(PagoFijo) AS PRecuperado FROM SICAEPagosFijos WHERE Folio IN (SELECT Folio FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND NoCliente = " & NC & " AND Estatus = 'EN') AND Estatus = 'PT'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       PRecuperado = IIf(IsNull(D5!PRecuperado), 0, D5!PRecuperado)
    End If
    '----- Obtengo Recuperación de Boletas Adjudicadas
    Sql = "SELECT COUNT(SICAEBoletasRecuperadas.FolioRecuperacion) AS TBoletas, " & _
                 "SUM(SICAEBoletasRecuperadas.Capital + " & _
                     "SICAEBoletasRecuperadas.SubTotalComision + " & _
                     "SICAEBoletasRecuperadas.Recargos + " & _
                     "SICAEBoletasRecuperadas.Penalizacion - " & _
                     "SICAEBoletasRecuperadas.IvaComision) AS PBoletas FROM SICAEBoletasRecuperadas " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasRecuperadas.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasRecuperadas.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasRecuperadas.Estatus = 'A' AND " & _
                "SICAEBoletasRecuperadas.TipoPrestamo = 'PF' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       TBoletas = IIf(IsNull(D5!TBoletas), 0, D5!TBoletas)
       PBoletas = IIf(IsNull(D5!PBoletas), 0, D5!PBoletas)
    End If
    '----- Construyo Campo de Consulta PAGOS
    DameHistorialClientePAGOS = " PRESTAMOS EN PAGOS     Folios        Importe     " + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "                         -------  -----------------" + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "  Préstamos Terminados.: " + AjustaDer(Format(TPrestamo, "#,##0"), 7) + "  " & AjustaDer(Format(PPrestamo, "$##,###,##0.00"), 17) + Salto + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "  Préstamos en Proceso.: " + AjustaDer(Format(TPrestamoVivo, "#,##0"), 7) + "  " & AjustaDer(Format(PPrestamoVivo, "$##,###,##0.00"), 17) + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "    Pagado.............:          " + AjustaDer(Format(PPrestamoVivo - PNoPagado, "$##,###,##0.00"), 17) + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "    NO Pagado..........:          " + AjustaDer(Format(PNoPagado, "$##,###,##0.00"), 17) + Salto + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "    Pagos Vigentes.....: " + AjustaDer(Format(TVigente, "#,##0"), 7) + "  " + AjustaDer(Format(PVigente, "$##,###,##0.00"), 17) + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "    Pagos Vencidos.....: " + AjustaDer(Format(TVencido, "#,##0"), 7) + "  " + AjustaDer(Format(PVencido, "$##,###,##0.00"), 17) + Salto + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "  Adjudicaciones ......: " + AjustaDer(Format(TAdjudicacion, "#,##0"), 7) + "  " & AjustaDer(Format(PAdjudicacion, "$##,###,##0.00"), 17) + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "    Recuperado.........:          " + AjustaDer(Format(PRecuperado, "$##,###,##0.00"), 17) + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "    NO Recuperado......:          " + AjustaDer(Format(PAdjudicacion - PRecuperado, "$##,###,##0.00"), 17) + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "    Boletas Recuperadas: " + AjustaDer(Format(TBoletas, "#,##0"), 7) + "  " & AjustaDer(Format(PBoletas, "$##,###,##0.00"), 17) + Salto
    DameHistorialClientePAGOS = DameHistorialClientePAGOS + "  Extemporáneas .......: " + AjustaDer(Format(TAdjudicacionExtemporanea, "#,##0"), 7) + "  " & AjustaDer(Format(PAdjudicacionExtemporanea, "$##,###,##0.00"), 17)
    D5.Close
    Screen.MousePointer = 0
End Function
Function DameNumeroFolioSiguiente(S As Integer) As Long
    '----- Obtengo Número de Folio de Boleta Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Folio) AS Ultimo FROM SICAEBoletas WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguiente = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguiente = 1
    End If
    D5.Close
End Function
Function DameNumeroClienteSiguiente() As Long
    '----- Obtengo Número de Cliente Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoCliente) AS Ultimo FROM SICAECatalogoClientes"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroClienteSiguiente = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroClienteSiguiente = 1
    End If
    D5.Close
End Function
Function EsDiaFestivo(D As Integer, M As Integer) As String
    '----- Verifico si el Día es Festivo o No
    Sql = "SELECT * FROM SICAECatalogoDiasFestivos WHERE Mes = " & M & " AND " & _
                                                        "Dia = " & D
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       EsDiaFestivo = "S"
    Else
       EsDiaFestivo = "N"
    End If
    D5.Close
End Function
Function DamePeriodo(P As Integer) As String
    '----- Obtengo Descripción del Período de Pago
    Select Case P
           Case Is = 1
                DamePeriodo = "SEMANAL"
           Case Is = 2
                DamePeriodo = "QUINCENAL"
           Case Is = 3
                DamePeriodo = "MENSUAL"
    End Select
End Function
Function DamePeriodoFijosDias(P As Integer) As String
    '----- Obtengo la Cantidad de Días del Período de Pago
    Select Case P
           Case Is = 1
                DamePeriodoFijosDias = 7
           Case Is = 2
                DamePeriodoFijosDias = 15
           Case Is = 3
                DamePeriodoFijosDias = 30
    End Select
End Function
Function DameDiasVencidos(FI As Date, FF As Date) As Integer
    Dim DiasVencidos As Integer
    '----- Calculo Días Vencidos en base a dos fechas
    DiasVencidos = FI - FF
    If DiasVencidos < 0 Then
       DameDiasVencidos = 0
    Else
       DameDiasVencidos = DiasVencidos
    End If
End Function
Function DameProximoVencimiento(S As Integer, B As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Siguiente Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & B & " AND " & _
                                                    "Estatus = 'PE' " & _
                                                    "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameProximoVencimiento = IIf(IsNull(D5!FechaVencimiento), "SIN DATOS", Format(Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4), "dd-mmm-yyyy"))
       ProximoPago = IIf(IsNull(D5!NoPago), 0, D5!NoPago)
       ProximoImporte = IIf(IsNull(D5!PagoFijo), "$0.00", Format(D5!PagoFijo, "$###,##0.00"))
    Else
       DameProximoVencimiento = "SIN DATOS"
       ProximoPago = 0
       ProximoImporte = "$0.00"
    End If
    D5.Close
End Function
Function DameDiasVencimientoPrimero(S As Integer, B As Long, F As String) As Integer
    Dim PV As String
    '----- Obtengo los Días de Vencimiento del Primero Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & B & " " & _
                                                    "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       PV = IIf(IsNull(D5!FechaVencimiento), "N", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
       DameDiasVencimientoPrimero = DameDiasVencidos(CDate(Format(F, "dd/mm/yyyy")), CDate(PV))
    Else
       DameDiasVencimientoPrimero = 0
    End If
    D5.Close
End Function
Function DameInteresPrimero(S As Integer, F As Long) As Double
    '----- Obtengo el Interes del Primer Pago sin Vencer
    Set D6 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & F & " " & _
                                                    "ORDER BY NoPago"
    D6.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D6, "") = False Then
       DameInteresPrimero = IIf(IsNull(D5!Interes), 0, D5!Interes)
    Else
       DameInteresPrimero = 0
    End If
    D6.Close
End Function
Function DameInteresCambiate(S As Integer, F As Long) As Double
    '----- Obtengo el Interes del Siguiente Pago sin Pagar
    Set D2 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & F & " AND " & _
                                                    "Estatus = 'PE' " & _
                                                    "ORDER BY NoPago"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       DameInteresCambiate = IIf(IsNull(D2!Interes), 0, D2!Interes)
    Else
       DameInteresCambiate = 0
    End If
    D2.Close
End Function
Function HayPagosPendientes(S As Integer, B As Long) As String
    '----- Verifico si la Boleta tiene Pagos Pendientes
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                              "Folio = " & B & " AND " & _
                                              "Estatus = 'PE' " & _
                                              "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       HayPagosPendientes = "S"
    Else
       HayPagosPendientes = "N"
    End If
    D5.Close
End Function
Function DameCuantosRegistros(T As String, S As String) As Double
    '----- Obtengo Cuantas dependencias existen de un catálogo específico
    Select Case T
           Case Is = "CLIBOL"
                '----- Clientes en Boletas
                Sql = "SELECT COUNT(NoCliente) AS Cuantos FROM SICAEBoletas WHERE NoCliente = " & Val(S) & " AND " & _
                                                                                 "Estatus <> 'CA' AND " & _
                                                                                 "Estatus <> 'CN' AND " & _
                                                                                 "Estatus <> 'CI' AND " & _
                                                                                 "Estatus <> 'CV'"
           Case Is = "TAPBOL"
                '----- Tipos de Aparatos en Boletas
                Sql = "SELECT COUNT(NoTipoAparato) AS Cuantos FROM SICAEBoletas WHERE NoTipoAparato = " & Val(S) & " AND " & _
                                                                                     "Estatus <> 'CA' AND " & _
                                                                                     "Estatus <> 'CN' AND " & _
                                                                                     "Estatus <> 'CI' AND " & _
                                                                                     "Estatus <> 'CV'"
           Case Is = "CATPRE"
                '----- Categorías de Préstamo
                Sql = "SELECT COUNT(NoCategoria) AS Cuantos FROM SICAEBoletas WHERE NoCategoria = " & Val(S) & " AND " & _
                                                                                   "Estatus <> 'CA' AND " & _
                                                                                   "Estatus <> 'CN' AND " & _
                                                                                   "Estatus <> 'CI' AND " & _
                                                                                   "Estatus <> 'CV'"
           Case Is = "USUBOL"
                '----- Usuarios en Boletas
                Sql = "SELECT COUNT(NoUsuario) AS Cuantos FROM SICAEBoletas WHERE NoUsuario = " & Val(S) & " AND " & _
                                                                                 "Estatus <> 'CA' AND " & _
                                                                                 "Estatus <> 'CN' AND " & _
                                                                                 "Estatus <> 'CI' AND " & _
                                                                                 "Estatus <> 'CV'"
           Case Is = "AUTBOI"
                '----- Usuarios que Autorizan cambio de Interes en Boletas
                Sql = "SELECT COUNT(NoAutorizoInteres) AS Cuantos FROM SICAEBoletas WHERE NoAutorizoInteres = " & Val(S) & " AND " & _
                                                                                         "Estatus <> 'CA' AND " & _
                                                                                         "Estatus <> 'CN' AND " & _
                                                                                         "Estatus <> 'CI' AND " & _
                                                                                         "Estatus <> 'CV'"
           Case Is = "AUTBOC"
                '----- Usuarios que Autorizan cancelaciones de Boletas
                Sql = "SELECT COUNT(NoAutorizoCancelar) AS Cuantos FROM SICAEBoletas WHERE NoAutorizoCancelar = " & Val(S) & " AND " & _
                                                                                          "Estatus <> 'CA' AND " & _
                                                                                          "Estatus <> 'CN' AND " & _
                                                                                          "Estatus <> 'CI' AND " & _
                                                                                          "Estatus <> 'CV'"
           Case Is = "USUMOV"
                '----- Usuarios en Movimientos de Cajas
                Sql = "SELECT COUNT(NoUsuario) AS Cuantos FROM SICAEMovimientosCaja WHERE NoUsuario = " & Val(S) & " AND " & _
                                                                                         "Estatus = 'A'"
           Case Is = "MOVCAN"
                '----- Cancelación en Movimientos de Cajas
                Sql = "SELECT COUNT(NoUsuarioCancelacion) AS Cuantos FROM SICAEMovimientosCaja WHERE NoUsuarioCancelacion = " & Val(S) & " AND " & _
                                                                                                    "Estatus = 'A'"
           Case Is = "AUTACU"
                '----- Usuarios que Autorizan Cambios de Pagos Acumulados
                Sql = "SELECT COUNT(NoUsuarioCambio) AS Cuantos FROM SICAEPagosAcumulados WHERE NoUsuarioCambio = " & Val(S) & " AND " & _
                                                                                               "Estatus = 'A'"
           Case Is = "HICACU"
                '----- Usuarios que Hicieron Pagos Acumulados
                Sql = "SELECT COUNT(NoUsuario) AS Cuantos FROM SICAEPagosAcumulados WHERE NoUsuario = " & Val(S) & " AND " & _
                                                                                         "Estatus = 'A'"
           Case Is = "VENJOY"
                '----- Vendedores en Notas de Remisión
                Sql = "SELECT COUNT(NoVendedor) AS Cuantos FROM SICAEVentasJoyeriaGeneral WHERE NoUsuario = " & Val(S) & " AND " & _
                                                                                               "Estatus = 'A'"
           Case Is = "VENJOY"
                '----- Vendedores en Notas de Remisión
                Sql = "SELECT COUNT(NoVendedor) AS Cuantos FROM SICAEVentasJoyeriaGeneral WHERE NoUsuario = " & Val(S) & " AND " & _
                                                                                               "Estatus = 'A'"
           Case Is = "VTAJOY"
                '----- Usuario que Vendieron Joyería
                Sql = "SELECT COUNT(NoUsuario) AS Cuantos FROM SICAEVentasJoyeriaGeneral WHERE NoUsuario = " & Val(S) & " AND " & _
                                                                                              "Estatus = 'A'"
           Case Is = "CATJOY"
                '----- Categorias de Joyería
                Sql = "SELECT COUNT(NoCategoriaJoyeria) AS Cuantos FROM SICAECotizacionJoyeria WHERE NoCategoriaJoyeria = " & Val(S)
           Case Is = "CLAJOY"
                '----- Clasificaciones de Joyería
                Sql = "SELECT COUNT(NoClasificacion) AS Cuantos FROM SICAECotizacionJoyeria WHERE NoClasificacion = " & Val(S)
           Case Is = "PROBOL"
                '----- Promociones en Boletas
                Sql = "SELECT COUNT(NoPromocion) AS Cuantos FROM SICAEBoletas WHERE NoPromocion = " & Val(S) & " AND " & _
                                                                                   "Estatus <> 'CA' AND " & _
                                                                                   "Estatus <> 'CN' AND " & _
                                                                                   "Estatus <> 'CI' AND " & _
                                                                                   "Estatus <> 'CV'"
           Case Is = "CONGEN"
                '----- Conceptos de Flujo de Caja en Gastos Generales
                Sql = "SELECT COUNT(NoConcepto) AS Cuantos FROM SICAEGastosGenerales WHERE NoConcepto = " & Val(S)
           Case Is = "CONENT"
                '----- Conceptos de Flujo de Caja en Entradas a Caja
                Sql = "SELECT COUNT(NoConcepto) AS Cuantos FROM SICAEGastosEntradasCaja WHERE NoConcepto = " & Val(S)
           Case Is = "CONSAL"
                '----- Conceptos de Flujo de Caja en Salidas de Caja
                Sql = "SELECT COUNT(NoConcepto) AS Cuantos FROM SICAEGastosSalidasCaja WHERE NoConcepto = " & Val(S)
           Case Is = "TIPPLA"
                '----- Oro y Plata
                Sql = "SELECT COUNT(NoTipo) AS Cuantos FROM SICAEOroPlataDetalle WHERE NoTipo = " & Val(S)
           Case Is = "NUMSER"
                '----- Números de Servicios
                Sql = "SELECT COUNT(NoServicio) AS Cuantos FROM SICAEPagosServicios WHERE NoServicio = " & Val(S)
           Case Is = "CLAPRO"
                '----- Clasificaciones en Productos
                Sql = "SELECT COUNT(NoCodigo) AS Cuantos FROM SICAECatalogoProductos WHERE NoClasificacion = " & Val(S)
           Case Is = "SUBPRO"
                '----- Sub Clasificaciones en Productos
                Sql = "SELECT COUNT(NoCodigo) AS Cuantos FROM SICAECatalogoProductos WHERE NoSubClasificacion = " & Val(S)
           Case Is = "PROPRO"
                '----- Proveedores en Productos
                Sql = "SELECT COUNT(NoCodigo) AS Cuantos FROM SICAECatalogoProductos WHERE NoProveedor = " & Val(S)
           Case Is = "UNMPRO"
                '----- Unidades de Medida en Productos
                Sql = "SELECT COUNT(NoCodigo) AS Cuantos FROM SICAECatalogoProductos WHERE UnidadMedida = " & Val(S)
           Case Is = "VENELE"
                '----- Ventas de Electrónicos
                Sql = "SELECT COUNT(No) AS Cuantos FROM SICAE WHERE "
    End Select
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCuantosRegistros = IIf(IsNull(D5!Cuantos), 0, D5!Cuantos)
    Else
       DameCuantosRegistros = 0
    End If
    D5.Close
End Function
Function HayPagosVencidosFijos(S As Integer, F As Long, Fec As String) As String
    Dim VFolio As Long
    '----- Verifico si la Boleta tiene Pagos Vencidos en Pagos
    Sql = "SELECT Count(Folio) AS VFolio FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                                   "Folio = " & F & " AND " & _
                                                                   "FechaVencimiento < '" & Fec & "' AND " & _
                                                                   "Estatus = 'PE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    VFolio = 0
    If Datavacio(D5, "") = False Then
       VFolio = IIf(IsNull(D5!VFolio), 0, D5!VFolio)
    End If
    If VFolio <> 0 Then
       HayPagosVencidosFijos = "S"
    Else
       HayPagosVencidosFijos = "N"
    End If
    D5.Close
End Function
Function EsBoletaSinPagosFijos(S As Integer, F As Long) As String
    Dim VPagos As Integer
    '----- Verifico si la Boleta NO tiene ningún Pago
    Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.Pagos, COUNT(SICAEPagosFijos.NoPago) AS VPagos, SICAEPagosFijos.Estatus FROM SICAEBoletas " & _
          "INNER JOIN SICAEPagosFijos ON SICAEBoletas.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                        "SICAEBoletas.Folio = SICAEPagosFijos.Folio " & _
          "GROUP BY SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.Pagos, SICAEPagosFijos.Estatus " & _
          "HAVING SICAEBoletas.NoSucursal = " & S & " AND " & _
                 "SICAEBoletas.Folio = " & F & " AND " & _
                 "SICAEPagosFijos.Estatus = 'PE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VPagos = IIf(IsNull(D5!Pagos), 0, D5!Pagos) - IIf(IsNull(D5!VPagos), 0, D5!VPagos)
       If VPagos = 0 Then
          EsBoletaSinPagosFijos = "S"
       Else
          EsBoletaSinPagosFijos = "N"
       End If
    Else
       EsBoletaSinPagosFijos = "N"
    End If
    D5.Close
End Function
Function EsBoletaSinRefrendos(S As Integer, F As Long) As String
    Dim VPagos As Integer
    '----- Verifico si la Boleta NO tiene ningún Refrendo
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                     "Folio = " & F & " AND " & _
                                                     "Estatus = 'RE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       EsBoletaSinRefrendos = "N"
    Else
       EsBoletaSinRefrendos = "S"
    End If
    D5.Close
End Function
Function EsCandidatoReestructuracion(S As Integer, F As Long) As String
    Dim SPAGOS As Integer
    Dim SCuantos As Double
    SPAGOS = 0: SCuantos = 0
    '----- Verifico si la Boleta es Candidata a Reestructuración de Préstamo
    Sql = "SELECT SICAEPagosFijos.NoSucursal, SICAEPagosFijos.Folio, COUNT(SICAEPagosFijos.NoPago) AS Cuantos, SICAEBoletas.Pagos, SICAEPagosFijos.Estatus, SICAEBoletas.Estatus AS EstatusBoleta FROM SICAEPagosFijos " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosFijos.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosFijos.Folio = SICAEBoletas.Folio " & _
          "GROUP BY SICAEPagosFijos.NoSucursal, SICAEPagosFijos.Folio, SICAEBoletas.Pagos, SICAEPagosFijos.Estatus, SICAEBoletas.Estatus " & _
          "HAVING SICAEPagosFijos.Estatus IN ('PT','AC') AND " & _
                 "SICAEPagosFijos.NoSucursal = " & S & " AND " & _
                 "SICAEPagosFijos.Folio = " & F & " AND " & _
                 "SICAEBoletas.Estatus = 'PE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       SPAGOS = IIf(IsNull(D5!Pagos), 0, D5!Pagos)
       SCuantos = IIf(IsNull(D5!Cuantos), 0, D5!Cuantos)
       If (SPAGOS - SCuantos) <= (SPAGOS / 2) Then
          EsCandidatoReestructuracion = "S"
       Else
          EsCandidatoReestructuracion = "N"
       End If
    Else
       EsCandidatoReestructuracion = "N"
    End If
    D5.Close
End Function
Function DameFechaVencimiento(F As Date, P As Integer, VP As Integer, VF As String) As Date
    '----- Calculo Fecha de Vencimiento
    DameFechaVencimiento = F + (VP * P)
    '----- Verifico si Fecha es Domingo
VuelvoVerificar:
    If Weekday(DameFechaVencimiento) = 1 Then
       DameFechaVencimiento = DameFechaVencimiento + 1
    End If
    '----- Verifico Días Festivos
    If VF = "SI" Then
       If EsDiaFestivo(Day(DameFechaVencimiento), Month(DameFechaVencimiento)) = "S" Then
          DameFechaVencimiento = DameFechaVencimiento + 1
          GoTo VuelvoVerificar
       End If
    End If
End Function
Function DameCapitalAPrestar(S As Integer, F As Long) As Double
    DameCapitalAPrestar = 0
    '----- Verifico si la Boleta es Candidata a Reestructuración de Préstamo
    Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.Prestamo, SUM(SICAEPagosFijos.Capital) AS SCapital, SICAEPagosFijos.Estatus FROM SICAEBoletas " & _
          "INNER JOIN SICAEPagosFijos ON SICAEBoletas.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                        "SICAEBoletas.Folio = SICAEPagosFijos.Folio " & _
          "GROUP BY SICAEBoletas.NoSucursal, SICAEBoletas.Folio, SICAEBoletas.Prestamo, SICAEPagosFijos.Estatus " & _
          "HAVING SICAEBoletas.NoSucursal = " & S & " AND " & _
                 "SICAEBoletas.Folio = " & F & " AND " & _
                 "SICAEPagosFijos.Estatus IN ('PT','AC')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- Acumulo Capital
             DameCapitalAPrestar = DameCapitalAPrestar + IIf(IsNull(D5!SCapital), 0, D5!SCapital)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Redondeo Capital a Prestar
    DameCapitalAPrestar = Round(DameCapitalAPrestar, 0)
    D5.Close
End Function
Function DameFechaVencimientoAnterior(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Ultimo Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & F & " AND " & _
                                                    "Estatus = 'PT' " & _
                                                    "ORDER BY FechaVencimiento DESC"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoAnterior = IIf(IsNull(D5!FechaVencimiento), "N", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
       InteresGLOBAL = IIf(IsNull(D5!Interes), 0, D5!Interes)
    Else
       DameFechaVencimientoAnterior = "N"
       InteresGLOBAL = 0
    End If
    D5.Close
End Function
Function DameFechaVencimientoAdjudicacionFijos(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Pago más Vencido PAGOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & F & " AND " & _
                                                    "Estatus = 'PE' " & _
                                                    "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoAdjudicacionFijos = IIf(IsNull(D5!FechaVencimiento), "", D5!FechaVencimiento)
    Else
       DameFechaVencimientoAdjudicacionFijos = ""
    End If
    D5.Close
End Function
Function DameFechaVencimientoAdjudicacionTradicional(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Ultimo Refrendo TRADICIONAL
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                            "Folio = " & F & " AND " & _
                                                            "Estatus = 'PE' " & _
                                                            "ORDER BY Refrendo"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoAdjudicacionTradicional = IIf(IsNull(D5!FechaVencimiento), "", D5!FechaVencimiento)
    Else
       DameFechaVencimientoAdjudicacionTradicional = ""
    End If
    D5.Close
End Function
Function DameInteresProximoVencimiento(S As Integer, B As Long) As Double
    '----- Obtengo el Interes del Siguiente Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & B & " AND " & _
                                                    "Estatus = 'PE' " & _
                                                    "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameInteresProximoVencimiento = IIf(IsNull(D5!Interes), 0, D5!Interes)
    Else
       DameInteresProximoVencimiento = 0
    End If
    D5.Close
End Function
Function DameInteresProporcional(S As Integer, F As Long, VP As Integer) As Double
    Dim VFechaVencimientoANTERIOR As String
    '----- Obtengo Vencimiento Anterior
    VFechaVencimientoANTERIOR = DameFechaVencimientoAnterior(S, F)
    '----- Calculo Dias entre hoy y Fecha de Vencimiento
    If VFechaVencimientoANTERIOR <> "N" Then
       DiasGLOBAL = CDate(Format(FechaSISTEMA, "dd/mm/yyyy")) - CDate(VFechaVencimientoANTERIOR)
    End If
    '----- Obtengo Interes del Próximo Vencimiento
    InteresGLOBAL = DameInteresProximoVencimiento(S, F)
    '----- Calculo Interes Proporcional
    If DiasGLOBAL > 0 Then
       DameInteresProporcional = Round(Val(Format((InteresGLOBAL / VP) * DiasGLOBAL, "000000000000.00")), 0)
    Else
       DameInteresProporcional = 0
    End If
End Function
Function ExisteReporte(S As Integer, F As Long) As String
    '----- Verifico si la Boleta esta Reportada
    Sql = "SELECT * FROM SICAEBoletasReportadas WHERE NoSucursal = " & S & " AND " & _
                                                     "Folio = " & F & " AND " & _
                                                     "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExisteReporte = "S"
    Else
       ExisteReporte = "N"
    End If
    D5.Close
End Function
Function ExisteReportePagado(S As Integer, F As Long) As String
    '----- Verifico si la Boleta esta Reportada
    Sql = "SELECT * FROM SICAEBoletasReportadas WHERE NoSucursal = " & S & " AND " & _
                                                     "Folio = " & F & " AND " & _
                                                     "Estatus = 'A' AND " & _
                                                     "Pagado = 'S'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExisteReportePagado = "S"
    Else
       ExisteReportePagado = "N"
    End If
    D5.Close
End Function
Function DamePerfilUsuario(NU As Integer) As String
    '----- Obtengo el Perfil del Usuario
    Select Case NU
           Case Is = 1
                DamePerfilUsuario = "Caja"
           Case Is = 2
                DamePerfilUsuario = "Caja General"
           Case Is = 3
                DamePerfilUsuario = "Archivo"
           Case Is = 4
                DamePerfilUsuario = "Gerente"
           Case Is = 5
                DamePerfilUsuario = "Auditoría"
           Case Is = 6
                DamePerfilUsuario = "Adjudicación"
           Case Is = 7
                DamePerfilUsuario = "Contabilidad"
           Case Is = 8
                DamePerfilUsuario = "Manual"
           Case Is = 9
                DamePerfilUsuario = "Joyería"
           Case Is = 10
                DamePerfilUsuario = "Electrónicos"
           Case Is = 11
                DamePerfilUsuario = "Administrador"
    End Select
End Function
Function DameNumeroFolioSiguientePlazo(S As Integer) As Long
    '----- Obtengo Número de Folio de Plazo Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioPlazo) AS Ultimo FROM SICAEBoletasPlazos WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguientePlazo = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguientePlazo = 1
    End If
    D5.Close
End Function
Function ExistePlazo(S As Integer, F As Long) As String
    '----- Verifico si la Boleta tiene Plazo
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioBoleta = " & F & " AND " & _
                                                 "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExistePlazo = "S"
    Else
       ExistePlazo = "N"
    End If
    D5.Close
End Function
Function ExisteFolioPlazo(S As Integer, F As Long) As String
    '----- Verifico si la Boleta tiene Folio de Plazo
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioPlazo = " & F & " AND " & _
                                                 "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExisteFolioPlazo = "S"
    Else
       ExisteFolioPlazo = "N"
    End If
    D5.Close
End Function
Function DameBoletaDePlazo(S As Integer, F As Long) As Long
    '----- Obtengo Número de la Boleta que tiene el Folio del Plazo
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioPlazo = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameBoletaDePlazo = IIf(IsNull(D5!FolioBoleta), 0, D5!FolioBoleta)
    Else
       DameBoletaDePlazo = 0
    End If
    D5.Close
End Function
Function DameUsuarioDePlazo(S As Integer, F As Long) As Integer
    '----- Obtengo Usuario que tiene el Folio del Plazo
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioPlazo = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameUsuarioDePlazo = IIf(IsNull(D5!NoUsuario), 0, D5!NoUsuario)
    Else
       DameUsuarioDePlazo = 0
    End If
    D5.Close
End Function
Function DameFechaVencimientoDePlazo(S As Integer, F As Long) As String
    '----- Obtengo Fecha de Vencimiento del Plazo
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioPlazo = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoDePlazo = IIf(IsNull(D5!FechaPlazo), "", Mid(D5!FechaPlazo, 7, 2) + "/" + Mid(D5!FechaPlazo, 5, 2) + "/" + Mid(D5!FechaPlazo, 1, 4))
    Else
       DameFechaVencimientoDePlazo = ""
    End If
    D5.Close
End Function
Function DameUsuario(U As Integer) As String
    '----- Obtengo Usuario
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE NoUsuario = " & U
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameUsuario = IIf(IsNull(D5!Usuario), "", D5!Usuario)
    Else
       DameUsuario = ""
    End If
    D5.Close
End Function
Function DameNombreUsuario(U As Integer) As String
    '----- Obtengo Usuario
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE NoUsuario = " & U
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreUsuario = IIf(IsNull(D5!NombreUsuario), "", Trim(D5!NombreUsuario))
    Else
       DameNombreUsuario = ""
    End If
    D5.Close
End Function
Function DameDescripcionTipoAparato(T As Integer) As String
    '----- Obtengo Descripción del Tipo de Aparato
    Sql = "SELECT * FROM SICAECatalogoTiposAparatos WHERE NoTipoAparato = " & T
    Set D2 = New ADODB.Recordset
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       DameDescripcionTipoAparato = IIf(IsNull(D2!NombreTipoAparato), "", Trim(D2!NombreTipoAparato))
    Else
       DameDescripcionTipoAparato = ""
    End If
    D2.Close
End Function
Function DameNumeroTipoAparato(T As String) As Integer
    '----- Obtengo Número del Tipo de Aparato
    Sql = "SELECT * FROM SICAECatalogoTiposAparatos WHERE NombreTipoAparato = '" & T & "'"
    Set D2 = New ADODB.Recordset
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       DameNumeroTipoAparato = IIf(IsNull(D2!NoTipoAparato), 0, D2!NoTipoAparato)
    Else
       DameNumeroTipoAparato = 0
    End If
    D2.Close
End Function
Function DameNombreCategoria(C As Integer) As String
    '----- Obtengo Nombre de Categoría de Préstamo
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo WHERE NoCategoria = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreCategoria = IIf(IsNull(D5!NombreCategoria), "", D5!NombreCategoria)
    Else
       DameNombreCategoria = ""
    End If
    D5.Close
End Function
Function DameNumeroCategoria(C As String) As Integer
    '----- Obtengo Número de Categoría de Préstamo
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo WHERE NombreCategoria = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroCategoria = IIf(IsNull(D5!NoCategoria), 0, D5!NoCategoria)
    Else
       DameNumeroCategoria = 0
    End If
    D5.Close
End Function
Function DameDescripcionBoleta(S As Integer, F As Long) As String
    Dim FCategoria As Integer
    Dim FDescripcion As String
    FDescripcion = ""
    '----- Obtengo Descripción de la Boleta
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       FCategoria = IIf(IsNull(D5!NoCategoria), 0, D5!NoCategoria)
       Select Case FCategoria
              Case Is = 1
                   '----- ORO
                   If D5!Valor01 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor01, "##0.00"), 6) + " Grms 8K: " + Trim(D5!Descripcion01) + Salto
                   End If
                   If D5!Valor02 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor02, "##0.00"), 6) + " Grms 10K: " + Trim(D5!Descripcion02) + Salto
                   End If
                   If D5!Valor03 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor03, "##0.00"), 6) + " Grms 14K: " + Trim(D5!Descripcion03) + Salto
                   End If
                   If D5!Valor04 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor04, "##0.00"), 6) + " Grms 18K: " + Trim(D5!Descripcion04) + Salto
                   End If
                   If D5!Valor05 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor05, "##0.00"), 6) + " Grms 21K: " + Trim(D5!Descripcion05) + Salto
                   End If
                   If D5!Valor06 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor06, "##0.00"), 6) + " Grms de Oro Fino: " + Trim(D5!Descripcion06) + Salto
                   End If
                   If D5!Valor07 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor07, "##0.00"), 6) + " Grms de Medalla: " + Trim(D5!Descripcion07) + Salto
                   End If
                   If Trim(D5!Descripcion08) <> "*" Then
                      If Len(Trim(D5!Descripcion08)) <> 0 Then
                         FDescripcion = FDescripcion + "Descripción Adicional:" + Salto + Trim(D5!Descripcion08) + Salto
                      End If
                   End If
                   If D5!Valor08 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor08, "##0"), 6) + " Moneda 2 Pesos" + Salto
                   End If
                   If D5!Valor09 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor09, "##0"), 6) + " Moneda 2.5 Pesos" + Salto
                   End If
                   If D5!Valor10 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor10, "##0"), 6) + " Moneda 5 Pesos" + Salto
                   End If
                   If D5!Valor11 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor11, "##0"), 6) + " Mondea 10 Pesos" + Salto
                   End If
                   If D5!Valor12 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor12, "##0"), 6) + " Moneda 20 Pesos" + Salto
                   End If
                   If D5!Valor13 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor13, "##0"), 6) + " Moneda 50 Pesos"
                   End If
                   
              Case Is = 2
                   '----- BRILLANTES
                   If D5!Valor01 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor01, "##0.00"), 6) + " Grms 10K: " + Trim(D5!Descripcion01) + Salto
                   End If
                   If D5!Valor02 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor02, "##0.00"), 6) + " Grms 14K: " + Trim(D5!Descripcion02) + Salto
                   End If
                   If D5!Valor03 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor03, "##0.00"), 6) + " Grms 18K: " + Trim(D5!Descripcion03) + Salto
                   End If
                   If D5!Valor04 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor04, "##0.00"), 6) + " Grms Plata Paladio: " + Trim(D5!Descripcion04) + Salto
                   End If
                   If D5!Valor05 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor05, "##0.00"), 6) + " Grms Platino: " + Trim(D5!Descripcion05) + Salto
                   End If
                   If D5!Valor06 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor06, "##0.00"), 6) + " Quilates: " + Trim(D5!Descripcion06) + Salto
                   End If
                   If Len(Trim(D5!Descripcion08)) <> 0 Then
                      FDescripcion = FDescripcion + "Descripción Adicional:" + Salto + Trim(D5!Descripcion08)
                   End If
                   
              Case Is = 3
                   '----- RELOJES FINOS
                   If D5!Valor01 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor01, "##0.00"), 6) + " En Oro" + Salto
                   End If
                   If D5!Valor02 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor02, "##0.00"), 6) + " En Acero Oro" + Salto
                   End If
                   If D5!Valor03 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor03, "##0.00"), 6) + " En Acero" + Salto
                   End If
                   If D5!Valor04 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor04, "##0.00"), 6) + " En Piel" + Salto
                   End If
                   If D5!Valor05 <> 0 Then
                      FDescripcion = FDescripcion + AjustaDer(Format(D5!Valor05, "##0.00"), 6) + " Otros " + Salto
                   End If
                   If Len(Trim(D5!Descripcion08)) <> 0 Then
                      FDescripcion = FDescripcion + "DESCRIPCION:" + Salto + Trim(D5!Descripcion08)
                   End If
                   
              Case Is = 4
                   '----- AUTOS / MOTOS
                   If Len(Trim(D5!Descripcion01)) <> 0 Then
                      FDescripcion = FDescripcion + "Marca  :" + Trim(D5!Descripcion01) + Salto
                   End If
                   If Len(Trim(D5!Descripcion02)) <> 0 Then
                      FDescripcion = FDescripcion + "Tipo   :" + Trim(D5!Descripcion02) + Salto
                   End If
                   If Len(Trim(D5!Descripcion03)) <> 0 Then
                      FDescripcion = FDescripcion + "Modelo :" + Trim(D5!Descripcion03) + Salto
                   End If
                   If Len(Trim(D5!Descripcion04)) <> 0 Then
                      FDescripcion = FDescripcion + "Placas :" + Trim(D5!Descripcion04) + Salto
                   End If
                   If Len(Trim(D5!Descripcion05)) <> 0 Then
                      FDescripcion = FDescripcion + "# Serie:" + Trim(D5!Descripcion05) + Salto
                   End If
                   If Len(Trim(D5!Descripcion06)) <> 0 Then
                      FDescripcion = FDescripcion + "Color  :" + Trim(D5!Descripcion06) + Salto
                   End If
                   If Len(Trim(D5!Descripcion08)) <> 0 Then
                      FDescripcion = FDescripcion + "Observación:" + Salto + Trim(D5!Descripcion08)
                   End If
                   
              Case Is = 5
                   '----- APARATOS ELECTRONICOS
                   FDescripcion = FDescripcion + "Tipo de Aparato: " + DameDescripcionTipoAparato(D5!NoTipoAparato) + Salto
                   If Len(Trim(D5!Descripcion01)) <> 0 Then
                      FDescripcion = FDescripcion + "Marca  :" + Trim(D5!Descripcion01) + Salto
                   End If
                   If Len(Trim(D5!Descripcion02)) <> 0 Then
                      FDescripcion = FDescripcion + "Modelo :" + Trim(D5!Descripcion02) + Salto
                   End If
                   If Len(Trim(D5!Descripcion03)) <> 0 Then
                      FDescripcion = FDescripcion + "# Serie:" + Trim(D5!Descripcion03) + Salto
                   End If
                   If Len(Trim(D5!Descripcion04)) <> 0 Then
                      FDescripcion = FDescripcion + "Año    :" + Trim(D5!Descripcion04) + Salto
                   End If
                   If Len(Trim(D5!Descripcion08)) <> 0 Then
                      FDescripcion = FDescripcion + "Características:" + Salto + Trim(D5!Descripcion08)
                   End If
                   
              Case Is = 6
                   '----- VARIOS
                   If Len(Trim(D5!Descripcion08)) <> 0 Then
                      FDescripcion = FDescripcion + Trim(D5!Descripcion08)
                   End If
                   
              Case Is = 7
                   '----- PLATA
                   If D5!Valor01 <> 0 Then
                      FDescripcion = FDescripcion + Format(D5!Valor01, "##0.00") + " Grms Ley 500: " + Trim(D5!Descripcion01) + " Monedas L500: " + Format(D5!Valor07, "#,##0")
                   End If
                   If D5!Valor02 <> 0 Then
                      FDescripcion = FDescripcion + Format(D5!Valor02, "##0.00") + " Grms Ley 720: " + Trim(D5!Descripcion02) + " Monedas L720: " + Format(D5!Valor08, "#,##0")
                   End If
                   If D5!Valor03 <> 0 Then
                      FDescripcion = FDescripcion + Format(D5!Valor03, "##0.00") + " Grms Ley 900: " + Trim(D5!Descripcion03) + " Monedas L900: " + Format(D5!Valor09, "#,##0")
                   End If
                   If D5!Valor04 <> 0 Then
                      FDescripcion = FDescripcion + Format(D5!Valor04, "##0.00") + " Grms Ley 925: " + Trim(D5!Descripcion04) + " Monedas L925: " + Format(D5!Valor10, "#,##0")
                   End If
                   If D5!Valor05 <> 0 Then
                      FDescripcion = FDescripcion + Format(D5!Valor05, "##0.00") + " Grms Ley 999: " + Trim(D5!Descripcion05) + " Monedas L999: " + Format(D5!Valor11, "#,##0")
                   End If
                   If D5!Valor06 <> 0 Then
                      FDescripcion = FDescripcion + Format(D5!Valor06, "##0.00") + " Grms de Joyería 925: " + Trim(D5!Descripcion06) + " "
                   End If
                   If Trim(D5!Descripcion08) <> "*" Then
                      If Len(Trim(D5!Descripcion08)) <> 0 Then
                         FDescripcion = FDescripcion + "Descripción Adicional: " + Trim(D5!Descripcion08) + " "
                      End If
                   End If
              
              Case Else
                   FDescripcion = ""
       End Select
       DameDescripcionBoleta = FDescripcion
    Else
       DameDescripcionBoleta = ""
    End If
    D5.Close
End Function
Function DameFechaPlazo(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Plazo en caso de tenerla
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioBoleta = " & F & " AND " & _
                                                 "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaPlazo = IIf(IsNull(D5!FechaPlazo), "N", Format(Mid(D5!FechaPlazo, 7, 2) + "/" + Mid(D5!FechaPlazo, 5, 2) + "/" + Mid(D5!FechaPlazo, 1, 4), "dd/mm/yyyy"))
    Else
       DameFechaPlazo = "N"
    End If
    D5.Close
End Function
Function DameFolioPlazo(S As Integer, F As Long) As String
    '----- Obtengo el Folio del Plazo en caso de tenerla
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioBoleta = " & F & " AND " & _
                                                 "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioPlazo = IIf(IsNull(D5!FolioPlazo), "NO TIENE", D5!FolioPlazo)
    Else
       DameFolioPlazo = "NO TIENE"
    End If
    D5.Close
End Function
Function DameCuantosPlazos(S As Integer, F As Long) As Integer
    '----- Obtengo Cuantos Plazos tiene una Boleta
    Sql = "SELECT Count(FolioBoleta) AS Cuantas FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                                             "FolioBoleta = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCuantosPlazos = IIf(IsNull(D5!Cuantas), 0, D5!Cuantas)
    Else
       DameCuantosPlazos = 0
    End If
    D5.Close
End Function
Function DameSiguienteFolioAdjudicacion(S As Integer, A As Integer, F As String) As Long
    '----- Obtengo Número de Folio de Adjudicación en caso de existir fecha
    Set D5 = New ADODB.Recordset
    Sql = "SELECT FolioAdjudicacion FROM SICAEFoliosAdjudicacion WHERE NoSucursal = " & S & " AND " & _
                                                                      "Anio = " & A & " AND " & _
                                                                      "FechaAdjudicacion = '" & F & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSiguienteFolioAdjudicacion = IIf(IsNull(D5!FolioAdjudicacion), 0, D5!FolioAdjudicacion)
    Else
       '----- Obtengo Folio de Adjudicación siguiente si no existe la fecha
       Set D5 = New ADODB.Recordset
       Sql = "SELECT Max(FolioAdjudicacion) AS Ultimo FROM SICAEFoliosAdjudicacion WHERE NoSucursal = " & S & " AND " & _
                                                                                        "Anio = " & A
       D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D5, "") = False Then
          DameSiguienteFolioAdjudicacion = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
       Else
          DameSiguienteFolioAdjudicacion = 1
       End If
    End If
    D5.Close
End Function
Function DameFolioAdjudicacion(S As Integer, A As Integer, F As String) As Long
    '----- Obtengo Número de Folio de Adjudicación de una Fecha Determinada
    Set D5 = New ADODB.Recordset
    Sql = "SELECT FolioAdjudicacion FROM SICAEFoliosAdjudicacion WHERE NoSucursal = " & S & " AND " & _
                                                                      "Anio = " & A & " AND " & _
                                                                      "FechaAdjudicacion = '" & F & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioAdjudicacion = IIf(IsNull(D5!FolioAdjudicacion), 0, D5!FolioAdjudicacion)
    Else
       DameFolioAdjudicacion = 0
    End If
    D5.Close
End Function
Function DameEstatusBoleta(E As String) As String
    '----- Obtengo el Estatus de la Boleta
    Select Case E
           Case Is = "PE"
                DameEstatusBoleta = "BOLETA VIGENTE"
           Case Is = "FI"
                DameEstatusBoleta = "BOLETA LIQUIDADA NORMALMENTE"
           Case Is = "FR"
                DameEstatusBoleta = "BOLETA LIQUIDADA POR REESTRUCTURA DE PRESTAMO"
           Case Is = "FA"
                DameEstatusBoleta = "BOLETA LIQUIDADA TOTALMENTE"
           Case Is = "FC"
                DameEstatusBoleta = "BOLETA LIQUIDADA POR CAMBIATE A TRADICIONAL"
           Case Is = "FE"
                DameEstatusBoleta = "BOLETA LIQUIDADA POR ADJUDICACION"
           Case Is = "AC"
                DameEstatusBoleta = "BOLETA LIQUIDADA POR ABONO A CAPITAL"
           Case Is = "CF"
                DameEstatusBoleta = "BOLETA LIQUIDADA POR CAMBIO A PAGOS"
           Case Is = "RE"
                DameEstatusBoleta = "BOLETA REFRENDADA"
           Case Is = "LI"
                DameEstatusBoleta = "BOLETA LIQUIDADA NORMALMENTE"
           Case Is = "AC"
                DameEstatusBoleta = "BOLETA LIQUIDADA POR ABONO A CAPITAL"
           Case Is = "CF"
                DameEstatusBoleta = "BOLETA LIQUIDADA POR CAMBIATE A PAGOS"
           Case Is = "EN"
                DameEstatusBoleta = "BOLETA ADJUDICADA"
           Case Is = "CA"
                DameEstatusBoleta = "BOLETA CANCELADA"
           Case Is = "CN"
                DameEstatusBoleta = "BOLETA CANCELADA POR ASIGNACION DE NUEVO FOLIO"
           Case Is = "CI"
                DameEstatusBoleta = "BOLETA CANCELADA POR INCREMENTO DE FOLIO"
           Case Is = "CV"
                DameEstatusBoleta = "BOLETA CANCELADA VIRTUALMENTE"
    End Select
End Function
Sub VerificaRegistroSistema(S As Integer)
    Dim VPrimerCodigo As String
    Dim VSegundoCodigo As String
    Dim VTercerCodigo As String
    Dim VRegistroREAL As String
    Dim VRegistroDLL As String
    Dim VRegistroSISTEMA As String
    Dim VNumeroSerie As String
    Dim VRegistroPASO As String
    Dim VRegistroFECHA As String
    Dim VFechaRegistro As String
    Dim VVFecha As String
    Dim V1 As String
    Dim V2 As String
    Dim V3 As String
    '----- Verifico el Registro del Sistema
    VNumeroSerie = DriveSerialNumber("C:\")
    VPrimerCodigo = PrimerCodigo(VNumeroSerie)
    VSegundoCodigo = SegundoCodigo(VNumeroSerie)
    VTercerCodigo = TercerCodigo(S)
    VRegistroSISTEMA = VPrimerCodigo + VSegundoCodigo + VTercerCodigo
    '----- Obtengo Registro Almacenado en DLL
    VRegistroDLL = DameNumeroRegistro()
    '----- Obtengo Primer serie de números
    V1 = Mid(VRegistroDLL, 1, 1) + _
         Mid(VRegistroDLL, 7, 1) + _
         Mid(VRegistroDLL, 13, 1) + _
         Mid(VRegistroDLL, 19, 1) + _
         Mid(VRegistroDLL, 23, 1)
    '----- Obtengo Segunda serie de números
    V2 = Mid(VRegistroDLL, 3, 1) + _
         Mid(VRegistroDLL, 9, 1) + _
         Mid(VRegistroDLL, 15, 1) + _
         Mid(VRegistroDLL, 21, 1) + _
         Mid(VRegistroDLL, 24, 1)
    '----- Obtengo Tercer serie de números
    V3 = Mid(VRegistroDLL, 4, 1) + _
         Mid(VRegistroDLL, 10, 1) + _
         Mid(VRegistroDLL, 16, 1)
    '----- Obtengo Registro DLL de Paso
    VRegistroPASO = V1 + V2 + V3
    '----- Valido que no se haya tecleado la Licencia
    If Vacio(VRegistroDLL) = "S" And Vacio(VRegistroSISTEMA) = "S" Then
       Mensaje "Problemas con la Licencia del Sistema de Casas de Empeño SICAE" & Salto & _
               "Favor de Reiniciar el Sistema."
       Close
       End
    End If
    '----- Obtengo Fecha de Vencimiento en base a la Licencia del DLL
    VFechaRegistro = Mid(VRegistroDLL, 2, 1) + _
                     Mid(VRegistroDLL, 5, 1) + _
                     Mid(VRegistroDLL, 8, 1) + _
                     Mid(VRegistroDLL, 11, 1) + _
                     Mid(VRegistroDLL, 14, 1) + _
                     Mid(VRegistroDLL, 17, 1) + _
                     Mid(VRegistroDLL, 20, 1) + _
                     Mid(VRegistroDLL, 22, 1)
    VRegistroFECHA = DameFechaCodigo(VFechaRegistro)
    VVFecha = Mid(VRegistroFECHA, 7, 2) + "/" + Mid(VRegistroFECHA, 5, 2) + "/" + Mid(VRegistroFECHA, 1, 4)
    FechaVencimientoSISTEMA = VVFecha
    SwAVISO = False
    '----- Mensaje de Licencia por Vencer

    If CDate(VVFecha) < CDate(FechaSISTEMA) Then
       If (CDate(VVFecha) + 10) - CDate(FechaSISTEMA) >= 0 Then
          If (CDate(VVFecha) + 10) - CDate(FechaSISTEMA) = 0 Then
             Mensaje "AVISO IMPORTANTE" & Salto & Salto & _
                     "A su Licencia de Software solo le queda el día de hoy," & Salto & _
                     "a partir de mañana dejará de funcionar." & Salto & Salto & _
                     "Favor de Comunicarse con el Proveedor del Sistema" & Salto & Salto & _
                     "Gracias"
          Else
             Mensaje "AVISO IMPORTANTE" & Salto & Salto & _
                     "La Licencia de su Software está por vencer dentro de " & (CDate(VVFecha) + 10) - CDate(FechaSISTEMA) & " día(s)" & Salto & _
                     "Favor de Comunicarse con el Proveedor del Sistema" & Salto & Salto & _
                     "Gracias"
          End If
          SwAVISO = True
       End If
    End If
    '----- Valido Licencia
    If CDate(VVFecha) + 10 < CDate(FechaSISTEMA) Then
       NumeroRegistroSISTEMA = "NO"
       FechaVencimientoSISTEMA = "SIN FECHA"
    Else
       '----- Valido Número de Registro
       If VRegistroPASO <> VRegistroSISTEMA Then
          NumeroRegistroSISTEMA = "NO"
          FechaVencimientoSISTEMA = "SIN FECHA"
       Else
          NumeroRegistroSISTEMA = "SI"
          MBMenuPrincipal.StatusBar1.Panels(1) = "SERIE:" & VNumeroSerie
          MBMenuPrincipal.StatusBar1.Panels(2) = "LICENCIA:" & VRegistroDLL
       End If
    End If
End Sub
Function CuantasBoletasExisten(S As Integer) As Long
    '----- Obtengo Cuantas Boletas estan Grabadas
    Sql = "SELECT Count(Folio) as Cuantos FROM SICAEBoletas WHERE NoSucursal = " & S
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       CuantasBoletasExisten = IIf(IsNull(D5!Cuantos), 0, D5!Cuantos)
    Else
       CuantasBoletasExisten = 0
    End If
    D5.Close
End Function
Function DameInteresProporcionalCambioPlan(S As Integer, F As Long, DR As Integer) As Double
    Dim F01 As String, F02 As Integer, F03 As Integer, F04 As Integer, F05 As Double
    '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       F01 = IIf(IsNull(D5!FechaBoleta), "", Mid(D5!FechaBoleta, 7, 2) + "/" + Mid(D5!FechaBoleta, 5, 2) + "/" + Mid(D5!FechaBoleta, 1, 4))
       If F01 <> "" Then F02 = CDate(FechaSISTEMA) - (CDate(F01) + DR) Else F02 = 0
       F03 = IIf(IsNull(D5!Periodo), 0, D5!Periodo)
       Select Case F03
              Case Is = 1
                   F04 = 7
              Case Is = 2
                   F04 = 15
              Case Is = 3
                   F04 = 30
       End Select
       F05 = DameInteresPrimero(S, F)
       If F02 <> 0 Then
          DameInteresProporcionalCambioPlan = Round((F05 / F04) * F02, 0)
       Else
          DameInteresProporcionalCambioPlan = 0
       End If
    Else
       DameInteresProporcionalCambioPlan = 0
    End If
    D5.Close
End Function
Function DameInteresProporcionalCambiate(S As Integer, F As Long, P As Integer, DR As Integer) As Double
    Dim F01 As String, F02 As Integer, F03 As Integer, F04 As Integer, F05 As Double
    '----- Obtengo Comisión Proporcional por Cambiate a Tradicional
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D4 = New ADODB.Recordset
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       '----- Determino Período
       F03 = IIf(IsNull(D4!Periodo), 0, D4!Periodo)
       Select Case F03
              Case Is = 1
                   F04 = 7
              Case Is = 2
                   F04 = 15
              Case Is = 3
                   F04 = 30
       End Select
       '----- Determino que Fecha tomar en Cuenta
       If P = 1 Then
          '----- Fecha de Boleta
          F01 = IIf(IsNull(D4!FechaBoleta), "N", Mid(D4!FechaBoleta, 7, 2) + "/" + Mid(D4!FechaBoleta, 5, 2) + "/" + Mid(D4!FechaBoleta, 1, 4))
       Else
          '----- Fecha de Ultimo Pago Efectuado
          F01 = DameFechaVencimientoAnterior(S, F)
       End If
       '----- Calculo Días Transcurridos
       If P = 1 Then
          If F01 <> "N" Then F02 = CDate(FechaSISTEMA) - (CDate(F01) + DR) Else F02 = 0
       Else
          If F01 <> "N" Then F02 = CDate(FechaSISTEMA) - CDate(F01) Else F02 = 0
       End If
       '----- Determino la Comisión a tomar en cuenta
       F05 = DameInteresCambiate(S, F)
       '----- Calculo la Comisión Proporcional
       If F02 > 0 Then
          DameInteresProporcionalCambiate = Round((F05 / F04) * F02, 0)
       Else
          DameInteresProporcionalCambiate = 0
       End If
    Else
       DameInteresProporcionalCambiate = 0
    End If
    D4.Close
End Function
Function DameFolioPagoAcumulado(S As Integer) As Long
    '----- Obtengo Número de Folio de Pagos Acumulados Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioMovimiento) AS Ultimo FROM SICAEPagosAcumulados WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioPagoAcumulado = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioPagoAcumulado = 1
    End If
    D5.Close
End Function
Function DameFolioCambioPlanPago(S As Integer) As Long
    '----- Obtengo Número de Folio de Boletas con Cambio de Plan
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioCambio) AS Ultimo FROM SICAEBoletasCambioPlan WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioCambioPlanPago = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioCambioPlanPago = 1
    End If
    D5.Close
End Function
Function DameFolioCanceladaVirtual(S As Integer) As Long
    '----- Obtengo Número de Folio de Boletas Canceladas Virtualmente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioCancelada) AS Ultimo FROM SICAEBoletasCanceladasVirtual WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioCanceladaVirtual = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioCanceladaVirtual = 1
    End If
    D5.Close
End Function
Function DameFolioCambiateTradicional(S As Integer) As Long
    '----- Obtengo Número de Folio de Cambiate a Tradicional Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioCambiate) AS Ultimo FROM SICAEBoletasCambiateTradicional WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioCambiateTradicional = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioCambiateTradicional = 1
    End If
    D5.Close
End Function
Function DameFolioLiquidacionAdjudicacion(S As Integer) As Long
    '----- Obtengo Número de Folio de Liquidación por Adjudicación Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioLiquidacion) AS Ultimo FROM SICAEBoletasLiquidacionAdjudicacion WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioLiquidacionAdjudicacion = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioLiquidacionAdjudicacion = 1
    End If
    D5.Close
End Function
Function DameFolioNotaCredito(S As Integer) As Long
    '----- Obtengo Número de Folio de Notas de Créditos Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioNota) AS Ultimo FROM SICAENotasCredito WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioNotaCredito = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioNotaCredito = 1
    End If
    D5.Close
End Function
Function DameFolioGastoGenetal(S As Integer) As Long
    '----- Obtengo Número de Folio de Gasto General Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioGasto) AS Ultimo FROM SICAEGastosGenerales WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioGastoGenetal = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioGastoGenetal = 1
    End If
    D5.Close
End Function
Function DameFolioEntradaCaja(S As Integer) As Long
    '----- Obtengo Número de Folio de Entrada a Caja Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioEntrada) AS Ultimo FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioEntradaCaja = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioEntradaCaja = 1
    End If
    D5.Close
End Function
Function DameFolioSalidaCaja(S As Integer) As Long
    '----- Obtengo Número de Folio de Salida de Caja Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioSalida) AS Ultimo FROM SICAEGastosSalidasCaja WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioSalidaCaja = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioSalidaCaja = 1
    End If
    D5.Close
End Function
Function DameFolioBoletaRecuperada(S As Integer) As Long
    '----- Obtengo Número de Folio de Boletas Recuperadas
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioRecuperacion) AS Ultimo FROM SICAEBoletasRecuperadas WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioBoletaRecuperada = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioBoletaRecuperada = 1
    End If
    D5.Close
End Function
Function DameClasificacionCliente(C As Integer) As String
    '----- Obtengo Clasificación del Cliente
    Select Case C
           Case Is = 1
                DameClasificacionCliente = "NUEVO"
           Case Is = 2
                DameClasificacionCliente = "EXCELENTE"
           Case Is = 3
                DameClasificacionCliente = "BUENO"
           Case Is = 4
                DameClasificacionCliente = "REGULAR"
           Case Is = 5
                DameClasificacionCliente = "MALO"
    End Select
End Function
Function DameClasificacionClienteCORTO(C As Integer) As String
    '----- Obtengo Clasificación del Cliente
    Select Case C
           Case Is = 1
                DameClasificacionClienteCORTO = "CN"
           Case Is = 2
                DameClasificacionClienteCORTO = "CE"
           Case Is = 3
                DameClasificacionClienteCORTO = "CB"
           Case Is = 4
                DameClasificacionClienteCORTO = "CR"
           Case Is = 5
                DameClasificacionClienteCORTO = "CM"
    End Select
End Function
Function DameNombreCategoriaJoyeria(C As Integer) As String
    '----- Obtengo Nombre de Categoría de Joyería
    Sql = "SELECT * FROM SICAECatalogoCategoriasJoyeria WHERE NoCategoriaJoyeria = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreCategoriaJoyeria = IIf(IsNull(D5!NombreCategoriaJoyeria), "", D5!NombreCategoriaJoyeria)
    Else
       DameNombreCategoriaJoyeria = ""
    End If
    D5.Close
End Function
Function DameNumeroCategoriaJoyeria(C As String) As Integer
    '----- Obtengo Número de Categoría de Joyería
    Sql = "SELECT * FROM SICAECatalogoCategoriasJoyeria WHERE NombreCategoriaJoyeria = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroCategoriaJoyeria = IIf(IsNull(D5!NoCategoriaJoyeria), 0, D5!NoCategoriaJoyeria)
    Else
       DameNumeroCategoriaJoyeria = 0
    End If
    D5.Close
End Function
Function DameNombreClasificacionJoyeria(C As Integer) As String
    '----- Obtengo Nombre de Clasificación de Joyería
    Sql = "SELECT * FROM SICAECatalogoClasificacionesJoyeria WHERE NoClasificacion = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreClasificacionJoyeria = IIf(IsNull(D5!NombreClasificacion), "", D5!NombreClasificacion)
    Else
       DameNombreClasificacionJoyeria = ""
    End If
    D5.Close
End Function
Function DameNumeroClasificacionJoyeria(C As String) As Integer
    '----- Obtengo Número de Clasificación de Joyería
    Sql = "SELECT * FROM SICAECatalogoClasificacionesJoyeria WHERE NombreClasificacion = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroClasificacionJoyeria = IIf(IsNull(D5!NoClasificacion), 0, D5!NoClasificacion)
    Else
       DameNumeroClasificacionJoyeria = 0
    End If
    D5.Close
End Function
Function DameNumeroTablaSiguiente() As Long
    '----- Obtengo Número de Tabla siguiente de Rangos por Categorías
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoTabla) AS Ultimo FROM CatalogoSucursalesTablaBUFFER"
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroTablaSiguiente = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroTablaSiguiente = 1
    End If
    D5.Close
End Function
Function DameTipoCotizacion(TC As Integer) As String
    '----- Obtengo Tipo de Cotización
    Select Case TC
           Case Is = 1
                DameTipoCotizacion = "CLIENTE NUEVO"
           Case Is = 2
                DameTipoCotizacion = "CLIENTE ESTANDAR"
           Case Is = 3
                DameTipoCotizacion = "BUEN CLIENTE"
           Case Is = 4
                DameTipoCotizacion = "COMPRA"
    End Select
End Function
Function DameCapitalCobradoPT(S As Integer, F As Long) As Double
    Dim VCapital As Double
    Dim VInteres As Double
    Dim VImporte As Double
    CapitalPASO = 0: InteresPASO = 0: ImportePASO = 0: PagosPASO = 0: AjustePASO = 0
    '----- Obtengo Capital Cobrado e Interes PT, PC y AC
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosFijos.Interes, SICAEPagosFijos.Capital, SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.Estatus AS EstatusPago, " & _
          "SICAEBoletas.Estatus AS EstatusBoleta, SICAEPagosFijos.NoSucursal, SICAEPagosFijos.Folio " & _
          "FROM SICAEPagosFijos " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosFijos.Folio = SICAEBoletas.Folio AND " & _
                                     "SICAEPagosFijos.NoSucursal = SICAEBoletas.NoSucursal " & _
          "WHERE SICAEPagosFijos.Estatus IN ('PT','PC','AC') AND " & _
                "SICAEPagosFijos.NoSucursal = " & S & " AND " & _
                "SICAEPagosFijos.Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- Valores Temporales
             VCapital = Val(Format(IIf(IsNull(D5!Capital), 0, D5!Capital), "00000000000000.00"))
             VInteres = Val(Format(IIf(IsNull(D5!Interes), 0, D5!Interes), "00000000000000.00"))
             '----- Valor de Importe
             ImportePASO = ImportePASO + VImporte
             '----- Capital e Interes para PT, PC y AC
             If D5!EstatusPago = "PT" Then
                '----- Capital e Interes
                VImporte = VCapital + VInteres
                CapitalPASO = CapitalPASO + VCapital
                InteresPASO = InteresPASO + VInteres
                AjustePASO = AjustePASO + Val(Format(VImporte - (VCapital + VInteres), "00000000000000.00"))
             Else
                If D5!EstatusPago = "AC" Then
                   '----- Solo Capital ABONO A CAPITAL
                   VImporte = VCapital
                   CapitalPASO = CapitalPASO + Val(Format(IIf(IsNull(D5!Capital), 0, D5!Capital), "00000000000000.00"))
                   AjustePASO = AjustePASO + Val(Format(VImporte - VCapital, "00000000000000.00"))
                Else
                   If D5!EstatusBoleta = "FA" Then
                      '----- Solo Capital + Almacenaje Liquidación Total PENALIZACION
                      VImporte = VCapital + D5!PAlmacenaje
                      CapitalPASO = CapitalPASO + Val(Format(IIf(IsNull(D5!Capital), 0, D5!Capital), "00000000000000.00")) + _
                                                  Val(Format(IIf(IsNull(D5!PAlmacenaje), 0, D5!PAlmacenaje), "00000000000000.00"))
                      AjustePASO = AjustePASO + Val(Format(VImporte - VCapital, "00000000000000.00"))
                   Else
                      '----- Solo Capital Resto PC
                      VImporte = VCapital
                      CapitalPASO = CapitalPASO + Val(Format(IIf(IsNull(D5!Capital), 0, D5!Capital), "00000000000000.00"))
                      AjustePASO = AjustePASO + Val(Format(VImporte - VCapital, "00000000000000.00"))
                   End If
                End If
             End If
             '----- Cuento los Pagos Realizados
             PagosPASO = PagosPASO + 1
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Determino el Capital Pagado
    DameCapitalCobradoPT = CapitalPASO
    '----- Ajusto el Interes Pagado
    InteresPASO = InteresPASO + AjustePASO
    D5.Close
End Function
Function DameFechaInicialSucursalCartera(S As Integer) As String
    '----- Obtengo la Fecha de Inicio de la Sucursal en Cartera
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEBoletas WHERE NoSucursal = " & S & " " & _
                                           "ORDER BY FechaBoleta"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaInicialSucursalCartera = IIf(IsNull(D5!FechaBoleta), "N", Mid(D5!FechaBoleta, 7, 2) + "/" + Mid(D5!FechaBoleta, 5, 2) + "/" + Mid(D5!FechaBoleta, 1, 4))
    Else
       DameFechaInicialSucursalCartera = "N"
    End If
    D5.Close
End Function
Function DamePagoFijo(S As Integer, F As Long, P As Integer) As Double
    '----- Obtengo el Valor del Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       If D5!Pagos = P Then
          DamePagoFijo = IIf(IsNull(D5!UltimoPagoFijo), 0, D5!UltimoPagoFijo)
       Else
          DamePagoFijo = IIf(IsNull(D5!PagoFijo), 0, D5!PagoFijo)
       End If
    Else
       DamePagoFijo = 0
    End If
    D5.Close
End Function
Function DamePagoCompleto(S As Integer, F As Long) As Double
    CapitalPASO = 0: InteresPASO = 0: ImportePASO = 0: PagosPASO = 0: AjustePASO = 0
    '----- Obtengo Pago Completo de una Boleta en Específico
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.TipoMovimiento, SICAEPagosFijos.Estatus AS EstatusPagosFijos, SICAEPagosFijos.PagoFijo " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                        "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & S & " AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
               "(SICAEPagosFijos.Estatus = 'PT' OR " & _
                "SICAEPagosFijos.Estatus = 'PC' OR " & _
                "SICAEPagosFijos.Estatus = 'LV') AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                "SICAEMovimientosCaja.Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- Capital e Interes para PT y PC
             CapitalPASO = CapitalPASO + Val(Format(IIf(IsNull(D5!Capital), 0, D5!Capital), "00000000000000.00"))
             InteresPASO = InteresPASO + Val(Format(IIf(IsNull(D5!InteresCapitalizado), 0, D5!InteresCapitalizado), "00000000000000.00"))
             If D5!EstatusPagosFijos = "PT" Then
                ImportePASO = ImportePASO + Val(Format(IIf(IsNull(D5!Importe), 0, D5!Importe), "00000000000000.00"))
                AjustePASO = Val(Format((Val(Format(IIf(IsNull(D5!Importe), 0, D5!Importe), "00000000000000.00")) - _
                            (Val(Format(IIf(IsNull(D5!Capital), 0, D5!Capital), "00000000000000.00")) + Val(Format(IIf(IsNull(D5!InteresCapitalizado), 0, D5!InteresCapitalizado), "00000000000000.00")))), "00000000000000.00"))
                InteresPASO = InteresPASO + AjustePASO
             End If
             '----- Cuento los Pagos Realizados
             PagosPASO = PagosPASO + 1
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Obtengo Comisión Proporcional por REESTRUCTURA DE PRESTAMO
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SumaPago FROM SICAEPagosAcumulados WHERE NoSucursal = " & S & " AND " & _
                                                                                "TipoPago = 2 AND " & _
                                                                                "Estatus = 'A' AND " & _
                                                                                "FolioBoleta = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Agrego Comisión de REESTRUCTURA DE PRESTAMO
       InteresPASO = InteresPASO + Val(Format(IIf(IsNull(D5!SumaPago), 0, D5!SumaPago), "00000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambio de Plan de Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ValorProporcional) AS SumaValorProporcional FROM SICAEBoletasCanceladasVirtual WHERE NoSucursal = " & S & " AND " & _
                                                                                                          "FolioOriginal = " & F & " AND " & _
                                                                                                          "Estatus = 'A'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Agrego Comisión por Cambio de Plan de Pago
       InteresPASO = InteresPASO + Val(Format(IIf(IsNull(D5!SumaValorProporcional), 0, D5!SumaValorProporcional), "00000000000000.00"))
    End If
    '----- Obtengo Comisión Proporcional por Cambiate a Tradicional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ComisionProporcional) AS SumaComisionProporcional FROM SICAEBoletasCambiateTradicional WHERE NoSucursal = " & S & " AND " & _
                                                                                                                  "FolioBoleta = " & F & " AND " & _
                                                                                                                  "Estatus = 'A'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Agrego Comisión por Cambiate a Tradicional
       InteresPASO = InteresPASO + Val(Format(IIf(IsNull(D5!SumaComisionProporcional), 0, D5!SumaComisionProporcional), "00000000000000.00"))
    End If
    '----- Determino el Capital Pagado
    DamePagoCompleto = CapitalPASO
    D5.Close
End Function
Function DameConsecutivoSiguiente() As Integer
    '----- Obtengo Consecutivo de Detalle de Venta de Joyería
    Sql = "SELECT Max(Consecutivo) AS Maximo FROM DetallesJoyeriaBUFFER"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConsecutivoSiguiente = IIf(IsNull(D5!Maximo), 1, D5!Maximo + 1)
    Else
       DameConsecutivoSiguiente = 1
    End If
    D5.Close
End Function
Function DameCotizacionJoyeria(S As Integer, C1 As Integer, C2 As Integer) As Double
    '----- Obtengo la Cotización de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionJoyeria WHERE NoSucursal = " & S & " AND " & _
                                                     "NoCategoriaJoyeria = " & C1 & " AND " & _
                                                     "NoClasificacion = " & C2
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCotizacionJoyeria = IIf(IsNull(D5!Importe), 0, D5!Importe)
    Else
       DameCotizacionJoyeria = 0
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteVenta(S As Integer) As Long
    '----- Obtengo Número de Folio de Venta Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioRemision) AS Ultimo FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteVenta = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteVenta = 1
    End If
    D5.Close
End Function
Function DameNumeroPagoSiguienteVenta(S As Integer, F As Long) As Long
    '----- Obtengo Número de Pago Siguiente de Venta
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoPago) AS Ultimo FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & S & " AND " & _
                                                                          "FolioRemision = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroPagoSiguienteVenta = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroPagoSiguienteVenta = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteMostrador(S As Integer, F As String) As Long
    '----- Obtengo Número de Folio de Venta de Mostrador Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioRemision) AS Ultimo FROM SICAEVentasJoyeriaGeneralMostrador WHERE NoSucursal = " & S & " AND " & _
                                                                                            "FechaMovimiento = '" & Format(F, "yyyymmdd") & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteMostrador = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteMostrador = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioInventario(S As Integer, A As Integer, TM As String) As Long
    '----- Obtengo Número de Folio de Salida de Inventario de Joyería Siguiente
    Set D5 = New ADODB.Recordset
    If TM = "ENTRADA" Then
       Sql = "SELECT Max(FolioEntrada) AS Ultimo FROM SICAEInventarioJoyeriaEntradas WHERE NoSucursal = " & S & " AND " & _
                                                                                          "AnioEntrada = " & A
    Else
       Sql = "SELECT Max(FolioSalida) AS Ultimo FROM SICAEInventarioJoyeriaSalidas WHERE NoSucursal = " & S & " AND " & _
                                                                                        "AnioSalida = " & A
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioInventario = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioInventario = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioEntradaInventario(S As Integer, A As Integer) As Long
    '----- Obtengo Número de Folio de Entrada a Inventario de Joyería Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioEntrada) AS Ultimo FROM SICAEInventarioJoyeriaEntradas WHERE NoSucursal = " & S & " AND " & _
                                                                                       "AnioEntrada = " & A
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioEntradaInventario = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioEntradaInventario = 1
    End If
    D5.Close
End Function
Function DameUltimaFechaPago(S As Integer, F As Long) As String
    '----- Obtengo Ultima Fecha de Pago de un Folio
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                         "Folio = " & F & " AND " & _
                                                         "TipoMovimiento = 2 AND " & _
                                                         "Estatus = 'A' " & _
                                                         "ORDER BY FechaMovimiento DESC"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameUltimaFechaPago = IIf(IsNull(D5!FechaMovimiento), "No Pagos", Mid(D5!FechaMovimiento, 7, 2) + "/" + Mid(D5!FechaMovimiento, 5, 2) + "/" + Mid(D5!FechaMovimiento, 1, 4))
    Else
       DameUltimaFechaPago = "No Pagos"
    End If
    D5.Close
End Function
Function DameFechaVencimientoTradicional(Fec As Date, Dias As Integer, VFes As String) As Date
    '----- Calculo Fecha de Vencimiento
    DameFechaVencimientoTradicional = Fec + Dias
    '----- Verifico si Fecha es Domingo
VuelvoVerificar:
    If Weekday(DameFechaVencimientoTradicional) = 1 Then
       DameFechaVencimientoTradicional = DameFechaVencimientoTradicional + 1
    End If
    '----- Verifico Días Festivos
    If VFes = "SI" Then
       If EsDiaFestivo(Day(DameFechaVencimientoTradicional), Month(DameFechaVencimientoTradicional)) = "S" Then
          DameFechaVencimientoTradicional = DameFechaVencimientoTradicional + 1
          GoTo VuelvoVerificar
       End If
    End If
End Function
Function DameFechaVencimientoMetodoTradicional(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Ultimo Refrendo
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                      "Folio = " & F & " AND " & _
                                                      "Estatus = 'PE'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoMetodoTradicional = IIf(IsNull(D5!FechaVencimiento), "N", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
    Else
       DameFechaVencimientoMetodoTradicional = "N"
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteRefrendo(S As Integer, F As Long) As Long
    '----- Obtengo Número de Folio de Boleta Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Refrendo) AS Ultimo FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                                            "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteRefrendo = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteRefrendo = 1
    End If
    D5.Close
End Function
Function DamePeriodoBoleta(S As Integer, F As Long) As Long
    '----- Obtengo Período en Días de la Boleta
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DamePeriodoBoleta = IIf(IsNull(D5!Periodo), 0, D5!Periodo)
    Else
       DamePeriodoBoleta = 0
    End If
    D5.Close
End Function
Function ExisteBoletaBuffer(F As Long) As String
    '----- Verifico si la Boleta existe en el Buffer de Captura
    Sql = "SELECT * FROM PagosPendientesBUFFER WHERE Folio = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExisteBoletaBuffer = "S"
    Else
       ExisteBoletaBuffer = "N"
    End If
    D5.Close
End Function
Function DameProximoPagoTradicional(S As Integer, F As Long) As Double
    '----- Obtengo el Pago del Ultimo Refrendo
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                      "Folio = " & F & " AND " & _
                                                      "Estatus = 'PE'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameProximoPagoTradicional = IIf(IsNull(D5!Interes), 0, D5!Interes)
       ProximoPago = IIf(IsNull(D5!REFRENDO), 0, D5!REFRENDO)
    Else
       DameProximoPagoTradicional = 0
    End If
    D5.Close
End Function
Function DamePeriodoTradicional(P As Integer) As String
    '----- Obtengo Descripción del Período de Pago
    Select Case P
           Case Is = 1
                DamePeriodoTradicional = "DIARIO"
           Case Is = 7
                DamePeriodoTradicional = "SEMANAL"
           Case Is = 15
                DamePeriodoTradicional = "QUINCENAL"
           Case Is = 30
                DamePeriodoTradicional = "MENSUAL"
    End Select
End Function
Function EsBoletaSinPagosTradicional(S As Integer, F As Long) As String
    '----- Verifico si la Boleta de Tradicional solo tiene pendiente el Refrendo 1
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                      "Folio = " & F & " AND " & _
                                                      "Estatus = 'PE' AND " & _
                                                      "Refrendo = 1"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       EsBoletaSinPagosTradicional = "S"
    Else
       EsBoletaSinPagosTradicional = "N"
    End If
    D5.Close
End Function
Function HayPagosVencidosTradicional(S As Integer, F As Long) As String
    Dim VFolio As Long
    '----- Verifico si la Boleta tiene Pagos Vencidos en Tradicional
    Sql = "SELECT Count(Folio) AS VFolio FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                                           "Folio = " & F & " AND " & _
                                                                           "Estatus = 'PE'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    VFolio = 0
    If Datavacio(D5, "") = False Then
       VFolio = IIf(IsNull(D5!VFolio), 0, D5!VFolio)
    End If
    If VFolio = 1 Then
       HayPagosVencidosTradicional = "N"
    Else
       HayPagosVencidosTradicional = "S"
    End If
    D5.Close
End Function
Function DameDiasBonificacionTradicional(S As Integer, F As Long) As Integer
    '----- Obtengo la Cantidad de Días posibles a Bonificar en una Nota de Crédito para TRADICIONAL
    Dim VFecha1 As String
    Dim VFecha2 As String
    '----- Inicializo Valores
    VFecha1 = "N": VFecha2 = "N"
    '----- Obtengo la Fecha de Vencimiento de la Liquidación
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                      "Folio = " & F & " AND " & _
                                                      "Estatus = 'LI'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VFecha1 = IIf(IsNull(D5!FechaVencimiento), "N", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
    End If
    '----- Obtengo la Fecha de Pago de la Liquidación
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "Estatus = 'A' AND " & _
                                                   "TipoMovimiento = 4 AND " & _
                                                   "TipoPrestamo = 'TR'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VFecha2 = IIf(IsNull(D5!FechaMovimiento), "N", Mid(D5!FechaMovimiento, 7, 2) + "/" + Mid(D5!FechaMovimiento, 5, 2) + "/" + Mid(D5!FechaMovimiento, 1, 4))
    End If
    D5.Close
    '----- Calculo Días
    If VFecha1 = "N" Or VFecha2 = "N" Then
       DameDiasBonificacionTradicional = 0
    Else
       DameDiasBonificacionTradicional = CDate(VFecha1) - CDate(VFecha2)
       If DameDiasBonificacionTradicional < 0 Then
          DameDiasBonificacionTradicional = 0
       End If
    End If
End Function
Function DameDiasBonificacionFijos(S As Integer, F As Long) As Integer
    '----- Obtengo la Cantidad de Días posibles a Bonificar en una Nota de Crédito para FIJOS
    Dim VFecha1 As String
    '----- Inicializo Valores
    VFecha1 = "N"
    '----- Obtengo la Fecha de Vencimiento de la Liquidación
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VFecha1 = IIf(IsNull(D5!FechaVencimiento), "N", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
    End If
    D5.Close
    '----- Calculo Días
    If VFecha1 = "N" Then
       DameDiasBonificacionFijos = 0
    Else
       DameDiasBonificacionFijos = CDate(VFecha1) - CDate(FechaSISTEMA)
       If DameDiasBonificacionFijos < 0 Then
          DameDiasBonificacionFijos = 0
       End If
    End If
End Function
Function DameTipoPrestamoBoleta(S As Integer, F As Long) As String
    '----- Obtengo de Tipo de Préstamo de la Boleta
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameTipoPrestamoBoleta = IIf(IsNull(D5!TipoPrestamo), "", D5!TipoPrestamo)
    Else
       DameTipoPrestamoBoleta = ""
    End If
    D5.Close
End Function
Sub AsignoImpresora(D As String)
    '----- Asigna el Puerto de Impresora de Ticket
    Dim P As Object
    For Each P In Printers
       If P.DeviceName = D Then
          Set Printer = P
          Exit For
       End If
    Next P
End Sub
Function DameNombreVendedor(V As Integer) As String
    '----- Obtengo Nombre del Vendedor
    Sql = "SELECT * FROM SICAECatalogoVendedores WHERE NoVendedor = " & V
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreVendedor = IIf(IsNull(D5!NombreVendedor), "", Trim(D5!NombreVendedor))
    Else
       DameNombreVendedor = ""
    End If
    D5.Close
End Function
Function HayPagosNotaRemision(S As Integer, N As Long) As String
    '----- Verifico si la Nota de Remisión tiene Pagos Realizados
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & S & " AND " & _
                                                      "FolioRemision = " & N & " AND " & _
                                                      "TipoVenta = 'P'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       HayPagosNotaRemision = "S"
    Else
       HayPagosNotaRemision = "N"
    End If
    D5.Close
End Function
Function DamePagosRealizadosJoyeriaLiquidacion(S As Integer, N As Long, M As String, T As String) As Double
    '----- Obtengo el Importe de los Pagos Realizados en Venta de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) as SImporte, Sum(ImporteVoucher) as SImporteVoucher, Sum(ImporteDebito) as SImporteDebito, " & _
                 "Sum(ImporteEfectivo) as SImporteEfectivo FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & S & " AND " & _
                                                                                             "FolioRemision = " & N & " AND " & _
                                                                                             "Estatus = 'A' AND " & _
                                                                                             "TipoVenta IN ('S', 'P')"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       If M <> "M" Then
          DamePagosRealizadosJoyeriaLiquidacion = IIf(IsNull(D5!SImporte), 0, D5!SImporte)
       Else
          If T = "C" Then
             DamePagosRealizadosJoyeriaLiquidacion = IIf(IsNull(D5!SImporteVoucher), 0, D5!SImporteVoucher) + _
                                                     IIf(IsNull(D5!SImporteDebito), 0, D5!SImporteDebito)
          Else
             DamePagosRealizadosJoyeriaLiquidacion = IIf(IsNull(D5!SImporteEfectivo), 0, D5!SImporteEfectivo) + _
                                                     IIf(IsNull(D5!SImporteVoucher), 0, D5!SImporteVoucher) + _
                                                     IIf(IsNull(D5!SImporteDebito), 0, D5!SImporteDebito)
          End If
       End If
    Else
       DamePagosRealizadosJoyeriaLiquidacion = 0
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteAportacionRetiroMN(S As Integer, TM As String) As Long
    '----- Obtengo Número de Folio de Aportación o Retiro de Moneda Nacional Siguiente
    Set D5 = New ADODB.Recordset
    If TM = "APORTACION" Then
       Sql = "SELECT Max(FolioAportacion) AS Ultimo FROM SICAEAportacionesMonedaNacional WHERE NoSucursal = " & S
    Else
       Sql = "SELECT Max(FolioRetiro) AS Ultimo FROM SICAERetirosMonedaNacional WHERE NoSucursal = " & S
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteAportacionRetiroMN = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteAportacionRetiroMN = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteAportacionRetiroDLLS(S As Integer, TM As String) As Long
    '----- Obtengo Número de Folio de Aportación o Retiro de Dólares Siguiente
    Set D5 = New ADODB.Recordset
    If TM = "APORTACION" Then
       Sql = "SELECT Max(FolioAportacion) AS Ultimo FROM SICAEAportacionesDolares WHERE NoSucursal = " & S
    Else
       Sql = "SELECT Max(FolioRetiro) AS Ultimo FROM SICAERetirosDolares WHERE NoSucursal = " & S
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteAportacionRetiroDLLS = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteAportacionRetiroDLLS = 1
    End If
    D5.Close
End Function
Function DameMotivoAportacionRetiro(NM As Integer, TM As String, PD As String) As String
    '----- Obtengo el Motivo de una Aportación o Retiro de Moneda Nacional
    If TM = "APORTACION" Then
       '****************************************
       '*        A P O R T A C I O N E S       *
       '****************************************
       If PD = "MN" Then
          '----- Moneda Nacional
          Select Case NM
                 Case Is = 1
                      DameMotivoAportacionRetiro = "PRESTAMO"
                 Case Is = 2
                      DameMotivoAportacionRetiro = "REPOSICION"
                 Case Is = 3
                      DameMotivoAportacionRetiro = "OTROS"
          End Select
       Else
          '----- Dólares
          Select Case NM
                 Case Is = 1
                      DameMotivoAportacionRetiro = "VENTA"
                 Case Is = 2
                      DameMotivoAportacionRetiro = "REPOSICION"
                 Case Is = 3
                      DameMotivoAportacionRetiro = "OTROS"
          End Select
       End If
    Else
       '******************************
       '*        R E T I R O S       *
       '******************************
       If PD = "MN" Then
          '----- Moneda Nacional
          Select Case NM
                 Case Is = 1
                      DameMotivoAportacionRetiro = "EXCEDENTE EN EL DIA"
                 Case Is = 2
                      DameMotivoAportacionRetiro = "EXCEDENTE FINAL"
                 Case Is = 3
                      DameMotivoAportacionRetiro = "VOUCHER"
                 Case Is = 4
                      DameMotivoAportacionRetiro = "CHEQUES"
                 Case Is = 5
                      DameMotivoAportacionRetiro = "OTROS"
          End Select
      Else
          '----- Dólares
          Select Case NM
                 Case Is = 1
                      DameMotivoAportacionRetiro = "EXCEDENTE EN EL DIA"
                 Case Is = 2
                      DameMotivoAportacionRetiro = "EXCEDENTE FINAL"
                 Case Is = 3
                      DameMotivoAportacionRetiro = "OTROS"
          End Select
      End If
    End If
End Function
Function SiAfectaInventarioJoyeria(C As Integer) As String
    '----- Verifico si una Categoría de Joyería Afecta Inventario o NO
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoCategoriasJoyeria WHERE NoCategoriaJoyeria = " & C
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       SiAfectaInventarioJoyeria = IIf(IsNull(D5!AfectaInventario), "N", IIf(D5!AfectaInventario = 1, "S", "N"))
    Else
       SiAfectaInventarioJoyeria = "N"
    End If
    D5.Close
End Function
Sub AfectaInventarioJoyeria(S As Integer, Cat As Integer, Cla As Integer, Cantidad As Double, TM As String)
    '----- Afecto al Inventario según el signo y el origen de datos
    Screen.MousePointer = 11
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEInventarioRealJoyeria WHERE NoSucursal = " & S & " AND " & _
                                                         "NoCategoriaJoyeria = " & Cat & " AND " & _
                                                         "NoClasificacion = " & Cla
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Se Actualiza Valor
       Select Case TM
              Case Is = "+"
                   Sql = "UPDATE SICAEInventarioRealJoyeria SET Cantidad = Cantidad + " & Cantidad & " " & _
                                                           "WHERE NoSucursal = " & S & " AND " & _
                                                                 "NoCategoriaJoyeria = " & Cat & " AND " & _
                                                                 "NoClasificacion = " & Cla
                   SCONEXION.Execute (Sql)
              Case Is = "-"
                   Sql = "UPDATE SICAEInventarioRealJoyeria SET Cantidad = Cantidad - " & Cantidad & " " & _
                                                           "WHERE NoSucursal = " & S & " AND " & _
                                                                 "NoCategoriaJoyeria = " & Cat & " AND " & _
                                                                 "NoClasificacion = " & Cla
                   SCONEXION.Execute (Sql)
       End Select
       '----- Verifico si se queda en CERO para eliminarlo del Inventario
       Sql = "DELETE FROM SICAEInventarioRealJoyeria WHERE NoSucursal = " & S & " AND " & _
                                                          "NoCategoriaJoyeria = " & Cat & " AND " & _
                                                          "NoClasificacion = " & Cla & " AND " & _
                                                          "Cantidad = 0"
       SCONEXION.Execute (Sql)
    Else
       '----- Se Inserta por Primera Vez
       Select Case TM
              Case Is = "+"
                   Sql = "INSERT INTO SICAEInventarioRealJoyeria(NoSucursal, NoCategoriaJoyeria, NoClasificacion, Cantidad) " & _
                         "VALUES(" & S & ", " & Cat & ", " & Cla & ", " & Cantidad & ")"
                   SCONEXION.Execute (Sql)
              Case Is = "-"
                   Sql = "INSERT INTO SICAEInventarioRealJoyeria(NoSucursal, NoCategoriaJoyeria, NoClasificacion, Cantidad) " & _
                         "VALUES(" & S & ", " & Cat & ", " & Cla & ", " & Cantidad * -1 & ")"
                   SCONEXION.Execute (Sql)
       End Select
    End If
    Screen.MousePointer = 0
    D5.Close
End Sub
Function ExisteCategoriaClasificacion(Cat As Integer, Cla As Integer) As String
    '----- Verifico si ya Existe la Categoría y la Clasificación Capturadas en el Buffer
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM DetallesJoyeriaBUFFER WHERE NoCategoriaJoyeria = " & Cat & " AND " & _
                                                    "NoClasificacion = " & Cla
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExisteCategoriaClasificacion = "S"
    Else
       ExisteCategoriaClasificacion = "N"
    End If
    D5.Close
End Function
Function DameNumeroFolioInventarioFisico(S As Integer, F As String) As Long
    '----- Obtengo Número de Folio Siguiente del Inventario Físico de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Folio) AS Ultimo FROM SICAEInventarioFisicoJoyeria WHERE NoSucursal = " & S & " AND " & _
                                                                              "Fecha = '" & F & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioInventarioFisico = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioInventarioFisico = 1
    End If
    D5.Close
End Function
Function DameConceptoInventario(NC As Integer, TM As String) As String
    '----- Cargo Conceptos de Entradas y Salidas de Inventario de Joyería
    If TM = "ENTRADA" Then
       '----- Entradas
       Select Case NC
              Case Is = 1
                   DameConceptoInventario = "INICIAL"
              Case Is = 2
                   DameConceptoInventario = "AJUSTE"
              Case Is = 3
                   DameConceptoInventario = "POR ADJUDICACION"
              Case Is = 4
                   DameConceptoInventario = "DEVOLUCION"
              Case Is = 5
                   DameConceptoInventario = "ESPECIAL"
              Case Is = 6
                   DameConceptoInventario = "OTROS"
       End Select
    Else
       '----- Salidas
       Select Case NC
              Case Is = 1
                   DameConceptoInventario = "VENTAS"
              Case Is = 2
                   DameConceptoInventario = "SEPARADO"
              Case Is = 3
                   DameConceptoInventario = "AJUSTE"
              Case Is = 4
                   DameConceptoInventario = "DEVOLUCION"
              Case Is = 5
                   DameConceptoInventario = "ADJUDICACION"
              Case Is = 6
                   DameConceptoInventario = "RECUPERACION DE BOLETA"
              Case Is = 7
                   DameConceptoInventario = "ESPECIAL"
              Case Is = 8
                   DameConceptoInventario = "OTROS"
       End Select
    End If
End Function
Function DameDiasPromocion(P As String) As Integer
    '----- Obtengo Días Gratís de la Promoción
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoPromociones WHERE NombrePromocion = '" & P & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameDiasPromocion = IIf(IsNull(D5!Dias), 0, D5!Dias)
    Else
       DameDiasPromocion = 0
    End If
    D5.Close
End Function
Function DameInteresPromocion(P As String) As Integer
    '----- Obtengo Interes de Descuento de la Promoción
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoPromociones WHERE NombrePromocion = '" & P & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameInteresPromocion = IIf(IsNull(D5!Porcentaje), 0, D5!Porcentaje)
    Else
       DameInteresPromocion = 0
    End If
    D5.Close
End Function
Function DameNumeroPromocion(P As String) As Integer
    '----- Obtengo Número de la Promoción
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoPromociones WHERE NombrePromocion = '" & P & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroPromocion = IIf(IsNull(D5!NoPromocion), 0, D5!NoPromocion)
    Else
       DameNumeroPromocion = 0
    End If
    D5.Close
End Function
Function DameNombrePromocion(NP As String) As String
    '----- Obtengo Nombre de la Promoción
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoPromociones WHERE NoPromocion = " & NP
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombrePromocion = IIf(IsNull(D5!NombrePromocion), "", Trim(D5!NombrePromocion))
    Else
       DameNombrePromocion = ""
    End If
    D5.Close
End Function
Function DameConceptoFlujoCaja(G As Integer) As String
    '----- Obtengo Nombre del Concepto de Flujo de Caja
    Sql = "SELECT * FROM SICAECatalogoConceptos WHERE NoConcepto = " & G
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConceptoFlujoCaja = IIf(IsNull(D5!Descripcion), "", Trim(D5!Descripcion))
    Else
       DameConceptoFlujoCaja = ""
    End If
    D5.Close
End Function
Function DameNumeroConceptoFlujoCaja(G As String, T As String) As Integer
    '----- Obtengo Número del Concepto de Flujo de Caja
    Sql = "SELECT * FROM SICAECatalogoConceptos WHERE Descripcion = '" & G & "' AND " & _
                                                     "Tipo = '" & T & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroConceptoFlujoCaja = IIf(IsNull(D5!NoConcepto), 0, D5!NoConcepto)
    Else
       DameNumeroConceptoFlujoCaja = 0
    End If
    D5.Close
End Function
Function DameFechaInicialSucursalDolares(S As Integer) As String
    '----- Obtengo la Fecha de Inicio de la Sucursal en Dólares
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEDolares WHERE NoSucursal = " & S & " ORDER BY Fecha"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaInicialSucursalDolares = IIf(IsNull(D5!Fecha), "N", Mid(D5!Fecha, 7, 2) + "/" + Mid(D5!Fecha, 5, 2) + "/" + Mid(D5!Fecha, 1, 4))
    Else
       DameFechaInicialSucursalDolares = "N"
    End If
    D5.Close
End Function
Function DameFechaInicialSucursalMonedaNacional(S As Integer) As String
    '----- Obtengo la Fecha de Inicio de la Sucursal en Moneda Nacional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " ORDER BY FechaMovimiento"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaInicialSucursalMonedaNacional = IIf(IsNull(D5!FechaMovimiento), "N", Mid(D5!FechaMovimiento, 7, 2) + "/" + Mid(D5!FechaMovimiento, 5, 2) + "/" + Mid(D5!FechaMovimiento, 1, 4))
    Else
       DameFechaInicialSucursalMonedaNacional = "N"
    End If
    D5.Close
End Function
Function DameFondoFijoCaja(T As String) As Double
    '----- Obtengo El Fondo Fijo de Caja
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       If T = "MONEDA NACIONAL" Then
          DameFondoFijoCaja = IIf(IsNull(D5!SaldoInicialCaja), 0, D5!SaldoInicialCaja)
       Else
          DameFondoFijoCaja = IIf(IsNull(D5!FondoFijoDolares), 0, D5!FondoFijoDolares)
       End If
    Else
       DameFondoFijoCaja = 0
    End If
End Function
Function DameFondoFijoDolares(S As Integer, F As String) As Double
    '----- Obtengo el Fondo Fijo de Caja en Dólares
    Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & S & " AND " & _
                                                 "Fecha = '" & F & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFondoFijoDolares = IIf(IsNull(D5!FondoFijo), 0, D5!FondoFijo)
    Else
       DameFondoFijoDolares = 0
    End If
End Function
Function DameSaldoFinalDolares(S As Integer, F As String) As Double
    '----- Obtengo el Saldo Final en Dólares
    Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & S & " AND " & _
                                                 "Fecha = '" & F & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoFinalDolares = IIf(IsNull(D5!SaldoFinal), 0, D5!SaldoFinal)
    Else
       DameSaldoFinalDolares = 0
    End If
End Function
Function DameSaldoFinalMonedaNacional(S As Integer, F As String) As Double
    '----- Obtengo el Saldo Final en Moneda Nacional
    Sql = "SELECT * FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & S & " AND " & _
                                                        "Fecha = '" & F & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoFinalMonedaNacional = IIf(IsNull(D5!SaldoFinal), 0, D5!SaldoFinal)
    Else
       DameSaldoFinalMonedaNacional = 0
    End If
End Function
Function DameSaldoInicialMonedaNacionalARCHIVO(S As Integer, F As String) As Double
    '----- Obtengo el Saldo Inicial en Moneda Nacional de Archivo
    Sql = "SELECT * FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & S & " AND " & _
                                                        "Fecha = '" & F & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoInicialMonedaNacionalARCHIVO = IIf(IsNull(D5!SaldoInicial), 0, D5!SaldoInicial)
    Else
       DameSaldoInicialMonedaNacionalARCHIVO = 0
    End If
End Function
Function DameSaldoInicialDolaresARCHIVO(S As Integer, F As String) As Double
    '----- Obtengo el Saldo Inicial en Dólares de Archivo
    Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & S & " AND " & _
                                                 "Fecha = '" & F & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoInicialDolaresARCHIVO = IIf(IsNull(D5!SaldoInicial), 0, D5!SaldoInicial)
    Else
       DameSaldoInicialDolaresARCHIVO = 0
    End If
End Function
Function DameSaldoFinalCapitalCartera(S As Integer, F As String, C As Integer) As Double
    Dim D5 As ADODB.Recordset
    '----- Obtengo el Saldo Final de Capital en Moneda Nacional
    If C = 0 Then
       Sql = "SELECT  Sum(CapitalPrestamos) AS SumaCapitalPrestamos, " & _
                     "Sum(CapitalPagos) AS SumaCapitalPagos, " & _
                     "Sum(InteresPrestamos) AS SumaInteresPrestamos, " & _
                     "Sum(InteresPagos) AS SumaInteresPagos FROM SICAESaldosCartera WHERE NoSucursal = " & S & " AND " & _
                                                                                         "Fecha = '" & F & "'"
    Else
       Sql = "SELECT  Sum(CapitalPrestamos) AS SumaCapitalPrestamos, " & _
                     "Sum(CapitalPagos) AS SumaCapitalPagos, " & _
                     "Sum(InteresPrestamos) AS SumaInteresPrestamos, " & _
                     "Sum(InteresPagos) AS SumaInteresPagos FROM SICAESaldosCartera WHERE NoSucursal = " & S & " AND " & _
                                                                                         "Fecha = '" & F & "' AND " & _
                                                                                         "NoCategoria = " & C
    End If
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoFinalCapitalCartera = IIf(IsNull(D5!SumaCapitalPrestamos), 0, D5!SumaCapitalPrestamos) - IIf(IsNull(D5!SumaCapitalPagos), 0, D5!SumaCapitalPagos)
    Else
       DameSaldoFinalCapitalCartera = 0
    End If
End Function
Function DameSaldoFinalInteresCartera(S As Integer, F As String, C As Integer) As Double
    Dim D5 As ADODB.Recordset
    '----- Obtengo el Saldo Final de Interes en Moneda Nacional
    If C = 0 Then
       Sql = "SELECT  Sum(CapitalPrestamos) AS SumaCapitalPrestamos, " & _
                     "Sum(CapitalPagos) AS SumaCapitalPagos, " & _
                     "Sum(InteresPrestamos) AS SumaInteresPrestamos, " & _
                     "Sum(InteresPagos) AS SumaInteresPagos FROM SICAESaldosCartera WHERE NoSucursal = " & S & " AND " & _
                                                                                         "Fecha = '" & F & "'"
    Else
       Sql = "SELECT  Sum(CapitalPrestamos) AS SumaCapitalPrestamos, " & _
                     "Sum(CapitalPagos) AS SumaCapitalPagos, " & _
                     "Sum(InteresPrestamos) AS SumaInteresPrestamos, " & _
                     "Sum(InteresPagos) AS SumaInteresPagos FROM SICAESaldosCartera WHERE NoSucursal = " & S & " AND " & _
                                                                                         "Fecha = '" & F & "' AND " & _
                                                                                         "NoCategoria = " & C
    End If
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoFinalInteresCartera = IIf(IsNull(D5!SumaInteresPrestamos), 0, D5!SumaInteresPrestamos) - IIf(IsNull(D5!SumaInteresPagos), 0, D5!SumaInteresPagos)
    Else
       DameSaldoFinalInteresCartera = 0
    End If
End Function
Function DameFechaLiquidacionFijos(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Liquidación de la Boleta de Pago como si fuera Tradicional
    Sql = "SELECT * FROM SICAEPagosAcumulados WHERE NoSucursal = " & S & " AND " & _
                                                   "FolioBoleta = " & F & " AND " & _
                                                   "TipoPago = 7 AND " & _
                                                   "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaLiquidacionFijos = IIf(IsNull(D5!FechaMovimiento), "N", Mid(D5!FechaMovimiento, 7, 2) + "/" + Mid(D5!FechaMovimiento, 5, 2) + "/" + Mid(D5!FechaMovimiento, 1, 4))
       CantidadPASO = IIf(IsNull(D5!ImportePagado), 0, D5!ImportePagado)
    Else
       DameFechaLiquidacionFijos = "N"
    End If
End Function
Function DameFechaLiquidacionTradicional(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Liquidación de la Boleta de Tradicional
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "TipoMovimiento = 4 AND " & _
                                                   "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaLiquidacionTradicional = IIf(IsNull(D5!FechaMovimiento), "N", Mid(D5!FechaMovimiento, 7, 2) + "/" + Mid(D5!FechaMovimiento, 5, 2) + "/" + Mid(D5!FechaMovimiento, 1, 4))
    Else
       DameFechaLiquidacionTradicional = "N"
    End If
End Function
Function DameFechaReestructuraPrestamo(S As Integer, F As Long) As String
    '----- Obtengo Fecha de Liquidación por REESTRUCTURA DE PRESTAMO de una Boleta en Específico
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaReestructuraPrestamo = IIf(IsNull(D5!FechaBoleta), "N", D5!FechaBoleta)
    Else
       DameFechaReestructuraPrestamo = "N"
    End If
    D5.Close
End Function
Function DameFechaCambioPlanPago(S As Integer, F As Long) As String
    '----- Obtengo Fecha de Liquidación por Cambio de Plan de Pago de una Boleta en Específico
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasCanceladasVirtual WHERE NoSucursal = " & S & " AND " & _
                                                            "FolioOriginal = " & F & " AND " & _
                                                            "Estatus = 'A'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaCambioPlanPago = IIf(IsNull(D5!FechaCancelada), "N", D5!FechaCancelada)
    Else
       DameFechaCambioPlanPago = "N"
    End If
    D5.Close
End Function
Function DameFechaCambiateTradicional(S As Integer, F As Long) As String
    '----- Obtengo Fecha de Liquidación por Cambio de Plan de Pago de una Boleta en Específico
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasCambiateTradicional WHERE NoSucursal = " & S & " AND " & _
                                                              "FolioBoleta = " & F & " AND " & _
                                                              "Estatus = 'A'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaCambiateTradicional = IIf(IsNull(D5!FechaCambiate), "N", D5!FechaCambiate)
    Else
       DameFechaCambiateTradicional = "N"
    End If
    D5.Close
End Function
Function DameFolioNuevoCambioPlanPago(S As Integer, F As Long) As Long
    '----- Obtengo Folio Nuevo por Cambio de Plan de Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasCanceladasVirtual WHERE NoSucursal = " & S & " AND " & _
                                                            "FolioOriginal = " & F & " AND " & _
                                                            "Estatus = 'A'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioNuevoCambioPlanPago = IIf(IsNull(D5!FolioNuevo), 0, D5!FolioNuevo)
    Else
       DameFolioNuevoCambioPlanPago = 0
    End If
    D5.Close
End Function
Function DameFechaAbonoCapitalTradicional(S As Integer, F As Long) As String
    '----- Obtengo Fecha de Liquidación por Abono a Capital de Tradicional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasTradicional.NoSucursal, SICAEBoletasTradicional.Folio, SICAEBoletasTradicional.Estatus, SICAEMovimientosCaja.FechaMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
          "WHERE SICAEBoletasTradicional.NoSucursal = " & S & " AND " & _
                "SICAEBoletasTradicional.Folio = " & F & " AND " & _
                "SICAEBoletasTradicional.Estatus = 'AC'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaAbonoCapitalTradicional = IIf(IsNull(D5!FechaMovimiento), "N", D5!FechaMovimiento)
    Else
       DameFechaAbonoCapitalTradicional = "N"
    End If
    D5.Close
End Function
Function DameFechaCambiatePagos(S As Integer, F As Long) As String
    '----- Obtengo Fecha de Liquidación por Cambiate a Pagos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasTradicional.NoSucursal, SICAEBoletasTradicional.Folio, SICAEBoletasTradicional.Estatus, SICAEMovimientosCaja.FechaMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
          "WHERE SICAEBoletasTradicional.NoSucursal = " & S & " AND " & _
                "SICAEBoletasTradicional.Folio = " & F & " AND " & _
                "SICAEBoletasTradicional.Estatus = 'CF'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaCambiatePagos = IIf(IsNull(D5!FechaMovimiento), "N", D5!FechaMovimiento)
    Else
       DameFechaCambiatePagos = "N"
    End If
    D5.Close
End Function
Function DameNumeroUsuario(U As String) As Integer
    '----- Obtengo Número de Usuario en base a USUARIO
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Usuario = '" & U & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroUsuario = IIf(IsNull(D5!NoUsuario), 0, D5!NoUsuario)
    Else
       DameNumeroUsuario = 0
    End If
    D5.Close
End Function
Function DameNumeroSucursal(S As String) As Integer
    '----- Obtengo Número de Sucursal en base a Nombre
    Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & S & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroSucursal = IIf(IsNull(D5!NoSucursal), 0, D5!NoSucursal)
    Else
       DameNumeroSucursal = 0
    End If
    D5.Close
End Function
Function DameNumeroSociedad(S As String) As Integer
    '----- Obtengo Número de Sociedad en base a Nombre
    Sql = "SELECT * FROM SICAEDatosSocios WHERE NombreSocio = '" & S & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroSociedad = IIf(IsNull(D5!NoSocio), 0, D5!NoSocio)
    Else
       DameNumeroSociedad = 0
    End If
    D5.Close
End Function
Function DameSucursal(S As Integer) As String
    '----- Obtengo Nombre de Sucursal
    Sql = "SELECT * FROM SICAEDatosSucursales WHERE NoSucursal = " & S
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSucursal = IIf(IsNull(D5!NombreSucursal), "", Trim(D5!NombreSucursal))
    Else
       DameSucursal = 0
    End If
    D5.Close
End Function
Function DameNumeroMoneda(C As String) As Integer
    '----- Obtengo Número de Tipo de Moneda
    Sql = "SELECT * FROM SICAECatalogoOroPlata WHERE Descripcion = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroMoneda = IIf(IsNull(D5!NoTipo), 0, D5!NoTipo)
    Else
       DameNumeroMoneda = 0
    End If
    D5.Close
End Function
Function DameConsecutivoSiguienteOroPlata() As Integer
    '----- Obtengo Consecutivo de Detalle de Oro y Plata
    Sql = "SELECT Max(Consecutivo) AS Maximo FROM CompraMonedasBUFFER"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConsecutivoSiguienteOroPlata = IIf(IsNull(D5!Maximo), 1, D5!Maximo + 1)
    Else
       DameConsecutivoSiguienteOroPlata = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteMoneda(S As Integer) As Long
    '----- Obtengo Número de Folio de Compra de Oro y Plata
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Folio) AS Ultimo FROM SICAEOroPlataGeneral WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteMoneda = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteMoneda = 1
    End If
    D5.Close
End Function
Function DameNombreTipoMoneda(M As Integer) As String
    '----- Obtengo Nombre del Tipo de Moneda
    Sql = "SELECT * FROM SICAECatalogoOroPlata WHERE NoTipo = " & M
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreTipoMoneda = IIf(IsNull(D5!Descripcion), "", Trim(D5!Descripcion))
    Else
       DameNombreTipoMoneda = ""
    End If
    D5.Close
End Function
Function DameCotiazacionDolar(S As Integer) As String
    '----- Obtengo La Cotización del Dólar
    Sql = "SELECT * FROM SICAECotizacionDolares WHERE NoSucursal = " & S
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCotiazacionDolar = "Cotización del Dólar" & Salto & _
                              "Compra: " & IIf(IsNull(D5!Compra), "$0.00", Format(D5!Compra, "$###,##0.00")) & Salto & _
                              "Venta: " & IIf(IsNull(D5!Venta), "$0.00", Format(D5!Venta, "$###,##0.00"))
    Else
       DameCotiazacionDolar = ""
    End If
    D5.Close
End Function
Function DameNombreDatosSucursal(S As Integer) As String
    '----- Obtengo Nombre de los Datos de la Sucursal
    Sql = "SELECT * FROM SICAEDatosSucursales WHERE NoSucursal = " & S
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreDatosSucursal = IIf(IsNull(D5!NombreSucursal), "", Trim(D5!NombreSucursal))
    Else
       DameNombreDatosSucursal = ""
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteDolares(S As Integer) As Long
    '----- Obtengo Número de Folio de Dólares Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Folio) AS Ultimo FROM SICAEDolares WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteDolares = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteDolares = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteBloqueo(S As Integer) As Long
    '----- Obtengo Número de Folio de Boleta Siguiente Bloqueada
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Folio) AS Ultimo FROM SICAEBoletasBloqueadas WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteBloqueo = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteBloqueo = 1
    End If
    D5.Close
End Function
Function ExisteBloqueo(S As Integer, F As Long) As String
    '----- Verifico si la Boleta esta Bloqueada
    Sql = "SELECT * FROM SICAEBoletasBloqueadas WHERE NoSucursal = " & S & " AND " & _
                                                     "FolioBoleta = " & F & " AND " & _
                                                     "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExisteBloqueo = "S"
       BloqueoPASO = IIf(IsNull(D5!Motivo), "", D5!Motivo)
    Else
       ExisteBloqueo = "N"
       BloqueoPASO = ""
    End If
    D5.Close
End Function
Function DameNumeroVendedor(V As String) As Integer
    '----- Obtengo Número de Vendedor en base a Nombre del mismo
    Sql = "SELECT * FROM SICAECatalogoVendedores WHERE NombreVendedor = '" & V & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroVendedor = IIf(IsNull(D5!NoVendedor), 0, D5!NoVendedor)
    Else
       DameNumeroVendedor = 0
    End If
    D5.Close
End Function
Function EsNotaConBrillanteria(S As Integer, F As Long) As String
    '----- Verifico si es una Nota con Brillanteria
    Sql = "SELECT * FROM SICAEVentasJoyeriaDetalle WHERE NoSucursal = " & S & " AND " & _
                                                        "FolioRemision = " & F & " AND " & _
                                                        "NoCategoriaJoyeria = 10"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       EsNotaConBrillanteria = "S"
    Else
       EsNotaConBrillanteria = "N"
    End If
    D5.Close
End Function
Function DameInventarioReal(S As Integer, C1 As Integer, C2 As Integer) As Double
    '----- Obtengo Inventario Real de Joyería
    Sql = "SELECT * FROM SICAEInventarioRealJoyeria WHERE NoSucursal = " & S & " AND " & _
                                                         "NoCategoriaJoyeria = " & C1 & " AND " & _
                                                         "NoClasificacion = " & C2
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameInventarioReal = IIf(IsNull(D5!Cantidad), 0, D5!Cantidad)
    Else
       DameInventarioReal = 0
    End If
    D5.Close
End Function
Function DameInventarioFisico(S As Integer, F As String, C1 As Integer, C2 As Integer) As Double
    '----- Obtengo Inventario Físico de Joyería en una Fecha Específica
    Sql = "SELECT * FROM SICAEInventarioFisicoJoyeria WHERE NoSucursal = " & S & " AND " & _
                                                           "Fecha = '" & F & "' AND " & _
                                                           "NoCategoriaJoyeria = " & C1 & " AND " & _
                                                           "NoClasificacion = " & C2
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameInventarioFisico = IIf(IsNull(D5!Cantidad), 0, D5!Cantidad)
    Else
       DameInventarioFisico = 0
    End If
    D5.Close
End Function
Function DameModoPago(M As String) As String
    '----- Obtengo Descripción del Modo de Pago
    Select Case M
           Case Is = "C"
                DameModoPago = "CONTADO"
           Case Is = "V"
                DameModoPago = "VOUCHER"
           Case Is = "D"
                DameModoPago = "DEBITO"
           Case Is = "M"
                DameModoPago = "MIXTO"
    End Select
End Function
Function DameNumeroClienteBoletinadoSiguiente() As Double
    '----- Obtengo Número de Cliente Boletinado Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoCliente) AS Ultimo FROM SICAECatalogoClientesBoletinados"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroClienteBoletinadoSiguiente = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroClienteBoletinadoSiguiente = 1
    End If
    D5.Close
End Function
Function EsClienteBoletinado(C As String) As String
    '----- Verifico si es un Cliente Boletinado
    Sql = "SELECT * FROM SICAECatalogoClientesBoletinados WHERE NombreCliente = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       EsClienteBoletinado = "S" + IIf(IsNull(D5!Observacion), "", D5!Observacion)
    Else
       EsClienteBoletinado = "N"
    End If
    D5.Close
End Function
Function HayPagosMayores(S As Integer, F As Long, P As Integer) As String
    '----- Verifico si hay pagos realizados mas adelante de uno en especifico
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "NoPago > " & P & " AND " & _
                                                   "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       HayPagosMayores = "SI"
    Else
       HayPagosMayores = "NO"
    End If
    D5.Close
End Function
Function DameEstatusTradicional(S As Integer, F As Long, R As Integer) As String
    '----- Obtengo Estatus del Pago a Cancelar
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                      "Folio = " & F & " AND " & _
                                                      "Refrendo = " & R
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameEstatusTradicional = IIf(IsNull(D5!Estatus), "*", D5!Estatus)
    Else
       DameEstatusTradicional = "*"
    End If
    D5.Close
End Function
Function DameUsuarioTradicional(S As Integer, F As Long, R As Integer) As String
    '----- Obtengo Estatus del Pago a Cancelar
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "NoPago = " & R
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameUsuarioTradicional = IIf(IsNull(D5!NoUsuario), "", DameUsuario(D5!NoUsuario))
    Else
       DameUsuarioTradicional = ""
    End If
    'D5.Close
End Function
Function ExisteInventarioJoyeria(S As Integer, Cat As Integer, Clas As Integer) As String
    '----- Verifico si hay Inventario de Joyería
    Sql = "SELECT * FROM SICAEInventarioRealJoyeria WHERE NoSucursal = " & S & " AND " & _
                                                         "NoCategoriaJoyeria = " & Cat & " AND " & _
                                                         "NoClasificacion = " & Clas
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExisteInventarioJoyeria = "SI"
    Else
       ExisteInventarioJoyeria = "NO"
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteCorteBilleteDLLS(S As Integer) As Long
    '----- Obtengo Número de Folio de Corte de Billete de Dólares
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Folio) AS Ultimo FROM SICAECortesBilleteDolares WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteCorteBilleteDLLS = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteCorteBilleteDLLS = 1
    End If
    D5.Close
End Function
Function DameImportePagadoJoyeriaEnajenados(S As Integer, N As Long) As Double
    '----- Obtengo el Importe de los Pagos Realizados en Venta de Joyería ENAJENADOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) as SImporte FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & S & " AND " & _
                                                                             "FolioRemision = " & N & " AND " & _
                                                                             "Estatus = 'E'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameImportePagadoJoyeriaEnajenados = IIf(IsNull(D5!SImporte), 0, D5!SImporte)
    Else
       DameImportePagadoJoyeriaEnajenados = 0
    End If
    D5.Close
End Function
Function GeneraTablaAmortizacion(PVPeriodos As Integer, PVFecha As String, PVPromocion As Integer, PVPeriodo As Integer, _
                                 PVFestivo As String, PVIva As Integer, PVSucursal As Integer, PVFolio As Long, _
                                 PVPagos As Double, PVUltimoPago As Double, PVPrestamo As Double, PVRate As Double, PVSimula As String, _
                                 CP1 As Double, CP2 As Double, CP3 As Double, CP4 As Double, CP5 As Double) As String
    '----- Generación de la Tabla de Amortización de PAGOS
    Dim PIPagos As Integer
    Dim PVFechaVencimiento As Date
    Dim PVInteresAmortizacion As Double
    Dim PVCapitalAmortizacion As Double
    Dim PVImporteInteresSinIVA As Double
    Dim PVImporteIVAInteres As Double
    Dim PVSaldoInicial As Double
    Dim PVSaldoFinal As Double
    Dim PVVencimientos As String
    Dim PVSumaCapital As Double
    Dim PVSumaInteres As Double
    Dim PVSumaPagos As Double
    Dim PVDias(7) As String
    Dim ACInteresTotal As Double
    Dim ACRAlmacenaje As Double
    Dim ACRAdministracion As Double
    Dim ACRCustodia As Double
    Dim ACRInteresDividido As Double
    Dim ACRIvaInteres As Double
    Dim ACAlmacenaje As Double
    Dim ACAdministracion As Double
    Dim ACCustodia As Double
    Dim ACInteresDividido As Double
    Dim ACIvaInteres As Double
    '----- Días de la Semana
    PVDias(1) = "Domingo"
    PVDias(2) = "Lunes"
    PVDias(3) = "Martes"
    PVDias(4) = "Míercoles"
    PVDias(5) = "Jueves"
    PVDias(6) = "Viernes"
    PVDias(7) = "Sábado"
    '----- Inicializo Valores
    PVVencimientos = ""
    If PVSimula = "S" Then
       PVVencimientos = PVVencimientos + " No.   Fecha                    Saldo                               Saldo               " + Salto
       PVVencimientos = PVVencimientos + " Pago  Vencimiento    Día      Inicial     Capital    Comisión      Final    Pagos      " + Salto
       PVVencimientos = PVVencimientos + " ----- ----------- --------- ----------- ----------- ----------- ----------- -----------" + Salto
    End If
    PVSaldoInicial = PVPrestamo
    PVSumaCapital = 0: PVSumaInteres = 0: PVSumaPagos = 0
    '----- Proceso de Tabla de Amortización
    For PIPagos = 1 To PVPeriodos
        '----- Obtengo Fecha de Vencimiento del Pago
        PVFechaVencimiento = DameFechaVencimiento(CDate(PVFecha) + PVPromocion, PIPagos, PVPeriodo, PVFestivo)
        '----- Separo Interés y Capital
        If PIPagos = PVPeriodos Then
           PVInteresAmortizacion = Val(Format(PVSaldoInicial * PVRate, "00000000000000.00"))
           PVCapitalAmortizacion = Val(Format(PVUltimoPago - PVInteresAmortizacion, "00000000000000.00"))
           PVSumaPagos = Val(Format(PVSumaPagos + PVUltimoPago, "00000000000000.00"))
        Else
           PVInteresAmortizacion = Val(Format(PVSaldoInicial * PVRate, "00000000000000.00"))
           PVCapitalAmortizacion = Val(Format(PVPagos - PVInteresAmortizacion, "00000000000000.00"))
           PVSumaPagos = Val(Format(PVSumaPagos + PVPagos, "00000000000000.00"))
        End If
        '----- Calculo Iva del Interes de Pago
        PVImporteInteresSinIVA = Val(Format(PVInteresAmortizacion / (1 + (PVIva / 100)), "0000000000000.00"))
        '----- Calculo Iva del Interes de Pago
        PVImporteIVAInteres = Val(Format(PVImporteInteresSinIVA * (PVIva / 100), "0000000000000.00"))
        '----- Calculo Saldo Final
        PVSaldoFinal = Val(Format(PVSaldoInicial - PVCapitalAmortizacion, "00000000000000.00"))
        '----- Ajusto Capital con Diferencia
        If PIPagos = PVPeriodos Then
           If PVSaldoFinal >= 0 Then
              PVCapitalAmortizacion = Val(Format(PVCapitalAmortizacion + PVSaldoFinal, "00000000000000.00"))
              PVInteresAmortizacion = Val(Format(PVInteresAmortizacion - PVSaldoFinal, "00000000000000.00"))
           Else
              PVCapitalAmortizacion = Val(Format(PVCapitalAmortizacion - Abs(PVSaldoFinal), "00000000000000.00"))
              PVInteresAmortizacion = Val(Format(PVInteresAmortizacion + Abs(PVSaldoFinal), "00000000000000.00"))
           End If
           PVSaldoFinal = Val(Format(PVSaldoInicial - PVCapitalAmortizacion, "00000000000000.00"))
        End If
        '----- Acumulo Capital e Interés
        PVSumaCapital = Val(Format(PVSumaCapital + PVCapitalAmortizacion, "00000000000000.00"))
        PVSumaInteres = Val(Format(PVSumaInteres + PVInteresAmortizacion, "00000000000000.00"))
        '----- Guardo Pago Real
        If PVSimula = "R" Then
           '------ Calculo Intereses a Dividir
           ACInteresTotal = Val(Format((PVInteresAmortizacion / PVCapitalAmortizacion) * 100, "0000000000000.00"))
           '----- Calculo Porcentajes para Aplicar al TOTAL de Intereses
           ACRAlmacenaje = Val(Format(ACInteresTotal * (CP1 / 100), "0000000000000.00"))
           ACRAdministracion = Val(Format(ACInteresTotal * (CP2 / 100), "0000000000000.00"))
           ACRCustodia = Val(Format(ACInteresTotal * (CP3 / 100), "0000000000000.00"))
           ACRInteresDividido = Val(Format(ACInteresTotal * (CP4 / 100), "0000000000000.00"))
           ACRIvaInteres = Val(Format(ACInteresTotal * (CP5 / 100), "0000000000000.00"))
           '----- Divido Intereses TOTALES REALES
           ACAlmacenaje = Val(Format(PVCapitalAmortizacion * (ACRAlmacenaje / 100), "0000000000000.00"))
           ACAdministracion = Val(Format(PVCapitalAmortizacion * (ACRAdministracion / 100), "0000000000000.00"))
           ACCustodia = Val(Format(PVCapitalAmortizacion * (ACRCustodia / 100), "0000000000000.00"))
           ACInteresDividido = Val(Format(PVCapitalAmortizacion * (ACRInteresDividido / 100), "0000000000000.00"))
           ACIvaInteres = Val(Format(PVCapitalAmortizacion * (ACRIvaInteres / 100), "0000000000000.00"))
           '----- Ajusto Diferencia en Almacenaje
           ACAlmacenaje = ACAlmacenaje + Val(Format((PVInteresAmortizacion - (ACAlmacenaje + ACAdministracion + ACCustodia + ACInteresDividido + ACIvaInteres)), "00000000000000.00"))
           '----- Inserto Datos en PAGOS Desglosados
           Sql = "INSERT INTO SICAEPagosFijos(NoSucursal, Folio, NoPago, FechaVencimiento, SaldoInicial, Interes, InteresSinIVA, IVAInteres, Capital, SaldoFinal, PagoFijo, Estatus, FechaAlta, PAlmacenaje, PAdministracion, PCustodia, PInteresDividido, PIvaInteres) " & _
                 "VALUES(" & PVSucursal & ", " & PVFolio & ", " & PIPagos & ", '" & Format(PVFechaVencimiento, "yyyymmdd") & "', " & PVSaldoInicial & ", " & PVInteresAmortizacion & ", " & PVImporteInteresSinIVA & ", " & PVImporteIVAInteres & ", " & PVCapitalAmortizacion & ", " & PVSaldoFinal & ", " & IIf(PIPagos = PVPeriodos, PVUltimoPago, PVPagos) & ", 'PE', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                 ACAlmacenaje & ", " & ACAdministracion & ", " & ACCustodia & ", " & ACInteresDividido & ", " & ACIvaInteres & ")"
           SCONEXION.Execute (Sql)
        End If
        '----- Construyo Vencimientos
        If PVSimula = "R" Then
           '----- Real
           PVVencimientos = PVVencimientos + " " + Format(PIPagos, "00") + "/" + Format(PVPeriodos, "00") + " " + Format(PVFechaVencimiento, "dd-mmm-yyyy") + " " + AjustaDer(Format(IIf(PIPagos = PVPeriodos, PVUltimoPago, PVPagos), "$###,##0.00"), 11) + Salto
        End If
        If PVSimula = "S" Then
           '----- Simulación
           PVVencimientos = PVVencimientos + " " + Format(PIPagos, "00") + "/" + Format(PVPeriodos, "00") + " " + _
                                                   Format(PVFechaVencimiento, "dd-mmm-yyyy") + " " + _
                                                   AjustaIzq(PVDias(Weekday(PVFechaVencimiento)), 9) + " " + _
                                                   AjustaDer(Format(PVSaldoInicial, "$###,##0.00"), 11) + " " + _
                                                   AjustaDer(Format(PVCapitalAmortizacion, "$###,##0.00"), 11) + " " + _
                                                   AjustaDer(Format(PVInteresAmortizacion, "$###,##0.00"), 11) + " " + _
                                                   AjustaDer(Format(PVSaldoFinal, "$###,##0.00"), 11) + " " + _
                                                   AjustaDer(Format(IIf(PIPagos = PVPeriodos, PVUltimoPago, PVPagos), "$###,##0.00"), 11) + Salto
        End If
        '----- Calculo Nuevo Saldo Inicial
        PVSaldoInicial = PVSaldoFinal
    Next PIPagos
    If PVSimula = "S" Then
       '----- Pongo Totales
       PVVencimientos = PVVencimientos + " ----- ----------- --------- ----------- ----------- ----------- ----------- -----------" + Salto
       PVVencimientos = PVVencimientos + "                                         " + AjustaDer(Format(PVSumaCapital, "$###,##0.00"), 11) + " " + _
                                                                                     AjustaDer(Format(PVSumaInteres, "$###,##0.00"), 11) + "             " + _
                                                                                     AjustaDer(Format(PVSumaPagos, "$###,##0.00"), 11)
    End If
    '----- Traspaso Valores
    GeneraTablaAmortizacion = PVVencimientos
End Function
Function DameUltimoPagosFijo(VP As Double, VR As Double, VPag As Double, VPer As Integer) As Double
    Dim VSaldoFinal As Double
    Dim VInteresAmortizacion As Double
    Dim VCapitalAmortizacion As Double
    '----- Corro Tabla de Amortización para Obtener Ultimo Pago
    VSaldoFinal = VP
    For I = 1 To VPer
        '----- Aplico Porcentaje
        VInteresAmortizacion = Val(Format(VSaldoFinal * VR, "0000000000000.00"))
        VCapitalAmortizacion = Val(Format(VPag - VInteresAmortizacion, "0000000000000.00"))
        VSaldoFinal = Val(Format(VSaldoFinal - VCapitalAmortizacion, "0000000000000.00"))
    Next I
    DameUltimoPagosFijo = Round((VInteresAmortizacion + VCapitalAmortizacion) + VSaldoFinal, 0)
End Function
Function NumeroFolio(Texto As String) As String
    Dim Vector(10) As Long
    Dim X As Long
    Texto = Format(Texto, "0000000000")
    Vector(1) = Mid(Texto, 1, 1) * 215
    Vector(2) = Mid(Texto, 2, 1) * 827
    Vector(3) = Mid(Texto, 3, 1) * 139
    Vector(4) = Mid(Texto, 4, 1) * 542
    Vector(5) = Mid(Texto, 5, 1) * 351
    Vector(6) = Mid(Texto, 6, 1) * 466
    Vector(7) = Mid(Texto, 7, 1) * 793
    Vector(8) = Mid(Texto, 8, 1) * 284
    Vector(9) = Mid(Texto, 9, 1) * 698
    Vector(10) = Mid(Texto, 10, 1) * 105
    X = Vector(1) + Vector(2) + Vector(3) + Vector(4) + Vector(5) + Vector(6) + Vector(7) + Vector(8) + Vector(9) + Vector(10)
    NumeroFolio = Format(X, "00000")
End Function
Function DamePagadoJoyeria(S As Integer, N As Long) As Double
    '----- Obtengo el Importe de los Pagos Realizados en Venta de Joyería TOTAL
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) as SImporte FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & S & " AND " & _
                                                                             "FolioRemision = " & N
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DamePagadoJoyeria = IIf(IsNull(D5!SImporte), 0, D5!SImporte)
    Else
       DamePagadoJoyeria = 0
    End If
    D5.Close
End Function
Function ClaveDinamica(F As String, NS As String)
    '----- Función de la Generación de la Clave Dinámica
    Dim Letra1(7) As String
    Dim Letra2(7) As String
    Dim ValoresLetra(11) As Long
    Dim DiaSemana As String
    Dim FechaDate As Date
    Dim TextoCompleto As String
    Dim VTotalLetras As Long
    Dim VSumaTexto As Long
    Dim VNumeroDinamico As Long
    '----- Inicializo Valores
    FechaDate = CDate(Mid(F, 7, 2) + "/" + Mid(F, 5, 2) + "/" + Mid(F, 1, 4))
    DiaSemana = Weekday(FechaDate)
    Letra1(1) = "G"
    Letra1(2) = "M"
    Letra1(3) = "A"
    Letra1(4) = "Z"
    Letra1(5) = "C"
    Letra1(6) = "D"
    Letra1(7) = "B"
    Letra2(1) = "S"
    Letra2(2) = "E"
    Letra2(3) = "L"
    Letra2(4) = "P"
    Letra2(5) = "V"
    Letra2(6) = "N"
    Letra2(7) = "X"
    TextoCompleto = NS + F
    '----- Calculo Suma de Texto
    VSumaTexto = Val(Mid(TextoCompleto, 1, 1)) + _
                 Val(Mid(TextoCompleto, 2, 1)) + _
                 Val(Mid(TextoCompleto, 3, 1)) + _
                 Val(Mid(TextoCompleto, 4, 1)) + _
                 Val(Mid(TextoCompleto, 5, 1)) + _
                 Val(Mid(TextoCompleto, 6, 1)) + _
                 Val(Mid(TextoCompleto, 7, 1)) + _
                 Val(Mid(TextoCompleto, 8, 1)) + _
                 Val(Mid(TextoCompleto, 9, 1)) + _
                 Val(Mid(TextoCompleto, 10, 1)) + _
                 Val(Mid(TextoCompleto, 11, 1))
    '----- Calculo Valores de Letras
    ValoresLetra(1) = (Val(Mid(TextoCompleto, 1, 1)) + 1) * 12
    ValoresLetra(2) = (Val(Mid(TextoCompleto, 2, 1)) + 11) * 14
    ValoresLetra(3) = (Val(Mid(TextoCompleto, 3, 1)) + 2) * 16
    ValoresLetra(4) = (Val(Mid(TextoCompleto, 4, 1)) + 10) * 18
    ValoresLetra(5) = (Val(Mid(TextoCompleto, 5, 1)) + 3) * 20
    ValoresLetra(6) = (Val(Mid(TextoCompleto, 6, 1)) + 9) * 22
    ValoresLetra(7) = (Val(Mid(TextoCompleto, 7, 1)) + 4) * 21
    ValoresLetra(8) = (Val(Mid(TextoCompleto, 8, 1)) + 8) * 19
    ValoresLetra(9) = (Val(Mid(TextoCompleto, 9, 1)) + 5) * 17
    ValoresLetra(10) = (Val(Mid(TextoCompleto, 10, 1)) + 7) * 15
    ValoresLetra(11) = (Val(Mid(TextoCompleto, 11, 1)) + 6) * 13
    '----- Calculo Valor Total de Letras
    VTotalLetras = ValoresLetra(1) + _
                   ValoresLetra(2) + _
                   ValoresLetra(3) + _
                   ValoresLetra(4) + _
                   ValoresLetra(5) + _
                   ValoresLetra(6) + _
                   ValoresLetra(7) + _
                   ValoresLetra(8) + _
                   ValoresLetra(9) + _
                   ValoresLetra(10) + _
                   ValoresLetra(11)
    '----- Calculo Número Dinamico
    VNumeroDinamico = (VTotalLetras * 32) + VSumaTexto
    '----- Determino Clave Dinámica Final
    ClaveDinamica = Letra1(DiaSemana) + Trim(Str(VNumeroDinamico)) + Letra2(DiaSemana)
End Function
Function DameNumeroCancelacionSiguiente(S As Integer) As Long
    '----- Obtengo Número de Cancelación de Pagos Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoCancelacion) AS Ultimo FROM SICAEPagosCancelados WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroCancelacionSiguiente = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroCancelacionSiguiente = 1
    End If
    D5.Close
End Function
Function DameCotizacionDolarCompraVenta(S As Integer, T As String) As Double
    '----- Obtengo La Cotización del Dólar
    Sql = "SELECT * FROM SICAECotizacionDolares WHERE NoSucursal = " & S
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       If T = "COMPRA" Then
          DameCotizacionDolarCompraVenta = IIf(IsNull(D5!Compra), 0, D5!Compra)
       Else
          DameCotizacionDolarCompraVenta = IIf(IsNull(D5!Venta), 0, D5!Venta)
       End If
    Else
       DameCotizacionDolarCompraVenta = 0
    End If
    D5.Close
End Function
Function DameNombreEmpresa(E As Integer) As String
    '----- Obtengo Nombre de la Empresa
    Sql = "SELECT * FROM SICAECatalogoEmpresas WHERE NoEmpresa = " & E
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreEmpresa = IIf(IsNull(D5!NombreEMPRESA), "", Trim(D5!NombreEMPRESA))
    Else
       DameNombreEmpresa = ""
    End If
    D5.Close
End Function
Function DameNumeroEmpresa(E As String) As Integer
    '----- Obtengo Número de la Empresa
    Sql = "SELECT * FROM SICAECatalogoEmpresas WHERE NombreEmpresa = '" & E & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroEmpresa = IIf(IsNull(D5!NoEmpresa), 0, D5!NoEmpresa)
    Else
       DameNumeroEmpresa = 0
    End If
    D5.Close
End Function
Function DameDescripcionClasificacion(C As Integer) As String
    '----- Obtengo Descripción de la Clasificacion
    Sql = "SELECT * FROM SICAECatalogoClasificaciones WHERE NoClasificacion = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameDescripcionClasificacion = IIf(IsNull(D5!Descripcion), "", Trim(D5!Descripcion))
    Else
       DameDescripcionClasificacion = ""
    End If
    D5.Close
End Function
Function DameNumeroClasificacion(C As String) As Integer
    '----- Obtengo Número de la Clasificacion
    Sql = "SELECT * FROM SICAECatalogoClasificaciones WHERE Descripcion = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroClasificacion = IIf(IsNull(D5!NoClasificacion), 0, D5!NoClasificacion)
    Else
       DameNumeroClasificacion = 0
    End If
    D5.Close
End Function
Function DameDescripcionSubClasificacion(C As Integer, S As Integer) As String
    '----- Obtengo Descripción de la Sub Clasificacion
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & C & " AND " & _
                                                              "NoSubClasificacion = " & S
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameDescripcionSubClasificacion = IIf(IsNull(D5!Descripcion), "", Trim(D5!Descripcion))
    Else
       DameDescripcionSubClasificacion = ""
    End If
    D5.Close
End Function
Function DameDescripcionUnidadMedida(C As Integer) As String
    '----- Obtengo Descripción de la Unidad de Medida
    Sql = "SELECT * FROM SICAECatalogoUnidadesMedida WHERE NoUnidadMedida = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameDescripcionUnidadMedida = IIf(IsNull(D5!Descripcion), "", Trim(D5!Descripcion))
    Else
       DameDescripcionUnidadMedida = ""
    End If
    D5.Close
End Function
Function DameNumeroUnidadMedida(C As String) As Integer
    '----- Obtengo Número de la Unidad de Medida
    Sql = "SELECT * FROM SICAECatalogoUnidadesMedida WHERE Descripcion = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroUnidadMedida = IIf(IsNull(D5!NoUnidadMedida), 0, D5!NoUnidadMedida)
    Else
       DameNumeroUnidadMedida = 0
    End If
    D5.Close
End Function
Function DameExistenciaProducto(C As Integer, S As Integer, P As Long) As Long
    '----- Obtengo Existencia del Producto
    Sql = "SELECT * FROM SICAEInventario WHERE NoClasificacion = " & C & " AND " & _
                                              "NoSubClasificacion = " & S & " AND " & _
                                              "NoCodigo = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameExistenciaProducto = IIf(IsNull(D5!Cantidad), 0, D5!Cantidad)
    Else
       DameExistenciaProducto = 0
    End If
    D5.Close
End Function
Function DameNombreProveedor(P As Integer) As String
    '----- Obtengo Nombre del Proveedor
    Sql = "SELECT * FROM SICAECatalogoProveedores WHERE NoProveedor = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreProveedor = IIf(IsNull(D5!NombreProveedor), "", Trim(D5!NombreProveedor))
    Else
       DameNombreProveedor = ""
    End If
    D5.Close
End Function
Function DameNumeroProveedor(P As String) As Integer
    '----- Obtengo Número del Proveedor
    Sql = "SELECT * FROM SICAECatalogoProveedores WHERE NombreProveedor = '" & P & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroProveedor = IIf(IsNull(D5!NombreProveedor), 0, D5!NoProveedor)
    Else
       DameNumeroProveedor = 0
    End If
    D5.Close
End Function
Function DameNombreCompletoProveedor(P As Integer) As String
    '----- Obtengo Nombre Completo del Proveedor
    Sql = "SELECT * FROM SICAECatalogoProveedores WHERE NoProveedor = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreCompletoProveedor = IIf(IsNull(D5!NombreProveedor), "", Trim(D5!NombreProveedor)) & Salto & _
                                     IIf(IsNull(D5!Calle), "", Trim(D5!Calle)) & " " & IIf(IsNull(D5!Colonia), "", Trim(D5!Colonia)) & Salto & _
                                     IIf(IsNull(D5!Municipio), "", Trim(D5!Municipio)) & " " & IIf(IsNull(D5!Estado), "", Trim(D5!Estado)) & " " & _
                                     IIf(IsNull(D5!Pais), "", Trim(D5!Pais)) & " " & IIf(IsNull(D5!CodigoPostal), "", Trim(D5!CodigoPostal))
    Else
       DameNombreCompletoProveedor = ""
    End If
    D5.Close
End Function
Function DameCostoProducto(P As Long, C As Integer, S As Integer) As Double
    '----- Obtengo Costo del Producto
    Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & C & " AND " & _
                                                     "NoSubClasificacion = " & S & " AND " & _
                                                     "NoCodigo = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCostoProducto = IIf(IsNull(D5!Costo), 0, D5!Costo)
    Else
       DameCostoProducto = 0
    End If
    D5.Close
End Function
Function DameProveedorProducto(P As Long, C As Integer, S As Integer) As Integer
    '----- Obtengo Número del Proveedor del Producto
    Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & C & " AND " & _
                                                     "NoSubClasificacion = " & S & " AND " & _
                                                     "NoCodigo = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameProveedorProducto = IIf(IsNull(D5!NoProveedor), 0, D5!NoProveedor)
    Else
       DameProveedorProducto = 0
    End If
    D5.Close
End Function
Function DamePrecioProducto(P As Long, C As Integer, S As Integer) As Double
    '----- Obtengo Precio del Producto
    Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & C & " AND " & _
                                                     "NoSubClasificacion = " & S & " AND " & _
                                                     "NoCodigo = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DamePrecioProducto = IIf(IsNull(D5!Precio), 0, D5!Precio)
    Else
       DamePrecioProducto = 0
    End If
    D5.Close
End Function
Sub AfectaInventario(S As String, B As String, NM As Long, TM As String)
    '----- Afecto al Inventario según el signo y el origen de datos
    Screen.MousePointer = 11
    Set D3 = New ADODB.Recordset
    Select Case B
           Case Is = "ORIGINAL"
                Sql = "SELECT * FROM SICAEMovimientosInventarioDetalle WHERE TipoMovimiento = '" & TM & "' AND " & _
                                                                            "NoMovimiento = " & NM & " " & _
                                                                      "ORDER BY NoCodigo"
                D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
           Case Is = "BUFFER"
                Sql = "SELECT * FROM MovimientosBUFFER ORDER BY NoCodigo"
                D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    End Select
    '----- Recorro Registros Seleccionados
    If Datavacio(D3, "") = False Then
       While Not D3.EOF
             '----- Afecto Inventario
             Set D4 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEInventario WHERE NoClasificacion = " & D3!NoClasificacion & " AND " & _
                                                       "NoSubClasificacion = " & D3!NoSubClasificacion & " AND " & _
                                                       "NoCodigo = " & D3!NoCodigo
             D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D4, "") = False Then
                '----- Se Actualiza Valor
                Select Case S
                       Case Is = "+"
                            Sql = "UPDATE SICAEInventario SET Cantidad = Cantidad + " & D3!Cantidad & " " & _
                                                         "WHERE NoClasificacion = " & D3!NoClasificacion & " AND " & _
                                                               "NoSubClasificacion = " & D3!NoSubClasificacion & " AND " & _
                                                               "NoCodigo = " & D3!NoCodigo
                            SCONEXION.Execute (Sql)
                       Case Is = "-"
                            Sql = "UPDATE SICAEInventario SET Cantidad = Cantidad - " & D3!Cantidad & " " & _
                                                         "WHERE NoClasificacion = " & D3!NoClasificacion & " AND " & _
                                                               "NoSubClasificacion = " & D3!NoSubClasificacion & " AND " & _
                                                               "NoCodigo = " & D3!NoCodigo
                            SCONEXION.Execute (Sql)
                End Select
                '----- Verifico si el Producto queda en CERO para eliminarlo del Inventario
                Sql = "DELETE FROM SICAEInventario WHERE NoClasificacion = " & D3!NoClasificacion & " AND " & _
                                                        "NoSubClasificacion = " & D3!NoSubClasificacion & " AND " & _
                                                        "NoCodigo = " & D3!NoCodigo & " AND " & _
                                                        "Cantidad = 0"
                SCONEXION.Execute (Sql)
             Else
                '----- Se Inserta por Primera Vez
                Sql = "INSERT INTO SICAEInventario(NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, FechaUM) " & _
                      "VALUES(" & D3!NoClasificacion & ", " & D3!NoSubClasificacion & ", " & D3!NoCodigo & ", " & D3!Cantidad & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                SCONEXION.Execute (Sql)
             End If
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
End Sub
Sub AfectaInventarioVenta(S As String, NC As Integer, NS As Integer, Cod As Long, Cant As Double)
    '----- Afecto al Inventario de Aparatos
    Screen.MousePointer = 11
    '----- Afecto Inventario
    Set D4 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEInventario WHERE NoClasificacion = " & NC & " AND " & _
                                              "NoSubClasificacion = " & NS & " AND " & _
                                              "NoCodigo = " & Cod
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       '----- Se Actualiza Valor
       Select Case S
              Case Is = "+"
                   Sql = "UPDATE SICAEInventario SET Cantidad = Cantidad + " & Cant & " WHERE NoClasificacion = " & NC & " AND " & _
                                                                                             "NoSubClasificacion = " & NS & " AND " & _
                                                                                             "NoCodigo = " & Cod
                   SCONEXION.Execute (Sql)
              Case Is = "-"
                   Sql = "UPDATE SICAEInventario SET Cantidad = Cantidad - " & Cant & " WHERE NoClasificacion = " & NC & " AND " & _
                                                                                             "NoSubClasificacion = " & NS & " AND " & _
                                                                                             "NoCodigo = " & Cod
                   SCONEXION.Execute (Sql)
       End Select
       '----- Verifico si el Producto queda en CERO para eliminarlo del Inventario
       Sql = "DELETE FROM SICAEInventario WHERE NoClasificacion = " & NC & " AND " & _
                                               "NoSubClasificacion = " & NS & " AND " & _
                                               "NoCodigo = " & Cod & " AND " & _
                                               "Cantidad = 0"
       SCONEXION.Execute (Sql)
    Else
       '----- Se Inserta por Primera Vez
       Sql = "INSERT INTO SICAEInventario(NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, FechaUM) " & _
             "VALUES(" & NC & ", " & NS & ", " & Cod & ", " & Cant & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    Screen.MousePointer = 0
End Sub
Function DameDescripcionProducto(P As Long, C As Integer, SC As Integer) As String
    '----- Obtengo Descripción del Producto
    Sql = "SELECT * FROM SICAECatalogoProductos WHERE NoClasificacion = " & C & " AND " & _
                                                     "NoSubClasificacion = " & SC & " AND " & _
                                                     "NoCodigo = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameDescripcionProducto = IIf(IsNull(D5!Descripcion), "", Trim(D5!Descripcion))
    Else
       DameDescripcionProducto = ""
    End If
    D5.Close
End Function
Sub AfectaInventarioProducto(C As Integer, SC As Integer, P As Long, A As String, Cantidad As Double)
    '----- Afecto Inventario Producto por Producto
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEInventario WHERE NoClasificacion = " & C & " AND " & _
                                              "NoSubClasificacion = " & SC & " AND " & _
                                              "NoCodigo = " & P
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Se Actualiza Valor
       Select Case A
              Case Is = "+"
                   Sql = "UPDATE SICAEInventario SET Cantidad = Cantidad + " & Cantidad & " WHERE NoClasificacion = " & C & " AND " & _
                                                                                                 "NoSubClasificacion = " & SC & " AND " & _
                                                                                                 "NoCodigo = " & P
                   SCONEXION.Execute (Sql)
              Case Is = "-"
                   Sql = "UPDATE SICAEInventario SET Cantidad = Cantidad - " & Cantidad & " WHERE NoClasificacion = " & C & " AND " & _
                                                                                                 "NoSubClasificacion = " & SC & " AND " & _
                                                                                                 "NoCodigo = " & P
                   SCONEXION.Execute (Sql)
       End Select
       '----- Verifico si el Producto queda en CERO para eliminarlo del Inventario
       Sql = "DELETE FROM SICAEInventario WHERE NoClasificacion = " & C & " AND " & _
                                               "NoSubClasificacion = " & SC & " AND " & _
                                               "NoCodigo = " & P & " AND " & _
                                               "Cantidad = 0"
       SCONEXION.Execute (Sql)
    Else
       Select Case A
              Case Is = "+"
                   '----- Se Inserta Producto por Primera Vez POSITIVO
                   Sql = "INSERT INTO SICAEInventario(NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, FechaUM) " & _
                         "VALUES(" & C & ", " & SC & ", " & P & ", " & Cantidad & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                   SCONEXION.Execute (Sql)
              Case Is = "-"
                   '----- Se Inserta Producto por Primera Vez NEGATIVO
                   Sql = "INSERT INTO SICAEInventario(NoClasificacion, NoSubClasificacion, NoCodigo, Cantidad, FechaUM) " & _
                         "VALUES(" & C & ", " & SC & ", " & P & ", " & Cantidad * -1 & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                   SCONEXION.Execute (Sql)
       End Select
    End If
    D5.Close
End Sub
Function DameNumeroMovimientoSiguienteEntradas(TM As String) As Long
    '----- Obtengo Número de Movimiento Siguiente para ENTRADAS
    Sql = "SELECT Max(NoMovimiento) AS Maximo FROM SICAEMovimientosInventarioGeneral WHERE TipoMovimiento = '" & TM & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroMovimientoSiguienteEntradas = IIf(IsNull(D5!Maximo), 1, D5!Maximo + 1)
    Else
       DameNumeroMovimientoSiguienteEntradas = 1
    End If
    D5.Close
End Function
Function DameNumeroRevaluacion(F As String) As Long
    Dim D9 As ADODB.Recordset
    '----- Obtengo Número de Revaluación de Precios siguiente por Fecha
    Sql = "SELECT NoRevaluacion AS Maximo FROM SICAERevaluacionPrecios WHERE Anio = " & Val(Format(F, "yyyy")) & " AND " & _
                                                                            "FechaRevaluacion = '" & Format(F, "yyyymmdd") & "' " & _
                                                                      "GROUP BY NoRevaluacion"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroRevaluacion = IIf(IsNull(D5!Maximo), 1, D5!Maximo)
    Else
       '----- Obtengo Número de Revaluación de Precios siguiente por Año
       Sql = "SELECT DISTINCT MAX(NoRevaluacion) AS Maximo FROM SICAERevaluacionPrecios WHERE Anio = " & Val(Format(F, "yyyy"))
       Set D9 = New ADODB.Recordset
       D9.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D9, "") = False Then
          DameNumeroRevaluacion = IIf(IsNull(D9!Maximo), 1, D9!Maximo + 1)
       Else
          DameNumeroRevaluacion = 1
       End If
       D9.Close
    End If
    D5.Close
End Function
Function DameConsecutivoRevaluacion(F As String, NR As Long) As Long
    '----- Obtengo Consecutivo siguiente de las Revaluaciones de Precios
    Sql = "SELECT Max(Consecutivo) AS Maximo FROM SICAERevaluacionPrecios WHERE Anio = " & Val(Format(F, "yyyy")) & " AND " & _
                                                                               "FechaRevaluacion = '" & Format(F, "yyyymmdd") & "' AND " & _
                                                                               "NoRevaluacion = " & NR
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConsecutivoRevaluacion = IIf(IsNull(D5!Maximo), 1, D5!Maximo + 1)
    Else
       DameConsecutivoRevaluacion = 1
    End If
    D5.Close
End Function
Function DameNumeroSubClasificacion(C As Integer, CR As String) As Integer
    '----- Obtengo Número de la Sub Clasificación
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones WHERE NoClasificacion = " & C & " AND " & _
                                                              "Descripcion = '" & CR & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroSubClasificacion = IIf(IsNull(D5!NoSubClasificacion), 0, D5!NoSubClasificacion)
    Else
       DameNumeroSubClasificacion = 0
    End If
    D5.Close
End Function
Function DameFechaVencimientoNOTA(Fec As Date, Dias As Integer) As Date
    '----- Calculo Fecha de Vencimiento
    DameFechaVencimientoNOTA = Fec + Dias
    '----- Verifico si Fecha es Domingo
VuelvoVerificar:
    If Weekday(DameFechaVencimientoNOTA) = 1 Then
       DameFechaVencimientoNOTA = DameFechaVencimientoNOTA + 1
    End If
End Function
Function DameConsecutivoSiguienteELECTRONICOS() As Integer
    '----- Obtengo Consecutivo de Detalle de Venta de Electrónicos
    Sql = "SELECT Max(Consecutivo) AS Maximo FROM DetallesElectronicosBUFFER"
    Set D5 = New ADODB.Recordset
   D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConsecutivoSiguienteELECTRONICOS = IIf(IsNull(D5!Maximo), 1, D5!Maximo + 1)
    Else
       DameConsecutivoSiguienteELECTRONICOS = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteMostradorELECTRONICOS(S As Integer, F As String) As Long
    '----- Obtengo Número de Folio de Venta de Mostrador Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioRemision) AS Ultimo FROM SICAEVentasElectronicosGeneralMostrador WHERE NoSucursal = " & S & " AND " & _
                                                                                                 "FechaMovimiento = '" & Format(F, "yyyymmdd") & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteMostradorELECTRONICOS = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteMostradorELECTRONICOS = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteVentaELECTRONICOS(S As Integer) As Long
    '----- Obtengo Número de Folio de Venta Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(FolioRemision) AS Ultimo FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteVentaELECTRONICOS = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteVentaELECTRONICOS = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioNotaSiguienteVenta(S As Integer) As Long
    '----- Obtengo Número de Folio de Nota de Mostrador de Venta Siguiente
    Set D5 = New ADODB.Recordset
    'Sql = "SELECT Max(Convert(INT, FolioNota)) AS Ultimo FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & S
    Sql = "SELECT Max(FolioNota) AS Ultimo FROM SICAEVentasElectronicosGeneral WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioNotaSiguienteVenta = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioNotaSiguienteVenta = 1
    End If
    D5.Close
End Function
Function DameNumeroFolioNotaSiguienteVentaJoyeria(S As Integer) As Long
    '----- Obtengo Número de Folio de Nota de Mostrador de Venta Siguiente JOYERIA
    Set D5 = New ADODB.Recordset
    'Sql = "SELECT Max(Convert(INT, FolioNota)) AS Ultimo FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & S
    Sql = "SELECT Max(FolioNota) AS Ultimo FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioNotaSiguienteVentaJoyeria = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioNotaSiguienteVentaJoyeria = 1
    End If
    D5.Close
End Function
Function DameNumeroPagoSiguienteVentaELECTRONICOS(S As Integer, F As Long) As Long
    '----- Obtengo Número de Pago Siguiente de Venta
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoPago) AS Ultimo FROM SICAEVentasElectronicosPagos WHERE NoSucursal = " & S & " AND " & _
                                                                               "FolioRemision = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroPagoSiguienteVentaELECTRONICOS = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroPagoSiguienteVentaELECTRONICOS = 1
    End If
    D5.Close
End Function
Function DameImportePagadoElectronicosEnajenados(S As Integer, N As Long) As Double
    '----- Obtengo el Importe de los Pagos Realizados en Venta de Electrónicos ENAJENADOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) as SImporte FROM SICAEVentasElectronicosPagos WHERE NoSucursal = " & S & " AND " & _
                                                                                  "FolioRemision = " & N & " AND " & _
                                                                                  "Estatus = 'E'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameImportePagadoElectronicosEnajenados = IIf(IsNull(D5!SImporte), 0, D5!SImporte)
    Else
       DameImportePagadoElectronicosEnajenados = 0
    End If
    D5.Close
End Function
Function DameClasificacionMovimiento(NM As Long, TM As String) As Integer
    '----- Obtengo Número de Clasificación de una ENTRADA
    Sql = "SELECT NoMovimiento, TipoMovimiento, NoClasificacion FROM SICAEMovimientosInventarioDetalle " & _
          "GROUP BY NoMovimiento, TipoMovimiento, NoClasificacion " & _
          "HAVING NoMovimiento = " & NM & " AND " & _
                 "TipoMovimiento = '" & TM & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameClasificacionMovimiento = IIf(IsNull(D5!NoClasificacion), 0, D5!NoClasificacion)
    Else
       DameClasificacionMovimiento = 0
    End If
    D5.Close
End Function
Function DeterminaHoraServidor() As String
    DeterminaHoraServidor = Format(Now(), "hh:mm:ss")
    Exit Function
    '----- Obtengo la Hora del Servidor
    Sql = "SELECT Getdate() AS Hora"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DeterminaHoraServidor = IIf(IsNull(D5!Hora), Format(Now(), "hh:mm:ss"), Format(D5!Hora, "hh:mm:ss"))
    Else
       DeterminaHoraServidor = Format(Now(), "hh:mm:ss")
    End If
    D5.Close
End Function
Function DeterminaFechaServidor() As String
    DeterminaFechaServidor = Format(Now(), "dd/mm/yyyy")
    Exit Function
    '----- Obtengo la Fecha del Servidor
    Sql = "SELECT Getdate() AS Fecha"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DeterminaFechaServidor = IIf(IsNull(D5!Fecha), Format(Now(), "dd/mm/yyyy"), Format(D5!Fecha, "dd/mm/yyyy"))
    Else
       DeterminaFechaServidor = Format(Now(), "dd/mm/yyyy")
    End If
    D5.Close
End Function
Function VerificaInteres(PSucursal As Integer, PCategoria As Integer, PImporte As Double, PMes As Integer) As Double
    '----- Inicializo Valores en CERO
    VerificaInteres = 0
    '----- Verifico Interes en Base a Tabla de Rangos por Categoría
    Sql = "SELECT * FROM SICAECatalogoSucursalesTabla WHERE SysKey = 1 AND " & _
                                                           "NoSucursal = " & PSucursal & " AND " & _
                                                           "NoCategoria" & Format(PCategoria, "00") & " = 1 " & _
                                                           "ORDER BY NoTabla"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- Obtengo Límites de Pesos y Meses
             LIP = IIf(IsNull(D5!LimiteInferiorPesos), 0, D5!LimiteInferiorPesos)
             LSP = IIf(IsNull(D5!LimiteSuperiorPesos), 0, D5!LimiteSuperiorPesos)
             LIM = IIf(IsNull(D5!LimiteInferiorMeses), 0, D5!LimiteInferiorMeses)
             LSM = IIf(IsNull(D5!LimiteSuperiorMeses), 0, D5!LimiteSuperiorMeses)
             '----- Valido Rango de Pesos
             If PImporte >= LIP And PImporte <= LSP Then
                '----- Valido Rango de Meses
                If PMes >= LIM And PMes <= LSM Then
                   VerificaInteres = IIf(IsNull(D5!Interes), 0, D5!Interes)
                End If
             End If
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    D5.Close
    '----- Valido si el interes es CERO
    If VerificaInteres = 0 Then
       '----- Obtengo Interes General de la Sucursal
       Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
       Set D5 = New ADODB.Recordset
       D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D5, "") = False Then
          VerificaInteres = IIf(IsNull(D5!Interes), 0, D5!Interes)
       Else
          VerificaInteres = 0
       End If
    End If
End Function
Function DameCambioInteresPromocion(P As String) As Integer
    '----- Obtengo Interes de Descuento de la Promoción
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoPromociones WHERE NombrePromocion = '" & P & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCambioInteresPromocion = IIf(IsNull(D5!PorcentajeComision), 0, D5!PorcentajeComision)
    Else
       DameCambioInteresPromocion = 0
    End If
    D5.Close
End Function
Function DameDescripcionBoletaCompraOro(S As Integer, F As Long) As String
    Dim FCategoria As Integer
    Dim FDescripcion As String
    FDescripcion = ""
    '----- Obtengo Descripción de la Boleta
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       FCategoria = IIf(IsNull(D5!NoCategoria), 0, D5!NoCategoria)
       Select Case FCategoria
              Case Is = 1
                   '----- ORO
                   If D5!Valor01 <> 0 Then
                      FDescripcion = FDescripcion + "08K: " + Format(D5!Valor01, "##0.00") + Salto
                   End If
                   If D5!Valor02 <> 0 Then
                      FDescripcion = FDescripcion + "10K: " + Format(D5!Valor02, "##0.00") + Salto
                   End If
                   If D5!Valor03 <> 0 Then
                      FDescripcion = FDescripcion + "14K: " + Format(D5!Valor03, "##0.00") + Salto
                   End If
                   If D5!Valor04 <> 0 Then
                      FDescripcion = FDescripcion + "18K: " + Format(D5!Valor04, "##0.00") + Salto
                   End If
                   If D5!Valor05 <> 0 Then
                      FDescripcion = FDescripcion + "21K: " + Format(D5!Valor05, "##0.00") + Salto
                   End If
                   If D5!Valor06 <> 0 Then
                      FDescripcion = FDescripcion + "ORO FINO: " + Format(D5!Valor06, "##0.00") + Salto
                   End If
                   If D5!Valor07 <> 0 Then
                      FDescripcion = FDescripcion + "MEDALLA: " + Format(D5!Valor07, "##0.00") + Salto
                   End If
                   If D5!Valor08 <> 0 Then
                      FDescripcion = FDescripcion + "2 PESOS  : " + Format(D5!Valor08, "##0") + Salto
                   End If
                   If D5!Valor09 <> 0 Then
                      FDescripcion = FDescripcion + "2.5 PESOS: " + Format(D5!Valor09, "##0") + Salto
                   End If
                   If D5!Valor10 <> 0 Then
                      FDescripcion = FDescripcion + "5 PESOS  : " + Format(D5!Valor10, "##0") + Salto
                   End If
                   If D5!Valor11 <> 0 Then
                      FDescripcion = FDescripcion + "10 PESOS : " + Format(D5!Valor11, "##0") + Salto
                   End If
                   If D5!Valor12 <> 0 Then
                      FDescripcion = FDescripcion + "20 PESOS : " + Format(D5!Valor12, "##0") + Salto
                   End If
                   If D5!Valor13 <> 0 Then
                      FDescripcion = FDescripcion + "50 PESOS : " + Format(D5!Valor13, "##0") + Salto
                   End If
                   
              Case Else
                   FDescripcion = ""
       End Select
       DameDescripcionBoletaCompraOro = FDescripcion
    Else
       DameDescripcionBoletaCompraOro = ""
    End If
    D5.Close
End Function
Function DameDescripcionBoletaCompraPlata(S As Integer, F As Long) As String
    Dim FCategoria As Integer
    Dim FDescripcion As String
    FDescripcion = ""
    '----- Obtengo Descripción de la Boleta
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       FCategoria = IIf(IsNull(D5!NoCategoria), 0, D5!NoCategoria)
       Select Case FCategoria
              Case Is = 7
                   '----- PLATA
                   If D5!Valor01 <> 0 Then
                      FDescripcion = FDescripcion + "LEY 500: " + Format(D5!Valor01, "000.00") + " MONEDAS L500: " + Format(D5!Valor07, "#,##0") + Salto
                   End If
                   If D5!Valor02 <> 0 Then
                      FDescripcion = FDescripcion + "LEY 720: " + Format(D5!Valor02, "000.00") + " MONEDAS L720: " + Format(D5!Valor08, "#,##0") + Salto
                   End If
                   If D5!Valor03 <> 0 Then
                      FDescripcion = FDescripcion + "LEY 900: " + Format(D5!Valor03, "000.00") + " MONEDAS L900: " + Format(D5!Valor09, "#,##0") + Salto
                   End If
                   If D5!Valor04 <> 0 Then
                      FDescripcion = FDescripcion + "LEY 925: " + Format(D5!Valor04, "000.00") + " MONEDAS L925: " + Format(D5!Valor10, "#,##0") + Salto
                   End If
                   If D5!Valor05 <> 0 Then
                      FDescripcion = FDescripcion + "LEY 999: " + Format(D5!Valor05, "000.00") + " MONEDAS L999: " + Format(D5!Valor11, "#,##0") + Salto
                   End If
                   If D5!Valor06 <> 0 Then
                      FDescripcion = FDescripcion + "JOYERIA 925: " + Format(D5!Valor06, "##0.00") + Salto
                   End If
                   
              Case Else
                   FDescripcion = ""
       End Select
       DameDescripcionBoletaCompraPlata = FDescripcion
    Else
       DameDescripcionBoletaCompraPlata = ""
    End If
    D5.Close
End Function
Function DameDescripcionBoletaCompraAparato(S As Integer, F As Long) As String
    Dim FCategoria As Integer
    Dim FDescripcion As String
    FDescripcion = ""
    '----- Obtengo Descripción de la Boleta
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       FCategoria = IIf(IsNull(D5!NoCategoria), 0, D5!NoCategoria)
       Select Case FCategoria
              Case Is = 5
                   '----- APARATOS ELECTRONICOS
                   FDescripcion = FDescripcion + "TIPO APARATO: " + DameDescripcionTipoAparato(D5!NoTipoAparato) + " "
                   If Len(Trim(D5!Descripcion01)) <> 0 Then
                      FDescripcion = FDescripcion + "MARCA: " + Trim(D5!Descripcion01) + " "
                   End If
                   If Len(Trim(D5!Descripcion02)) <> 0 Then
                      FDescripcion = FDescripcion + "MODELO: " + Trim(D5!Descripcion02) + " "
                   End If
                   If Len(Trim(D5!Descripcion03)) <> 0 Then
                      FDescripcion = FDescripcion + "No.SERIE: " + Trim(D5!Descripcion03) + " "
                   End If
                   If Len(Trim(D5!Descripcion04)) <> 0 Then
                      FDescripcion = FDescripcion + "AÑO: " + Trim(D5!Descripcion04) + " "
                   End If
                   If Len(Trim(D5!Descripcion08)) <> 0 Then
                      FDescripcion = FDescripcion + "CARACTERISTICAS: " + Trim(D5!Descripcion08)
                   End If
                   
              Case Else
                   FDescripcion = ""
       End Select
       DameDescripcionBoletaCompraAparato = Trim(FDescripcion)
    Else
       DameDescripcionBoletaCompraAparato = ""
    End If
    D5.Close
End Function
Function NumeroFolioAdjudicacion(Texto As String) As String
    Dim Vector(10) As Long
    Dim X As Integer
    Texto = Format(Texto, "0000000000")
    Vector(1) = Mid(Texto, 10, 1) * 7
    Vector(2) = Mid(Texto, 9, 1) * 6
    Vector(3) = Mid(Texto, 8, 1) * 8
    Vector(4) = Mid(Texto, 7, 1) * 3
    Vector(5) = Mid(Texto, 6, 1) * 4
    Vector(6) = Mid(Texto, 5, 1) * 5
    Vector(7) = Mid(Texto, 4, 1) * 2
    Vector(8) = Mid(Texto, 3, 1) * 9
    Vector(9) = Mid(Texto, 2, 1) * 1
    Vector(10) = Mid(Texto, 1, 1) * 7
    X = Vector(1) + Vector(2) + Vector(3) + Vector(4) + Vector(5) + Vector(6) + Vector(7) + Vector(8) + Vector(9) + Vector(10)
    NumeroFolioAdjudicacion = Format(X, "000")
End Function
Function SumaFolioAdjudicacion(Texto As String) As String
    Dim Vector(10) As Long
    Dim X As Integer
    Texto = Format(Texto, "0000000000")
    Vector(1) = Mid(Texto, 10, 1)
    Vector(2) = Mid(Texto, 9, 1)
    Vector(3) = Mid(Texto, 8, 1)
    Vector(4) = Mid(Texto, 7, 1)
    Vector(5) = Mid(Texto, 6, 1)
    Vector(6) = Mid(Texto, 5, 1)
    Vector(7) = Mid(Texto, 4, 1)
    Vector(8) = Mid(Texto, 3, 1)
    Vector(9) = Mid(Texto, 2, 1)
    Vector(10) = Mid(Texto, 1, 1)
    X = Vector(1) + Vector(2) + Vector(3) + Vector(4) + Vector(5) + Vector(6) + Vector(7) + Vector(8) + Vector(9) + Vector(10)
    SumaFolioAdjudicacion = Format(X, "000")
End Function
Function DameComisionServicio(Ser As String) As Double
    '----- Obtengo Comisión del Servicio
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoServicios WHERE Descripcion = '" & Ser & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameComisionServicio = IIf(IsNull(D5!Comision), 0, D5!Comision)
    Else
       DameComisionServicio = 0
    End If
    D5.Close
End Function
Function DameNombreServicio(Ser As Integer) As String
    '----- Obtengo Descripción del Servicio
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoServicios WHERE NoServicio = " & Ser
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreServicio = IIf(IsNull(D5!Descripcion), "", Trim(D5!Descripcion))
    Else
       DameNombreServicio = ""
    End If
    D5.Close
End Function
Function DameNumeroServicio(Ser As String) As Integer
    '----- Obtengo Número del Servicio
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoServicios WHERE Descripcion = '" & Ser & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroServicio = IIf(IsNull(D5!NoServicio), 0, D5!NoServicio)
    Else
       DameNumeroServicio = 0
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteServicios(S As Integer) As Long
    '----- Obtengo Número de Folio de Boleta Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoPago) AS Ultimo FROM SICAEPagosServicios WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteServicios = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteServicios = 1
    End If
    D5.Close
End Function
Function DameNumeroClasificacionCliente(C As Double) As Integer
    '----- Obtengo Clasificación del Cliente
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & C
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroClasificacionCliente = IIf(IsNull(D5!Clasificacion), 0, D5!Clasificacion)
    Else
       DameNumeroClasificacionCliente = 0
    End If
    D5.Close
End Function
Function ValidaCierre(F As String) As String
    Dim D5 As ADODB.Recordset
    '----- Valido que la fecha esté CERRADA
    Sql = "SELECT * FROM SICAECierreDiario WHERE Fecha = '" & F & "' AND " & _
                                                "Cierre = 'S'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ValidaCierre = "SI"
    Else
       ValidaCierre = "NO"
    End If
    D5.Close
End Function
Function PrimerCierre() As String
    Dim D5 As ADODB.Recordset
    '----- Valido que sea el PRIMER CIERRE
    Sql = "SELECT * FROM SICAECierreDiario"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       PrimerCierre = "NO"
    Else
       PrimerCierre = "SI"
    End If
    D5.Close
End Function
Function DameFechaUltimoCierre(S As Integer) As String
    Dim D5 As ADODB.Recordset
    '----- Obtengo Última Fecha de CIERRE
    Sql = "SELECT TOP 1 * FROM SICAECierreDiario ORDER BY Fecha DESC"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaUltimoCierre = IIf(IsNull(D5!Fecha), "NO HAY CIERRE", Mid(D5!Fecha, 7, 2) + "/" + Mid(D5!Fecha, 5, 2) + "/" + Mid(D5!Fecha, 1, 4))
    Else
       DameFechaUltimoCierre = "NO HAY CIERRE"
    End If
    D5.Close
End Function
Function DameNumeroPagos(NC As Long, C As String) As Long
    '*****************************************************************************
    '*                                                                           *
    '*     Obtengo el Número de Pagos realizado por un Cliente en Específico     *
    '*                                                                           *
    '*****************************************************************************
    Dim VMovimientos As Long
    VMovimientos = 0
    '*********************
    '*                   *
    '*     P A G O S     *
    '*                   *
    '*********************
    '----- Obtengo Movimientos de PAGOS
    Sql = "SELECT COUNT(SICAEMovimientosCaja.Folio) AS Movimientos " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "GROUP BY SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.TipoPrestamo, SICAEBoletas.NoCliente " & _
          "HAVING SICAEMovimientosCaja.Estatus = 'A' AND " & _
                 "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                 "SICAEMovimientosCaja.TipoPrestamo = 'PF' AND " & _
                 "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VMovimientos = VMovimientos + IIf(IsNull(D5!Movimientos), 0, D5!Movimientos)
    End If
    '*********************************
    '*                               *
    '*     T R A D I C I O N A L     *
    '*                               *
    '*********************************
    '----- Obtengo REFRENDOS TERMINADOS
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS Movimientos " & _
          "FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'RE' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VMovimientos = VMovimientos + IIf(IsNull(D5!Movimientos), 0, D5!Movimientos)
    End If
    '----- Obtengo LIQUIDACIONES
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS Movimientos " & _
          "FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'LI' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VMovimientos = VMovimientos + IIf(IsNull(D5!Movimientos), 0, D5!Movimientos)
    End If
    '----- Obtengo LIQUIDACIONES POR ABONO A CAPITAL
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS Movimientos " & _
          "FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'AC' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VMovimientos = VMovimientos + IIf(IsNull(D5!Movimientos), 0, D5!Movimientos)
    End If
    '----- Obtengo LIQUIDACIONES POR CAMBIATE A PAGOS
    Sql = "SELECT COUNT(SICAEBoletasTradicional.Folio) AS Movimientos " & _
          "FROM SICAEBoletasTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasTradicional.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasTradicional.Estatus = 'CF' AND " & _
                "SICAEBoletas.NoCliente = " & NC
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VMovimientos = VMovimientos + IIf(IsNull(D5!Movimientos), 0, D5!Movimientos)
    End If
    '----- Traspaso Cantidad de Movimientos
    DameNumeroPagos = VMovimientos
End Function
Function DameProcentajeAdjudicacion(NC As Long, C As String) As Long
    '*****************************************************************************
    '*                                                                           *
    '*     Obtengo el Porcentaje de Adjudicación de un Cliente en específico     *
    '*                                                                           *
    '*****************************************************************************
    Dim VPrestamos As Long
    Dim VAdjudicaciones As Long
    VPrestamos = 0: VAdjudicaciones = 0
    '******************************************
    '*                                        *
    '*      PRESTAMOS TOTALES DEL CLIENTE     *
    '*                                        *
    '******************************************
    '----- Obtengo PRESTAMOS TERMINADOS
    Sql = "SELECT SUM(Prestamo + Interes) AS PPrestamo FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND " & _
                                                                              "NoCliente = " & NC & " AND " & _
                                                                             "(Estatus = 'FI' OR " & _
                                                                              "Estatus = 'FA' OR " & _
                                                                              "Estatus = 'FC' OR " & _
                                                                              "Estatus = 'FR' OR " & _
                                                                              "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VPrestamos = VPrestamos + IIf(IsNull(D5!PPrestamo), 0, D5!PPrestamo)
    End If
    '----- Obtengo PRESTAMOS TERMINADOS
    Sql = "SELECT SUM(Prestamo + Interes) AS PPrestamo FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                              "NoCliente = " & NC & " AND " & _
                                                                             "(Estatus = 'LI' OR " & _
                                                                              "Estatus = 'AC' OR " & _
                                                                              "Estatus = 'CF')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VPrestamos = VPrestamos + IIf(IsNull(D5!PPrestamo), 0, D5!PPrestamo)
    End If
    '***********************************************
    '*                                             *
    '*      ADJUDICACIONES TOTALES DEL CLIENTE     *
    '*                                             *
    '***********************************************
    '----- Obtengo ADJUDICACIONES
    Sql = "SELECT SUM(Prestamo + Interes) AS PAdjudicacion FROM SICAEBoletas WHERE TipoPrestamo = 'PF' AND " & _
                                                                                  "NoCliente = " & NC & " AND " & _
                                                                                 "(Estatus = 'EN' OR " & _
                                                                                  "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VAdjudicaciones = VAdjudicaciones + IIf(IsNull(D5!PAdjudicacion), 0, D5!PAdjudicacion)
    End If
    '----- Obtengo ADJUDICACIONES SIN COMPRAS
    Sql = "SELECT SUM(Prestamo + Interes) AS PAdjudicacion FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                                  "Periodo <> 1 AND " & _
                                                                                  "NoCliente = " & NC & " AND " & _
                                                                                 "(Estatus = 'EN' OR " & _
                                                                                  "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VAdjudicaciones = VAdjudicaciones + IIf(IsNull(D5!PAdjudicacion), 0, D5!PAdjudicacion)
    End If
    '----- Obtengo COMPRAS DE ORO
    Sql = "SELECT SUM(Prestamo + Interes) AS PCompraOro FROM SICAEBoletas WHERE TipoPrestamo = 'TR' AND " & _
                                                                               "Periodo = 1 AND " & _
                                                                               "NoCliente = " & NC & " AND " & _
                                                                              "(Estatus = 'EN' OR " & _
                                                                               "Estatus = 'FE')"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VAdjudicaciones = VAdjudicaciones + IIf(IsNull(D5!PCompraOro), 0, D5!PCompraOro)
    End If
    '----- Cálculo de Porcentaje de Adjudicación
    If VPrestamos <> 0 Then
       DameProcentajeAdjudicacion = Val(Format((VAdjudicaciones / VPrestamos) * 100, "0000000000"))
    Else
       DameProcentajeAdjudicacion = 0
    End If
End Function
Function DameFechaSaldosCartera(S As Integer) As String
    '----- Obtengo la Fecha de Ultimo Saldo en Cartera
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaSaldosCartera = IIf(IsNull(D5!FechaCorteCartera), "N", Mid(D5!FechaCorteCartera, 7, 2) + "/" + Mid(D5!FechaCorteCartera, 5, 2) + "/" + Mid(D5!FechaCorteCartera, 1, 4))
    Else
       DameFechaSaldosCartera = "N"
    End If
    If DameFechaSaldosCartera <> "N" Then
       DameFechaSaldosCartera = Format(CDate(DameFechaSaldosCartera) + 1, "dd/mm/yyyy")
    End If
    D5.Close
End Function
Function DameFechaSaldosDolares(S As Integer) As String
    '----- Obtengo la Fecha de Ultimo Saldo en Dólares
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaSaldosDolares = IIf(IsNull(D5!FechaCorteDolares), "N", Mid(D5!FechaCorteDolares, 7, 2) + "/" + Mid(D5!FechaCorteDolares, 5, 2) + "/" + Mid(D5!FechaCorteDolares, 1, 4))
    Else
       DameFechaSaldosDolares = "N"
    End If
    If DameFechaSaldosDolares <> "N" Then
       DameFechaSaldosDolares = Format(CDate(DameFechaSaldosDolares) + 1, "dd/mm/yyyy")
    End If
    D5.Close
End Function
Function DameFechaSaldosMonedaNacional(S As Integer) As String
    '----- Obtengo la Fecha de Ultimo Saldo en Dólares
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosControl WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaSaldosMonedaNacional = IIf(IsNull(D5!FechaCorteMonedaNacional), "N", Mid(D5!FechaCorteMonedaNacional, 7, 2) + "/" + Mid(D5!FechaCorteMonedaNacional, 5, 2) + "/" + Mid(D5!FechaCorteMonedaNacional, 1, 4))
    Else
       DameFechaSaldosMonedaNacional = "N"
    End If
    If DameFechaSaldosMonedaNacional <> "N" Then
       DameFechaSaldosMonedaNacional = Format(CDate(DameFechaSaldosMonedaNacional) + 1, "dd/mm/yyyy")
    End If
    D5.Close
End Function
Sub DameSaldosCartera(S As Integer, F As String, NC As Integer)
    '----- Obtengo El Capital de Saldos CARTERA
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosCartera WHERE NoSucursal = " & S & " AND " & _
                                                 "Fecha = '" & F & "' AND " & _
                                                 "NoCategoria = " & NC
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VSaldoCapitalPrestamos = IIf(IsNull(D5!CapitalPrestamos), 0, D5!CapitalPrestamos)
       VSaldoCapitalPagos = IIf(IsNull(D5!CapitalPagos), 0, D5!CapitalPagos)
       VSaldoInteresPrestamos = IIf(IsNull(D5!InteresPrestamos), 0, D5!InteresPrestamos)
       VSaldoInteresPagos = IIf(IsNull(D5!InteresPagos), 0, D5!InteresPagos)
    End If
    D5.Close
End Sub
Function DameSaldosMonedaNacional(S As Integer, F As String) As Double
    '----- Obtengo Saldo Inicial de MONEDA NACIONAL
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & S & " AND " & _
                                                        "Fecha = '" & F & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldosMonedaNacional = IIf(IsNull(D5!SaldoFinal), 0, D5!SaldoFinal)
    Else
       DameSaldosMonedaNacional = 0
    End If
    D5.Close
End Function
Function DameSaldosDolares(S As Integer, F As String) As Double
    '----- Obtengo Saldo Inicial de DOLARES
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & S & " AND " & _
                                                 "Fecha = '" & F & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldosDolares = IIf(IsNull(D5!SaldoFinal), 0, D5!SaldoFinal)
    Else
       DameSaldosDolares = 0
    End If
    D5.Close
End Function
Function DameTotalRecargos(Importe As Double, DV As Integer) As Double
    '----- Defino Variables
    Dim VRecargos(7) As Double
    Dim VTipoRecargos(7) As String
    '----- Inicializo Valores
    For I = 1 To 7: VRecargos(I) = 0: VTipoRecargos(I) = "T": Next I
    '----- Calculo RECARGOS para MATAMOROS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VRecargos(1) = IIf(IsNull(D5!Recargos01), 0, D5!Recargos01)
       VRecargos(2) = IIf(IsNull(D5!Recargos02), 0, D5!Recargos02)
       VRecargos(3) = IIf(IsNull(D5!Recargos03), 0, D5!Recargos03)
       VRecargos(4) = IIf(IsNull(D5!Recargos04), 0, D5!Recargos04)
       VRecargos(5) = IIf(IsNull(D5!Recargos05), 0, D5!Recargos05)
       VRecargos(6) = IIf(IsNull(D5!Recargos06), 0, D5!Recargos06)
       VRecargos(7) = IIf(IsNull(D5!Recargos07), 0, D5!Recargos07)
       VTipoRecargos(1) = IIf(IsNull(D5!TipoRecargo01), "T", Trim(D5!TipoRecargo01))
       VTipoRecargos(2) = IIf(IsNull(D5!TipoRecargo02), "T", Trim(D5!TipoRecargo02))
       VTipoRecargos(3) = IIf(IsNull(D5!TipoRecargo03), "T", Trim(D5!TipoRecargo03))
       VTipoRecargos(4) = IIf(IsNull(D5!TipoRecargo04), "T", Trim(D5!TipoRecargo04))
       VTipoRecargos(5) = IIf(IsNull(D5!TipoRecargo05), "T", Trim(D5!TipoRecargo05))
       VTipoRecargos(6) = IIf(IsNull(D5!TipoRecargo06), "T", Trim(D5!TipoRecargo06))
       VTipoRecargos(7) = IIf(IsNull(D5!TipoRecargo07), "T", Trim(D5!TipoRecargo07))
    End If
    D5.Close
    '------ Empiezo el Cálculo de los RECARGOS
    If DV >= 1 And DV <= 14 Then
       If VTipoRecargos(1) = "T" Then
          '----- SOBRE TOTAL
          DameTotalRecargos = Val(Format(Importe * (VRecargos(1) / 100), "000000000000000"))
       Else
          '----- POR DIAS VENCIDOS
          DameTotalRecargos = Val(Format((Importe * (VRecargos(1) / 100)) * DV, "000000000000000"))
       End If
       '----- Valido Penalización de Recargos
       If DameTotalRecargos < 5 Then DameTotalRecargos = 5
       Exit Function
    End If
    If DV = 15 Then
       If VTipoRecargos(2) = "T" Then
          '----- SOBRE TOTAL
          DameTotalRecargos = Val(Format(Importe * (VRecargos(2) / 100), "000000000000000"))
       Else
          '----- POR DIAS VENCIDOS
          DameTotalRecargos = Val(Format((Importe * (VRecargos(2) / 100)) * DV, "000000000000000"))
       End If
       '----- Valido Penalización de Recargos
       If DameTotalRecargos < 5 Then DameTotalRecargos = 5
       Exit Function
    End If
    If DV >= 16 And DV <= 19 Then
       If VTipoRecargos(3) = "T" Then
          '----- SOBRE TOTAL
          DameTotalRecargos = Val(Format(Importe * (VRecargos(3) / 100), "000000000000000"))
       Else
          '----- POR DIAS VENCIDOS
          DameTotalRecargos = Val(Format((Importe * (VRecargos(3) / 100)) * DV, "000000000000000"))
       End If
       '----- Valido Penalización de Recargos
       If DameTotalRecargos < 5 Then DameTotalRecargos = 5
       Exit Function
    End If
    If DV >= 20 And DV <= 24 Then
       If VTipoRecargos(4) = "T" Then
          '----- SOBRE TOTAL
          DameTotalRecargos = Val(Format(Importe * (VRecargos(4) / 100), "000000000000000"))
       Else
          '----- POR DIAS VENCIDOS
          DameTotalRecargos = Val(Format((Importe * (VRecargos(4) / 100)) * DV, "000000000000000"))
       End If
       '----- Valido Penalización de Recargos
       If DameTotalRecargos < 5 Then DameTotalRecargos = 5
       Exit Function
    End If
    If DV >= 25 And DV <= 29 Then
       If VTipoRecargos(5) = "T" Then
          '----- SOBRE TOTAL
          DameTotalRecargos = Val(Format(Importe * (VRecargos(5) / 100), "000000000000000"))
       Else
          '----- POR DIAS VENCIDOS
          DameTotalRecargos = Val(Format((Importe * (VRecargos(5) / 100)) * DV, "000000000000000"))
       End If
       '----- Valido Penalización de Recargos
       If DameTotalRecargos < 5 Then DameTotalRecargos = 5
       Exit Function
    End If
    If DV >= 30 And DV <= 44 Then
       If VTipoRecargos(6) = "T" Then
          '----- SOBRE TOTAL
          DameTotalRecargos = Val(Format(Importe * (VRecargos(6) / 100), "000000000000000"))
       Else
          '----- POR DIAS VENCIDOS
          DameTotalRecargos = Val(Format((Importe * (VRecargos(6) / 100)) * DV, "000000000000000"))
       End If
       '----- Valido Penalización de Recargos
       If DameTotalRecargos < 5 Then DameTotalRecargos = 5
       Exit Function
    End If
    If DV >= 45 Then
       If VTipoRecargos(7) = "T" Then
          '----- SOBRE TOTAL
          DameTotalRecargos = Val(Format(Importe * (VRecargos(7) / 100), "000000000000000"))
       Else
          '----- POR DIAS VENCIDOS
          DameTotalRecargos = Val(Format((Importe * (VRecargos(7) / 100)) * DV, "000000000000000"))
       End If
       '----- Valido Penalización de Recargos
       If DameTotalRecargos < 5 Then DameTotalRecargos = 5
       Exit Function
    End If
End Function
Function DameCodigoPlazo(S As Integer, F As Long) As String
    '----- Obtengo Código del Plazo
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioBoleta = " & F & " AND " & _
                                                 "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCodigoPlazo = IIf(IsNull(D5!CodigoPlazo), "", D5!CodigoPlazo)
    Else
       DameCodigoPlazo = ""
    End If
    D5.Close
End Function
Function DameComentarioPlazo(S As Integer, F As Long) As String
    '----- Obtengo Comentario del Plazo
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & S & " AND " & _
                                                 "FolioBoleta = " & F & " AND " & _
                                                 "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameComentarioPlazo = IIf(IsNull(D5!Comentario), "", D5!Comentario)
    Else
       DameComentarioPlazo = ""
    End If
    D5.Close
End Function
Function DameFolioInventarioBilletesSiguiente(S As Integer) As Long
    '----- Obtengo Número de Folio de Boleta Siguiente
    Set D4 = New ADODB.Recordset
    Sql = "SELECT Max(FolioMovimiento) AS Ultimo FROM SICAEMovimientosBilletesMonedas WHERE NoSucursal = " & S
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       DameFolioInventarioBilletesSiguiente = IIf(IsNull(D4!Ultimo), 0, D4!Ultimo) + 1
    Else
       DameFolioInventarioBilletesSiguiente = 1
    End If
    D4.Close
End Function
Function DameNombreCaja(C As Integer) As String
    '----- Obtengo Nombre de la Caja
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoCajas WHERE NoCaja = " & C
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNombreCaja = IIf(IsNull(D5!NombreCaja), "", Trim(D5!NombreCaja))
    Else
       DameNombreCaja = ""
    End If
    D5.Close
End Function
Function DameNumeroCaja(C As String) As Integer
    '----- Obtengo Número de la Caja
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoCajas WHERE NombreCaja = '" & C & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroCaja = IIf(IsNull(D5!NoCaja), 0, D5!NoCaja)
    Else
       DameNumeroCaja = 0
    End If
    D5.Close
End Function
Function DameFactorPlazo(V As Integer) As Integer
    '----- Determino Factor de División de Intereses
    Select Case V
           Case Is = 30
                DameFactorPlazo = 1
           Case Is = 15
                DameFactorPlazo = 2
           Case Is = 7
                DameFactorPlazo = 4
           Case Is = 1
                DameFactorPlazo = 0
    End Select
End Function
Function DameUltimoRefrendo(S As Integer, F As Long) As Long
    '----- Obtengo el Último Refrendo de una Boleta
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Refrendo) AS Ultimo FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                                            "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameUltimoRefrendo = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo)
    Else
       DameUltimoRefrendo = 1
    End If
    D5.Close
End Function
Function DamePlazoBoleta(S As Integer, F As Long) As Long
    '----- Obtengo Plazo de la Boleta
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DamePlazoBoleta = IIf(IsNull(D5!Periodo), 0, D5!Periodo)
    Else
       DamePlazoBoleta = 0
    End If
    D5.Close
End Function
Function DameFolioSiguienteAbonitos(S As Integer) As Long
    '----- Obtengo Número de Folio de Abonitos Siguiente
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(Folio) AS Ultimo FROM SICAEAbonitos WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFolioSiguienteAbonitos = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameFolioSiguienteAbonitos = 1
    End If
    D5.Close
End Function
Function DameNumeroClienteBoleta(S As Integer, F As Long) As Long
    '----- Obtengo El Número de Cliente de una Boleta
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroClienteBoleta = IIf(IsNull(D5!NoCliente), 0, D5!NoCliente)
    Else
       DameNumeroClienteBoleta = 0
    End If
    D5.Close
End Function
Function DameNombreClienteBoleta(S As Integer, F As Long) As String
    '----- Obtengo El Nombre del Cliente de una Boleta
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    Set D4 = New ADODB.Recordset
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       DameNombreClienteBoleta = IIf(IsNull(D4!NoCliente), "", DameNombreCliente(D4!NoCliente))
    Else
       DameNombreClienteBoleta = ""
    End If
    D4.Close
End Function
Function DameAbonitos(S As Integer, F As Long) As Double
    '----- Obtengo si una Boleta tiene ABONITOS NO Aplicados
    Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEAbonitos WHERE NoSucursal = " & S & " AND " & _
                                                                      "FolioBoleta = " & F & " AND " & _
                                                                      "Aplicado = 'NO'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameAbonitos = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    Else
       DameAbonitos = 0
    End If
    D5.Close
End Function
Function DameGastoPagado(S As Integer, F As Long) As String
    '----- Verifico si es un Gasto PAGADO
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & S & " AND " & _
                                                   "FolioGasto = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameGastoPagado = IIf(IsNull(D5!Pagado), "*", D5!Pagado)
    Else
       DameGastoPagado = "*"
    End If
    D5.Close
End Function
Function DameImporteGasto(S As Integer, F As Long) As Double
    '----- Obtengo el Importe del Gasto
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & S & " AND " & _
                                                   "FolioGasto = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameImporteGasto = IIf(IsNull(D5!Importe), 0, D5!Importe)
    Else
       DameImporteGasto = 0
    End If
    D5.Close
End Function
Function DameConceptoGasto(S As Integer, F As Long) As Integer
    '----- Obtengo el Concepto del Gasto
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & S & " AND " & _
                                                   "FolioGasto = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConceptoGasto = IIf(IsNull(D5!NoConcepto), 0, D5!NoConcepto)
    Else
       DameConceptoGasto = 0
    End If
    D5.Close
End Function
Function DameArqueoCaja(S As Integer, F As String, C As Integer) As Double
    '----- Grabo Arqueo de Moneda Nacional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECortesBilleteMonedaNacional WHERE NoSucursal = " & S & " AND " & _
                                                               "Fecha = '" & F & "' AND " & _
                                                               "Caja = " & C
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameArqueoCaja = IIf(IsNull(D5!B1000), 0, D5!B1000 * 1000) + _
                        IIf(IsNull(D5!B500), 0, D5!B500 * 500) + _
                        IIf(IsNull(D5!B200), 0, D5!B200 * 200) + _
                        IIf(IsNull(D5!B100), 0, D5!B100 * 100) + _
                        IIf(IsNull(D5!B50), 0, D5!B50 * 50) + _
                        IIf(IsNull(D5!B20), 0, D5!B20 * 20) + _
                        IIf(IsNull(D5!M10), 0, D5!M10 * 10) + _
                        IIf(IsNull(D5!M5), 0, D5!M5 * 5) + _
                        IIf(IsNull(D5!M2), 0, D5!M2 * 2) + _
                        IIf(IsNull(D5!M1), 0, D5!M1 * 1) + _
                        IIf(IsNull(D5!C50), 0, D5!C50 * 0.5) + _
                        IIf(IsNull(D5!C20), 0, D5!C20 * 0.2) + _
                        IIf(IsNull(D5!C10), 0, D5!C10 * 0.1) + _
                        IIf(IsNull(D5!C01), 0, D5!C01 * 0.01)
    Else
       DameArqueoCaja = 0
    End If
End Function
Function DameSaldoFinalCORPORATIVO(F As String) As Double
    Dim VFecha As String
    Dim VCantidades(80) As Double
    Dim VSaldoInicial As Double
    Dim VFechaBuscar As String
    '----- Inicializo Valores
    DameSaldoFinalCORPORATIVO = 0
    '----- Determino Fecha de Saldo Inicial
    VFecha = Format(CDate(F) - 1, "yyyymmdd")
    '----- Obtengo Saldo Inicial según Registro
    VSaldoInicial = DameSaldoFinalMonedaNacional(NoSucursalGLOBAL, VFecha)
    '----- Inicializo Cantidades
    For I = 1 To 80: VCantidades(I) = 0: Next I
    '----- Determio Fecha
    VFechaBuscar = Format(F, "yyyymmdd")
    '********************
    '*                  *
    '*     P A G O S    *
    '*                  *
    '********************
    '----- Obtengo Pagos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                "SICAEBoletas.Estatus <> 'FC' AND " & _
                "SICAEMovimientosCaja.TipoMovimiento = 2"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(1) = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    End If
    '----- Obtengo Pagos en Combinación con Cambiate a Tradicional (Sumada a Pagos)
    Set D5 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEBoletas.Estatus = 'FC' AND " & _
                   "SICAEPagosFijos.Estatus = 'PT'"
    Else
       Sql = "SELECT SUM(SICAEMovimientosCaja.Importe) AS SumaImporte " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEBoletas.Estatus = 'FC' AND " & _
                   "SICAEPagosFijos.Estatus = 'PT'"
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(1) = VCantidades(1) + IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    End If
    '----- Obtengo Almacenaje cobrado por Liquidación TOTAL de PAGOS como PENALIZACION
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                "TipoPago = 25"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(1) = VCantidades(1) + IIf(IsNull(D5!SImportePagado), 0, D5!SImportePagado)
    End If
    '----- Obtengo Pagos por Liquidación de Adjudicación
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalLiquidacion) AS SumaCapitalRestante, Sum(ComisionProporcional) AS SumaComisionProporcional, Sum(ComisionRestante) AS SumaComisionRestante FROM SICAEBoletasLiquidacionAdjudicacion " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "FechaLiquidacion = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(21) = IIf(IsNull(D5!SumaCapitalRestante), 0, D5!SumaCapitalRestante)
       VCantidades(22) = IIf(IsNull(D5!SumaComisionProporcional), 0, D5!SumaComisionProporcional)
    End If
    '----- Obtengo Recargos de Pagos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                "TipoPago = 1"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(2) = IIf(IsNull(D5!SImportePagado), 0, D5!SImportePagado)
    End If
    '----- Obtengo Comisión por ReEstructura Préstamo
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                "Estatus = 'A' AND " & _
                "TipoPago = 2"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(20) = IIf(IsNull(D5!SImportePagado), 0, D5!SImportePagado)
    End If
    '----- Obtengo Capital y Comisión por Cambio de Plan de Pago
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ValorProporcional) AS SValorProporcional, Sum(Prestamo) AS SPrestamo FROM SICAEBoletasCanceladasVirtual " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaCancelada = '" & VFechaBuscar & "' AND " & _
                "Estatus = 'A'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(16) = IIf(IsNull(D5!SValorProporcional), 0, D5!SValorProporcional)
       VCantidades(17) = IIf(IsNull(D5!SPrestamo), 0, D5!SPrestamo)
    End If
    '----- Obtengo Comisión por Cambiate a Plan Tradicional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ComisionProporcional) AS SComisionProporcional, Sum(CapitalCancelar) AS SCapitalCancelar FROM SICAEBoletasCambiateTradicional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaCambiate = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(18) = IIf(IsNull(D5!SComisionProporcional), 0, D5!SComisionProporcional)
       VCantidades(19) = IIf(IsNull(D5!SCapitalCancelar), 0, D5!SCapitalCancelar)
    End If
    '----- Obtengo Notas de Extravío
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                "TipoPago IN (3,15)"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(11) = IIf(IsNull(D5!SImportePagado), 0, D5!SImportePagado)
    End If
    '----- Obtengo Préstamos Nuevos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
                "FechaBoleta = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(12) = IIf(IsNull(D5!SPrestamo), 0, D5!SPrestamo)
    End If
    '*********************************
    '*                               *
    '*     T R A D I C I O N A L     *
    '*                               *
    '*********************************
    '----- Obtengo Refrendos
    Set D5 = New ADODB.Recordset
Sql = "SELECT Sum(Importe) AS STotal FROM SICAEMovimientosCaja " & _
      "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
            "TipoMovimiento = 3 AND " & _
            "Estatus = 'A' AND " & _
            "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(4) = IIf(IsNull(D5!STotal), 0, D5!STotal)
    End If
    '----- Obtengo Recargos de Refrendos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago = 11 AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(5) = IIf(IsNull(D5!SRecargos), 0, D5!SRecargos)
    End If
    '----- Obtengo Liquidaciones
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SPrestamo, Sum(InteresTotal) AS SInteresTotal FROM SICAEMovimientosCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento IN (4,5,6) AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(6) = IIf(IsNull(D5!SPrestamo), 0, D5!SPrestamo)
       VCantidades(7) = IIf(IsNull(D5!SInteresTotal), 0, D5!SInteresTotal)
    End If
    '----- Obtengo Recargos de Liquidaciones
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SRecargos FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPago IN (12,13,14) AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(8) = IIf(IsNull(D5!SRecargos), 0, D5!SRecargos)
    End If
    '----- Obtengo Pagos por Liquidación de Adjudicación
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(CapitalLiquidacion) AS SumaCapitalRestante, Sum(ComisionProporcional) AS SumaComisionProporcional, Sum(ComisionRestante) AS SumaComisionRestante FROM SICAEBoletasLiquidacionAdjudicacion " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "FechaLiquidacion = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(43) = IIf(IsNull(D5!SumaCapitalRestante), 0, D5!SumaCapitalRestante)
       VCantidades(44) = IIf(IsNull(D5!SumaComisionProporcional), 0, D5!SumaComisionProporcional)
    End If
    '----- Obtengo Notas de Crédito Tradicional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "FechaNota = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(23) = IIf(IsNull(D5!SNotas), 0, D5!SNotas)
    End If
    '----- Obtengo Notas de Crédito Fijos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Cantidad) AS SNotas FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPrestamo = 'PF' AND " & _
                "FechaNota = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(32) = IIf(IsNull(D5!SNotas), 0, D5!SNotas)
    End If
    '----- Obtengo Préstamos Nuevos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Prestamo) AS SPrestamo FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoPrestamo = 'TR' AND " & _
                "Estatus <> 'CA' AND " & _
                "Estatus <> 'CI' AND " & _
                "Estatus <> 'CN' AND " & _
                "FechaBoleta = '" & VFechaBuscar & "' "
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(13) = IIf(IsNull(D5!SPrestamo), 0, D5!SPrestamo)
    End If
    '*************************
    '*                       *
    '*     J O Y E R I A     *
    '*                       *
    '*************************
    '----- Obtengo Ventas de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasJoyeriaGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(26) = IIf(IsNull(D5!STotalPagar), 0, D5!STotalPagar)
    End If
    '----- Obtengo Separado y Pagos de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(27) = VCantidades(27) + IIf(IsNull(D5!Importe), 0, D5!Importe)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(28) = VCantidades(28) + IIf(IsNull(D5!Importe), 0, D5!Importe)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '*******************************************
    '*                                         *
    '*     DEPOSITO DE VOUCHERS DE JOYERIA     *
    '*                                         *
    '*******************************************
    '----- Obtengo Ventas de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasJoyeriaGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "Modo IN ('V','D','M') AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(41) = VCantidades(41) + IIf(IsNull(D5!SImporteVoucher), 0, D5!SImporteVoucher) + IIf(IsNull(D5!SImporteDebito), 0, D5!SImporteDebito)
    End If
    '----- Obtengo Separado y Pagos de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('S','P') AND " & _
                "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D5!ImporteVoucher), 0, D5!ImporteVoucher) + IIf(IsNull(D5!ImporteDebito), 0, D5!ImporteDebito)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Joyería
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.SaldoPagar, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaGeneral.Caja, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasJoyeriaPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D5!ImporteVoucher), 0, D5!ImporteVoucher) + IIf(IsNull(D5!ImporteDebito), 0, D5!ImporteDebito)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '***********************************
    '*                                 *
    '*     E L E C T R O N I C O S     *
    '*                                 *
    '***********************************
    '----- Obtengo Ventas de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(TotalPagar) AS STotalPagar FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(71) = IIf(IsNull(D5!STotalPagar), 0, D5!STotalPagar)
    End If
    '----- Obtengo Separado y Pagos de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar , SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(72) = VCantidades(72) + IIf(IsNull(D5!Importe), 0, D5!Importe)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(73) = VCantidades(73) + IIf(IsNull(D5!Importe), 0, D5!Importe)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '************************************************
    '*                                              *
    '*     DEPOSITO DE VOUCHERS DE ELECTRONICOS     *
    '*                                              *
    '************************************************
    '----- Obtengo Ventas de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImporteVoucher) AS SImporteVoucher, Sum(ImporteDebito) AS SImporteDebito FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
                "Modo IN ('V','D','M') AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(41) = VCantidades(41) + IIf(IsNull(D5!SImporteVoucher), 0, D5!SImporteVoucher) + IIf(IsNull(D5!SImporteDebito), 0, D5!SImporteDebito)
    End If
    '----- Obtengo Separado y Pagos de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta IN ('S','P') AND " & _
                "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D5!ImporteVoucher), 0, D5!ImporteVoucher) + IIf(IsNull(D5!ImporteDebito), 0, D5!ImporteDebito)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.ImporteVoucher, SICAEVentasElectronicosPagos.ImporteDebito, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosGeneral.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasElectronicosPagos.Modo IN ('V','D','M') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEVentasElectronicosPagos.FechaPago = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             VCantidades(41) = VCantidades(41) + IIf(IsNull(D5!ImporteVoucher), 0, D5!ImporteVoucher) + IIf(IsNull(D5!ImporteDebito), 0, D5!ImporteDebito)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '*************************************
    '*                                   *
    '*     COMPRA - VENTA DE DOLARES     *
    '*                                   *
    '*************************************
    '----- Obtengo Venta de Dólares
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(CantidadPesos) AS SVentaDolares FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 2 AND " & _
                "Estatus = 'A' AND " & _
                "Fecha = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(9) = IIf(IsNull(D5!SVentaDolares), 0, D5!SVentaDolares)
    End If
    '----- Obtengo Compra de Dólares
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(CantidadPesos) AS SCompraDolares FROM SICAEDolares " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoMovimiento = 1 AND " & _
                "Estatus = 'A' AND " & _
                "Fecha = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(14) = IIf(IsNull(D5!SCompraDolares), 0, D5!SCompraDolares)
    End If
    '*****************************************************
    '*                                                   *
    '*     APORTACIONES Y RETIROS DE MONEDA NACIONAL     *
    '*                                                   *
    '*****************************************************
    '----- Obtengo Aportaciones Moneda Nacional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesMonedaNacional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "CajaCorporativo = 1 AND " & _
                "FechaAportacion = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(10) = IIf(IsNull(D5!SAportaciones), 0, D5!SAportaciones)
    End If
    '----- Obtengo Retiros Moneda Nacional
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosMonedaNacional " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "CajaCorporativo = 1 AND " & _
                "FechaRetiro = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(15) = IIf(IsNull(D5!SRetiros), 0, D5!SRetiros)
    End If
    '****************************
    '*                          *
    '*     GASTOS GENERALES     *
    '*                          *
    '****************************
    '----- Gastos Generales
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SGastosGenerales FROM SICAEGastosGenerales " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "GastoPorComprobar = 0 AND " & _
                "FechaGasto = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(29) = IIf(IsNull(D5!SGastosGenerales), 0, D5!SGastosGenerales)
    End If
    '----- Entradas a Caja
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SEntradas FROM SICAEGastosEntradasCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaEntrada = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(30) = IIf(IsNull(D5!SEntradas), 0, D5!SEntradas)
    End If
    '----- Salidas de Caja
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SSalidas FROM SICAEGastosSalidasCaja " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaSalida = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(33) = IIf(IsNull(D5!SSalidas), 0, D5!SSalidas)
    End If
    '***********************************
    '*                                 *
    '*     O R O    Y    P L A T A     *
    '*                                 *
    '***********************************
    '----- Compra de Oro y Plata
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Total) AS STotal FROM SICAEOroPlataGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus IN ('V', 'S') AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(39) = IIf(IsNull(D5!STotal), 0, D5!STotal)
    End If
    '*************************************************
    '*                                               *
    '*     P A G O S    D E    S E R V I C I O S     *
    '*                                               *
    '*************************************************
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte, Sum(Comision) AS SumaComision FROM SICAEPagosServicios " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FechaPago = '" & VFechaBuscar & "' AND " & _
                "Estatus = 'A'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(75) = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
       VCantidades(76) = IIf(IsNull(D5!SumaComision), 0, D5!SumaComision)
    End If
    '----- Determino Valores de PAGOS DE SERVICIOS para Reporte
    VCantidades(63) = VCantidades(75)
    VCantidades(64) = VCantidades(76)
    '***************************
    '*                         *
    '*     A B O N I T O S     *
    '*                         *
    '***************************
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
                "FechaMovimiento = '" & VFechaBuscar & "' AND " & _
                "TipoPago IN (20)"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCantidades(77) = IIf(IsNull(D5!SImportePagado), 0, D5!SImportePagado)
    End If
    '----- Calculo Saldo Final
    DameSaldoFinalCORPORATIVO = VSaldoInicial + VCantidades(1) + VCantidades(2) + VCantidades(3) + VCantidades(9) + VCantidades(26) + VCantidades(27) + VCantidades(28) + VCantidades(71) + VCantidades(72) + VCantidades(73) + _
                                VCantidades(10) + VCantidades(11) + VCantidades(34) + VCantidades(20) + VCantidades(16) + VCantidades(18) + VCantidades(4) + VCantidades(5) + _
                                VCantidades(6) + VCantidades(8) + VCantidades(24) + VCantidades(25) + VCantidades(30) + VCantidades(21) + VCantidades(22) + VCantidades(7) + VCantidades(43) + VCantidades(44) + VCantidades(63) + VCantidades(64) + VCantidades(77) - _
                                VCantidades(23) - VCantidades(32) - (VCantidades(12) - VCantidades(17) - VCantidades(19)) - VCantidades(13) - VCantidades(14) - VCantidades(15) - _
                                VCantidades(29) - VCantidades(33) - VCantidades(39) - VCantidades(41) - VCantidades(21) - VCantidades(22) - VCantidades(43) - VCantidades(44)
End Function
Function DameGastosPendientes(F As String, Con As String) As Double
    '----- Obtengo Gastos Generales PENDIENTES de PAGO
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "FechaGasto <= '" & Format(F, "yyyymmdd") & "' AND " & _
                                                                             "Estatus = 'A' AND " & _
                                                                             "NoConcepto " & Con & " AND " & _
                                                                             "Pagado = 'NO'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameGastosPendientes = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    Else
       DameGastosPendientes = 0
    End If
    D5.Close
End Function
Sub AplicaABONITOS(S As Integer, F As String, Bol As Long)
    '----- Aplico ABONITOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEAbonitos WHERE NoSucursal = " & S & " AND " & _
                                            "FolioBoleta = " & Bol & " AND " & _
                                            "FechaPendiente = '" & F & "' AND " & _
                                            "Aplicado = 'NO'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- APLICO Abonito
             Sql = "UPDATE SICAEAbonitos SET FechaPendiente = ' ',  " & _
                                            "FechaAplicacion = '" & F & "',  " & _
                                            "Aplicado = 'SI' " & _
                                            "WHERE NoSucursal = " & S & " AND " & _
                                                  "FolioBoleta = " & Bol & " AND " & _
                                                  "FechaPendiente = '" & F & "' AND " & _
                                                  "Aplicado = 'NO'"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
End Sub
Sub AplicaABONITOSAdEx(S As Integer, Bol As Long, Es As String)
    '----- Aplico ABONITOS para Adjudicados y Extemporáneos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEAbonitos WHERE NoSucursal = " & S & " AND " & _
                                            "FolioBoleta = " & Bol & " AND " & _
                                            "Aplicado = 'NO'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- APLICO Abonito
             Sql = "UPDATE SICAEAbonitos SET FechaPendiente = ' ',  " & _
                                            "FechaAplicacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "',  " & _
                                            "Aplicado = '" & Es & "' " & _
                                            "WHERE NoSucursal = " & S & " AND " & _
                                                  "FolioBoleta = " & Bol & " AND " & _
                                                  "Aplicado = 'NO'"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
End Sub
Sub ReviveABONITOS(S As Integer, F As String, Bol As Long)
    '----- Revive ABONITOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEAbonitos WHERE NoSucursal = " & S & " AND " & _
                                            "FolioBoleta = " & Bol & " AND " & _
                                            "FechaAplicacion = '" & F & "' AND " & _
                                            "Aplicado = 'SI'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- APLICO Abonito
             Sql = "UPDATE SICAEAbonitos SET FechaPendiente = ' ',  " & _
                                            "FechaAplicacion = ' ',  " & _
                                            "Aplicado = 'NO' " & _
                                            "WHERE NoSucursal = " & S & " AND " & _
                                                  "FolioBoleta = " & Bol & " AND " & _
                                                  "FechaAplicacion = '" & F & "' AND " & _
                                                  "Aplicado = 'SI'"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
End Sub
Sub ReviveABONITOSAdEx(S As Integer, Bol As Long, Es As String)
    '----- Revive ABONITOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEAbonitos WHERE NoSucursal = " & S & " AND " & _
                                            "FolioBoleta = " & Bol & " AND " & _
                                            "Aplicado = '" & Es & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       While Not D5.EOF
             '----- APLICO Abonito
             Sql = "UPDATE SICAEAbonitos SET FechaPendiente = ' ',  " & _
                                            "FechaAplicacion = ' ',  " & _
                                            "Aplicado = 'NO' " & _
                                            "WHERE NoSucursal = " & S & " AND " & _
                                                  "FolioBoleta = " & Bol & " AND " & _
                                                  "Aplicado = '" & Es & "'"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
End Sub
Function DameEntradasPrestamos(F As String, Con As String) As Double
    '----- Obtengo Entradas PRESTAMO (GASTOS NEGATIVOS)
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                "FechaEntrada <= '" & Format(F, "yyyymmdd") & "' AND " & _
                                                                                "Pagado = 'NO' AND " & _
                                                                                "Estatus = 'A' AND " & _
                                                                                "NoConcepto " & Con
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameEntradasPrestamos = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    Else
       DameEntradasPrestamos = 0
    End If
    D5.Close
End Function
Function DameAbonitosNOAplicados() As Double
    '----- Obtengo ABONITOS No Aplicados TODOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte FROM SICAEAbonitos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                      "Aplicado = 'NO'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameAbonitosNOAplicados = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    Else
       DameAbonitosNOAplicados = 0
    End If
    D5.Close
End Function
Sub AfectaInventarioBilleteMonedaGENERAL(S As Integer, F As Long, T As String, Fec As String, Caja As Integer, Prov As String, Signo As String, NP As Integer)
    Dim FolioInventario As Long
    '*********************************************************
    '*                                                       *
    '*     Afectación de INVENTARIO de BILLETE / MONEDA      *
    '*                                                       *
    '*********************************************************
    Set D5 = New ADODB.Recordset
    If NP = 0 Then
       '----- SIN PAGO
       Sql = "SELECT * FROM SICAEMovimientosBilletesMonedas WHERE NoSucursal = " & S & " AND " & _
                                                                 "Tipo = '" & T & "' AND " & _
                                                                 "Fecha = '" & Fec & "' AND " & _
                                                                 "NoCaja = " & Caja & " AND " & _
                                                                 "Proviene = '" & Prov & "' AND " & _
                                                                 "Folio = " & F
    Else
       '----- CON PAGO
       Sql = "SELECT * FROM SICAEMovimientosBilletesMonedas WHERE NoSucursal = " & S & " AND " & _
                                                                 "Tipo = '" & T & "' AND " & _
                                                                 "Fecha = '" & Fec & "' AND " & _
                                                                 "NoCaja = " & Caja & " AND " & _
                                                                 "Proviene = '" & Prov & "' AND " & _
                                                                 "Folio = " & F & " AND " & _
                                                                 "NoPago = " & NP
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Afecto el Inventario de Billetes y Monedas
       If D5!B1000 <> 0 Then
          '----- Billetes de 1000 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET B1000 = B1000 " & Signo & " " & D5!B1000 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!B500 <> 0 Then
          '----- Billetes de 500 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET B500 = B500 " & Signo & " " & D5!B500 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!B200 <> 0 Then
          '----- Billetes de 200 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET B200 = B200 " & Signo & " " & D5!B200 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!B100 Then
          '----- Billetes de 100 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET B100 = B100 " & Signo & " " & D5!B100 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!B50 <> 0 Then
          '----- Billetes de 50 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET B50 = B50 " & Signo & " " & D5!B50 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!B20 <> 0 Then
          '----- Billetes de 20 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET B20 = B20 " & Signo & " " & D5!B20 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!M10 <> 0 Then
          '----- Monedas de 10 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET M10 = M10 " & Signo & " " & D5!M10 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!M5 <> 0 Then
          '----- Monedas de 5 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET M5 = M5 " & Signo & " " & D5!M5 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!M2 <> 0 Then
          '----- Monedas de 2 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET M2 = M2 " & Signo & " " & D5!M2 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!M1 <> 0 Then
          '----- Monedas de 1 Pesos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET M1 = M1 " & Signo & " " & D5!M1 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!C50 <> 0 Then
          '----- Monedas de 0.50 Centavos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET C50 = C50 " & Signo & " " & D5!C50 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!C20 <> 0 Then
          '----- Monedas de 0.20 Centavos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET C20 = C20 " & Signo & " " & D5!C20 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!C10 <> 0 Then
          '----- Monedas de 0.10 Centavos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET C10 = C10 " & Signo & " " & D5!C10 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       If D5!C01 <> 0 Then
          '----- Monedas de 0.01 Centavos
          Sql = "UPDATE SICAEInventarioBilletesMonedas SET C01 = C01 " & Signo & " " & D5!C01 & " " & _
                                                          "WHERE NoSucursal = " & S & " AND " & _
                                                                "NoCaja = " & Caja
          SCONEXION.Execute (Sql)
       End If
       '----- Registro del Movimiento de Inventario de Billete / Moneda CANCELADO
       FolioInventario = DameFolioInventarioBilletesSiguiente(S)
       Sql = "INSERT INTO SICAEMovimientosBilletesMonedas(NoSucursal, NoCaja, FolioMovimiento, Fecha, Hora, Tipo, Proviene, Folio, NoPago, NoUsuario, Importe, B1000, B500, B200, B100, B50, B20, M100, M50, M20, M10, M5, M2, M1, C50, C20, C10, C01) " & _
             "VALUES(" & S & ", " & Caja & ", " & FolioInventario & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(DeterminaHoraServidor(), "hh:mm:ss") & "', '" & IIf(Signo = "+", "ENTRADA", "SALIDA") & "', '" & Left("CANCELACION DE " + Trim(Prov), 50) & "', " & F & ", 0, " & _
              NoUsuarioGLOBAL & ", " & D5!Importe & ", " & D5!B1000 & ", " & D5!B500 & ", " & D5!B200 & ", " & D5!B100 & ", " & D5!B50 & ", " & D5!B20 & ", 0, 0, 0, " & _
              D5!M10 & ", " & D5!M5 & ", " & D5!M2 & ", " & D5!M1 & ", " & D5!C50 & ", " & D5!C20 & ", " & D5!C10 & ", " & D5!C01 & ")"
       SCONEXION.Execute (Sql)
    End If
End Sub
Function DameImporteEntrada(S As Integer, F As Long) As Double
    '----- Obtengo el Importe de la Entrada a Caja
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & S & " AND " & _
                                                      "FolioEntrada = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameImporteEntrada = IIf(IsNull(D5!Importe), 0, D5!Importe)
    Else
       DameImporteEntrada = 0
    End If
    D5.Close
End Function
Function DameConceptoEntrada(S As Integer, F As Long) As Integer
    '----- Obtengo el Concepto de la Entrada a Caja
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & S & " AND " & _
                                                      "FolioEntrada = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConceptoEntrada = IIf(IsNull(D5!NoConcepto), 0, D5!NoConcepto)
    Else
       DameConceptoEntrada = 0
    End If
    D5.Close
End Function
Function DameEntradaPagado(S As Integer, F As Long) As String
    '----- Verifico si es una Entrada PAGADA
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & S & " AND " & _
                                                      "FolioEntrada = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameEntradaPagado = IIf(IsNull(D5!Pagado), "*", D5!Pagado)
    Else
       DameEntradaPagado = "*"
    End If
    D5.Close
End Function
Function DameBonificacionesTradicional(S As Integer, FB As Long, FN As String, TP As String, Boni As String) As Double
    '----- Obtengo Bonificacion para Tradicional
    Set D4 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAENotasCredito.Cantidad) AS SumaImporte " & _
          "FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & S & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPrestamo = '" & TP & "' AND " & _
                "Autorizo = '" & Boni & "' AND " & _
                "FolioBoleta = " & FB & " AND " & _
                "FechaNota = '" & FN & "'"
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       DameBonificacionesTradicional = IIf(IsNull(D4!SumaImporte), 0, D4!SumaImporte)
    Else
       DameBonificacionesTradicional = 0
    End If
    D4.Close
End Function
Function DameDiaInicio(F As String) As Integer
    '----- Obtengo Día de una Fecha
    Select Case F
           Case Is = "DOM"
                DameDiaInicio = 1
           Case Is = "LUN"
                DameDiaInicio = 2
           Case Is = "MAR"
                DameDiaInicio = 3
           Case Is = "MIE"
                DameDiaInicio = 4
           Case Is = "JUE"
                DameDiaInicio = 5
           Case Is = "VIE"
                DameDiaInicio = 6
           Case Is = "SAB"
                DameDiaInicio = 7
    End Select
End Function
Function DameFechaInicialSalidasCartera(SCI As String, Fec As String) As String
    '----- Obtegno Fecha INICIAL de Salidas de Cartera
    Dim DiaFecha As Integer
    Dim DiaInicio As Integer
    Dim FRetro As Date
    Dim Cuenta As Integer
    '----- Obtengo Día de la Fecha
    DiaFecha = Weekday(CDate(Fec))
    DiaInicio = DameDiaInicio(SCI)
    '----- Valido si es la misma
    If DiaInicio = DiaFecha Then
       DameFechaInicialSalidasCartera = Format(Fec, "yyyymmdd")
       Exit Function
    End If
    '----- Retrocedo 1 Día
    Cuenta = 1
Retro:
    FRetro = CDate(Fec) - Cuenta
    DiaFecha = Weekday(FRetro)
    If DiaInicio = DiaFecha Then
       DameFechaInicialSalidasCartera = Format(FRetro, "yyyymmdd")
       Exit Function
    Else
       Cuenta = Cuenta + 1
       GoTo Retro
    End If
End Function
Function DameFechaFinalSalidasCartera(SCI As String, Fec As String) As String
    '----- Obtegno Fecha FINAL de Salidas de Cartera
    Dim DiaFecha As Integer
    Dim DiaInicio As Integer
    Dim FRetro As Date
    Dim Cuenta As Integer
    '----- Obtengo Día de la Fecha
    DiaFecha = Weekday(CDate(Fec))
    DiaInicio = DameDiaInicio(SCI)
    '----- Valido si es la misma
    If DiaInicio = DiaFecha Then
       DameFechaFinalSalidasCartera = Format(Fec, "yyyymmdd")
       Exit Function
    End If
    '----- Avanzo 1 Día
    Cuenta = 1
Retro:
    FRetro = CDate(Fec) + Cuenta
    DiaFecha = Weekday(FRetro)
    If DiaInicio = DiaFecha Then
       DameFechaFinalSalidasCartera = Format(FRetro, "yyyymmdd")
       Exit Function
    Else
       Cuenta = Cuenta + 1
       GoTo Retro
    End If
End Function
Function DameRecargosSalidaCartera(FI As String, FF As String) As Double
    '----- Obtengo RECARGOS de Salidas de Cartera
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SumaImporte " & _
          "FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'A' AND " & _
               "(FechaMovimiento >= '" & FI & "' AND " & _
                "FechaMovimiento <= '" & FF & "') AND " & _
                "TipoPago IN (1,4,6,11,12,13,14)"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameRecargosSalidaCartera = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    Else
       DameRecargosSalidaCartera = 0
    End If
    D5.Close
End Function
Function DameAlmacenajeSalidaCartera(FI As String, FF As String) As Double
    Dim LBonificacion As String
    Dim VBonificacion As Double
    Dim PBonificacion As Double
    Dim VInteresAlmacenaje As Double
    Dim VInteresAdministracion As Double
    Dim VInteresCustodia As Double
    Dim VInteresInteresDividido As Double
    Dim VInteresIvaInteres As Double
    Dim VAjuste As Double
    Dim VBInteresAlmacenaje As Double
    Dim VBInteresAdministracion As Double
    Dim VBInteresCustodia As Double
    Dim VBInteresInteresDividido As Double
    Dim VBInteresIvaInteres As Double
    '----- Obtengo ALMACENAJE de Salidas de Cartera
    DameAlmacenajeSalidaCartera = 0
    '***********************
    '*                     *
    '*      P A G O S      *
    '*                     *
    '***********************
    Set D5 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento, SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, " & _
                    "SICAEPagosFijos.PInteresDividido, SICAEPagosFijos.PIvaInteres, SICAEBoletas.TipoPrestamo " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & FI & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & FF & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento,SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, " & _
                    "SICAEPagosFijos.PInteresDividido, SICAEPagosFijos.PIvaInteres, SICAEBoletas.TipoPrestamo " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & FI & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & FF & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC')"
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Recorro todos los registros seleccionados
       While Not D5.EOF
             '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
             If D5!EstatusBoleta = "FC" And D5!EstatusPagoFijo = "PC" Then
             Else
                If D5!EstatusPagoFijo = "PT" Then
                   '----- Obtengo Almacenaje
                   DameAlmacenajeSalidaCartera = DameAlmacenajeSalidaCartera + D5!PAlmacenaje
                Else
                   If D5!EstatusBoleta = "FA" And D5!EstatusPagoFijo = "PC" Then
                      '----- Obtengo Almacenaje de Liquidaciones Totales PENALIZACION
                      DameAlmacenajeSalidaCartera = DameAlmacenajeSalidaCartera + D5!PAlmacenaje
                   End If
                End If
             End If
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '***********************************
    '*                                 *
    '*      T R A D I C I O N A L      *
    '*                                 *
    '***********************************
    Set D5 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, " & _
                    "SICAEBoletas.Custodia, SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, " & _
                    "SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & FI & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & FF & "')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEBoletasTradicional.Almacenaje, SICAEBoletasTradicional.Administracion, " & _
                    "SICAEBoletasTradicional.Custodia, SICAEBoletasTradicional.InteresDividido, SICAEBoletasTradicional.IvaInteres, " & _
                    "SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & FI & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & FF & "')"
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       '----- Recorro todos los registros seleccionados
       While Not D5.EOF
             '----- Determino Posible Bonificación
             LBonificacion = ""
             If D5!TipoMovimiento = 3 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR REFRENDO"
             End If
             If D5!TipoMovimiento = 4 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION"
             End If
             If D5!TipoMovimiento = 5 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL"
             End If
             If D5!TipoMovimiento = 6 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS"
             End If
             '----- Verifico si Hay Bonificación
             VBonificacion = DameBonificacionesTradicional(NoSucursalGLOBAL, D5!folio, D5!FechaMovimiento, "TR", LBonificacion)
             '----- Caclulo Total
             If VBonificacion = 0 Then
                '----- SIN BONIFICACION
                VInteresAlmacenaje = D5!Almacenaje
             Else
                '----- CON BONIFICACION
                PBonificacion = Val(Format((VBonificacion / (D5!Administracion + D5!Custodia + D5!InteresDividido + D5!IvaInteres)), "000000000000000.00"))
                VBInteresAdministracion = Val(Format(D5!Administracion * PBonificacion, "000000000000000.00"))
                VBInteresCustodia = Val(Format(D5!Custodia * PBonificacion, "000000000000000.00"))
                VBInteresInteresDividido = Val(Format(D5!InteresDividido * PBonificacion, "000000000000000.00"))
                VBInteresIvaInteres = Val(Format(D5!IvaInteres * PBonificacion, "000000000000000.00"))
                '----- Ajusto CENTAVOS
                VAjuste = Val(Format(Val(Format(VBInteresAdministracion + VBInteresCustodia + VBInteresInteresDividido + VBInteresIvaInteres, "000000000000000.00")) - _
                          Val(Format(VBonificacion, "000000000000000.00")), "000000000000000.00"))
                VBInteresInteresDividido = VBInteresInteresDividido - VAjuste
                '----- Resto Bonificación
                VInteresAlmacenaje = Val(Format(D5!Almacenaje, "000000000000000.00"))
                VInteresAdministracion = Val(Format(D5!Administracion - VBInteresAdministracion, "000000000000000.00"))
                VInteresCustodia = Val(Format(D5!Custodia - VBInteresCustodia, "000000000000000.00"))
                VInteresInteresDividido = Val(Format(D5!InteresDividido - VBInteresInteresDividido, "000000000000000.00"))
                VInteresIvaInteres = Val(Format(D5!IvaInteres - VBInteresIvaInteres, "000000000000000.00"))
             End If
             '----- Sumo Almacenaje
             DameAlmacenajeSalidaCartera = DameAlmacenajeSalidaCartera + VInteresAlmacenaje
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    D5.Close
End Function
Function DameComprasSalidaCartera(FI As String, FF As String) As Double
    '----- Obtengo COMPRAS ORO Y PLATA MENORES DE 100 de Salidas de Cartera
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(Total) AS SumaImporte " & _
          "FROM SICAEOroPlataGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus IN ('V', 'S') AND " & _
               "(FechaMovimiento >= '" & FI & "' AND " & _
                "FechaMovimiento <= '" & FF & "')"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameComprasSalidaCartera = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    Else
       DameComprasSalidaCartera = 0
    End If
    D5.Close
End Function
Function DameVentasElectronicosSalidaCartera(FI As String, FF As String) As Double
    DameVentasElectronicosSalidaCartera = 0
    '----- Obtengo VENTAS ELECTRONICOS de Salidas de Cartera
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(TotalPagar) AS STotalPagar " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "TipoVenta = 'T' AND " & _
                "Estatus IN ('A','E') AND " & _
               "(FechaMovimiento >= '" & FI & "' AND " & _
                "FechaMovimiento <= '" & FF & "')"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameVentasElectronicosSalidaCartera = DameVentasElectronicosSalidaCartera + IIf(IsNull(D5!STotalPagar), 0, D5!STotalPagar)
    End If
    '----- Obtengo Separado y Pagos de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta IN ('S', 'P') AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasElectronicosPagos.FechaPago >= '" & FI & "' AND " & _
                "SICAEVentasElectronicosPagos.FechaPago <= '" & FF & "')"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             DameVentasElectronicosSalidaCartera = DameVentasElectronicosSalidaCartera + IIf(IsNull(D5!Importe), 0, D5!Importe)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    '----- Obtengo Liquidaciones de Separado de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasElectronicosGeneral.NoSucursal, SICAEVentasElectronicosGeneral.FolioRemision, SICAEVentasElectronicosGeneral.Modo, SICAEVentasElectronicosPagos.NoPago, SICAEVentasElectronicosPagos.FechaPago, SICAEVentasElectronicosPagos.Importe, SICAEVentasElectronicosPagos.SaldoPagar, SICAEVentasElectronicosPagos.Estatus, SICAEVentasElectronicosPagos.TipoVenta, SICAEVentasElectronicosGeneral.Cliente, SICAEVentasElectronicosGeneral.TotalPagar, SICAEVentasElectronicosPagos.Caja, SICAEVentasElectronicosGeneral.FolioNota " & _
          "FROM SICAEVentasElectronicosGeneral " & _
          "INNER JOIN SICAEVentasElectronicosPagos ON SICAEVentasElectronicosGeneral.NoSucursal = SICAEVentasElectronicosPagos.NoSucursal AND " & _
                                                     "SICAEVentasElectronicosGeneral.FolioRemision = SICAEVentasElectronicosPagos.FolioRemision " & _
          "WHERE SICAEVentasElectronicosPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasElectronicosPagos.TipoVenta = 'L' AND " & _
                "SICAEVentasElectronicosGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasElectronicosPagos.FechaPago >= '" & FI & "' AND " & _
                "SICAEVentasElectronicosPagos.FechaPago <= '" & FF & "')"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Acumulo Importe
             DameVentasElectronicosSalidaCartera = DameVentasElectronicosSalidaCartera + IIf(IsNull(D5!Importe), 0, D5!Importe)
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    D5.Close
End Function
Function DameBonificacionesTradicionalTOTAL(S As Integer, FB As Long, TP As String, Boni As String, FI As String, FF As String) As Double
    '----- Obtengo Bonificacion para Tradicional
    Set D4 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAENotasCredito.Cantidad) AS SumaImporte " & _
          "FROM SICAENotasCredito " & _
          "WHERE NoSucursal = " & S & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPrestamo = '" & TP & "' AND " & _
                "Autorizo IN (" & Boni & ") AND " & _
                "FolioBoleta = " & FB & " AND " & _
               "(FechaNota >= '" & FI & "' AND " & _
                "FechaNota <= '" & FF & "')"
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       DameBonificacionesTradicionalTOTAL = IIf(IsNull(D4!SumaImporte), 0, D4!SumaImporte)
    Else
       DameBonificacionesTradicionalTOTAL = 0
    End If
    D4.Close
End Function
Function DameSaldoCaja(NC As Integer) As Double
    DameSaldoCaja = 0
    '----- Obtengo Saldo de Caja
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEInventarioBilletesMonedas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NC
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoCaja = DameSaldoCaja + (D5!B1000 * 1000)
       DameSaldoCaja = DameSaldoCaja + (D5!B500 * 500)
       DameSaldoCaja = DameSaldoCaja + (D5!B200 * 200)
       DameSaldoCaja = DameSaldoCaja + (D5!B100 * 100)
       DameSaldoCaja = DameSaldoCaja + (D5!B50 * 50)
       DameSaldoCaja = DameSaldoCaja + (D5!B20 * 20)
       DameSaldoCaja = DameSaldoCaja + (D5!M10 * 10)
       DameSaldoCaja = DameSaldoCaja + (D5!M5 * 5)
       DameSaldoCaja = DameSaldoCaja + (D5!M2 * 2)
       DameSaldoCaja = DameSaldoCaja + (D5!M1 * 1)
       DameSaldoCaja = DameSaldoCaja + (D5!C50 * 0.5)
       DameSaldoCaja = DameSaldoCaja + (D5!C20 * 0.2)
       DameSaldoCaja = DameSaldoCaja + (D5!C10 * 0.1)
       DameSaldoCaja = DameSaldoCaja + (D5!C01 * 0.01)
    End If
    D5.Close
End Function
Function DameClienteRemision(NR As Long) As String
    '----- Obtengo El Nombre del Cliente de una Remisión Específica ELECTRONICOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FolioRemision = " & NR
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameClienteRemision = IIf(IsNull(D5!Cliente), "", Trim(D5!Cliente))
    Else
       DameClienteRemision = ""
    End If
    D5.Close
End Function
Function DameTotalRemision(NR As Long) As Double
    '----- Obtengo El TOTAL de una Remisión Específica ELECTRONICOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasElectronicosGeneral " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "FolioRemision = " & NR
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameTotalRemision = IIf(IsNull(D5!TotalPagar), 0, D5!TotalPagar)
    Else
       DameTotalRemision = 0
    End If
    D5.Close
End Function
Function DameUltimaFechaPagoELECTRONICOS(S As Integer, F As Long) As String
    '----- Obtengo Ultima Fecha de Pago de un Folio de Remisión de Electrónicos
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEVentasElectronicosPagos WHERE NoSucursal = " & S & " AND " & _
                                                                 "FolioRemision = " & F & " " & _
                                                                 "ORDER BY FechaPago DESC"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameUltimaFechaPagoELECTRONICOS = IIf(IsNull(D5!FechaPago), "No Pagos", Mid(D5!FechaPago, 7, 2) + "/" + Mid(D5!FechaPago, 5, 2) + "/" + Mid(D5!FechaPago, 1, 4))
    Else
       DameUltimaFechaPagoELECTRONICOS = "No Pagos"
    End If
    D5.Close
End Function
Function DameComisionDesglosadaBoleta(S As Integer, F As Long, Tipo As String) As Double
    '----- Obtengo Parte Parcial de la Comisión de una Boleta
    Set D5 = New ADODB.Recordset
    Select Case Tipo
           Case Is = "ALM"
                     Sql = "SELECT Almacenaje AS Importe FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                                                                "Folio = " & F
           Case Is = "ADM"
                     Sql = "SELECT Administracion AS Importe FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                                                                    "Folio = " & F
           Case Is = "CUS"
                     Sql = "SELECT Custodia AS Importe FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                                                              "Folio = " & F
           Case Is = "INT"
                     Sql = "SELECT InteresDividido AS Importe FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                                                                     "Folio = " & F
           Case Is = "IVA"
                     Sql = "SELECT IvaInteres AS Importe FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                                                                "Folio = " & F
    End Select
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameComisionDesglosadaBoleta = IIf(IsNull(D5!Importe), 0, D5!Importe)
    Else
       DameComisionDesglosadaBoleta = 0
    End If
    D5.Close
End Function
Function DamePenalizacionLiquidacion(S As Integer, F As Long, Fec As String) As Double
    '----- Obtengo PENALIZACION por Liquidación Total PAGOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SumaImporte " & _
          "FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & S & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPago = 25 AND " & _
                "FolioBoleta = " & F & " AND " & _
                "FechaMovimiento = '" & Fec & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DamePenalizacionLiquidacion = IIf(IsNull(D5!SumaImporte), 0, D5!SumaImporte)
    Else
       DamePenalizacionLiquidacion = 0
    End If
    D5.Close
End Function
Function ExistePenalizacionLiquidacion(S As Integer, F As Long) As String
    '----- Checo si Existe PENALIZACION por Liquidación Total PAGOS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & S & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPago = 25 AND " & _
                "FolioBoleta = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       ExistePenalizacionLiquidacion = "S"
    Else
       ExistePenalizacionLiquidacion = "N"
    End If
    D5.Close
End Function
Function DameBonificacionesComisionesLiquidacionTotal(S As Integer, F As Long) As Double
    '----- Obtengo Total de Bonificaciones de Comisiones por Liquidaciones Totales
    Set D5 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SUM(SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaComisiones " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & S & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.Estatus = 'FA' AND " & _
                   "SICAEMovimientosCaja.Folio = " & F
    Else
       Sql = "SELECT SUM(SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + SICAEPagosFijos.PIvaInteres) AS SumaComisiones " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & S & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.Estatus = 'FA' AND " & _
                   "SICAEMovimientosCaja.Folio = " & F
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameBonificacionesComisionesLiquidacionTotal = IIf(IsNull(D5!SumaComisiones), 0, D5!SumaComisiones)
    Else
       DameBonificacionesComisionesLiquidacionTotal = 0
    End If
    D5.Close
End Function
Function DameBonificacionesComisionesLiquidacionTotalCATEGORIA(S As Integer, F As Long, C As String) As Double
    '----- Obtengo Total de Bonificaciones de Comisiones por Liquidaciones Totales
    Set D5 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SUM(SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + " & _
                        "SICAEPagosFijos.PIvaInteres) AS SumaComisiones " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & S & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.Estatus = 'FA' AND " & _
                   "SICAEBoletas.NoCategoria IN (" & C & ") AND " & _
                   "SICAEMovimientosCaja.Folio = " & F
    Else
       Sql = "SELECT SUM(SICAEPagosFijos.PAdministracion + SICAEPagosFijos.PCustodia + SICAEPagosFijos.PInteresDividido + " & _
                        "SICAEPagosFijos.PIvaInteres) AS SumaComisiones " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & S & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.Estatus = 'FA' AND " & _
                   "SICAEBoletas.NoCategoria IN (" & C & ") AND " & _
                   "SICAEMovimientosCaja.Folio = " & F
    End If
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameBonificacionesComisionesLiquidacionTotalCATEGORIA = IIf(IsNull(D5!SumaComisiones), 0, D5!SumaComisiones)
    Else
       DameBonificacionesComisionesLiquidacionTotalCATEGORIA = 0
    End If
    D5.Close
End Function
Function DameImporteAbonito(S As Integer, F As Long, FA As Long) As Double
    '----- Obtengo si una Boleta tiene ABONITOS NO Aplicados
    Sql = "SELECT Importe FROM SICAEAbonitos WHERE NoSucursal = " & S & " AND " & _
                                                  "FolioBoleta = " & F & " AND " & _
                                                  "Folio = " & FA & " AND " & _
                                                  "Aplicado = 'NO'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameImporteAbonito = IIf(IsNull(D5!Importe), 0, D5!Importe)
    Else
       DameImporteAbonito = 0
    End If
    D5.Close
End Function
Function DameFechaBoletaMasAntigua(S As Integer) As String
    '----- Obtengo la Fecha de Boleta Más Antigua
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                                 "Estatus = 'PE' " & _
                                                 "ORDER BY FechaBoleta ASC"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaBoletaMasAntigua = IIf(IsNull(D5!FechaBoleta), Format(FechaSISTEMA, "yyyymmdd"), Format(Mid(D5!FechaBoleta, 7, 2) + "/" + Mid(D5!FechaBoleta, 5, 2) + "/" + Mid(D5!FechaBoleta, 1, 4), "yyyymmdd"))
    Else
       DameFechaBoletaMasAntigua = Format(FechaSISTEMA, "yyyymmdd")
    End If
    D5.Close
End Function
Function DameSaldoInicialBoleta(S As Integer, F As Long, Fec As String) As Double
    '----- Obtengo Saldo Inicial de la Boleta Según Inventario Diario de Boletas
    Set D5 = New ADODB.Recordset
    Sql = "SELECT (Capital + Almacenaje + Custodia + Administracion + InteresDividido + IvaInteres - PagosCapital - PagosInteres - Bonificaciones - Adjudicados) AS Saldo FROM SICAESaldosInventarioBoletas WHERE NoSucursal = " & S & " AND " & _
                                                                                                                                                                                                                 "Fecha = '" & Format(Fec, "yyyymmdd") & "' AND " & _
                                                                                                                                                                                                                 "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameSaldoInicialBoleta = IIf(IsNull(D5!Saldo), 0, Val(Format(D5!Saldo, "00000000000000.00")))
    Else
       DameSaldoInicialBoleta = 0
    End If
    D5.Close
End Function
Function DameCapitalTrabajoREAL(S As Integer) As Double
    Dim VCapitalEntradas As Double
    Dim VCapitalSalidas As Double
    '----- Inicializo Valores
    VCapitalEntradas = 0: VCapitalSalidas = 0
    '----- Obtengo el Capital de Trabajo REAL Capturado ENTRADAS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SUM(ImporteMovimiento) AS SumaImporte FROM SICAECapitalTrabajo WHERE NoSucursal = " & S & " AND " & _
                                                                                      "TipoMovimiento = 'E'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCapitalEntradas = IIf(IsNull(D5!SumaImporte), 0, Val(Format(D5!SumaImporte, "00000000000000.00")))
    Else
       VCapitalEntradas = 0
    End If
    '----- Obtengo el Capital de Trabajo REAL Capturado SALIDAS
    Set D5 = New ADODB.Recordset
    Sql = "SELECT SUM(ImporteMovimiento) AS SumaImporte FROM SICAECapitalTrabajo WHERE NoSucursal = " & S & " AND " & _
                                                                                      "TipoMovimiento = 'S'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       VCapitalSalidas = IIf(IsNull(D5!SumaImporte), 0, Val(Format(D5!SumaImporte, "00000000000000.00")))
    Else
       VCapitalSalidas = 0
    End If
    '----- Obtengo Capital de Trabajo
    DameCapitalTrabajoREAL = VCapitalEntradas - VCapitalSalidas
    D5.Close
End Function
Function DameNumeroProveedorAdjudicacion(C As String) As Double
    '----- Obtengo Número del Proveedor de Adjudicaciones
    Sql = "SELECT * FROM SICAECatalogoProveedoresAdjudicaciones WHERE RazonSocial = '" & C & "'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroProveedorAdjudicacion = IIf(IsNull(D5!NoProveedor), 0, D5!NoProveedor)
    Else
       DameNumeroProveedorAdjudicacion = 0
    End If
    D5.Close
End Function
Function DameDatosProveedorAdjudicaciones(P As Integer, Tipo As String) As String
    '----- Obtengo Datos del Proveedor de Adjudicaciones
    Sql = "SELECT * FROM SICAECatalogoProveedoresAdjudicaciones WHERE NoProveedor = " & P
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       Select Case Tipo
              Case Is = "RAZON"
                   DameDatosProveedorAdjudicaciones = IIf(IsNull(D5!RazonSocial), "", Trim(D5!RazonSocial))
              Case Is = "CALLE"
                   DameDatosProveedorAdjudicaciones = IIf(IsNull(D5!Calle), "", Trim(D5!Calle)) + " " + IIf(IsNull(D5!Colonia), "", Trim(D5!Colonia))
              Case Is = "MUNICIPIO"
                   DameDatosProveedorAdjudicaciones = IIf(IsNull(D5!Municipio), "", Trim(D5!Municipio)) + " " + IIf(IsNull(D5!Estado), "", Trim(D5!Estado))
              Case Is = "RFC"
                   DameDatosProveedorAdjudicaciones = IIf(IsNull(D5!RFC), "", Trim(D5!RFC))
              Case Is = "CODIGO"
                   DameDatosProveedorAdjudicaciones = IIf(IsNull(D5!CodigoPostal), "", Trim(D5!CodigoPostal))
       End Select
    Else
       DameDatosProveedorAdjudicaciones = ""
    End If
    D5.Close
End Function
Function DameAbonitosAplicadosAdjudicados(S As Integer, F As Long) As Double
    DameAbonitosAplicadosAdjudicados = 0
    '----- Obtengo Abonitos Aplicados a Boletas Adjudicadas
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & S & " AND " & _
                "FolioBoleta = " & F & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPago = 26"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameAbonitosAplicadosAdjudicados = IIf(IsNull(D5!SImportePagado), 0, D5!SImportePagado)
    End If
    D5.Close
End Function
Function DameAbonitosAplicadosAdjudicadosCATEGORIA(S As Integer, Fec As String, C As String, TP As String) As Double
    DameAbonitosAplicadosAdjudicadosCATEGORIA = 0
    '----- Obtengo Abonitos Aplicados a Boletas Adjudicadas POR CATEGORIA
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAEPagosAcumulados.ImportePagado) AS SumaImportePagado " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio AND " & _
                                     "SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & S & " AND " & _
                "SICAEPagosAcumulados.TipoPago = 26 AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEBoletas.NoCategoria IN (" & C & ") AND " & _
                "SICAEBoletas.TipoPrestamo = '" & TP & "' AND " & _
                "SICAEPagosAcumulados.FechaMovimiento = '" & Fec & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameAbonitosAplicadosAdjudicadosCATEGORIA = IIf(IsNull(D5!SumaImportePagado), 0, D5!SumaImportePagado)
    End If
    D5.Close
End Function
Function DameAbonitosAplicadosExtemporaneos(S As Integer, F As Long) As Double
    DameAbonitosAplicadosExtemporaneos = 0
    '----- Obtengo Abonitos Aplicados a Boletas Liquidadas por Extemporaneas
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(ImportePagado) AS SImportePagado FROM SICAEPagosAcumulados " & _
          "WHERE NoSucursal = " & S & " AND " & _
                "FolioBoleta = " & F & " AND " & _
                "Estatus = 'A' AND " & _
                "TipoPago = 27"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameAbonitosAplicadosExtemporaneos = IIf(IsNull(D5!SImportePagado), 0, D5!SImportePagado)
    End If
    D5.Close
End Function
Function DameAbonitosAplicadosExtemporaneosCATEGORIA(S As Integer, C As String, Fec As String, TP As String) As Double
    DameAbonitosAplicadosExtemporaneosCATEGORIA = 0
    '----- Obtengo Abonitos Aplicados a Boletas Liquidadas por Extemporáneas POR CATEGORIA
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Sum(SICAEPagosAcumulados.ImportePagado) AS SumaImportePagado " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio AND " & _
                                     "SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & S & " AND " & _
                "SICAEPagosAcumulados.TipoPago = 27 AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEBoletas.NoCategoria IN (" & C & ") AND " & _
                "SICAEBoletas.TipoPrestamo = '" & TP & "' AND " & _
                "SICAEPagosAcumulados.FechaMovimiento = '" & Fec & "'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameAbonitosAplicadosExtemporaneosCATEGORIA = IIf(IsNull(D5!SumaImportePagado), 0, D5!SumaImportePagado)
    End If
    D5.Close
End Function
Function DameNumeroFolioSiguienteCHEQUES(S As Integer) As Long
    '----- Obtengo Número de Folio de Cheques de la Federación
    Set D5 = New ADODB.Recordset
    Sql = "SELECT Max(NoMovimiento) AS Ultimo FROM SICAEChequesGeneral WHERE NoSucursal = " & S
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameNumeroFolioSiguienteCHEQUES = IIf(IsNull(D5!Ultimo), 0, D5!Ultimo) + 1
    Else
       DameNumeroFolioSiguienteCHEQUES = 1
    End If
    D5.Close
End Function
Function DameConsecutivoSiguienteCHEQUES() As Integer
    '----- Obtengo Consecutivo de Detalle de Cheques de la Federación
    Sql = "SELECT Max(Consecutivo) AS Maximo FROM ChequesBUFFER"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameConsecutivoSiguienteCHEQUES = IIf(IsNull(D5!Maximo), 1, D5!Maximo + 1)
    Else
       DameConsecutivoSiguienteCHEQUES = 1
    End If
    D5.Close
End Function
Function DameCHEQUES(S As Integer, M As Long) As String
    DameCHEQUES = ""
    '----- Obtengo Cheques de un Movimiento en Específico
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEChequesDetalle WHERE NoSucursal = " & S & " AND " & _
                                                  "NoMovimiento = " & M & " " & _
                                                  "ORDER BY Consecutivo"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCHEQUES = DameCHEQUES + "   NO CHEQUE         IMPORTE    " + Salto
       DameCHEQUES = DameCHEQUES + "---------------  ---------------" + Salto
       While Not D5.EOF
             '----- Concateno Cheque
             DameCHEQUES = DameCHEQUES + IIf(IsNull(D5!NoCheque), "              0", AjustaIzq(D5!NoCheque, 15)) + "  " + _
                                         IIf(IsNull(D5!Importe), "          $0.00", AjustaDer(Format(D5!Importe, "$###,###,##0.00"), 15)) + Salto
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    D5.Close
End Function
Function DameFechaVencimientoPagoTradicionalLiquidado(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Ultimo Pago Liquidado
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                      "Folio = " & F & " AND " & _
                                                      "Estatus = 'LI'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoPagoTradicionalLiquidado = IIf(IsNull(D5!FechaVencimiento), "", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
    Else
       DameFechaVencimientoPagoTradicionalLiquidado = ""
    End If
    D5.Close
End Function
Function DameFechaVencimientoPagoFijoLiquidado(S As Integer, F As Long, Fec As String) As String
    Dim NoPago As Integer
    NoPago = 0
    '----- Obtengo Número de Pago de Caja Liquidado en Fecha de Extemporánea
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                         "Folio = " & F & " AND " & _
                                                         "FechaMovimiento = '" & Fec & "' " & _
                                                         "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       NoPago = IIf(IsNull(D5!NoPago), 0, D5!NoPago)
    End If
    '----- Obtengo la Fecha del Primer Pago Liquidado en Fecha de Extemporanea
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & F & " AND " & _
                                                    "NoPago = " & NoPago & " " & _
                                                    "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoPagoFijoLiquidado = IIf(IsNull(D5!FechaVencimiento), "", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
    Else
       DameFechaVencimientoPagoFijoLiquidado = ""
    End If
    D5.Close
End Function
Function DamePenalizacionPagos(S As Integer, F As Long)
    DamePenalizacionPagos = 0
    Dim VDiasVencidos As Long
    '----- Obtengo Penalización de P A G O S
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                              "Folio = " & F & " AND " & _
                                              "Estatus = 'EN' " & _
                                              "ORDER BY NoPago"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       D5.MoveFirst
       While Not D5.EOF
             '----- Calculo Días Vencidos
             VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
             '----- Acumulo Penalización
             If VDiasVencidos = 0 Then
                DamePenalizacionPagos = DamePenalizacionPagos + IIf(IsNull(D5!PAlmacenaje), 0, D5!PAlmacenaje)
             End If
             '----- Siguiente Registro
             D5.MoveNext
       Wend
    End If
    DamePenalizacionPagos = Val(Format(DamePenalizacionPagos, "0000000000000000"))
    D5.Close
End Function
Function DameFechaVencimientoPagoTradicionalAdjudicado(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Ultimo Pago Adjudicado
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                      "Folio = " & F & " AND " & _
                                                      "Estatus = 'EN'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoPagoTradicionalAdjudicado = IIf(IsNull(D5!FechaVencimiento), "", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
    Else
       DameFechaVencimientoPagoTradicionalAdjudicado = ""
    End If
    D5.Close
End Function
Function DameFechaVencimientoPagoFijoAdjudicado(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Vencimiento del Primer Pago Adjudicado
    Set D5 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                    "Folio = " & F & " AND " & _
                                                    "Estatus = 'EN'"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaVencimientoPagoFijoAdjudicado = IIf(IsNull(D5!FechaVencimiento), "", Mid(D5!FechaVencimiento, 7, 2) + "/" + Mid(D5!FechaVencimiento, 5, 2) + "/" + Mid(D5!FechaVencimiento, 1, 4))
    Else
       DameFechaVencimientoPagoFijoAdjudicado = ""
    End If
    D5.Close
End Function
Function DameFechaPagoCaja(S As Integer, F As Long, NP As Integer) As String
    '----- Obtengo la Fecha de Pago de un Movimiento
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "NoPago = " & NP & " AND " & _
                                                   "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaPagoCaja = IIf(IsNull(D5!FechaMovimiento), "", Mid(D5!FechaMovimiento, 7, 2) + "/" + Mid(D5!FechaMovimiento, 5, 2) + "/" + Mid(D5!FechaMovimiento, 1, 4))
    Else
       DameFechaPagoCaja = ""
    End If
    D5.Close
End Function
Function DameUsuarioPagoCaja(S As Integer, F As Long, NP As Integer) As String
    '----- Obtengo el Usuario de Pago de un Movimiento
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "NoPago = " & NP & " AND " & _
                                                   "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameUsuarioPagoCaja = IIf(IsNull(D5!NoUsuario), "", DameUsuario(D5!NoUsuario))
    Else
       DameUsuarioPagoCaja = ""
    End If
    D5.Close
End Function
Function DameCajaPagoCaja(S As Integer, F As Long, NP As Integer) As Integer
    '----- Obtengo la Caja de Pago de un Movimiento
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "NoPago = " & NP & " AND " & _
                                                   "Estatus = 'A'"
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCajaPagoCaja = IIf(IsNull(D5!Caja), 0, D5!Caja)
    Else
       DameCajaPagoCaja = 0
    End If
    D5.Close
End Function
Function DameCuantosPrestamosTieneCliente(NC As Long) As Long
    '----- Obtengo cuantos Préstamos ha Tenido un Cliente
    Sql = "SELECT COUNT(Folio) AS Cuantos FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "NoCliente = " & NC & " AND " & _
                                                                 "Estatus <> 'CA' AND " & _
                                                                 "Estatus <> 'CI' AND " & _
                                                                 "Estatus <> 'CN'"
                                                                 
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCuantosPrestamosTieneCliente = IIf(IsNull(D5!Cuantos), 0, D5!Cuantos)
    Else
       DameCuantosPrestamosTieneCliente = 0
    End If
    D5.Close
End Function
Function DameCuantasAdjudicadasTieneCliente(NC As Long) As Long
    '----- Obtengo cuantas Boletas Adjudicadas ha Tenido un Cliente
    Sql = "SELECT COUNT(Folio) AS Cuantos FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "NoCliente = " & NC & " AND " & _
                                                                 "Estatus = 'EN'                                                                 "
    Set D5 = New ADODB.Recordset
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameCuantasAdjudicadasTieneCliente = IIf(IsNull(D5!Cuantos), 0, D5!Cuantos)
    Else
       DameCuantasAdjudicadasTieneCliente = 0
    End If
    D5.Close
End Function
Function DameFechaBoleta(S As Integer, F As Long) As String
    '----- Obtengo la Fecha de Boleta
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = False Then
       DameFechaBoleta = IIf(IsNull(D5!FechaBoleta), "", D5!FechaBoleta)
    Else
       DameFechaBoleta = ""
    End If
    D5.Close
End Function


